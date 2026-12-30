#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Batch-export offline HTML readers in a directory to native Word (.docx).

Usage:
    python export_word_batch.py [--dir "<html-dir>"] [--out-dir "<docx-dir>"]
                                [--pattern "*.html"] [--report "<summary.csv>"]
                                [--allow-private] [--no-toc] [--no-update-fields]

By default scans G:/AI教育网页版/ non-recursively and writes each .docx next to its
source HTML. Files containing original post URLs or author signature markers are skipped
with an explicit reason, so legacy HTML produced before the privacy rule is not
silently carried into Word.
"""
import argparse
import csv
import glob
import os
import re
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from export_word import build_native_docx, try_update_fields_via_com  # noqa: E402

DEFAULT_DIR = "G:/AI教育网页版/"

POST_URL = re.compile(r"(?:https?://)?(?:www\.)?(?:x|twitter)\.com/[A-Za-z0-9_]+/status/\d+", re.I)
SITE_REF = re.compile(r"(?:https?://)?(?:www\.)?(?:x|twitter)\.com/[A-Za-z0-9_]{2,}", re.I)
SIGNATURE = re.compile(r"(原文链接|原帖|作者[:：]|来源[:：]|@[A-Za-z0-9_]{2,})")
CSS_AT_RULE = re.compile(r"^@(?:media|font-face|keyframes|import|page|supports|charset|namespace)\b", re.I)

BATCH_TOC_PS = r'''
param([string]$List)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  Get-Content -LiteralPath $List -Encoding UTF8 | ForEach-Object {
    $p = $_.Trim()
    if ($p -eq "") { return }
    try {
      $doc = $w.Documents.Open($p, $false, $false)
      foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
      $doc.Fields.Update() | Out-Null
      $doc.Save()
      $doc.Close(0)
      Write-Output ("OK=" + $p)
    } catch {
      Write-Output ("ERR=" + $p + "|" + $_.Exception.Message)
    }
  }
} finally {
  try { $w.Quit() } catch {}
  try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($w) | Out-Null } catch {}
}
'''


def privacy_flags(html_text):
    """Return reasons why an HTML file still carries post URL or author identity."""
    main = re.search(r'<main class="article">(.*?)</main>', html_text, re.S)
    body = main.group(1) if main else html_text
    head = html_text[:main.start()] if main else ""
    scanned = body + "\n" + "\n".join(re.findall(r"<title[^>]*>.*?</title>|<meta[^>]*>", head, re.S | re.I))
    flags = []
    if POST_URL.search(scanned):
        flags.append("原帖链接")
    if SITE_REF.search(scanned):
        flags.append("站内账号链接")
    for token in SIGNATURE.findall(scanned):
        if token.startswith("@") and CSS_AT_RULE.match(token):
            continue
        flags.append(token)
        break
    return list(dict.fromkeys(flags))


def update_toc_batch(paths):
    """Pre-update TOC fields for several .docx files in one Word COM session."""
    if not paths or os.name != "nt":
        return []
    with tempfile.TemporaryDirectory(prefix="xbatch_") as tmp:
        list_path = os.path.join(tmp, "docs.txt")
        ps_path = os.path.join(tmp, "_toc_batch.ps1")
        with open(list_path, "w", encoding="utf-8") as f:
            for p in paths:
                f.write(p + "\n")
        with open(ps_path, "w", encoding="utf-8-sig") as f:
            f.write(BATCH_TOC_PS)
        proc = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
             "Bypass", "-File", ps_path, "-List", list_path],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        errors = [line.strip() for line in (proc.stdout or "").splitlines()
                  if line.strip().startswith("ERR=")]
        remaining = []
        for line in errors:
            failed_path = line[4:].split("|", 1)[0].strip()
            if os.path.exists(failed_path):
                try_update_fields_via_com(failed_path)
                from docx import Document
                if any(p.style.name.startswith("toc ") for p in Document(failed_path).paragraphs):
                    continue
            remaining.append(line)
        return remaining


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", default=DEFAULT_DIR, help="directory containing offline HTML files")
    ap.add_argument("--out-dir", help="output directory (default: same as --dir)")
    ap.add_argument("--pattern", default="*.html", help="glob pattern, non-recursive")
    ap.add_argument("--report", help="optional CSV summary path")
    ap.add_argument("--allow-private", action="store_true",
                    help="disable privacy skip and export legacy files anyway")
    ap.add_argument("--no-toc", action="store_true", help="skip Table of Contents")
    ap.add_argument("--no-update-fields", action="store_true",
                    help="do not pre-update TOC fields via Word COM")
    args = ap.parse_args()

    src_dir = os.path.abspath(args.dir)
    out_dir = os.path.abspath(args.out_dir or args.dir)
    if not os.path.isdir(src_dir):
        raise FileNotFoundError("Source directory not found: " + src_dir)
    os.makedirs(out_dir, exist_ok=True)

    files = sorted(glob.glob(os.path.join(src_dir, args.pattern)))
    rows = []
    generated = []
    for path in files:
        name = os.path.basename(path)
        dest = os.path.join(out_dir, os.path.splitext(name)[0] + ".docx")
        try:
            html_text = open(path, encoding="utf-8").read()
            flags = [] if args.allow_private else privacy_flags(html_text)
            if flags:
                rows.append((name, "SKIP", "隐私规则：" + "、".join(flags), dest, ""))
                continue
            stats = build_native_docx(html_text, dest, include_toc=not args.no_toc,
                                      update_fields=False)
            expected = len(re.findall(r"data:image/", html_text))
            if stats["images"] < expected:
                raise RuntimeError(f"image check failed: expected {expected}, embedded {stats['images']}")
            rows.append((name, "OK", f"图片 {stats['images']}，目录 {'有' if stats.get('toc') else '无'}",
                         dest, str(os.path.getsize(dest))))
            generated.append(dest)
        except Exception as exc:
            rows.append((name, "FAIL", str(exc), dest, ""))

    toc_errors = []
    if generated and not args.no_update_fields:
        toc_errors = update_toc_batch(generated)

    for row in rows:
        if row[1] == "OK" and os.name == "nt" and not args.no_update_fields:
            if any(e.startswith("ERR=" + os.path.abspath(row[3])) for e in toc_errors):
                row = (row[0], "WARN", "目录域未预更新，可在 Word 中手动更新", row[3], row[4])
    for e in toc_errors:
        print("TOC_UPDATE_ERROR:", e, file=sys.stderr)

    ok = sum(1 for r in rows if r[1] in ("OK", "WARN"))
    skipped = sum(1 for r in rows if r[1] == "SKIP")
    failed = sum(1 for r in rows if r[1] == "FAIL")
    print(f"SCAN={len(files)} EXPORTED={ok} SKIPPED={skipped} FAILED={failed}")
    for name, status, detail, dest, size in rows:
        print(f"[{status}] {name} | {detail}" + (f" | {int(size)} bytes" if size else ""))

    if args.report:
        os.makedirs(os.path.dirname(os.path.abspath(args.report)), exist_ok=True)
        with open(args.report, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["source", "status", "detail", "docx", "bytes"])
            writer.writerows(rows)
        print("REPORT", os.path.abspath(args.report))

    if failed:
        sys.exit(1)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
