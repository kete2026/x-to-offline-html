#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Batch-update (or insert) Table of Contents fields in Word .docx files.

Usage:
    python update_toc_batch.py [--dir <dir>] ... [--pattern "*.docx"]
                               [--report <csv>] [--no-update-fields] [--dry-run]

Defaults to non-recursive *.docx in G:/AI教育网页版/ and G:/AI教育PDF/.
Files with an existing TOC field get their TOC and page-number fields refreshed.
Files with Heading styles but no TOC field get one inserted before the first
heading, then refreshed. Files that cannot be parsed are reported as FAIL.
"""
import argparse
import csv
import glob
import os
import re
import subprocess
import sys
import tempfile
import zipfile

from docx import Document

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from export_word import ACCENT, LINE, add_field, enable_update_fields  # noqa: E402
from export_word import set_para_border, set_run_font  # noqa: E402

DEFAULT_DIRS = ["G:/AI教育网页版/", "G:/AI教育PDF/"]
TOC_INSTR = re.compile(r"TOC\s+\\o|TOC\s+\\h|TOC\s+\\u", re.I)

COM_PS = r'''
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

SINGLE_PS = r'''
param([string]$Path)
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $doc = $w.Documents.Open($Path, $false, $false)
  foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
  $doc.Fields.Update() | Out-Null
  $doc.Save()
  $doc.Close(0)
  Write-Output "DONE"
} catch {
  Write-Output ("ERR=" + $_.Exception.Message)
} finally {
  try { $w.Quit() } catch {}
  try { [System.Runtime.Interopservices.Marshal]::ReleaseComObject($w) | Out-Null } catch {}
}
'''


def inspect_docx(path):
    """Return (has_toc, heading_count, toc_entry_count, max_heading_level)."""
    try:
        with zipfile.ZipFile(path) as z:
            xml = z.read("word/document.xml").decode("utf-8")
        doc = Document(path)
    except Exception as exc:
        raise RuntimeError("解析异常：" + str(exc))
    has_toc = bool(TOC_INSTR.search(xml))
    heading_count = 0
    max_level = 0
    for p in doc.paragraphs:
        style = p.style.name if p.style is not None else ""
        m = re.fullmatch(r"Heading ([1-9])", style)
        if m:
            level = int(m.group(1))
            heading_count += 1
            max_level = max(max_level, level)
    toc_entries = sum(1 for p in doc.paragraphs
                      if p.style is not None and p.style.name.startswith("toc "))
    return has_toc, heading_count, toc_entries, min(max_level, 3)


def insert_toc(path, max_level):
    """Insert a '目录' heading and TOC field before the first body heading."""
    doc = Document(path)
    paras = doc.paragraphs
    i = 0
    while i < len(paras):
        style = paras[i].style.name if paras[i].style is not None else ""
        text = paras[i].text.strip()
        if style.startswith("toc ") or text == "目录" or text == "":
            i += 1
            continue
        break
    title_skipped = 0
    while i < len(paras) and title_skipped < 4:
        style = paras[i].style.name if paras[i].style is not None else ""
        if style in ("Heading 1", "Heading 2"):
            i += 1
            title_skipped += 1
            continue
        break
    anchor = None
    for p in paras[i:]:
        style = p.style.name if p.style is not None else ""
        if re.fullmatch(r"Heading [1-3]", style):
            anchor = p
            break
    if anchor is None:
        raise RuntimeError("无可用标题作为目录锚点")

    p_title = doc.add_paragraph()
    p_title.paragraph_format.space_before = 6
    p_title.paragraph_format.space_after = 8
    r = p_title.add_run("目录")
    set_run_font(r, size=14, bold=True, color=ACCENT)
    set_para_border(p_title, "bottom", LINE, 6, 4)

    p_toc = doc.add_paragraph()
    p_toc.paragraph_format.space_after = 12
    add_field(p_toc, f'TOC \\o "1-{max(1, min(max_level, 3))}" \\h \\z \\u',
              "（在 Word 中右键选择「更新域」生成目录）")
    enable_update_fields(doc)

    anchor._p.addprevious(p_title._p)
    anchor._p.addprevious(p_toc._p)
    doc.save(path)


def refresh_com(paths):
    """Run one shared Word COM session, retrying individual failures."""
    if not paths or os.name != "nt":
        return []
    with tempfile.TemporaryDirectory(prefix="xtoc_") as tmp:
        list_path = os.path.join(tmp, "docs.txt")
        ps_path = os.path.join(tmp, "_toc_batch.ps1")
        with open(list_path, "w", encoding="utf-8") as f:
            for p in paths:
                f.write(p + "\n")
        with open(ps_path, "w", encoding="utf-8-sig") as f:
            f.write(COM_PS)
        proc = subprocess.run(
            ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
             "Bypass", "-File", ps_path, "-List", list_path],
            capture_output=True, text=True, encoding="utf-8", errors="replace")
        errors = [line.strip() for line in (proc.stdout or "").splitlines()
                  if line.strip().startswith("ERR=")]
        remaining = []
        single_path = os.path.join(tmp, "_toc_single.ps1")
        with open(single_path, "w", encoding="utf-8-sig") as f:
            f.write(SINGLE_PS)
        for line in errors:
            failed = line[4:].split("|", 1)[0].strip()
            if not os.path.exists(failed):
                remaining.append(line)
                continue
            retry = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
                 "Bypass", "-File", single_path, "-Path", failed],
                capture_output=True, text=True, encoding="utf-8", errors="replace")
            if "ERR=" in (retry.stdout or ""):
                remaining.append("ERR=" + failed + "|" + retry.stdout.strip())
        return remaining


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--dir", action="append", help="directory to scan (repeatable; overrides defaults)")
    ap.add_argument("--pattern", default="*.docx", help="glob pattern, non-recursive")
    ap.add_argument("--report", help="optional CSV summary path")
    ap.add_argument("--no-update-fields", action="store_true",
                    help="insert missing TOC fields without refreshing via Word COM")
    ap.add_argument("--dry-run", action="store_true", help="report status without writing")
    args = ap.parse_args()

    dirs = [os.path.abspath(d) for d in (args.dir or DEFAULT_DIRS)]
    files = []
    seen = set()
    for d in dirs:
        if not os.path.isdir(d):
            print("WARN: missing directory", d, file=sys.stderr)
            continue
        for path in sorted(glob.glob(os.path.join(d, args.pattern))):
            ap_path = os.path.abspath(path)
            if ap_path not in seen:
                seen.add(ap_path)
                files.append(ap_path)

    rows = []
    to_refresh = []
    for path in files:
        name = os.path.basename(path)
        try:
            has_toc, headings, entries, max_level = inspect_docx(path)
            if not has_toc:
                if headings == 0:
                    rows.append([name, "SKIP", "无目录域且无标题样式", path, str(entries)])
                    continue
                if args.dry_run:
                    rows.append([name, "INSERT", f"将补插目录域（标题 {headings}）", path, str(entries)])
                    continue
                insert_toc(path, max_level)
                rows.append([name, "INSERTED", f"已补插目录域（1-{max_level} 级，标题 {headings}）", path, "0"])
                to_refresh.append(path)
            else:
                rows.append([name, "UPDATE", f"已有目录域（条目 {entries}，标题 {headings}）", path, str(entries)])
                to_refresh.append(path)
        except Exception as exc:
            rows.append([name, "FAIL", str(exc), path, ""])

    com_errors = []
    if to_refresh and not args.no_update_fields and not args.dry_run:
        com_errors = refresh_com(to_refresh)

    for row in rows:
        if row[1] in ("UPDATE", "INSERTED") and not args.no_update_fields and not args.dry_run:
            if any(e.startswith("ERR=" + row[3]) for e in com_errors):
                row[1] = "WARN"
                row[2] += "；目录域刷新失败"
                continue
            try:
                _, headings, entries, _ = inspect_docx(row[3])
                row[4] = str(entries)
                if entries == 0 and headings > 0:
                    row[1] = "WARN"
                    row[2] += "；刷新后目录条目仍为 0"
            except Exception as exc:
                row[1] = "WARN"
                row[2] += "；复核失败：" + str(exc)

    for e in com_errors:
        print("TOC_UPDATE_ERROR:", e, file=sys.stderr)

    counts = {}
    for row in rows:
        counts[row[1]] = counts.get(row[1], 0) + 1
    print("SCAN=" + str(len(files)) + " " + " ".join(f"{k}={v}" for k, v in sorted(counts.items())))
    for name, status, detail, path, entries in rows:
        print(f"[{status}] {name} | {detail}" + (f" | 目录条目={entries}" if entries else ""))

    if args.report:
        os.makedirs(os.path.dirname(os.path.abspath(args.report)), exist_ok=True)
        with open(args.report, "w", encoding="utf-8-sig", newline="") as f:
            writer = csv.writer(f)
            writer.writerow(["docx", "status", "detail", "path", "toc_entries"])
            writer.writerows(rows)
        print("REPORT", os.path.abspath(args.report))

    if any(r[1] == "FAIL" for r in rows):
        sys.exit(1)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
