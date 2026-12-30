#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Export a generated offline HTML reader to Word (.docx) and PDF.

Usage:
    python export_docs.py --html "<offline.html>" --out-dir "<dir>" [--base-name <name>]
                          [--formats docx,pdf]

Word output is built with native styles, an updatable Table of Contents, header and
page-number footer via export_word.py. PDF is rendered from that native .docx using
Word COM (Windows) or LibreOffice (cross-platform). Failures exit non-zero.
"""
import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from export_word import build_native_docx  # noqa: E402

PDF_PS = r'''
param([string]$Src, [string]$Pdf)
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $doc = $w.Documents.Open($Src, $false, $true)
  $doc.ExportAsFixedFormat($Pdf, 17, $false, 0, 0, 1, 1, 0, $true, $true, 0, $true, $true, $false)
  Write-Output ("IMAGES=" + $doc.InlineShapes.Count)
  $doc.Close(0)
} finally {
  $w.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($w) | Out-Null
}
'''


def export_pdf(docx_path, pdf_path):
    if os.name == "nt":
        with tempfile.TemporaryDirectory(prefix="xpdf_") as tmp:
            ps_path = os.path.join(tmp, "_pdf_export.ps1")
            with open(ps_path, "w", encoding="utf-8-sig") as f:
                f.write(PDF_PS)
            proc = subprocess.run(
                ["powershell.exe", "-NoProfile", "-NonInteractive", "-ExecutionPolicy",
                 "Bypass", "-File", ps_path, "-Src", docx_path, "-Pdf", pdf_path],
                capture_output=True, text=True, encoding="utf-8", errors="replace")
            out = (proc.stdout or "") + "\n" + (proc.stderr or "")
            if proc.returncode != 0:
                raise RuntimeError("PDF export via Word COM failed:\n" + out[-1200:])
            m = re.search(r"IMAGES=(\d+)", out)
            return int(m.group(1)) if m else None
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        raise RuntimeError("Neither Word COM (Windows) nor LibreOffice is available for PDF export")
    subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir",
                    os.path.dirname(pdf_path), docx_path], check=True,
                   capture_output=True, text=True)
    generated = os.path.splitext(docx_path)[0] + ".pdf"
    if os.path.abspath(generated) != os.path.abspath(pdf_path):
        shutil.move(generated, pdf_path)
    return None


def pdf_page_count(path):
    pdfinfo = shutil.which("pdfinfo")
    if not pdfinfo:
        return None
    try:
        proc = subprocess.run([pdfinfo, path], capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
        m = re.search(r"^Pages:\s*(\d+)", proc.stdout or "", re.M)
        return int(m.group(1)) if m else None
    except OSError:
        return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--html", required=True, help="generated offline HTML file")
    ap.add_argument("--out-dir", required=True, help="output directory")
    ap.add_argument("--base-name", help="output base name without extension")
    ap.add_argument("--formats", default="docx,pdf", help="comma-separated: docx,pdf")
    args = ap.parse_args()

    formats = [x.strip().lower() for x in args.formats.split(",") if x.strip()]
    if not formats or set(formats) - {"docx", "pdf"}:
        raise ValueError("--formats must be a subset of docx,pdf")

    html_text = open(args.html, encoding="utf-8").read()
    os.makedirs(args.out_dir, exist_ok=True)
    base = args.base_name or os.path.splitext(os.path.basename(args.html))[0]
    docx_path = os.path.join(args.out_dir, base + ".docx")
    pdf_path = os.path.join(args.out_dir, base + ".pdf")

    with tempfile.TemporaryDirectory(prefix="xoff_") as tmp:
        source_docx = docx_path if "docx" in formats else os.path.join(tmp, "_source.docx")
        stats = build_native_docx(html_text, source_docx, update_fields=(os.name == "nt"))
        if "pdf" in formats:
            export_pdf(source_docx, pdf_path)

    for fmt, path in (("docx", docx_path), ("pdf", pdf_path)):
        if fmt in formats and (not os.path.exists(path) or os.path.getsize(path) < 2000):
            raise RuntimeError(f"Export verification failed: {path} missing or too small")
    if stats["images"] < len(re.findall(r"data:image/", html_text)):
        raise RuntimeError("Image embedding check failed")

    pages = pdf_page_count(pdf_path) if "pdf" in formats else None
    print("OK", ", ".join(p for p in (docx_path if "docx" in formats else None,
                                       pdf_path if "pdf" in formats else None) if p))
    print(f"images={stats['images']} toc={stats.get('toc', False)} "
          f"svg_as_text={stats['svg_text']} pages={pages if pages is not None else 'n/a'}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
