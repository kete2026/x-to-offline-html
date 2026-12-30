#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Subset bundled OFL fonts to the exact characters used in an offline HTML
and inject them as base64 @font-face data URIs.

Usage (normally called by build_html.py --embed-fonts):
    python embed_fonts.py <html-file> [--fonts-dir <dir>] [--output <file>]
"""
import argparse
import base64
import html as html_mod
import io
import os
import re
import sys

FACES = [
    ("XReader Sans", "noto-sans-sc-400.woff2", 400),
    ("XReader Sans", "noto-sans-sc-700.woff2", 700),
    ("XReader Serif", "noto-serif-sc-400.woff2", 400),
    ("XReader Serif", "noto-serif-sc-700.woff2", 700),
    ("XReader Mono", "jetbrains-mono-latin-400.woff2", 400),
]

LICENSE_NOTE = (
    "/* Embedded subset fonts: Noto Sans SC, Noto Serif SC (c) Adobe "
    "with Reserved Font Name 'Source'; JetBrains Mono (c) JetBrains s.r.o. "
    "Licensed under SIL OFL 1.1 (https://openfontlicense.org/). */"
)

SANS_STACK = (
    '"XReader Sans", "PingFang SC", "Hiragino Sans GB", "DengXian", '
    '"Microsoft YaHei", "Noto Sans CJK SC", "Source Han Sans SC", '
    "system-ui, sans-serif"
)
SERIF_STACK = (
    '"XReader Serif", "Songti SC", "STSong", "Source Han Serif SC", '
    '"Noto Serif CJK SC", "SimSun", "NSimSun", Georgia, serif'
)
MONO_STACK = (
    '"XReader Mono", "JetBrains Mono", "SFMono-Regular", Consolas, '
    '"Liberation Mono", "DengXian", "Microsoft YaHei", monospace'
)


JS_UI_TEXT = "已复制请手动复制"


def collect_chars(doc):
    """All codepoints needed to render the document, including static and JS UI text."""
    clean = re.sub(r"<style>.*?</style>|<script>.*?</script>", " ", doc, flags=re.S)
    clean = re.sub(r"data:[^\"'\s)]+", " ", clean)
    clean = html_mod.unescape(re.sub(r"<[^>]+>", " ", clean))
    clean += JS_UI_TEXT
    return {ord(c) for c in clean if not c.isspace()}


def subset_woff2(src, codepoints):
    from fontTools import subset
    from fontTools.ttLib import TTFont

    font = TTFont(src)
    opts = subset.Options()
    opts.flavor = "woff2"
    opts.layout_features = []
    opts.name_IDs = []
    opts.name_legacy = False
    opts.notdef_outline = False
    opts.recalc_bounds = False
    opts.recalc_timestamp = False
    sub = subset.Subsetter(options=opts)
    sub.populate(unicodes=codepoints)
    sub.subset(font)
    buf = io.BytesIO()
    font.save(buf)
    return buf.getvalue()


def build_font_css(doc, fonts_dir):
    codepoints = collect_chars(doc)
    if not codepoints:
        raise RuntimeError("No characters found to subset")
    rules = [LICENSE_NOTE]
    total = 0
    for family, fname, weight in FACES:
        path = os.path.join(fonts_dir, fname)
        if not os.path.exists(path):
            raise RuntimeError("Bundled font missing: " + path)
        raw = subset_woff2(path, codepoints)
        total += len(raw)
        b64 = base64.b64encode(raw).decode("ascii")
        rules.append(
            '@font-face{font-family:"' + family + '";font-style:normal;'
            "font-weight:" + str(weight) + ";font-display:block;"
            'src:url(data:font/woff2;base64,' + b64 + ') format("woff2");}'
        )
    face_css = "\n".join(rules)
    override_css = (
        ":root{--font-sans:" + SANS_STACK +
        ";--font-serif:" + SERIF_STACK +
        ";--font-mono:" + MONO_STACK + ";}"
    )
    return face_css, override_css, len(codepoints), len(FACES), total


def inject_fonts(doc, fonts_dir):
    face_css, override_css, chars, count, raw_total = build_font_css(doc, fonts_dir)
    if "<style>" not in doc or "</style>" not in doc:
        raise RuntimeError("HTML has no <style> block for font injection")
    start = doc.index("<style>") + len("<style>")
    end = doc.index("</style>", start)
    out = (doc[:start] + "\n" + face_css + "\n" + doc[start:end] +
           "\n" + override_css + "\n" + doc[end:])
    stats = {
        "chars": chars,
        "faces": count,
        "font_bytes": raw_total,
        "base64_bytes": len(face_css.encode("utf-8")),
    }
    return out, stats


def verify_embedded(doc, forbidden):
    for term in forbidden:
        if term in doc:
            raise RuntimeError("Privacy rule violated after font injection: " + repr(term))
    for m in re.finditer(r"@font-face\s*\{([^}]*)\}", doc):
        src = re.search(r"src\s*:\s*url\(([^)]+)\)", m.group(1))
        if not src or not src.group(1).startswith("data:font/woff2;base64,"):
            raise RuntimeError("Offline rule violated: non-embedded @font-face src")


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("html", help="input offline HTML")
    ap.add_argument("--fonts-dir", default=os.path.join(
        os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
        "assets", "fonts"))
    ap.add_argument("--output", help="output HTML (default: overwrite input)")
    args = ap.parse_args()
    with open(args.html, encoding="utf-8") as f:
        doc = f.read()
    out, stats = inject_fonts(doc, args.fonts_dir)
    dest = args.output or args.html
    with open(dest, "w", encoding="utf-8") as f:
        f.write(out)
    print("OK", dest, os.path.getsize(dest), "bytes;",
          stats["faces"], "font faces;", stats["chars"], "codepoints;",
          round(stats["font_bytes"] / 1024), "KB woff2 /",
          round(stats["base64_bytes"] / 1024), "KB embedded CSS")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
