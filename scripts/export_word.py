#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""One-click export of a generated offline HTML reader to a native Word (.docx).

Usage:
    python export_word.py "<offline.html>" [--output "<name>.docx"] [--no-toc]

The document uses native Word styles (Heading 1 / Heading 2 / Normal / list styles),
an updatable Table of Contents field, a header with the document title, and a footer
with a PAGE field. All base64 images are decoded and embedded at a page-safe width.
"""
import argparse
import base64
import datetime
import io
import os
import re
import subprocess
import sys
import tempfile

from docx import Document
from docx.enum.table import WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor
from lxml import html as lxml_html

INK = "3A2C26"
ACCENT = "9A4B34"
DEEP = "7B3524"
GOLD = "B8893C"
LINE = "E8DDD0"
MUTED = "7A6C62"
TINT = "F7F2EA"
LEAD_TINT = "F5E9DE"
FONT_BODY_CN = "DengXian"
FONT_HEAD_CN = "Microsoft YaHei"
FONT_LATIN = "Segoe UI"
FONT_MONO = "Consolas"
MAX_IMG_WIDTH_CM = 15.4


def rgb(hex_color):
    return RGBColor.from_string(hex_color)


def set_rfonts(rpr, east_asia, latin):
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = OxmlElement("w:rFonts")
        rpr.insert(0, rfonts)
    rfonts.set(qn("w:ascii"), latin)
    rfonts.set(qn("w:hAnsi"), latin)
    rfonts.set(qn("w:eastAsia"), east_asia)
    rfonts.set(qn("w:cs"), latin)


def set_run_font(run, name=FONT_BODY_CN, size=None, bold=None, italic=None, color=None):
    """Set CJK and Latin fonts separately; mono runs keep a legible CJK fallback."""
    if name == FONT_MONO:
        ea, lat = FONT_BODY_CN, FONT_MONO
    elif name == FONT_HEAD_CN:
        ea, lat = FONT_HEAD_CN, FONT_LATIN
    else:
        ea, lat = FONT_BODY_CN, FONT_LATIN
    run.font.name = lat
    set_rfonts(run._element.get_or_add_rPr(), ea, lat)
    if size is not None:
        run.font.size = Pt(size)
    if bold is not None:
        run.bold = bold
    if italic is not None:
        run.italic = italic
    if color is not None:
        run.font.color.rgb = rgb(color)


def set_style_font(style, east_asia, latin=FONT_LATIN):
    style.font.name = latin
    set_rfonts(style._element.get_or_add_rPr(), east_asia, latin)


def set_para_border(p, side="bottom", color=LINE, size=6, space=4):
    ppr = p._p.get_or_add_pPr()
    pbdr = ppr.find(qn("w:pBdr"))
    if pbdr is None:
        pbdr = OxmlElement("w:pBdr")
        ppr.append(pbdr)
    el = OxmlElement("w:" + side)
    el.set(qn("w:val"), "single")
    el.set(qn("w:sz"), str(size))
    el.set(qn("w:space"), str(space))
    el.set(qn("w:color"), color)
    pbdr.append(el)


def set_para_shading(p, fill):
    ppr = p._p.get_or_add_pPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    ppr.append(shd)


def set_cell_shading(cell, fill):
    tcpr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:fill"), fill)
    tcpr.append(shd)


def set_cell_borders(cell, color=LINE):
    tcpr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement("w:tcBorders")
    for side in ("top", "left", "bottom", "right"):
        el = OxmlElement("w:" + side)
        el.set(qn("w:val"), "single")
        el.set(qn("w:sz"), "6")
        el.set(qn("w:color"), color)
        borders.append(el)
    tcpr.append(borders)


def set_cell_margins(cell, top=100, bottom=100, left=140, right=140):
    tcpr = cell._tc.get_or_add_tcPr()
    mar = OxmlElement("w:tcMar")
    for side, val in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        el = OxmlElement("w:" + side)
        el.set(qn("w:w"), str(val))
        el.set(qn("w:type"), "dxa")
        mar.append(el)
    tcpr.append(mar)


def set_repeat_header(row):
    trpr = row._tr.get_or_add_trPr()
    tbl_header = OxmlElement("w:tblHeader")
    tbl_header.set(qn("w:val"), "true")
    trpr.append(tbl_header)


def add_field(p, instruction, placeholder=""):
    begin = OxmlElement("w:fldChar")
    begin.set(qn("w:fldCharType"), "begin")
    instr = OxmlElement("w:instrText")
    instr.set(qn("xml:space"), "preserve")
    instr.text = " " + instruction + " "
    separate = OxmlElement("w:fldChar")
    separate.set(qn("w:fldCharType"), "separate")
    end = OxmlElement("w:fldChar")
    end.set(qn("w:fldCharType"), "end")
    r1 = p.add_run()
    r1._r.append(begin)
    r2 = p.add_run()
    r2._r.append(instr)
    r3 = p.add_run()
    r3._r.append(separate)
    if placeholder:
        r4 = p.add_run(placeholder)
        set_run_font(r4, size=9, color=MUTED)
    r5 = p.add_run()
    r5._r.append(end)


def enable_update_fields(document):
    settings = document.settings.element
    flag = settings.find(qn("w:updateFields"))
    if flag is None:
        flag = OxmlElement("w:updateFields")
        settings.append(flag)
    flag.set(qn("w:val"), "true")


def configure_styles(document):
    sec = document.sections[0]
    sec.page_width = Cm(21.0)
    sec.page_height = Cm(29.7)
    sec.top_margin = Cm(2.1)
    sec.bottom_margin = Cm(2.1)
    sec.left_margin = Cm(1.9)
    sec.right_margin = Cm(1.9)
    sec.header_distance = Cm(1.0)
    sec.footer_distance = Cm(1.0)

    normal = document.styles["Normal"]
    set_style_font(normal, FONT_BODY_CN)
    normal.font.size = Pt(10.5)
    normal.font.color.rgb = rgb(INK)
    normal.paragraph_format.line_spacing = 1.8
    normal.paragraph_format.space_after = Pt(9)
    normal.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    doc_title = document.styles.add_style("DocTitle", 1)
    doc_title.base_style = normal
    set_style_font(doc_title, FONT_HEAD_CN)
    doc_title.font.size = Pt(20)
    doc_title.font.bold = True
    doc_title.font.color.rgb = rgb(ACCENT)
    doc_title.paragraph_format.space_before = Pt(0)
    doc_title.paragraph_format.space_after = Pt(10)
    doc_title.paragraph_format.line_spacing = 1.3

    h1 = document.styles["Heading 1"]
    h1.base_style = normal
    set_style_font(h1, FONT_HEAD_CN)
    h1.font.size = Pt(14.5)
    h1.font.bold = True
    h1.font.color.rgb = rgb(ACCENT)
    h1.paragraph_format.space_before = Pt(18)
    h1.paragraph_format.space_after = Pt(8)
    h1.paragraph_format.keep_with_next = True
    h1.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    h2 = document.styles["Heading 2"]
    h2.base_style = normal
    set_style_font(h2, FONT_HEAD_CN)
    h2.font.size = Pt(12)
    h2.font.bold = True
    h2.font.color.rgb = rgb(DEEP)
    h2.paragraph_format.space_before = Pt(14)
    h2.paragraph_format.space_after = Pt(6)
    h2.paragraph_format.keep_with_next = True
    h2.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.LEFT

    for style_name in ("List Bullet", "List Number"):
        st = document.styles[style_name]
        st.base_style = normal
        set_style_font(st, FONT_BODY_CN)
        st.font.color.rgb = rgb(INK)
        st.paragraph_format.left_indent = Cm(0.8)
        st.paragraph_format.space_after = Pt(5)


def configure_header_footer(document, title):
    header = document.sections[0].header
    hp = header.paragraphs[0]
    hp.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    run = hp.add_run(title)
    set_run_font(run, size=8.5, color=MUTED)
    set_para_border(hp, "bottom", LINE, 4, 4)

    footer = document.sections[0].footer
    fp = footer.paragraphs[0]
    fp.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r1 = fp.add_run("第 ")
    set_run_font(r1, size=9, color=MUTED)
    add_field(fp, "PAGE", "1")
    r2 = fp.add_run(" 页")
    set_run_font(r2, size=9, color=MUTED)


def add_toc(document):
    p_title = document.add_paragraph()
    p_title.paragraph_format.space_before = Pt(6)
    p_title.paragraph_format.space_after = Pt(8)
    r = p_title.add_run("目录")
    set_run_font(r, FONT_HEAD_CN, size=14.5, bold=True, color=ACCENT)
    set_para_border(p_title, "bottom", LINE, 6, 4)

    p_toc = document.add_paragraph()
    p_toc.paragraph_format.space_after = Pt(12)
    add_field(p_toc, 'TOC \\o "1-2" \\h \\z \\u', "（在 Word 中右键选择「更新域」生成目录）")
    enable_update_fields(document)


def emit_inline_text(container, text, bold=False, italic=False, mono=False, color=None):
    if not text:
        return
    text = text if mono else re.sub(r"\s+", " ", text)
    if not text:
        return
    run = container.add_run(text)
    set_run_font(run, FONT_MONO if mono else FONT_BODY_CN,
                 color=color or (DEEP if bold and not mono else None),
                 bold=bold or None, italic=italic or None)


def trim_paragraph_edges(p):
    runs = p.runs
    if runs and runs[0].text:
        runs[0].text = runs[0].text.lstrip()
    if runs and runs[-1].text:
        runs[-1].text = runs[-1].text.rstrip()


def add_inline(container, node, bold=False, italic=False, mono=False, color=None):
    from lxml import etree

    if isinstance(node, etree._Comment):
        return
    if isinstance(node, str):
        emit_inline_text(container, node, bold, italic, mono, color)
        return
    tag = node.tag.lower().split("}")[-1] if isinstance(node.tag, str) else ""
    cls = node.get("class", "") or ""
    if tag in ("button", "img", "svg", "figure", "table", "hr"):
        return
    if "copy-btn" in cls:
        return
    if tag == "br":
        container.add_run().add_break()
        return
    next_bold = bold or tag in ("strong", "b") or "proj-name" in cls or "prompt-title" in cls
    next_italic = italic or tag in ("em", "i")
    next_mono = mono or tag == "code"
    next_color = ACCENT if tag == "a" else color
    emit_inline_text(container, node.text, next_bold, next_italic, next_mono, next_color)
    for child in node:
        add_inline(container, child, next_bold, next_italic, next_mono, next_color)
    emit_inline_text(container, node.tail, bold, italic, mono, color)


def plain_text(node):
    return re.sub(r"\s+", " ", "".join(node.itertext())).strip()


def normalize_image(raw):
    """Re-encode to a JFIF-headed JPEG so python-docx and Word both accept it."""
    from PIL import Image
    with Image.open(io.BytesIO(raw)) as im:
        width_px, height_px = im.size
        buf = io.BytesIO()
        im.convert("RGB").save(buf, format="JPEG", quality=88, optimize=True)
    return buf.getvalue(), width_px, height_px


def decode_data_uri(src):
    if not src.startswith("data:image/"):
        return None
    match = re.match(r"data:image/([a-zA-Z0-9+.-]+);base64,(.*)", src, re.S)
    if not match or match.group(1).lower() not in ("jpeg", "jpg", "png", "gif", "bmp", "webp"):
        return None
    raw = base64.b64decode(match.group(2))
    try:
        return normalize_image(raw)
    except Exception:
        return None


def add_image(document, src, caption="", stats=None):
    decoded = decode_data_uri(src)
    if not decoded:
        return
    raw, width_px, height_px = decoded
    if width_px <= 0:
        return
    width_cm = MAX_IMG_WIDTH_CM
    height_cm = width_cm * height_px / width_px
    if height_cm > 20.0:
        height_cm = 20.0
        width_cm = height_cm * width_px / height_px
    p = document.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(4)
    p.add_run().add_picture(io.BytesIO(raw), width=Cm(width_cm), height=Cm(height_cm))
    if stats is not None:
        stats["images"] += 1
    if caption:
        cp = document.add_paragraph()
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_after = Pt(10)
        run = cp.add_run(caption)
        set_run_font(run, size=9, color=MUTED)


def add_boxed(document, node, tint=TINT, stats=None):
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(17.2)
    cell = table.cell(0, 0)
    cell.width = Cm(17.2)
    set_cell_shading(cell, tint)
    set_cell_borders(cell)
    set_cell_margins(cell)
    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)
    for child in node:
        cls = child.get("class", "") or ""
        tag = child.tag.lower().split("}")[-1] if isinstance(child.tag, str) else ""
        if "copy-btn" in cls or tag == "button":
            continue
        if tag == "pre" or "prompt-code" in cls or "prompt-bar" in cls:
            p = cell.add_paragraph()
            p.paragraph_format.space_after = Pt(2)
            p.paragraph_format.line_spacing = 1.5
            code_text = "".join(child.itertext())
            run = p.add_run(code_text)
            set_run_font(run, FONT_MONO if tag == "pre" or "prompt-code" in cls else FONT_BODY_CN,
                         9 if "prompt-bar" in cls else 9.5,
                         color=MUTED if "prompt-bar" in cls else INK)
        elif tag == "img":
            decoded = decode_data_uri(child.get("src", ""))
            if decoded:
                raw, width_px, height_px = decoded
                p = cell.add_paragraph()
                p.add_run().add_picture(io.BytesIO(raw), width=Cm(MAX_IMG_WIDTH_CM))
                if stats is not None:
                    stats["images"] += 1
        elif tag in ("p", "div", "h4", "h5"):
            p = cell.add_paragraph()
            p.paragraph_format.space_after = Pt(4)
            add_inline(p, child)
        else:
            render_block_into(cell, child, stats)
    document.add_paragraph().paragraph_format.space_after = Pt(2)


def add_table(document, node, stats=None):
    rows = node.xpath(".//tr")
    if not rows:
        return
    data = []
    for tr in rows:
        cells = tr.xpath("./th|./td")
        data.append([plain_text(c) for c in cells])
    cols = max(len(r) for r in data)
    table = document.add_table(rows=len(data), cols=cols)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    for ri, row in enumerate(data):
        for ci in range(cols):
            cell = table.cell(ri, ci)
            cell.width = Cm(17.2 / cols)
            set_cell_borders(cell)
            set_cell_margins(cell, 70, 70, 100, 100)
            if ri == 0:
                set_cell_shading(cell, LEAD_TINT)
            p = cell.paragraphs[0]
            p.paragraph_format.space_after = Pt(0)
            p.paragraph_format.line_spacing = 1.3
            run = p.add_run(row[ci] if ci < len(row) else "")
            set_run_font(run, size=9.5, bold=(ri == 0),
                         color=DEEP if ri == 0 else INK)
        if ri == 0:
            set_repeat_header(table.rows[0])
    document.add_paragraph().paragraph_format.space_after = Pt(4)


def add_svg_fallback(document, node, stats):
    texts = [re.sub(r"\s+", " ", t).strip() for t in node.xpath(".//text/text()")]
    texts = [t for t in texts if t]
    if not texts or not hasattr(document, "add_table"):
        return
    table = document.add_table(rows=1, cols=1)
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    table.autofit = False
    table.columns[0].width = Cm(17.2)
    cell = table.cell(0, 0)
    cell.width = Cm(17.2)
    set_cell_shading(cell, TINT)
    set_cell_borders(cell)
    set_cell_margins(cell)
    cell.paragraphs[0]._element.getparent().remove(cell.paragraphs[0]._element)
    p0 = cell.add_paragraph()
    p0.paragraph_format.space_after = Pt(4)
    r0 = p0.add_run("流程图（文字版）")
    set_run_font(r0, size=9, color=MUTED)
    p1 = cell.add_paragraph()
    p1.paragraph_format.line_spacing = 1.6
    r1 = p1.add_run(" → ".join(texts))
    set_run_font(r1, size=10, color=INK)
    document.add_paragraph().paragraph_format.space_after = Pt(2)
    stats["svg_text"] += 1


def render_block_into(container, node, stats):
    """Render a block element into a Document or a _Cell."""
    tag = node.tag.lower().split("}")[-1] if isinstance(node.tag, str) else ""
    cls = node.get("class", "") or ""
    is_doc = hasattr(container, "add_paragraph")

    def para():
        return container.add_paragraph() if is_doc else container.add_paragraph()

    if tag == "button" or "copy-btn" in cls:
        return
    if tag in ("h1", "h2", "h3", "h4"):
        text = plain_text(node)
        if not text:
            return
        style = "DocTitle" if tag == "h1" else ("Heading 1" if tag == "h2" else "Heading 2")
        p = para()
        p.style = style
        if tag == "h2":
            set_para_border(p, "bottom", LINE, 6, 4)
        elif tag == "h3":
            set_para_border(p, "left", GOLD, 18, 8)
        r = p.add_run(text)
        set_run_font(r, FONT_HEAD_CN, size={"h1": 20, "h2": 14.5, "h3": 12}.get(tag),
                     bold=True, color={"h1": ACCENT, "h2": ACCENT, "h3": DEEP}.get(tag))
        if tag in ("h2", "h3") and "heading" not in stats:
            stats["heading"] = True
        return
    if tag == "hr" or "section-rule" in cls:
        p = para()
        p.paragraph_format.space_before = Pt(4)
        p.paragraph_format.space_after = Pt(8)
        set_para_border(p, "bottom", LINE, 6, 2)
        return
    if tag == "img":
        if is_doc:
            add_image(container, node.get("src", ""), stats=stats)
        return
    if tag == "figure":
        img = node.xpath(".//img")
        svg = node.xpath(".//svg")
        used_caption = False
        if img and is_doc:
            caps = node.xpath(".//figcaption")
            cap = plain_text(caps[0]) if caps else ""
            used_caption = bool(caps)
            add_image(container, img[0].get("src", ""), cap, stats=stats)
        elif svg and is_doc:
            add_svg_fallback(container, svg[0], stats)
        for child in node:
            ctag = child.tag.lower().split("}")[-1] if isinstance(child.tag, str) else ""
            if ctag in ("img", "svg") or (ctag == "figcaption" and used_caption):
                continue
            render_block_into(container, child, stats)
        return
    if tag == "svg":
        if is_doc:
            add_svg_fallback(container, node, stats)
        return
    if tag == "table":
        if is_doc:
            add_table(container, node, stats)
        return
    if tag == "ul" or tag == "ol":
        style = "List Number" if tag == "ol" else "List Bullet"
        for child in node:
            ctag = child.tag.lower().split("}")[-1] if isinstance(child.tag, str) else ""
            if ctag != "li":
                render_block_into(container, child, stats)
                continue
            p = para()
            p.style = style
            if "question-list" in cls:
                set_para_shading(p, LEAD_TINT)
                p.paragraph_format.space_after = Pt(4)
            add_inline(p, child, bold=("question-list" in cls))
            trim_paragraph_edges(p)
        return
    if tag == "blockquote" or "quote-tweet" in cls or "dialogue" in cls or "flow-line" in cls:
        if is_doc:
            add_boxed(container, node, TINT, stats)
        return
    if "prompt-box" in cls or "proj-card" in cls:
        if is_doc:
            add_boxed(container, node, TINT, stats)
        return
    if tag in ("div", "section", "article", "main"):
        for child in node:
            render_block_into(container, child, stats)
        if node.text and node.text.strip():
            p = para()
            add_inline(p, node.text)
        return
    if tag == "footer":
        for child in node:
            render_block_into(container, child, stats)
        return
    if tag in ("p", "div", "figcaption") or tag.startswith("h"):
        text = plain_text(node)
        if not text and not node.xpath(".//img"):
            return
        p = para()
        if "kicker" in cls or "meta" in cls:
            p.alignment = WD_ALIGN_PARAGRAPH.CENTER if "kicker" in cls else WD_ALIGN_PARAGRAPH.LEFT
            p.paragraph_format.space_after = Pt(6)
            r = p.add_run(text)
            set_run_font(r, size=9.5, color=MUTED)
            return
        if "lead" in cls:
            set_para_shading(p, LEAD_TINT)
            set_para_border(p, "left", ACCENT, 18, 8)
            p.paragraph_format.left_indent = Cm(0.3)
        if "fig-source" in cls or "proj-url" in cls:
            r = p.add_run(text)
            set_run_font(r, size=9, color=MUTED)
            return
        add_inline(p, node)
        trim_paragraph_edges(p)
        return
    text = plain_text(node)
    if text:
        p = para()
        add_inline(p, node)


def extract_main(html_text):
    match = re.search(r'<main class="article">(.*?)</main>', html_text, re.S)
    if not match:
        raise RuntimeError('Cannot locate <main class="article"> in input HTML')
    return match.group(1)


def build_native_docx(html_text, docx_path, include_toc=True, update_fields=True):
    main = extract_main(html_text)
    root = lxml_html.fragment_fromstring(main, create_parent="div")
    title_node = root.xpath(".//h1")
    title = plain_text(title_node[0]) if title_node else ""
    if not title:
        raise RuntimeError("Cannot derive document title from <h1> in input HTML")

    document = Document()
    configure_styles(document)
    configure_header_footer(document, title)
    props = document.core_properties
    props.title = title
    props.author = ""
    props.last_modified_by = ""
    props.comments = ""
    props.subject = ""
    now = datetime.datetime.now()
    props.created = now
    props.modified = now

    stats = {"images": 0, "heading": False, "svg_text": 0}
    for child in root:
        if include_toc and not stats.get("toc") and child.tag.lower() == "h2":
            add_toc(document)
            stats["toc"] = True
        render_block_into(document, child, stats)
        if include_toc and not stats.get("toc") and child.tag.lower() in ("p", "div"):
            cls = child.get("class", "") or ""
            if "meta" in cls or "kicker" in cls:
                add_toc(document)
                stats["toc"] = True

    if include_toc and not stats.get("toc"):
        add_toc(document)
        stats["toc"] = True

    os.makedirs(os.path.dirname(os.path.abspath(docx_path)), exist_ok=True)
    document.save(docx_path)
    if update_fields and stats.get("toc") and os.name == "nt":
        try_update_fields_via_com(docx_path)
    return stats


def try_update_fields_via_com(docx_path):
    ps = r'''
param([string]$Path)
$w = New-Object -ComObject Word.Application
$w.Visible = $false
$w.DisplayAlerts = 0
try {
  $doc = $w.Documents.Open($Path, $false, $false)
  foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
  $doc.Fields.Update() | Out-Null
  $doc.Save()
  $doc.Close(0)
} finally {
  $w.Quit()
  [System.Runtime.Interopservices.Marshal]::ReleaseComObject($w) | Out-Null
}
'''
    with tempfile.TemporaryDirectory(prefix="xword_") as tmp:
        ps_path = os.path.join(tmp, "_update_toc.ps1")
        with open(ps_path, "w", encoding="utf-8-sig") as f:
            f.write(ps)
        subprocess.run(["powershell.exe", "-NoProfile", "-NonInteractive",
                        "-ExecutionPolicy", "Bypass", "-File", ps_path, "-Path", docx_path],
                       capture_output=True, text=True, encoding="utf-8", errors="replace",
                       check=False)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("html", help="generated offline HTML file")
    ap.add_argument("--output", help="output .docx path (default: same directory, same stem)")
    ap.add_argument("--no-toc", action="store_true", help="skip the automatic Table of Contents")
    ap.add_argument("--no-update-fields", action="store_true",
                    help="write the TOC field without pre-updating via Word COM")
    args = ap.parse_args()

    if not os.path.exists(args.html):
        raise FileNotFoundError(args.html)
    html_text = open(args.html, encoding="utf-8").read()
    out = args.output or os.path.splitext(args.html)[0] + ".docx"
    stats = build_native_docx(html_text, out,
                              include_toc=not args.no_toc,
                              update_fields=not args.no_update_fields)
    size = os.path.getsize(out)
    if size < 2000:
        raise RuntimeError(f"Export verification failed: {out} is too small ({size} bytes)")
    print("OK", out)
    print(f"images={stats['images']} toc={stats.get('toc', False)} "
          f"svg_as_text={stats['svg_text']} size={size}")


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
