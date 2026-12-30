#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compile fetched X content into a single self-contained offline HTML reader.

Usage:
    python build_html.py --work-dir <dir> --output <file.html> [--title <override>]
                         [--theme warm|editorial|cards|night] [--embed-fonts]

Hard rules enforced by this script:
    1. No original post URL, account handle, author name, or author bio in output.
    2. All images embedded as base64; zero external image/font requests.
    3. Source text verified block by block; exits non-zero on missing text.
"""
import argparse
import base64
import html
import json
import os
import re
import sys

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
CSS_PATH = os.path.join(BASE, "assets", "template.css")
THEMES_PATH = os.path.join(BASE, "assets", "themes.css")
THEMES = ("warm", "editorial", "cards", "night")
JS_PATH = os.path.join(BASE, "assets", "template.js")
FONTS_DIR = os.path.join(BASE, "assets", "fonts")

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import embed_fonts  # noqa: E402

H3_LEAD = re.compile(r"^(?:[①②③④⑤⑥⑦⑧⑨⑩]|第[一二三四五六七八九十]步[：:]|[一二三四五六七八九十]、)")
H2_LEAD = re.compile(r"^(?:[一二三四五六七八九十]+、|写在最后)")
URL_LINE = re.compile(r"^https?://\S+$")


def read_b64(path):
    with open(path, "rb") as f:
        return "data:image/jpeg;base64," + base64.b64encode(f.read()).decode("ascii")


def entity_map_of(article):
    em = {}
    for e in article["content"]["entityMap"]:
        em[e["key"]] = e["value"]
        em[str(e["key"])] = e["value"]
    return em


def forbidden_strings(data):
    """Return literal strings that must never appear in the rendered HTML."""
    tweet = data["tweet"]
    author = tweet.get("author") or {}
    terms = set()
    for key in ("name", "screen_name", "description"):
        v = (author.get(key) or "").strip()
        if len(v) >= 2:
            terms.add(v)
    url = tweet.get("url") or ""
    if url:
        terms.add(url)
        terms.add(url.split("?")[0])
    handle = author.get("screen_name") or ""
    if handle:
        terms.add("x.com/" + handle)
        terms.add("@" + handle)
    return {t for t in terms if len(t) >= 2}


def identity_terms(data):
    """Author identity strings used to omit self-identifying body paragraphs."""
    author = (data["tweet"].get("author") or {})
    terms = set()
    for key in ("name", "screen_name"):
        v = (author.get(key) or "").strip()
        if len(v) >= 2:
            terms.add(v)
    handle = (author.get("screen_name") or "").strip()
    if handle:
        terms.add("@" + handle)
    return terms


def mentions_identity(text, terms):
    return any(t in text for t in terms)


def inline_html(block, em):
    text = block.get("text") or ""
    styles = sorted(block.get("inlineStyleRanges") or [], key=lambda r: r.get("offset", 0))
    links = []
    for er in block.get("entityRanges") or []:
        ent = em.get(er.get("key")) or em.get(str(er.get("key")))
        if ent and ent.get("type") == "LINK":
            links.append((er.get("offset", 0), er.get("length", 0),
                          (ent.get("data") or {}).get("url", "")))
    if not styles and not links:
        return html.escape(text)

    events = []
    for r in styles:
        events.append((r.get("offset", 0), r.get("length", 0), "style", r.get("style")))
    for off, length, url in links:
        events.append((off, length, "link", url))
    events.sort(key=lambda x: x[0])
    cuts = sorted({0, len(text)} | {e[0] for e in events} | {e[0] + e[1] for e in events})

    out = []
    for a, b in zip(cuts[:-1], cuts[1:]):
        if a >= b:
            continue
        seg = html.escape(text[a:b])
        st, lk = None, None
        for off, length, kind, val in events:
            if off <= a and b <= off + length:
                if kind == "style":
                    st = val
                else:
                    lk = val
        if lk:
            if "x.com/" in lk or "twitter.com/" in lk:
                seg = '<span class="ref-note">延伸阅读</span>'
            else:
                seg = ('<a href="' + html.escape(lk, quote=True) +
                       '" target="_blank" rel="noopener noreferrer">' + seg + '</a>')
        if st == "Bold":
            seg = "<strong>" + seg + "</strong>"
        elif st == "Italic":
            seg = "<em>" + seg + "</em>"
        out.append(seg)
    return "".join(out)


def render_article(data, work_dir, manifest):
    article = data["tweet"]["article"]
    blocks = article["content"]["blocks"]
    em = entity_map_of(article)
    media_map = {m["media_id"]: m["media_info"]["original_img_url"]
                 for m in article.get("media_entities", [])}
    # Map mediaId -> reading-order image path
    order = []
    for b in blocks:
        for er in b.get("entityRanges") or []:
            ent = em.get(er.get("key")) or em.get(str(er.get("key")))
            if ent and ent.get("type") == "MEDIA":
                for item in (ent.get("data") or {}).get("mediaItems") or []:
                    order.append(item["mediaId"])
    fig_paths = {}
    for idx, mid in enumerate(order, 1):
        p = os.path.join(work_dir, f"read-{idx}.jpg")
        if os.path.exists(p):
            fig_paths[mid] = p
    fig_no = [0]

    def atomic(b):
        for er in b.get("entityRanges") or []:
            ent = em.get(er.get("key")) or em.get(str(er.get("key")))
            if not ent:
                continue
            et, dat = ent.get("type"), ent.get("data") or {}
            if et == "DIVIDER":
                return '<hr class="section-rule">'
            if et == "MARKDOWN":
                md = dat.get("markdown", "").strip()
                if md.startswith("```") and md.endswith("```"):
                    code = "\n".join(md.splitlines()[1:-1])
                else:
                    code = md
                return ('<div class="prompt-box"><div class="prompt-bar">'
                        '<span class="prompt-dot"></span><span class="prompt-label">提示词 / 命令</span>'
                        '<button class="copy-btn" type="button">复制</button></div>'
                        '<pre class="prompt-code"><code>' + html.escape(code) +
                        '</code></pre></div>')
            if et == "MEDIA":
                items = dat.get("mediaItems") or []
                if not items:
                    return ""
                p = fig_paths.get(items[0].get("mediaId", ""))
                if not p:
                    return ""
                fig_no[0] += 1
                cap = f"图 {fig_no[0]} · 正文配图"
                return ('<figure class="article-figure"><img class="zoomable" src="' + read_b64(p) +
                        '" alt="' + cap + '" loading="lazy"><figcaption>' + cap +
                        '（点击放大）</figcaption></figure>')
            if et == "TWEET":
                return ('<div class="quote-tweet"><span class="qt-label">延伸阅读</span>'
                        '<span>站内引用内容已按离线阅读规则隐藏</span></div>')
        return ""

    body, pending_list, toc = [], None, []
    omit_terms = identity_terms(data)
    omitted = 0
    lead_state = 0

    def close_list():
        nonlocal pending_list
        if pending_list:
            body.append("</" + pending_list + ">")
            pending_list = None

    for i, b in enumerate(blocks):
        typ = b.get("type", "unstyled")
        plain = (b.get("text") or "").strip()
        if mentions_identity(plain, omit_terms):
            omitted += 1
            continue
        if typ == "atomic":
            close_list()
            frag = atomic(b)
            if frag:
                body.append(frag)
            continue
        if typ == "header-two":
            close_list()
            m = re.match(r"^([一二三四五六七八九十]+)、\s*(.+)$", plain)
            no, label = (m.group(1), m.group(2)) if m else ("·", plain)
            toc.append((no, label))
            body.append('<h2 id="sec-' + no + '"><span class="sec-no">' + no +
                        '</span>' + html.escape(label) + '</h2>')
            continue
        if typ == "blockquote":
            close_list()
            body.append("<blockquote>" + inline_html(b, em) + "</blockquote>")
            continue
        if typ == "unordered-list-item":
            if pending_list != "ul":
                close_list(); body.append("<ul>"); pending_list = "ul"
            body.append("<li>" + inline_html(b, em) + "</li>")
            continue
        if typ == "ordered-list-item":
            if pending_list != "ol":
                close_list(); body.append("<ol>"); pending_list = "ol"
            body.append("<li>" + inline_html(b, em) + "</li>")
            continue
        close_list()
        if i <= 3 and lead_state < 2 and typ == "unstyled":
            if lead_state == 0:
                body.append('<div class="lead"><p>' + inline_html(b, em) + "</p>")
            else:
                body.append("<p>" + inline_html(b, em) + "</p></div>")
            lead_state += 1
            continue
        if typ == "unstyled" and lead_state >= 2 and len(plain) < 70:
            m = re.match(r"^([一二三四五六七八九十]+)、\s*(.+)$", plain)
            if m:
                no, label = m.group(1), m.group(2)
                toc.append((no, label))
                body.append('<h2 id="sec-' + no + '"><span class="sec-no">' + no +
                            '</span>' + html.escape(label) + '</h2>')
                continue
            if plain.startswith("写在最后"):
                label = plain.split("：", 1)[-1]
                toc.append(("尾", label))
                body.append('<h2 id="sec-尾"><span class="sec-no">尾</span>' +
                            html.escape(plain) + '</h2>')
                continue
        if H3_LEAD.match(plain) and typ != "unordered-list-item" and typ != "ordered-list-item":
            body.append("<h3>" + html.escape(plain) + "</h3>")
            continue
        if plain:
            body.append("<p>" + inline_html(b, em) + "</p>")
    close_list()
    return "\n".join(body), toc, (article.get("title") or "").strip(), omitted


def render_short(data, work_dir, manifest):
    all_lines = [l.strip() for l in (data["tweet"].get("text") or "").splitlines() if l.strip()]
    omit_terms = identity_terms(data)
    lines = [l for l in all_lines if not mentions_identity(l, omit_terms)]
    omitted = len(all_lines) - len(lines)
    body, toc = [], []
    lead_lines = lines[:2]
    body.append('<div class="lead">' + "".join("<p>" + html.escape(x) + "</p>" for x in lead_lines) + "</div>")
    rest = lines[2:]
    i = 0
    while i < len(rest):
        line = rest[i]
        m = re.match(r"^([一二三四五六七八九十]+)、\s*(.+)$", line)
        if m or line.startswith("写在最后"):
            if m:
                no, label = m.group(1), m.group(2)
            else:
                no, label = "尾", line.split("：", 1)[-1]
            toc.append((no, label))
            body.append('<h2 id="sec-' + no + '"><span class="sec-no">' + no +
                        '</span>' + html.escape(label) + '</h2>')
            i += 1
            continue
        if H3_LEAD.match(line) and not URL_LINE.match(line):
            # Group heading + description + URL into a project card when applicable
            card = ['<div class="proj-card"><div class="proj-head"><span class="proj-name">' +
                    html.escape(line) + '</span></div>']
            i += 1
            if i < len(rest) and not H3_LEAD.match(rest[i]) and not URL_LINE.match(rest[i]):
                card.append('<p class="proj-desc">' + html.escape(rest[i]) + "</p>")
                i += 1
            if i < len(rest) and URL_LINE.match(rest[i]):
                card.append('<p class="proj-url">' + link_line(rest[i]) + "</p>")
                i += 1
            card.append("</div>")
            body.append("".join(card))
            continue
        if "→" in line and len(line) < 120:
            body.append('<div class="flow-line">' + html.escape(line) + "</div>")
            i += 1
            continue
        if line.startswith("「") and line.endswith("」"):
            body.append('<div class="dialogue">' + html.escape(line) + "</div>")
            i += 1
            continue
        if URL_LINE.match(line):
            if body and body[-1].startswith("<p>"):
                body.append('<p class="proj-url">' + link_line(line) + "</p>")
            else:
                body.append('<p class="proj-url">' + link_line(line) + "</p>")
            i += 1
            continue
        if line.endswith("？"):
            qs = []
            while i < len(rest) and rest[i].endswith("？"):
                qs.append(rest[i]); i += 1
            if len(qs) >= 2:
                body.append('<ul class="question-list">' +
                            "".join("<li>" + html.escape(q) + "</li>" for q in qs) + "</ul>")
            else:
                for q in qs:
                    body.append("<p>" + html.escape(q) + "</p>")
            continue
        body.append("<p>" + html.escape(line) + "</p>")
        i += 1
    return "\n".join(body), toc, (lines[0] if lines else "离线阅读版"), omitted


def link_line(url):
    if "x.com/" in url or "twitter.com/" in url:
        return '<span class="ref-note">延伸阅读</span>'
    return ('<a href="' + html.escape(url, quote=True) +
            '" target="_blank" rel="noopener noreferrer">' + html.escape(url) + "</a>")


def source_texts(data):
    tweet = data["tweet"]
    article = tweet.get("article")
    if article:
        return [(b.get("text") or "").strip() for b in article["content"]["blocks"]
                if (b.get("text") or "").strip()]
    return [l.strip() for l in (tweet.get("text") or "").splitlines() if l.strip()]


def masked_fragments(data):
    """In-body X/Twitter link labels intentionally replaced by a neutral note."""
    article = data["tweet"].get("article")
    if not isinstance(article, dict):
        return []
    em = entity_map_of(article)
    frags = []
    for b in article["content"]["blocks"]:
        for er in b.get("entityRanges") or []:
            ent = em.get(er.get("key")) or em.get(str(er.get("key")))
            if ent and ent.get("type") == "LINK":
                u = (ent.get("data") or {}).get("url", "")
                if "x.com/" in u or "twitter.com/" in u:
                    off, ln = er.get("offset", 0), er.get("length", 0)
                    frags.append((b.get("text") or "")[off:off + ln])
    return [f for f in frags if f]


def text_present(norm, plain, masked):
    if norm in plain:
        return True
    if not masked:
        return False
    parts = [norm]
    for frag in masked:
        nxt = []
        for part in parts:
            nxt.extend(x for x in part.split(frag) if x.strip())
        parts = nxt
    return bool(parts) and all(p.strip() in plain for p in parts)


def verify(doc, data):
    for term in forbidden_strings(data):
        if term in doc:
            raise RuntimeError("Privacy rule violated: output contains " + repr(term))
    if re.search(r'<img[^>]+src="https?://', doc):
        raise RuntimeError("Offline rule violated: external <img> src found")
    stripped = re.sub(r"<style>.*?</style>|<script>.*?</script>", "", doc, flags=re.S)
    plain = html.unescape(re.sub(r"<[^>]+>", "", stripped))
    plain = re.sub(r"\s+", " ", plain)
    omit_terms = identity_terms(data)
    masked = masked_fragments(data)
    missing = []
    for txt in source_texts(data):
        if mentions_identity(txt, omit_terms):
            continue
        norm = re.sub(r"\s+", " ", txt)
        if text_present(norm, plain, masked):
            continue
        m = re.match(r"^([一二三四五六七八九十]+)、\s*(.+)$", norm)
        if m and text_present(m.group(2), plain, masked):
            continue
        missing.append(norm[:80])
    if missing:
        raise RuntimeError("Text completeness check failed; missing " + str(len(missing)) +
                           " block(s):\n  " + "\n  ".join(missing[:8]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--work-dir", required=True, help="directory with raw.json and images")
    ap.add_argument("--output", required=True, help="output HTML path")
    ap.add_argument("--title", help="override document title")
    ap.add_argument("--theme", default="warm", choices=THEMES,
                    help="visual theme (default: warm)")
    ap.add_argument("--embed-fonts", action="store_true",
                    help="subset and embed OFL fonts for cross-device consistency")
    ap.add_argument("--fonts-dir", default=FONTS_DIR,
                    help="directory with bundled OFL woff2 fonts")
    args = ap.parse_args()

    with open(os.path.join(args.work_dir, "raw.json"), encoding="utf-8") as f:
        data = json.load(f)
    manifest = {}
    mpath = os.path.join(args.work_dir, "manifest.json")
    if os.path.exists(mpath):
        with open(mpath, encoding="utf-8") as f:
            manifest = json.load(f)

    is_article = isinstance(data["tweet"].get("article"), dict)
    body, toc, derived_title, omitted = (render_article(data, args.work_dir, manifest)
                                         if is_article else render_short(data, args.work_dir, manifest))
    title = args.title or derived_title or "离线阅读版"
    if mentions_identity(title, identity_terms(data)):
        raise RuntimeError("Title contains author identity; use --title to override")
    cover = os.path.join(args.work_dir, "cover.jpg") if manifest.get("cover") else ""
    hero = ('<div class="hero"><img src="' + read_b64(cover) + '" alt="题图"></div>\n'
            if cover and os.path.exists(cover) else "")

    # Themes are emitted before base CSS so that the base @media print
    # override (equal specificity on body[data-theme]) always wins.
    theme_css = open(THEMES_PATH, encoding="utf-8").read() if args.theme != "warm" else ""
    css = theme_css + "\n" + open(CSS_PATH, encoding="utf-8").read()
    css += ("\n.ref-note { color: var(--muted); font-style: italic; font-size: 13px; }\n")
    js = open(JS_PATH, encoding="utf-8").read()
    toc_html = "\n".join('<a href="#sec-' + no + '" class="toc-link"><span class="toc-n">' + no +
                         '</span><span>' + html.escape(label) + '</span></a>' for no, label in toc)
    stats = str(len(toc)) + " 个章节 · 离线单文件"

    doc = '''<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>''' + html.escape(title) + '''</title>
<style>''' + css + '''</style>
</head>
<body data-theme="''' + args.theme + '''">
<div class="progress" id="progress"></div>
<header class="topbar">
  <button class="menu-btn" id="menuBtn" type="button">目录</button>
  <span class="brand">离线阅读</span>
  <span class="crumb">''' + html.escape(title) + '''</span>
  <span class="badge">离线单文件版</span>
</header>
<div class="layout">
  <nav class="toc" id="toc" aria-label="文章目录">
    <p class="toc-title">目录 · ''' + str(len(toc)) + ''' 节</p>
    ''' + toc_html + '''
  </nav>
  <main class="article">
    ''' + hero + '''
    <h1>''' + html.escape(title) + '''</h1>
    <div class="meta"><span>''' + html.escape(stats) + '''</span><span>无需联网阅读</span></div>
    ''' + body + '''
    <footer><p>本文为个人离线阅读整理，正文中的外部资源链接照常保留；离线状态下仅作文本参考。</p></footer>
  </main>
</div>
<div class="lightbox" id="lightbox"><img id="lightboxImg" src="" alt="放大查看"></div>
<script>''' + js + '''</script>
</body>
</html>
'''
    verify(doc, data)
    font_stats = None
    if args.embed_fonts:
        doc, font_stats = embed_fonts.inject_fonts(doc, args.fonts_dir)
        embed_fonts.verify_embedded(doc, forbidden_strings(data))
    out_dir = os.path.dirname(os.path.abspath(args.output))
    if out_dir:
        os.makedirs(out_dir, exist_ok=True)
    with open(args.output, "w", encoding="utf-8") as f:
        f.write(doc)
    extra = ("; fonts=" + str(font_stats["faces"]) + " faces / " +
             str(round(font_stats["font_bytes"] / 1024)) + "KB woff2") if font_stats else ""
    print("OK", args.output, os.path.getsize(args.output), "bytes;",
          "theme=" + args.theme + ";", len(toc), "sections;",
          omitted, "identity paragraph(s) omitted;",
          "privacy and text checks passed" + extra)


if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("ERROR:", exc, file=sys.stderr)
        sys.exit(1)
