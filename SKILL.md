---
name: x-to-offline-html
description: Convert an X/Twitter long article or short post into a single self-contained offline HTML reader with embedded images, selectable visual themes and tuned CJK/Latin typography (warm, editorial, cards, night), optional embedded subset OFL fonts for cross-device consistency, sidebar table of contents, copyable prompt blocks, image zoom, and print styles, and optionally export it to Word (.docx) and PDF. Strip the original post URL and author identity while preserving external resource links inside the body. Use when the user asks to turn an X link into an offline HTML page, 离线版 HTML, 离线网页, 同款离线网页, or export one to PDF/Word.
agent_created: true
---

# X 长文转单文件离线 HTML

## Purpose

Produce one `.html` file that opens offline with all images embedded as base64, selectable typography themes, and complete source text. Original post links and author identity are removed from the output; external resource links that belong to the article body (for example GitHub repository URLs) stay intact.

## When to use

- The user provides an `x.com/.../status/<id>` link and asks for an offline HTML version.
- The user asks for "同款离线 HTML" or wants an existing offline reader layout reused for another post.
- Both X Articles (long form, DraftJS blocks) and plain short posts are supported.
- The user wants a PDF or Word version of an already generated offline HTML reader.

## Workflow

1. Fetch source content and images into a temporary work directory:

   ```bash
   python scripts/fetch_x.py "<x-status-url>" --out-dir "<work-dir>"
   ```

   The script saves `raw.json`, `manifest.json`, `cover.jpg` (when present), and `read-N.jpg` files in reading order. It fails loudly when an image cannot be downloaded as a valid JPEG.

2. Compile the offline HTML:

   ```bash
   python scripts/build_html.py --work-dir "<work-dir>" --output "<output>.html"
   ```

   Optional `--title "..."` overrides the derived document title. Optional `--theme <name>` selects the visual theme: `warm` (default, light warm paper), `editorial` (serif magazine), `cards` (cool blue card grid), `night` (dark reading). Only the selected theme's CSS and `<body data-theme="...">` are emitted, so the file stays a single self-contained HTML.
   Optional `--embed-fonts` subsets the bundled SIL OFL 1.1 fonts (`Noto Sans SC`, `Noto Serif SC`, `JetBrains Mono`) to the exact codepoints used in the generated page and injects five base64 WOFF2 `@font-face` rules, giving identical rendering across devices at roughly +0.2–1.0 MB per file. Use `--fonts-dir` to point at a different font asset directory.

3. Optional: one-click export to a native Word document next to the HTML:

   ```bash
   python scripts/export_word.py "<output>.html"
   ```

   Produces `<output>.docx` with native `DocTitle` / `Heading 1` / `Heading 2` / list styles, an updatable Table of Contents field, header with the document title, and a `PAGE` field footer. Use `--output` to choose a path, `--no-toc` to omit the TOC, `--no-update-fields` to skip pre-updating fields via Word COM.

4. Optional: export both `.docx` and `.pdf` from the same native Word core:

   ```bash
   python scripts/export_docs.py --html "<output>.html" --out-dir "<export-dir>" --formats docx,pdf
   ```

   `--base-name` overrides the output filename stem. PDF is rendered from the native `.docx` via Word COM on Windows (or LibreOffice `soffice --headless` elsewhere). Both scripts verify file existence, size ≥ 2000 bytes, and embedded image count; `export_docs.py` reports PDF page count when `pdfinfo` is available. Any conversion failure exits non-zero.

5. Optional: batch-export a directory of offline HTML files when requested:

   ```bash
   python scripts/export_word_batch.py
   ```

   Defaults to `G:/AI教育网页版/` (non-recursive `*.html`), writing `<stem>.docx` next to each source HTML. Legacy files containing original post URLs or author signatures (`作者：`, `来源：`, `x.com/<handle>/status/...`) are skipped with explicit reasons; `--allow-private` overrides this filter. Supports `--dir`, `--out-dir`, `--pattern`, `--report <csv>`, `--no-toc`, `--no-update-fields`. TOC fields are pre-updated in one shared Word COM session with per-file retry.

6. Optional: refresh (or insert) TOC fields in existing `.docx` files without re-exporting from HTML:

   ```bash
   python scripts/update_toc_batch.py
   ```

   Defaults to non-recursive `*.docx` in `G:/AI教育网页版/` and `G:/AI教育PDF/`. Files with an existing TOC field get `TablesOfContents.Update()` and `Fields.Update()`; files with Heading styles and no TOC field get one inserted before the first body heading at the document's actual heading depth (`1-N`, max 3), then refreshed. Supports repeatable `--dir`, `--pattern`, `--report <csv>`, `--no-update-fields`, `--dry-run`.

7. Deliver the generated file(s). Remove the temporary work directory after confirming success.

## Hard rules

- Never include the original post URL, account handle, author name, or author bio anywhere in the HTML. `build_html.py` omits body paragraphs containing author identity and replaces in-body X/Twitter links with a neutral "延伸阅读" note, then enforces a full-document scan that exits non-zero on any hit. The omission count is printed in the build log.
- Never leave external `<img src="http...">` references. All images must be embedded as `data:image/jpeg;base64,...`.
- Verify that every source text block or non-empty line appears in the rendered plain text. `build_html.py` performs this check automatically; do not bypass a failure.
- Keep the visual system defined in `assets/template.css`, `assets/themes.css`, and `assets/template.js`; theme overrides must preserve sidebar TOC, progress bar, prompt copy buttons, lightbox zoom, and light print styles. Default builds use system font stacks only; `--embed-fonts` may embed subsets of the bundled SIL OFL 1.1 fonts with the copyright/license notice preserved. Never embed proprietary OS fonts (DengXian, Microsoft YaHei, SimSun). Keep CJK/Latin and monospace separation aligned between HTML and `export_word.py`. Add only section-specific rules when a post needs them.
- Generated files contain third-party article text and images. Limit personal use; obtain the author's permission before publishing or commercial redistribution.

## 免责声明与使用约束

`x-to-offline-html` 仅提供 X/Twitter 内容的取文、离线排版、字体子集化及 Word/PDF 导出等技术服务。使用者在使用本技能及其生成物时，须遵守中华人民共和国法律法规与相关平台服务条款，并自行承担相应法律责任。

### 明确禁止的行为

1. **不得侵权**：本技能取回并整理的正文、配图、提示词与代码，其著作权及其他合法权益归原权利人所有。未经权利人许可，不得将生成物用于公开传播、商用、再分发、篡改署名或去除权利管理信息；个人离线阅读之外的用途均须事先取得授权。内置字体依据 SIL OFL 1.1 授权提供，不得单独再分发字体文件，亦不得移除文件内的版权与许可声明。
2. **不得损害国家安全**：不得利用本技能制作、整理或传播涉及国家秘密、危害国家安全、破坏国家统一、泄露敏感信息的内容。
3. **不得造谣**：不得利用本技能编造、篡改、断章取义或扩散虚假信息，不得借此生成误导性材料损害他人合法权益或扰乱社会秩序。
4. **不得损害国家利益**：不得利用本技能从事损害国家利益、社会公共利益的内容加工与传播活动。

### 责任界定

生成物中的观点与事实由内容原作者负责；对原文进行截取、整理、再加工或对外传播所产生的内容责任，由使用者承担。本技能按现状提供，不对第三方接口（fxtwitter、图片代理）的可用性、原文真实性及生成物的适用性作保证。

本声明与现行法律法规不一致的，以法律法规为准。

## Dependencies and failure handling

- Python 3.9+ and `curl` on PATH. `--embed-fonts` additionally requires `fontTools` with `brotli` (`python -m pip install fonttools brotli`). If unavailable, report the failure rather than silently falling back to system fonts.
- Source retrieval uses `https://api.fxtwitter.com/<handle>/status/<id>`. If that endpoint is unreachable, report the failure rather than inventing article text.
- Image downloads go through `https://images.weserv.nl/?url=<full original image URL>` with `&w=1280&output=jpg&q=82` first and a parameter-free fallback. Keep `https://` in the `url` value; stripping it intermittently triggers upstream HTTP 520 errors.
- When the post has no cover or inline images, the compiler omits the hero and figure blocks cleanly.
- Native Word generation requires `python-docx` (with `lxml`) and `Pillow` for image normalization. On Windows, Word / WPS COM (`Word.Application`) is used to pre-update the TOC field and to render PDF; on other platforms LibreOffice (`soffice`) handles PDF and the TOC field updates on open via `w:updateFields`. PowerShell is invoked with `-NoProfile -NonInteractive -ExecutionPolicy Bypass`; a COM failure is reported explicitly.
- Inline SVG figures (rare) are rendered as a shaded "流程图（文字版）" box from their `<text>` nodes; base64 raster images are all embedded at a page-safe width.

## Bundled resources

- `scripts/fetch_x.py`: API fetch, media ordering, image download and validation.
- `scripts/build_html.py`: article and short-post renderer, privacy enforcement, offline and completeness checks.
- `scripts/embed_fonts.py`: per-document OFL font subsetting and base64 `@font-face` injection.
- `assets/fonts/`: bundled SIL OFL 1.1 WOFF2 source fonts and `OFL-LICENSE.txt`; only used with `--embed-fonts`.
- `scripts/export_word.py`: one-click offline HTML → native Word (`.docx`) generator with styles, TOC, header/footer.
- `scripts/export_word_batch.py`: directory batch exporter with privacy filter, CSV summary and shared Word COM TOC update.
- `scripts/update_toc_batch.py`: TOC refresh / insertion for existing `.docx` files, shared Word COM session with per-file retry.
- `scripts/export_docs.py`: offline HTML → Word (`.docx`) + PDF exporter built on the same native Word core.
- `assets/template.css`: variable-driven base layout, CJK/Latin system font stacks, type scale, sidebar TOC, reading progress, prompt copy buttons, lightbox zoom, print styles.
- `assets/themes.css`: `editorial`, `cards`, and `night` theme overrides; `warm` is the base default.
- `assets/template.js`: reading progress, TOC highlighting, mobile TOC toggle, prompt copy, lightbox zoom.
- `references/format-notes.md`: X Article block/entity structure, proxy pitfalls, and validation notes.
