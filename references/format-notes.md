# X 内容结构与离线排版备注

## 1. fxtwitter 返回结构

`GET https://api.fxtwitter.com/<handle>/status/<id>` 成功时 `code == 200`，正文位于 `tweet`：

- `tweet.article`：X 长文（DraftJS 结构）。
  - `article.title`：标题。
  - `article.content.blocks[]`：`type` 常见值为 `unstyled`、`header-two`、`unordered-list-item`、`ordered-list-item`、`blockquote`、`atomic`。
  - `article.content.entityMap[]`：`key` 与 `blocks[].entityRanges[].key` 对应，类型有 `MARKDOWN`、`DIVIDER`、`MEDIA`、`LINK`、`TWEET`。
  - `inlineStyleRanges[]`：行内 `Bold` / `Italic`，按 `offset` + `length` 切片包装。
  - `article.media_entities[]`：`media_id` → `media_info.original_img_url`。正文图片顺序须遍历 `blocks` 中的 `MEDIA` 实体重新确定，`media_entities` 数组顺序与阅读顺序通常不同。
  - `article.cover_media.media_info.original_img_url`：封面图。
- 无 `article` 时为普通短推，正文在 `tweet.text`，按空行或换行分段。

## 2. 图片下载要点

- 直连 `pbs.twimg.com` 在部分网络环境 TLS 握手失败，统一走 `images.weserv.nl` 代理。
- `url` 参数保留完整 `https://` 前缀；省略协议时上游间歇返回 520。
- `&w=1280&output=jpg&q=82` 偶发 520，回退到不带尺寸参数的同一代理地址。
- 下载后校验文件头 `\xff\xd8\xff` 与体积，避免把代理 JSON 错误当作图片嵌入。

## 3. 呈现规则

- 隐藏原文链接、账号、作者姓名与简介；正文里含作者身份的段落整体省略，站内 `@` 与 `x.com` 链接渲染为中性「延伸阅读」，不带 `href`。完整性校验会排除这些按规则省略或替换的文本片段，并在构建日志报告省略段落数。
- 正文中的第三方外部资源链接（GitHub、官方文档等）按原文保留为可点击文本。
- 代码块统一使用 `.prompt-box` + `.copy-btn`，图注使用 `.article-figure`，分隔线使用 `.section-rule`。
- 所有图片以 base64 内嵌，页面无外部字体、脚本或图片请求。

## 4. 校验顺序

1. 隐私扫描：作者名、handle、简介、原帖 URL 及其去参数形式不得出现在输出中。
2. 离线扫描：不得存在 `<img src="http...">`。
3. 文本完整性：剥离 `style`、`script` 与标签后逐块比对；`h2` 的中文序号分隔符允许形式差异，其余要求逐字包含。
4. 任一校验失败直接报错退出，修复渲染逻辑后重跑，不做静默忽略。

## 5. 原生 Word / PDF 导出要点

- `export_word.py` 用 `python-docx` 直接生成文档，从 `<main class="article">` 提取正文，`h1 → DocTitle`、`h2 → Heading 1`、`h3 → Heading 2`，列表映射为 `List Bullet` / `List Number`；提示词框、引语、项目卡片用单格底纹表格承载，保持浅色暖调配色。
- 自动目录写入 `TOC \o "1-2" \h \z \u` 域并设置 `w:updateFields`；插入位置在首个 `.meta`/`.kicker` 之后或首个 `h2` 之前。Windows 下由 PowerShell 调 `Word.Application` 的 `TablesOfContents.Update()` 预填目录条目，WPS 文字兼容。
- 页眉为 `<h1>` 标题，页脚为 `PAGE` 域；DOCX 元数据中的 `author`、`last_modified_by`、`comments` 置空，避免引入署名。
- 图片以 `python-docx` 原生嵌入，宽度上限 15.4cm、高度上限 20cm。部分代理下载得到的 JPEG 以 `FF D8 FF DB` 开头（缺 JFIF 段），`python-docx` 会抛 `UnrecognizedImageError`；统一经 PIL 重编码为标准 JPEG 后再嵌入。
- 内联文本递归必须同时处理 `node.text`、子元素与 `node.tail`；行内标签边界的空格不能 `strip()`，只在段落两端修剪，否则会丢失空格并造成逐块完整性比对失败。`pre` 中的 `\n` 在 OOXML 中表现为 `<w:br/>`，比对文本时需将 `w:br`/`w:tab` 视为空格。
- 旧离线 HTML 存在未闭合 `<ul>` 或 `<figure>` 时，lxml 会把后续 `<p>`、`<h2>`、`<hr>`、`<footer>` 吞进该容器；渲染 `ul/ol` 与 `figure` 时需对非 `<li>`/非图片子节点递归调用块级渲染，避免内容丢失。
- 内联 SVG 无法由 `python-docx` 嵌入，且 Windows 缺少 cairo DLL 时 `cairosvg` 不可用；降级为带底纹的「流程图（文字版）」框，按文档顺序提取 `<text>` 节点。
- `export_docs.py` 复用同一原生 `.docx`，经 `Word.Application.ExportAsFixedFormat($Pdf, 17, ...)` 导出 PDF（跨平台回退 `soffice --headless --convert-to pdf`）。WPS 的 `ComputeStatistics(2)` 与真实页数不一致，页数改用 `pdfinfo` 读取。
- `export_word_batch.py` 默认扫描 `G:/AI教育网页版/` 非递归 `*.html`。隐私过滤基于 `<main class="article">` 与 `<head>` 的 title/meta：检测 `x.com/<handle>/status/<id>`、`x.com/<handle>`、`原文链接|原帖|作者：|来源：|@handle`，并排除 CSS 的 `@media` 等 at-rule；命中即跳过并输出原因，`--allow-private` 可放行。
- 批量目录更新使用一个 PowerShell 会话处理全部 `.docx` 的 `TablesOfContents.Update()` 与 `Fields.Update()`；WPS 在多文档连续处理中可能抛 COM 异常，对 `ERR=` 文件逐个用单文档会话重试，并通过检查是否存在 `toc 1` 样式段落确认更新成功。PowerShell 输出需设置 `[Console]::OutputEncoding = UTF8` 以免中文路径乱码。
- `update_toc_batch.py` 独立处理既有 `.docx`：以 `word/document.xml` 中的 `instrText` 匹配 `TOC \o/\h/\u` 判断目录域是否存在；补插时按实际 `Heading [1-9]` 最大层级动态写 `TOC \o "1-N"`（上限 3），否则固定 `1-2` 会漏掉 `Heading 3` 小标题。锚点需先跳过已有目录区与题头连续的 `Heading 1/2`（部分旧文档把标题设为 Heading 1），再取正文首个标题前插「目录」段落与 TOC 域。修改既有成品前建议先备份原文件。

## 6. 多主题排版要点

- `template.css` 为变量驱动的基础层（`:root` 定义 `--bg`、`--paper`、`--ink`、`--accent`、`--line`、`--radius`、`--font-head` 等），`themes.css` 仅以 `body[data-theme="..."]` 覆盖变量与少量局部样式；`warm` 不引入额外 CSS，保持原有浅色暖调。
- `build_html.py --theme` 采用 `choices`，非法值直接退出码 2。非 `warm` 主题把 `themes.css` 拼在 `template.css` **之前**：这样 `@media print` 中 `body[data-theme]` 的浅色覆盖与基础层同特异度且位置更靠后，印刷时胜出；打印块另需中和 `cards` 的蓝色渐变 `h2` 与 `editorial` 的首字下沉。
- 主题选择只影响 HTML 阅读体验，`export_word.py` / `export_docs.py` 不解析 CSS 变量，导出仍使用固定浅色 Word 配色。
- 主题 CSS 在隐私扫描范围内，不得写入作者名、handle 或原帖链接。

## 7. 字体与中英混排要点

- 字体全部来自系统字体栈，不内嵌二进制字体：`--font-sans` 顺序为 `PingFang SC → Hiragino Sans GB → DengXian → Microsoft YaHei → Noto Sans CJK SC → Source Han Sans SC → WenQuanYi Micro Hei → system-ui`；Windows 上正文首选等线（笔画更疏朗），标题用 `--font-head` 保持微软雅黑/苹方的实字重；`--font-serif` 在 Windows 明确列出 `SimSun / NSimSun` 兜底，避免落到未知默认衬线。
- 代码等宽栈 `--font-mono` 西文优先 `SFMono-Regular / Cascadia Mono / JetBrains Mono / Consolas`，中文回退正文无衬线；代码块设 `letter-spacing: 0`、`font-kerning: none`、`font-variant-ligatures: none`，保证提示词复制后字符对齐。
- 字号变量统一在 `:root`，正文 16.5px / 1.9，`h1` 28–40px、`h2` 23px、`h3` 18px；四套主题分别覆写：`editorial` 衬线 17px / 2.0、h1 32–46px、h2 26px；`cards` 16px / 1.85、h2 21px；`night` 17px / 1.95。打印时切回 10.5pt / 1.65 与 19pt / 14pt / 11.5pt，与 Word 导出尺度一致。
- 中文段落改为 `text-align: left` + `text-wrap: pretty` + `line-break: strict`，避免中英混排与含链接段落出现两端对齐的松散字距；不向文本节点注入窄空格，以免污染复制文本与 Word 导出逐块比对。
- `export_word.py` 通过 `set_rfonts` 分开写 `w:ascii`/`w:hAnsi` 与 `w:eastAsia`：正文 `DengXian + Segoe UI`，标题 `Microsoft YaHei + Segoe UI`，代码 `Consolas + DengXian`；Normal 行距 1.8、左对齐，标题 20 / 14.5 / 12pt，与网页层级对应。

## 8. 内嵌子集字体要点

- 仅内嵌 SIL OFL 1.1 授权字体：`assets/fonts/` 中的 `noto-sans-sc-400/700.woff2`、`noto-serif-sc-400/700.woff2`、`jetbrains-mono-latin-400.woff2` 与 `OFL-LICENSE.txt`。Windows 自带的等线、微软雅黑、宋体禁止随文件再分发，不可用于内嵌。
- `embed_fonts.py` 在最终 HTML 生成并通过隐私/离线/完整性校验之后运行：`collect_chars` 从剥离 `<style>`、`<script>` 与 `data:` 资源后的全文提取码点，并补入 JS 动态文案 `已复制请手动复制`；`fontTools.subset` 关闭布局特性与名称表，仅保留实际字符，5 个字重合计约 200–750 KB WOFF2（base64 约 +0.27–1.0 MB）。
- `@font-face` 使用独立族名 `XReader Sans` / `XReader Serif` / `XReader Mono`，`font-display: block`，`src` 一律为 `data:font/woff2;base64,...`；变量覆盖 `:root` 追加在基础 CSS 之后，从而同时作用于 `body[data-theme]` 的主题变量与 `@media print`。CSS 顶部保留 OFL 版权与许可注释。
- 注入后再跑 `verify_embedded`：确认 `@font-face` 全部为内嵌 data URI、禁止字符串仍为 0。Word 导出不读取这些 CSS 变量，仍使用系统字体。
