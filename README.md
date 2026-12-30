# x-to-offline-html

把 X/Twitter 长文或短推整理为**单文件离线 HTML**，并可继续导出 **Word（.docx）与 PDF** 的 WorkBuddy 技能。

## 功能

- 取回 X Article（DraftJS blocks）与普通短推的原文及配图，按正文阅读顺序排列图片。
- 全部图片以 base64 内嵌，样式与脚本同文件，断网可完整阅读。
- 四套可选主题：`warm`（默认浅色暖调）、`editorial`（杂志编辑/衬线）、`cards`（卡片网格）、`night`（深色夜读）；各主题有独立字体组合与字号梯度，统一支持侧栏目录、阅读进度、提示词一键复制、图片点击放大与浅色打印样式。
- 字体优化：默认仅用系统字体，按 macOS / Windows / Linux 排布中文回退顺序（苹方→等线→微软雅黑→思源），区分标题、正文与等宽代码字体；中文左对齐配合严格断行，避免中英混排段落两端对齐造成的字距失衡；Word 导出同步采用等线正文、微软雅黑标题、Consolas 代码与 Segoe UI 西文。
- 可选内嵌子集字体：`--embed-fonts` 按当前文章实际用到的字符，对内置 SIL OFL 1.1 开源字体（思源黑体、思源宋体、JetBrains Mono）做 WOFF2 子集化并 base64 内嵌，跨设备呈现一致；短推约 +0.2 MB、长文约 +0.7–1.0 MB。
- 自动隐藏原帖链接与作者信息，正文中的第三方外部资源链接照常保留。
- 生成后自动执行三项校验：隐私扫描、离线扫描、原文逐块完整性比对。
- 一键导出**原生 Word**：`Heading 1/2` 等内置样式、可更新自动目录、页眉标题与页码页脚，直接在 Word 中继续编辑排版。
- 提供目录批量导出：自动跳过含原帖链接或作者署名的旧文件并给出原因，支持汇总 CSV 与一次 Word COM 会话批量更新目录。
- 提供独立批量目录刷新脚本：对既有 `.docx` 刷新目录域与页码，或按实际标题深度自动补插目录。
- 支持从同一原生 Word 内核导出 PDF，图片一并嵌入，自动校验文件体积与图片数量。

## 目录

```
SKILL.md                 技能说明与工作流
scripts/fetch_x.py       取文、图片排序与下载
scripts/build_html.py    离线 HTML 渲染与校验
scripts/export_word.py   一键导出原生 Word（样式/目录/页眉页脚）
scripts/export_word_batch.py  目录批量导出 + 隐私过滤 + CSV 汇总
scripts/update_toc_batch.py   既有 DOCX 批量刷新/补插目录
scripts/export_docs.py   HTML 导出 Word + PDF
assets/template.css      变量驱动的基础视觉样式与打印样式
assets/themes.css        editorial / cards / night 主题扩展
assets/template.js       目录、进度、复制、放大交互
assets/fonts/            内置 OFL 开源字体与授权文件（仅 --embed-fonts 使用）
scripts/embed_fonts.py   按文内字符子集化并内嵌 WOFF2 字体
references/format-notes.md  X 内容结构与排坑备注
```

## 安装

作为 WorkBuddy 用户级技能使用：

```bash
git clone https://github.com/kete2026/x-to-offline-html.git ~/.workbuddy/skills/x-to-offline-html
```

或在项目内共享：复制到 `<workspace>/.workbuddy/skills/x-to-offline-html/`。

## 用法

```bash
python scripts/fetch_x.py "https://x.com/<user>/status/<id>" --out-dir ./work
python scripts/build_html.py --work-dir ./work --output "./离线阅读版.html" --theme editorial --embed-fonts
python scripts/export_word.py "./离线阅读版.html"
python scripts/export_word_batch.py
python scripts/export_docs.py --html "./离线阅读版.html" --out-dir ./export --formats docx,pdf
```

`build_html.py` 的 `--theme` 可选 `warm`（默认）、`editorial`、`cards`、`night`；非 `warm` 主题会把对应 CSS 与 `<body data-theme="...">` 一并写入同一 HTML 文件。加上 `--embed-fonts` 则同时按文内字符子集化并内嵌 OFL 字体；`--fonts-dir` 可指定字体资产目录。主题与内嵌字体只影响网页阅读，导出 Word / PDF 仍沿用系统字体与固定浅色排版。

`export_word.py` 只传 HTML 路径即可在同目录生成同名 `.docx`；可选 `--output`、`--no-toc`、`--no-update-fields`。

`export_word_batch.py` 默认扫描 `G:/AI教育网页版/` 并在同级生成同名 `.docx`，可用 `--dir`、`--out-dir`、`--pattern`、`--report <csv>`、`--allow-private`、`--no-toc`、`--no-update-fields` 调整；默认跳过含原帖链接或作者署名的旧文件并列出原因。

`update_toc_batch.py` 默认扫描 `G:/AI教育网页版/` 与 `G:/AI教育PDF/` 根目录的 `*.docx`（非递归），刷新已有目录域，或为含标题样式但无目录域的文档按实际深度补插目录；可用 `--dir`（可重复）、`--pattern`、`--report <csv>`、`--no-update-fields`、`--dry-run` 调整。

`export_docs.py` 的 `--formats` 可选 `docx`、`pdf` 或 `docx,pdf`（默认两者），`--base-name` 可指定导出文件名。

依赖：Python 3.9+、PATH 中的 `curl`、联网访问 fxtwitter API 与图片代理。`--embed-fonts` 另需 `fonttools` 与 `brotli`。文档导出另需 `python-docx`、`Pillow`；Windows 上通过 Word / WPS COM 预更新目录并生成 PDF，其他平台可用 PATH 中的 LibreOffice `soffice` 生成 PDF（目录域在 Word 打开时更新）；PDF 页数在 `pdfinfo` 可用时一并输出。

## 规则与限制

- 成品中不包含原帖链接、账号、作者姓名与简介；站内引用链接渲染为中性提示。
- 正文内第三方链接（如 GitHub 仓库）属于内容本身，按原文保留；离线状态下链接本身不可用。
- 默认模式仅调用读者设备已安装的系统字体，不同操作系统按字体栈回退，字面细节存在正常差异；`--embed-fonts` 模式内嵌的是 SIL OFL 1.1 授权字体子集，HTML 内保留版权与许可声明，不得用于再分发字体本体。
- 技能仅提供排版与取文工具。生成的 HTML 含第三方文章、提示词与配图，版权归原权利人所有，建议仅限个人离线阅读；公开分发或商用前请取得授权。
- fxtwitter 与 weserv 属外部服务，可能变更或限流；接口失效时脚本会明确报错，不会生成残缺内容。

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
