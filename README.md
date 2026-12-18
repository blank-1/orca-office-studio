# Office Studio for Orca（中文 / English）

在 Orca 标签页内离线查看并编辑 PowerPoint（`.pptx`、`.pptm`、`.ppsx`、`.potx`）、Word（`.docx`、`.docm`）和 Excel（`.xlsx`、`.xlsm`）文件，无损保存 OOXML。

本仓库基于 [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) v0.3.0，增加了 **中文 / English 界面切换** 与 **WPS 风格工具栏图标化优化**。界面默认跟随 Orca 语言（`zh` → 中文，其他 → English），也可在工具栏语言下拉框中手动切换，选择会持久化保存。

View and edit PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`), Word (`.docx`, `.docm`), and Excel (`.xlsx`, `.xlsm`) files directly inside Orca tabs with lossless OOXML saving. Also includes a PDF reader, a lightweight XMind editor, an official draw.io viewer/mxGraph editor, an Excalidraw viewer and a Markdown editor with live preview.

This fork adds a **Chinese / English UI switch** and **WPS-style SVG toolbar icons**. The UI follows Orca's locale (`zh` → Chinese, otherwise English) and can be switched manually from the language dropdown in the toolbar; the preference is persisted.

## 本地化说明 / Localization

- 支持中文、English 即时切换，不重新加载文档、不丢失编辑状态。
- 覆盖 PPTX / DOCX / XLSX 工具栏、保存状态、搜索、备注、提示与默认插入文本。
- PPTX / DOCX / XLSX 工具栏统一采用 WPS 风格 SVG 图标：撤销/重做、对齐、文字/填充/线条颜色、列宽/行高、插入/删除行列、分布与层级、复制/删除、查找/保存、大纲等。
- 修复窄宽度下文字竖排/换行问题；仅翻译编辑器 UI，不改写文档正文内容。
- PDF / XMind / Draw.io / Excalidraw / Markdown 查看与编辑器同样支持中文 / English 即时切换。

## 支持的格式 / Supported formats

| 格式 / Format | 扩展名 / Extensions | 能力 / Capability | 优先级 / Priority |
| --- | --- | --- | --- |
| Office | `.pptx .pptm .ppsx .potx .docx .docm .xlsx .xlsm` | 离线编辑、无损保存 / edit & lossless save | default |
| Markdown | `.md .markdown .mdown .mkd .mdx` | 源码编辑 + 实时预览（标题、列表、任务、引用、代码块、GFM 表格、链接、内联 data: 图片预览/外链占位）；任务复选框点击回写源码、Tab/Shift+Tab 缩进、列表回车续行、分栏滚动同步、分栏/编辑/预览，自动保存 / edit + live preview with interactive tasks, tables, data-image previews and split scroll sync | option |
| PDF | `.pdf` | 只读阅读（内置 pdf.js，懒加载渲染、翻页、缩放、可选中复制文本层、全文搜索高亮与匹配跳转、PDF 书签/目录跳转；PageUp/PageDown 翻页，Ctrl+F 搜索，Ctrl+±/0 缩放） / read-only viewer with selectable text layer, full-text search highlighting and outline bookmarks | option |
| XMind | `.xmind` | 轻量编辑：新增子/同级主题（Tab/Enter）、重命名（F2）、删除、编辑备注、填充色/无填充、同级上移/下移（Alt+↑/↓）、升级/降级缩进（Alt+Shift+←/→）、空格折叠、撤销/重做、折叠/展开、新增/重命名/删除画布、保存 `content.json`；旧版 `content.xml` / 裸 XML 只读 / lightweight editor for `content.json`; legacy XML read-only | default |
| Draw.io | `.drawio .dio` | 官方 draw.io 查看器渲染 + mxGraph 编辑：拖动/缩放、双击编辑文字、新增矩形/文本/连线、复制/粘贴（Ctrl+C/V）/Ctrl+D 复制/删除、填充/边框/文字颜色、椭圆/菱形/圆角/直角形状预设、对齐/分布、撤销/重做、新增/重命名/删除页面、保存 / official viewer rendering + mxGraph editing with internal clipboard, stroke color and shape presets | default |
| Excalidraw | `.excalidraw .excalidraw.json` | 只读画板（矩形/椭圆/菱形/线/箭头/文本/手绘/图片，缩放；**需要编辑请安装官方 Excalidraw 插件**） / read-only viewer (use the official Excalidraw plugin for editing) | option |

> Markdown 与 PDF 在 Orca 中已有原生编辑器，本插件以 `option` 优先级注册，可在文件视图切换中选择本插件；XMind 轻量编辑与 Draw.io（官方 draw.io 查看器 + mxGraph 编辑）为 `default`；Excalidraw 查看器为 `option`，编辑使用官方 Excalidraw 插件。

## Features

### PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`)
- **WYSIWYG Canvas**: Click to select, drag with center snap guides, 8-handle resize, arrow-key nudge (`Shift+Arrow`), and cross-slide copy/paste (`Ctrl/Cmd+C`, `Ctrl/Cmd+V`).
- **Rich Insert Tools**: Text boxes, 10 preset shapes (rectangle, rounded rect, ellipse, triangle, diamond, arrows, chevron, hexagon), connector arrows, 3×3 tables (with add/delete row & column), and local image embedding.
- **Formatting & Backgrounds**: Font family, size, bold, italic, underline, strikethrough, bullets, horizontal & vertical alignment, text/fill/stroke colors, fill opacity, stroke width & dash style, rotation, z-order, slide centering, and slide background color.
- **Slides & Presentation**: Thumbnail rail (add, reorder, duplicate, hide, delete), speaker notes editor, find (`Ctrl/Cmd+F`), presentation mode (`F5`), and Undo/Redo (`Ctrl/Cmd+Z`).
- **Large Deck Ready**: Uses cached Blob URLs instead of base64 HTML inlining, avoiding markup size blowup on image-heavy presentations.

### Word (`.docx`, `.docm`)
- **Document View & Outline**: Heading-based TOC sidebar, style inheritance from `word/styles.xml`, embedded images, and tables.
- **Lossless Editing**: Double-click any paragraph or table cell to edit inline; switch heading styles (`Normal`, `Heading 1/2/3`), font size, bold/italic/underline, alignment, text color; insert/delete paragraphs, tables, and table rows.

### Excel (`.xlsx`, `.xlsm`)
- **Multi-Sheet Grid & Formula Bar**: Sheet tabs (switch, add, double-click rename, delete), merged cells, cell styles/number formatting, and `fx` formula bar.
- **Cell & Formula Editing**: Edit text, numbers, booleans, and formulas (`=SUM(...)`, `=AVERAGE(...)`, `=MIN(...)`, `=MAX(...)`, `=COUNT(...)`, arithmetic) with live preview, row insert/delete, cross-sheet find (`Ctrl/Cmd+F`), and Undo/Redo.

## Installation

In Orca Desktop (**Settings → Plugins**) or via CLI:

```bash
orca plugin install https://gitee.com/blank-1/orca-office-studio.git
```

如需从源码目录本地安装：

```bash
orca plugin install /path/to/orca-office-studio
```

To update an existing installation:

```bash
orca plugin update local.office-studio
```

## 文本格式入口 / Text entry pages

Orca 对 `contentKind: "text"` 的文档不传 `fileType`，因此 Draw.io / Excalidraw / Markdown 使用独立入口页 `editor/drawio.html`、`editor/excalidraw.html`、`editor/markdown.html`（各自设置 `window.__OFFICE_FORMAT__`），其余二进制格式共用 `editor/index.html`。

## Development & Tests

```bash
node --test index.test.mjs
orca plugin validate . --json
orca plugin check . --json
```

## License

MIT. Based on [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) (MIT). Bundles [JSZip](https://stuk.github.io/jszip/) (MIT), [PDF.js](https://github.com/mozilla/pdf.js) (Apache-2.0, see `editor/vendor/pdfjs/LICENSE`) and the official [draw.io](https://github.com/jgraph/drawio) viewer/static bundle, stencils and default stylesheet (Apache-2.0, see `editor/vendor/drawio/LICENSE`).
