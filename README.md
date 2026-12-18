# Office Studio for Orca（中文 / English）

在 Orca 标签页内离线查看并编辑 PowerPoint（`.pptx`、`.pptm`、`.ppsx`、`.potx`）、Word（`.docx`、`.docm`）和 Excel（`.xlsx`、`.xlsm`）文件，无损保存 OOXML。

本仓库基于 [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) v0.3.0，增加了 **中文 / English 界面切换** 与 **WPS 风格工具栏图标化优化**。界面默认跟随 Orca 语言（`zh` → 中文，其他 → English），也可在工具栏语言下拉框中手动切换，选择会持久化保存。

View and edit PowerPoint (`.pptx`, `.pptm`, `.ppsx`, `.potx`), Word (`.docx`, `.docm`), and Excel (`.xlsx`, `.xlsm`) files directly inside Orca tabs with lossless OOXML saving.

This fork adds a **Chinese / English UI switch** and **WPS-style SVG toolbar icons** for PPTX, DOCX and XLSX. The UI follows Orca's locale (`zh` → Chinese, otherwise English) and can be switched manually from the language dropdown in the toolbar; the preference is persisted.

## 本地化说明 / Localization

- 支持中文、English 即时切换，不重新加载文档、不丢失编辑状态。
- 覆盖 PPTX / DOCX / XLSX 工具栏、保存状态、搜索、备注、提示与默认插入文本。
- PPTX / DOCX / XLSX 工具栏统一采用 WPS 风格 SVG 图标：撤销/重做、对齐、文字/填充/线条颜色、列宽/行高、插入/删除行列、分布与层级、复制/删除、查找/保存、大纲等。
- 修复窄宽度下文字竖排/换行问题；仅翻译编辑器 UI，不改写文档正文内容。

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
orca plugin install /path/to/office-studio-i18n
```

To update an existing installation:

```bash
orca plugin update local.pptx-studio
```

## Development & Tests

```bash
node --test index.test.mjs
orca plugin validate . --json
orca plugin check . --json
```

## License

MIT. Based on [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) (MIT). Bundles [JSZip](https://stuk.github.io/jszip/) (MIT).
