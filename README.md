# Office Studio for Orca（中文 / English）

在 Orca 标签页内离线查看并编辑 Office 文档，同时内置 Markdown、PDF、XMind、Draw.io 与 Excalidraw 视图。界面支持 **中文 / English** 即时切换，工具栏统一采用 WPS 风格 SVG 图标。

本仓库基于 [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) v0.3.0，在此基础上持续增强：
- 中英双语即时切换（持久化保存，不重载文档、不丢编辑状态）
- 统一的共享图标库与颜色控件；中文字符串有静态翻译回归测试
- PDF 文本层/搜索/书签阅读增强，XMind 轻量编辑，Draw.io 官方 viewer + mxGraph 编辑，Markdown 交互式预览

## 支持的格式 / Supported formats

| 格式 / Format | 扩展名 / Extensions | 能力 / Capability | 优先级 / Priority |
| --- | --- | --- | --- |
| Office | `.pptx .pptm .ppsx .potx .docx .docm .xlsx .xlsm` | 离线编辑、无损保存 OOXML / offline edit & lossless save | default |
| XMind | `.xmind` | 现代 `content.json` 编辑；旧版 XML 只读 / edit modern `content.json`; legacy XML read-only | default |
| Draw.io | `.drawio .dio` | 官方 viewer 渲染 + mxGraph 编辑、导出 / official viewer + mxGraph editing & export | default |
| Markdown | `.md .markdown .mdown .mkd .mdx` | 源码编辑 + 实时预览 / edit + live preview | option |
| PDF | `.pdf` | 只读阅读、文本层、搜索、书签 / read-only viewer with text layer, search & outline | option |
| Excalidraw | `.excalidraw .excalidraw.json` | 只读查看；编辑请安装官方 Excalidraw 插件 / read-only viewer; install official Excalidraw plugin to edit | option |

> Markdown 与 PDF 在 Orca 中已有原生编辑器，本插件以 `option` 优先级注册，可在文件视图切换中选择本插件。Excalidraw 完整编辑由官方插件承担（本机已使用 `local.excalidraw-local`），内置查看器为轻量只读。

## 功能详情

### PowerPoint（`.pptx` / `.pptm` / `.ppsx` / `.potx`）
- WYSIWYG 画布：点击选择、拖动与吸附参考线、8 手柄缩放、方向键微调（`Shift+方向键` 步长更大）、跨页复制粘贴。
- 插入：文本框、10 种预设形状、连接线、3×3 表格（增删行列）、本地图片嵌入。
- 格式：字体、字号、粗体/斜体/下划线/删除线、项目符号、水平/垂直对齐、文字/填充/线条颜色、填充透明度、线宽与虚线、旋转、层级、幻灯片居中、背景色。
- 幻灯片：缩略图栏（新增/排序/复制/隐藏/删除）、演讲者备注、查找（`Ctrl+F`）、演示（`F5`）、撤销/重做（`Ctrl+Z`）。
- 图片资源使用 Blob URL 缓存，图片密集的演示文稿不会把 HTML 标记膨胀到巨大。

### Word（`.docx` / `.docm`）
- 标题大纲侧栏、`word/styles.xml` 样式继承、嵌入图片、表格。
- 双击段落或单元格行内编辑；切换标题样式（Normal/H1–H3）、字号、粗体/斜体/下划线、对齐、文字颜色。
- 插入/删除段落、表格、表格行。

### Excel（`.xlsx` / `.xlsm`）
- 多工作表标签（切换/新增/双击重命名/删除）、合并单元格、单元格样式与数字格式、`fx` 公式栏。
- 编辑文本、数字、布尔值、公式（`=SUM(...)`、`=AVERAGE(...)`、`=MIN(...)`、`=MAX(...)`、`=COUNT(...)`、四则运算）并实时预览；增删行、跨表查找（`Ctrl+F`）、撤销/重做。

### Markdown
- 源码编辑 + 实时预览，支持 分栏 / 编辑 / 预览 三种视图，自动保存。
- 语法：标题、段落、粗体/斜体/删除线、行内代码、围栏代码块（语言标签）、GFM 表格（左/中/右对齐）、列表（嵌套与任务列表）、多行引用、链接、安全的 `<https://>` 自动链接。
- 任务列表复选框在预览中可点击并回写源码；`Tab` / `Shift+Tab` 缩进/反缩进；回车自动续写列表/任务列表。
- 图片：允许 `data:image/(png|jpeg|jpg|gif|webp);base64,...` 安全位图预览；SVG data URI、`javascript:`、畸形 URL 与代码里的图片语法保持文本占位；http(s) 图片以外链占位显示，由安全外链处理打开。
- 分栏视图编辑区 ↔ 预览区比例滚动同步；原始 HTML 始终转义，禁止脚本执行。

### PDF
- 内置离线 pdf.js，按滚动懒加载渲染，高 DPI 画布。
- **可选文本层**：页面文字可选中、复制，不是纯图片画布。
- **全文搜索高亮**：`Ctrl+F` 聚焦搜索框，匹配计数 `k / N`，Enter/Shift+Enter 或按钮上下跳转，Chrome `CSS.highlights` 精确高亮全部匹配与当前匹配，缩放重绘后自动恢复。
- **书签/目录**：解析 PDF outline，下拉跳转并随当前页同步。
- 缩放/适应宽度/适应页面；`PageUp/PageDown` 翻页，`Ctrl+Home/End` 首末页，`Ctrl+±` 缩放，`Ctrl+0` 适应宽度。

### XMind
- 现代 `.xmind`（ZIP + `content.json`）轻量编辑：新增子主题（`Tab`）、同级主题（`Enter`）、重命名（`F2` / 双击）、删除、编辑备注。
- 结构编辑：升级/降级缩进（`Alt+Shift+←/→`）、同级上移/下移（`Alt+↑/↓`）、空格折叠/展开、工具栏折叠/展开全部。
- 主题填充色 + 无填充重置，保留原 `style` 其他属性；画布（sheet）新增/重命名/删除（带确认）、撤销/重做、保存 `content.json`。
- **主题搜索**：`Ctrl+F` 或工具栏搜索框，跨当前/其他画布匹配标题与备注（大小写不敏感），计数、上下跳转、自动展开祖先并选中/滚动，命中节点高亮。
- 旧版 `content.xml` / 裸 XML 文件：只读查看与搜索、折叠。

### Draw.io（`.drawio` / `.dio`）
- 渲染使用官方 [draw.io](https://github.com/jgraph/drawio) `viewer-static` 查看器 + stencils + 默认样式（Apache-2.0，本地离线加载，无 iframe/外网）；编辑复用捆绑的 mxGraph 引擎。
- 编辑：选择/拖动/8 手柄缩放、双击圆形/HTML 标签编辑、新增矩形/文本、连线模式、Ctrl+D 复制、内部剪贴板 `Ctrl+C` / `Ctrl+V`（含选中顶点之间的边，ID/端点重映射、偏移、可撤销）、删除。
- 样式：填充色、文字色、边框色；椭圆/菱形/圆角矩形/直角矩形形状预设；多选对齐（左/中/右、顶/中/底）与水平/垂直分布。
- 页面：新增、重命名、删除（确认）、复制当前页面、上移/下移；保留原始 `mxGraphModel` 页面属性，缩放后保存为解压后的 mxfile。
- 导出：当前页 SVG / PNG（`window.orca.files.saveAs`，按钮按运行环境可用性启用）；PNG 以 2× devicePixelRatio 栅格化，导出文件名带页名，错误/成功通过工具栏提示显示。
- 撤销/重做由 mxGraph `mxUndoManager` 驱动；保存/自动保存由 Orca 编辑协议接管。

### Excalidraw（`.excalidraw` / `.excalidraw.json`）
- 内置轻量只读查看器（缩放、适应窗口）；完整编辑由已安装的官方 Excalidraw 插件提供。

## 键盘快捷键

| 场景 / Context | 快捷键 | 作用 |
| --- | --- | --- |
| 所有编辑器 | `Ctrl+S` | 交由 Orca 原生保存（`editor.flush`）并同步落盘 |
| 所有编辑器 | `Ctrl+Z` / `Ctrl+Shift+Z` | 撤销 / 重做（Markdown 由浏览器原生撤销） |
| Markdown | `Ctrl+B` / `Ctrl+I` | 加粗 / 斜体；`Tab` / `Shift+Tab` 缩进；Enter 续写列表 |
| PDF | `Ctrl+F` / `PageUp` `PageDown` / `Ctrl+±` / `Ctrl+0` | 搜索 / 翻页 / 缩放 / 适应宽度 |
| XMind | `Tab` / `Enter` / `F2` / `Space` / `Alt+↑↓` / `Alt+Shift+←→` | 子主题 / 同级 / 重命名 / 折叠 / 同级移动 / 升级降级 |
| XMind | `Ctrl+F` / `Enter` / `Shift+Enter` | 搜索主题与备注 / 下/上一个匹配 |
| Draw.io | `Ctrl+C` `Ctrl+V` `Ctrl+D` / `Delete` / `F2` | 复制粘贴 / 副本 / 删除 / 编辑文字 |
| Draw.io | `Ctrl+Z` / `Ctrl+Shift+Z` / `Esc` | 撤销 / 重做 / 取消连线模式 |

## 安装与升级

在 Orca Desktop（**Settings → Plugins**）安装，或使用 CLI：

```bash
orca plugin install https://gitee.com/blank-1/orca-office-studio.git
```

从源码目录安装：

```bash
orca plugin install /path/to/orca-office-studio
```

更新已安装版本：

```bash
orca plugin update local.office-studio
```

## 本地化、图标与主题

- `editor/i18n.mjs`：中文 / English 词典，默认跟随 Orca 语言（`zh*` → 中文，否则英文），可在工具栏语言下拉框切换并保存到插件存储。
- `editor/icons.mjs`：共享 16×16 SVG 图标库（自带 `width/height`、`fill="none"`、`stroke="currentColor"`），所有工具栏与颜色控件统一复用；图标颜色跟随主题，WPS 风格。
- 颜色控件统一为 `.toolbar-color`（填充/文字/边框色）；模态框统一为 `.editor-modal-*`。
- `i18n.test.mjs` 扫描所有编辑器静态中文 `title/placeholder/aria-label`，要求全部存在于英文词典。

## 架构与入口

- Orca 对 `contentKind: "text"` 文档不传 `fileType`，因此 Draw.io / Excalidraw / Markdown 使用独立入口页 `editor/drawio.html`、`editor/excalidraw.html`、`editor/markdown.html`（各自设置 `window.__OFFICE_FORMAT__`），各自加载所需 vendor 资源。
- 二进制 Office / PDF / XMind 共用 `editor/index.html` + `editor/main.mjs`。
- 插件 frame 运行在严格 CSP（离线，`connect-src 'self' data: blob:`，禁止 iframe/eval）；Draw.io 查看器/stencils 与 PDF.js 均本地打包。

## 开发与测试

```bash
node --test index.test.mjs
node --test markdown-extra.test.mjs markdown-blocks-extra.test.mjs drawio-extra.test.mjs xmind-search.test.mjs i18n.test.mjs
orca plugin test .
orca plugin validate . --json
orca plugin check . --json
```

测试覆盖：OOXML 模型往返读写、PPTX/DOCX/XLSX 编辑往返、Markdown 安全渲染/表格/任务/图片/嵌套块/自动链接、Draw.io 形状与剪贴板重映射、XMind 搜索、全插件静态 i18n 标题字典检查；`orca plugin check` 验证全部自定义编辑器无 issue/warning。

## 已知边界

- XMind 旧版 `content.xml` / 裸 XML 文件仍为只读；现代 `content.json` 支持上述轻量编辑（非官方桌面端全部功能）。
- PDF 只读，不提供批注/填写表单/打印；混合页面尺寸文档的适应页面按首页尺寸估算。
- Draw.io 未包含官方完整图形库/图层/主题面板；SVG/PNG 导出依赖 Orca 运行时提供 `files.saveAs`，不可用时按钮禁用。
- Excalidraw 内置查看器只读；Office 复杂对象（图表/SmartArt/修订等）不保证完整编辑回写。
- 修改默认格式（Markdown/PDF/Excalidraw）后如需恢复 Orca 原生编辑器，可在 Orca 的“打开方式/文件视图”里切回。

## License

MIT. Based on [crimama/orca-pptx-studio](https://github.com/crimama/orca-pptx-studio) (MIT). Bundles [JSZip](https://stuk.github.io/jszip/) (MIT), [PDF.js](https://github.com/mozilla/pdf.js) (Apache-2.0, see `editor/vendor/pdfjs/LICENSE`) and the official [draw.io](https://github.com/jgraph/drawio) viewer/static bundle, stencils and default stylesheet (Apache-2.0, see `editor/vendor/drawio/LICENSE`).
