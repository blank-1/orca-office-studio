# Office Studio for Orca（中文 / English）

用于 Orca 的离线文档与图表编辑器。支持 Office 文档（含旧版 `.doc` / `.xls` / `.ppt`）、Markdown、PDF、XMind、Draw.io 与 Excalidraw；界面可在工具栏即时切换 **中文 / English**，无需重新打开文件。

主要能力：

- Office OOXML（PowerPoint / Word / Excel）离线查看与编辑，保留原始 XML 与未修改内容
- 旧版 Office（`.doc` / `.xls` / `.ppt`）通过本机 Office/WPS 或 LibreOffice 自动转换后编辑并写回原格式
- 统一工具栏图标、颜色控件、模态框与主题样式
- Markdown 实时预览、查找替换与快捷排版
- PDF 文本层、全文搜索、书签与页面旋转
- XMind 轻量编辑、主题搜索、复制主题/画布与 Markdown 导出
- Draw.io 图形编辑、样式与排列、页面管理、剪贴板与 SVG/PNG 导出

## 支持的格式

| 格式 | 扩展名 | 能力 | 优先级 |
| --- | --- | --- | --- |
| Office | `.pptx .pptm .ppsx .ppsm .potx .potm .docx .docm .dotx .dotm .xlsx .xlsm .xltx .xltm` | 编辑并保存 OOXML | default |
| Legacy Office | `.doc .dot .xls .xlt .ppt .pps .pot` | 通过本机 Office/WPS/LibreOffice 转换后编辑并写回旧格式 | default |
| XMind | `.xmind` | 现代 `content.json` 编辑；旧版 XML 只读 | default |
| Draw.io | `.drawio .dio` | 查看、编辑、导出 SVG/PNG | default |
| Markdown | `.md .markdown .mdown .mkd .mdx` | 源码编辑 + 实时预览 | option |
| PDF | `.pdf` | 只读阅读、文本层、搜索、书签、旋转 | option |
| Excalidraw | `.excalidraw .excalidraw.json` | 只读查看；完整编辑可使用 Orca 的 Excalidraw 插件 | option |

> Markdown 与 PDF 在 Orca 中已有原生编辑器，本插件以 `option` 优先级注册，可在文件视图中切换；这些格式可随时切回 Orca 原生编辑器。

## 功能详情

### PowerPoint（`.pptx` / `.pptm` / `.ppsx` / `.potx`）
- 画布编辑：点击选择、拖动、吸附参考线、8 手柄缩放、方向键微调（`Shift+方向键` 步长更大）、跨页复制粘贴。
- 插入：文本框、10 种预设形状、连接线、3×3 表格（增删行列）、本地图片嵌入。
- 格式：字体、字号、粗体/斜体/下划线/删除线、项目符号、水平/垂直对齐、文字/填充/线条颜色、填充透明度、线宽与虚线、旋转、层级、幻灯片居中、背景色。
- 幻灯片：缩略图栏（新增/排序/复制/隐藏/删除）、演讲者备注、查找（`Ctrl+F`）、演示（`F5`）、撤销/重做（`Ctrl+Z`）。
- 图片资源使用 Blob URL 缓存，图片密集的演示文稿仍保持流畅。

### Word（`.docx` / `.docm`）
- 标题大纲侧栏、`word/styles.xml` 样式继承、嵌入图片与表格。
- 双击段落或表格单元格进行行内编辑；切换正文/标题 1–3、字号、粗体/斜体/下划线、文字颜色、水平与垂直对齐、行距。
- 插入/删除段落，插入表格，增删表格行，调整列宽与行高。
- 查找文档文本与表格内容（`Ctrl+F`），撤销/重做。

### Excel（`.xlsx` / `.xlsm`）
- 多工作表标签：切换、新增、双击重命名、删除。
- 单元格内容：文本、数字、布尔值、公式（`=SUM(...)`、`=AVERAGE(...)`、`=MIN(...)`、`=MAX(...)`、`=COUNT(...)` 及四则运算），实时计算并显示结果。
- 单元格格式：粗体、斜体、下划线、字号、文字颜色、填充颜色与清除填充，水平/垂直对齐。
- 结构操作：在选中行上方插入行、删除当前行、清空单元格，调整列宽与行高。
- 合并单元格显示、数字格式显示、跨工作表查找（`Ctrl+F`）、撤销/重做与保存。

### 旧版 Office（`.doc` / `.dot` / `.xls` / `.xlt` / `.ppt` / `.pps` / `.pot`）
- 打开时由 `trusted-worker` 调用本机转换器转为宏兼容 OOXML（`.docm` / `.xlsm` / `.pptm`），随后复用对应 Office 编辑器完成查看与编辑。
- 保存时由 worker 将编辑后的 OOXML 转回原旧格式字节，再由 Orca 写回原文件路径；原扩展名保持不变（`.doc`、`.xls`、`.ppt` 等）。
- 转换器优先级：本机 LibreOffice（`soffice`）→ Windows Office/WPS COM（Word/Excel/PowerPoint 或 WPS）。
- 文件内容按 16 KiB 分块通过插件 bridge 传输，单文件上限 128 MiB；转换在 worker 中排队执行，失败时清理临时目录和中间状态。
- 转换期间禁用宏与交互提示；不弹出 Office 窗口。转换依赖本机已安装的 Office、WPS 或 LibreOffice，未安装时会给出错误提示。
- 复杂版式、VBA 项目、图表和嵌入对象由本机转换器决定保真度；保存前建议在副本上验证重要旧文档。

### Markdown
- 三种视图：分栏 / 编辑 / 预览，实时预览与分栏滚动同步，自动保存。
- 语法：标题、段落、粗体/斜体/删除线、行内代码、围栏代码块（语言标签）、GFM 表格（左/中/右对齐）、嵌套列表与任务列表、多行引用、链接、安全的 `<https://>` 自动链接。
- 任务列表复选框在预览中可点击并回写源码；`Tab` / `Shift+Tab` 缩进与反缩进；回车续写列表/任务列表。
- 工具栏支持标题 1–3、粗体、斜体、删除线、引用、行内代码、代码块、无序/有序/任务列表、表格、链接、图片、分割线。
- 查找与替换（`Ctrl+F`）：实时匹配计数、上一个/下一个、替换当前、全部替换，支持大小写不敏感的字面匹配。
- 图片：允许 `data:image/(png|jpeg|jpg|gif|webp);base64,...` 安全位图预览；SVG data URI、`javascript:`、畸形 URL 与代码里的图片语法保持文本占位；http(s) 图片显示外链占位。
- 原始 HTML 始终转义，不执行脚本；外部链接通过 Orca 安全打开。

### PDF
- 内置离线 PDF.js，高 DPI 画布，按滚动懒加载渲染。
- 可选文本层：页面文字可选中、复制，不是纯图片画布。
- 全文搜索：`Ctrl+F` 聚焦搜索框，匹配计数 `k / N`，Enter/Shift+Enter 或按钮上下跳转；支持 `CSS.highlights` 精确高亮全部匹配与当前匹配，重绘后自动恢复。
- 书签/目录：解析 PDF outline，下拉跳转并随当前页同步，支持多级缩进。
- 页面旋转：工具栏向左/向右旋转，旋转后保持缩放、页面指示与搜索高亮。
- 混合页面尺寸：逐页读取真实页面尺寸，适应宽度/适应页面按文档最大宽高计算，不会裁切大页面。
- 适应宽度 / 适应页面；上一页/下一页；`PageUp` / `PageDown` 翻页，`Ctrl+Home/End` 首末页，`Ctrl+±` 缩放，`Ctrl+0` 适应宽度。

### XMind
- 现代 `.xmind`（ZIP + `content.json`）轻量编辑：新增子主题（`Tab`）、同级主题（`Enter`）、重命名（`F2` / 双击）、删除、编辑备注。
- 结构编辑：升级/降级缩进（`Alt+Shift+←/→`）、同级上移/下移（`Alt+↑/↓`）、空格折叠/展开、工具栏折叠/展开全部。
- 复制：复制选中主题及其完整子树（`Ctrl+D`，重新生成所有主题 ID），复制当前画布。
- 主题填充色与无填充重置，保留原 `style` 其他属性；画布新增/重命名/删除（带确认）、撤销/重做、保存 `content.json`。
- 主题搜索：`Ctrl+F` 或工具栏搜索框，跨当前/其他画布匹配标题与备注（大小写不敏感），计数、上下跳转、自动展开祖先并选中/滚动，命中节点高亮。
- 导出：当前画布导出为 Markdown 大纲（`window.orca.files.saveAs`，不可用时按钮禁用）。
- 旧版 `content.xml` / 裸 XML 文件：只读查看、搜索与折叠。

### Draw.io（`.drawio` / `.dio`）
- 查看器使用本地离线打包的 draw.io viewer-static 资源、stencils 与默认样式，无 iframe、无外网依赖；编辑使用捆绑的 mxGraph 引擎。
- 编辑：选择、拖动、8 手柄缩放、双击编辑标签、新增矩形/文本/椭圆/菱形/圆角矩形/直角矩形、连接线模式、删除。
- 剪贴板：内部剪贴板 `Ctrl+C` / `Ctrl+V`，复制选中顶点及其内部边，重映射 ID 与端点、偏移后可撤销；`Ctrl+D` 支持多选图形连同内部边一起复制。
- 样式：填充色、文字色、边框色，粗体/斜体与字号，椭圆/菱形/圆角矩形/直角矩形形状预设，多选对齐（左/中/右、顶/中/底）与水平/垂直分布。
- 缩放：放大/缩小、适应窗口、100% 重置与当前缩放百分比显示。
- 页面：新增、重命名、删除（确认）、复制当前页面、上移/下移；保留原始 `mxGraphModel` 页面属性，保存为解压后的 mxfile。
- 导出：当前页 SVG / PNG（`window.orca.files.saveAs`，不可用时按钮禁用）；PNG 以 2× devicePixelRatio 栅格化，文件名包含页名，成功/错误通过工具栏提示显示。
- 撤销/重做使用 mxGraph `mxUndoManager`；保存由 Orca 编辑协议接管。

### Excalidraw（`.excalidraw` / `.excalidraw.json`）
- 内置轻量只读查看器：缩放、适应窗口，解析并渲染元素与嵌入图片。
- 需要编辑时，可在 Orca 中安装 Excalidraw 编辑器插件并将文件关联到该插件。

## 键盘快捷键

| 场景 | 快捷键 | 作用 |
| --- | --- | --- |
| 所有编辑器 | `Ctrl+S` | 交由 Orca 原生保存（`editor.flush`）并同步落盘 |
| 所有编辑器 | `Ctrl+Z` / `Ctrl+Shift+Z` | 撤销 / 重做（Markdown 使用浏览器原生撤销） |
| Markdown | `Ctrl+B` / `Ctrl+I` | 加粗 / 斜体；`Tab` / `Shift+Tab` 缩进；Enter 续写列表 |
| Markdown | `Ctrl+F` / `Enter` / `Shift+Enter` / `Esc` | 打开查找替换 / 下一个 / 上一个 / 关闭 |
| PDF | `Ctrl+F` / `PageUp` `PageDown` / `Ctrl+±` / `Ctrl+0` | 搜索 / 翻页 / 缩放 / 适应宽度 |
| PDF | `Ctrl+Home` / `Ctrl+End` | 跳到首页 / 末页 |
| XMind | `Tab` / `Enter` / `F2` / `Space` | 子主题 / 同级主题 / 重命名 / 折叠展开 |
| XMind | `Ctrl+D` / `Ctrl+Z` / `Ctrl+Shift+Z` | 复制主题子树 / 撤销 / 重做 |
| XMind | `Alt+↑↓` / `Alt+Shift+←→` | 同级移动 / 升级降级 |
| XMind | `Ctrl+F` / `Enter` / `Shift+Enter` | 搜索主题与备注 / 下一个 / 上一个匹配 |
| Draw.io | `Ctrl+C` `Ctrl+V` `Ctrl+D` / `Delete` / `F2` | 复制粘贴 / 复制副本 / 删除 / 编辑文字 |
| Draw.io | `Ctrl+Z` / `Ctrl+Shift+Z` / `Esc` | 撤销 / 重做 / 取消连线模式 |

## 安装与升级

在 Orca Desktop 的 **Settings → Plugins** 中安装，或使用 CLI：

```bash
orca plugin install https://gitee.com/blank-1/orca-office-studio.git
```

插件使用 `trusted-worker` 以便调用本机 Office/WPS/LibreOffice 转换旧格式；安装或升级时 Orca 会显示它可在本机 Node 进程中运行，并要求单独批准。

从源码目录安装：

```bash
orca plugin install /path/to/orca-office-studio
```

更新已安装版本：

```bash
orca plugin update local.office-studio
```

## 本地化、图标与主题

- `editor/i18n.mjs`：中文 / English 词典；默认跟随 Orca 语言（`zh*` 显示中文，其他显示英文），可在工具栏语言下拉框切换并保存到插件存储。
- `editor/icons.mjs`：共享 16×16 SVG 图标库，自带 `width/height`、`fill="none"`、`stroke="currentColor"`，所有工具栏与颜色控件统一复用，图标颜色跟随主题。
- 颜色控件统一使用 `.toolbar-color`，模态框统一使用 `.editor-modal-*`，状态提示统一使用 `.save-pill` / `.meta-text`。
- `i18n.test.mjs` 扫描所有编辑器静态中文 `title/placeholder/aria-label`，要求全部存在于英文词典。

## 架构与入口

- 插件使用 `trusted-worker` 执行配置和独立 Node worker（`worker/main.mjs`），仅在打开或保存旧版 Office 时调用本机 Office/WPS/LibreOffice 转换；Orca 会在安装/升级时提示该插件可在本机 Node 进程中运行，需要单独批准。
- 旧格式转换逻辑位于 `worker/legacy-convert.mjs` 与 `worker/convert.ps1`，自定义编辑器通过 `window.orca.plugin.request("legacy.convert", …)` 调用。
- 文本格式（Draw.io / Excalidraw / Markdown）使用独立入口页：`editor/drawio.html`、`editor/excalidraw.html`、`editor/markdown.html`，分别设置 `window.__OFFICE_FORMAT__` 并加载所需本地 vendor 资源。
- 二进制格式（Office / PDF / XMind）共用 `editor/index.html` + `editor/main.mjs`。
- `editor/main.mjs` 按文件格式动态加载对应的编辑器模块；打开 Office 或 Markdown 时不会加载 PDF.js 等无关依赖。
- PDF 布局计算位于 `editor/pdf-layout.mjs`，供 `editor/pdf-ui.mjs` 与单元测试复用。
- 第三方运行库位于 `editor/vendor/` 并在本地加载（JSZip、PDF.js、draw.io viewer/static 资源等）；插件 frame 运行在严格 CSP 下（离线，`connect-src 'self' data: blob:`，禁止 iframe/eval）。
- `scripts/vendor-manifest.json` 记录每个 vendor 组件的版本、来源、许可文件和 SHA-256；`scripts/verify-vendor.mjs` 校验文件哈希、许可文件是否存在，并拒绝未登记的 vendor 文件。

## 开发与测试

```bash
node --test index.test.mjs
node --test drawio-extra.test.mjs markdown-extra.test.mjs markdown-blocks-extra.test.mjs xmind-search.test.mjs xmind-extra.test.mjs i18n.test.mjs pdf-layout.test.mjs worker/legacy-convert.test.mjs
orca plugin test .
orca plugin validate . --json
orca plugin check . --json
node scripts/verify-vendor.mjs
```

测试覆盖：OOXML 模型往返读写、PPTX/DOCX/XLSX 编辑往返与 Excel 单元格格式、旧格式转换映射与分块传输、Markdown 安全渲染/表格/任务/图片/嵌套块/自动链接/查找匹配、Draw.io 形状与剪贴板与字体样式、XMind 搜索/复制子树/Markdown 导出、PDF 旋转与混合页面尺寸适配、全插件静态 i18n 标题字典检查；`orca plugin check` 验证全部自定义编辑器无 issue/warning。

## 兼容性与限制

- 旧版 Office 支持依赖本机转换器：Windows 可用 Microsoft Office 或 WPS Office，跨平台可安装 LibreOffice（`soffice`）；均不可用时旧格式无法打开。转换由本机办公引擎完成，极复杂文档的往返保真度取决于该引擎。
- 旧格式编辑期间使用临时 OOXML 文件；文件内容不会上传到网络。转换进程会禁用宏和交互提示，但请仅打开可信来源文档。
- XMind 旧版 `content.xml` / 裸 XML 文件为只读；现代 `content.json` 支持上述轻量编辑。
- PDF 为只读阅读器，不提供批注、表单填写与打印。
- Draw.io 不包含完整图形库、图层与主题面板；SVG/PNG 导出需要 Orca 运行时提供 `files.saveAs`，不可用时按钮禁用。
- Excalidraw 内置查看器为只读；Office 复杂对象（图表、SmartArt、修订等）不保证完整编辑回写。
- Markdown / PDF / Excalidraw 使用 `option` 优先级，可在 Orca 的“打开方式/文件视图”中切回其他编辑器。

## 第三方组件许可

本项目使用 MIT License。第三方组件包括 JSZip（MIT 或 GPL-3.0，见 `editor/vendor/jszip.LICENSE`）、PDF.js（Apache-2.0，见 `editor/vendor/pdfjs/LICENSE`）、draw.io viewer/static 资源、stencils 与默认样式（Apache-2.0，见 `editor/vendor/drawio/LICENSE`）。版本、来源与校验值见 `scripts/vendor-manifest.json`。
