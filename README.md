# Office Studio for Orca（中文 / English）

用于 Orca 的离线 Office 与思维导图/文档编辑器。支持 OOXML Office、旧版 Office（`.doc` / `.xls` / `.ppt` 等）、XMind、Markdown 与 Excalidraw；界面可在工具栏即时切换 **中文 / English**，无需重新打开文件。

主要能力：

- Office OOXML（PowerPoint / Word / Excel，含模板与宏变体）离线查看与编辑，保留原始 XML 与未修改内容；支持文档/幻灯片/表格查找替换
- Excel 支持多单元格选区、整行整列选择、剪贴板复制/剪切/粘贴与批量格式操作
- 旧版 Office（`.doc` / `.dot` / `.xls` / `.xlt` / `.ppt` / `.pps` / `.pot`）通过本机 Office/WPS 或 LibreOffice 自动转换后编辑并写回原格式；界面提供 WPS 风格兼容模式栏、转换引擎信息与“另存为新版”对应新版副本（如 `.docx` / `.xlsx` / `.pptx`，模板/放映对应 `.dotx` / `.xltx` / `.ppsx` / `.potx`）
- XMind 轻量编辑、主题搜索、复制主题/画布与 Markdown 导出
- Markdown 实时预览、查找替换与快捷排版
- Excalidraw 只读查看（完整编辑可使用 Orca 的 Excalidraw 插件）
- 核心编辑器不包含第三方浏览器运行库：OOXML/XMind 的 ZIP 读写由 `editor/zip.mjs` 使用浏览器原生 `CompressionStream` / `DecompressionStream` 实现

## 支持的格式

| 格式 | 扩展名 | 能力 | 优先级 |
| --- | --- | --- | --- |
| Office | `.pptx .pptm .ppsx .ppsm .potx .potm .docx .docm .dotx .dotm .xlsx .xlsm .xltx .xltm` | 编辑并保存 OOXML | default |
| Legacy Office | `.doc .dot .xls .xlt .ppt .pps .pot` | 通过本机 Office/WPS/LibreOffice 转换后编辑并写回旧格式 | default |
| XMind | `.xmind` | 现代 `content.json` 编辑；旧版 XML 只读 | default |
| Markdown | `.md .markdown .mdown .mkd .mdx` | 源码编辑 + 实时预览 | option |
| Excalidraw | `.excalidraw .excalidraw.json` | 只读查看；编辑可使用 Orca 的 Excalidraw 插件 | option |

> Markdown 在 Orca 中已有原生编辑器，本插件以 `option` 优先级注册，可在文件视图中切换。PDF 由 Orca 原生查看器处理；Draw.io 文件推荐使用社区插件 `lindoo67.drawio`；Excalidraw 编辑由 `stablyai.orca-excalidraw` 提供。

## 平台支持

| 平台 | OOXML Office | 旧版 Office | XMind / Markdown | Excalidraw | Draw.io |
| --- | --- | --- | --- | --- | --- |
| Windows | 可用（内置编辑器） | 需要本机 Microsoft Office、WPS Office 或 LibreOffice | 可用 | 可用（内置只读查看；完整编辑使用 Excalidraw 插件） | 由独立 `lindoo67.drawio` 插件提供，可用 |
| Linux | 可用（内置编辑器） | 需要 LibreOffice 及对应组件：Writer（`.doc/.dot`）、Calc（`.xls/.xlt`）、Impress（`.ppt/.pps/.pot`）；建议安装完整的 `libreoffice` 包或至少安装 `libreoffice-writer + libreoffice-calc + libreoffice-impress` | 可用 | 可用（内置只读查看；完整编辑使用 Excalidraw 插件） | 由独立 `lindoo67.drawio` 插件提供，可用 |

说明：`lindoo67.drawio` 与 Excalidraw 插件均为 `sandboxed-ui` 纯前端扩展，不依赖 Windows/Linux 专有路径或本机命令行工具。Draw.io 支持 `.drawio` 与 `.drawio.xml`。

所有 Office 格式共用同一套 WPS 风格编辑界面、工具栏、底部状态栏、中文 / English 切换和编辑能力。工具栏下方统一显示模式栏：
- **标准模式**（直接打开的 OOXML）：显示原格式与内置无损编辑引擎，提供“另存为副本”。
- **兼容模式**（旧版 Office）：显示原格式、保存时自动写回提示与实际转换引擎，提供“另存为新版”，通过转换器输出按类型对应、宏禁用的新版格式：`.doc→.docx`、`.dot→.dotx`、`.xls→.xlsx`、`.xlt→.xltx`、`.ppt→.pptx`、`.pps→.ppsx`、`.pot→.potx`。

## 功能详情

### PowerPoint（`.pptx` / `.pptm` / `.ppsx` / `.ppsm` / `.potx` / `.potm`）
- 画布编辑：点击选择、拖动、吸附参考线、8 手柄缩放、方向键微调（`Shift+方向键` 步长更大）、跨页复制粘贴。
- 查找与替换（`Ctrl+F`）：搜索幻灯片形状、表格单元格与演讲者备注，支持替换当前和全部替换。
- 插入：文本框、10 种预设形状、连接线、3×3 表格（增删行列）、本地图片嵌入。
- 格式：字体、字号、粗体/斜体/下划线/删除线、项目符号、水平/垂直对齐、文字/填充/线条颜色、填充透明度、线宽与虚线、旋转、层级、幻灯片居中、背景色。
- 幻灯片：缩略图栏（新增/排序/复制/隐藏/删除）、演讲者备注、查找（`Ctrl+F`）、演示（`F5`）、撤销/重做（`Ctrl+Z`）。
- 画布与状态栏：WPS 风格底部状态栏显示编辑模式与缩放百分比，缩放控件集中在右下角；画布使用安全居中，窗口较窄或滚动溢出时不会裁掉幻灯片左上角，打开后自动按可用区域适应缩放。
- 图片资源使用 Blob URL 缓存，图片密集的演示文稿仍保持流畅。

### Word（`.docx` / `.docm` / `.dotx` / `.dotm`）
- 标题大纲侧栏、`word/styles.xml` 样式继承、嵌入图片与表格。
- 双击段落或表格单元格进行行内编辑；切换正文/标题 1–3、字体（宋体/黑体/微软雅黑/仿宋/楷体/Arial/Times New Roman）、字号、粗体/斜体/下划线/删除线、文本高亮、文字颜色、水平与垂直对齐、行距、左右缩进。
- 插入/删除段落，插入表格，增删表格行与表格列，调整列宽与行高。
- WPS 风格底部状态栏显示字符数（不含空白）及缩放控件（缩小 / 100% / 放大），顶部工具栏更紧凑。
- 查找与替换（`Ctrl+F`）：搜索段落与表格单元格，支持替换当前和全部替换；替换保留段落/单元格结构以及图片等非文本内容。
- 撤销/重做。

### Excel（`.xlsx` / `.xlsm` / `.xltx` / `.xltm`）
- 多工作表标签：切换、新增、双击或按钮重命名、删除。
- 单元格内容：文本、数字、布尔值、公式（`=SUM(...)`、`=AVERAGE(...)`、`=MIN(...)`、`=MAX(...)`、`=COUNT(...)` 及四则运算），实时计算并显示结果；选中单元格后直接键入字符即可替换内容，`F2` 进入行内编辑。
- 单元格格式：粗体、斜体、下划线、字号、文字颜色、填充颜色与清除填充，水平/垂直对齐。
- 多单元格选区：拖拽框选、`Shift+点击` 或 `Shift+方向键` 扩展选区、`Ctrl+A` 选择当前表全部区域；点击行号/列标选择整行/整列，`Shift+点击` 扩展多行或多列；整块格式、对齐和清空都会应用到整个选区。
- 剪贴板：工具栏或 `Ctrl+C` / `Ctrl+X` / `Ctrl+V` 支持多行多列复制、剪切与粘贴；内部复制会保留字体、填充和对齐，外部粘贴支持 TSV（含制表符、换行和引号转义）；`Delete` 清空选区内容。
- 结构操作：在选中行上方插入行、删除当前行、插入/删除当前列、清空单元格，调整列宽与行高；列插入/删除同步移动单元格引用、列宽和合并区域。
- WPS 风格公式辅助：`Σ` 自动求和（`Alt+=`）对当前单元格上方或左侧的连续数值区域插入 `=SUM(...)`；底部工作表栏显示当前选区引用。
- 查找与替换（`Ctrl+F`）：跨工作表查找单元格并支持替换当前和全部替换。
- 合并单元格显示、数字格式显示、撤销/重做与保存。

### 旧版 Office（`.doc` / `.dot` / `.xls` / `.xlt` / `.ppt` / `.pps` / `.pot`）
- 打开时由 `trusted-worker` 调用本机转换器转为宏兼容 OOXML（`.docm` / `.xlsm` / `.pptm`），随后复用对应 Office 编辑器完成查看与编辑。
- 保存时由 worker 将编辑后的 OOXML 转回原旧格式字节，再由 Orca 写回原文件路径；原扩展名保持不变（`.doc`、`.xls`、`.ppt` 等）。
- WPS 风格兼容模式栏：在工具栏下方显示旧格式类型、保存时自动写回提示、实际转换引擎（Microsoft Office / WPS Office / LibreOffice），并提供“另存为新版”按钮，通过 worker 的 `toModern` 转换输出按扩展名对应的宏禁用新版格式：`.doc/.dot → .docx/.dotx`、`.xls/.xlt → .xlsx/.xltx`、`.ppt/.pps/.pot → .pptx/.ppsx/.potx`（通过 Orca `window.orca.files.saveAs`，环境不支持时自动隐藏）。
- 旧格式与标准 OOXML 格式功能对齐：直接复用全部编辑能力、工具栏、底部状态栏和语言切换；Word 的字体/高亮/缩进/表格列操作、Excel 的自动求和/直接键入/行列操作、PowerPoint 的底部缩放状态栏和自动适应画布都能在 `.doc` / `.xls` / `.ppt` 上使用。旧 `.pps` 回存旧格式时使用真实二进制幻灯片保存格式，而不是写出 OOXML ZIP 后沿用 `.pps` 后缀。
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

### XMind
- 现代 `.xmind`（ZIP + `content.json`）轻量编辑：新增子主题（`Tab`）、同级主题（`Enter`）、重命名（`F2` / 双击）、删除、编辑备注。
- 结构编辑：升级/降级缩进（`Alt+Shift+←/→`）、同级上移/下移（`Alt+↑/↓`）、空格折叠/展开、工具栏折叠/展开全部。
- 复制：复制选中主题及其完整子树（`Ctrl+D`，重新生成所有主题 ID），复制当前画布。
- 主题填充色与无填充重置，保留原 `style` 其他属性；画布新增/重命名/删除（带确认）、撤销/重做、保存 `content.json`。
- 主题搜索：`Ctrl+F` 或工具栏搜索框，跨当前/其他画布匹配标题与备注（大小写不敏感），计数、上下跳转、自动展开祖先并选中/滚动，命中节点高亮。
- 导出：当前画布导出为 Markdown 大纲（`window.orca.files.saveAs`，不可用时按钮禁用）。
- 旧版 `content.xml` / 裸 XML 文件：只读查看、搜索与折叠。

### Excalidraw（`.excalidraw` / `.excalidraw.json`）
- 内置轻量只读查看器：缩放、适应窗口，解析并渲染元素与嵌入图片。
- 需要编辑时，可在 Orca 中安装 Excalidraw 编辑器插件并将文件关联到该插件。
- 纯 JavaScript 解析与渲染，不依赖第三方运行库。

## 键盘快捷键

| 场景 | 快捷键 | 作用 |
| --- | --- | --- |
| 所有编辑器 | `Ctrl+S` | 交由 Orca 原生保存（`editor.flush`）并同步落盘 |
| 所有编辑器 | `Ctrl+Z` / `Ctrl+Shift+Z` | 撤销 / 重做（Markdown 使用浏览器原生撤销） |
| Excel | 直接键入 / `F2` | 替换选中单元格内容 / 进入行内编辑 |
| Excel | 拖拽 / `Shift+点击` / `Shift+方向键` | 选择多单元格区域 / 扩展选区 |
| Excel | 行号或列标 / `Shift+点击` | 选择整行或整列 / 扩展多行多列 |
| Excel | `Ctrl+A` | 选择当前工作表区域 |
| Excel | `Ctrl+C` / `Ctrl+X` / `Ctrl+V` / `Delete` | 复制 / 剪切 / 粘贴 / 清空选区 |
| Excel | `Alt+=` | 对上方或左侧连续数值自动求和 |
| Office 编辑器 | `Ctrl+F` + 替换按钮 / 替换输入框 `Enter` | 打开查找替换、替换当前 / 全部替换 |
| 旧版 Office | 兼容模式栏“另存为新版” | 转换为按类型对应的宏禁用新版副本（如 `.doc→.docx`、`.pps→.ppsx`） |
| Office（标准模式） | 模式栏“另存为副本” | 按当前 OOXML 类型另存副本（`.docx` / `.docm` / `.xlsx` 等） |
| Markdown | `Ctrl+B` / `Ctrl+I` | 加粗 / 斜体；`Tab` / `Shift+Tab` 缩进；Enter 续写列表 |
| Markdown | `Ctrl+F` / `Enter` / `Shift+Enter` / `Esc` | 打开查找替换 / 下一个 / 上一个 / 关闭 |
| XMind | `Tab` / `Enter` / `F2` / `Space` | 子主题 / 同级主题 / 重命名 / 折叠展开 |
| XMind | `Ctrl+D` / `Ctrl+Z` / `Ctrl+Shift+Z` | 复制主题子树 / 撤销 / 重做 |
| XMind | `Alt+↑↓` / `Alt+Shift+←→` | 同级移动 / 升级降级 |
| XMind | `Ctrl+F` / `Enter` / `Shift+Enter` | 搜索主题与备注 / 下一个 / 上一个匹配 |

## 安装与升级

在 Orca Desktop 的 **Settings → Plugins** 中安装，或使用 CLI：

```bash
orca plugin install https://github.com/blank-1/orca-office-studio.git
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

## 本地化与图标

- `editor/i18n.mjs`：中文 / English 词典；默认跟随 Orca 语言（`zh*` 显示中文，其他显示英文），可在工具栏语言下拉框切换并保存到插件存储。
- `editor/icons.mjs`：共享 16×16 SVG 图标库，自带 `width/height`、`fill="none"`、`stroke="currentColor"`，所有工具栏与颜色控件统一复用，图标颜色跟随主题。
- 新增缩进、自动求和等功能图标，以及标准 / 兼容模式栏、底部状态栏的明暗主题样式；中英文切换覆盖字体名称、状态栏、模式栏与另存提示。
- 颜色控件统一使用 `.toolbar-color`，模态框统一使用 `.editor-modal-*`，状态提示统一使用 `.save-pill` / `.meta-text`。

## 架构与入口

- 插件使用 `trusted-worker` 执行配置和独立 Node worker（`worker/main.mjs`），仅在打开或保存旧版 Office 时调用本机 Office/WPS/LibreOffice 转换；Orca 会在安装/升级时提示该插件可在本机 Node 进程中运行，需要单独批准。
- 旧格式转换逻辑位于 `worker/legacy-convert.mjs` 与 `worker/convert.ps1`，自定义编辑器通过 `window.orca.plugin.request(…)` 分块传输并调用转换服务。
- 文本格式（Excalidraw / Markdown）使用独立入口页：`editor/excalidraw.html`、`editor/markdown.html`，分别设置 `window.__OFFICE_FORMAT__`。
- 二进制格式（Office / XMind）共用 `editor/index.html` + `editor/main.mjs`。
- `editor/main.mjs` 按文件格式动态加载对应的编辑器模块，不会加载无关编辑器代码。
- `editor/replace-utils.mjs` 提供 Office 编辑器共用的字面量、大小写不敏感替换逻辑（当前或全部替换，替换文本按字面值插入）。
- `editor/zip.mjs` 提供零依赖 ZIP 读写：使用 `CompressionStream` / `DecompressionStream`（`deflate-raw`），原样保留未修改条目的压缩字节；不支持 ZIP64 与加密 ZIP。
- 插件 frame 运行在严格 CSP 下（离线，`connect-src 'self' data: blob:`，禁止 iframe/eval），不加载外部 CDN 或第三方浏览器运行库。

## 开发与测试

```bash
node --test index.test.mjs
node --test zip.test.mjs markdown-extra.test.mjs markdown-blocks-extra.test.mjs xmind-search.test.mjs xmind-extra.test.mjs i18n.test.mjs worker/legacy-convert.test.mjs
orca plugin test .
orca plugin validate . --json
orca plugin check . --json
```

测试覆盖：原生 ZIP 读写（含独立生成的 ZIP 测试样本）、OOXML 模型往返读写、PPTX/DOCX/XLSX 编辑往返与 Excel 单元格格式、Word 字体/删除线/高亮/缩进/表格列编辑、Excel 列插入删除（含单元格、列宽、合并区域）、Excel 剪贴板 TSV 编解码、DOCX/PPTX/XLSX 查找替换、旧格式转换映射（含现代 `.docx` / `.dotx` / `.xlsx` / `.xltx` / `.pptx` / `.ppsx` / `.potx` 导出计划与旧 `.pps` 保存格式）及分块传输、Markdown 安全渲染/表格/任务/图片/嵌套块/自动链接/查找匹配、XMind 搜索/复制子树/Markdown 导出、全插件静态 i18n 标题字典检查；`orca plugin check` 验证全部自定义编辑器无 issue/warning。

## 兼容性与限制

- 旧版 Office 支持依赖本机转换器：Windows 可用 Microsoft Office 或 WPS Office，跨平台可安装 LibreOffice（`soffice`）；均不可用时旧格式无法打开。转换由本机办公引擎完成，极复杂文档的往返保真度取决于该引擎。
- 轻量结构编辑（插入/删除行列等）只调整当前表的单元格与相关结构，不执行跨表公式重写或 Office 级公式重算；保存后由 Office 打开时计算。查找替换只处理文本/公式字符串，不评估公式结果；DOCX 替换会保留段落中的图片等非文本元素，但跨多个 run 的文本替换后以首个文本 run 的样式显示。
- “另存为新版”通过本机转换器输出按类型对应的宏禁用新版格式（`.doc→.docx`、`.dot→.dotx`、`.xls→.xlsx`、`.xlt→.xltx`、`.ppt→.pptx`、`.pps→.ppsx`、`.pot→.potx`），不会携带原文档 VBA 宏；保存回原旧格式时宏的保留取决于本机 Office/WPS。
- 标准模式的“另存为副本”保持当前 OOXML 容器类型（`.docx` / `.docm` / `.xlsx` / `.xlsm` / `.pptx` / `.pptm` 等）原样导出。
- 旧格式编辑期间使用临时 OOXML 文件；文件内容不会上传到网络。转换进程会禁用宏和交互提示，但请仅打开可信来源文档。
- 原生 ZIP 实现要求运行环境支持 `CompressionStream("deflate-raw")` / `DecompressionStream("deflate-raw")`（Orca 桌面端 Chromium 支持）；不支持 ZIP64 或加密 ZIP 文档。
- XMind 旧版 `content.xml` / 裸 XML 文件为只读；现代 `content.json` 支持上述轻量编辑。
- Excalidraw 内置查看器为只读；Office 复杂对象（图表、SmartArt、修订等）不保证完整编辑回写。
- Markdown / Excalidraw 使用 `option` 优先级，可在 Orca 的“打开方式/文件视图”中切回其他编辑器。

## License

本项目使用 MIT License。
