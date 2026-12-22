# Office Studio for Orca（中文 / English）

用于 Orca 的离线 Office、流程图、画板、思维导图、Markdown 与 PDF 文档编辑器。所有支持格式均内置于本插件，无需额外安装其他编辑器插件；界面可在工具栏即时切换 **中文 / English**，无需重新打开文件。

主要能力：

- Office OOXML（PowerPoint / Word / Excel，含模板与宏变体）离线查看与编辑，保留原始 XML 与未修改内容；支持文档/幻灯片/表格查找替换
- Excel 支持多单元格选区、整行整列选择、剪贴板复制/剪切/粘贴、冻结窗格、合并/取消合并单元格、拖拽填充柄与公式相对引用、按列排序、自动筛选（按列多值筛选）和公式引用同步（行列增删时自动更新 A1 引用/区域）
- Word 支持标题树形目录、查找替换、表格合并/拆分、表格边框与单元格底纹、分页符、页眉页脚、本地图片插入、页面设置（A4 / Letter / Legal / A5 / 自定义、纵向/横向和页边距）以及段落/单元格批注（文档标注）
- 旧版 Office（`.doc` / `.dot` / `.xls` / `.xlt` / `.ppt` / `.pps` / `.pot`）通过本机 Office/WPS 或 LibreOffice 自动转换后编辑并写回原格式；界面提供 WPS 风格兼容模式栏、转换引擎信息与“另存为新版”对应新版副本（如 `.docx` / `.xlsx` / `.pptx`，模板/放映对应 `.dotx` / `.xltx` / `.ppsx` / `.potx`）
- Draw.io 离线编辑：多页图表、压缩/未压缩 XML、矢量图形库、样式/连线/文本编辑、撤销重做、PNG/SVG 导出与多语言界面
- Excalidraw 完整离线编辑：手绘图形、文本、箭头、图片、画布/样式设置，以及带嵌入绘图场景的 `.excalidraw.svg` / `.excalidraw.png`
- XMind 轻量编辑、主题搜索、复制主题/画布与 Markdown 导出
- Markdown 实时预览、查找替换与快捷排版
- PDF 阅读器：懒加载分页、文本层选择/复制、全文搜索与高亮、书签跳转、旋转、适应宽度/适应页面
- OOXML/XMind 的 ZIP 读写由 `editor/zip.mjs` 使用浏览器原生 `CompressionStream` / `DecompressionStream` 实现

## 支持的格式

| 格式 | 扩展名 | 能力 | 优先级 |
| --- | --- | --- | --- |
| Office | `.pptx .pptm .ppsx .ppsm .potx .potm .docx .docm .dotx .dotm .xlsx .xlsm .xltx .xltm` | 编辑并保存 OOXML | default |
| Legacy Office | `.doc .dot .xls .xlt .ppt .pps .pot` | 通过本机 Office/WPS/LibreOffice 转换后编辑并写回旧格式 | default |
| Draw.io | `.drawio .drawio.xml .dio` | 完整离线绘图编辑、多页、图形库、PNG/SVG 导出 | default |
| Excalidraw | `.excalidraw .excalidraw.json .excalidraw.svg .excalidraw.png` | 完整离线绘图编辑（含嵌入场景的图像文件） | default |
| XMind | `.xmind` | 现代 `content.json` 编辑；旧版 XML 只读 | default |
| Markdown | `.md .markdown .mdown .mkd .mdx` | 源码编辑 + 实时预览 | option |
| PDF | `.pdf` | 离线只读阅读、文本层、搜索、书签、旋转与缩放 | option |

> Markdown 在 Orca 中已有原生编辑器，本插件以 `option` 优先级注册，可在文件视图中切换；PDF 同样以 `option` 优先级注册，可与 Orca 原生查看器互相切换。Draw.io、Excalidraw 与其他格式均直接使用本插件内置编辑器。

## 平台支持

| 平台 | OOXML Office | 旧版 Office | Draw.io / Excalidraw / XMind / Markdown / PDF |
| --- | --- | --- | --- |
| Windows | 可用（内置编辑器） | 需要本机 Microsoft Office、WPS Office 或 LibreOffice | 可用（全部内置，离线运行） |
| Linux | 可用（内置编辑器） | 需要 LibreOffice 及对应组件：Writer（`.doc/.dot`）、Calc（`.xls/.xlt`）、Impress（`.ppt/.pps/.pot`）；建议安装完整的 `libreoffice` 包或至少安装 `libreoffice-writer + libreoffice-calc + libreoffice-impress` | 可用（全部内置，离线运行） |

说明：Draw.io、Excalidraw、XMind、Markdown 与 PDF 编辑器均为纯前端离线实现，不依赖 Windows/Linux 专有路径或本机命令行工具；`.drawio.xml` 与 `.dio` 同样支持。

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
- 标题大纲侧栏：按标题层级树形折叠/展开、展开全部/折叠全部、筛选标题并高亮匹配、根据文档滚动高亮当前标题并自动滚动定位；保留目录滚动位置，长标题悬停显示完整文本，折叠节点显示隐藏子标题计数；支持键盘上下/Home/End 导航与左右键展开折叠。模型侧保留 `word/styles.xml` 样式继承、嵌入图片与表格。
- 双击段落或表格单元格进行行内编辑；切换正文/标题 1–3、字体（宋体/黑体/微软雅黑/仿宋/楷体/Arial/Times New Roman）、字号、粗体/斜体/下划线/删除线、文本高亮、文字颜色、水平与垂直对齐、行距、左右缩进。
- 插入/删除段落，插入分页符（`w:br w:type="page"`），插入表格，增删表格行与表格列，调整列宽与行高；选中单元格可合并右侧/下方单元格，支持纵向行合并及按网格拆分回独立单元格。
- 表格样式：全部边框 / 外侧边框 / 内部边框 / 无边框预设，边框粗细与颜色，单元格底纹填充与清除。
- 插入本地图片（PNG / JPEG / GIF / WebP / SVG / BMP），等比缩放到页面内容宽度内；图片段落支持选中、删除和文字编辑时保留嵌入图片。
- 页面设置：纸张（A4 / Letter / Legal / A5 / 自定义宽高）、纵向/横向、上/右/下/左页边距；写入 `w:sectPr` 并随文档保存。
- 页眉页脚：在页面设置面板中编辑默认页眉/页脚文字，自动创建 `word/header*.xml` / `word/footer*.xml`、关系与内容类型并随文档保存。
- 文档批注（标注）：对当前段落或表格单元格添加、编辑、删除批注；写入 `word/comments.xml`，保留批注范围/引用锚点并在正文渲染批注标记；编辑段落时保留已有批注锚点。
- WPS 风格底部状态栏显示字符数（不含空白）及缩放控件（缩小 / 100% / 放大），顶部工具栏更紧凑。
- 查找与替换（`Ctrl+F`）：搜索段落与表格单元格，支持替换当前和全部替换；替换保留段落/单元格结构以及图片等非文本内容。
- 撤销/重做。

### Excel（`.xlsx` / `.xlsm` / `.xltx` / `.xltm`）
- 多工作表标签：切换、新增、双击或按钮重命名、删除。
- 单元格内容：文本、数字、布尔值、公式（`=SUM(...)`、`=AVERAGE(...)`、`=MIN(...)`、`=MAX(...)`、`=COUNT(...)` 及四则运算），实时计算并显示结果；选中单元格后直接键入字符即可替换内容，`F2` 进入行内编辑。
- 单元格格式：粗体、斜体、下划线、字号、文字颜色、填充颜色与清除填充，水平/垂直对齐。
- 多单元格选区：拖拽框选、`Shift+点击` 或 `Shift+方向键` 扩展选区、`Ctrl+A` 选择当前表全部区域；点击行号/列标选择整行/整列，`Shift+点击` 扩展多行或多列；整块格式、对齐和清空都会应用到整个选区。
- 剪贴板：工具栏或 `Ctrl+C` / `Ctrl+X` / `Ctrl+V` 支持多行多列复制、剪切与粘贴；内部复制会保留字体、填充和对齐，外部粘贴支持 TSV（含制表符、换行和引号转义）；`Delete` 清空选区内容。
- 结构操作：在选中行上方插入行、删除当前行、插入/删除当前列、清空单元格，调整列宽与行高；行列插入/删除同步移动单元格引用、列宽、合并区域和自动筛选范围。
- 合并单元格：选择多单元格区域后执行“合并单元格”写入 `mergeCells` 并保留左上角内容；选中合并区域执行“取消合并单元格”移除 `mergeCells`。
- 填充柄与公式相对引用：选区右下角显示填充柄，向下/向右拖拽可按源区域周期复制值和样式；公式中的相对 A1 引用按行/列增量改写，保留 `$` 绝对引用、字符串字面量和带引号的跨表引用。
- 冻结窗格：选择目标单元格后点击“冻结至当前单元格”冻结上方行与左侧列，支持只冻结首行/首列或多行多列；“取消冻结窗格”恢复滚动。
- 排序：按当前列升序/降序排序当前数据区域或所选区域；支持数值/文本/空白排序，自动识别表头行，排序范围包含合并单元格时拒绝并提示。
- 自动筛选：对当前数据区域或选区启用 `autoFilter`，表头显示筛选按钮；可按列打开值列表并多选或搜索值，支持清除单列筛选和取消全部筛选，隐藏行写入 `hidden` 状态并随文档保存。
- 公式引用同步：插入/删除行或列时同步改写当前工作簿公式中的 A1 引用与区域（支持 `$` 绝对引用、字符串字面量、带引号的跨表引用；删除引用目标时写为 `#REF!`），并清除受影响公式的缓存值以便重新计算。
- WPS 风格公式辅助：`Σ` 自动求和（`Alt+=`）对当前单元格上方或左侧的连续数值区域插入 `=SUM(...)`；底部工作表栏显示当前选区引用。
- 查找与替换（`Ctrl+F`）：跨工作表查找单元格并支持替换当前和全部替换。
- 合并单元格显示与编辑、数字格式显示、撤销/重做与保存。

### 旧版 Office（`.doc` / `.dot` / `.xls` / `.xlt` / `.ppt` / `.pps` / `.pot`）
- 打开时由 `trusted-worker` 调用本机转换器转为宏兼容 OOXML（`.docm` / `.xlsm` / `.pptm`），随后复用对应 Office 编辑器完成查看与编辑。
- 保存时由 worker 将编辑后的 OOXML 转回原旧格式字节，再由 Orca 写回原文件路径；原扩展名保持不变（`.doc`、`.xls`、`.ppt` 等）。
- WPS 风格兼容模式栏：在工具栏下方显示旧格式类型、保存时自动写回提示、实际转换引擎（Microsoft Office / WPS Office / LibreOffice），并提供“另存为新版”按钮，通过 worker 的 `toModern` 转换输出按扩展名对应的宏禁用新版格式：`.doc/.dot → .docx/.dotx`、`.xls/.xlt → .xlsx/.xltx`、`.ppt/.pps/.pot → .pptx/.ppsx/.potx`（通过 Orca `window.orca.files.saveAs`，环境不支持时自动隐藏）。
- 旧格式与标准 OOXML 格式功能对齐：直接复用全部编辑能力、工具栏、底部状态栏和语言切换；Word 的字体/高亮/缩进/表格列操作、Excel 的自动求和/直接键入/行列操作、PowerPoint 的底部缩放状态栏和自动适应画布都能在 `.doc` / `.xls` / `.ppt` 上使用。旧 `.pps` 回存旧格式时使用真实二进制幻灯片保存格式，而不是写出 OOXML ZIP 后沿用 `.pps` 后缀。
- 转换器优先级：本机 LibreOffice（`soffice`）→ Windows Office/WPS COM（Word/Excel/PowerPoint 或 WPS）。
- 文件内容按 16 KiB 分块通过插件 bridge 传输，单文件上限 128 MiB；转换在 worker 中排队执行，失败时清理临时目录和中间状态。
- 转换期间禁用宏与交互提示；不弹出 Office 窗口。转换依赖本机已安装的 Office、WPS 或 LibreOffice，未安装时会给出错误提示。
- 复杂版式、VBA 项目、图表和嵌入对象由本机转换器决定保真度；保存前建议在副本上验证重要旧文档。

### Draw.io（`.drawio` / `.drawio.xml` / `.dio`）
- 内置 draw.io 离线编辑器：多页图表、压缩与未压缩 XML、保留自定义 `mxfile` 属性、未保存修改约 200ms 后同步到 Orca 缓冲区，保存仍由 Orca 管理。
- 形状与编辑：内置通用、UML、ER、BPMN、流程图、基础形状与箭头库；支持拖放、连线、文本、样式面板、图层、撤销/重做、网格/背景/页面视图、画布缩放。
- 界面：支持中文、英语、繁体中文、日语、韩语、德语、法语、西班牙语、意大利语、荷兰语、波兰语、葡萄牙语、俄语、土耳其语；默认跟随 Orca 界面语言，也可在编辑器内切换并记忆选择。
- 导出：可从“编辑”菜单把选区或整张图复制为 PNG（4× 像素）或 SVG；文件保存通过 Orca 的 `Ctrl+S` 完成。
- 隔离帧内离线运行，不加载外部 CDN；云端文件、在线模板搜索、AI 功能、远程图片/字体与第三方插件不在当前离线模式范围内。

### PDF（`.pdf`）
- 内置离线 PDF 阅读器（PDF.js 4.10.38）：按页懒加载并显示在连续滚动列表中，支持文本层选择与复制。
- 工具栏提供上一页/下一页、页码跳转、书签目录、全文搜索与匹配高亮（上一个/下一个）、向左/向右旋转、缩小/放大、适应宽度与适应页面。
- 只读打开，不修改原 PDF；通过工具栏模式栏与状态栏显示当前页与缩放状态。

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

### Excalidraw（`.excalidraw` / `.excalidraw.json` / `.excalidraw.svg` / `.excalidraw.png`）
- 内置完整 Excalidraw 离线编辑器：手绘图形、文本、箭头、线条、图片、选择/移动/缩放、撤销/重做、复制粘贴、画布背景与主题设置。
- 支持将绘图场景嵌入 `.excalidraw.svg` / `.excalidraw.png` 中，并在 Orca 中打开后继续编辑；可导出 PNG/SVG 图像。
- 支持描边/背景/字体/透明度等样式面板、图层顺序、对齐、网格与吸附、缩放与平移；编辑内容通过 Orca 的缓冲区保存，支持自动保存与 `Ctrl+S`。
- 跟随 Orca 浅色/深色主题；隔离帧离线运行，隐藏无法访问的外部图形库浏览入口。
- 界面语言跟随 Orca，并提供 Excalidraw 多语言资源（中文、英语、日语、韩语、德语、法语、西班牙语等）。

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
| Draw.io | `Ctrl+Z` / `Ctrl+Shift+Z` / `Ctrl+S` | 撤销 / 重做 / 保存（由 Orca 管理） |
| Excalidraw | `Ctrl+Z` / `Ctrl+Shift+Z` / `Ctrl+S` | 撤销 / 重做 / 保存（由 Orca 管理） |
| PDF | `Ctrl+F` / `Enter` / `Shift+Enter` | 搜索 PDF / 下一个匹配 / 上一个匹配 |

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
- 文本格式（Excalidraw / Markdown）使用独立入口页：`editor/excalidraw/index.html`、`editor/markdown.html`；二进制格式（Office / XMind / PDF）共用 `editor/index.html` + `editor/main.mjs`。
- `editor/main.mjs` 按文件格式动态加载对应的编辑器模块，不会加载无关编辑器代码；PDF 通过 `editor/pdf-ui.mjs` 与 `editor/pdf-layout.mjs` 加载 `editor/vendor/pdfjs/`。
- Draw.io 编辑器使用独立入口页 `editor/drawio/index.html`，运行时与图形库资源位于 `editor/drawio/`；Excalidraw 编辑器使用 `editor/excalidraw/index.html` 与 `editor/excalidraw/image.html`，资源位于 `editor/excalidraw/assets/`。
- `editor/replace-utils.mjs` 提供 Office 编辑器共用的字面量、大小写不敏感替换逻辑（当前或全部替换，替换文本按字面值插入）。
- `editor/zip.mjs` 提供零依赖 ZIP 读写：使用 `CompressionStream` / `DecompressionStream`（`deflate-raw`），原样保留未修改条目的压缩字节；不支持 ZIP64 与加密 ZIP。
- 插件 frame 运行在严格 CSP 下（离线，`connect-src 'self' data: blob:`，禁止 iframe/eval），不加载外部 CDN；所有前端脚本与资源均在插件目录内加载。
- 第三方运行时均已固定版本并保留许可证/声明：Draw.io 离线运行时（`editor/drawio/`，Apache-2.0，源自 jgraph/drawio 32.6.1），Excalidraw 编辑器（`editor/excalidraw/`，MIT，随附 `THIRD_PARTY_NOTICES.txt`），PDF.js 4.10.38（`editor/vendor/pdfjs/`，Apache-2.0）。许可证与声明分别位于对应目录。

## 开发与测试

```bash
node --test index.test.mjs
node --test zip.test.mjs markdown-extra.test.mjs markdown-blocks-extra.test.mjs xmind-search.test.mjs xmind-extra.test.mjs pdf-layout.test.mjs i18n.test.mjs worker/legacy-convert.test.mjs
orca plugin test .
orca plugin validate . --json
orca plugin check . --json
```

- 测试覆盖：原生 ZIP 读写（含独立生成的 ZIP 测试样本）、OOXML 模型往返读写、PPTX/DOCX/XLSX 编辑往返与 Excel 单元格格式、Word 字体/删除线/高亮/缩进/表格列编辑、Excel 列插入删除（含单元格、列宽、合并区域）、Excel 冻结窗格/排序/自动筛选/公式引用同步、Excel 合并/取消合并与填充柄公式相对引用、Excel 剪贴板 TSV 编解码、DOCX 页面设置/图片插入/表格合并拆分、DOCX 分页符/页眉页脚/表格边框底纹/批注、DOCX/PPTX/XLSX 查找替换、旧格式转换映射（含现代 `.docx` / `.dotx` / `.xlsx` / `.xltx` / `.pptx` / `.ppsx` / `.potx` 导出计划与旧 `.pps` 保存格式）及分块传输、Markdown 安全渲染/表格/任务/图片/嵌套块/自动链接/查找匹配、XMind 搜索/复制子树/Markdown 导出、PDF 布局/旋转/适应缩放计算、全插件静态 i18n 标题字典检查；`orca plugin check` 验证全部自定义编辑器无 issue（第三方 Draw.io/Excalidraw bundle 的既有 `editor_eval` 警告除外）。

## 兼容性与限制

- 旧版 Office 支持依赖本机转换器：Windows 可用 Microsoft Office 或 WPS Office，跨平台可安装 LibreOffice（`soffice`）；均不可用时旧格式无法打开。转换由本机办公引擎完成，极复杂文档的往返保真度取决于该引擎。
- 轻量结构编辑（插入/删除行列等）只调整当前表的单元格与相关结构；公式引用同步覆盖工作簿内的普通公式 `A1` 引用/区域（含 `$` 与跨表引用），不支持共享公式、定义名称、条件格式或数据验证公式的重写，也不执行 Office 级公式重算；保存后由 Office 打开时计算。查找替换只处理文本/公式字符串，不评估公式结果；DOCX 替换会保留段落中的图片等非文本元素，但跨多个 run 的文本替换后以首个文本 run 的样式显示。
- 自动筛选支持按列值精确匹配（含空白值），不支持颜色/图标筛选、文本包含/数字区间条件或高级筛选；排序范围包含合并单元格时不会执行排序。
- Excel 合并选区如与现有合并单元格相交会拒绝，合并时保留左上角内容并清空区域内其他单元格内容；填充柄只向下/向右扩展，遇到合并区域会拒绝；公式相对引用改写不执行公式重算，保存后由 Office 重算。
- Word 合并/拆分按表格网格处理：支持向右合并、向下合并（可合并跨列矩形）和拆分已合并单元格，内容保留在左上单元格；不支持跨多个不连续区域的任意拖选合并。图片以 DrawingML inline 嵌入，支持页面内容宽度内等比缩放；页面设置作用于文档主体/最终 `sectPr`，暂不支持多节独立页面设置或水印。
- Word 分页符以 `w:br w:type="page"` 保存并在编辑画布显示分页标记，不提供真实分页排版引擎；页眉页脚编辑默认页眉/页脚的首个段落文本，暂不编辑奇偶页/首页不同、图片或表格页眉页脚；表格边框使用单线预设与尺寸/颜色，单元格底纹写入 `w:shd`；批注按段落或表格单元格锚定，不提供逐字符选区批注或批注回复/解决状态。
- “另存为新版”通过本机转换器输出按类型对应的宏禁用新版格式（`.doc→.docx`、`.dot→.dotx`、`.xls→.xlsx`、`.xlt→.xltx`、`.ppt→.pptx`、`.pps→.ppsx`、`.pot→.potx`），不会携带原文档 VBA 宏；保存回原旧格式时宏的保留取决于本机 Office/WPS。
- 标准模式的“另存为副本”保持当前 OOXML 容器类型（`.docx` / `.docm` / `.xlsx` / `.xlsm` / `.pptx` / `.pptm` 等）原样导出。
- 旧格式编辑期间使用临时 OOXML 文件；文件内容不会上传到网络。转换进程会禁用宏和交互提示，但请仅打开可信来源文档。
- 原生 ZIP 实现要求运行环境支持 `CompressionStream("deflate-raw")` / `DecompressionStream("deflate-raw")`（Orca 桌面端 Chromium 支持）；不支持 ZIP64 或加密 ZIP 文档。
- XMind 旧版 `content.xml` / 裸 XML 文件为只读；现代 `content.json` 支持上述轻量编辑。
- Office 复杂对象（图表、SmartArt、修订等）不保证完整编辑回写；PDF 为只读查看，不提供 PDF 内容编辑。
- Draw.io 在离线模式不提供云端存储、在线模板搜索、AI、远程图片/字体、MathJax、Visio/Mermaid 导入与第三方插件市场；导出菜单中的 PNG/SVG 图像为剪贴板导出，文件保存由 Orca 处理。Draw.io 运行时对超大/异常 XML 文件有大小与页面/元素上限保护。
- Excalidraw 的图形库浏览入口依赖外部站点，离线模式下隐藏；仅使用本地保存的图形库与内置资源。`.excalidraw.svg` / `.excalidraw.png` 需要其中包含嵌入绘图场景才能编辑。
- Markdown / PDF 使用 `option` 优先级，可在 Orca 的“打开方式/文件视图”中切回其他编辑器；Draw.io / Excalidraw 使用 `default` 优先级。

## License

本项目使用 MIT License。随附的 Draw.io 运行时（Apache-2.0）、Excalidraw 编辑器（MIT，含第三方声明）与 PDF.js（Apache-2.0）保留各自许可证与第三方声明文件，详见 `editor/drawio/LICENSE`、`editor/drawio/THIRD_PARTY_NOTICES.txt`、`editor/excalidraw/LICENSE`、`editor/excalidraw/THIRD_PARTY_NOTICES.txt` 与 `editor/vendor/pdfjs/LICENSE`。
