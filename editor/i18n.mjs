/**
 * Minimal zh/en localization for Office Studio editor frames.
 * - Language: stored preference (`orca.storage` / localStorage) else Orca locale / navigator.language.
 * - Static UI: templates are authored in Chinese; `applyI18n(root)` swaps text nodes and
 *   title/placeholder attributes to English (and back) in place, preserving editor state.
 * - Dynamic UI: `t(zh, en)` picks the current language at render time.
 */

const STORAGE_KEY = "uiLanguage";
const SUPPORTED = new Set(["zh", "en"]);

const listeners = new Set();
let currentLang = detectLanguage();

function detectLanguage() {
  try {
    const loc = String(
      (typeof window !== "undefined" && window.orca?.locale) ||
        (typeof navigator !== "undefined" && navigator.language) ||
        "",
    ).toLowerCase();
    if (loc.startsWith("zh")) return "zh";
    if (loc.startsWith("en")) return "en";
  } catch {
    // ignore
  }
  return "zh";
}

export function getLang() {
  return currentLang;
}

export function t(zh, en) {
  return currentLang === "zh" ? zh : en;
}

/** Convert worker converter identifiers into user-facing engine names. */
export function friendlyConverter(converter) {
  const key = String(converter || "").trim().toLowerCase();
  if (key === "word") return "Microsoft Word";
  if (key === "excel") return "Microsoft Excel";
  if (key === "powerpoint") return "Microsoft PowerPoint";
  if (key === "libreoffice" || key === "soffice") return "LibreOffice";
  if (key === "wps" || key === "kwps" || key === "ket" || key === "kwpp") return "WPS Office";
  if (key === "office") return "Microsoft Office";
  return converter || "Office";
}

export async function initI18n() {
  let saved = null;
  try {
    const value = await window.orca?.storage?.get(STORAGE_KEY);
    if (SUPPORTED.has(value)) saved = value;
  } catch {
    // storage capability unavailable: fall through
  }
  if (!saved) {
    try {
      const value = window.localStorage?.getItem(STORAGE_KEY);
      if (SUPPORTED.has(value)) saved = value;
    } catch {
      // ignore
    }
  }
  currentLang = saved || detectLanguage();
  return currentLang;
}

export function setLang(lang) {
  if (!SUPPORTED.has(lang) || lang === currentLang) return;
  currentLang = lang;
  try {
    const pending = window.orca?.storage?.set(STORAGE_KEY, lang);
    pending?.catch?.(() => {});
  } catch {
    // ignore
  }
  try {
    window.localStorage?.setItem(STORAGE_KEY, lang);
  } catch {
    // ignore
  }
  for (const fn of listeners) {
    try {
      fn(lang);
    } catch {
      // a listener must not break the switch
    }
  }
}

export function onLanguageChange(fn) {
  listeners.add(fn);
  return () => listeners.delete(fn);
}

// Chinese UI string -> English UI string. Keys must match template text/title/placeholder exactly.
const EN = {
  // Shared / save states / errors
  "正在加载文档…": "Loading document…",
  "已修改": "Modified",
  "保存中…": "Saving…",
  "已保存": "Saved",
  "外部修改冲突": "External change conflict",
  "文件过大": "File too large",
  "保存失败": "Save failed",
  "只读": "Read-only",
  "已选择": "Selected",
  "撤销 (Ctrl+Z)": "Undo (Ctrl+Z)",
  "重做 (Ctrl+Shift+Z)": "Redo (Ctrl+Shift+Z)",
  "查找 (Ctrl+F)": "Find (Ctrl+F)",
  "保存 (Ctrl+S)": "Save (Ctrl+S)",
  "查找": "Find",
  "保存": "Save",
  "删除": "Delete",
  "复制": "Duplicate",
  "复制 (Ctrl+C)": "Copy (Ctrl+C)",
  "剪切 (Ctrl+X)": "Cut (Ctrl+X)",
  "粘贴 (Ctrl+V)": "Paste (Ctrl+V)",
  "复制 (Ctrl+D)": "Duplicate (Ctrl+D)",
  "隐藏": "Hidden",
  "重置": "Reset",
  "适应": "Fit",
  "0 条": "0 matches",
  "未知": "unknown",
  "兼容模式": "Compatibility mode",
  "旧格式编辑 · 保存时自动写回原格式": "Legacy editing · saves convert back to the original format",
  "转换引擎": "Conversion engine",
  "另存为新版 Office 格式": "Save as a modern Office format",
  "另存为新版": "Save as modern",
  "标准模式": "Standard mode",
  "OOXML 直接编辑 · 保存时原样写回": "Direct OOXML editing · saves write back unchanged",
  "编辑引擎": "Editing engine",
  "内置无损编辑器": "Built-in lossless editor",
  "另存为 Office 副本": "Save a copy as an Office file",
  "另存为副本": "Save a copy",
  "编辑模式": "Edit mode",

  // Markdown editor
  "0 字符": "0 chars",
  "加粗 (Ctrl+B)": "Bold (Ctrl+B)",
  "斜体 (Ctrl+I)": "Italic (Ctrl+I)",
  "引用": "Quote",
  "行内代码": "Inline code",
  "代码块": "Code block",
  "无序列表": "Bullet list",
  "有序列表": "Numbered list",
  "任务列表": "Task list",
  "链接": "Link",
  "分栏": "Split",
  "编辑": "Edit",
  "预览": "Preview",
  "在此输入 Markdown…": "Type Markdown here…",
  "图片": "image",
  "链接文字": "link text",

  // PDF viewer
  "正在加载 PDF…": "Loading PDF…",
  "上一页": "Previous page",
  "向左旋转": "Rotate left",
  "向右旋转": "Rotate right",
  "下一页": "Next page",
  "页码": "Page number",
  "适应宽度": "Fit width",
  "适应页面": "Fit page",
  "无法打开 PDF 文档。": "Unable to open PDF document.",
  "书签": "Bookmarks",
  "搜索 PDF…": "Search PDF…",
  "搜索 PDF (Ctrl+F)": "Search PDF (Ctrl+F)",

  // XMind viewer
  "0 主题": "0 topics",
  "适应窗口": "Fit window",
  "展开全部": "Expand all",
  "折叠全部": "Collapse all",
  "正在加载 XMind…": "Loading XMind…",
  "无法打开 XMind 文件。": "Unable to open XMind file.",
  "未命名": "Untitled",
  "未找到思维导图内容": "No mind map content found",

  // Alignment glyphs
  "左": "L",
  "右": "R",
  "中": "C",
  "两": "J",
  "上": "T",
  "下": "B",

  // DOCX
  "0 个段落": "0 paragraphs",
  "段落样式": "Paragraph style",
  "正文": "Normal",
  "标题 1": "Heading 1",
  "标题 2": "Heading 2",
  "标题 3": "Heading 3",
  "分割线": "Horizontal rule",
  "插入图片": "Insert image",
  "图片描述": "alt text",
  "查找…": "Find…",
  "替换为…": "Replace with…",
  "替换为": "Replace with",
  "替换": "Replace",
  "替换当前": "Replace current",
  "全部替换": "Replace all",
  "关闭": "Close",
  "字号(pt)": "Font size (pt)",
  "行距": "Line spacing",
  "默认字体": "Default font",
  "宋体": "SimSun",
  "黑体": "SimHei",
  "微软雅黑": "Microsoft YaHei",
  "仿宋": "FangSong",
  "楷体": "KaiTi",
  "加粗": "Bold",
  "斜体": "Italic",
  "下划线": "Underline",
  "删除线": "Strikethrough",
  "文本高亮": "Text highlight",
  "无高亮": "No highlight",
  "黄色": "Yellow",
  "绿色": "Green",
  "青色": "Cyan",
  "蓝色": "Blue",
  "红色": "Red",
  "减少缩进": "Decrease indent",
  "增加缩进": "Increase indent",
  "水平左对齐": "Align left",
  "水平右对齐": "Align right",
  "单元格顶对齐": "Align cell top",
  "单元格垂直居中": "Center cell vertically",
  "单元格底对齐": "Align cell bottom",
  "文字颜色": "Text color",
  "文字": "Text",
  "+ 段落": "+ Paragraph",
  "+ 表格": "+ Table",
  "列宽": "Col W",
  "行高": "Row H",
  "切换目录": "Toggle outline",
  "目录": "Outline",
  "搜索文档文本及表格…": "Search document text and tables…",
  "文档目录": "Document outline",
  "展开全部": "Expand all",
  "折叠全部": "Collapse all",
  "筛选标题…": "Filter headings…",
  "筛选标题": "Filter headings",
  "没有标题样式": "No heading styles",
  "新段落": "New paragraph",
  "新文本": "New text",
  "添加段落": "Add paragraph",
  "添加表格": "Add table",
  "删除当前块": "Delete block",
  "插入行": "Insert row",
  "删除行": "Delete row",
  "插入列": "Insert column",
  "删除列": "Delete column",
  "重置缩放": "Reset zoom",
  "插入本地图片": "Insert local image",
  "合并右侧单元格": "Merge cell right",
  "合并下方单元格": "Merge cell down",
  "拆分单元格": "Split cell",
  "页面设置": "Page setup",
  "纸张": "Paper",
  "方向": "Orientation",
  "自定义": "Custom",
  "宽度 (cm)": "Width (cm)",
  "高度 (cm)": "Height (cm)",
  "页边距 (cm)": "Margins (cm)",
  "上边距": "Top margin",
  "右边距": "Right margin",
  "下边距": "Bottom margin",
  "左边距": "Left margin",
  "纵向": "Portrait",
  "横向": "Landscape",
  "应用": "Apply",
  "插入分页符": "Insert page break",
  "分页符": "Page break",
  "页眉页脚": "Header & footer",
  "页眉": "Header",
  "页脚": "Footer",
  "输入页眉文字…": "Enter header text…",
  "输入页脚文字…": "Enter footer text…",
  "批注": "Comments",
  "添加批注": "Add comment",
  "更新批注": "Update comment",
  "输入批注…": "Write a comment…",
  "暂无批注": "No comments yet",
  "请选择段落或表格单元格": "Select a paragraph or table cell",
  "目标：": "Target: ",
  "当前段落": "Current paragraph",
  "未知作者": "Unknown author",
  "编辑": "Edit",
  "表格边框样式": "Table border style",
  "全部边框": "All borders",
  "外侧边框": "Outside borders",
  "内部边框": "Inside borders",
  "无边框": "No borders",
  "边框粗细": "Border width",
  "边框颜色": "Border color",
  "应用表格边框": "Apply table borders",
  "单元格底纹": "Cell shading",
  "无底纹": "No shading",
  "合并单元格": "Merge cells",
  "取消合并单元格": "Unmerge cells",
  "拖拽填充": "Drag to fill",

  // XLSX
  "0 个工作表": "0 sheets",
  "单元格": "Cell",
  "单元格左对齐": "Align cell left",
  "单元格居中": "Center cell",
  "单元格右对齐": "Align cell right",
  "在当前行上方插入": "Insert above current row",
  "删除当前行": "Delete current row",
  "按当前列升序排序": "Sort ascending by current column",
  "按当前列降序排序": "Sort descending by current column",
  "筛选 / 取消筛选": "Filter / clear filter",
  "冻结至当前单元格": "Freeze to current cell",
  "取消冻结窗格": "Unfreeze panes",
  "筛选此列": "Filter this column",
  "清除筛选": "Clear filter",
  "全选": "Select all",
  "筛选": "Filter",
  "搜索值…": "Search values…",
  "搜索筛选项": "Search filter values",
  "(空白)": "(Blanks)",
  "已应用筛选": "Filter applied",
  "清空单元格 (Delete)": "Clear cell (Delete)",
  "自动求和 (Alt+=)": "AutoSum (Alt+=)",
  "重命名当前工作表": "Rename current sheet",
  "输入值或公式(=SUM(A1:A5))，按 Enter…": "Enter a value or formula (=SUM(A1:A5)), then press Enter…",
  "搜索所有工作表单元格…": "Search all sheet cells…",
  "添加新工作表": "Add new sheet",
  "+ 工作表": "+ Sheet",
  "删除当前工作表": "Delete current sheet",
  "删除工作表": "Delete sheet",
  "无法加载工作表。": "Unable to load sheet.",
  "新工作表名称：": "New sheet name:",

  // PPTX
  "+ 文本": "+ Text",
  "添加文本框": "Add text box",
  "添加形状": "Add shape",
  "+ 形状…": "+ Shape…",
  "矩形": "Rectangle",
  "圆角矩形": "Rounded rectangle",
  "圆 / 椭圆": "Ellipse",
  "三角形": "Triangle",
  "菱形": "Diamond",
  "右箭头": "Right arrow",
  "左箭头": "Left arrow",
  "下箭头": "Down arrow",
  "V 形": "Chevron",
  "六边形": "Hexagon",
  "添加箭头线": "Add arrow line",
  "+ 箭头": "+ Arrow",
  "添加 3×3 表格": "Add 3×3 table",
  "插入图片文件": "Insert image file",
  "+ 图片": "+ Image",
  "幻灯片背景色": "Slide background",
  "背景": "Background",
  "恢复为默认主题背景": "Reset to theme background",
  "演讲者备注": "Speaker notes",
  "备注": "Notes",
  "幻灯片列表": "Slide list",
  "列表": "List",
  "缩小": "Zoom out",
  "放大": "Zoom in",
  "演示模式 (F5)": "Presentation mode (F5)",
  "演示": "Present",
  "字体": "Font",
  "减小字号": "Decrease font size",
  "增大字号": "Increase font size",
  "切换项目符号": "Toggle bullets",
  "两端对齐": "Justify",
  "填充颜色": "Fill color",
  "填充": "Fill",
  "无填充": "No fill",
  "透明": "None",
  "不透明度": "Opacity",
  "边框颜色": "Line color",
  "线条": "Line",
  "线条粗细": "Line width",
  "线条样式": "Line style",
  "实线": "Solid",
  "虚线": "Dashed",
  "点线": "Dotted",
  "无边框": "No border",
  "旋转 15°": "Rotate 15°",
  "重置旋转": "Reset rotation",
  "所选单元格背景色": "Selected cell fill",
  "单元格背景": "Cell fill",
  "单元格背景透明": "Transparent cell background",
  "所选列宽(px)": "Selected column width (px)",
  "所选行高(px)": "Selected row height (px)",
  "左对齐": "Align left",
  "右对齐": "Align right",
  "顶对齐": "Align top",
  "底对齐": "Align bottom",
  "垂直居中": "Center vertically",
  "垂直顶对齐": "Align top",
  "垂直底对齐": "Align bottom",
  "水平等距分布 (3 个及以上)": "Distribute horizontally (3+ objects)",
  "垂直等距分布 (3 个及以上)": "Distribute vertically (3+ objects)",
  "幻灯片水平居中": "Center slide horizontally",
  "幻灯片垂直居中": "Center slide vertically",
  "上移一层": "Bring forward",
  "下移一层": "Send backward",
  "置于顶层": "Bring to front",
  "置于底层": "Send to back",
  "前": "Fwd",
  "后": "Back",
  "顶": "Front",
  "底": "Bottom",
  "上移": "Move up",
  "下移": "Move down",
  "搜索幻灯片文本、表格、备注…": "Search slide text, tables, notes…",
  "幻灯片": "Slides",
  "+ 新建幻灯片": "+ New slide",
  "编辑后自动保存": "Saved automatically on edit",
  "输入此幻灯片的演讲者备注…": "Enter speaker notes for this slide…",
  "退出 (Esc)": "Exit (Esc)",
  "删除 (Delete)": "Delete (Delete)",
  "展开": "Expand",
  "折叠": "Collapse",
  "新增子主题": "Add child topic",
  "新增同级主题": "Add sibling topic",
  "重命名": "Rename",
  "删除主题": "Delete topic",
  "新主题": "New topic",
  "添加文本": "Add text",
  "文本": "Text",
  "编辑备注": "Edit notes",
  "上移主题": "Move topic up",
  "下移主题": "Move topic down",
  "新增画布": "Add sheet",
  "删除画布": "Delete sheet",
  "重命名画布": "Rename sheet",
  "减少缩进 (Alt+Shift+←)": "Outdent (Alt+Shift+Left)",
  "增加缩进 (Alt+Shift+→)": "Indent (Alt+Shift+Right)",
  "搜索主题或备注": "Search topics or notes",
  "搜索主题或备注 (Ctrl+F)": "Search topics or notes (Ctrl+F)",
  "上一个匹配 (Shift+Enter)": "Previous match (Shift+Enter)",
  "下一个匹配 (Enter)": "Next match (Enter)",
  "新增子主题 (Tab)": "Add child topic (Tab)",
  "新增同级主题 (Enter)": "Add sibling topic (Enter)",
  "复制主题 (Ctrl+D)": "Duplicate topic (Ctrl+D)",
  "复制画布": "Duplicate sheet",
  "导出 Markdown": "Export Markdown",
  "当前环境不支持导出保存": "Export is unavailable in this environment",
  "新画布": "New sheet",
  "中心主题": "Central Topic",
  "确定": "OK",
  "取消": "Cancel",
  "水平居中": "Center horizontally",
  "表格": "Table",
  "列 1": "Column 1",
  "列 2": "Column 2",
  "内容": "Cell",
  "粗体": "Bold",
  "删除当前画布？": "Delete current sheet?",
  "第": "Page",
  "上一个匹配": "Previous match",
  "下一个匹配": "Next match",
  "1 个块": "1 block",
  "1 个工作表": "1 sheet",
};

const ZH = Object.fromEntries(Object.entries(EN).map(([zh, en]) => [en, zh]));

function translateDynamic(text, target) {
  let m;
  if (target === "en") {
    if ((m = text.match(/^(\d+) 个块$/))) return `${m[1]} ${m[1] === "1" ? "block" : "blocks"}`;
    if ((m = text.match(/^(\d+) 个工作表$/))) return `${m[1]} ${m[1] === "1" ? "sheet" : "sheets"}`;
    if ((m = text.match(/^(\d+) 个段落$/))) return `${m[1]} ${m[1] === "1" ? "paragraph" : "paragraphs"}`;
    if ((m = text.match(/^(\d+) 页$/))) return `${m[1]} ${m[1] === "1" ? "slide" : "slides"}`;
    if ((m = text.match(/^已选择 (\d+) 个$/))) return `${m[1]} selected`;
    if ((m = text.match(/^表格单元格（第 (\d+) 行，第 (\d+) 列）$/)))
      return `Table cell (row ${m[1]}, col ${m[2]})`;
    if ((m = text.match(/^(\d+) 条$/))) return `${m[1]} ${m[1] === "1" ? "match" : "matches"}`;
    if ((m = text.match(/^(\d+) 字符$/))) return `${m[1]} chars`;
    if ((m = text.match(/^(\d+) 主题$/))) return `${m[1]} ${m[1] === "1" ? "topic" : "topics"}`;
    if ((m = text.match(/^(\d+) 图形$/))) return `${m[1]} ${m[1] === "1" ? "shape" : "shapes"}`;
    if ((m = text.match(/^(\d+) 元素$/))) return `${m[1]} ${m[1] === "1" ? "element" : "elements"}`;
  } else {
    if ((m = text.match(/^(\d+) blocks?$/))) return `${m[1]} 个块`;
    if ((m = text.match(/^(\d+) sheets?$/))) return `${m[1]} 个工作表`;
    if ((m = text.match(/^(\d+) paragraphs?$/))) return `${m[1]} 个段落`;
    if ((m = text.match(/^(\d+) slides?$/))) return `${m[1]} 页`;
    if ((m = text.match(/^(\d+) selected$/))) return `已选择 ${m[1]} 个`;
    if ((m = text.match(/^Table cell \(row (\d+), col (\d+)\)$/)))
      return `表格单元格（第 ${m[1]} 行，第 ${m[2]} 列）`;
    if ((m = text.match(/^(\d+) matches?$/))) return `${m[1]} 条`;
    if ((m = text.match(/^(\d+) chars$/))) return `${m[1]} 字符`;
    if ((m = text.match(/^(\d+) topics?$/))) return `${m[1]} 主题`;
    if ((m = text.match(/^(\d+) shapes?$/))) return `${m[1]} 图形`;
    if ((m = text.match(/^(\d+) elements?$/))) return `${m[1]} 元素`;
  }
  return null;
}

function translateText(text, target) {
  if (!text) return text;
  if (target === "en") {
    if (Object.prototype.hasOwnProperty.call(EN, text)) return EN[text];
    return translateDynamic(text, "en");
  }
  if (Object.prototype.hasOwnProperty.call(ZH, text)) return ZH[text];
  return translateDynamic(text, "zh");
}

 const ATTRS = ["title", "placeholder", "aria-label"];

 // Editor chrome only: never rewrite user document content or editable fields.
 const SKIP_SELECTOR = [
   "[data-i18n-skip]",
   "[data-role='doc-page']",
   "[data-role='grid-wrap']",
   "[data-role='sheet-tabs']",
   "[data-role='slide-stage']",
   "[data-role='outline-list'] button",
   "[data-role='md-preview']",
   "[data-role='xmind-map']",
   ".thumb-frame",
   "[contenteditable='true']",
 ].join(", ");

 function shouldSkip(el) {
   return Boolean(el.closest?.(SKIP_SELECTOR));
 }

 /** Translate static text nodes and title/placeholder attributes in place. */
 export function applyI18n(root) {
   const scope = root || (typeof document !== "undefined" ? document.body : null);
   if (!scope) return;
   const target = currentLang;

   // Elements that need distinct text per language (e.g. vertical-center "中" -> "M").
   scope.querySelectorAll?.("[data-en-text]").forEach((el) => {
     if (shouldSkip(el)) return;
     if (!el.hasAttribute("data-zh-text")) el.setAttribute("data-zh-text", el.textContent);
     el.textContent = target === "en" ? el.getAttribute("data-en-text") : el.getAttribute("data-zh-text");
   });

   scope.querySelectorAll?.(ATTRS.map((a) => `[${a}]`).join(",")).forEach((el) => {
     if (shouldSkip(el)) return;
     for (const a of ATTRS) {
       if (!el.hasAttribute(a)) continue;
       const current = el.getAttribute(a);
       const next = translateText(current, target);
       if (next && next !== current) el.setAttribute(a, next);
     }
   });

   const doc = scope.ownerDocument || (typeof document !== "undefined" ? document : null);
   if (!doc || typeof doc.createTreeWalker !== "function") return;
   const walker = doc.createTreeWalker(scope, NodeFilter.SHOW_TEXT);
   const nodes = [];
   while (walker.nextNode()) nodes.push(walker.currentNode);
   for (const node of nodes) {
     const parent = node.parentElement;
     if (!parent || shouldSkip(parent)) continue;
     if (parent.closest?.("[data-en-text]")) continue;
     if (parent.closest?.("script, style, svg")) continue;
     const raw = node.nodeValue;
     const m = raw.match(/^(\s*)([\s\S]*?)(\s*)$/);
     if (!m || !m[2]) continue;
     const text = m[2];
     const next = translateText(text, target);
     if (next && next !== text) node.nodeValue = m[1] + next + m[3];
   }
 }
