/**
 * Lossless Word (.docx / .docm) viewer & editor mounted inside Office Studio.
 */

import { DocxDocument, DOCX_PAPER_SIZES } from "./ooxml/docx-model.mjs";
import { resolveCssFont } from "./render.mjs";
import { onLanguageChange, t } from "./i18n.mjs";
import { ICONS } from "./icons.mjs";
import {
  buildOutlineTree,
  collectCollapsibleBlocks,
  filterOutlineTree,
  flattenOutlineTree,
} from "./outline-tree.mjs";

const MAX_UNDO = 50;

export async function mountDocxEditor(container, { bytes, fileType, readOnly, onDirty, onSaveRequest }) {
  const docModel = await DocxDocument.load(bytes);

  container.innerHTML = `
    <div class="editor-root docx-root">
      <header class="toolbar docx-toolbar">
        <span class="badge badge-docx">${String(fileType || "DOCX").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="meta" class="meta-text">0 个段落</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "只读" : "已保存"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="undo" class="btn btn-icon icon-btn" title="撤销 (Ctrl+Z)" disabled>${ICONS.undo}</button>
          <button data-act="redo" class="btn btn-icon icon-btn" title="重做 (Ctrl+Shift+Z)" disabled>${ICONS.redo}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <select data-role="heading-select" class="select-ctrl" title="段落样式">
            <option value="0">正文</option>
            <option value="1">标题 1</option>
            <option value="2">标题 2</option>
            <option value="3">标题 3</option>
          </select>
          <select data-role="font-family" class="select-ctrl docx-font-select" title="字体">
            <option value="">默认字体</option>
            <option value="SimSun">宋体</option>
            <option value="SimHei">黑体</option>
            <option value="Microsoft YaHei">微软雅黑</option>
            <option value="FangSong">仿宋</option>
            <option value="KaiTi">楷体</option>
            <option value="Arial">Arial</option>
            <option value="Times New Roman">Times New Roman</option>
          </select>
          <input data-role="font-size" class="size-input" type="number" min="7" max="72" step="1" value="11" title="字号(pt)" />
          <select data-role="line-height" class="select-ctrl" title="行距">
            <option value="">行距</option>
            <option value="1">1.0×</option>
            <option value="1.15">1.15×</option>
            <option value="1.3">1.3×</option>
            <option value="1.5">1.5×</option>
            <option value="1.8">1.8×</option>
            <option value="2">2.0×</option>
          </select>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="bold" class="btn btn-icon" title="加粗"><b>B</b></button>
          <button data-act="italic" class="btn btn-icon" title="斜体"><i>I</i></button>
          <button data-act="underline" class="btn btn-icon" title="下划线"><u>U</u></button>
          <button data-act="strike" class="btn btn-icon" title="删除线"><s>S</s></button>
          <label class="color-chip color-chip-icon" title="文字颜色"><span class="color-glyph" aria-hidden="true">A</span><input data-role="color-text" type="color" value="#1c1c1e" /></label>
          <select data-role="highlight" class="select-ctrl docx-highlight-select" title="文本高亮">
            <option value="">无高亮</option>
            <option value="#fef08a">黄色</option>
            <option value="#bbf7d0">绿色</option>
            <option value="#a5f3fc">青色</option>
            <option value="#bfdbfe">蓝色</option>
            <option value="#fecaca">红色</option>
          </select>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="align-l" class="btn btn-icon icon-btn" title="水平左对齐">${ICONS.alignLeft}</button>
          <button data-act="align-c" class="btn btn-icon icon-btn" title="水平居中">${ICONS.alignCenter}</button>
          <button data-act="align-r" class="btn btn-icon icon-btn" title="水平右对齐">${ICONS.alignRight}</button>
          <button data-act="indent-dec" class="btn btn-icon icon-btn" title="减少缩进">${ICONS.indentDec}</button>
          <button data-act="indent-inc" class="btn btn-icon icon-btn" title="增加缩进">${ICONS.indentInc}</button>
          <button data-act="valign-t" class="btn btn-icon icon-btn" title="单元格顶对齐" hidden>${ICONS.valignTop}</button>
          <button data-act="valign-c" class="btn btn-icon icon-btn" title="单元格垂直居中" hidden>${ICONS.valignMiddle}</button>
          <button data-act="valign-b" class="btn btn-icon icon-btn" title="单元格底对齐" hidden>${ICONS.valignBottom}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="add-p" class="btn" title="添加段落">+ 段落</button>
          <button data-act="add-tbl" class="btn" title="添加表格">+ 表格</button>
          <button data-act="add-img" class="btn" title="插入本地图片">+ 图片</button>
          <button data-act="add-page-break" class="btn btn-icon icon-btn" title="插入分页符">${ICONS.pageBreak}</button>
          <input data-role="image-input" type="file" accept="image/png,image/jpeg,image/gif,image/webp,image/svg+xml" hidden />
          <span data-role="tbl-size-wrap" class="size-pair" hidden>
            <label class="size-chip" title="列宽">${ICONS.colWidth}<input data-role="tbl-col-w" class="size-input" type="number" min="30" max="700" step="10" /></label>
            <label class="size-chip" title="行高">${ICONS.rowHeight}<input data-role="tbl-row-h" class="size-input" type="number" min="18" max="400" step="4" /></label>
          </span>
          <button data-act="tbl-add-row" class="btn btn-icon icon-btn" title="插入行" hidden>${ICONS.insertRow}</button>
          <button data-act="tbl-del-row" class="btn btn-icon icon-btn" title="删除行" hidden>${ICONS.deleteRow}</button>
          <button data-act="tbl-add-col" class="btn btn-icon icon-btn" title="插入列" hidden>${ICONS.insertCol}</button>
          <button data-act="tbl-del-col" class="btn btn-icon icon-btn" title="删除列" hidden>${ICONS.deleteCol}</button>
          <button data-act="tbl-merge-right" class="btn btn-icon icon-btn" title="合并右侧单元格" hidden>${ICONS.mergeRight}</button>
          <button data-act="tbl-merge-down" class="btn btn-icon icon-btn" title="合并下方单元格" hidden>${ICONS.mergeDown}</button>
          <button data-act="tbl-split" class="btn btn-icon icon-btn" title="拆分单元格" hidden>${ICONS.splitCell}</button>
          <span data-role="tbl-format-group" class="toolbar-group" hidden>
            <select data-role="tbl-border-preset" class="select-ctrl" title="表格边框样式">
              <option value="all">全部边框</option>
              <option value="outside">外侧边框</option>
              <option value="inside">内部边框</option>
              <option value="none">无边框</option>
            </select>
            <select data-role="tbl-border-size" class="select-ctrl" title="边框粗细">
              <option value="4">0.5 pt</option>
              <option value="8">1 pt</option>
              <option value="12">1.5 pt</option>
              <option value="18">2.25 pt</option>
            </select>
            <label class="color-chip color-chip-icon" title="边框颜色"><span class="color-glyph" aria-hidden="true">▦</span><input data-role="tbl-border-color" type="color" value="#cbd5e1" /></label>
            <button data-act="tbl-border-apply" class="btn btn-icon icon-btn" title="应用表格边框">${ICONS.tableBorders}</button>
            <label class="color-chip color-chip-icon" title="单元格底纹"><span class="color-glyph" aria-hidden="true">▧</span><input data-role="tbl-fill" type="color" value="#ffffff" /></label>
            <button data-act="tbl-nofill" class="btn btn-icon icon-btn" title="无底纹" hidden>${ICONS.noFill}</button>
          </span>
          <button data-act="del-block" class="btn btn-icon icon-btn btn-danger" title="删除当前块">${ICONS.trash}</button>
        </div>
        <span class="spacer"></span>
        <div class="toolbar-group">
          <button data-act="page-setup" class="btn btn-icon icon-btn" title="页面设置">${ICONS.pageSetup}</button>
          <button data-act="comments-toggle" class="btn btn-icon icon-btn" title="批注">${ICONS.comment}</button>
          <button data-act="add-comment" class="btn btn-icon icon-btn" title="添加批注">${ICONS.addComment}</button>
          <button data-act="find" class="btn btn-icon icon-btn" title="查找 (Ctrl+F)">${ICONS.find}</button>
          <button data-act="outline" class="btn btn-icon icon-btn active" title="切换目录">${ICONS.outline}</button>
        </div>
        <div class="divider"></div>
        <button data-act="save" class="btn btn-primary" title="保存 (Ctrl+S)">保存</button>
      </header>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="搜索文档文本及表格…" />
        <input data-role="replace-input" class="search-input" type="text" placeholder="替换为…" title="替换为"${readOnly ? " disabled" : ""} />
        <button data-act="replace" class="btn" title="替换当前"${readOnly ? " disabled" : ""}>替换</button>
        <button data-act="replace-all" class="btn" title="全部替换"${readOnly ? " disabled" : ""}>全部替换</button>
        <span data-role="search-count" class="meta-text">0 条</span>
        <span data-role="replace-status" class="meta-text" data-i18n-skip hidden></span>
        <button data-act="search-prev" class="btn btn-icon">‹</button>
        <button data-act="search-next" class="btn btn-icon">›</button>
        <span class="spacer"></span>
        <button data-act="search-close" class="btn btn-icon">✕</button>
      </div>

      <div class="workspace">
        <aside data-role="outline-rail" class="outline-rail">
          <div class="rail-header outline-header">
            <span class="outline-title">
              <span class="meta-text">文档目录</span>
              <span data-role="outline-count" class="outline-count" aria-live="polite"></span>
            </span>
            <span class="outline-actions">
              <button data-act="outline-expand-all" class="btn btn-icon icon-btn outline-action" title="展开全部" aria-label="展开全部">${ICONS.expandAll}</button>
              <button data-act="outline-collapse-all" class="btn btn-icon icon-btn outline-action" title="折叠全部" aria-label="折叠全部">${ICONS.collapseAll}</button>
            </span>
          </div>
          <div class="outline-filter-wrap">
            <input data-role="outline-filter" class="outline-filter" type="search" placeholder="筛选标题…" title="筛选标题" aria-label="筛选标题" autocomplete="off" />
          </div>
          <div data-role="outline-list" class="outline-list" role="tree" aria-label="文档目录"></div>
        </aside>
        <main data-role="doc-viewport" class="canvas-viewport doc-viewport">
          <article data-role="doc-page" class="docx-page"></article>
        </main>
      </div>
      <footer class="editor-statusbar docx-statusbar">
        <span data-role="word-count" class="meta-text">0 字符</span>
        <span class="spacer"></span>
        <div class="toolbar-group">
          <button data-act="zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="zoom-reset" class="btn" title="重置缩放">100%</button>
          <button data-act="zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
        </div>
      </footer>
      <div data-role="page-setup-panel" class="docx-page-setup-panel" hidden>
        <div class="docx-panel-title">页面设置</div>
        <div class="docx-panel-grid">
          <label class="docx-panel-field">纸张
            <select data-role="ps-paper" class="select-ctrl">
              <option value="A4">A4</option>
              <option value="Letter">Letter</option>
              <option value="Legal">Legal</option>
              <option value="A5">A5</option>
              <option value="custom">自定义</option>
            </select>
          </label>
          <label class="docx-panel-field">方向
            <select data-role="ps-orient" class="select-ctrl">
              <option value="portrait">纵向</option>
              <option value="landscape">横向</option>
            </select>
          </label>
          <label class="docx-panel-field">宽度 (cm)
            <input data-role="ps-width" class="size-input ps-size-input" type="number" min="5" max="50" step="0.1" />
          </label>
          <label class="docx-panel-field">高度 (cm)
            <input data-role="ps-height" class="size-input ps-size-input" type="number" min="5" max="50" step="0.1" />
          </label>
        </div>
        <div class="docx-panel-subtitle">页边距 (cm)</div>
        <div class="docx-panel-grid">
          <label class="docx-panel-field">上边距
            <input data-role="ps-margin-top" class="size-input ps-size-input" type="number" min="0" max="12" step="0.1" />
          </label>
          <label class="docx-panel-field">右边距
            <input data-role="ps-margin-right" class="size-input ps-size-input" type="number" min="0" max="12" step="0.1" />
          </label>
          <label class="docx-panel-field">下边距
            <input data-role="ps-margin-bottom" class="size-input ps-size-input" type="number" min="0" max="12" step="0.1" />
          </label>
          <label class="docx-panel-field">左边距
            <input data-role="ps-margin-left" class="size-input ps-size-input" type="number" min="0" max="12" step="0.1" />
          </label>
        </div>
        <div class="docx-panel-subtitle">页眉页脚</div>
        <div class="docx-panel-grid">
          <label class="docx-panel-field docx-panel-full">页眉
            <input data-role="ps-header" class="select-ctrl ps-text-input" type="text" placeholder="输入页眉文字…" />
          </label>
          <label class="docx-panel-field docx-panel-full">页脚
            <input data-role="ps-footer" class="select-ctrl ps-text-input" type="text" placeholder="输入页脚文字…" />
          </label>
        </div>
        <div class="docx-panel-footer">
          <button data-act="ps-cancel" class="btn">取消</button>
          <button data-act="ps-apply" class="btn btn-primary">应用</button>
        </div>
      </div>
      <div data-role="comments-panel" class="docx-comments-panel" hidden>
        <div class="docx-panel-title">批注</div>
        <div data-role="comments-target" class="meta-text"></div>
        <textarea data-role="comment-input" class="docx-comment-input" rows="3" placeholder="输入批注…"></textarea>
        <div class="docx-panel-footer">
          <button data-act="comment-cancel" class="btn" hidden>取消</button>
          <button data-act="comment-save" class="btn btn-primary">添加批注</button>
        </div>
        <div data-role="comments-list" class="docx-comments-list"></div>
      </div>
    </div>
  `;

  const rootEl = container.querySelector(".docx-root");
  const qRole = (r) => rootEl.querySelector(`[data-role="${r}"]`);
  const qAct = (a) => rootEl.querySelector(`[data-act="${a}"]`);

  const metaEl = qRole("meta");
  const savePillEl = qRole("save-pill");
  const headingSelectEl = qRole("heading-select");
  const fontFamilyEl = qRole("font-family");
  const fontSizeEl = qRole("font-size");
  const lineHeightEl = qRole("line-height");
  const colorTextEl = qRole("color-text");
  const highlightEl = qRole("highlight");
  const wordCountEl = qRole("word-count");
  const tblSizeWrapEl = qRole("tbl-size-wrap");
  const tblColWEl = qRole("tbl-col-w");
  const tblRowHEl = qRole("tbl-row-h");
  const searchBarEl = qRole("search-bar");
  const searchInputEl = qRole("search-input");
  const replaceInputEl = qRole("replace-input");
  const searchCountEl = qRole("search-count");
  const replaceStatusEl = qRole("replace-status");
  const outlineRailEl = qRole("outline-rail");
  const outlineListEl = qRole("outline-list");
  const outlineFilterEl = qRole("outline-filter");
  const outlineCountEl = qRole("outline-count");
  const docViewportEl = qRole("doc-viewport");
  const pageEl = qRole("doc-page");
  const imageInputEl = qRole("image-input");
  const pageSetupPanelEl = qRole("page-setup-panel");
  const psPaperEl = qRole("ps-paper");
  const psOrientEl = qRole("ps-orient");
  const psWidthEl = qRole("ps-width");
  const psHeightEl = qRole("ps-height");
  const psMarginTopEl = qRole("ps-margin-top");
  const psMarginRightEl = qRole("ps-margin-right");
  const psMarginBottomEl = qRole("ps-margin-bottom");
  const psMarginLeftEl = qRole("ps-margin-left");
  const psHeaderEl = qRole("ps-header");
  const psFooterEl = qRole("ps-footer");
  const tblFormatGroupEl = qRole("tbl-format-group");
  const tblBorderPresetEl = qRole("tbl-border-preset");
  const tblBorderSizeEl = qRole("tbl-border-size");
  const tblBorderColorEl = qRole("tbl-border-color");
  const tblFillEl = qRole("tbl-fill");
  const commentsPanelEl = qRole("comments-panel");
  const commentsTargetEl = qRole("comments-target");
  const commentInputEl = qRole("comment-input");
  const commentsListEl = qRole("comments-list");
  const PX_PER_CM = 96 / 2.54;

  const st = {
    selectedBlock: 0,
    selectedCell: null, // { blockIndex, row, col }
    zoom: 1,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeEditor: null,
    outlineCollapsed: new Set(),
    outlineFilter: "",
    outlineActiveBlock: -1,
    outlineItems: [],
    commentsOpen: false,
    editingCommentId: null,
  };
  let outlineSuppressScrollSync = false;
  let outlineJumpTimer = 0;
  let outlineScrollRaf = 0;

  function finishOutlineJump() {
    outlineSuppressScrollSync = false;
    clearTimeout(outlineJumpTimer);
    docViewportEl.removeEventListener("scrollend", finishOutlineJump);
  }

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function pushUndo() {
    st.undoStack.push(docModel.captureXmlSnapshot());
    if (st.undoStack.length > MAX_UNDO) st.undoStack.shift();
    st.redoStack.length = 0;
  }

  function mutate(fn) {
    if (readOnly) return null;
    closeActiveEditor(true);
    pushUndo();
    const res = fn();
    if (res === false || res === -1) {
      st.undoStack.pop();
      return res;
    }
    render();
    onDirty();
    return res;
  }

  function undo() {
    if (readOnly || !st.undoStack.length) return;
    closeActiveEditor(true);
    st.redoStack.push(docModel.captureXmlSnapshot());
    docModel.restoreXmlSnapshot(st.undoStack.pop());
    render();
    onDirty();
  }

  function redo() {
    if (readOnly || !st.redoStack.length) return;
    closeActiveEditor(true);
    st.undoStack.push(docModel.captureXmlSnapshot());
    docModel.restoreXmlSnapshot(st.redoStack.pop());
    render();
    onDirty();
  }

  function closeActiveEditor(commit = true) {
    const active = st.activeEditor;
    if (!active) return;
    st.activeEditor = null;
    const { el, initialText, onCommit } = active;
    const nextText = el.value;
    if (commit && nextText !== initialText) onCommit(nextText);
    else render();
  }

  function openBlockEditor(blockIndex, targetEl, initialText, onCommit) {
    if (readOnly) return;
    closeActiveEditor(true);
    const ta = document.createElement("textarea");
    ta.className = "docx-inline-editor";
    ta.value = initialText;
    ta.rows = Math.max(2, initialText.split("\n").length);
    ta.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Escape") { e.preventDefault(); closeActiveEditor(false); }
      else if ((e.ctrlKey || e.metaKey) && e.key === "Enter") { e.preventDefault(); closeActiveEditor(true); }
    });
    ta.addEventListener("blur", () => closeActiveEditor(true));
    targetEl.textContent = "";
    targetEl.appendChild(ta);
    st.activeEditor = { el: ta, initialText, onCommit };
    ta.focus();
  }

  function renderParagraphRuns(target, block) {
    if (block.runs.length === 0 && block.images.length === 0) {
      target.innerHTML = `<span class="docx-empty-hint">&nbsp;</span>`;
      return;
    }
    for (const r of block.runs) {
      const span = document.createElement("span");
      span.textContent = r.text;
      const { fontFamily, fontWeight } = resolveCssFont(r.fontFamily, r.bold);
      span.style.fontFamily = fontFamily;
      span.style.fontWeight = String(fontWeight);
      span.style.fontSize = `${r.fontSizePt * (96 / 72)}px`;
      if (r.italic) span.style.fontStyle = "italic";
      const decos = [];
      if (r.underline) decos.push("underline");
      if (r.strike) decos.push("line-through");
      if (decos.length) span.style.textDecoration = decos.join(" ");
      span.style.color = r.color;
      if (r.highlight) span.style.background = r.highlight;
      target.appendChild(span);
    }
    for (const imgInfo of block.images) {
      const img = document.createElement("img");
      img.className = "docx-img";
      if (imgInfo.widthPx > 0) img.style.maxWidth = `${imgInfo.widthPx}px`;
      void docModel.getMediaUrl(imgInfo.mediaPath).then((url) => { if (url) img.src = url; });
      target.appendChild(img);
    }
  }

  function appendHighlightedText(target, text, query) {
    if (!query) {
      target.textContent = text;
      return;
    }
    const lowerText = text.toLowerCase();
    const lowerQuery = query.toLowerCase();
    let pos = 0;
    while (pos < text.length) {
      const hit = lowerText.indexOf(lowerQuery, pos);
      if (hit < 0) {
        target.appendChild(document.createTextNode(text.slice(pos)));
        break;
      }
      if (hit > pos) target.appendChild(document.createTextNode(text.slice(pos, hit)));
      const mark = document.createElement("mark");
      mark.className = "outline-match-mark";
      mark.textContent = text.slice(hit, hit + query.length);
      target.appendChild(mark);
      pos = hit + query.length;
    }
  }

  function revealOutlineActiveRow({ smooth = false } = {}) {
    const activeRow = outlineListEl.querySelector(".outline-row.active");
    if (!activeRow) return;
    const listRect = outlineListEl.getBoundingClientRect();
    const rowRect = activeRow.getBoundingClientRect();
    const margin = 6;
    if (rowRect.top >= listRect.top + margin && rowRect.bottom <= listRect.bottom - margin) return;
    const target = outlineListEl.scrollTop + (rowRect.top - listRect.top) - (listRect.height - rowRect.height) / 2;
    if (typeof outlineListEl.scrollTo === "function") {
      outlineListEl.scrollTo({ top: Math.max(0, target), behavior: smooth ? "smooth" : "auto" });
    } else {
      outlineListEl.scrollTop = Math.max(0, target);
    }
  }

  function updateOutlineActive(blockIndex, { reveal = true } = {}) {
    if (st.outlineActiveBlock === blockIndex) return;
    st.outlineActiveBlock = blockIndex;
    outlineListEl.querySelectorAll(".outline-row").forEach((rowEl) => {
      const active = Number(rowEl.dataset.blockIndex) === blockIndex;
      rowEl.classList.toggle("active", active);
      const link = rowEl.querySelector(".outline-item");
      if (!link) return;
      if (active) link.setAttribute("aria-current", "location");
      else link.removeAttribute("aria-current");
    });
    if (reveal) revealOutlineActiveRow();
  }

  function toggleOutlineNode(blockIndex) {
    if (st.outlineCollapsed.has(blockIndex)) st.outlineCollapsed.delete(blockIndex);
    else st.outlineCollapsed.add(blockIndex);
    renderOutline();
  }

  function jumpToOutlineItem(item) {
    closeActiveEditor(true);
    st.selectedBlock = item.blockIndex;
    st.selectedCell = null;
    st.outlineActiveBlock = item.blockIndex;
    render();
    const smooth =
      typeof window === "undefined" ||
      !window.matchMedia?.("(prefers-reduced-motion: reduce)").matches;
    outlineSuppressScrollSync = true;
    clearTimeout(outlineJumpTimer);
    docViewportEl.removeEventListener("scrollend", finishOutlineJump);
    requestAnimationFrame(() => {
      pageEl.querySelector(`[data-block-index="${item.blockIndex}"]`)?.scrollIntoView?.({
        behavior: smooth ? "smooth" : "auto",
        block: "start",
      });
      const supportsScrollEnd = "onscrollend" in docViewportEl;
      if (supportsScrollEnd) {
        docViewportEl.addEventListener("scrollend", finishOutlineJump, { once: true });
      }
      outlineJumpTimer = setTimeout(finishOutlineJump, supportsScrollEnd ? 1200 : smooth ? 900 : 120);
    });
  }

  function syncOutlineActiveFromScroll() {
    if (outlineSuppressScrollSync || outlineRailEl.hidden) return;
    const items = st.outlineItems;
    if (!items.length) return;
    const viewportRect = docViewportEl.getBoundingClientRect();
    const threshold =
      viewportRect.top + Math.min(140, Math.max(56, viewportRect.height * 0.22));
    let active = items[0].blockIndex;
    for (const item of items) {
      const el = pageEl.querySelector(`[data-block-index="${item.blockIndex}"]`);
      if (!el) continue;
      if (el.getBoundingClientRect().top <= threshold) active = item.blockIndex;
      else break;
    }
    if (active !== st.outlineActiveBlock) updateOutlineActive(active);
  }

  function renderOutline({ preserveScroll = true, reveal = true } = {}) {
    const prevScroll = outlineListEl.scrollTop;
    const items = docModel.getOutline();
    st.outlineItems = items;
    const tree = buildOutlineTree(items);
    const collapsible = collectCollapsibleBlocks(tree);
    for (const blockIndex of [...st.outlineCollapsed]) {
      if (!collapsible.has(blockIndex)) st.outlineCollapsed.delete(blockIndex);
    }
    const query = st.outlineFilter.trim();
    const filtering = Boolean(query);
    const filtered = filterOutlineTree(tree, query);
    const roots = filtered.roots;
    const total = items.length;
    const matchCount = filtered.matchCount;

    if (!items.some((item) => item.blockIndex === st.outlineActiveBlock)) {
      st.outlineActiveBlock = items.some((item) => item.blockIndex === st.selectedBlock)
        ? st.selectedBlock
        : items[0]?.blockIndex ?? -1;
    }

    outlineCountEl.textContent =
      total === 0 ? "" : filtering ? `${matchCount}/${total}` : String(total);
    qAct("outline-expand-all").disabled = total === 0 || filtering;
    qAct("outline-collapse-all").disabled = total === 0 || filtering;
    outlineListEl.textContent = "";

    if (total === 0) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.innerHTML = `<span class="outline-empty-icon" aria-hidden="true">${ICONS.outline}</span>`;
      const label = document.createElement("span");
      label.textContent = t("没有标题样式", "No heading styles");
      empty.appendChild(label);
      outlineListEl.appendChild(empty);
      return;
    }
    if (filtering && matchCount === 0) {
      const empty = document.createElement("div");
      empty.className = "outline-empty";
      empty.innerHTML = `<span class="outline-empty-icon" aria-hidden="true">${ICONS.find}</span>`;
      const label = document.createElement("span");
      label.textContent = t("没有匹配的标题", "No matching headings");
      empty.appendChild(label);
      outlineListEl.appendChild(empty);
      if (preserveScroll) outlineListEl.scrollTop = prevScroll;
      else outlineListEl.scrollTop = 0;
      return;
    }

    const rows = flattenOutlineTree(roots, {
      collapsed: st.outlineCollapsed,
      forceExpand: filtering,
    });
    for (const row of rows) {
      const rowEl = document.createElement("div");
      rowEl.className = "outline-row";
      if (row.blockIndex === st.outlineActiveBlock) rowEl.classList.add("active");
      if (row.matched) rowEl.classList.add("outline-matched");
      rowEl.dataset.blockIndex = String(row.blockIndex);
      rowEl.style.setProperty("--depth", String(Math.min(7, row.depth)));
      rowEl.setAttribute("role", "treeitem");
      rowEl.setAttribute("aria-level", String(row.depth + 1));
      if (row.hasChildren && !filtering) rowEl.setAttribute("aria-expanded", String(row.expanded));

      if (row.hasChildren && !filtering) {
        const toggle = document.createElement("button");
        toggle.type = "button";
        toggle.className = "outline-toggle";
        toggle.setAttribute("aria-expanded", String(row.expanded));
        const toggleLabel = row.expanded
          ? t("折叠子标题", "Collapse headings")
          : t("展开子标题", "Expand headings");
        toggle.setAttribute("aria-label", toggleLabel);
        toggle.title = toggleLabel;
        toggle.innerHTML = ICONS.chevronRight;
        toggle.addEventListener("click", (e) => {
          e.stopPropagation();
          toggleOutlineNode(row.blockIndex);
        });
        rowEl.appendChild(toggle);
      } else {
        const spacer = document.createElement("span");
        spacer.className = "outline-toggle-spacer";
        spacer.setAttribute("aria-hidden", "true");
        rowEl.appendChild(spacer);
      }

      const link = document.createElement("button");
      link.type = "button";
      link.className = `outline-item outline-lvl-${Math.min(6, row.level)}`;
      link.title = row.text;
      if (row.blockIndex === st.outlineActiveBlock) link.setAttribute("aria-current", "location");
      appendHighlightedText(link, row.text, filtering ? query : "");
      link.addEventListener("click", () => jumpToOutlineItem(row));
      rowEl.appendChild(link);

      if (row.hasChildren && !filtering && !row.expanded) {
        const badge = document.createElement("span");
        badge.className = "outline-badge";
        badge.textContent = `+${row.descendantCount}`;
        badge.title = t(
          `${row.descendantCount} 个隐藏子标题`,
          `${row.descendantCount} hidden headings`,
        );
        rowEl.appendChild(badge);
      }
      outlineListEl.appendChild(rowEl);
    }

    if (preserveScroll) outlineListEl.scrollTop = prevScroll;
    else outlineListEl.scrollTop = 0;
    if (reveal) revealOutlineActiveRow();
  }

  function syncPageSetupSizeInputs() {
    const paper = psPaperEl.value;
    const orient = psOrientEl.value;
    const custom = paper === "custom";
    psWidthEl.disabled = !custom;
    psHeightEl.disabled = !custom;
    if (!custom && DOCX_PAPER_SIZES[paper]) {
      let { w, h } = DOCX_PAPER_SIZES[paper];
      if (orient === "landscape") [w, h] = [h, w];
      psWidthEl.value = (w / 15 / PX_PER_CM).toFixed(2);
      psHeightEl.value = (h / 15 / PX_PER_CM).toFixed(2);
    }
  }

  function openPageSetupPanel() {
    const page = docModel.getPageSetup();
    psPaperEl.value = DOCX_PAPER_SIZES[page.paper] ? page.paper : "custom";
    psOrientEl.value = page.orientation;
    psWidthEl.value = (page.widthPx / PX_PER_CM).toFixed(2);
    psHeightEl.value = (page.heightPx / PX_PER_CM).toFixed(2);
    psMarginTopEl.value = (page.marginTopPx / PX_PER_CM).toFixed(2);
    psMarginRightEl.value = (page.marginRightPx / PX_PER_CM).toFixed(2);
    psMarginBottomEl.value = (page.marginBottomPx / PX_PER_CM).toFixed(2);
    psMarginLeftEl.value = (page.marginLeftPx / PX_PER_CM).toFixed(2);
    const hf = docModel.getHeaderFooter();
    psHeaderEl.value = hf.header || "";
    psFooterEl.value = hf.footer || "";
    syncPageSetupSizeInputs();
    pageSetupPanelEl.hidden = false;
  }

  function closePageSetupPanel() {
    pageSetupPanelEl.hidden = true;
  }

  function applyPageSetup() {
    const paper = psPaperEl.value;
    const orientation = psOrientEl.value === "landscape" ? "landscape" : "portrait";
    let widthPx;
    let heightPx;
    if (paper !== "custom" && DOCX_PAPER_SIZES[paper]) {
      let { w, h } = DOCX_PAPER_SIZES[paper];
      if (orientation === "landscape") [w, h] = [h, w];
      widthPx = w / 15;
      heightPx = h / 15;
    } else {
      widthPx = Number(psWidthEl.value) * PX_PER_CM;
      heightPx = Number(psHeightEl.value) * PX_PER_CM;
      if (!(widthPx > 0 && heightPx > 0)) return;
      if (orientation === "landscape" && widthPx < heightPx) [widthPx, heightPx] = [heightPx, widthPx];
      if (orientation === "portrait" && widthPx > heightPx) [widthPx, heightPx] = [heightPx, widthPx];
    }
    const margins = [
      psMarginTopEl.value,
      psMarginRightEl.value,
      psMarginBottomEl.value,
      psMarginLeftEl.value,
    ].map((value) => Number(value) * PX_PER_CM);
    if (margins.some((value) => !Number.isFinite(value) || value < 0)) return;
    const ok = mutate(() => {
      const pageOk = docModel.updatePageSetup({
        widthPx,
        heightPx,
        orientation,
        marginTopPx: margins[0],
        marginRightPx: margins[1],
        marginBottomPx: margins[2],
        marginLeftPx: margins[3],
      });
      if (!pageOk) return false;
      return docModel.updateHeaderFooter({
        header: psHeaderEl.value,
        footer: psFooterEl.value,
      });
    });
    if (ok === true) closePageSetupPanel();
  }

  async function measureImageFile(file) {
    try {
      if (typeof createImageBitmap === "function") {
        const bmp = await createImageBitmap(file);
        const dims = { width: bmp.width, height: bmp.height };
        bmp.close?.();
        if (dims.width > 0 && dims.height > 0) return dims;
      }
    } catch {
      // Fall back to HTMLImageElement below.
    }
    return new Promise((resolve) => {
      const url = URL.createObjectURL(file);
      const img = new Image();
      img.onload = () => {
        const dims = { width: img.naturalWidth || 480, height: img.naturalHeight || 320 };
        URL.revokeObjectURL(url);
        resolve(dims);
      };
      img.onerror = () => {
        URL.revokeObjectURL(url);
        resolve({ width: 480, height: 320 });
      };
      img.src = url;
    });
  }

  async function insertImageFile(file) {
    if (!file || readOnly) return;
    const dims = await measureImageFile(file);
    let buffer;
    try {
      buffer = await file.arrayBuffer();
    } catch {
      return;
    }
    const idx = mutate(() =>
      docModel.insertImage(st.selectedBlock, {
        bytes: new Uint8Array(buffer),
        mimeType: file.type || "image/png",
        widthPx: dims.width || 480,
        heightPx: dims.height || 320,
        name: file.name || "Image",
      }),
    );
    if (typeof idx === "number" && idx >= 0) {
      st.selectedBlock = idx;
      st.selectedCell = null;
      render();
    }
  }

  function currentCommentTarget() {
    const blocks = docModel.getBlocks();
    const block = blocks[st.selectedBlock];
    if (!block) return null;
    if (block.kind === "paragraph") {
      return {
        blockIndex: block.blockIndex,
        rowIndex: null,
        colIndex: null,
        label: t("当前段落", "Current paragraph"),
      };
    }
    if (
      block.kind === "table" &&
      st.selectedCell &&
      st.selectedCell.blockIndex === block.blockIndex
    ) {
      return {
        blockIndex: block.blockIndex,
        rowIndex: st.selectedCell.row,
        colIndex: st.selectedCell.col,
        label: t(
          `表格单元格（第 ${st.selectedCell.row + 1} 行，第 ${st.selectedCell.col + 1} 列）`,
          `Table cell (row ${st.selectedCell.row + 1}, col ${st.selectedCell.col + 1})`,
        ),
      };
    }
    return null;
  }

  function resetCommentDraft() {
    st.editingCommentId = null;
    commentInputEl.value = "";
  }

  function renderCommentsPanel() {
    commentsPanelEl.hidden = !st.commentsOpen;
    qAct("comments-toggle").classList.toggle("active", st.commentsOpen);
    if (!st.commentsOpen) return;
    const target = currentCommentTarget();
    commentsTargetEl.textContent = target
      ? `${t("目标：", "Target: ")}${target.label}`
      : t("请选择段落或表格单元格", "Select a paragraph or table cell");
    const saveBtn = qAct("comment-save");
    saveBtn.textContent = st.editingCommentId ? t("更新批注", "Update comment") : t("添加批注", "Add comment");
    saveBtn.disabled = readOnly;
    qAct("comment-cancel").hidden = !st.editingCommentId;
    commentInputEl.disabled = readOnly;
    const comments = docModel.getComments();
    commentsListEl.textContent = "";
    if (!comments.length) {
      const empty = document.createElement("div");
      empty.className = "docx-comments-empty";
      empty.textContent = t("暂无批注", "No comments yet");
      commentsListEl.appendChild(empty);
      return;
    }
    for (const comment of comments) {
      const item = document.createElement("div");
      item.className = "docx-comment-item";
      item.dataset.commentId = comment.id;
      if (st.editingCommentId === comment.id) item.classList.add("editing");
      const head = document.createElement("div");
      head.className = "docx-comment-head";
      const author = document.createElement("span");
      author.className = "docx-comment-author";
      author.textContent = comment.author || t("未知作者", "Unknown author");
      const time = document.createElement("span");
      time.className = "docx-comment-date";
      time.textContent = (comment.date || "").slice(0, 16).replace("T", " ");
      head.append(author, time);
      const text = document.createElement("div");
      text.className = "docx-comment-text";
      text.textContent = comment.text;
      const actions = document.createElement("div");
      actions.className = "docx-comment-actions";
      if (!readOnly) {
        const edit = document.createElement("button");
        edit.type = "button";
        edit.className = "btn";
        edit.textContent = t("编辑", "Edit");
        edit.addEventListener("click", () => {
          st.editingCommentId = comment.id;
          commentInputEl.value = comment.text;
          renderCommentsPanel();
          commentInputEl.focus();
        });
        const del = document.createElement("button");
        del.type = "button";
        del.className = "btn";
        del.textContent = t("删除", "Delete");
        del.addEventListener("click", () => {
          mutate(() => docModel.deleteComment(comment.id));
          if (st.editingCommentId === comment.id) resetCommentDraft();
          renderCommentsPanel();
        });
        actions.append(edit, del);
      }
      item.append(head, text, actions);
      commentsListEl.appendChild(item);
    }
  }

  function cssBorder(side) {
    if (!side) return "";
    const val = String(side.val || "").toLowerCase();
    if (!val || val === "nil" || val === "none") return "none";
    const sz = Number(side.size) || 4;
    const px = Math.max(1, Math.round(sz / 6));
    const color = side.color || "#cbd5e1";
    return `${px}px solid ${color}`;
  }

  function tableCellBorder(block, cell, rowIndex, colIndex, side, outer, inner) {
    if (cell?.borders?.[side]) return cssBorder(cell.borders[side]);
    const borders = block.borders;
    if (!borders) return "";
    const isOuter =
      outer === "row"
        ? rowIndex === 0 || rowIndex === (block.rows?.length || 1) - 1
        : colIndex === 0 || colIndex === ((block.rows?.[rowIndex]?.cells?.length || 1) - 1);
    const key = isOuter ? side : inner;
    return cssBorder(borders[key] || borders[side]);
  }

  function addCommentBadge(target, ids, onOpen) {
    if (!ids?.length) return;
    const badge = document.createElement("button");
    badge.type = "button";
    badge.className = "docx-comment-badge";
    badge.title = t(`查看批注（${ids.length}）`, `View comments (${ids.length})`);
    badge.setAttribute("aria-label", badge.title);
    badge.innerHTML = `${ICONS.comment}<span>${ids.length}</span>`;
    badge.addEventListener("click", (event) => {
      event.stopPropagation();
      onOpen();
    });
    target.appendChild(badge);
  }

  function render() {
    const blocks = docModel.getBlocks();
    if (st.selectedBlock >= blocks.length) st.selectedBlock = Math.max(0, blocks.length - 1);
    metaEl.textContent =
      blocks.length === 1 ? t("1 个块", "1 block") : t(`${blocks.length} 个块`, `${blocks.length} blocks`);
    let charCount = 0;
    for (const block of blocks) {
      if (block.kind === "paragraph") {
        charCount += [...block.plainText.replace(/\s/g, "")].length;
      } else if (block.kind === "table") {
        for (const row of block.rows) {
          for (const cell of row.cells) charCount += [...cell.plainText.replace(/\s/g, "")].length;
        }
      }
    }
    wordCountEl.textContent = t(`${charCount} 字符`, `${charCount} chars`);
    qAct("undo").disabled = readOnly || st.undoStack.length === 0;
    qAct("redo").disabled = readOnly || st.redoStack.length === 0;
    qAct("save").disabled = readOnly;
    qAct("add-p").disabled = readOnly;
    qAct("add-tbl").disabled = readOnly;
    qAct("add-img").disabled = readOnly;
    qAct("add-page-break").disabled = readOnly;
    qAct("page-setup").disabled = readOnly;
    qAct("comment-save").disabled = readOnly;
    qAct("tbl-border-apply").disabled = readOnly;
    tblBorderPresetEl.disabled = readOnly;
    tblBorderSizeEl.disabled = readOnly;
    tblBorderColorEl.disabled = readOnly;
    qAct("del-block").disabled = readOnly || blocks.length <= 1;

    const selBlock = blocks[st.selectedBlock] || null;
    const isPara = selBlock?.kind === "paragraph";
    const isTbl = selBlock?.kind === "table";
    const hasCell = isTbl && st.selectedCell && st.selectedCell.blockIndex === selBlock.blockIndex;
    tblFillEl.disabled = readOnly || !hasCell;
    qAct("tbl-add-row").hidden = !isTbl;
    qAct("tbl-del-row").hidden = !isTbl;
    qAct("tbl-add-col").hidden = !isTbl;
    qAct("tbl-del-col").hidden = !isTbl;
    qAct("tbl-add-col").disabled = readOnly;
    qAct("tbl-del-col").disabled = readOnly || !isTbl || (selBlock.rows?.[0]?.cells?.length || 0) <= 1;
    {
      const cell = hasCell ? selBlock.rows?.[st.selectedCell.row]?.cells?.[st.selectedCell.col] : null;
      const rowCells = hasCell ? selBlock.rows?.[st.selectedCell.row]?.cells || [] : [];
      const right = hasCell ? rowCells[st.selectedCell.col + 1] : null;
      const hasVmerge = (c) => Boolean(c && (c.vMergeContinue || c.vMergeRestart));
      const canMergeRight =
        Boolean(cell && right) && !hasVmerge(cell) && !hasVmerge(right);
      const canMergeDown =
        Boolean(cell) &&
        !cell.vMergeContinue &&
        st.selectedCell.row < (selBlock.rows?.length || 0) - 1;
      const canSplit = Boolean(cell && ((cell.gridSpan || 1) > 1 || (cell.rowSpan || 1) > 1));
      for (const a of ["tbl-merge-right", "tbl-merge-down", "tbl-split"]) {
        qAct(a).hidden = !hasCell;
        qAct(a).disabled = readOnly;
      }
      qAct("tbl-merge-right").disabled = readOnly || !canMergeRight;
      qAct("tbl-merge-down").disabled = readOnly || !canMergeDown;
      qAct("tbl-split").disabled = readOnly || !canSplit;
    }
    tblSizeWrapEl.hidden = !hasCell;
    tblFormatGroupEl.hidden = !isTbl;
    qAct("tbl-nofill").hidden = !hasCell;
    for (const a of ["valign-t", "valign-c", "valign-b"]) qAct(a).hidden = !hasCell;
    headingSelectEl.disabled = readOnly || !isPara;
    fontFamilyEl.disabled = readOnly || !isPara;
    fontSizeEl.disabled = readOnly || !isPara;
    colorTextEl.disabled = readOnly || !isPara;
    highlightEl.disabled = readOnly || !isPara;
    lineHeightEl.disabled = readOnly || !(isPara || hasCell);
    for (const a of ["bold", "italic", "underline", "strike", "indent-dec", "indent-inc"]) {
      qAct(a).disabled = readOnly || !isPara;
    }
    for (const a of ["align-l", "align-c", "align-r"]) qAct(a).disabled = readOnly || !(isPara || hasCell);
    if (isPara) {
      headingSelectEl.value = String(Math.min(3, selBlock.headingLevel || 0));
      const firstRun = selBlock.runs[0] || {};
      fontFamilyEl.value = firstRun.fontFamily || "";
      fontSizeEl.value = String(Math.round(firstRun.fontSizePt || 11));
      lineHeightEl.value = selBlock.lineHeight ? String(Number(selBlock.lineHeight.toFixed(2))) : "";
      qAct("bold").classList.toggle("active", Boolean(firstRun.bold));
      qAct("italic").classList.toggle("active", Boolean(firstRun.italic));
      qAct("underline").classList.toggle("active", Boolean(firstRun.underline));
      qAct("strike").classList.toggle("active", Boolean(firstRun.strike));
      highlightEl.value = firstRun.highlight || "";
      if (firstRun.color && /^#[0-9a-fA-F]{6}$/.test(firstRun.color)) colorTextEl.value = firstRun.color;
    } else if (hasCell) {
      const c = selBlock.rows[st.selectedCell.row]?.cells[st.selectedCell.col];
      lineHeightEl.value = c?.lineHeight ? String(Number(c.lineHeight.toFixed(2))) : "";
      tblColWEl.value = String(selBlock.colWidthsPx?.[st.selectedCell.col] || 140);
      tblRowHEl.value = String(selBlock.rows[st.selectedCell.row]?.heightPx || 32);
      tblFillEl.value =
        c?.fill && /^#[0-9a-fA-F]{6}$/.test(c.fill) ? c.fill : "#ffffff";
    }
    if (isTbl) {
      const borderTop = selBlock.borders?.top || selBlock.borders?.insideH || null;
      if (borderTop) {
        tblBorderColorEl.value =
          borderTop.color && /^#[0-9a-fA-F]{6}$/.test(borderTop.color)
            ? borderTop.color
            : "#cbd5e1";
        if (borderTop.size) tblBorderSizeEl.value = String(borderTop.size);
      }
    }

    renderOutline();

    // Search hits
    const hitSet = new Set(st.searchMatches.map((m) => m.blockIndex));

    // Page blocks
    const pageSetup = docModel.getPageSetup();
    pageEl.textContent = "";
    pageEl.style.width = `${pageSetup.widthPx}px`;
    pageEl.style.maxWidth = "none";
    pageEl.style.minHeight = `${pageSetup.heightPx}px`;
    pageEl.style.padding = `${pageSetup.marginTopPx}px ${pageSetup.marginRightPx}px ${pageSetup.marginBottomPx}px ${pageSetup.marginLeftPx}px`;
    pageEl.style.transform = st.zoom === 1 ? "" : `scale(${st.zoom})`;
    pageEl.style.transformOrigin = "top center";
    const headerFooter = docModel.getHeaderFooter();
    if (headerFooter.header) {
      const preview = document.createElement("div");
      preview.className = "docx-header-preview";
      preview.textContent = headerFooter.header;
      pageEl.appendChild(preview);
    }

    for (const block of blocks) {
      if (block.kind === "paragraph") {
        const pDiv = document.createElement("div");
        pDiv.className = "docx-block docx-p";
        if (block.headingLevel > 0) pDiv.classList.add(`docx-h${Math.min(3, block.headingLevel)}`);
        if (block.blockIndex === st.selectedBlock) pDiv.classList.add("selected");
        if (hitSet.has(block.blockIndex)) pDiv.classList.add("pptx-search-hit");
        pDiv.dataset.blockIndex = String(block.blockIndex);
        pDiv.style.textAlign = block.align === "center" ? "center" : block.align === "right" ? "right" : block.align === "both" ? "justify" : "left";
        if (block.indentLeftPx > 0) pDiv.style.paddingLeft = `${Math.min(180, block.indentLeftPx)}px`;
        if (block.lineHeight) pDiv.style.lineHeight = String(block.lineHeight);
        if (block.listLevel >= 0 && block.plainText.trim()) {
          const bul = document.createElement("span");
          bul.className = "docx-bullet";
          bul.textContent = "• ";
          pDiv.appendChild(bul);
        }
        const pageBreakOnly = block.pageBreak && block.runs.length === 0 && block.images.length === 0;
        if (pageBreakOnly) {
          pDiv.classList.add("docx-page-break-block");
        } else {
          renderParagraphRuns(pDiv, block);
        }
        if (block.pageBreak) {
          const breakMark = document.createElement("div");
          breakMark.className = "docx-page-break-marker";
          breakMark.textContent = t("分页符", "Page break");
          pDiv.appendChild(breakMark);
        }
        if (block.commentIds?.length) {
          pDiv.classList.add("has-comments");
          addCommentBadge(pDiv, block.commentIds, () => {
            st.selectedBlock = block.blockIndex;
            st.selectedCell = null;
            st.commentsOpen = true;
            render();
          });
        }
        pDiv.addEventListener("click", () => {
          st.selectedCell = null;
          if (st.selectedBlock !== block.blockIndex) {
            st.selectedBlock = block.blockIndex;
            if (block.headingLevel > 0) st.outlineActiveBlock = block.blockIndex;
            render();
          }
        });
        pDiv.addEventListener("dblclick", (e) => {
          e.stopPropagation();
          if (pageBreakOnly) return;
          st.selectedBlock = block.blockIndex;
          openBlockEditor(block.blockIndex, pDiv, block.plainText, (txt) => mutate(() => docModel.updateParagraphText(block.blockIndex, txt)));
        });
        pageEl.appendChild(pDiv);
      } else if (block.kind === "table") {
        const wrap = document.createElement("div");
        wrap.className = "docx-block docx-tbl-wrap";
        if (block.blockIndex === st.selectedBlock) wrap.classList.add("selected");
        if (hitSet.has(block.blockIndex)) wrap.classList.add("pptx-search-hit");
        wrap.dataset.blockIndex = String(block.blockIndex);
        wrap.addEventListener("click", () => {
          if (st.selectedBlock !== block.blockIndex) { st.selectedBlock = block.blockIndex; render(); }
        });

        const tbl = document.createElement("table");
        tbl.className = "docx-table";
        if (block.colWidthsPx?.length) {
          const cg = document.createElement("colgroup");
          for (const wPx of block.colWidthsPx) {
            const col = document.createElement("col");
            if (wPx > 0) col.style.width = `${wPx}px`;
            cg.appendChild(col);
          }
          tbl.appendChild(cg);
        }
        block.rows.forEach((row, rIdx) => {
          const tr = document.createElement("tr");
          if (row.heightPx > 0) tr.style.height = `${row.heightPx}px`;
          row.cells.forEach((cell, cIdx) => {
            if (cell.vMergeContinue) return;
            const td = document.createElement("td");
            if (cell.gridSpan > 1) td.colSpan = cell.gridSpan;
            if (cell.rowSpan > 1) td.rowSpan = cell.rowSpan;
            if (cell.fill) td.style.background = cell.fill;
            td.style.textAlign = cell.align === "center" ? "center" : cell.align === "right" ? "right" : "left";
            td.style.verticalAlign = cell.valign === "center" ? "middle" : cell.valign === "bottom" ? "bottom" : "top";
            if (cell.lineHeight) td.style.lineHeight = String(cell.lineHeight);
            const topBorder = tableCellBorder(block, cell, rIdx, cIdx, "top", "row", "insideH");
            const rightBorder = tableCellBorder(block, cell, rIdx, cIdx, "right", "col", "insideV");
            const bottomBorder = tableCellBorder(block, cell, rIdx, cIdx, "bottom", "row", "insideH");
            const leftBorder = tableCellBorder(block, cell, rIdx, cIdx, "left", "col", "insideV");
            if (topBorder) td.style.borderTop = topBorder;
            if (rightBorder) td.style.borderRight = rightBorder;
            if (bottomBorder) td.style.borderBottom = bottomBorder;
            if (leftBorder) td.style.borderLeft = leftBorder;
            if (st.selectedCell && st.selectedCell.blockIndex === block.blockIndex && st.selectedCell.row === rIdx && st.selectedCell.col === cIdx) {
              td.classList.add("docx-td-selected");
            }
            td.textContent = cell.plainText;
            if (cell.commentIds?.length) {
              td.classList.add("has-comments");
              addCommentBadge(td, cell.commentIds, () => {
                st.selectedBlock = block.blockIndex;
                st.selectedCell = { blockIndex: block.blockIndex, row: rIdx, col: cIdx };
                st.commentsOpen = true;
                render();
              });
            }
            td.addEventListener("click", (e) => {
              e.stopPropagation();
              st.selectedBlock = block.blockIndex;
              st.selectedCell = { blockIndex: block.blockIndex, row: rIdx, col: cIdx };
              render();
            });
            td.addEventListener("dblclick", (e) => {
              e.stopPropagation();
              st.selectedBlock = block.blockIndex;
              st.selectedCell = { blockIndex: block.blockIndex, row: rIdx, col: cIdx };
              openBlockEditor(block.blockIndex, td, cell.plainText, (txt) => mutate(() => docModel.updateTableCellText(block.blockIndex, rIdx, cIdx, txt)));
            });
            tr.appendChild(td);
          });
          tbl.appendChild(tr);
        });
        wrap.appendChild(tbl);
        pageEl.appendChild(wrap);
      }
    }
    if (headerFooter.footer) {
      const preview = document.createElement("div");
      preview.className = "docx-footer-preview";
      preview.textContent = headerFooter.footer;
      pageEl.appendChild(preview);
    }
    qAct("add-comment").disabled = readOnly || !currentCommentTarget();
    renderCommentsPanel();
  }

  const patchParaOrCell = (patch) => {
    if (st.selectedCell && st.selectedCell.blockIndex === st.selectedBlock && (patch.align || patch.valign || Number.isFinite(patch.lineHeight))) {
      mutate(() => docModel.updateTableCellStyle(st.selectedCell.blockIndex, st.selectedCell.row, st.selectedCell.col, patch));
      return;
    }
    mutate(() => docModel.updateParagraphStyle(st.selectedBlock, patch));
  };
  qAct("undo").addEventListener("click", undo);
  qAct("redo").addEventListener("click", redo);
  qAct("save").addEventListener("click", () => { closeActiveEditor(true); onSaveRequest(); });
  headingSelectEl.addEventListener("change", () => patchParaOrCell({ headingLevel: Number(headingSelectEl.value) }));
  fontFamilyEl.addEventListener("change", () => patchParaOrCell({ fontFamily: fontFamilyEl.value }));
  fontSizeEl.addEventListener("change", () => { if (Number.isFinite(Number(fontSizeEl.value))) patchParaOrCell({ fontSizePt: Number(fontSizeEl.value) }); });
  lineHeightEl.addEventListener("change", () => {
    const v = Number(lineHeightEl.value);
    if (Number.isFinite(v) && v > 0) patchParaOrCell({ lineHeight: v });
  });
  qAct("bold").addEventListener("click", () => patchParaOrCell({ bold: !qAct("bold").classList.contains("active") }));
  qAct("italic").addEventListener("click", () => patchParaOrCell({ italic: !qAct("italic").classList.contains("active") }));
  qAct("underline").addEventListener("click", () => patchParaOrCell({ underline: !qAct("underline").classList.contains("active") }));
  qAct("strike").addEventListener("click", () => patchParaOrCell({ strike: !qAct("strike").classList.contains("active") }));
  highlightEl.addEventListener("change", () => patchParaOrCell({ highlight: highlightEl.value || null }));
  qAct("indent-dec").addEventListener("click", () => {
    const block = docModel.getBlocks()[st.selectedBlock];
    if (block?.kind !== "paragraph") return;
    patchParaOrCell({ indentLeftPx: Math.max(0, (block.indentLeftPx || 0) - 24) });
  });
  qAct("indent-inc").addEventListener("click", () => {
    const block = docModel.getBlocks()[st.selectedBlock];
    if (block?.kind !== "paragraph") return;
    patchParaOrCell({ indentLeftPx: Math.min(720, (block.indentLeftPx || 0) + 24) });
  });
  qAct("align-l").addEventListener("click", () => patchParaOrCell({ align: "left" }));
  qAct("align-c").addEventListener("click", () => patchParaOrCell({ align: "center" }));
  qAct("align-r").addEventListener("click", () => patchParaOrCell({ align: "right" }));
  qAct("valign-t").addEventListener("click", () => patchParaOrCell({ valign: "top" }));
  qAct("valign-c").addEventListener("click", () => patchParaOrCell({ valign: "center" }));
  qAct("valign-b").addEventListener("click", () => patchParaOrCell({ valign: "bottom" }));
  colorTextEl.addEventListener("change", () => patchParaOrCell({ color: colorTextEl.value }));
  tblColWEl.addEventListener("change", () => {
    if (!st.selectedCell) return;
    const px = Number(tblColWEl.value);
    if (Number.isFinite(px)) mutate(() => docModel.setTableColWidth(st.selectedCell.blockIndex, st.selectedCell.col, px));
  });
  tblRowHEl.addEventListener("change", () => {
    if (!st.selectedCell) return;
    const px = Number(tblRowHEl.value);
    if (Number.isFinite(px)) mutate(() => docModel.setTableRowHeight(st.selectedCell.blockIndex, st.selectedCell.row, px));
  });

  qAct("add-p").addEventListener("click", () => {
    const idx = mutate(() => docModel.insertParagraph(st.selectedBlock, { text: t("新段落", "New paragraph") }));
    if (typeof idx === "number" && idx >= 0) { st.selectedBlock = idx; render(); }
  });
  qAct("add-tbl").addEventListener("click", () => {
    const idx = mutate(() => docModel.insertTable(st.selectedBlock, { rows: 3, cols: 3 }));
    if (typeof idx === "number" && idx >= 0) { st.selectedBlock = idx; render(); }
  });
  qAct("add-page-break").addEventListener("click", () => {
    const idx = mutate(() => docModel.insertPageBreak(st.selectedBlock));
    if (typeof idx === "number" && idx >= 0) {
      st.selectedBlock = idx;
      st.selectedCell = null;
      render();
    }
  });
  qAct("add-img").addEventListener("click", () => {
    if (!readOnly) imageInputEl.click();
  });
  imageInputEl.addEventListener("change", () => {
    const file = imageInputEl.files?.[0] || null;
    imageInputEl.value = "";
    void insertImageFile(file);
  });
  qAct("tbl-merge-right").addEventListener("click", () => {
    const sc = st.selectedCell;
    if (!sc) return;
    mutate(() => docModel.mergeTableCellRight(sc.blockIndex, sc.row, sc.col));
  });
  qAct("tbl-merge-down").addEventListener("click", () => {
    const sc = st.selectedCell;
    if (!sc) return;
    mutate(() => docModel.mergeTableCellDown(sc.blockIndex, sc.row, sc.col));
  });
  qAct("tbl-split").addEventListener("click", () => {
    const sc = st.selectedCell;
    if (!sc) return;
    mutate(() => docModel.splitTableCell(sc.blockIndex, sc.row, sc.col));
  });
  qAct("tbl-border-apply").addEventListener("click", () => {
    if (readOnly) return;
    const block = docModel.getBlocks()[st.selectedBlock];
    if (block?.kind !== "table") return;
    mutate(() =>
      docModel.setTableBorders(block.blockIndex, {
        preset: tblBorderPresetEl.value,
        size: Number(tblBorderSizeEl.value) || 4,
        color: tblBorderColorEl.value,
      }),
    );
  });
  tblFillEl.addEventListener("change", () => {
    const sc = st.selectedCell;
    if (readOnly || !sc) return;
    mutate(() => docModel.updateTableCellStyle(sc.blockIndex, sc.row, sc.col, { fill: tblFillEl.value }));
  });
  qAct("tbl-nofill").addEventListener("click", () => {
    const sc = st.selectedCell;
    if (readOnly || !sc) return;
    mutate(() => docModel.updateTableCellStyle(sc.blockIndex, sc.row, sc.col, { fill: "" }));
  });
  qAct("comments-toggle").addEventListener("click", () => {
    st.commentsOpen = !st.commentsOpen;
    if (!st.commentsOpen) resetCommentDraft();
    else closePageSetupPanel();
    renderCommentsPanel();
  });
  qAct("add-comment").addEventListener("click", () => {
    st.commentsOpen = true;
    closePageSetupPanel();
    resetCommentDraft();
    renderCommentsPanel();
    commentInputEl.focus();
  });
  qAct("comment-cancel").addEventListener("click", () => {
    resetCommentDraft();
    renderCommentsPanel();
  });
  qAct("comment-save").addEventListener("click", () => {
    if (readOnly) return;
    const target = currentCommentTarget();
    const text = commentInputEl.value;
    if (!target || !text.trim()) {
      commentInputEl.focus();
      return;
    }
    const editingId = st.editingCommentId;
    resetCommentDraft();
    if (editingId) {
      mutate(() => docModel.updateComment(editingId, text));
    } else {
      mutate(() =>
        docModel.addComment(target.blockIndex, {
          rowIndex: target.rowIndex,
          colIndex: target.colIndex,
          text,
          author: "Orca",
        }),
      );
    }
    renderCommentsPanel();
  });
  qAct("page-setup").addEventListener("click", () => {
    if (readOnly) return;
    if (pageSetupPanelEl.hidden) {
      st.commentsOpen = false;
      resetCommentDraft();
      renderCommentsPanel();
      openPageSetupPanel();
    } else {
      closePageSetupPanel();
    }
  });
  qAct("ps-cancel").addEventListener("click", closePageSetupPanel);
  qAct("ps-apply").addEventListener("click", applyPageSetup);
  psPaperEl.addEventListener("change", syncPageSetupSizeInputs);
  psOrientEl.addEventListener("change", () => {
    if (psPaperEl.value === "custom") {
      const previousWidth = psWidthEl.value;
      psWidthEl.value = psHeightEl.value;
      psHeightEl.value = previousWidth;
    } else {
      syncPageSetupSizeInputs();
    }
  });
  qAct("tbl-add-row").addEventListener("click", () => mutate(() => docModel.addTableRow(st.selectedBlock)));
  qAct("tbl-del-row").addEventListener("click", () => mutate(() => docModel.deleteTableRow(st.selectedBlock)));
  qAct("tbl-add-col").addEventListener("click", () => {
    mutate(() => docModel.addTableCol(st.selectedBlock, st.selectedCell?.col ?? -1));
  });
  qAct("tbl-del-col").addEventListener("click", () => {
    const col = st.selectedCell?.col ?? -1;
    if (mutate(() => docModel.deleteTableCol(st.selectedBlock, col)) && st.selectedCell) {
      const nextCount =
        docModel.getBlocks()[st.selectedBlock]?.rows?.[0]?.cells?.length || 1;
      st.selectedCell.col = Math.max(0, Math.min(st.selectedCell.col, nextCount - 1));
      render();
    }
  });
  qAct("del-block").addEventListener("click", () => mutate(() => docModel.deleteBlock(st.selectedBlock)));

  qAct("outline").addEventListener("click", () => {
    const show = outlineRailEl.hidden;
    outlineRailEl.hidden = !show;
    qAct("outline").classList.toggle("active", show);
    if (show) {
      revealOutlineActiveRow();
      requestAnimationFrame(syncOutlineActiveFromScroll);
    }
  });
  qAct("outline-expand-all").addEventListener("click", () => {
    st.outlineCollapsed.clear();
    renderOutline();
  });
  qAct("outline-collapse-all").addEventListener("click", () => {
    const tree = buildOutlineTree(docModel.getOutline());
    st.outlineCollapsed = collectCollapsibleBlocks(tree);
    renderOutline({ preserveScroll: false, reveal: false });
  });
  outlineFilterEl.addEventListener("input", () => {
    st.outlineFilter = outlineFilterEl.value;
    renderOutline({ preserveScroll: false, reveal: false });
  });
  outlineFilterEl.addEventListener("keydown", (e) => {
    if (e.key === "Escape") {
      e.preventDefault();
      outlineFilterEl.value = "";
      st.outlineFilter = "";
      renderOutline({ preserveScroll: false, reveal: true });
    } else if (e.key === "Enter") {
      e.preventDefault();
      const target =
        outlineListEl.querySelector(".outline-row.outline-matched .outline-item") ||
        outlineListEl.querySelector(".outline-item");
      target?.click();
    }
  });
  outlineListEl.addEventListener("keydown", (e) => {
    const current = e.target.closest?.(".outline-item");
    if (!current) return;
    const links = [...outlineListEl.querySelectorAll(".outline-item")];
    const idx = links.indexOf(current);
    if (e.key === "ArrowDown" || e.key === "ArrowUp" || e.key === "Home" || e.key === "End") {
      e.preventDefault();
      let next = idx;
      if (e.key === "ArrowDown") next = Math.min(links.length - 1, idx + 1);
      else if (e.key === "ArrowUp") next = Math.max(0, idx - 1);
      else if (e.key === "Home") next = 0;
      else if (e.key === "End") next = links.length - 1;
      links[next]?.focus();
      return;
    }
    if (e.key === "ArrowLeft" || e.key === "ArrowRight") {
      const rowEl = current.closest(".outline-row");
      if (!rowEl?.hasAttribute("aria-expanded")) return;
      const expanded = rowEl.getAttribute("aria-expanded") === "true";
      if (e.key === "ArrowLeft" && !expanded) return;
      if (e.key === "ArrowRight" && expanded) return;
      e.preventDefault();
      const blockIndex = Number(rowEl.dataset.blockIndex);
      toggleOutlineNode(blockIndex);
      requestAnimationFrame(() => {
        outlineListEl
          .querySelector(`.outline-row[data-block-index="${blockIndex}"] .outline-item`)
          ?.focus();
      });
    }
  });
  docViewportEl.addEventListener(
    "scroll",
    () => {
      if (outlineSuppressScrollSync || outlineScrollRaf) return;
      outlineScrollRaf = requestAnimationFrame(() => {
        outlineScrollRaf = 0;
        syncOutlineActiveFromScroll();
      });
    },
    { passive: true },
  );
  const offLanguage = onLanguageChange(() => {
    renderOutline();
    renderCommentsPanel();
  });
  qAct("zoom-in").addEventListener("click", () => { st.zoom = Math.min(2, st.zoom + 0.15); render(); qAct("zoom-reset").textContent = `${Math.round(st.zoom * 100)}%`; });
  qAct("zoom-out").addEventListener("click", () => { st.zoom = Math.max(0.6, st.zoom - 0.15); render(); qAct("zoom-reset").textContent = `${Math.round(st.zoom * 100)}%`; });
  qAct("zoom-reset").addEventListener("click", () => { st.zoom = 1; render(); qAct("zoom-reset").textContent = "100%"; });

  function formatReplaceStatus(count) {
    return t(
      `已替换 ${count} 处`,
      `Replaced ${count === 1 ? "1 match" : `${count} matches`}`,
    );
  }
  function setReplaceStatus(text) {
    if (!replaceStatusEl) return;
    replaceStatusEl.hidden = !text;
    replaceStatusEl.textContent = text || "";
  }
  function jumpSearch(idx) {
    const m = st.searchMatches[idx];
    if (!m) return;
    st.searchIndex = idx;
    searchCountEl.textContent = `${idx + 1} / ${st.searchMatches.length}`;
    st.selectedBlock = m.blockIndex;
    render();
    pageEl.querySelector(`[data-block-index="${m.blockIndex}"]`)?.scrollIntoView?.({ behavior: "smooth", block: "center" });
  }
  function refreshSearch({ keepIndex = false } = {}) {
    st.searchMatches = docModel.search(searchInputEl.value);
    if (!st.searchMatches.length) {
      st.searchIndex = -1;
      searchCountEl.textContent = t("0 条", "0 matches");
      render();
      return;
    }
    st.searchIndex =
      keepIndex && st.searchIndex >= 0
        ? Math.min(st.searchIndex, st.searchMatches.length - 1)
        : 0;
    jumpSearch(st.searchIndex);
  }
  function replaceSearch(all = false) {
    if (readOnly) return;
    const query = searchInputEl.value;
    const replacement = replaceInputEl.value;
    if (!query || query === replacement) return;
    let count = 0;
    if (all) {
      count = mutate(() => docModel.replaceAll(query, replacement));
      refreshSearch({ keepIndex: false });
    } else {
      const match = st.searchMatches[st.searchIndex];
      if (!match) return;
      if (match.kind === "paragraph") closeActiveEditor(true);
      count = mutate(() => docModel.replaceMatch(match, query, replacement, false));
      refreshSearch({ keepIndex: true });
    }
    if (count > 0) setReplaceStatus(formatReplaceStatus(count));
  }
  qAct("find").addEventListener("click", () => {
    searchBarEl.hidden = !searchBarEl.hidden;
    if (!searchBarEl.hidden) {
      searchInputEl.focus();
      searchInputEl.select();
    } else {
      st.searchMatches = [];
      st.searchIndex = -1;
      setReplaceStatus("");
      render();
    }
  });
  qAct("search-close").addEventListener("click", () => {
    searchBarEl.hidden = true;
    st.searchMatches = [];
    st.searchIndex = -1;
    setReplaceStatus("");
    render();
  });
  searchInputEl.addEventListener("input", () => {
    setReplaceStatus("");
    refreshSearch();
  });
  replaceInputEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      replaceSearch(false);
    } else if (e.key === "Escape") {
      qAct("search-close").click();
    }
  });
  qAct("replace").addEventListener("click", () => replaceSearch(false));
  qAct("replace-all").addEventListener("click", () => replaceSearch(true));
  qAct("search-next").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex + 1) % st.searchMatches.length); });
  qAct("search-prev").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex - 1 + st.searchMatches.length) % st.searchMatches.length); });

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA", "SELECT"].includes(document.activeElement.tagName);
    if (mod && e.key.toLowerCase() === "s") {
      // Orca native save emits editor.flush, which commits and syncs.
      return;
    }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); return; }
    if (e.key === "Escape" && !pageSetupPanelEl.hidden) {
      e.preventDefault();
      closePageSetupPanel();
      return;
    }
    if (inInput) return;
    if (mod && e.key.toLowerCase() === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
    else if (mod && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); }
  };
  window.addEventListener("keydown", onKeyDown);

  render();

  return {
    kind: "docx",
    getState: () => ({}),
    setSaveState,
    commitPendingEdits: () => closeActiveEditor(true),
    exportBytes: () => docModel.exportBytes(),
    dispose: () => {
      closeActiveEditor(false);
      closePageSetupPanel();
      window.removeEventListener("keydown", onKeyDown);
      offLanguage();
      finishOutlineJump();
      cancelAnimationFrame(outlineScrollRaf);
      docModel.dispose();
    },
  };
}
