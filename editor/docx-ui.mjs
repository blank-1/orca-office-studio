/**
 * Lossless Word (.docx / .docm) viewer & editor mounted inside Office Studio.
 */

import { DocxDocument } from "./ooxml/docx-model.mjs";
import { resolveCssFont } from "./render.mjs";
import { t } from "./i18n.mjs";
import { ICONS } from "./icons.mjs";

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
          <span data-role="tbl-size-wrap" class="size-pair" hidden>
            <label class="size-chip" title="列宽">${ICONS.colWidth}<input data-role="tbl-col-w" class="size-input" type="number" min="30" max="700" step="10" /></label>
            <label class="size-chip" title="行高">${ICONS.rowHeight}<input data-role="tbl-row-h" class="size-input" type="number" min="18" max="400" step="4" /></label>
          </span>
          <button data-act="tbl-add-row" class="btn btn-icon icon-btn" title="插入行" hidden>${ICONS.insertRow}</button>
          <button data-act="tbl-del-row" class="btn btn-icon icon-btn" title="删除行" hidden>${ICONS.deleteRow}</button>
          <button data-act="tbl-add-col" class="btn btn-icon icon-btn" title="插入列" hidden>${ICONS.insertCol}</button>
          <button data-act="tbl-del-col" class="btn btn-icon icon-btn" title="删除列" hidden>${ICONS.deleteCol}</button>
          <button data-act="del-block" class="btn btn-icon icon-btn btn-danger" title="删除当前块">${ICONS.trash}</button>
        </div>
        <span class="spacer"></span>
        <div class="toolbar-group">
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
          <div class="rail-header"><span class="meta-text">文档目录</span></div>
          <div data-role="outline-list" class="outline-list"></div>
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
  const pageEl = qRole("doc-page");

  const st = {
    selectedBlock: 0,
    selectedCell: null, // { blockIndex, row, col }
    zoom: 1,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeEditor: null,
  };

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

  function render() {
    const blocks = docModel.getBlocks();
    if (st.selectedBlock >= blocks.length) st.selectedBlock = Math.max(0, blocks.length - 1);
    metaEl.textContent =
      blocks.length === 1 ? t("1 个块", "1 block") : t(`${blocks.length} 个块`, `${blocks.length} blocks`);
    let charCount = 0;
    for (const block of blocks) {
      if (block.kind === "paragraph") {
        charCount += [...block.plainText.replace(/\s/g, "")].length;
      } else {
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
    qAct("del-block").disabled = readOnly || blocks.length <= 1;

    const selBlock = blocks[st.selectedBlock] || null;
    const isPara = selBlock?.kind === "paragraph";
    const isTbl = selBlock?.kind === "table";
    const hasCell = isTbl && st.selectedCell && st.selectedCell.blockIndex === selBlock.blockIndex;
    qAct("tbl-add-row").hidden = !isTbl;
    qAct("tbl-del-row").hidden = !isTbl;
    qAct("tbl-add-col").hidden = !isTbl;
    qAct("tbl-del-col").hidden = !isTbl;
    qAct("tbl-add-col").disabled = readOnly;
    qAct("tbl-del-col").disabled = readOnly || !isTbl || (selBlock.rows?.[0]?.cells?.length || 0) <= 1;
    tblSizeWrapEl.hidden = !hasCell;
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
    }

    // Outline
    outlineListEl.textContent = "";
    const outline = docModel.getOutline();
    if (outline.length === 0) {
      outlineListEl.innerHTML = `<div class="meta-text" style="padding:8px;">${t("没有标题样式", "No heading styles")}</div>`;
    } else {
      for (const item of outline) {
        const btn = document.createElement("button");
        btn.className = `outline-item outline-lvl-${Math.min(4, item.level)}`;
        btn.textContent = item.text;
        btn.addEventListener("click", () => {
          st.selectedBlock = item.blockIndex;
          render();
          pageEl.querySelector(`[data-block-index="${item.blockIndex}"]`)?.scrollIntoView?.({ behavior: "smooth", block: "center" });
        });
        outlineListEl.appendChild(btn);
      }
    }

    // Search hits
    const hitSet = new Set(st.searchMatches.map((m) => m.blockIndex));

    // Page blocks
    pageEl.textContent = "";
    pageEl.style.transform = st.zoom === 1 ? "" : `scale(${st.zoom})`;
    pageEl.style.transformOrigin = "top center";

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
        renderParagraphRuns(pDiv, block);
        pDiv.addEventListener("click", () => {
          st.selectedCell = null;
          if (st.selectedBlock !== block.blockIndex) { st.selectedBlock = block.blockIndex; render(); }
        });
        pDiv.addEventListener("dblclick", (e) => {
          e.stopPropagation();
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
            if (cell.fill) td.style.background = cell.fill;
            td.style.textAlign = cell.align === "center" ? "center" : cell.align === "right" ? "right" : "left";
            td.style.verticalAlign = cell.valign === "center" ? "middle" : cell.valign === "bottom" ? "bottom" : "top";
            if (cell.lineHeight) td.style.lineHeight = String(cell.lineHeight);
            if (st.selectedCell && st.selectedCell.blockIndex === block.blockIndex && st.selectedCell.row === rIdx && st.selectedCell.col === cIdx) {
              td.classList.add("docx-td-selected");
            }
            td.textContent = cell.plainText;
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
      window.removeEventListener("keydown", onKeyDown);
      docModel.dispose();
    },
  };
}
