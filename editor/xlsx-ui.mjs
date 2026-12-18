/**
 * Lossless Excel (.xlsx / .xlsm) spreadsheet editor mounted inside Office Studio.
 */

import { XlsxWorkbook, colIndexToLetters, formatCellRef } from "./ooxml/xlsx-model.mjs";
import { t } from "./i18n.mjs";
import { ICONS } from "./icons.mjs";

const MAX_UNDO = 50;

export function computeAutoSumFormula(data, row, col) {
  if (!data?.cells || row < 0 || col < 0) return null;
  const numericAt = (r, c) => {
    const cell = data.cells.get(`${r},${c}`);
    if (!cell || cell.raw === "") return null;
    const n = Number(cell.display);
    return Number.isFinite(n) ? n : null;
  };
  const rowEnd = row - 1;
  let startRow = rowEnd;
  while (startRow >= 0 && numericAt(startRow, col) !== null) startRow--;
  const firstRow = startRow + 1;
  if (rowEnd >= firstRow) {
    return `=SUM(${formatCellRef(firstRow, col)}:${formatCellRef(rowEnd, col)})`;
  }
  const colEnd = col - 1;
  let startCol = colEnd;
  while (startCol >= 0 && numericAt(row, startCol) !== null) startCol--;
  const firstCol = startCol + 1;
  if (colEnd < firstCol) return null;
  return `=SUM(${formatCellRef(row, firstCol)}:${formatCellRef(row, colEnd)})`;
}

export async function mountXlsxEditor(container, { bytes, fileType, readOnly, initialSheetIndex = 0, onDirty, onSaveRequest }) {
  const wb = await XlsxWorkbook.load(bytes);

  container.innerHTML = `
    <div class="editor-root xlsx-root">
      <header class="toolbar">
        <span class="badge badge-xlsx">${String(fileType || "XLSX").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="meta" class="meta-text">0 个工作表</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "只读" : "已保存"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="undo" class="btn btn-icon icon-btn" title="撤销 (Ctrl+Z)" disabled>${ICONS.undo}</button>
          <button data-act="redo" class="btn btn-icon icon-btn" title="重做 (Ctrl+Shift+Z)" disabled>${ICONS.redo}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="row-add" class="btn btn-icon icon-btn" title="在当前行上方插入">${ICONS.insertRow}</button>
          <button data-act="row-del" class="btn btn-icon icon-btn btn-danger" title="删除当前行">${ICONS.deleteRow}</button>
          <button data-act="col-add" class="btn btn-icon icon-btn" title="插入列">${ICONS.insertCol}</button>
          <button data-act="col-del" class="btn btn-icon icon-btn btn-danger" title="删除列">${ICONS.deleteCol}</button>
          <button data-act="clear-cell" class="btn btn-icon icon-btn" title="清空单元格 (Delete)">${ICONS.clear}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="align-l" class="btn btn-icon icon-btn" title="单元格左对齐">${ICONS.alignLeft}</button>
          <button data-act="align-c" class="btn btn-icon icon-btn" title="单元格居中">${ICONS.alignCenter}</button>
          <button data-act="align-r" class="btn btn-icon icon-btn" title="单元格右对齐">${ICONS.alignRight}</button>
          <button data-act="valign-t" class="btn btn-icon icon-btn" title="单元格顶对齐">${ICONS.valignTop}</button>
          <button data-act="valign-c" class="btn btn-icon icon-btn" title="单元格垂直居中">${ICONS.valignMiddle}</button>
          <button data-act="valign-b" class="btn btn-icon icon-btn" title="单元格底对齐">${ICONS.valignBottom}</button>
        </div>
        <div class="toolbar-group">
          <button data-act="bold" class="btn btn-icon" title="加粗"><b>B</b></button>
          <button data-act="italic" class="btn btn-icon" title="斜体"><i>I</i></button>
          <button data-act="underline" class="btn btn-icon" title="下划线"><u>U</u></button>
          <input data-role="font-size" class="size-input" type="number" min="6" max="96" step="1" title="字号(pt)" />
          <label class="toolbar-color" title="文字颜色"><input data-role="font-color" type="color" value="#000000" /></label>
          <label class="toolbar-color" title="填充颜色"><input data-role="fill-color" type="color" value="#ffffff" /></label>
          <button data-act="nofill" class="btn btn-icon icon-btn" title="无填充">${ICONS.noFill}</button>
          <button data-act="autosum" class="btn btn-icon icon-btn" title="自动求和 (Alt+=)">${ICONS.sum}</button>
        </div>
        <span class="spacer"></span>
        <button data-act="find" class="btn btn-icon icon-btn" title="查找 (Ctrl+F)">${ICONS.find}</button>
        <button data-act="save" class="btn btn-primary" title="保存 (Ctrl+S)">保存</button>
      </header>

      <div class="formula-bar">
        <span data-role="cell-ref" class="cell-ref-box">A1</span>
        <span class="fx-label">fx</span>
        <input data-role="formula-input" class="formula-input" type="text" placeholder="输入值或公式(=SUM(A1:A5))，按 Enter…" />
      </div>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="搜索所有工作表单元格…" />
        <span data-role="search-count" class="meta-text">0 条</span>
        <button data-act="search-prev" class="btn btn-icon">‹</button>
        <button data-act="search-next" class="btn btn-icon">›</button>
        <span class="spacer"></span>
        <button data-act="search-close" class="btn btn-icon">✕</button>
      </div>

      <main data-role="grid-wrap" class="xlsx-grid-wrap"></main>

      <footer class="sheet-tabs-bar">
        <div data-role="sheet-tabs" class="sheet-tabs"></div>
        <button data-act="sheet-add" class="btn" title="添加新工作表">+ 工作表</button>
        <button data-act="sheet-rename" class="btn" title="重命名当前工作表">重命名</button>
        <button data-act="sheet-del" class="btn btn-danger" title="删除当前工作表">删除工作表</button>
        <span class="spacer"></span>
        <span class="meta-text">单元格</span>
        <span data-role="status-ref" class="status-ref">A1</span>
      </footer>
    </div>
  `;

  const rootEl = container.querySelector(".xlsx-root");
  const qRole = (r) => rootEl.querySelector(`[data-role="${r}"]`);
  const qAct = (a) => rootEl.querySelector(`[data-act="${a}"]`);

  const metaEl = qRole("meta");
  const savePillEl = qRole("save-pill");
  const cellRefEl = qRole("cell-ref");
  const statusRefEl = qRole("status-ref");
  const formulaInputEl = qRole("formula-input");
  const gridWrapEl = qRole("grid-wrap");
  const sheetTabsEl = qRole("sheet-tabs");
  const searchBarEl = qRole("search-bar");
  const searchInputEl = qRole("search-input");
  const searchCountEl = qRole("search-count");
  const fontSizeInputEl = qRole("font-size");
  const fontColorInputEl = qRole("font-color");
  const fillColorInputEl = qRole("fill-color");

  const st = {
    sheetIndex: Math.max(0, Math.min(initialSheetIndex, Math.max(0, wb.sheetCount - 1))),
    selRow: 0,
    selCol: 0,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeCellInput: null,
  };

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function pushUndo() {
    st.undoStack.push(wb.captureXmlSnapshot());
    if (st.undoStack.length > MAX_UNDO) st.undoStack.shift();
    st.redoStack.length = 0;
  }

  function mutate(fn) {
    if (readOnly) return null;
    commitInlineCell(true);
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
    commitInlineCell(true);
    st.redoStack.push(wb.captureXmlSnapshot());
    wb.restoreXmlSnapshot(st.undoStack.pop());
    st.sheetIndex = Math.max(0, Math.min(st.sheetIndex, wb.sheetCount - 1));
    render();
    onDirty();
  }

  function redo() {
    if (readOnly || !st.redoStack.length) return;
    commitInlineCell(true);
    st.undoStack.push(wb.captureXmlSnapshot());
    wb.restoreXmlSnapshot(st.redoStack.pop());
    st.sheetIndex = Math.max(0, Math.min(st.sheetIndex, wb.sheetCount - 1));
    render();
    onDirty();
  }

  function commitInlineCell(apply = true) {
    const active = st.activeCellInput;
    if (!active) return;
    st.activeCellInput = null;
    const { input, row, col, initialRaw } = active;
    const nextVal = input.value;
    if (apply && nextVal !== initialRaw) {
      pushUndo();
      wb.setCellValue(st.sheetIndex, row, col, nextVal);
      render();
      onDirty();
    } else {
      render();
    }
  }

  function renameSheetAt(sheetIndex) {
    if (readOnly) return;
    const sheet = wb.sheets[sheetIndex];
    if (!sheet) return;
    const nextName = prompt(t("新工作表名称：", "New sheet name:"), sheet.name);
    if (nextName && nextName.trim() && nextName.trim() !== sheet.name) {
      mutate(() => wb.renameSheet(sheetIndex, nextName.trim()));
    }
  }

  function autoSumAtSelection() {
    if (readOnly) return;
    const data = wb.getSheetData(st.sheetIndex);
    const formula = computeAutoSumFormula(data, st.selRow, st.selCol);
    if (formula) mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, formula));
  }

  function openInlineCell(td, row, col, initialRaw, seedValue = null) {
    if (readOnly) return;
    commitInlineCell(true);
    const input = document.createElement("input");
    input.className = "xlsx-cell-input";
    input.value = seedValue !== null ? seedValue : initialRaw;
    input.addEventListener("keydown", (e) => {
      e.stopPropagation();
      if (e.key === "Enter") {
        e.preventDefault();
        commitInlineCell(true);
        selectCell(row + 1, col);
      } else if (e.key === "Tab") {
        e.preventDefault();
        commitInlineCell(true);
        selectCell(row, col + (e.shiftKey ? -1 : 1));
      } else if (e.key === "Escape") {
        e.preventDefault();
        commitInlineCell(false);
      }
    });
    input.addEventListener("blur", () => commitInlineCell(true));
    td.textContent = "";
    td.appendChild(input);
    st.activeCellInput = { input, row, col, initialRaw };
    input.focus();
    if (seedValue !== null) {
      const end = input.value.length;
      input.setSelectionRange(end, end);
    } else {
      input.select();
    }
  }

  function selectedCellStyle() {
    return wb.getSheetData(st.sheetIndex)?.cells.get(`${st.selRow},${st.selCol}`)?.style || null;
  }

  function syncFormatControls(style = selectedCellStyle()) {
    const font = style?.font || null;
    for (const a of ["bold", "italic", "underline", "nofill"]) qAct(a).disabled = readOnly;
    fontSizeInputEl.disabled = readOnly;
    fontColorInputEl.disabled = readOnly;
    fillColorInputEl.disabled = readOnly;
    qAct("bold").classList.toggle("active", Boolean(font?.bold));
    qAct("italic").classList.toggle("active", Boolean(font?.italic));
    qAct("underline").classList.toggle("active", Boolean(font?.underline));
    fontSizeInputEl.value = font?.sizePt ? String(font.sizePt) : "";
    fontColorInputEl.value =
      font?.color && /^#[0-9a-fA-F]{6}$/.test(font.color) ? font.color : "#000000";
    fillColorInputEl.value =
      style?.fill && /^#[0-9a-fA-F]{6}$/.test(style.fill) ? style.fill : "#ffffff";
  }

  function selectCell(r, c) {
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    st.selRow = Math.max(0, Math.min(r, data.rowCount - 1));
    st.selCol = Math.max(0, Math.min(c, data.colCount - 1));
    const cell = data.cells.get(`${st.selRow},${st.selCol}`);
    const ref = formatCellRef(st.selRow, st.selCol);
    cellRefEl.textContent = ref;
    statusRefEl.textContent = ref;
    formulaInputEl.value = cell?.raw || "";
    syncFormatControls(cell?.style || null);
    for (const td of gridWrapEl.querySelectorAll("td.selected")) td.classList.remove("selected");
    const target = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
    if (target) {
      target.classList.add("selected");
      target.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    }
  }

  function render() {
    metaEl.textContent =
      wb.sheetCount === 1 ? t("1 个工作表", "1 sheet") : t(`${wb.sheetCount} 个工作表`, `${wb.sheetCount} sheets`);
    qAct("undo").disabled = readOnly || st.undoStack.length === 0;
    qAct("redo").disabled = readOnly || st.redoStack.length === 0;
    qAct("save").disabled = readOnly;
    qAct("row-add").disabled = readOnly;
    qAct("row-del").disabled = readOnly;
    qAct("col-add").disabled = readOnly;
    qAct("col-del").disabled = readOnly;
    qAct("clear-cell").disabled = readOnly;
    qAct("autosum").disabled = readOnly;
    qAct("sheet-add").disabled = readOnly;
    qAct("sheet-rename").disabled = readOnly;
    qAct("sheet-del").disabled = readOnly || wb.sheetCount <= 1;
    formulaInputEl.readOnly = readOnly;

    // Sheet tabs
    sheetTabsEl.textContent = "";
    wb.sheets.forEach((sh, idx) => {
      const btn = document.createElement("button");
      btn.className = "sheet-tab";
      if (idx === st.sheetIndex) btn.classList.add("active");
      btn.textContent = sh.name;
      btn.addEventListener("click", () => {
        if (idx === st.sheetIndex) return;
        commitInlineCell(true);
        st.sheetIndex = idx;
        st.selRow = 0;
        st.selCol = 0;
        render();
      });
      btn.addEventListener("dblclick", () => renameSheetAt(idx));
      sheetTabsEl.appendChild(btn);
    });

    const data = wb.getSheetData(st.sheetIndex);
    if (!data) {
      syncFormatControls(null);
      gridWrapEl.innerHTML = `<div class="status-view">${t("无法加载工作表。", "Unable to load sheet.")}</div>`;
      return;
    }

    // Build merge lookup
    const mergeMaster = new Map();
    const mergeHidden = new Set();
    for (const m of data.merges) {
      mergeMaster.set(`${m.r0},${m.c0}`, { rowSpan: m.r1 - m.r0 + 1, colSpan: m.c1 - m.c0 + 1 });
      for (let r = m.r0; r <= m.r1; r++) {
        for (let c = m.c0; c <= m.c1; c++) {
          if (r !== m.r0 || c !== m.c0) mergeHidden.add(`${r},${c}`);
        }
      }
    }

    const hitSet = new Set(
      st.searchMatches.filter((m) => m.sheetIndex === st.sheetIndex).map((m) => `${m.row},${m.col}`),
    );

    const table = document.createElement("table");
    table.className = "xlsx-grid";

    // Header row with drag-to-resize column handles
    const thead = document.createElement("thead");
    const htr = document.createElement("tr");
    const corner = document.createElement("th");
    corner.className = "xlsx-corner";
    htr.appendChild(corner);
    const visibleRows = Math.min(400, data.rowCount);
    const visibleCols = Math.min(60, data.colCount);
    for (let c = 0; c < visibleCols; c++) {
      const th = document.createElement("th");
      th.className = "xlsx-col-hdr";
      const wPx = data.colWidthsPx?.get(c) || 104;
      th.style.width = `${wPx}px`;
      th.style.minWidth = `${wPx}px`;
      th.textContent = colIndexToLetters(c);
      if (!readOnly) {
        const resizer = document.createElement("div");
        resizer.className = "xlsx-col-resizer";
        resizer.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          e.stopPropagation();
          const startX = e.clientX;
          const startW = th.offsetWidth || wPx;
          let nextW = startW;
          const onMove = (ev) => {
            nextW = Math.max(36, startW + (ev.clientX - startX));
            th.style.width = `${nextW}px`;
            th.style.minWidth = `${nextW}px`;
          };
          const onUp = () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            if (Math.abs(nextW - startW) >= 2) {
              mutate(() => wb.setColWidth(st.sheetIndex, c, nextW));
            }
          };
          window.addEventListener("pointermove", onMove);
          window.addEventListener("pointerup", onUp);
        });
        th.appendChild(resizer);
      }
      htr.appendChild(th);
    }
    thead.appendChild(htr);
    table.appendChild(thead);

    const tbody = document.createElement("tbody");

    for (let r = 0; r < visibleRows; r++) {
      const tr = document.createElement("tr");
      const hPx = data.rowHeightsPx?.get(r) || 24;
      tr.style.height = `${hPx}px`;
      const rth = document.createElement("th");
      rth.className = "xlsx-row-hdr";
      rth.textContent = String(r + 1);
      if (!readOnly) {
        const rResizer = document.createElement("div");
        rResizer.className = "xlsx-row-resizer";
        rResizer.addEventListener("pointerdown", (e) => {
          e.preventDefault();
          e.stopPropagation();
          const startY = e.clientY;
          const startH = tr.offsetHeight || hPx;
          let nextH = startH;
          const onMove = (ev) => {
            nextH = Math.max(18, startH + (ev.clientY - startY));
            tr.style.height = `${nextH}px`;
          };
          const onUp = () => {
            window.removeEventListener("pointermove", onMove);
            window.removeEventListener("pointerup", onUp);
            if (Math.abs(nextH - startH) >= 2) {
              mutate(() => wb.setRowHeight(st.sheetIndex, r, nextH));
            }
          };
          window.addEventListener("pointermove", onMove);
          window.addEventListener("pointerup", onUp);
        });
        rth.appendChild(rResizer);
      }
      tr.appendChild(rth);

      for (let c = 0; c < visibleCols; c++) {
        const key = `${r},${c}`;
        if (mergeHidden.has(key)) continue;
        const td = document.createElement("td");
        td.className = "xlsx-cell";
        td.dataset.r = String(r);
        td.dataset.c = String(c);
        const span = mergeMaster.get(key);
        if (span) {
          if (span.rowSpan > 1) td.rowSpan = span.rowSpan;
          if (span.colSpan > 1) td.colSpan = span.colSpan;
        }
        const cell = data.cells.get(key);
        if (cell) {
          td.textContent = cell.display;
          if (cell.style?.fill) td.style.background = cell.style.fill;
          if (cell.style?.font?.bold) td.style.fontWeight = "700";
          if (cell.style?.font?.italic) td.style.fontStyle = "italic";
          if (cell.style?.font?.underline) td.style.textDecoration = "underline";
          if (cell.style?.font?.sizePt) td.style.fontSize = `${cell.style.font.sizePt}pt`;
          if (cell.style?.font?.color) td.style.color = cell.style.font.color;
          if (cell.style?.align) td.style.textAlign = cell.style.align;
          else if (/^-?\d+(\.\d+)?%?$/.test(cell.display)) td.style.textAlign = "right";
          if (cell.style?.valign) {
            td.style.verticalAlign = cell.style.valign === "top" ? "top" : cell.style.valign === "bottom" ? "bottom" : "middle";
          }
        }
        if (r === st.selRow && c === st.selCol) td.classList.add("selected");
        if (hitSet.has(key)) td.classList.add("pptx-search-hit");

        td.addEventListener("click", () => {
          commitInlineCell(true);
          selectCell(r, c);
        });
        td.addEventListener("dblclick", () => {
          selectCell(r, c);
          openInlineCell(td, r, c, cell?.raw || "");
        });
        tr.appendChild(td);
      }
      tbody.appendChild(tr);
    }
    table.appendChild(tbody);
    gridWrapEl.textContent = "";
    gridWrapEl.appendChild(table);

    const curCell = data.cells.get(`${st.selRow},${st.selCol}`);
    const currentRef = formatCellRef(st.selRow, st.selCol);
    cellRefEl.textContent = currentRef;
    statusRefEl.textContent = currentRef;
    syncFormatControls(curCell?.style || null);
    if (document.activeElement !== formulaInputEl) {
      formulaInputEl.value = curCell?.raw || "";
    }
  }

  formulaInputEl.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, formulaInputEl.value));
      selectCell(st.selRow + 1, st.selCol);
    } else if (e.key === "Escape") {
      formulaInputEl.blur();
      render();
    }
  });

  qAct("undo").addEventListener("click", undo);
  qAct("redo").addEventListener("click", redo);
  qAct("save").addEventListener("click", () => { commitInlineCell(true); onSaveRequest(); });
  qAct("row-add").addEventListener("click", () => mutate(() => wb.insertRow(st.sheetIndex, st.selRow)));
  qAct("row-del").addEventListener("click", () => mutate(() => wb.deleteRow(st.sheetIndex, st.selRow)));
  qAct("col-add").addEventListener("click", () => {
    if (mutate(() => wb.insertColumn(st.sheetIndex, st.selCol))) render();
  });
  qAct("col-del").addEventListener("click", () => {
    if (!mutate(() => wb.deleteColumn(st.sheetIndex, st.selCol))) return;
    const data = wb.getSheetData(st.sheetIndex);
    st.selCol = Math.max(0, Math.min(st.selCol, Math.max(0, (data?.colCount || 1) - 1)));
    render();
  });
  qAct("autosum").addEventListener("click", autoSumAtSelection);
  qAct("clear-cell").addEventListener("click", () => mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, "")));
  qAct("align-l").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "left" })));
  qAct("align-c").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "center" })));
  qAct("align-r").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { horizontal: "right" })));
  qAct("valign-t").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "top" })));
  qAct("valign-c").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "center" })));
  qAct("valign-b").addEventListener("click", () => mutate(() => wb.setCellAlignment(st.sheetIndex, st.selRow, st.selCol, { vertical: "bottom" })));
  function patchSelectedStyle(patch) {
    return mutate(() => wb.setCellStyle(st.sheetIndex, st.selRow, st.selCol, patch));
  }
  qAct("bold").addEventListener("click", () => {
    const font = selectedCellStyle()?.font;
    patchSelectedStyle({ bold: !font?.bold });
  });
  qAct("italic").addEventListener("click", () => {
    const font = selectedCellStyle()?.font;
    patchSelectedStyle({ italic: !font?.italic });
  });
  qAct("underline").addEventListener("click", () => {
    const font = selectedCellStyle()?.font;
    patchSelectedStyle({ underline: !font?.underline });
  });
  fontSizeInputEl.addEventListener("change", () => {
    const raw = fontSizeInputEl.value.trim();
    const pt = Number(raw);
    if (raw === "" || !Number.isFinite(pt)) {
      render();
      return;
    }
    patchSelectedStyle({ fontSizePt: pt });
  });
  fontColorInputEl.addEventListener("change", () => {
    if (!/^#[0-9a-fA-F]{6}$/.test(fontColorInputEl.value)) {
      render();
      return;
    }
    patchSelectedStyle({ fontColor: fontColorInputEl.value });
  });
  fillColorInputEl.addEventListener("change", () => {
    if (!/^#[0-9a-fA-F]{6}$/.test(fillColorInputEl.value)) {
      render();
      return;
    }
    patchSelectedStyle({ fillColor: fillColorInputEl.value });
  });
  qAct("nofill").addEventListener("click", () => patchSelectedStyle({ fillColor: "" }));
  qAct("sheet-add").addEventListener("click", () => {
    const idx = mutate(() => wb.addSheet());
    if (typeof idx === "number" && idx >= 0) { st.sheetIndex = idx; st.selRow = 0; st.selCol = 0; render(); }
  });
  qAct("sheet-rename").addEventListener("click", () => renameSheetAt(st.sheetIndex));
  qAct("sheet-del").addEventListener("click", () => {
    if (mutate(() => wb.deleteSheet(st.sheetIndex))) {
      st.sheetIndex = Math.min(st.sheetIndex, wb.sheetCount - 1);
      render();
    }
  });

  function jumpSearch(idx) {
    const m = st.searchMatches[idx];
    if (!m) return;
    st.searchIndex = idx;
    searchCountEl.textContent = `${idx + 1} / ${st.searchMatches.length}`;
    if (m.sheetIndex !== st.sheetIndex) st.sheetIndex = m.sheetIndex;
    st.selRow = m.row;
    st.selCol = m.col;
    render();
    selectCell(m.row, m.col);
  }
  qAct("find").addEventListener("click", () => {
    searchBarEl.hidden = !searchBarEl.hidden;
    if (!searchBarEl.hidden) { searchInputEl.focus(); searchInputEl.select(); }
    else { st.searchMatches = []; st.searchIndex = -1; render(); }
  });
  qAct("search-close").addEventListener("click", () => { searchBarEl.hidden = true; st.searchMatches = []; st.searchIndex = -1; render(); });
  searchInputEl.addEventListener("input", () => {
    st.searchMatches = wb.search(searchInputEl.value);
    st.searchIndex = st.searchMatches.length ? 0 : -1;
    searchCountEl.textContent = st.searchMatches.length ? `1 / ${st.searchMatches.length}` : t("0 条", "0 matches");
    if (st.searchIndex >= 0) jumpSearch(0);
    else render();
  });
  qAct("search-next").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex + 1) % st.searchMatches.length); });
  qAct("search-prev").addEventListener("click", () => { if (st.searchMatches.length) jumpSearch((st.searchIndex - 1 + st.searchMatches.length) % st.searchMatches.length); });

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName);
    if (mod && e.key.toLowerCase() === "s") {
      // Orca native save emits editor.flush, which commits and syncs.
      return;
    }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); return; }
    if (inInput) return;
    if (e.altKey && e.key === "=" && !readOnly) { e.preventDefault(); autoSumAtSelection(); return; }
    if (mod && e.key.toLowerCase() === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
    if (mod && e.key.toLowerCase() === "y") { e.preventDefault(); redo(); return; }

    if (!readOnly && !mod && !e.altKey && !e.isComposing) {
      if (e.key === "F2") {
        e.preventDefault();
        const td = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
        const cell = wb.getSheetData(st.sheetIndex)?.cells.get(`${st.selRow},${st.selCol}`);
        if (td) openInlineCell(td, st.selRow, st.selCol, cell?.raw || "");
        return;
      }
      if (e.key.length === 1) {
        const td = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
        if (td) {
          e.preventDefault();
          openInlineCell(td, st.selRow, st.selCol, "", e.key);
          return;
        }
      }
    }

    if (e.key === "ArrowUp") { e.preventDefault(); selectCell(st.selRow - 1, st.selCol); }
    else if (e.key === "ArrowDown") { e.preventDefault(); selectCell(st.selRow + 1, st.selCol); }
    else if (e.key === "ArrowLeft") { e.preventDefault(); selectCell(st.selRow, st.selCol - 1); }
    else if (e.key === "ArrowRight") { e.preventDefault(); selectCell(st.selRow, st.selCol + 1); }
    else if (e.key === "Tab") { e.preventDefault(); selectCell(st.selRow, st.selCol + (e.shiftKey ? -1 : 1)); }
    else if (e.key === "Delete" || e.key === "Backspace") {
      if (!readOnly) { e.preventDefault(); mutate(() => wb.setCellValue(st.sheetIndex, st.selRow, st.selCol, "")); }
    } else if (e.key === "Enter" && !readOnly) {
      e.preventDefault();
      const td = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
      const cell = wb.getSheetData(st.sheetIndex)?.cells.get(`${st.selRow},${st.selCol}`);
      if (td) openInlineCell(td, st.selRow, st.selCol, cell?.raw || "");
    }
  };
  window.addEventListener("keydown", onKeyDown);

  render();

  return {
    kind: "xlsx",
    getState: () => ({ sheetIndex: st.sheetIndex }),
    setSaveState,
    commitPendingEdits: () => commitInlineCell(true),
    exportBytes: () => wb.exportBytes(),
    dispose: () => {
      commitInlineCell(false);
      window.removeEventListener("keydown", onKeyDown);
    },
  };
}
