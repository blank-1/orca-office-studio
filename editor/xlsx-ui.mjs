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

export function encodeClipboardTable(matrix) {
  const rows = Array.isArray(matrix) ? matrix : [];
  return rows
    .map((row) =>
      (Array.isArray(row) ? row : [row])
        .map((value) => {
          const text = String(value ?? "");
          return /[\t\r\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text;
        })
        .join("\t"),
    )
    .join("\n");
}

export function parseClipboardTable(text) {
  const input = String(text ?? "").replace(/\r\n?/g, "\n");
  if (!input) return [];
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;
  for (let i = 0; i < input.length; i++) {
    const ch = input[i];
    if (quoted) {
      if (ch === '"') {
        if (input[i + 1] === '"') {
          cell += '"';
          i++;
        } else {
          quoted = false;
        }
      } else {
        cell += ch;
      }
    } else if (ch === '"' && cell === "") {
      quoted = true;
    } else if (ch === "\t") {
      row.push(cell);
      cell = "";
    } else if (ch === "\n") {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += ch;
    }
  }
  row.push(cell);
  rows.push(row);
  if (rows.length > 1 && rows[rows.length - 1].length === 1 && rows[rows.length - 1][0] === "") {
    rows.pop();
  }
  return rows;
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
          <button data-act="copy" class="btn btn-icon icon-btn" title="复制 (Ctrl+C)">${ICONS.copy}</button>
          <button data-act="cut" class="btn btn-icon icon-btn" title="剪切 (Ctrl+X)"${readOnly ? " disabled" : ""}>${ICONS.cut}</button>
          <button data-act="paste" class="btn btn-icon icon-btn" title="粘贴 (Ctrl+V)"${readOnly ? " disabled" : ""}>${ICONS.paste}</button>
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
        <span data-role="clipboard-status" class="meta-text clipboard-status" data-i18n-skip hidden></span>
      </div>

      <div data-role="search-bar" class="search-bar" hidden>
        <input data-role="search-input" class="search-input" type="text" placeholder="搜索所有工作表单元格…" />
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
  const replaceInputEl = qRole("replace-input");
  const searchCountEl = qRole("search-count");
  const replaceStatusEl = qRole("replace-status");
  const clipboardStatusEl = qRole("clipboard-status");
  const fontSizeInputEl = qRole("font-size");
  const fontColorInputEl = qRole("font-color");
  const fillColorInputEl = qRole("fill-color");

  const st = {
    sheetIndex: Math.max(0, Math.min(initialSheetIndex, Math.max(0, wb.sheetCount - 1))),
    selRow: 0,
    selCol: 0,
    extRow: 0,
    extCol: 0,
    undoStack: [],
    redoStack: [],
    searchMatches: [],
    searchIndex: -1,
    activeCellInput: null,
    clipboard: null,
    dragSelection: null,
    clipboardTimer: null,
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

  function selectionBounds(data = wb.getSheetData(st.sheetIndex)) {
    if (!data) return { r0: 0, c0: 0, r1: 0, c1: 0 };
    const maxRow = Math.max(0, data.rowCount - 1);
    const maxCol = Math.max(0, data.colCount - 1);
    st.selRow = Math.max(0, Math.min(st.selRow, maxRow));
    st.selCol = Math.max(0, Math.min(st.selCol, maxCol));
    st.extRow = Math.max(0, Math.min(st.extRow, maxRow));
    st.extCol = Math.max(0, Math.min(st.extCol, maxCol));
    return {
      r0: Math.min(st.selRow, st.extRow),
      c0: Math.min(st.selCol, st.extCol),
      r1: Math.max(st.selRow, st.extRow),
      c1: Math.max(st.selCol, st.extCol),
    };
  }

  function updateSelectionUi(data = wb.getSheetData(st.sheetIndex), { scroll = false } = {}) {
    if (!data) return;
    const bounds = selectionBounds(data);
    const multi = bounds.r0 !== bounds.r1 || bounds.c0 !== bounds.c1;
    for (const td of gridWrapEl.querySelectorAll("td.xlsx-cell")) {
      const r = Number(td.dataset.r);
      const c = Number(td.dataset.c);
      const inRange = r >= bounds.r0 && r <= bounds.r1 && c >= bounds.c0 && c <= bounds.c1;
      td.classList.toggle("range-selected", inRange);
      td.classList.toggle("selected", r === st.selRow && c === st.selCol);
    }
    for (const th of gridWrapEl.querySelectorAll("th.xlsx-col-hdr[data-col]")) {
      const col = Number(th.dataset.col);
      th.classList.toggle("selected", col >= bounds.c0 && col <= bounds.c1);
    }
    for (const th of gridWrapEl.querySelectorAll("th.xlsx-row-hdr[data-row]")) {
      const row = Number(th.dataset.row);
      th.classList.toggle("selected", row >= bounds.r0 && row <= bounds.r1);
    }
    const cell = data.cells.get(`${st.selRow},${st.selCol}`);
    const ref = multi
      ? `${formatCellRef(bounds.r0, bounds.c0)}:${formatCellRef(bounds.r1, bounds.c1)}`
      : formatCellRef(st.selRow, st.selCol);
    cellRefEl.textContent = ref;
    statusRefEl.textContent = ref;
    if (document.activeElement !== formulaInputEl) {
      formulaInputEl.value = cell?.raw || "";
    }
    syncFormatControls(cell?.style || null);
    if (scroll) {
      const target = gridWrapEl.querySelector(`td[data-r="${st.selRow}"][data-c="${st.selCol}"]`);
      target?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
    }
  }

  function setSelection(anchorRow, anchorCol, focusRow, focusCol, { scroll = false } = {}) {
    st.selRow = anchorRow;
    st.selCol = anchorCol;
    st.extRow = focusRow;
    st.extCol = focusCol;
    updateSelectionUi(wb.getSheetData(st.sheetIndex), { scroll });
  }

  function selectCell(r, c, extend = false) {
    if (extend) {
      setSelection(st.selRow, st.selCol, r, c, { scroll: true });
    } else {
      setSelection(r, c, r, c, { scroll: true });
    }
  }

  function selectRowHeader(row, extend = false) {
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    const anchorRow = extend ? st.selRow : row;
    setSelection(anchorRow, 0, row, data.colCount - 1, { scroll: true });
  }

  function selectColumnHeader(col, extend = false) {
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    const anchorCol = extend ? st.selCol : col;
    setSelection(0, anchorCol, data.rowCount - 1, col, { scroll: true });
  }

  function selectAllCells() {
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    setSelection(0, 0, data.rowCount - 1, data.colCount - 1, { scroll: true });
  }

  function showClipboardStatus(zh, en) {
    if (!clipboardStatusEl) return;
    clipboardStatusEl.hidden = false;
    clipboardStatusEl.textContent = t(zh, en);
    if (st.clipboardTimer) clearTimeout(st.clipboardTimer);
    st.clipboardTimer = setTimeout(() => {
      st.clipboardTimer = null;
      clipboardStatusEl.hidden = true;
    }, 1800);
  }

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

  function cloneStyle(style) {
    if (!style) return null;
    try {
      return JSON.parse(JSON.stringify(style));
    } catch {
      return null;
    }
  }

  function copySelection(cut = false) {
    commitInlineCell(true);
    const data = wb.getSheetData(st.sheetIndex);
    if (!data) return;
    const bounds = selectionBounds(data);
    const rows = [];
    for (let r = bounds.r0; r <= bounds.r1; r++) {
      const row = [];
      for (let c = bounds.c0; c <= bounds.c1; c++) {
        const cell = data.cells.get(`${r},${c}`);
        row.push({ raw: cell?.raw || "", style: cloneStyle(cell?.style || null) });
      }
      rows.push(row);
    }
    const text = encodeClipboardTable(rows.map((row) => row.map((cell) => cell.raw)));
    st.clipboard = { text, rows };
    try {
      const pending = navigator.clipboard?.writeText?.(text);
      if (pending?.catch) pending.catch(() => {});
    } catch {
      // Internal clipboard remains available if Clipboard API is unavailable.
    }
    const count = (bounds.r1 - bounds.r0 + 1) * (bounds.c1 - bounds.c0 + 1);
    if (cut && !readOnly) {
      mutate(() => {
        let changed = false;
        for (let r = bounds.r0; r <= bounds.r1; r++) {
          for (let c = bounds.c0; c <= bounds.c1; c++) {
            if (wb.setCellValue(st.sheetIndex, r, c, "")) changed = true;
          }
        }
        return changed;
      });
      showClipboardStatus(
        `已剪切 ${count} 个单元格`,
        `Cut ${count === 1 ? "1 cell" : `${count} cells`}`,
      );
    } else {
      showClipboardStatus(
        `已复制 ${count} 个单元格`,
        `Copied ${count === 1 ? "1 cell" : `${count} cells`}`,
      );
    }
  }

  function applyClipboardStyle(sheetIndex, row, col, style) {
    if (!style) return;
    const font = style.font || {};
    const patch = {};
    if (typeof font.bold === "boolean") patch.bold = font.bold;
    if (typeof font.italic === "boolean") patch.italic = font.italic;
    if (typeof font.underline === "boolean") patch.underline = font.underline;
    if (Number.isFinite(font.sizePt)) patch.fontSizePt = font.sizePt;
    if (font.color) patch.fontColor = font.color;
    if (style.fill !== undefined) patch.fillColor = style.fill || "";
    if (Object.keys(patch).length) wb.setCellStyle(sheetIndex, row, col, patch);
    const alignment = {};
    if (style.align) alignment.horizontal = style.align;
    if (style.valign) alignment.vertical = style.valign;
    if (Object.keys(alignment).length) wb.setCellAlignment(sheetIndex, row, col, alignment);
  }

  async function pasteClipboardText(providedText = null) {
    if (readOnly) return;
    commitInlineCell(true);
    let text = providedText;
    if (text === null) {
      try {
        if (typeof navigator !== "undefined" && navigator.clipboard?.readText) {
          text = await navigator.clipboard.readText();
        }
      } catch {
        // Fall back to the in-editor clipboard.
      }
    }
    if (!text) text = st.clipboard?.text || "";
    if (!text) return;
    const internal = st.clipboard && text === st.clipboard.text ? st.clipboard.rows : null;
    const matrix = internal
      ? internal
      : parseClipboardTable(text).map((row) => row.map((raw) => ({ raw, style: null })));
    if (!matrix.length) return;
    const startRow = st.selRow;
    const startCol = st.selCol;
    mutate(() => {
      for (let r = 0; r < matrix.length; r++) {
        const row = matrix[r] || [];
        for (let c = 0; c < row.length; c++) {
          const entry = row[c];
          const raw = typeof entry === "string" ? entry : entry?.raw || "";
          wb.setCellValue(st.sheetIndex, startRow + r, startCol + c, raw);
          if (typeof entry === "object" && entry?.style) {
            applyClipboardStyle(st.sheetIndex, startRow + r, startCol + c, entry.style);
          }
        }
      }
      return true;
    });
    const maxCols = Math.max(1, ...matrix.map((row) => (row ? row.length : 0)));
    st.selRow = startRow;
    st.selCol = startCol;
    st.extRow = startRow + matrix.length - 1;
    st.extCol = startCol + maxCols - 1;
    const data = wb.getSheetData(st.sheetIndex);
    updateSelectionUi(data, { scroll: true });
    const count = matrix.reduce((sum, row) => sum + (row ? row.length : 0), 0);
    showClipboardStatus(
      `已粘贴 ${count} 个单元格`,
      `Pasted ${count === 1 ? "1 cell" : `${count} cells`}`,
    );
  }

  function render() {
    metaEl.textContent =
      wb.sheetCount === 1 ? t("1 个工作表", "1 sheet") : t(`${wb.sheetCount} 个工作表`, `${wb.sheetCount} sheets`);
    qAct("undo").disabled = readOnly || st.undoStack.length === 0;
    qAct("redo").disabled = readOnly || st.redoStack.length === 0;
    qAct("save").disabled = readOnly;
    qAct("cut").disabled = readOnly;
    qAct("paste").disabled = readOnly;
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
        st.extRow = 0;
        st.extCol = 0;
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
      th.dataset.col = String(c);
      th.title = `${colIndexToLetters(c)} ${t("列", "column")}`;
      th.addEventListener("click", (e) => {
        if (st.activeCellInput) commitInlineCell(true);
        selectColumnHeader(c, e.shiftKey);
      });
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
        resizer.addEventListener("click", (e) => e.stopPropagation());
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
      rth.dataset.row = String(r);
      rth.title = `${r + 1} ${t("行", "row")}`;
      rth.addEventListener("click", (e) => {
        if (st.activeCellInput) commitInlineCell(true);
        selectRowHeader(r, e.shiftKey);
      });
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
        rResizer.addEventListener("click", (e) => e.stopPropagation());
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
        if (hitSet.has(key)) td.classList.add("pptx-search-hit");

        td.addEventListener("pointerdown", (e) => {
          if (e.button !== 0 || e.target?.closest?.("input")) return;
          if (st.activeCellInput) commitInlineCell(true);
          if (e.shiftKey) {
            selectCell(r, c, true);
            st.dragSelection = null;
            return;
          }
          selectCell(r, c);
          st.dragSelection = { anchorRow: r, anchorCol: c };
        });
        td.addEventListener("pointerenter", () => {
          if (!st.dragSelection) return;
          setSelection(st.dragSelection.anchorRow, st.dragSelection.anchorCol, r, c);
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
    updateSelectionUi(data);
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
  function clearSelectionContents() {
    if (readOnly) return;
    const bounds = selectionBounds();
    mutate(() => {
      let changed = false;
      for (let r = bounds.r0; r <= bounds.r1; r++) {
        for (let c = bounds.c0; c <= bounds.c1; c++) {
          if (wb.setCellValue(st.sheetIndex, r, c, "")) changed = true;
        }
      }
      return changed;
    });
  }
  function applySelectionAlignment(alignment) {
    const bounds = selectionBounds();
    return mutate(() => {
      let changed = false;
      for (let r = bounds.r0; r <= bounds.r1; r++) {
        for (let c = bounds.c0; c <= bounds.c1; c++) {
          if (wb.setCellAlignment(st.sheetIndex, r, c, alignment)) changed = true;
        }
      }
      return changed;
    });
  }
  function patchSelectedStyle(patch) {
    const bounds = selectionBounds();
    return mutate(() => {
      let changed = false;
      for (let r = bounds.r0; r <= bounds.r1; r++) {
        for (let c = bounds.c0; c <= bounds.c1; c++) {
          if (wb.setCellStyle(st.sheetIndex, r, c, patch)) changed = true;
        }
      }
      return changed;
    });
  }
  qAct("clear-cell").addEventListener("click", clearSelectionContents);
  qAct("align-l").addEventListener("click", () => applySelectionAlignment({ horizontal: "left" }));
  qAct("align-c").addEventListener("click", () => applySelectionAlignment({ horizontal: "center" }));
  qAct("align-r").addEventListener("click", () => applySelectionAlignment({ horizontal: "right" }));
  qAct("valign-t").addEventListener("click", () => applySelectionAlignment({ vertical: "top" }));
  qAct("valign-c").addEventListener("click", () => applySelectionAlignment({ vertical: "center" }));
  qAct("valign-b").addEventListener("click", () => applySelectionAlignment({ vertical: "bottom" }));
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
    if (typeof idx === "number" && idx >= 0) {
      st.sheetIndex = idx;
      st.selRow = 0;
      st.selCol = 0;
      st.extRow = 0;
      st.extCol = 0;
      render();
    }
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
    st.extRow = m.row;
    st.extCol = m.col;
    render();
    updateSelectionUi(wb.getSheetData(st.sheetIndex), { scroll: true });
  }
  function refreshSearch({ keepIndex = false } = {}) {
    st.searchMatches = wb.search(searchInputEl.value);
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
      count = mutate(() => wb.replaceAll(query, replacement));
      refreshSearch({ keepIndex: false });
    } else {
      const match = st.searchMatches[st.searchIndex];
      if (!match) return;
      const cell = wb.getSheetData(match.sheetIndex)?.cells.get(`${match.row},${match.col}`);
      if (!cell || !cell.raw.toLowerCase().includes(query.toLowerCase())) return;
      count = mutate(() => wb.replaceMatch(match, query, replacement, false));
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

  qAct("copy").addEventListener("click", () => copySelection(false));
  qAct("cut").addEventListener("click", () => copySelection(true));
  qAct("paste").addEventListener("click", () => void pasteClipboardText());
  const onPointerUp = () => {
    st.dragSelection = null;
  };
  const onPasteEvent = (e) => {
    const target = e.target;
    if (target && ["INPUT", "TEXTAREA"].includes(target.tagName)) return;
    const text = e.clipboardData?.getData("text/plain");
    if (typeof text === "string" && text) {
      e.preventDefault();
      void pasteClipboardText(text);
    }
  };
  window.addEventListener("pointerup", onPointerUp);
  window.addEventListener("paste", onPasteEvent);

  const onKeyDown = (e) => {
    const mod = e.ctrlKey || e.metaKey;
    const inInput = document.activeElement && ["INPUT", "TEXTAREA"].includes(document.activeElement.tagName);
    if (mod && e.key.toLowerCase() === "s") {
      // Orca native save emits editor.flush, which commits and syncs.
      return;
    }
    if (mod && e.key.toLowerCase() === "f") { e.preventDefault(); searchBarEl.hidden = false; searchInputEl.focus(); return; }
    if (inInput) return;
    const key = e.key.toLowerCase();
    if (mod && key === "a") { e.preventDefault(); selectAllCells(); return; }
    if (mod && key === "c") { e.preventDefault(); copySelection(false); return; }
    if (mod && key === "x") {
      if (!readOnly) {
        e.preventDefault();
        copySelection(true);
      }
      return;
    }
    if (mod && key === "v") {
      if (!readOnly) {
        e.preventDefault();
        void pasteClipboardText();
      }
      return;
    }
    if (e.altKey && e.key === "=" && !readOnly) { e.preventDefault(); autoSumAtSelection(); return; }
    if (mod && key === "z") { e.preventDefault(); if (e.shiftKey) redo(); else undo(); return; }
    if (mod && key === "y") { e.preventDefault(); redo(); return; }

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

    const moveSelection = (dr, dc) => {
      if (e.shiftKey) {
        setSelection(st.selRow, st.selCol, st.extRow + dr, st.extCol + dc, { scroll: true });
      } else {
        selectCell(st.selRow + dr, st.selCol + dc);
      }
    };
    if (e.key === "ArrowUp") { e.preventDefault(); moveSelection(-1, 0); }
    else if (e.key === "ArrowDown") { e.preventDefault(); moveSelection(1, 0); }
    else if (e.key === "ArrowLeft") { e.preventDefault(); moveSelection(0, -1); }
    else if (e.key === "ArrowRight") { e.preventDefault(); moveSelection(0, 1); }
    else if (e.key === "Tab") { e.preventDefault(); selectCell(st.selRow, st.selCol + (e.shiftKey ? -1 : 1)); }
    else if (e.key === "Delete" || e.key === "Backspace") {
      if (!readOnly) { e.preventDefault(); clearSelectionContents(); }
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
      window.removeEventListener("pointerup", onPointerUp);
      window.removeEventListener("paste", onPasteEvent);
      if (st.clipboardTimer) clearTimeout(st.clipboardTimer);
    },
  };
}
