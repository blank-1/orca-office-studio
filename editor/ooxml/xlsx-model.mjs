/**
 * Pure OOXML Excel (.xlsx / .xlsm) parser and lossless XML patcher.
 * Preserves untouched ZIP entries (charts, pivot tables, themes, drawings, macros)
 * and only re-serializes mutated worksheet/workbook XML parts.
 */

import { ZipArchive } from "../zip.mjs";
import { replaceLiteral } from "../replace-utils.mjs";
import {
  NS_CT,
  NS_R,
  NS_REL,
  attr,
  child,
  children,
  createEl,
  defaultParseXml,
  defaultSerializeXml,
  descendants,
  localName,
  numAttr,
  parseRelsDoc,
  removeChildren,
} from "./xml-util.mjs";

export const NS_SS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_TYPE_SHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet";
const CT_SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml";
const MINIMAL_STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="${NS_SS}">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>
  <cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>
</styleSheet>`;

export function colIndexToLetters(col0) {
  let n = col0 + 1;
  let out = "";
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out;
}

export function colLettersToIndex(letters) {
  let col = 0;
  const up = String(letters || "").toUpperCase();
  for (let i = 0; i < up.length; i++) {
    col = col * 26 + (up.charCodeAt(i) - 64);
  }
  return col - 1;
}

export function parseCellRef(ref) {
  const m = String(ref || "").trim().match(/^\$?([A-Za-z]+)\$?(\d+)$/);
  if (!m) return null;
  return {
    col: colLettersToIndex(m[1]),
    row: Number(m[2]) - 1,
  };
}

export function formatCellRef(row0, col0) {
  return `${colIndexToLetters(col0)}${row0 + 1}`;
}

function parseRgbHex(raw) {
  if (!raw) return null;
  const clean = String(raw).replace(/^#/, "").trim();
  if (clean.length === 8) return `#${clean.slice(2)}`;
  if (clean.length === 6) return `#${clean}`;
  return null;
}

/** Normalize #RRGGBB / RRGGBB (or existing ARGB) to OOXML ARGB `FFRRGGBB`. */
function normalizeArgb(raw) {
  if (typeof raw !== "string") return null;
  const clean = raw.trim().replace(/^#/, "");
  if (/^[0-9a-fA-F]{6}$/.test(clean)) return `FF${clean.toUpperCase()}`;
  if (/^[0-9a-fA-F]{8}$/.test(clean)) return clean.toUpperCase();
  return null;
}

const FONT_CHILD_ORDER = [
  "b", "i", "strike", "condense", "extend", "outline", "shadow",
  "u", "vertAlign", "sz", "color", "name", "family", "charset", "scheme",
];

function insertFontChild(doc, fontEl, el) {
  const order = FONT_CHILD_ORDER.indexOf(localName(el));
  if (order >= 0) {
    for (const ch of children(fontEl)) {
      const chOrder = FONT_CHILD_ORDER.indexOf(localName(ch));
      if (chOrder > order) {
        fontEl.insertBefore(el, ch);
        return el;
      }
    }
  }
  fontEl.appendChild(el);
  return el;
}

function setFontToggle(doc, fontEl, tag, enabled) {
  const existing = child(fontEl, tag);
  if (enabled) {
    const el = existing || insertFontChild(doc, fontEl, createEl(doc, NS_SS, tag));
    el.removeAttribute("val");
  } else if (existing) {
    fontEl.removeChild(existing);
  }
}

function applyFontPatch(doc, fontEl, { patch, fontSizePt, fontColor }) {
  if (patch.bold !== undefined) setFontToggle(doc, fontEl, "b", Boolean(patch.bold));
  if (patch.italic !== undefined) setFontToggle(doc, fontEl, "i", Boolean(patch.italic));
  if (patch.underline !== undefined) setFontToggle(doc, fontEl, "u", Boolean(patch.underline));

  if (fontSizePt !== null) {
    const szEl = child(fontEl, "sz") || insertFontChild(doc, fontEl, createEl(doc, NS_SS, "sz"));
    szEl.setAttribute("val", String(fontSizePt));
  }

  if (patch.fontColor !== undefined) {
    const existing = child(fontEl, "color");
    if (patch.fontColor === null || patch.fontColor === "") {
      if (existing) fontEl.removeChild(existing);
    } else {
      const colorEl = existing || insertFontChild(doc, fontEl, createEl(doc, NS_SS, "color"));
      for (const a of ["theme", "tint", "indexed", "auto"]) colorEl.removeAttribute(a);
      colorEl.setAttribute("rgb", fontColor);
    }
  }
}

function parseSharedStrings(ssDoc) {
  const list = [];
  if (!ssDoc) return list;
  for (const si of children(ssDoc.documentElement, "si")) {
    const directT = child(si, "t");
    if (directT) {
      list.push(directT.textContent || "");
    } else {
      const parts = [];
      for (const r of children(si, "r")) {
        const t = child(r, "t");
        if (t) parts.push(t.textContent || "");
      }
      list.push(parts.join(""));
    }
  }
  return list;
}

function parseStyles(stylesDoc) {
  const fonts = [];
  const fills = [];
  const xfs = [];
  const numFmts = new Map();
  if (!stylesDoc) return { xfs, numFmts };

  const root = stylesDoc.documentElement;
  const numFmtsEl = child(root, "numFmts");
  if (numFmtsEl) {
    for (const nf of children(numFmtsEl, "numFmt")) {
      const id = numAttr(nf, "numFmtId", null);
      const code = attr(nf, "formatCode");
      if (id !== null && code) numFmts.set(id, code);
    }
  }

  const fontsEl = child(root, "fonts");
  if (fontsEl) {
    for (const f of children(fontsEl, "font")) {
      const colorEl = child(f, "color");
      const szEl = child(f, "sz");
      const uEl = child(f, "u");
      const uVal = uEl ? attr(uEl, "val") : null;
      fonts.push({
        bold: Boolean(child(f, "b")),
        italic: Boolean(child(f, "i")),
        underline: Boolean(uEl) && uVal !== "none" && uVal !== "0",
        color: colorEl ? parseRgbHex(attr(colorEl, "rgb")) : null,
        sizePt: szEl ? numAttr(szEl, "val", null) : null,
      });
    }
  }

  const fillsEl = child(root, "fills");
  if (fillsEl) {
    for (const fill of children(fillsEl, "fill")) {
      const pat = child(fill, "patternFill");
      const patType = pat ? attr(pat, "patternType") : null;
      if (pat && patType === "solid") {
        const fg = child(pat, "fgColor");
        fills.push(fg ? parseRgbHex(attr(fg, "rgb")) : null);
      } else {
        fills.push(null);
      }
    }
  }

  const cellXfsEl = child(root, "cellXfs");
  if (cellXfsEl) {
    for (const xf of children(cellXfsEl, "xf")) {
      const fontId = numAttr(xf, "fontId", 0) || 0;
      const fillId = numAttr(xf, "fillId", 0) || 0;
      const numFmtId = numAttr(xf, "numFmtId", 0) || 0;
      const alignEl = child(xf, "alignment");
      xfs.push({
        font: fonts[fontId] || {},
        fill: fills[fillId] || null,
        numFmtId,
        numFmtCode: numFmts.get(numFmtId) || "",
        align: alignEl ? attr(alignEl, "horizontal") || null : null,
        valign: alignEl ? attr(alignEl, "vertical") || null : null,
      });
    }
  }
  return { xfs, numFmts };
}

function formatNumericDisplay(valStr, xf) {
  const n = Number(valStr);
  if (!Number.isFinite(n)) return valStr;
  const id = xf?.numFmtId || 0;
  const code = xf?.numFmtCode || "";
  if (id === 9 || id === 10 || code.includes("%")) {
    const decimals = id === 9 ? 0 : (code.includes("0.00") ? 2 : code.includes("0.0") ? 1 : 0);
    return `${(n * 100).toFixed(decimals)}%`;
  }
  if ((id >= 14 && id <= 22) || (/[ymd]/i.test(code) && !code.includes("0.0"))) {
    // Excel serial date (epoch 1899-12-30)
    if (n > 1 && n < 200000) {
      const ms = Date.UTC(1899, 11, 30) + Math.round(n) * 86400000;
      const d = new Date(ms);
      const y = d.getUTCFullYear();
      const m = String(d.getUTCMonth() + 1).padStart(2, "0");
      const day = String(d.getUTCDate()).padStart(2, "0");
      return `${y}-${m}-${day}`;
    }
  }
  return valStr;
}

/** Lightweight safe formula evaluator for common Excel formulas (`SUM`, `AVERAGE`, `MIN`, `MAX`, `COUNT`, `+ - * /`). */
function evaluateBasicFormula(formulaText, getCellNumber) {
  const expr = String(formulaText || "").trim();
  if (!expr) return null;

  const expandRange = (aRef, bRef) => {
    const a = parseCellRef(aRef);
    const b = parseCellRef(bRef);
    if (!a || !b) return [];
    const r0 = Math.min(a.row, b.row);
    const r1 = Math.max(a.row, b.row);
    const c0 = Math.min(a.col, b.col);
    const c1 = Math.max(a.col, b.col);
    const nums = [];
    for (let r = r0; r <= r1; r++) {
      for (let c = c0; c <= c1; c++) {
        const v = getCellNumber(r, c);
        if (v !== null) nums.push(v);
      }
    }
    return nums;
  };

  // Single aggregate call like SUM(A1:A10) or AVERAGE(B2:D2)
  const fnMatch = expr.match(/^(SUM|AVERAGE|AVG|MIN|MAX|COUNT)\s*\(([^()]+)\)$/i);
  if (fnMatch) {
    const fn = fnMatch[1].toUpperCase();
    const args = fnMatch[2].split(",").map((s) => s.trim()).filter(Boolean);
    const values = [];
    for (const arg of args) {
      if (arg.includes(":")) {
        const [a, b] = arg.split(":");
        values.push(...expandRange(a, b));
      } else {
        const ref = parseCellRef(arg);
        if (ref) {
          const v = getCellNumber(ref.row, ref.col);
          if (v !== null) values.push(v);
        } else if (Number.isFinite(Number(arg))) {
          values.push(Number(arg));
        }
      }
    }
    if (fn === "COUNT") return values.length;
    if (values.length === 0) return 0;
    if (fn === "SUM") return values.reduce((a, b) => a + b, 0);
    if (fn === "AVERAGE" || fn === "AVG") return values.reduce((a, b) => a + b, 0) / values.length;
    if (fn === "MIN") return Math.min(...values);
    if (fn === "MAX") return Math.max(...values);
  }

  // Simple arithmetic expression with cell refs & numbers only (no eval!)
  const substituted = expr.replace(/\$?[A-Za-z]+\$?\d+/g, (tok) => {
    const ref = parseCellRef(tok);
    if (!ref) return "NaN";
    const v = getCellNumber(ref.row, ref.col);
    return String(v ?? 0);
  });
  if (!/^[0-9+\-*/().\s]+$/.test(substituted)) return null;
  try {
    return evalArithmetic(substituted);
  } catch {
    return null;
  }
}

/** Recursive-descent arithmetic parser (safe, CSP-compliant, zero eval/Function). */
function evalArithmetic(src) {
  let pos = 0;
  const skip = () => { while (pos < src.length && /\s/.test(src[pos])) pos++; };
  const parseExpr = () => {
    let left = parseTerm();
    while (true) {
      skip();
      if (src[pos] === "+") { pos++; left += parseTerm(); }
      else if (src[pos] === "-") { pos++; left -= parseTerm(); }
      else break;
    }
    return left;
  };
  const parseTerm = () => {
    let left = parseFactor();
    while (true) {
      skip();
      if (src[pos] === "*") { pos++; left *= parseFactor(); }
      else if (src[pos] === "/") {
        pos++;
        const right = parseFactor();
        left = right === 0 ? NaN : left / right;
      } else break;
    }
    return left;
  };
  const parseFactor = () => {
    skip();
    if (src[pos] === "+") { pos++; return parseFactor(); }
    if (src[pos] === "-") { pos++; return -parseFactor(); }
    if (src[pos] === "(") {
      pos++;
      const v = parseExpr();
      skip();
      if (src[pos] === ")") pos++;
      return v;
    }
    const start = pos;
    while (pos < src.length && /[0-9.]/.test(src[pos])) pos++;
    if (pos === start) return NaN;
    return Number(src.slice(start, pos));
  };
  const val = parseExpr();
  skip();
  return pos === src.length && Number.isFinite(val) ? val : null;
}

export class XlsxWorkbook {
  constructor(zip, xmlCodec) {
    this.zip = zip;
    this.parseXml = xmlCodec.parseXml;
    this.serializeXml = xmlCodec.serializeXml;
    this.xmlDocs = new Map();
    this.dirtyParts = new Set();
    this.sharedStrings = [];
    this.styles = { xfs: [], numFmts: new Map() };
    /** @type {Array<{ name: string, sheetId: string, rId: string, path: string }>} */
    this.sheets = [];
  }

  static async load(bytes, options = {}) {
    const zip = await ZipArchive.loadAsync(bytes);
    const xmlCodec = {
      parseXml: options.parseXml || defaultParseXml,
      serializeXml: options.serializeXml || defaultSerializeXml,
    };
    const wb = new XlsxWorkbook(zip, xmlCodec);
    await wb._loadParts();
    return wb;
  }

  async _loadParts() {
    const xmlPaths = [];
    this.zip.forEach((relPath, entry) => {
      if (entry.dir) return;
      if (
        relPath === "[Content_Types].xml" ||
        relPath === "xl/workbook.xml" ||
        relPath === "xl/_rels/workbook.xml.rels" ||
        relPath === "xl/sharedStrings.xml" ||
        relPath === "xl/styles.xml" ||
        (relPath.startsWith("xl/worksheets/") && relPath.endsWith(".xml"))
      ) {
        xmlPaths.push(relPath);
      }
    });
    await Promise.all(
      xmlPaths.map(async (p) => {
        const f = this.zip.file(p);
        if (!f) return;
        const text = await f.async("string");
        this.xmlDocs.set(p, this.parseXml(text));
      }),
    );
    if (!this.xmlDocs.has("xl/workbook.xml")) {
      throw new Error("Missing xl/workbook.xml — not a valid XLSX file.");
    }
    this.sharedStrings = parseSharedStrings(this.xmlDocs.get("xl/sharedStrings.xml"));
    this.styles = parseStyles(this.xmlDocs.get("xl/styles.xml"));
    this._refreshSheetList();
  }

  _refreshSheetList() {
    const wbDoc = this.xmlDocs.get("xl/workbook.xml");
    const rels = parseRelsDoc(this.xmlDocs.get("xl/_rels/workbook.xml.rels"), "xl/workbook.xml");
    const sheetsEl = child(wbDoc?.documentElement, "sheets");
    const out = [];
    if (sheetsEl) {
      for (const sh of children(sheetsEl, "sheet")) {
        const name = attr(sh, "name") || "Sheet";
        const sheetId = attr(sh, "sheetId") || "";
        const rId = attr(sh, "r:id") || "";
        const rel = rels.get(rId);
        if (!rel) continue;
        out.push({ name, sheetId, rId, path: rel.resolvedTarget });
      }
    }
    this.sheets = out;
  }

  get sheetCount() {
    return this.sheets.length;
  }

  getSheetData(sheetIndex) {
    const meta = this.sheets[sheetIndex];
    if (!meta) return null;
    const doc = this.xmlDocs.get(meta.path);
    if (!doc) return null;
    const root = doc.documentElement;
    const sheetData = child(root, "sheetData");

    const cells = new Map(); // key `${r},${c}` -> { row, col, ref, display, raw, formula, style }
    const colWidthsPx = new Map();
    const rowHeightsPx = new Map();
    let maxRow = 0;
    let maxCol = 0;

    const colsEl = child(root, "cols");
    if (colsEl) {
      for (const colEl of children(colsEl, "col")) {
        const min = (numAttr(colEl, "min", 1) || 1) - 1;
        const max = (numAttr(colEl, "max", min + 1) || min + 1) - 1;
        const wChars = numAttr(colEl, "width", null);
        if (wChars !== null && wChars > 0) {
          const px = Math.max(32, Math.round(wChars * 7.5 + 8));
          for (let c = min; c <= Math.min(max, 80); c++) colWidthsPx.set(c, px);
        }
      }
    }

    if (sheetData) {
      for (const rowEl of children(sheetData, "row")) {
        const r1 = numAttr(rowEl, "r", null);
        const htPt = numAttr(rowEl, "ht", null);
        if (r1 !== null && htPt !== null && htPt > 0) {
          rowHeightsPx.set(r1 - 1, Math.max(18, Math.round(htPt * (96 / 72))));
        }
        let fallbackCol = 0;
        for (const cEl of children(rowEl, "c")) {
          const refStr = attr(cEl, "r");
          const parsed = refStr ? parseCellRef(refStr) : null;
          const row = parsed ? parsed.row : (r1 !== null ? r1 - 1 : 0);
          const col = parsed ? parsed.col : fallbackCol;
          fallbackCol = col + 1;

          const type = attr(cEl, "t") || "";
          const styleIdx = numAttr(cEl, "s", -1);
          const xf = styleIdx >= 0 ? this.styles.xfs[styleIdx] || null : null;
          const fEl = child(cEl, "f");
          const vEl = child(cEl, "v");
          const isEl = child(cEl, "is");
          const formula = fEl ? (fEl.textContent || "") : null;

          let display = "";
          let raw = "";
          if (type === "s") {
            const idx = Number(vEl?.textContent);
            display = Number.isInteger(idx) ? (this.sharedStrings[idx] ?? "") : "";
            raw = display;
          } else if (type === "inlineStr") {
            const directT = isEl ? child(isEl, "t") : null;
            if (directT) {
              display = directT.textContent || "";
            } else if (isEl) {
              display = children(isEl, "r").map((r) => child(r, "t")?.textContent || "").join("");
            }
            raw = display;
          } else if (type === "b") {
            display = vEl?.textContent === "1" ? "TRUE" : "FALSE";
            raw = display;
          } else if (type === "str" || type === "e") {
            display = vEl?.textContent || "";
            raw = formula ? `=${formula}` : display;
          } else {
            const valText = vEl?.textContent ?? "";
            display = valText !== "" ? formatNumericDisplay(valText, xf) : "";
            raw = formula ? `=${formula}` : valText;
          }

          if (formula && display === "") {
            raw = `=${formula}`;
          }

          cells.set(`${row},${col}`, {
            row,
            col,
            ref: formatCellRef(row, col),
            display,
            raw,
            formula,
            style: xf,
          });
          if (row > maxRow) maxRow = row;
          if (col > maxCol) maxCol = col;
        }
      }
    }

    // Evaluate any formulas without cached display values
    const getNum = (r, c) => {
      const cell = cells.get(`${r},${c}`);
      if (!cell) return null;
      const n = Number(cell.display);
      return Number.isFinite(n) && cell.display !== "" ? n : null;
    };
    for (const cell of cells.values()) {
      if (cell.formula && cell.display === "") {
        const evalVal = evaluateBasicFormula(cell.formula, getNum);
        if (evalVal !== null) {
          cell.display = formatNumericDisplay(String(Number(evalVal.toFixed(6))), cell.style);
        } else {
          cell.display = `=${cell.formula}`;
        }
      }
    }

    // Parse merged cell ranges
    const merges = [];
    const mergeCellsEl = child(root, "mergeCells");
    if (mergeCellsEl) {
      for (const mc of children(mergeCellsEl, "mergeCell")) {
        const ref = attr(mc, "ref") || "";
        const [aStr, bStr] = ref.split(":");
        const a = parseCellRef(aStr);
        const b = parseCellRef(bStr);
        if (a && b) {
          merges.push({
            r0: Math.min(a.row, b.row),
            c0: Math.min(a.col, b.col),
            r1: Math.max(a.row, b.row),
            c1: Math.max(a.col, b.col),
          });
          if (b.row > maxRow) maxRow = b.row;
          if (b.col > maxCol) maxCol = b.col;
        }
      }
    }

    return {
      index: sheetIndex,
      name: meta.name,
      path: meta.path,
      rowCount: Math.max(20, maxRow + 6),
      colCount: Math.max(10, maxCol + 4),
      colWidthsPx,
      rowHeightsPx,
      cells,
      merges,
    };
  }

  captureXmlSnapshot() {
    const docs = new Map();
    for (const [p, d] of this.xmlDocs.entries()) {
      docs.set(p, this.serializeXml(d));
    }
    return { docs, dirtyParts: new Set(this.dirtyParts) };
  }

  restoreXmlSnapshot(snap) {
    this.xmlDocs.clear();
    for (const [p, xml] of snap.docs.entries()) {
      this.xmlDocs.set(p, this.parseXml(xml));
    }
    this.dirtyParts = new Set(snap.dirtyParts);
    for (const p of this.xmlDocs.keys()) this.dirtyParts.add(p);
    this._refreshSheetList();
  }

  setCellValue(sheetIndex, row0, col0, inputText) {
    const meta = this.sheets[sheetIndex];
    if (!meta || row0 < 0 || col0 < 0) return false;
    const doc = this.xmlDocs.get(meta.path);
    if (!doc) return false;

    let sheetData = child(doc.documentElement, "sheetData");
    if (!sheetData) {
      sheetData = createEl(doc, NS_SS, "sheetData");
      doc.documentElement.appendChild(sheetData);
    }

    const r1 = row0 + 1;
    const targetRef = formatCellRef(row0, col0);

    // Find or insert <row r="r1"> in sorted order
    let rowEl = null;
    const rows = children(sheetData, "row");
    for (const r of rows) {
      const rn = numAttr(r, "r", 0);
      if (rn === r1) {
        rowEl = r;
        break;
      }
      if (rn > r1) {
        rowEl = createEl(doc, NS_SS, "row");
        rowEl.setAttribute("r", String(r1));
        sheetData.insertBefore(rowEl, r);
        break;
      }
    }
    if (!rowEl) {
      rowEl = createEl(doc, NS_SS, "row");
      rowEl.setAttribute("r", String(r1));
      sheetData.appendChild(rowEl);
    }

    // Find or insert <c r="targetRef"> in sorted column order
    let cEl = null;
    for (const c of children(rowEl, "c")) {
      const parsed = parseCellRef(attr(c, "r"));
      if (parsed && parsed.col === col0) {
        cEl = c;
        break;
      }
      if (parsed && parsed.col > col0) {
        cEl = createEl(doc, NS_SS, "c");
        cEl.setAttribute("r", targetRef);
        rowEl.insertBefore(cEl, c);
        break;
      }
    }
    if (!cEl) {
      cEl = createEl(doc, NS_SS, "c");
      cEl.setAttribute("r", targetRef);
      rowEl.appendChild(cEl);
    }

    // Clear existing value/formula children while keeping style attribute `s`
    removeChildren(cEl, ["f", "v", "is"]);
    const trimmed = String(inputText ?? "");

    if (trimmed === "") {
      cEl.removeAttribute("t");
    } else if (trimmed.startsWith("=")) {
      cEl.removeAttribute("t");
      const f = createEl(doc, NS_SS, "f");
      f.textContent = trimmed.slice(1);
      cEl.appendChild(f);
      // Evaluate basic formula for immediate cached <v>
      const sheetDataSnapshot = this.getSheetData(sheetIndex);
      const getNum = (r, c) => {
        const cell = sheetDataSnapshot?.cells.get(`${r},${c}`);
        if (!cell) return null;
        const n = Number(cell.display);
        return Number.isFinite(n) && cell.display !== "" ? n : null;
      };
      const evalVal = evaluateBasicFormula(trimmed.slice(1), getNum);
      if (evalVal !== null) {
        const v = createEl(doc, NS_SS, "v");
        v.textContent = String(evalVal);
        cEl.appendChild(v);
      }
    } else if (trimmed.toUpperCase() === "TRUE" || trimmed.toUpperCase() === "FALSE") {
      cEl.setAttribute("t", "b");
      const v = createEl(doc, NS_SS, "v");
      v.textContent = trimmed.toUpperCase() === "TRUE" ? "1" : "0";
      cEl.appendChild(v);
    } else if (/^-?\d+(\.\d+)?$/.test(trimmed.trim())) {
      cEl.removeAttribute("t");
      const v = createEl(doc, NS_SS, "v");
      v.textContent = trimmed.trim();
      cEl.appendChild(v);
    } else {
      cEl.setAttribute("t", "inlineStr");
      const isEl = createEl(doc, NS_SS, "is");
      const tEl = createEl(doc, NS_SS, "t");
      if (/^\s|\s$/.test(trimmed)) tEl.setAttribute("xml:space", "preserve");
      tEl.textContent = trimmed;
      isEl.appendChild(tEl);
      cEl.appendChild(isEl);
    }

    this.dirtyParts.add(meta.path);
    return true;
  }

  setColWidth(sheetIndex, col0, widthPx) {
    const meta = this.sheets[sheetIndex];
    if (!meta || col0 < 0 || !Number.isFinite(widthPx)) return false;
    const doc = this.xmlDocs.get(meta.path);
    if (!doc) return false;
    const root = doc.documentElement;
    let colsEl = child(root, "cols");
    if (!colsEl) {
      colsEl = createEl(doc, NS_SS, "cols");
      const sheetData = child(root, "sheetData");
      root.insertBefore(colsEl, sheetData || null);
    }
    const c1 = col0 + 1;
    const wChars = Math.max(3, Number(((Math.max(32, widthPx) - 8) / 7.5).toFixed(2)));
    let colEl = null;
    for (const c of children(colsEl, "col")) {
      if (numAttr(c, "min", 0) === c1 && numAttr(c, "max", 0) === c1) {
        colEl = c;
        break;
      }
    }
    if (!colEl) {
      colEl = createEl(doc, NS_SS, "col");
      colEl.setAttribute("min", String(c1));
      colEl.setAttribute("max", String(c1));
      colsEl.appendChild(colEl);
    }
    colEl.setAttribute("width", String(wChars));
    colEl.setAttribute("customWidth", "1");
    this.dirtyParts.add(meta.path);
    return true;
  }

  setRowHeight(sheetIndex, row0, heightPx) {
    const meta = this.sheets[sheetIndex];
    if (!meta || row0 < 0 || !Number.isFinite(heightPx)) return false;
    const doc = this.xmlDocs.get(meta.path);
    if (!doc) return false;
    let sheetData = child(doc.documentElement, "sheetData");
    if (!sheetData) {
      sheetData = createEl(doc, NS_SS, "sheetData");
      doc.documentElement.appendChild(sheetData);
    }
    const r1 = row0 + 1;
    let rowEl = null;
    for (const r of children(sheetData, "row")) {
      const rn = numAttr(r, "r", 0);
      if (rn === r1) { rowEl = r; break; }
      if (rn > r1) {
        rowEl = createEl(doc, NS_SS, "row");
        rowEl.setAttribute("r", String(r1));
        sheetData.insertBefore(rowEl, r);
        break;
      }
    }
    if (!rowEl) {
      rowEl = createEl(doc, NS_SS, "row");
      rowEl.setAttribute("r", String(r1));
      sheetData.appendChild(rowEl);
    }
    const pt = Number((Math.max(18, heightPx) * (72 / 96)).toFixed(2));
    rowEl.setAttribute("ht", String(pt));
    rowEl.setAttribute("customHeight", "1");
    this.dirtyParts.add(meta.path);
    return true;
  }

  _ensureStylesDoc() {
    let stylesDoc = this.xmlDocs.get("xl/styles.xml");
    if (!stylesDoc) {
      stylesDoc = this.parseXml(MINIMAL_STYLES_XML);
      this.xmlDocs.set("xl/styles.xml", stylesDoc);
    }
    return stylesDoc;
  }

  _ensureCell(sheetDoc, row0, col0) {
    let sheetData = child(sheetDoc.documentElement, "sheetData");
    if (!sheetData) {
      sheetData = createEl(sheetDoc, NS_SS, "sheetData");
      sheetDoc.documentElement.appendChild(sheetData);
    }
    const r1 = row0 + 1;
    const targetRef = formatCellRef(row0, col0);
    let rowEl = children(sheetData, "row").find((r) => numAttr(r, "r", 0) === r1);
    if (!rowEl) {
      rowEl = createEl(sheetDoc, NS_SS, "row");
      rowEl.setAttribute("r", String(r1));
      sheetData.appendChild(rowEl);
    }
    let cEl = children(rowEl, "c").find((c) => attr(c, "r") === targetRef);
    if (!cEl) {
      cEl = createEl(sheetDoc, NS_SS, "c");
      cEl.setAttribute("r", targetRef);
      rowEl.appendChild(cEl);
    }
    return cEl;
  }

  setCellStyle(sheetIndex, row0, col0, patch = {}) {
    const meta = this.sheets[sheetIndex];
    if (!meta || row0 < 0 || col0 < 0 || !patch || typeof patch !== "object") return false;
    const sheetDoc = this.xmlDocs.get(meta.path);
    if (!sheetDoc) return false;

    const hasFontPatch =
      patch.bold !== undefined ||
      patch.italic !== undefined ||
      patch.underline !== undefined ||
      patch.fontSizePt !== undefined ||
      patch.fontColor !== undefined;
    const hasFillPatch = patch.fillColor !== undefined;
    if (!hasFontPatch && !hasFillPatch) return false;

    let fontColorValue = null;
    if (patch.fontColor !== undefined && patch.fontColor !== null && patch.fontColor !== "") {
      fontColorValue = normalizeArgb(patch.fontColor);
      if (!fontColorValue) return false;
    }
    const resetFill = patch.fillColor === "" || patch.fillColor === null;
    let fillColorValue = null;
    if (hasFillPatch && !resetFill) {
      fillColorValue = normalizeArgb(patch.fillColor);
      if (!fillColorValue) return false;
    }
    let fontSizePt = null;
    if (patch.fontSizePt !== undefined) {
      const n = Number(patch.fontSizePt);
      if (!Number.isFinite(n)) return false;
      fontSizePt = Math.min(96, Math.max(6, n));
    }

    const stylesDoc = this._ensureStylesDoc();
    const cEl = this._ensureCell(sheetDoc, row0, col0);
    const root = stylesDoc.documentElement;

    let cellXfs = child(root, "cellXfs");
    if (!cellXfs) {
      cellXfs = createEl(stylesDoc, NS_SS, "cellXfs");
      root.appendChild(cellXfs);
    }
    const xfsList = children(cellXfs, "xf");
    const curStyleIdx = numAttr(cEl, "s", 0) || 0;
    const baseXf = xfsList[curStyleIdx] || xfsList[0] || null;
    const newXf = baseXf ? baseXf.cloneNode(true) : createEl(stylesDoc, NS_SS, "xf");
    if (!baseXf) {
      newXf.setAttribute("numFmtId", "0");
      newXf.setAttribute("fontId", "0");
      newXf.setAttribute("fillId", "0");
      newXf.setAttribute("borderId", "0");
    }

    if (hasFontPatch) {
      let fontsEl = child(root, "fonts");
      if (!fontsEl) {
        fontsEl = createEl(stylesDoc, NS_SS, "fonts");
        root.insertBefore(fontsEl, root.firstChild || null);
      }
      const fontList = children(fontsEl, "font");
      const baseFontId = numAttr(newXf, "fontId", 0) || 0;
      const baseFont = fontList[baseFontId] || fontList[0] || null;
      const newFont = baseFont ? baseFont.cloneNode(true) : createEl(stylesDoc, NS_SS, "font");
      if (!baseFont) {
        const sz = insertFontChild(stylesDoc, newFont, createEl(stylesDoc, NS_SS, "sz"));
        sz.setAttribute("val", "11");
      }
      applyFontPatch(stylesDoc, newFont, { patch, fontSizePt, fontColor: fontColorValue });
      fontsEl.appendChild(newFont);
      const newFontId = fontList.length;
      fontsEl.setAttribute("count", String(newFontId + 1));
      newXf.setAttribute("fontId", String(newFontId));
      newXf.setAttribute("applyFont", "1");
    }

    if (hasFillPatch) {
      if (resetFill) {
        newXf.setAttribute("fillId", "0");
      } else {
        let fillsEl = child(root, "fills");
        if (!fillsEl) {
          fillsEl = createEl(stylesDoc, NS_SS, "fills");
          const bordersEl = child(root, "borders");
          root.insertBefore(fillsEl, bordersEl || null);
        }
        const fillList = children(fillsEl, "fill");
        const newFill = createEl(stylesDoc, NS_SS, "fill");
        const pat = createEl(stylesDoc, NS_SS, "patternFill");
        pat.setAttribute("patternType", "solid");
        const fg = createEl(stylesDoc, NS_SS, "fgColor");
        fg.setAttribute("rgb", fillColorValue);
        const bg = createEl(stylesDoc, NS_SS, "bgColor");
        bg.setAttribute("indexed", "64");
        pat.appendChild(fg);
        pat.appendChild(bg);
        newFill.appendChild(pat);
        fillsEl.appendChild(newFill);
        const newFillId = fillList.length;
        fillsEl.setAttribute("count", String(newFillId + 1));
        newXf.setAttribute("fillId", String(newFillId));
      }
      newXf.setAttribute("applyFill", "1");
    }

    cellXfs.appendChild(newXf);
    cellXfs.setAttribute("count", String(xfsList.length + 1));
    cEl.setAttribute("s", String(xfsList.length));

    this.styles = parseStyles(stylesDoc);
    this.dirtyParts.add("xl/styles.xml");
    this.dirtyParts.add(meta.path);
    return true;
  }

  setCellAlignment(sheetIndex, row0, col0, { horizontal, vertical } = {}) {
    const meta = this.sheets[sheetIndex];
    if (!meta || row0 < 0 || col0 < 0) return false;
    const sheetDoc = this.xmlDocs.get(meta.path);
    if (!sheetDoc) return false;

    // Ensure xl/styles.xml exists
    const stylesDoc = this._ensureStylesDoc();
    const cEl = this._ensureCell(sheetDoc, row0, col0);

    let cellXfs = child(stylesDoc.documentElement, "cellXfs");
    if (!cellXfs) {
      cellXfs = createEl(stylesDoc, NS_SS, "cellXfs");
      stylesDoc.documentElement.appendChild(cellXfs);
    }
    const xfsList = children(cellXfs, "xf");
    const curStyleIdx = numAttr(cEl, "s", 0) || 0;
    const baseXf = xfsList[curStyleIdx] || xfsList[0];
    const newXf = baseXf ? baseXf.cloneNode(true) : createEl(stylesDoc, NS_SS, "xf");
    newXf.setAttribute("applyAlignment", "1");
    let alignEl = child(newXf, "alignment");
    if (!alignEl) {
      alignEl = createEl(stylesDoc, NS_SS, "alignment");
      newXf.appendChild(alignEl);
    }
    if (horizontal) alignEl.setAttribute("horizontal", horizontal);
    if (vertical) alignEl.setAttribute("vertical", vertical);
    cellXfs.appendChild(newXf);
    const newIdx = xfsList.length;
    cellXfs.setAttribute("count", String(newIdx + 1));
    cEl.setAttribute("s", String(newIdx));

    this.styles = parseStyles(stylesDoc);
    this.dirtyParts.add("xl/styles.xml");
    this.dirtyParts.add(meta.path);
    return true;
  }

  insertRow(sheetIndex, atRow0) {
    const meta = this.sheets[sheetIndex];
    if (!meta || atRow0 < 0) return false;
    const doc = this.xmlDocs.get(meta.path);
    const sheetData = child(doc?.documentElement, "sheetData");
    if (!sheetData) return false;
    const targetR1 = atRow0 + 1;
    for (const rEl of children(sheetData, "row")) {
      const rn = numAttr(rEl, "r", 0);
      if (rn >= targetR1) {
        const nextRn = rn + 1;
        rEl.setAttribute("r", String(nextRn));
        for (const cEl of children(rEl, "c")) {
          const parsed = parseCellRef(attr(cEl, "r"));
          if (parsed) cEl.setAttribute("r", formatCellRef(nextRn - 1, parsed.col));
        }
      }
    }
    this.dirtyParts.add(meta.path);
    return true;
  }

  deleteRow(sheetIndex, atRow0) {
    const meta = this.sheets[sheetIndex];
    if (!meta || atRow0 < 0) return false;
    const doc = this.xmlDocs.get(meta.path);
    const sheetData = child(doc?.documentElement, "sheetData");
    if (!sheetData) return false;
    const targetR1 = atRow0 + 1;
    for (const rEl of children(sheetData, "row")) {
      const rn = numAttr(rEl, "r", 0);
      if (rn === targetR1) {
        sheetData.removeChild(rEl);
      } else if (rn > targetR1) {
        const nextRn = rn - 1;
        rEl.setAttribute("r", String(nextRn));
        for (const cEl of children(rEl, "c")) {
          const parsed = parseCellRef(attr(cEl, "r"));
          if (parsed) cEl.setAttribute("r", formatCellRef(nextRn - 1, parsed.col));
        }
      }
    }
    this.dirtyParts.add(meta.path);
    return true;
  }

  _shiftSheetCols(sheetDoc, col0, removing) {
    const colsEl = child(sheetDoc.documentElement, "cols");
    if (!colsEl) return;
    const target = col0 + 1;
    for (const colEl of [...children(colsEl, "col")]) {
      let min = numAttr(colEl, "min", 1) || 1;
      let max = numAttr(colEl, "max", min) || min;
      if (!removing) {
        if (max >= target) {
          if (min >= target) min += 1;
          max += 1;
        }
      } else if (max >= target) {
        if (min > target) {
          min -= 1;
          max -= 1;
        } else if (min === max) {
          colsEl.removeChild(colEl);
          continue;
        } else {
          max -= 1;
        }
      }
      colEl.setAttribute("min", String(min));
      colEl.setAttribute("max", String(max));
    }
    if (children(colsEl, "col").length === 0 && colsEl.parentNode) colsEl.parentNode.removeChild(colsEl);
  }

  _shiftSheetMerges(sheetDoc, col0, removing) {
    const mergeCellsEl = child(sheetDoc.documentElement, "mergeCells");
    if (!mergeCellsEl) return;
    for (const mc of [...children(mergeCellsEl, "mergeCell")]) {
      const ref = attr(mc, "ref") || "";
      const [aStr, bStr] = ref.split(":");
      const a = parseCellRef(aStr);
      const b = parseCellRef(bStr);
      if (!a || !b) continue;
      const r0 = Math.min(a.row, b.row);
      const r1 = Math.max(a.row, b.row);
      let c0 = Math.min(a.col, b.col);
      let c1 = Math.max(a.col, b.col);
      let remove = false;
      if (!removing) {
        if (c1 < col0) {
          // left of insertion target
        } else if (c0 >= col0) {
          c0 += 1;
          c1 += 1;
        } else {
          c1 += 1;
        }
      } else if (c1 < col0) {
        // left of deleted column
      } else if (c0 > col0) {
        c0 -= 1;
        c1 -= 1;
      } else if (c0 === c1) {
        remove = true;
      } else {
        c1 -= 1;
      }
      if (remove) {
        mergeCellsEl.removeChild(mc);
      } else {
        mc.setAttribute("ref", `${formatCellRef(r0, c0)}:${formatCellRef(r1, c1)}`);
      }
    }
    if (children(mergeCellsEl, "mergeCell").length === 0 && mergeCellsEl.parentNode) {
      mergeCellsEl.parentNode.removeChild(mergeCellsEl);
    }
  }

  insertColumn(sheetIndex, atCol0) {
    const meta = this.sheets[sheetIndex];
    if (!meta || atCol0 < 0) return false;
    const doc = this.xmlDocs.get(meta.path);
    const root = doc?.documentElement;
    const sheetData = child(root, "sheetData");
    if (!sheetData) return false;
    for (const rowEl of children(sheetData, "row")) {
      for (const cEl of children(rowEl, "c")) {
        const parsed = parseCellRef(attr(cEl, "r"));
        if (parsed && parsed.col >= atCol0) {
          cEl.setAttribute("r", formatCellRef(parsed.row, parsed.col + 1));
        }
      }
    }
    this._shiftSheetCols(doc, atCol0, false);
    this._shiftSheetMerges(doc, atCol0, false);
    this.dirtyParts.add(meta.path);
    return true;
  }

  deleteColumn(sheetIndex, atCol0) {
    const meta = this.sheets[sheetIndex];
    if (!meta || atCol0 < 0) return false;
    const doc = this.xmlDocs.get(meta.path);
    const root = doc?.documentElement;
    const sheetData = child(root, "sheetData");
    if (!sheetData) return false;
    for (const rowEl of children(sheetData, "row")) {
      for (const cEl of [...children(rowEl, "c")]) {
        const parsed = parseCellRef(attr(cEl, "r"));
        if (!parsed) continue;
        if (parsed.col === atCol0) rowEl.removeChild(cEl);
        else if (parsed.col > atCol0) cEl.setAttribute("r", formatCellRef(parsed.row, parsed.col - 1));
      }
    }
    this._shiftSheetCols(doc, atCol0, true);
    this._shiftSheetMerges(doc, atCol0, true);
    this.dirtyParts.add(meta.path);
    return true;
  }

  addSheet(name) {
    const wbDoc = this.xmlDocs.get("xl/workbook.xml");
    const relsDoc = this.xmlDocs.get("xl/_rels/workbook.xml.rels");
    if (!wbDoc || !relsDoc) return -1;

    let n = 1;
    while (this.xmlDocs.has(`xl/worksheets/sheet${n}.xml`) || this.zip.file(`xl/worksheets/sheet${n}.xml`)) n++;
    const newPath = `xl/worksheets/sheet${n}.xml`;
    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<worksheet xmlns="${NS_SS}"><sheetData/></worksheet>`;
    this.xmlDocs.set(newPath, this.parseXml(sheetXml));
    this.dirtyParts.add(newPath);

    let maxRId = 0;
    for (const rel of descendants(relsDoc.documentElement, "Relationship")) {
      const m = (attr(rel, "Id") || "").match(/^rId(\d+)$/);
      if (m) maxRId = Math.max(maxRId, Number(m[1]));
    }
    const newRId = `rId${maxRId + 1}`;
    const relEl = createEl(relsDoc, NS_REL, "Relationship");
    relEl.setAttribute("Id", newRId);
    relEl.setAttribute("Type", REL_TYPE_SHEET);
    relEl.setAttribute("Target", `worksheets/sheet${n}.xml`);
    relsDoc.documentElement.appendChild(relEl);
    this.dirtyParts.add("xl/_rels/workbook.xml.rels");

    let sheetsEl = child(wbDoc.documentElement, "sheets");
    if (!sheetsEl) {
      sheetsEl = createEl(wbDoc, NS_SS, "sheets");
      wbDoc.documentElement.appendChild(sheetsEl);
    }
    let maxSid = 0;
    for (const sh of children(sheetsEl, "sheet")) {
      maxSid = Math.max(maxSid, numAttr(sh, "sheetId", 0) || 0);
    }
    const shEl = createEl(wbDoc, NS_SS, "sheet");
    shEl.setAttribute("name", name || `Sheet${this.sheets.length + 1}`);
    shEl.setAttribute("sheetId", String(maxSid + 1));
    if (typeof shEl.setAttributeNS === "function") shEl.setAttributeNS(NS_R, "r:id", newRId);
    else shEl.setAttribute("r:id", newRId);
    sheetsEl.appendChild(shEl);
    this.dirtyParts.add("xl/workbook.xml");

    const ctDoc = this.xmlDocs.get("[Content_Types].xml");
    if (ctDoc) {
      const ov = createEl(ctDoc, NS_CT, "Override");
      ov.setAttribute("PartName", `/${newPath}`);
      ov.setAttribute("ContentType", CT_SHEET);
      ctDoc.documentElement.appendChild(ov);
      this.dirtyParts.add("[Content_Types].xml");
    }

    this._refreshSheetList();
    return this.sheets.length - 1;
  }

  renameSheet(sheetIndex, newName) {
    const clean = String(newName || "").trim();
    if (!clean) return false;
    const wbDoc = this.xmlDocs.get("xl/workbook.xml");
    const sheetsEl = child(wbDoc?.documentElement, "sheets");
    const shEl = sheetsEl ? children(sheetsEl, "sheet")[sheetIndex] : null;
    if (!shEl) return false;
    shEl.setAttribute("name", clean);
    this.dirtyParts.add("xl/workbook.xml");
    this._refreshSheetList();
    return true;
  }

  deleteSheet(sheetIndex) {
    if (this.sheets.length <= 1 || sheetIndex < 0 || sheetIndex >= this.sheets.length) return false;
    const wbDoc = this.xmlDocs.get("xl/workbook.xml");
    const sheetsEl = child(wbDoc?.documentElement, "sheets");
    const shEl = sheetsEl ? children(sheetsEl, "sheet")[sheetIndex] : null;
    if (!shEl) return false;
    sheetsEl.removeChild(shEl);
    this.dirtyParts.add("xl/workbook.xml");
    this._refreshSheetList();
    return true;
  }

  search(query) {
    const q = String(query || "").trim().toLowerCase();
    if (!q) return [];
    const results = [];
    for (let s = 0; s < this.sheets.length; s++) {
      const data = this.getSheetData(s);
      if (!data) continue;
      for (const cell of data.cells.values()) {
        if (cell.display.toLowerCase().includes(q) || cell.raw.toLowerCase().includes(q)) {
          results.push({ sheetIndex: s, row: cell.row, col: cell.col, ref: cell.ref, snippet: cell.display });
        }
      }
    }
    return results;
  }

  replaceMatch(match, query, replacement, all = true) {
    if (!match || !String(query || "").trim()) return 0;
    const data = this.getSheetData(match.sheetIndex);
    const cell = data?.cells.get(`${match.row},${match.col}`);
    if (!cell) return 0;
    const result = replaceLiteral(cell.raw, query, replacement, { all });
    if (result.count <= 0) return 0;
    return this.setCellValue(match.sheetIndex, match.row, match.col, result.text) ? result.count : 0;
  }

  replaceAll(query, replacement) {
    if (!String(query || "").trim()) return 0;
    let total = 0;
    for (const match of this.search(query)) {
      total += this.replaceMatch(match, query, replacement, true);
    }
    return total;
  }

  async exportBytes() {
    for (const path of this.dirtyParts) {
      const doc = this.xmlDocs.get(path);
      if (doc) {
        this.zip.file(path, this.serializeXml(doc), { compression: "DEFLATE" });
      }
    }
    const u8 = await this.zip.generateAsync({ type: "uint8array" });
    return u8.buffer.slice(u8.byteOffset, u8.byteOffset + u8.byteLength);
  }
}
