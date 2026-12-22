/**
 * Pure OOXML Word (.docx / .docm) parser and lossless XML patcher.
 * Preserves untouched ZIP entries (styles, themes, headers, footers, media, footnotes)
 * and only re-serializes mutated `word/document.xml`.
 */

import { ZipArchive } from "../zip.mjs";
import { t as translate } from "../i18n.mjs";
import { replaceLiteral } from "../replace-utils.mjs";
import { cssToOoxmlHex } from "./colors.mjs";
import {
  NS_A,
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
  findFirst,
  localName,
  mediaMimeType,
  numAttr,
  parseRelsDoc,
  removeChildren,
} from "./xml-util.mjs";

export const NS_W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const NS_WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const NS_PIC = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image";
const REL_TYPE_HEADER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header";
const REL_TYPE_FOOTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
const REL_TYPE_COMMENTS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
const CT_HEADER = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml";
const CT_FOOTER = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";
const CT_COMMENTS = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
const BORDER_SIDES = ["top", "left", "bottom", "right", "insideH", "insideV"];
const NS_XML = "http://www.w3.org/XML/1998/namespace";

const IMAGE_TYPE_MAP = {
  "image/png": { ext: "png", contentType: "image/png" },
  "image/jpeg": { ext: "jpeg", contentType: "image/jpeg" },
  "image/jpg": { ext: "jpeg", contentType: "image/jpeg" },
  "image/gif": { ext: "gif", contentType: "image/gif" },
  "image/webp": { ext: "webp", contentType: "image/webp" },
  "image/svg+xml": { ext: "svg", contentType: "image/svg+xml" },
  "image/bmp": { ext: "bmp", contentType: "image/bmp" },
};

export const DOCX_PAPER_SIZES = {
  A4: { w: 11906, h: 16838 },
  Letter: { w: 12240, h: 15840 },
  Legal: { w: 12240, h: 20160 },
  A5: { w: 8391, h: 11906 },
};

const SECT_ORDER = [
  "headerReference", "footerReference", "footnotePr", "endnotePr", "type", "pgSz",
  "pgMar", "paperSrc", "pgBorders", "lnNumType", "pgNumType", "cols", "formProt",
  "vAlign", "noEndnote", "titlePg", "textDirection", "bidi", "rtlGutter", "docGrid",
  "printerSettings", "sectPrChange",
];

const TCPR_ORDER = [
  "cnfStyle", "tcW", "gridSpan", "hMerge", "vMerge", "tcBorders", "shd", "noWrap",
  "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark",
];

function ensureOrderedWChild(doc, parent, tag, order) {
  const existing = child(parent, tag);
  if (existing) return existing;
  const el = createEl(doc, NS_W, `w:${tag}`);
  const target = order.indexOf(tag);
  for (const ch of children(parent)) {
    const idx = order.indexOf(localName(ch));
    if (idx > target) {
      parent.insertBefore(el, ch);
      return el;
    }
  }
  parent.appendChild(el);
  return el;
}

function setXmlnsAttr(el, prefix, ns) {
  const name = `xmlns:${prefix}`;
  try {
    if (typeof el.setAttributeNS === "function") {
      el.setAttributeNS("http://www.w3.org/2000/xmlns/", name, ns);
    } else {
      el.setAttribute(name, ns);
    }
  } catch {
    el.setAttribute(name, ns);
  }
}

const HIGHLIGHT_COLORS = Object.freeze({
  yellow: "#fef08a",
  green: "#bbf7d0",
  cyan: "#a5f3fc",
  magenta: "#f5d0fe",
  blue: "#bfdbfe",
  red: "#fecaca",
  darkBlue: "#1e3a8a",
  darkCyan: "#155e75",
  darkGreen: "#166534",
  darkMagenta: "#701a75",
  darkRed: "#991b1b",
  darkYellow: "#ca8a04",
  darkGray: "#6b7280",
  lightGray: "#e5e7eb",
  black: "#111827",
});
const HIGHLIGHT_NAMES = Object.fromEntries(
  Object.entries(HIGHLIGHT_COLORS).map(([name, hex]) => [hex.toLowerCase(), name]),
);

function wAttr(el, name) {
  return attr(el, `w:${name}`) ?? attr(el, name);
}

function wToggle(parentEl, childName) {
  const el = child(parentEl, childName);
  if (!el) return null;
  const val = wAttr(el, "val");
  if (val === "0" || val === "false" || val === "none") return false;
  return true;
}

function parseColorHex(raw) {
  if (!raw || raw === "auto") return null;
  const clean = String(raw).replace(/^#/, "").trim();
  return /^[0-9a-fA-F]{6}$/.test(clean) ? `#${clean}` : null;
}

function parseRunStyle(rPr) {
  if (!rPr) return {};
  const szEl = child(rPr, "sz");
  const szRaw = szEl ? Number(wAttr(szEl, "val")) : NaN;
  const colorEl = child(rPr, "color");
  const hlEl = child(rPr, "highlight");
  const rFonts = child(rPr, "rFonts");
  const fontFamily = rFonts
    ? (wAttr(rFonts, "eastAsia") || wAttr(rFonts, "ascii") || wAttr(rFonts, "hAnsi") || null)
    : null;
  return {
    fontSizePt: Number.isFinite(szRaw) && szRaw > 0 ? szRaw / 2 : null,
    bold: wToggle(rPr, "b"),
    italic: wToggle(rPr, "i"),
    underline: wToggle(rPr, "u"),
    strike: wToggle(rPr, "strike"),
    color: colorEl ? parseColorHex(wAttr(colorEl, "val")) : null,
    highlight: hlEl ? (HIGHLIGHT_COLORS[wAttr(hlEl, "val")] || null) : null,
    fontFamily,
  };
}

function detectHeadingLevel(styleId, styleName, outlineLvl) {
  if (Number.isFinite(outlineLvl) && outlineLvl >= 0 && outlineLvl <= 5) {
    return outlineLvl + 1;
  }
  const combined = `${styleId || ""} ${styleName || ""}`.toLowerCase();
  const m = combined.match(/(?:heading|标题)\s*(\d)/);
  if (m) return Math.min(6, Math.max(1, Number(m[1])));
  if (combined.includes("title") || combined.includes("标题")) return 1;
  return 0;
}

function parseStylesDoc(stylesDoc) {
  const rawMap = new Map();
  const headingStyleIds = {};
  if (!stylesDoc) return { styles: rawMap, headingStyleIds };

  for (const st of children(stylesDoc.documentElement, "style")) {
    const id = wAttr(st, "styleId");
    if (!id) continue;
    const nameEl = child(st, "name");
    const name = nameEl ? wAttr(nameEl, "val") || "" : "";
    const basedOnEl = child(st, "basedOn");
    const basedOn = basedOnEl ? wAttr(basedOnEl, "val") || null : null;
    const pPr = child(st, "pPr");
    const rPr = child(st, "rPr");
    const jcEl = pPr ? child(pPr, "jc") : null;
    const outEl = pPr ? child(pPr, "outlineLvl") : null;
    const outlineLvl = outEl ? Number(wAttr(outEl, "val")) : NaN;
    const headingLevel = detectHeadingLevel(id, name, outlineLvl);
    if (headingLevel >= 1 && headingLevel <= 3 && !headingStyleIds[headingLevel]) {
      headingStyleIds[headingLevel] = id;
    }
    rawMap.set(id, {
      id,
      name,
      basedOn,
      headingLevel,
      align: jcEl ? wAttr(jcEl, "val") : null,
      run: parseRunStyle(rPr),
    });
  }

  // Resolve `basedOn` chain
  const resolved = new Map();
  const resolveOne = (id, depth = 0) => {
    if (!id || !rawMap.has(id) || depth > 8) return null;
    if (resolved.has(id)) return resolved.get(id);
    const cur = rawMap.get(id);
    const parent = cur.basedOn ? resolveOne(cur.basedOn, depth + 1) : null;
    const merged = {
      id: cur.id,
      name: cur.name,
      headingLevel: cur.headingLevel || parent?.headingLevel || 0,
      align: cur.align || parent?.align || null,
      run: {
        fontSizePt: cur.run.fontSizePt ?? parent?.run.fontSizePt ?? null,
        bold: cur.run.bold ?? parent?.run.bold ?? null,
        italic: cur.run.italic ?? parent?.run.italic ?? null,
        underline: cur.run.underline ?? parent?.run.underline ?? null,
        strike: cur.run.strike ?? parent?.run.strike ?? null,
        color: cur.run.color ?? parent?.run.color ?? null,
        highlight: cur.run.highlight ?? parent?.run.highlight ?? null,
        fontFamily: cur.run.fontFamily ?? parent?.run.fontFamily ?? null,
      },
    };
    resolved.set(id, merged);
    return merged;
  };
  for (const id of rawMap.keys()) resolveOne(id);
  return { styles: resolved, headingStyleIds };
}

function parseParagraph(pEl, blockIndex, styles, rels) {
  const pPr = child(pEl, "pPr");
  const pStyleEl = pPr ? child(pPr, "pStyle") : null;
  const styleId = pStyleEl ? wAttr(pStyleEl, "val") || "" : "";
  const styleDef = styles.get(styleId) || null;
  const jcEl = pPr ? child(pPr, "jc") : null;
  const align = (jcEl && wAttr(jcEl, "val")) || styleDef?.align || "left";
  const numPr = pPr ? child(pPr, "numPr") : null;
  const ilvlEl = numPr ? child(numPr, "ilvl") : null;
  const listLevel = numPr ? (Number(wAttr(ilvlEl, "val")) || 0) : -1;
  const indEl = pPr ? child(pPr, "ind") : null;
  const indentLeftPx = indEl ? Math.round(((Number(wAttr(indEl, "left")) || 0) / 20) * (96 / 72)) : 0;
  const spcEl = pPr ? child(pPr, "spacing") : null;
  const rawLine = spcEl ? Number(wAttr(spcEl, "line")) : NaN;
  const lineRule = spcEl ? (wAttr(spcEl, "lineRule") || "auto") : "auto";
  const lineHeight = Number.isFinite(rawLine) && rawLine > 0 && lineRule === "auto" ? rawLine / 240 : null;

  const headingLevel = styleDef?.headingLevel || 0;
  const defaultSize = headingLevel === 1 ? 20 : headingLevel === 2 ? 16 : headingLevel === 3 ? 13.5 : 11;

  const runs = [];
  const images = [];
  let hasPageBreak = false;

  const visitRunContainer = (container) => {
    for (const ch of children(container)) {
      const tag = localName(ch);
      if (tag === "hyperlink" || tag === "ins" || tag === "sdt") {
        const inner = tag === "sdt" ? child(ch, "sdtContent") : ch;
        if (inner) visitRunContainer(inner);
        continue;
      }
      if (tag !== "r") continue;
      const rStyle = parseRunStyle(child(ch, "rPr"));
      let text = "";
      for (const sub of children(ch)) {
        const st = localName(sub);
        if (st === "t") text += sub.textContent || "";
        else if (st === "tab") text += "\t";
        else if (st === "br" && wAttr(sub, "type") === "page") {
          hasPageBreak = true;
        } else if (st === "br" || st === "cr") text += "\n";
        else if (st === "drawing" || st === "pict") {
          for (const blip of descendants(sub, "blip")) {
            const rId = attr(blip, "r:embed") || attr(blip, "embed");
            const rel = rId ? rels.get(rId) : null;
            if (rel?.resolvedTarget) {
              const extent = findFirst(sub, "extent");
              const wPx = extent ? Math.round((numAttr(extent, "cx", 0) || 0) / 9525) : 0;
              images.push({ mediaPath: rel.resolvedTarget, widthPx: wPx });
            }
          }
        }
      }
      if (text.length > 0) {
        runs.push({
          text,
          fontSizePt: rStyle.fontSizePt ?? styleDef?.run.fontSizePt ?? defaultSize,
          bold: rStyle.bold ?? styleDef?.run.bold ?? (headingLevel > 0),
          italic: rStyle.italic ?? styleDef?.run.italic ?? false,
          underline: rStyle.underline ?? styleDef?.run.underline ?? false,
          strike: rStyle.strike ?? styleDef?.run.strike ?? false,
          color: rStyle.color ?? styleDef?.run.color ?? "#1c1c1e",
          highlight: rStyle.highlight ?? null,
          fontFamily: rStyle.fontFamily ?? styleDef?.run.fontFamily ?? null,
        });
      }
    }
  };
  visitRunContainer(pEl);

  const plainText = runs.map((r) => r.text).join("");
  const commentIds = [
    ...new Set(
      ["commentReference", "commentRangeStart", "commentRangeEnd"]
        .flatMap((tag) => descendants(pEl, tag))
        .map((el) => wAttr(el, "id"))
        .filter((id) => id !== null && id !== undefined && id !== ""),
    ),
  ];
  return {
    kind: "paragraph",
    blockIndex,
    styleId,
    headingLevel,
    align,
    listLevel,
    indentLeftPx,
    lineHeight,
    pageBreak: hasPageBreak,
    commentIds,
    runs,
    images,
    plainText,
  };
}

function parseBordersElement(bordersEl) {
  if (!bordersEl) return null;
  const out = {};
  for (const side of BORDER_SIDES) {
    const el = child(bordersEl, side);
    if (!el) continue;
    const val = (wAttr(el, "val") || "").toLowerCase();
    out[side] = {
      val: val || "single",
      size: Number.isFinite(Number(wAttr(el, "sz"))) ? Number(wAttr(el, "sz")) : null,
      color: parseColorHex(wAttr(el, "color")),
    };
  }
  return Object.keys(out).length ? out : null;
}

function parseWordTable(tblEl, blockIndex, styles, rels) {
  const tblPr = child(tblEl, "tblPr");
  const borders = parseBordersElement(tblPr ? child(tblPr, "tblBorders") : null);
  const tblGrid = child(tblEl, "tblGrid");
  const colWidthsPx = tblGrid
    ? children(tblGrid, "gridCol").map((gc) => {
        const twips = Number(wAttr(gc, "w"));
        return Number.isFinite(twips) && twips > 0 ? Math.round(twips / 15) : 0;
      })
    : [];
  const rows = [];
  for (const trEl of children(tblEl, "tr")) {
    const trPr = child(trEl, "trPr");
    const trH = trPr ? child(trPr, "trHeight") : null;
    const hTwips = trH ? Number(wAttr(trH, "val")) : NaN;
    const heightPx = Number.isFinite(hTwips) && hTwips > 0 ? Math.round(hTwips / 15) : 0;
    const cells = [];
    for (const tcEl of children(trEl, "tc")) {
      const tcPr = child(tcEl, "tcPr");
      const gridSpanEl = tcPr ? child(tcPr, "gridSpan") : null;
      const gridSpan = gridSpanEl ? (Number(wAttr(gridSpanEl, "val")) || 1) : 1;
      const vMergeEl = tcPr ? child(tcPr, "vMerge") : null;
      const vMergeVal = vMergeEl ? wAttr(vMergeEl, "val") : null;
      const vMergeContinue = Boolean(vMergeEl && vMergeVal !== "restart");
      const vMergeRestart = Boolean(vMergeEl && vMergeVal === "restart");
      const shdEl = tcPr ? child(tcPr, "shd") : null;
      const fill = shdEl ? parseColorHex(wAttr(shdEl, "fill")) : null;
      const vAlignEl = tcPr ? child(tcPr, "vAlign") : null;
      const valign = vAlignEl ? (wAttr(vAlignEl, "val") || "top") : "top";
      const cellBorders = parseBordersElement(tcPr ? child(tcPr, "tcBorders") : null);

      const paragraphs = children(tcEl, "p").map((p, i) => parseParagraph(p, i, styles, rels));
      const plainText = paragraphs.map((p) => p.plainText).join("\n");
      const commentIds = [...new Set(paragraphs.flatMap((p) => p.commentIds || []))];
      cells.push({
        gridSpan,
        vMergeContinue,
        vMergeRestart,
        rowSpan: 1,
        gridCol: 0,
        fill,
        valign,
        align: paragraphs[0]?.align || "left",
        lineHeight: paragraphs[0]?.lineHeight || null,
        borders: cellBorders,
        commentIds,
        paragraphs,
        plainText,
      });
    }
    let gridCursor = 0;
    for (const cell of cells) {
      cell.gridCol = gridCursor;
      gridCursor += cell.gridSpan;
    }
    rows.push({ heightPx, cells });
  }
  for (let r = 0; r < rows.length; r++) {
    for (const cell of rows[r].cells) {
      if (cell.vMergeContinue) {
        cell.rowSpan = 0;
        continue;
      }
      cell.rowSpan = 1;
      if (!cell.vMergeRestart) continue;
      for (let rr = r + 1; rr < rows.length; rr++) {
        const next = rows[rr].cells.find(
          (candidate) => candidate.gridCol === cell.gridCol && candidate.vMergeContinue,
        );
        if (!next) break;
        cell.rowSpan += 1;
      }
    }
  }
  return {
    kind: "table",
    blockIndex,
    colWidthsPx,
    borders,
    rows,
  };
}

function applyTextToWordParagraph(doc, pEl, newText) {
  const pPr = child(pEl, "pPr");
  const firstR = child(pEl, "r");
  const templateRPr = firstR ? child(firstR, "rPr") : null;
  const preserved = [];
  const commentStarts = [];
  const commentEnds = [];

  for (const ch of [...children(pEl)]) {
    if (localName(ch) === "pPr") continue;
    const tag = localName(ch);
    if (tag === "commentRangeStart") {
      commentStarts.push(ch.cloneNode(true));
    } else if (
      tag === "commentRangeEnd" ||
      descendants(ch, "commentReference").length > 0
    ) {
      commentEnds.push(ch.cloneNode(true));
    } else if (descendants(ch, "drawing").length > 0 || descendants(ch, "pict").length > 0) {
      preserved.push(ch.cloneNode(true));
    }
    pEl.removeChild(ch);
  }

  for (const start of commentStarts) {
    if (start.parentNode) start.parentNode.removeChild(start);
    pEl.appendChild(start);
  }

  const lines = String(newText ?? "").replace(/\r\n/g, "\n").split("\n");
  lines.forEach((line, idx) => {
    const r = createEl(doc, NS_W, "w:r");
    if (templateRPr) r.appendChild(templateRPr.cloneNode(true));
    if (idx > 0) r.appendChild(createEl(doc, NS_W, "w:br"));
    const t = createEl(doc, NS_W, "w:t");
    if (/^\s|\s$/.test(line)) t.setAttribute("xml:space", "preserve");
    t.textContent = line;
    r.appendChild(t);
    pEl.appendChild(r);
  });

  for (const end of commentEnds) pEl.appendChild(end);
  for (const run of preserved) pEl.appendChild(run);

  if (pPr && pEl.firstChild !== pPr) {
    pEl.insertBefore(pPr, pEl.firstChild);
  }
}

function getRowCellsWithGrid(tr) {
  let gridStart = 0;
  return children(tr, "tc").map((tc, cellIndex) => {
    const tcPr = child(tc, "tcPr");
    const gridSpanEl = tcPr ? child(tcPr, "gridSpan") : null;
    const gridSpan = gridSpanEl ? Math.max(1, Number(wAttr(gridSpanEl, "val")) || 1) : 1;
    const vMerge = tcPr ? child(tcPr, "vMerge") : null;
    const vMergeVal = vMerge ? wAttr(vMerge, "val") : null;
    const info = {
      tc,
      tcPr,
      cellIndex,
      gridStart,
      gridSpan,
      vMerge,
      vMergeContinue: Boolean(vMerge && vMergeVal !== "restart"),
      vMergeRestart: Boolean(vMerge && vMergeVal === "restart"),
    };
    gridStart += gridSpan;
    return info;
  });
}

function ensureTcPr(tc, doc) {
  let tcPr = child(tc, "tcPr");
  if (!tcPr) {
    tcPr = createEl(doc, NS_W, "w:tcPr");
    tc.insertBefore(tcPr, tc.firstChild);
  }
  return tcPr;
}

function setVmerge(doc, tc, mode) {
  const tcPr = ensureTcPr(tc, doc);
  removeChildren(tcPr, ["vMerge"]);
  if (!mode) return;
  const vm = ensureOrderedWChild(doc, tcPr, "vMerge", TCPR_ORDER);
  if (mode === "restart") vm.setAttribute("w:val", "restart");
}

function makeEmptyCellLike(doc, templateTc) {
  const clone = templateTc.cloneNode(true);
  const tcPr = child(clone, "tcPr");
  if (tcPr) removeChildren(tcPr, ["gridSpan", "vMerge"]);
  const ps = children(clone, "p");
  const templateP = ps[0] || null;
  for (const p of ps) clone.removeChild(p);
  const p = templateP ? templateP.cloneNode(true) : createEl(doc, NS_W, "w:p");
  applyTextToWordParagraph(doc, p, "");
  clone.appendChild(p);
  return clone;
}

export class DocxDocument {
  constructor(zip, xmlCodec) {
    this.zip = zip;
    this.parseXml = xmlCodec.parseXml;
    this.serializeXml = xmlCodec.serializeXml;
    this.xmlDocs = new Map();
    this.dirtyParts = new Set();
    this.mediaBlobUrls = new Map();
    this.styles = new Map();
    this.headingStyleIds = {};
    this.rels = new Map();
  }

  static async load(bytes, options = {}) {
    const zip = await ZipArchive.loadAsync(bytes);
    const xmlCodec = {
      parseXml: options.parseXml || defaultParseXml,
      serializeXml: options.serializeXml || defaultSerializeXml,
    };
    const instance = new DocxDocument(zip, xmlCodec);
    await instance._loadParts();
    return instance;
  }

  async _loadParts() {
    for (const path of ["word/document.xml", "word/_rels/document.xml.rels", "word/styles.xml", "[Content_Types].xml"]) {
      const f = this.zip.file(path);
      if (f) {
        const text = await f.async("string");
        this.xmlDocs.set(path, this.parseXml(text));
      }
    }
    if (!this.xmlDocs.has("word/document.xml")) {
      throw new Error("Missing word/document.xml — not a valid DOCX file.");
    }
    const { styles, headingStyleIds } = parseStylesDoc(this.xmlDocs.get("word/styles.xml"));
    this.styles = styles;
    this.headingStyleIds = headingStyleIds;
    this.rels = parseRelsDoc(this.xmlDocs.get("word/_rels/document.xml.rels"), "word/document.xml");
    const extraParts = [];
    this.zip.forEach((name) => {
      if (name === "word/comments.xml" || /^word\/(?:header|footer)\d*\.xml$/i.test(name)) {
        extraParts.push(name);
      }
    });
    for (const path of extraParts) {
      if (this.xmlDocs.has(path)) continue;
      const file = this.zip.file(path);
      if (!file) continue;
      this.xmlDocs.set(path, this.parseXml(await file.async("string")));
    }
  }

  _getBody() {
    const doc = this.xmlDocs.get("word/document.xml");
    return doc ? child(doc.documentElement, "body") : null;
  }

  _getBlockNodes() {
    const body = this._getBody();
    if (!body) return [];
    return children(body).filter((ch) => {
      const t = localName(ch);
      return t === "p" || t === "tbl";
    });
  }

  getBlocks() {
    const nodes = this._getBlockNodes();
    return nodes.map((node, idx) => {
      if (localName(node) === "tbl") {
        return parseWordTable(node, idx, this.styles, this.rels);
      }
      return parseParagraph(node, idx, this.styles, this.rels);
    });
  }

  getOutline() {
    return this.getBlocks()
      .filter((b) => b.kind === "paragraph" && b.headingLevel > 0 && b.plainText.trim())
      .map((b) => ({
        blockIndex: b.blockIndex,
        level: b.headingLevel,
        text: b.plainText.trim(),
      }));
  }

  async getMediaUrl(zipPath) {
    if (!zipPath) return null;
    if (this.mediaBlobUrls.has(zipPath)) return this.mediaBlobUrls.get(zipPath);
    const f = this.zip.file(zipPath);
    if (!f) return null;
    const mime = mediaMimeType(zipPath);
    if (typeof URL !== "undefined" && typeof URL.createObjectURL === "function" && typeof Blob === "function") {
      const u8 = await f.async("uint8array");
      const url = URL.createObjectURL(new Blob([u8], { type: mime }));
      this.mediaBlobUrls.set(zipPath, url);
      return url;
    }
    const b64 = await f.async("base64");
    const url = `data:${mime};base64,${b64}`;
    this.mediaBlobUrls.set(zipPath, url);
    return url;
  }

  dispose() {
    if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
      for (const url of this.mediaBlobUrls.values()) {
        if (url.startsWith("blob:")) URL.revokeObjectURL(url);
      }
    }
    this.mediaBlobUrls.clear();
  }

  _isManagedSnapshotPath(path) {
    return (
      path === "word/document.xml" ||
      path === "word/comments.xml" ||
      path === "word/_rels/document.xml.rels" ||
      path === "[Content_Types].xml" ||
      /^word\/(?:header|footer)\d*\.xml$/i.test(path)
    );
  }

  captureXmlSnapshot() {
    const docs = {};
    for (const [path, doc] of this.xmlDocs) {
      if (this._isManagedSnapshotPath(path)) docs[path] = this.serializeXml(doc);
    }
    return JSON.stringify({ __docxSnapshot: 1, docs });
  }

  restoreXmlSnapshot(snapshotText) {
    if (!snapshotText) return;
    let snapshot = null;
    try {
      snapshot = JSON.parse(snapshotText);
    } catch {
      snapshot = null;
    }
    if (snapshot && snapshot.__docxSnapshot === 1 && snapshot.docs) {
      for (const path of [...this.xmlDocs.keys()]) {
        if (this._isManagedSnapshotPath(path) && !Object.prototype.hasOwnProperty.call(snapshot.docs, path)) {
          this.xmlDocs.delete(path);
        }
      }
      for (const [path, xml] of Object.entries(snapshot.docs)) {
        this.xmlDocs.set(path, this.parseXml(xml));
        this.dirtyParts.add(path);
      }
      this.rels = parseRelsDoc(
        this.xmlDocs.get("word/_rels/document.xml.rels"),
        "word/document.xml",
      );
      return;
    }
    if (snapshotText.trim().startsWith("<")) {
      this.xmlDocs.set("word/document.xml", this.parseXml(snapshotText));
      this.dirtyParts.add("word/document.xml");
    }
  }

  updateParagraphText(blockIndex, newText) {
    const doc = this.xmlDocs.get("word/document.xml");
    const node = this._getBlockNodes()[blockIndex];
    if (!doc || !node || localName(node) !== "p") return false;
    applyTextToWordParagraph(doc, node, newText);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  _replaceInParagraphNode(pEl, query, replacement, all = true) {
    const doc = this.xmlDocs.get("word/document.xml");
    if (!doc || !pEl || localName(pEl) !== "p") return 0;
    const textNodes = [];
    const collect = (container) => {
      for (const ch of children(container)) {
        const tag = localName(ch);
        if (tag === "r") {
          for (const sub of children(ch)) {
            if (localName(sub) === "t") textNodes.push(sub);
          }
        } else if (tag === "hyperlink" || tag === "ins" || tag === "sdt") {
          const inner = tag === "sdt" ? child(ch, "sdtContent") : ch;
          if (inner) collect(inner);
        }
      }
    };
    collect(pEl);
    if (!textNodes.length) return 0;
    const plain = textNodes.map((node) => node.textContent || "").join("");
    const result = replaceLiteral(plain, query, replacement, { all });
    if (result.count <= 0) return 0;
    textNodes[0].textContent = result.text;
    if (/^\s|\s$/.test(result.text)) textNodes[0].setAttribute("xml:space", "preserve");
    for (let index = 1; index < textNodes.length; index++) textNodes[index].textContent = "";
    this.dirtyParts.add("word/document.xml");
    return result.count;
  }

  replaceParagraphText(blockIndex, query, replacement, all = true) {
    const node = this._getBlockNodes()[blockIndex];
    if (!node || localName(node) !== "p") return 0;
    return this._replaceInParagraphNode(node, query, replacement, all);
  }

  replaceTableCellText(blockIndex, rowIndex, colIndex, query, replacement, all = true) {
    const tbl = this._getBlockNodes()[blockIndex];
    if (!tbl || localName(tbl) !== "tbl") return 0;
    const tr = children(tbl, "tr")[rowIndex];
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return 0;
    let total = 0;
    for (const p of children(tc, "p")) {
      if (!all && total > 0) break;
      total += this._replaceInParagraphNode(p, query, replacement, all);
    }
    return total;
  }

  replaceMatch(match, query, replacement, all = true) {
    if (!match || !String(query || "").trim()) return 0;
    if (match.kind === "paragraph") {
      return this.replaceParagraphText(match.blockIndex, query, replacement, all);
    }
    if (match.kind === "table") {
      return this.replaceTableCellText(
        match.blockIndex,
        match.rowIndex,
        match.colIndex,
        query,
        replacement,
        all,
      );
    }
    return 0;
  }

  replaceAll(query, replacement) {
    if (!String(query || "").trim()) return 0;
    let total = 0;
    for (const match of this.search(query)) {
      total += this.replaceMatch(match, query, replacement, true);
    }
    return total;
  }

  updateParagraphStyle(blockIndex, patch) {
    const doc = this.xmlDocs.get("word/document.xml");
    const pEl = this._getBlockNodes()[blockIndex];
    if (!doc || !pEl || localName(pEl) !== "p") return false;

    let pPr = child(pEl, "pPr");
    if (!pPr) {
      pPr = createEl(doc, NS_W, "w:pPr");
      pEl.insertBefore(pPr, pEl.firstChild);
    }

    if (typeof patch.headingLevel === "number") {
      removeChildren(pPr, ["pStyle"]);
      if (patch.headingLevel > 0) {
        const stId = this.headingStyleIds[patch.headingLevel] || `Heading${patch.headingLevel}`;
        const pStyle = createEl(doc, NS_W, "w:pStyle");
        pStyle.setAttribute("w:val", stId);
        pPr.insertBefore(pStyle, pPr.firstChild);
      }
    }

    if (patch.align) {
      removeChildren(pPr, ["jc"]);
      const jc = createEl(doc, NS_W, "w:jc");
      jc.setAttribute("w:val", patch.align);
      pPr.appendChild(jc);
    }

    if (Number.isFinite(patch.lineHeight)) {
      let spc = child(pPr, "spacing");
      if (!spc) {
        spc = createEl(doc, NS_W, "w:spacing");
        pPr.appendChild(spc);
      }
      spc.setAttribute("w:line", String(Math.round(Math.max(0.5, Math.min(4, patch.lineHeight)) * 240)));
      spc.setAttribute("w:lineRule", "auto");
    }

    if (Number.isFinite(patch.indentLeftPx)) {
      removeChildren(pPr, ["ind"]);
      const indentPx = Math.max(0, Math.min(720, patch.indentLeftPx));
      if (indentPx > 0) {
        const ind = createEl(doc, NS_W, "w:ind");
        ind.setAttribute("w:left", String(Math.round(indentPx * 15)));
        pPr.appendChild(ind);
      }
    }

    const hasRunPatch =
      typeof patch.bold === "boolean" ||
      typeof patch.italic === "boolean" ||
      typeof patch.underline === "boolean" ||
      typeof patch.strike === "boolean" ||
      typeof patch.fontFamily === "string" ||
      patch.highlight !== undefined ||
      Number.isFinite(patch.fontSizePt) ||
      Boolean(patch.color);

    if (hasRunPatch) {
      for (const r of children(pEl, "r")) {
        let rPr = child(r, "rPr");
        if (!rPr) {
          rPr = createEl(doc, NS_W, "w:rPr");
          r.insertBefore(rPr, r.firstChild);
        }
        if (typeof patch.bold === "boolean") {
          removeChildren(rPr, ["b"]);
          const b = createEl(doc, NS_W, "w:b");
          b.setAttribute("w:val", patch.bold ? "1" : "0");
          rPr.appendChild(b);
        }
        if (typeof patch.italic === "boolean") {
          removeChildren(rPr, ["i"]);
          const i = createEl(doc, NS_W, "w:i");
          i.setAttribute("w:val", patch.italic ? "1" : "0");
          rPr.appendChild(i);
        }
        if (typeof patch.underline === "boolean") {
          removeChildren(rPr, ["u"]);
          const u = createEl(doc, NS_W, "w:u");
          u.setAttribute("w:val", patch.underline ? "single" : "none");
          rPr.appendChild(u);
        }
        if (typeof patch.strike === "boolean") {
          removeChildren(rPr, ["strike"]);
          const strike = createEl(doc, NS_W, "w:strike");
          strike.setAttribute("w:val", patch.strike ? "1" : "0");
          rPr.appendChild(strike);
        }
        if (typeof patch.fontFamily === "string") {
          removeChildren(rPr, ["rFonts"]);
          const family = patch.fontFamily.trim();
          if (family) {
            const rFonts = createEl(doc, NS_W, "w:rFonts");
            rFonts.setAttribute("w:ascii", family);
            rFonts.setAttribute("w:hAnsi", family);
            rFonts.setAttribute("w:eastAsia", family);
            rFonts.setAttribute("w:cs", family);
            rPr.appendChild(rFonts);
          }
        }
        if (patch.highlight !== undefined) {
          removeChildren(rPr, ["highlight"]);
          const raw = patch.highlight == null ? "" : String(patch.highlight).trim();
          const name = HIGHLIGHT_NAMES[raw.toLowerCase()] || raw.toLowerCase();
          if (HIGHLIGHT_COLORS[name]) {
            const hl = createEl(doc, NS_W, "w:highlight");
            hl.setAttribute("w:val", name);
            rPr.appendChild(hl);
          }
        }
        if (Number.isFinite(patch.fontSizePt)) {
          removeChildren(rPr, ["sz", "szCs"]);
          const halfPts = String(Math.round(Math.max(6, patch.fontSizePt) * 2));
          const sz = createEl(doc, NS_W, "w:sz");
          sz.setAttribute("w:val", halfPts);
          const szCs = createEl(doc, NS_W, "w:szCs");
          szCs.setAttribute("w:val", halfPts);
          rPr.appendChild(sz);
          rPr.appendChild(szCs);
        }
        if (patch.color) {
          const hex = cssToOoxmlHex(patch.color);
          if (hex) {
            removeChildren(rPr, ["color"]);
            const c = createEl(doc, NS_W, "w:color");
            c.setAttribute("w:val", hex);
            rPr.appendChild(c);
          }
        }
      }
    }

    this.dirtyParts.add("word/document.xml");
    return true;
  }

  insertParagraph(afterBlockIndex, { text = "", headingLevel = 0 } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;

    const p = createEl(doc, NS_W, "w:p");
    if (headingLevel > 0) {
      const pPr = createEl(doc, NS_W, "w:pPr");
      const pStyle = createEl(doc, NS_W, "w:pStyle");
      pStyle.setAttribute("w:val", this.headingStyleIds[headingLevel] || `Heading${headingLevel}`);
      pPr.appendChild(pStyle);
      p.appendChild(pPr);
    }
    const r = createEl(doc, NS_W, "w:r");
    const t = createEl(doc, NS_W, "w:t");
    if (/^\s|\s$/.test(text)) t.setAttribute("xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    p.appendChild(r);

    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) {
      body.insertBefore(p, refNode.nextSibling);
    } else if (sectPr) {
      body.insertBefore(p, sectPr);
    } else {
      body.appendChild(p);
    }
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(p);
  }

  insertPageBreak(afterBlockIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;
    const p = createEl(doc, NS_W, "w:p");
    const r = createEl(doc, NS_W, "w:r");
    const br = createEl(doc, NS_W, "w:br");
    br.setAttribute("w:type", "page");
    r.appendChild(br);
    p.appendChild(r);
    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) {
      body.insertBefore(p, refNode.nextSibling);
    } else if (sectPr) {
      body.insertBefore(p, sectPr);
    } else {
      body.appendChild(p);
    }
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(p);
  }

  deleteBlock(blockIndex) {
    const blocks = this._getBlockNodes();
    if (blocks.length <= 1) return false;
    const node = blocks[blockIndex];
    if (!node || !node.parentNode) return false;
    node.parentNode.removeChild(node);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  insertTable(afterBlockIndex, { rows = 3, cols = 3 } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;

    const tbl = createEl(doc, NS_W, "w:tbl");
    const tblPr = createEl(doc, NS_W, "w:tblPr");
    const borders = createEl(doc, NS_W, "w:tblBorders");
    for (const side of ["w:top", "w:left", "w:bottom", "w:right", "w:insideH", "w:insideV"]) {
      const b = createEl(doc, NS_W, side);
      b.setAttribute("w:val", "single");
      b.setAttribute("w:sz", "4");
      b.setAttribute("w:color", "CBD5E1");
      borders.appendChild(b);
    }
    tblPr.appendChild(borders);
    tbl.appendChild(tblPr);

    const rCount = Math.max(1, Math.min(20, rows));
    const cCount = Math.max(1, Math.min(10, cols));
    for (let r = 0; r < rCount; r++) {
      const tr = createEl(doc, NS_W, "w:tr");
      for (let c = 0; c < cCount; c++) {
        const tc = createEl(doc, NS_W, "w:tc");
        if (r === 0) {
          const tcPr = createEl(doc, NS_W, "w:tcPr");
          const shd = createEl(doc, NS_W, "w:shd");
          shd.setAttribute("w:val", "clear");
          shd.setAttribute("w:fill", "F1F5F9");
          tcPr.appendChild(shd);
          tc.appendChild(tcPr);
        }
        const p = createEl(doc, NS_W, "w:p");
        const run = createEl(doc, NS_W, "w:r");
        if (r === 0) {
          const rPr = createEl(doc, NS_W, "w:rPr");
          rPr.appendChild(createEl(doc, NS_W, "w:b"));
          run.appendChild(rPr);
        }
        const t = createEl(doc, NS_W, "w:t");
        t.textContent = r === 0 ? translate(`项目 ${c + 1}`, `Item ${c + 1}`) : "";
        run.appendChild(t);
        p.appendChild(run);
        tc.appendChild(p);
        tr.appendChild(tc);
      }
      tbl.appendChild(tr);
    }

    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) {
      body.insertBefore(tbl, refNode.nextSibling);
    } else if (sectPr) {
      body.insertBefore(tbl, sectPr);
    } else {
      body.appendChild(tbl);
    }
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(tbl);
  }

  updateTableCellText(blockIndex, rowIndex, colIndex, newText) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const tr = children(tbl, "tr")[rowIndex];
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return false;

    const existingPs = children(tc, "p");
    const lines = String(newText ?? "").replace(/\r\n/g, "\n").split("\n");
    const templateP = existingPs[0] || null;
    for (const oldP of existingPs) tc.removeChild(oldP);
    lines.forEach((line, idx) => {
      const p = existingPs[idx] ? existingPs[idx].cloneNode(true) : (templateP ? templateP.cloneNode(true) : createEl(doc, NS_W, "w:p"));
      applyTextToWordParagraph(doc, p, line);
      tc.appendChild(p);
    });
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  addTableRow(blockIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    const last = rows[rows.length - 1];
    if (!last) return false;
    const clone = last.cloneNode(true);
    for (const tc of children(clone, "tc")) {
      const ps = children(tc, "p");
      ps.forEach((p, idx) => {
        if (idx === 0) applyTextToWordParagraph(doc, p, "");
        else tc.removeChild(p);
      });
    }
    tbl.appendChild(clone);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  deleteTableRow(blockIndex) {
    const tbl = this._getBlockNodes()[blockIndex];
    if (!tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    if (rows.length <= 1) return false;
    tbl.removeChild(rows[rows.length - 1]);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  addTableCol(blockIndex, afterColIndex = -1) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    if (!rows.length) return false;
    const firstCells = children(rows[0], "tc");
    if (!firstCells.length) return false;
    const insertAt =
      afterColIndex >= 0 ? Math.min(firstCells.length, afterColIndex + 1) : firstCells.length;

    for (const tr of rows) {
      const cells = children(tr, "tc");
      if (!cells.length) continue;
      const template = cells[Math.min(insertAt - 1, cells.length - 1)] || cells[cells.length - 1];
      const clone = template.cloneNode(true);
      for (const p of children(clone, "p")) applyTextToWordParagraph(doc, p, "");
      const ref = cells[insertAt] || null;
      if (ref) tr.insertBefore(clone, ref);
      else tr.appendChild(clone);
    }

    const tblGrid = child(tbl, "tblGrid");
    if (tblGrid) {
      const gridCols = children(tblGrid, "gridCol");
      const template = gridCols[Math.min(insertAt - 1, gridCols.length - 1)] || null;
      const gridCol = template ? template.cloneNode(true) : createEl(doc, NS_W, "gridCol");
      if (!template) gridCol.setAttribute("w:w", "2000");
      const ref = gridCols[insertAt] || null;
      if (ref) tblGrid.insertBefore(gridCol, ref);
      else tblGrid.appendChild(gridCol);
    }

    this.dirtyParts.add("word/document.xml");
    return true;
  }

  deleteTableCol(blockIndex, colIndex = -1) {
    const tbl = this._getBlockNodes()[blockIndex];
    if (!tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    if (!rows.length) return false;
    const firstCells = children(rows[0], "tc");
    if (firstCells.length <= 1) return false;
    const target = colIndex >= 0 && colIndex < firstCells.length ? colIndex : firstCells.length - 1;
    for (const tr of rows) {
      const cells = children(tr, "tc");
      if (cells[target]) tr.removeChild(cells[target]);
    }
    const tblGrid = child(tbl, "tblGrid");
    const gridCols = tblGrid ? children(tblGrid, "gridCol") : [];
    if (tblGrid && gridCols[target]) tblGrid.removeChild(gridCols[target]);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  updateTableCellStyle(blockIndex, rowIndex, colIndex, patch) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const tr = children(tbl, "tr")[rowIndex];
    const tc = tr ? children(tr, "tc")[colIndex] : null;
    if (!tc) return false;

    if (patch.fill !== undefined) {
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_W, "w:tcPr");
        tc.insertBefore(tcPr, tc.firstChild);
      }
      removeChildren(tcPr, ["shd"]);
      const raw = patch.fill == null ? "" : String(patch.fill).trim();
      let hex = null;
      if (/^#[0-9a-fA-F]{6}$/.test(raw)) hex = raw.slice(1).toUpperCase();
      else if (/^[0-9a-fA-F]{6}$/.test(raw)) hex = raw.toUpperCase();
      if (hex) {
        const shd = ensureOrderedWChild(doc, tcPr, "shd", TCPR_ORDER);
        shd.setAttribute("w:val", "clear");
        shd.setAttribute("w:color", "auto");
        shd.setAttribute("w:fill", hex);
      }
    }

    if (patch.valign) {
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_W, "w:tcPr");
        tc.insertBefore(tcPr, tc.firstChild);
      }
      removeChildren(tcPr, ["vAlign"]);
      const va = createEl(doc, NS_W, "w:vAlign");
      va.setAttribute("w:val", patch.valign);
      tcPr.appendChild(va);
    }

    if (patch.align || Number.isFinite(patch.lineHeight)) {
      for (const p of children(tc, "p")) {
        let pPr = child(p, "pPr");
        if (!pPr) {
          pPr = createEl(doc, NS_W, "w:pPr");
          p.insertBefore(pPr, p.firstChild);
        }
        if (patch.align) {
          removeChildren(pPr, ["jc"]);
          const jc = createEl(doc, NS_W, "w:jc");
          jc.setAttribute("w:val", patch.align);
          pPr.appendChild(jc);
        }
        if (Number.isFinite(patch.lineHeight)) {
          let spc = child(pPr, "spacing");
          if (!spc) {
            spc = createEl(doc, NS_W, "w:spacing");
            pPr.appendChild(spc);
          }
          spc.setAttribute("w:line", String(Math.round(Math.max(0.5, Math.min(4, patch.lineHeight)) * 240)));
          spc.setAttribute("w:lineRule", "auto");
        }
      }
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  setTableColWidth(blockIndex, colIndex, widthPx) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl" || !Number.isFinite(widthPx)) return false;
    const twips = String(Math.max(400, Math.round(widthPx * 15)));
    const tblGrid = child(tbl, "tblGrid");
    if (tblGrid) {
      const gc = children(tblGrid, "gridCol")[colIndex];
      if (gc) gc.setAttribute("w:w", twips);
    }
    for (const tr of children(tbl, "tr")) {
      const tc = children(tr, "tc")[colIndex];
      if (!tc) continue;
      let tcPr = child(tc, "tcPr");
      if (!tcPr) {
        tcPr = createEl(doc, NS_W, "w:tcPr");
        tc.insertBefore(tcPr, tc.firstChild);
      }
      let tcW = child(tcPr, "tcW");
      if (!tcW) {
        tcW = createEl(doc, NS_W, "w:tcW");
        tcPr.insertBefore(tcW, tcPr.firstChild);
      }
      tcW.setAttribute("w:w", twips);
      tcW.setAttribute("w:type", "dxa");
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  setTableBorders(blockIndex, { preset = "all", size = 4, color = "#cbd5e1" } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    let tblPr = child(tbl, "tblPr");
    if (!tblPr) {
      tblPr = createEl(doc, NS_W, "w:tblPr");
      tbl.insertBefore(tblPr, tbl.firstChild);
    }
    let borders = child(tblPr, "tblBorders");
    if (!borders) {
      borders = createEl(doc, NS_W, "w:tblBorders");
      tblPr.appendChild(borders);
    }
    removeChildren(borders, BORDER_SIDES);
    const rawColor = String(color || "#cbd5e1").trim().replace(/^#/, "");
    const hex = /^[0-9a-fA-F]{6}$/.test(rawColor) ? rawColor.toUpperCase() : "CBD5E1";
    const sz = Math.max(1, Math.min(48, Math.round(Number(size) || 4)));
    const mode = ["all", "none", "outside", "inside"].includes(preset) ? preset : "all";
    for (const side of BORDER_SIDES) {
      const el = createEl(doc, NS_W, `w:${side}`);
      const isInside = side === "insideH" || side === "insideV";
      const enabled =
        mode === "all" || (mode === "outside" && !isInside) || (mode === "inside" && isInside);
      if (enabled) {
        el.setAttribute("w:val", "single");
        el.setAttribute("w:sz", String(sz));
        el.setAttribute("w:space", "0");
        el.setAttribute("w:color", hex);
      } else {
        el.setAttribute("w:val", "nil");
        el.setAttribute("w:sz", "0");
        el.setAttribute("w:space", "0");
        el.setAttribute("w:color", "auto");
      }
      borders.appendChild(el);
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  setTableRowHeight(blockIndex, rowIndex, heightPx) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl" || !Number.isFinite(heightPx)) return false;
    const tr = children(tbl, "tr")[rowIndex];
    if (!tr) return false;
    let trPr = child(tr, "trPr");
    if (!trPr) {
      trPr = createEl(doc, NS_W, "w:trPr");
      tr.insertBefore(trPr, tr.firstChild);
    }
    removeChildren(trPr, ["trHeight"]);
    const th = createEl(doc, NS_W, "w:trHeight");
    th.setAttribute("w:val", String(Math.max(240, Math.round(heightPx * 15))));
    th.setAttribute("w:hRule", "atLeast");
    trPr.appendChild(th);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  getPageSetup() {
    const body = this._getBody();
    const sectPr = body ? child(body, "sectPr") : null;
    const pgSz = sectPr ? child(sectPr, "pgSz") : null;
    const pgMar = sectPr ? child(sectPr, "pgMar") : null;
    let wTwips = 11906;
    let hTwips = 16838;
    if (pgSz) {
      const w = Number(wAttr(pgSz, "w"));
      const h = Number(wAttr(pgSz, "h"));
      if (Number.isFinite(w) && w > 0) wTwips = w;
      if (Number.isFinite(h) && h > 0) hTwips = h;
    }
    const marginTwips = (name) => {
      const raw = pgMar ? Number(wAttr(pgMar, name)) : NaN;
      return Number.isFinite(raw) && raw >= 0 ? raw : 1440;
    };
    const top = marginTwips("top");
    const right = marginTwips("right");
    const bottom = marginTwips("bottom");
    const left = marginTwips("left");
    const minSide = Math.min(wTwips, hTwips);
    const maxSide = Math.max(wTwips, hTwips);
    let paper = "custom";
    for (const [name, size] of Object.entries(DOCX_PAPER_SIZES)) {
      if (size.w === minSide && size.h === maxSide) {
        paper = name;
        break;
      }
    }
    return {
      widthPx: Math.round(wTwips / 15),
      heightPx: Math.round(hTwips / 15),
      marginTopPx: Math.round(top / 15),
      marginRightPx: Math.round(right / 15),
      marginBottomPx: Math.round(bottom / 15),
      marginLeftPx: Math.round(left / 15),
      paper,
      orientation: wTwips > hTwips ? "landscape" : "portrait",
    };
  }

  updatePageSetup(patch = {}) {
    if (!patch || typeof patch !== "object") return false;
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return false;
    let sectPr = child(body, "sectPr");
    if (!sectPr) {
      sectPr = createEl(doc, NS_W, "w:sectPr");
      body.appendChild(sectPr);
    }
    const current = this.getPageSetup();
    let widthPx = Number.isFinite(Number(patch.widthPx)) ? Number(patch.widthPx) : current.widthPx;
    let heightPx = Number.isFinite(Number(patch.heightPx)) ? Number(patch.heightPx) : current.heightPx;
    if (patch.paper && DOCX_PAPER_SIZES[patch.paper]) {
      const size = DOCX_PAPER_SIZES[patch.paper];
      widthPx = size.w / 15;
      heightPx = size.h / 15;
    }
    if (patch.orientation === "landscape" && widthPx < heightPx) {
      [widthPx, heightPx] = [heightPx, widthPx];
    } else if (patch.orientation === "portrait" && widthPx > heightPx) {
      [widthPx, heightPx] = [heightPx, widthPx];
    }
    widthPx = Math.max(200, Math.min(5000, widthPx));
    heightPx = Math.max(200, Math.min(5000, heightPx));
    const clampMargin = (value, fallback) => {
      const n = Number.isFinite(Number(value)) ? Number(value) : fallback;
      return Math.max(0, Math.min(n, Math.min(widthPx, heightPx) / 2 - 4));
    };
    const marginTopPx = clampMargin(patch.marginTopPx, current.marginTopPx);
    const marginRightPx = clampMargin(patch.marginRightPx, current.marginRightPx);
    const marginBottomPx = clampMargin(patch.marginBottomPx, current.marginBottomPx);
    const marginLeftPx = clampMargin(patch.marginLeftPx, current.marginLeftPx);

    const pgSz = ensureOrderedWChild(doc, sectPr, "pgSz", SECT_ORDER);
    pgSz.setAttribute("w:w", String(Math.round(widthPx * 15)));
    pgSz.setAttribute("w:h", String(Math.round(heightPx * 15)));
    if (widthPx > heightPx) pgSz.setAttribute("w:orient", "landscape");
    else pgSz.removeAttribute("w:orient");

    const existingPgMar = child(sectPr, "pgMar");
    const header = existingPgMar ? (wAttr(existingPgMar, "header") || "720") : "720";
    const footer = existingPgMar ? (wAttr(existingPgMar, "footer") || "720") : "720";
    const gutter = existingPgMar ? (wAttr(existingPgMar, "gutter") || "0") : "0";
    const pgMar = ensureOrderedWChild(doc, sectPr, "pgMar", SECT_ORDER);
    pgMar.setAttribute("w:top", String(Math.round(marginTopPx * 15)));
    pgMar.setAttribute("w:right", String(Math.round(marginRightPx * 15)));
    pgMar.setAttribute("w:bottom", String(Math.round(marginBottomPx * 15)));
    pgMar.setAttribute("w:left", String(Math.round(marginLeftPx * 15)));
    pgMar.setAttribute("w:header", header);
    pgMar.setAttribute("w:footer", footer);
    pgMar.setAttribute("w:gutter", gutter);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  _headerFooterInfo(kind) {
    const body = this._getBody();
    const sectPr = body ? child(body, "sectPr") : null;
    if (!sectPr) return { sectPr: null, refEl: null, rId: null, path: null };
    const refs = children(sectPr, `${kind}Reference`);
    const refEl =
      refs.find((el) => (wAttr(el, "type") || "default") === "default") || refs[0] || null;
    const rId = refEl ? attr(refEl, "r:id") : null;
    const rel = rId ? this.rels.get(rId) : null;
    const path = rel?.resolvedTarget || null;
    return { sectPr, refEl, rId, path };
  }

  getHeaderFooter() {
    const read = (kind) => {
      const info = this._headerFooterInfo(kind);
      if (!info.path) return "";
      const doc = this.xmlDocs.get(info.path);
      if (!doc) return "";
      return children(doc.documentElement, "p")
        .map((p) => descendants(p, "t").map((t) => t.textContent || "").join(""))
        .join("\n");
    };
    return { header: read("header"), footer: read("footer") };
  }

  _setHeaderFooterPart(kind, text) {
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return false;
    const info = this._headerFooterInfo(kind);
    let partPath = info.path;
    if (!partPath) {
      if (!String(text || "").length) return true;
      let n = 1;
      while (this.xmlDocs.has(`word/${kind}${n}.xml`) || this.zip.file(`word/${kind}${n}.xml`)) n++;
      partPath = `word/${kind}${n}.xml`;
      const tag = kind === "header" ? "hdr" : "ftr";
      const partDoc = this.parseXml(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${tag} xmlns:w="${NS_W}"><w:p/></w:${tag}>`,
      );
      this.xmlDocs.set(partPath, partDoc);
      const relsPath = "word/_rels/document.xml.rels";
      const relsDoc = this._ensureDocumentRelsDoc();
      const rId = this._nextRelId(relsDoc);
      const relEl = createEl(relsDoc, NS_REL, "Relationship");
      relEl.setAttribute("Id", rId);
      relEl.setAttribute("Type", kind === "header" ? REL_TYPE_HEADER : REL_TYPE_FOOTER);
      relEl.setAttribute("Target", `${kind}${n}.xml`);
      relsDoc.documentElement.appendChild(relEl);
      this.rels.set(rId, {
        id: rId,
        type: kind === "header" ? REL_TYPE_HEADER : REL_TYPE_FOOTER,
        target: `${kind}${n}.xml`,
        targetMode: "",
        resolvedTarget: partPath,
      });
      this.dirtyParts.add(relsPath);
      this._ensureOverride(`/word/${kind}${n}.xml`, kind === "header" ? CT_HEADER : CT_FOOTER);
      const sectPr =
        child(body, "sectPr") ||
        (() => {
          const created = createEl(doc, NS_W, "w:sectPr");
          body.appendChild(created);
          return created;
        })();
      setXmlnsAttr(doc.documentElement, "r", NS_R);
      const ref = ensureOrderedWChild(doc, sectPr, `${kind}Reference`, SECT_ORDER);
      ref.setAttribute("w:type", "default");
      ref.setAttribute("r:id", rId);
    } else {
      if (!this.xmlDocs.has(partPath)) {
        const partDoc = this.parseXml(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:${kind === "header" ? "hdr" : "ftr"} xmlns:w="${NS_W}"><w:p/></w:${kind === "header" ? "hdr" : "ftr"}>`,
        );
        this.xmlDocs.set(partPath, partDoc);
      }
    }
    const partDoc = this.xmlDocs.get(partPath);
    if (!partDoc?.documentElement) return false;
    const ps = children(partDoc.documentElement, "p");
    let p = ps[0] || null;
    if (!p) {
      p = createEl(partDoc, NS_W, "w:p");
      partDoc.documentElement.appendChild(p);
    }
    for (const extra of ps.slice(1)) partDoc.documentElement.removeChild(extra);
    applyTextToWordParagraph(partDoc, p, String(text ?? ""));
    this.dirtyParts.add(partPath);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  updateHeaderFooter(patch = {}) {
    if (!patch || typeof patch !== "object") return false;
    let touched = false;
    if (patch.header !== undefined) {
      if (!this._setHeaderFooterPart("header", patch.header)) return false;
      touched = true;
    }
    if (patch.footer !== undefined) {
      if (!this._setHeaderFooterPart("footer", patch.footer)) return false;
      touched = true;
    }
    return touched;
  }

  _commentsDoc() {
    return this.xmlDocs.get("word/comments.xml") || null;
  }

  _ensureCommentsDoc() {
    let doc = this._commentsDoc();
    if (!doc) {
      doc = this.parseXml(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:comments xmlns:w="${NS_W}"/>`,
      );
      this.xmlDocs.set("word/comments.xml", doc);
    }
    this._ensureOverride("/word/comments.xml", CT_COMMENTS);
    let rel = [...this.rels.values()].find((entry) => entry.type === REL_TYPE_COMMENTS);
    if (!rel) {
      const relsDoc = this._ensureDocumentRelsDoc();
      const rId = this._nextRelId(relsDoc);
      const relEl = createEl(relsDoc, NS_REL, "Relationship");
      relEl.setAttribute("Id", rId);
      relEl.setAttribute("Type", REL_TYPE_COMMENTS);
      relEl.setAttribute("Target", "comments.xml");
      relsDoc.documentElement.appendChild(relEl);
      rel = {
        id: rId,
        type: REL_TYPE_COMMENTS,
        target: "comments.xml",
        targetMode: "",
        resolvedTarget: "word/comments.xml",
      };
      this.rels.set(rId, rel);
      this.dirtyParts.add("word/_rels/document.xml.rels");
    }
    return doc;
  }

  getComments() {
    const doc = this._commentsDoc();
    if (!doc?.documentElement) return [];
    const out = [];
    for (const comment of children(doc.documentElement, "comment")) {
      const id = wAttr(comment, "id");
      if (id === null || id === undefined || id === "") continue;
      const paragraphs = children(comment, "p").map((p) =>
        descendants(p, "t").map((t) => t.textContent || "").join(""),
      );
      out.push({
        id: String(id),
        author: wAttr(comment, "author") || "",
        initials: wAttr(comment, "initials") || "",
        date: wAttr(comment, "date") || "",
        text: paragraphs.join("\n"),
      });
    }
    return out;
  }

  _nextCommentId() {
    let max = -1;
    const doc = this._commentsDoc();
    if (!doc?.documentElement) return 0;
    for (const comment of children(doc.documentElement, "comment")) {
      const id = Number(wAttr(comment, "id"));
      if (Number.isInteger(id) && id > max) max = id;
    }
    return max + 1;
  }

  _commentTargetParagraph(blockIndex, { rowIndex = null, colIndex = null } = {}) {
    const doc = this.xmlDocs.get("word/document.xml");
    const blocks = this._getBlockNodes();
    const node = blocks[blockIndex];
    if (!doc || !node) return null;
    if (localName(node) === "p") return { doc, p: node };
    if (localName(node) !== "tbl") return null;
    const tr = children(node, "tr")[rowIndex ?? 0];
    const tc = tr ? children(tr, "tc")[colIndex ?? 0] : null;
    if (!tc) return null;
    let p = children(tc, "p")[0] || null;
    if (!p) {
      p = createEl(doc, NS_W, "w:p");
      tc.appendChild(p);
    }
    return { doc, p };
  }

  addComment(blockIndex, { rowIndex = null, colIndex = null, text = "", author = "Orca", initials = "" } = {}) {
    const target = this._commentTargetParagraph(blockIndex, { rowIndex, colIndex });
    const commentText = String(text ?? "");
    if (!target || !commentText.trim()) return null;
    const doc = this.xmlDocs.get("word/document.xml");
    const commentsDoc = this._ensureCommentsDoc();
    const id = this._nextCommentId();
    const comment = createEl(commentsDoc, NS_W, "w:comment");
    comment.setAttribute("w:id", String(id));
    comment.setAttribute("w:author", String(author || "Orca"));
    const initialsText = String(initials || author || "Orca").slice(0, 4);
    comment.setAttribute("w:initials", initialsText);
    comment.setAttribute("w:date", new Date().toISOString());
    const cp = createEl(commentsDoc, NS_W, "w:p");
    const cr = createEl(commentsDoc, NS_W, "w:r");
    const ct = createEl(commentsDoc, NS_W, "w:t");
    if (/^\s|\s$/.test(commentText)) ct.setAttribute("xml:space", "preserve");
    ct.textContent = commentText;
    cr.appendChild(ct);
    cp.appendChild(cr);
    comment.appendChild(cp);
    commentsDoc.documentElement.appendChild(comment);

    const p = target.p;
    const start = createEl(doc, NS_W, "w:commentRangeStart");
    start.setAttribute("w:id", String(id));
    const end = createEl(doc, NS_W, "w:commentRangeEnd");
    end.setAttribute("w:id", String(id));
    const refRun = createEl(doc, NS_W, "w:r");
    const ref = createEl(doc, NS_W, "w:commentReference");
    ref.setAttribute("w:id", String(id));
    refRun.appendChild(ref);
    const pPr = child(p, "pPr");
    p.insertBefore(start, pPr ? pPr.nextSibling : p.firstChild);
    p.appendChild(end);
    p.appendChild(refRun);

    this.dirtyParts.add("word/comments.xml");
    this.dirtyParts.add("word/document.xml");
    return String(id);
  }

  updateComment(commentId, text) {
    const doc = this._commentsDoc();
    const id = String(commentId);
    if (!doc?.documentElement) return false;
    const comment = children(doc.documentElement, "comment").find(
      (el) => String(wAttr(el, "id")) === id,
    );
    if (!comment) return false;
    const commentText = String(text ?? "");
    for (const oldP of [...children(comment, "p")]) comment.removeChild(oldP);
    const cp = createEl(doc, NS_W, "w:p");
    const cr = createEl(doc, NS_W, "w:r");
    const ct = createEl(doc, NS_W, "w:t");
    if (/^\s|\s$/.test(commentText)) ct.setAttribute("xml:space", "preserve");
    ct.textContent = commentText;
    cr.appendChild(ct);
    cp.appendChild(cr);
    comment.appendChild(cp);
    this.dirtyParts.add("word/comments.xml");
    return true;
  }

  deleteComment(commentId) {
    const id = String(commentId);
    let changed = false;
    const commentsDoc = this._commentsDoc();
    if (commentsDoc?.documentElement) {
      for (const comment of [...children(commentsDoc.documentElement, "comment")]) {
        if (String(wAttr(comment, "id")) === id) {
          commentsDoc.documentElement.removeChild(comment);
          changed = true;
        }
      }
      if (changed) this.dirtyParts.add("word/comments.xml");
    }
    const doc = this.xmlDocs.get("word/document.xml");
    if (doc?.documentElement) {
      for (const tag of ["commentRangeStart", "commentRangeEnd", "commentReference"]) {
        for (const el of [...descendants(doc.documentElement, tag)]) {
          if (String(wAttr(el, "id")) !== id) continue;
          const parent = el.parentNode;
          if (parent) parent.removeChild(el);
          if (
            tag === "commentReference" &&
            parent &&
            localName(parent) === "r" &&
            descendants(parent, "t").length === 0 &&
            descendants(parent, "drawing").length === 0 &&
            descendants(parent, "pict").length === 0
          ) {
            parent.parentNode?.removeChild(parent);
          }
          changed = true;
        }
      }
      if (changed) this.dirtyParts.add("word/document.xml");
    }
    return changed;
  }

  _ensureContentTypesDoc() {
    let ct = this.xmlDocs.get("[Content_Types].xml");
    if (!ct) {
      ct = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="${NS_CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`);
      this.xmlDocs.set("[Content_Types].xml", ct);
    }
    return ct;
  }

  _ensureOverride(partName, contentType) {
    const ct = this._ensureContentTypesDoc();
    for (const override of descendants(ct.documentElement, "Override")) {
      if (attr(override, "PartName") === partName) {
        override.setAttribute("ContentType", contentType);
        this.dirtyParts.add("[Content_Types].xml");
        return override;
      }
    }
    const override = createEl(ct, NS_CT, "Override");
    override.setAttribute("PartName", partName);
    override.setAttribute("ContentType", contentType);
    ct.documentElement.appendChild(override);
    this.dirtyParts.add("[Content_Types].xml");
    return override;
  }

  _ensureImageDefaultContentType(ext, contentType) {
    const ct = this._ensureContentTypesDoc();
    for (const def of descendants(ct.documentElement, "Default")) {
      if ((attr(def, "Extension") || "").toLowerCase() === ext.toLowerCase()) return;
    }
    const def = createEl(ct, NS_CT, "Default");
    def.setAttribute("Extension", ext);
    def.setAttribute("ContentType", contentType);
    ct.documentElement.insertBefore(def, ct.documentElement.firstChild);
    this.dirtyParts.add("[Content_Types].xml");
  }

  _ensureDocumentRelsDoc() {
    const path = "word/_rels/document.xml.rels";
    let rels = this.xmlDocs.get(path);
    if (!rels) {
      rels = this.parseXml(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="${NS_REL}"/>`);
      this.xmlDocs.set(path, rels);
    }
    return rels;
  }

  _nextRelId(relsDoc) {
    let max = 0;
    for (const rel of descendants(relsDoc.documentElement, "Relationship")) {
      const m = (attr(rel, "Id") || "").match(/^rId(\d+)$/);
      if (m) max = Math.max(max, Number(m[1]));
    }
    return `rId${max + 1}`;
  }

  insertImage(afterBlockIndex, { bytes, mimeType = "image/png", widthPx, heightPx, name = "Image" } = {}) {
    if (!bytes) return -1;
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (!u8.length) return -1;
    const doc = this.xmlDocs.get("word/document.xml");
    const body = this._getBody();
    if (!doc || !body) return -1;
    const imageType = IMAGE_TYPE_MAP[String(mimeType).toLowerCase()] || IMAGE_TYPE_MAP["image/png"];
    let n = 1;
    while (this.zip.file(`word/media/image${n}.${imageType.ext}`)) n++;
    const mediaPath = `word/media/image${n}.${imageType.ext}`;
    this.zip.file(mediaPath, u8, { compression: "STORE" });
    this._ensureImageDefaultContentType(imageType.ext, imageType.contentType);

    const relsDoc = this._ensureDocumentRelsDoc();
    const rId = this._nextRelId(relsDoc);
    const relEl = createEl(relsDoc, NS_REL, "Relationship");
    relEl.setAttribute("Id", rId);
    relEl.setAttribute("Type", REL_TYPE_IMAGE);
    relEl.setAttribute("Target", `media/image${n}.${imageType.ext}`);
    relsDoc.documentElement.appendChild(relEl);
    this.dirtyParts.add("word/_rels/document.xml.rels");
    this.rels.set(rId, {
      id: rId,
      type: REL_TYPE_IMAGE,
      target: `media/image${n}.${imageType.ext}`,
      targetMode: "",
      resolvedTarget: mediaPath,
    });

    const page = this.getPageSetup();
    const maxW = Math.max(120, page.widthPx - page.marginLeftPx - page.marginRightPx);
    const maxH = Math.max(120, page.heightPx - page.marginTopPx - page.marginBottomPx);
    let w = Number.isFinite(Number(widthPx)) && Number(widthPx) > 0 ? Number(widthPx) : 400;
    let h = Number.isFinite(Number(heightPx)) && Number(heightPx) > 0 ? Number(heightPx) : w * 0.75;
    const factor = Math.min(1, maxW / w, maxH / h);
    w = Math.max(24, Math.round(w * factor));
    h = Math.max(24, Math.round(h * factor));
    const cx = Math.round(w * 9525);
    const cy = Math.round(h * 9525);
    let maxId = 0;
    for (const node of descendants(doc.documentElement, "docPr")) {
      const id = Number(attr(node, "id"));
      if (Number.isFinite(id) && id > maxId) maxId = id;
    }
    const docPrId = maxId + 1;
    const pictureName = String(name || `Image ${docPrId}`);

    const drawing = createEl(doc, NS_W, "w:drawing");
    setXmlnsAttr(drawing, "wp", NS_WP);
    setXmlnsAttr(drawing, "a", NS_A);
    setXmlnsAttr(drawing, "pic", NS_PIC);
    setXmlnsAttr(drawing, "r", NS_R);
    const inline = createEl(doc, NS_WP, "wp:inline");
    for (const [k, v] of [["distT", "0"], ["distB", "0"], ["distL", "0"], ["distR", "0"]]) inline.setAttribute(k, v);
    const extent = createEl(doc, NS_WP, "wp:extent");
    extent.setAttribute("cx", String(cx));
    extent.setAttribute("cy", String(cy));
    inline.appendChild(extent);
    const effectExtent = createEl(doc, NS_WP, "wp:effectExtent");
    for (const k of ["l", "t", "r", "b"]) effectExtent.setAttribute(k, "0");
    inline.appendChild(effectExtent);
    const docPr = createEl(doc, NS_WP, "wp:docPr");
    docPr.setAttribute("id", String(docPrId));
    docPr.setAttribute("name", pictureName);
    inline.appendChild(docPr);
    const cNvGraphicFramePr = createEl(doc, NS_WP, "wp:cNvGraphicFramePr");
    const locks = createEl(doc, NS_A, "a:graphicFrameLocks");
    locks.setAttribute("noChangeAspect", "1");
    cNvGraphicFramePr.appendChild(locks);
    inline.appendChild(cNvGraphicFramePr);

    const graphic = createEl(doc, NS_A, "a:graphic");
    const graphicData = createEl(doc, NS_A, "a:graphicData");
    graphicData.setAttribute("uri", NS_PIC);
    const pic = createEl(doc, NS_PIC, "pic:pic");
    const nvPicPr = createEl(doc, NS_PIC, "pic:nvPicPr");
    const cNvPr = createEl(doc, NS_PIC, "pic:cNvPr");
    cNvPr.setAttribute("id", String(docPrId));
    cNvPr.setAttribute("name", pictureName);
    nvPicPr.appendChild(cNvPr);
    nvPicPr.appendChild(createEl(doc, NS_PIC, "pic:cNvPicPr"));
    pic.appendChild(nvPicPr);

    const blipFill = createEl(doc, NS_PIC, "pic:blipFill");
    const blip = createEl(doc, NS_A, "a:blip");
    if (typeof blip.setAttributeNS === "function") blip.setAttributeNS(NS_R, "r:embed", rId);
    else blip.setAttribute("r:embed", rId);
    blipFill.appendChild(blip);
    const stretch = createEl(doc, NS_A, "a:stretch");
    stretch.appendChild(createEl(doc, NS_A, "a:fillRect"));
    blipFill.appendChild(stretch);
    pic.appendChild(blipFill);

    const spPr = createEl(doc, NS_PIC, "pic:spPr");
    const xfrm = createEl(doc, NS_A, "a:xfrm");
    const off = createEl(doc, NS_A, "a:off");
    off.setAttribute("x", "0");
    off.setAttribute("y", "0");
    const ext = createEl(doc, NS_A, "a:ext");
    ext.setAttribute("cx", String(cx));
    ext.setAttribute("cy", String(cy));
    xfrm.appendChild(off);
    xfrm.appendChild(ext);
    spPr.appendChild(xfrm);
    const prstGeom = createEl(doc, NS_A, "a:prstGeom");
    prstGeom.setAttribute("prst", "rect");
    prstGeom.appendChild(createEl(doc, NS_A, "a:avLst"));
    spPr.appendChild(prstGeom);
    pic.appendChild(spPr);
    graphicData.appendChild(pic);
    graphic.appendChild(graphicData);
    inline.appendChild(graphic);
    drawing.appendChild(inline);

    const r = createEl(doc, NS_W, "w:r");
    r.appendChild(drawing);
    const p = createEl(doc, NS_W, "w:p");
    p.appendChild(r);
    const blocks = this._getBlockNodes();
    const refNode = blocks[afterBlockIndex];
    const sectPr = child(body, "sectPr");
    if (refNode && refNode.nextSibling) body.insertBefore(p, refNode.nextSibling);
    else if (sectPr) body.insertBefore(p, sectPr);
    else body.appendChild(p);
    this.dirtyParts.add("word/document.xml");
    return this._getBlockNodes().indexOf(p);
  }

  mergeTableCellRight(blockIndex, rowIndex, colIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const tr = children(tbl, "tr")[rowIndex];
    if (!tr) return false;
    const cells = getRowCellsWithGrid(tr);
    const left = cells.find((cell) => cell.cellIndex === colIndex);
    const right = cells.find((cell) => cell.cellIndex === colIndex + 1);
    if (!left || !right) return false;
    if (left.vMerge || right.vMerge || left.vMergeContinue || right.vMergeContinue) return false;
    const nextGridSpan = left.gridSpan + right.gridSpan;
    if (nextGridSpan > 1) {
      const tcPr = ensureTcPr(left.tc, doc);
      const gridSpanEl = ensureOrderedWChild(doc, tcPr, "gridSpan", TCPR_ORDER);
      gridSpanEl.setAttribute("w:val", String(nextGridSpan));
    }
    for (const p of children(right.tc, "p")) {
      if ((p.textContent || "").trim() || descendants(p, "drawing").length > 0) {
        left.tc.appendChild(p.cloneNode(true));
      }
    }
    tr.removeChild(right.tc);
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  mergeTableCellDown(blockIndex, rowIndex, colIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    const topTr = rows[rowIndex];
    if (!topTr) return false;
    const topCells = getRowCellsWithGrid(topTr);
    const top = topCells[colIndex];
    if (!top || top.vMergeContinue) return false;
    let bottomRowIndex = rowIndex + 1;
    let bottom = null;
    let bottomTr = null;
    while (bottomRowIndex < rows.length) {
      const rowTr = rows[bottomRowIndex];
      const rowCells = getRowCellsWithGrid(rowTr);
      const from = top.gridStart;
      const to = top.gridStart + top.gridSpan;
      const covering = rowCells.filter((cell) => cell.gridStart >= from && cell.gridStart < to);
      const coversRange =
        covering.length > 0 &&
        covering[0].gridStart === from &&
        covering[covering.length - 1].gridStart + covering[covering.length - 1].gridSpan === to;
      if (!coversRange) return false;
      if (covering.every((cell) => cell.vMergeContinue)) {
        bottomRowIndex += 1;
        continue;
      }
      if (covering.some((cell) => cell.vMergeContinue || cell.vMergeRestart)) return false;
      if (covering.length > 1) {
        const first = covering[0];
        for (const extra of covering.slice(1)) {
          for (const p of children(extra.tc, "p")) {
            if ((p.textContent || "").trim() || descendants(p, "drawing").length > 0) {
              first.tc.appendChild(p.cloneNode(true));
            }
          }
          rowTr.removeChild(extra.tc);
        }
        const tcPr = ensureTcPr(first.tc, doc);
        const gridSpanEl = ensureOrderedWChild(doc, tcPr, "gridSpan", TCPR_ORDER);
        gridSpanEl.setAttribute("w:val", String(top.gridSpan));
      }
      bottom = covering[0];
      bottomTr = rowTr;
      break;
    }
    if (!bottom || !bottomTr) return false;
    for (const p of children(bottom.tc, "p")) {
      if ((p.textContent || "").trim() || descendants(p, "drawing").length > 0) {
        top.tc.appendChild(p.cloneNode(true));
      }
    }
    const bottomPs = children(bottom.tc, "p");
    if (bottomPs.length) {
      for (let i = 1; i < bottomPs.length; i++) bottom.tc.removeChild(bottomPs[i]);
      applyTextToWordParagraph(doc, bottomPs[0], "");
    } else {
      const p = createEl(doc, NS_W, "w:p");
      bottom.tc.appendChild(p);
    }
    setVmerge(doc, top.tc, "restart");
    setVmerge(doc, bottom.tc, "continue");
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  splitTableCell(blockIndex, rowIndex, colIndex) {
    const doc = this.xmlDocs.get("word/document.xml");
    const tbl = this._getBlockNodes()[blockIndex];
    if (!doc || !tbl || localName(tbl) !== "tbl") return false;
    const rows = children(tbl, "tr");
    const topTr = rows[rowIndex];
    if (!topTr) return false;
    const topInfo = getRowCellsWithGrid(topTr)[colIndex];
    if (!topInfo || topInfo.vMergeContinue) return false;
    const gridSpan = topInfo.gridSpan;
    const chain = [{ tr: topTr, info: topInfo }];
    for (let r = rowIndex + 1; r < rows.length; r++) {
      const nextInfo = getRowCellsWithGrid(rows[r]).find((cell) => cell.gridStart === topInfo.gridStart);
      if (!nextInfo || !nextInfo.vMergeContinue) break;
      chain.push({ tr: rows[r], info: nextInfo });
    }
    if (gridSpan <= 1 && chain.length <= 1) return false;

    if (gridSpan <= 1) {
      for (const { info } of chain) setVmerge(doc, info.tc, "");
      this.dirtyParts.add("word/document.xml");
      return true;
    }

    for (let chainIdx = 0; chainIdx < chain.length; chainIdx++) {
      const { tr: trEl, info } = chain[chainIdx];
      const baseTc = info.tc;
      const keepContent = chainIdx === 0;
      const baseTcPr = child(baseTc, "tcPr");
      if (baseTcPr) removeChildren(baseTcPr, ["gridSpan", "vMerge"]);
      if (keepContent) {
        const ref = baseTc.nextSibling;
        for (let i = 1; i < gridSpan; i++) {
          const empty = makeEmptyCellLike(doc, baseTc);
          if (ref) trEl.insertBefore(empty, ref);
          else trEl.appendChild(empty);
        }
      } else {
        for (let i = 0; i < gridSpan; i++) {
          const empty = makeEmptyCellLike(doc, baseTc);
          trEl.insertBefore(empty, baseTc);
        }
        trEl.removeChild(baseTc);
      }
    }
    this.dirtyParts.add("word/document.xml");
    return true;
  }

  search(query) {
    const q = String(query || "").trim().toLowerCase();
    if (!q) return [];
    const out = [];
    for (const b of this.getBlocks()) {
      if (b.kind === "paragraph" && b.plainText.toLowerCase().includes(q)) {
        out.push({ blockIndex: b.blockIndex, kind: "paragraph", snippet: b.plainText.slice(0, 80) });
      } else if (b.kind === "table") {
        b.rows.forEach((row, rIdx) => {
          row.cells.forEach((cell, cIdx) => {
            if (cell.plainText.toLowerCase().includes(q)) {
              out.push({ blockIndex: b.blockIndex, rowIndex: rIdx, colIndex: cIdx, kind: "table", snippet: cell.plainText.slice(0, 80) });
            }
          });
        });
      }
    }
    return out;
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
