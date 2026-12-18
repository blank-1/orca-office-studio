/**
 * Draw.io diagram editor built on the official draw.io viewer bundle
 * (jgraph/drawio, Apache-2.0) and its bundled mxGraph editing engine.
 *
 * Rendering fidelity comes from the official viewer/static shapes. Editing uses
 * mxGraph APIs (select/move/resize inline, label editing, add shape/text/edge,
 * duplicate/delete, native undo manager) and saves back to the original file.
 */

import { ICONS } from "./icons.mjs";
import { onLanguageChange, t } from "./i18n.mjs";

function localTag(el) {
  return String(el.localName || el.nodeName || "").replace(/^.*:/, "");
}

function childEls(el, tag) {
  return Array.from(el.children || []).filter((child) => !tag || localTag(child) === tag);
}

function serializeXml(node) {
  return new XMLSerializer().serializeToString(node);
}

function parseXmlDocument(text) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("Invalid draw.io XML");
  return doc;
}

async function decodeCompressedDiagram(text) {
  const binary = atob(text.replace(/\s+/g, ""));
  const bytes = new Uint8Array(binary.length);
  for (let i = 0; i < binary.length; i++) bytes[i] = binary.charCodeAt(i);
  if (typeof DecompressionStream !== "function") {
    throw new Error("DecompressionStream is unavailable in this frame");
  }
  const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream("deflate-raw"));
  const decoded = await new Response(stream).text();
  return decodeURIComponent(decoded);
}

async function extractModelElement(diagramEl) {
  const nested = childEls(diagramEl, "mxGraphModel")[0];
  if (nested) return nested;
  const text = (diagramEl.textContent || "").trim();
  if (!text) return null;
  let xmlText = text;
  if (!text.startsWith("<")) {
    xmlText = await decodeCompressedDiagram(text);
  }
  const doc = parseXmlDocument(xmlText);
  const all = Array.from(doc.getElementsByTagName("*"));
  return all.find((el) => localTag(el) === "mxGraphModel") || doc.documentElement;
}

function nextCellId() {
  return `cell-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 7)}`;
}

export const SHAPE_PRESETS = ["ellipse", "rhombus", "rounded", "rect"];
export const CLIPBOARD_PASTE_OFFSET = 24;

const SHAPE_STYLE_KEYS = new Set(["shape", "rounded"]);
const BARE_SHAPE_TOKENS = new Set(["ellipse", "rhombus", "triangle", "rectangle", "text", "line"]);

/**
 * Rewrite only the shape-related style tokens for a vertex preset while
 * preserving every other token (fillColor, fontColor, strokeColor, fontSize, html, ...).
 */
export function rewriteVertexShape(style, preset) {
  if (!SHAPE_PRESETS.includes(preset)) return String(style ?? "");
  const kept = [];
  for (const token of String(style ?? "").split(";")) {
    const trimmed = token.trim();
    if (!trimmed) continue;
    const eq = trimmed.indexOf("=");
    if (eq < 0) {
      if (BARE_SHAPE_TOKENS.has(trimmed.toLowerCase())) continue;
      kept.push(trimmed);
    } else {
      const key = trimmed.slice(0, eq).trim().toLowerCase();
      if (SHAPE_STYLE_KEYS.has(key)) continue;
      kept.push(trimmed);
    }
  }
  const head =
    preset === "ellipse"
      ? "ellipse"
      : preset === "rhombus"
        ? "rhombus"
        : preset === "rounded"
          ? "rounded=1"
          : "rounded=0";
  return `${[head, ...kept].join(";")};`;
}

/** Detect which vertex shape preset a cell style currently uses. */
export function shapeOfStyle(style) {
  let rounded = false;
  for (const token of String(style ?? "").split(";")) {
    const trimmed = token.trim();
    if (!trimmed) continue;
    const eq = trimmed.indexOf("=");
    if (eq < 0) {
      const key = trimmed.toLowerCase();
      if (key === "ellipse") return "ellipse";
      if (key === "rhombus") return "rhombus";
      if (key === "text" || key === "triangle" || key === "line") return "text";
    } else {
      const key = trimmed.slice(0, eq).trim().toLowerCase();
      const value = trimmed.slice(eq + 1).trim().toLowerCase();
      if (key === "shape") {
        if (value === "ellipse") return "ellipse";
        if (value === "rhombus") return "rhombus";
      } else if (key === "rounded") {
        rounded = value !== "0" && value !== "false";
      }
    }
  }
  return rounded ? "rounded" : "rect";
}

export const FONT_STYLE_BOLD = 1;
export const FONT_STYLE_ITALIC = 2;
export const FONT_SIZE_MIN = 8;
export const FONT_SIZE_MAX = 72;

function splitStyleTokens(style) {
  const tokens = [];
  for (const raw of String(style ?? "").split(";")) {
    const token = raw.trim();
    if (token) tokens.push(token);
  }
  return tokens;
}

function styleNumberToken(style, key, fallback) {
  const lower = String(key).toLowerCase();
  for (const token of splitStyleTokens(style)) {
    const eq = token.indexOf("=");
    if (eq < 0) continue;
    if (token.slice(0, eq).trim().toLowerCase() !== lower) continue;
    const parsed = Number(token.slice(eq + 1).trim());
    if (Number.isFinite(parsed)) return parsed;
  }
  return fallback;
}

function upsertStyleToken(style, key, value) {
  const lower = key.toLowerCase();
  const next = [];
  let replaced = false;
  for (const token of splitStyleTokens(style)) {
    const eq = token.indexOf("=");
    const tokenKey = (eq < 0 ? token : token.slice(0, eq)).trim().toLowerCase();
    if (tokenKey === lower) {
      if (!replaced) {
        next.push(`${key}=${value}`);
        replaced = true;
      }
      continue;
    }
    next.push(token);
  }
  if (!replaced) next.push(`${key}=${value}`);
  return next.length ? `${next.join(";")};` : "";
}

/** Read the mxGraph fontStyle bitmask (1=bold, 2=italic, ...) from a cell style. */
export function fontStyleBits(style) {
  return styleNumberToken(style, "fontStyle", 0);
}

/** Read the effective mxGraph fontSize from a cell style string. */
export function fontSizeOfStyle(style, fallback = 12) {
  return styleNumberToken(style, "fontSize", fallback);
}

/**
 * Set or toggle one mxGraph fontStyle bit (1=bold, 2=italic) while preserving
 * every other style token and unrelated fontStyle bits. Omit `enabled` to toggle.
 */
export function toggleFontStyle(style, bit, enabled) {
  const mask = Number(bit) & (FONT_STYLE_BOLD | FONT_STYLE_ITALIC);
  if (!mask) return String(style ?? "");
  const current = fontStyleBits(style);
  const next =
    typeof enabled === "boolean"
      ? enabled
        ? current | mask
        : current & ~mask
      : current ^ mask;
  return upsertStyleToken(style, "fontStyle", String(next));
}

/** Set the mxGraph fontSize token, clamped to the supported 8–72 pt range. */
export function setFontSizeStyle(style, size) {
  const numeric = Number(size);
  if (!Number.isFinite(numeric)) return String(style ?? "");
  const clamped = Math.min(FONT_SIZE_MAX, Math.max(FONT_SIZE_MIN, Math.round(numeric)));
  return upsertStyleToken(style, "fontSize", String(clamped));
}

function cloneSnapshotValue(value) {
  if (value == null || typeof value !== "object") return value;
  if (typeof value.cloneNode === "function") return value.cloneNode(true);
  if (Array.isArray(value)) return value.map(cloneSnapshotValue);
  const copy = {};
  for (const key of Object.keys(value)) copy[key] = cloneSnapshotValue(value[key]);
  return copy;
}

function shiftSnapshotPoint(point, delta) {
  if (!point || typeof point !== "object") return;
  point.x = (Number(point.x) || 0) + delta;
  point.y = (Number(point.y) || 0) + delta;
}

function shiftSnapshotFlyoverGeometry(geometry, delta) {
  shiftSnapshotPoint(geometry.sourcePoint, delta);
  shiftSnapshotPoint(geometry.targetPoint, delta);
  if (Array.isArray(geometry.points)) {
    for (const point of geometry.points) shiftSnapshotPoint(point, delta);
  }
}

function offsetClipboardGeometry(geometry, isEdge, hasMappedParent, delta) {
  if (!geometry || !delta) return;
  if (isEdge) {
    // Edges follow their remapped terminals; shift explicit terminal/way points like mxGeometry.translate.
    shiftSnapshotFlyoverGeometry(geometry, delta);
    return;
  }
  if (hasMappedParent) return;
  if (!geometry.relative) {
    geometry.x = (Number(geometry.x) || 0) + delta;
    geometry.y = (Number(geometry.y) || 0) + delta;
  }
  shiftSnapshotFlyoverGeometry(geometry, delta);
}

/**
 * Turn clipboard snapshots into pasted snapshots with fresh ids, remapped
 * parent/edge endpoints and offset geometry. Edges are kept only when both
 * endpoints are part of the copied selection.
 */
export function remapClipboardCells(cells, nextId, offset = CLIPBOARD_PASTE_OFFSET) {
  if (!Array.isArray(cells) || typeof nextId !== "function") return [];
  const copiedIds = new Set();
  const unique = [];
  for (const cell of cells) {
    if (!cell || typeof cell !== "object" || cell.id == null || copiedIds.has(cell.id)) continue;
    copiedIds.add(cell.id);
    unique.push(cell);
  }
  const copiedVertexIds = new Set(unique.filter((cell) => cell.kind !== "edge").map((cell) => cell.id));
  const kept = unique.filter((cell) => {
    if (cell.kind !== "edge") return true;
    return (
      cell.sourceId != null &&
      cell.targetId != null &&
      copiedVertexIds.has(cell.sourceId) &&
      copiedVertexIds.has(cell.targetId)
    );
  });
  const idMap = new Map();
  const usedIds = new Set();
  const allocateId = () => {
    for (let attempt = 0; attempt < 1000; attempt++) {
      const id = String(nextId() ?? "");
      if (id && !usedIds.has(id)) {
        usedIds.add(id);
        return id;
      }
    }
    throw new Error("Unable to allocate unique pasted cell id");
  };
  for (const cell of kept) idMap.set(cell.id, allocateId());
  const delta = Number(offset) || 0;
  return kept.map((cell) => {
    const isEdge = cell.kind === "edge";
    const parentId =
      cell.parentId != null && idMap.has(cell.parentId) ? idMap.get(cell.parentId) : null;
    const geometry = cloneSnapshotValue(cell.geometry ?? null);
    offsetClipboardGeometry(geometry, isEdge, parentId != null, delta);
    const copy = { ...cell };
    copy.id = idMap.get(cell.id);
    copy.kind = isEdge ? "edge" : "vertex";
    copy.value = cloneSnapshotValue(cell.value);
    copy.style = cell.style ?? null;
    copy.geometry = geometry;
    copy.parentId = parentId;
    copy.sourceId = isEdge ? (idMap.get(cell.sourceId) ?? null) : null;
    copy.targetId = isEdge ? (idMap.get(cell.targetId) ?? null) : null;
    return copy;
  });
}

function countVertices(model) {
  if (!model || !model.cells) return 0;
  let total = 0;
  for (const id of Object.keys(model.cells)) {
    const cell = model.cells[id];
    if (cell && model.isVertex(cell)) total++;
  }
  return total;
}

function sanitizeFilenamePart(value, fallback = "") {
  const cleaned = String(value ?? "")
    .normalize("NFC")
    .replace(/[\u0000-\u001f\u007f]+/g, " ")
    .replace(/[<>:"/\\|?*]+/g, " ")
    .replace(/\s+/g, "-")
    .replace(/-+/g, "-")
    .replace(/^[-.\s]+|[-.\s]+$/g, "")
    .slice(0, 80)
    .replace(/[-.\s]+$/g, "");
  return cleaned || fallback;
}

/**
 * Build a safe export filename for a page:
 * `<doc base>-pageN.svg` (single page) or
 * `<doc base>-pageN-<sanitized page title>.<ext>` (multi-page).
 */
export function buildPageExportFilename(docBase, pageTitle, pageNumber, pageCount, extension = "svg") {
  const base = sanitizeFilenamePart(docBase, "diagram");
  const number = Math.max(1, Math.floor(Number(pageNumber) || 1));
  const ext = sanitizeFilenamePart(String(extension ?? "svg").replace(/^\.+/, ""), "svg").toLowerCase();
  const count = Math.max(1, Math.floor(Number(pageCount) || 1));
  const title = sanitizeFilenamePart(pageTitle, "");
  const parts = [base, `page${number}`];
  if (count > 1 && title) parts.push(title);
  return `${parts.join("-")}.${ext}`;
}

/** Ensure serialized SVG root declares its XML namespaces for standalone files. */
export function ensureSvgNamespaces(markup) {
  const text = String(markup ?? "");
  const match = /<svg\b/i.exec(text);
  if (!match) return text;
  const openStart = match.index;
  const openEnd = text.indexOf(">", openStart);
  if (openEnd < 0) return text;
  let open = text.slice(openStart, openEnd);
  if (!/\sxmlns\s*=/.test(open)) open += ' xmlns="http://www.w3.org/2000/svg"';
  if (!/\sxmlns:xlink\s*=/.test(open)) open += ' xmlns:xlink="http://www.w3.org/1999/xlink"';
  return text.slice(0, openStart) + open + text.slice(openEnd);
}

function getHostSaveAs() {
  try {
    if (typeof window === "undefined") return null;
    const files = window.orca?.files;
    const saveAs = files?.saveAs;
    if (!files || typeof saveAs !== "function") return null;
    if (files.disabled === true || files.enabled === false) return null;
    if (saveAs.disabled === true || saveAs.enabled === false) return null;
    return (payload) => saveAs.call(files, payload);
  } catch {
    return null;
  }
}

function isSafeExportBackground(value) {
  if (typeof value !== "string") return false;
  const trimmed = value.trim();
  if (!trimmed || trimmed === "none" || trimmed.toLowerCase() === "transparent") return false;
  try {
    if (window.Graph && typeof window.Graph.isSafeCssColor === "function") {
      return window.Graph.isSafeCssColor(trimmed);
    }
  } catch {
    // fall through to basic color validation
  }
  return /^#(?:[0-9a-f]{3,4}|[0-9a-f]{6}|[0-9a-f]{8})$/i.test(trimmed) || /^[a-z]{3,30}$/i.test(trimmed);
}

function resolveExportBackground(graph) {
  try {
    const background = graph?.background;
    return isSafeExportBackground(background) ? background.trim() : null;
  } catch {
    return null;
  }
}

function parseSvgSize(svgText) {
  try {
    const doc = new DOMParser().parseFromString(svgText, "image/svg+xml");
    if (!doc || doc.getElementsByTagName("parsererror").length) return null;
    const root = doc.documentElement;
    if (!root || localTag(root).toLowerCase() !== "svg") return null;
    const parseLength = (value) => {
      const match = /^\s*([0-9]+(?:\.[0-9]+)?)\s*(?:px)?\s*$/i.exec(String(value ?? ""));
      return match ? Number(match[1]) : NaN;
    };
    let width = parseLength(root.getAttribute("width"));
    let height = parseLength(root.getAttribute("height"));
    const viewBox = String(root.getAttribute("viewBox") || "")
      .trim()
      .split(/[\s,]+/)
      .map(Number);
    if ((!Number.isFinite(width) || width <= 0) && viewBox.length === 4 && Number.isFinite(viewBox[2])) {
      width = viewBox[2];
    }
    if ((!Number.isFinite(height) || height <= 0) && viewBox.length === 4 && Number.isFinite(viewBox[3])) {
      height = viewBox[3];
    }
    if (!(width > 0 && height > 0)) return null;
    return { width, height };
  } catch {
    return null;
  }
}

function fallbackSvgNode(graph) {
  let canvas = null;
  try {
    canvas = graph?.view?.getCanvas?.();
  } catch {
    // ignore and try the container below
  }
  let svgEl = null;
  try {
    svgEl = canvas?.ownerSVGElement || (localTag(canvas) === "svg" ? canvas : null);
    if (!svgEl) svgEl = graph?.container?.querySelector?.("svg") || null;
  } catch {
    svgEl = null;
  }
  if (!svgEl) throw new Error(t("无法生成 SVG。", "Unable to generate SVG."));
  const clone = svgEl.cloneNode(true);
  if (localTag(clone).toLowerCase() !== "svg") {
    throw new Error(t("无法生成 SVG。", "Unable to generate SVG."));
  }
  try {
    if (!parseSvgSize(new XMLSerializer().serializeToString(clone))) {
      const bounds = graph.getGraphBounds?.();
      if (bounds && bounds.width > 0 && bounds.height > 0) {
        const border = 5;
        const width = Math.ceil(bounds.width + border * 2);
        const height = Math.ceil(bounds.height + border * 2);
        clone.setAttribute("viewBox", `${bounds.x - border} ${bounds.y - border} ${width} ${height}`);
        clone.setAttribute("width", `${width}px`);
        clone.setAttribute("height", `${height}px`);
      }
    }
  } catch {
    // keep cloned SVG attributes as-is
  }
  return clone;
}

function createExportSvg(graph) {
  if (!graph) throw new Error(t("没有可导出的图形。", "No diagram to export."));
  if (typeof graph.getSvg === "function") {
    let border = 5;
    try {
      const configured = Number(window.Editor?.defaultBorder);
      if (Number.isFinite(configured) && configured >= 0) border = configured;
    } catch {
      // keep default border
    }
    const node = graph.getSvg(resolveExportBackground(graph), 1, border, null, null, true);
    if (node) return node;
  }
  return fallbackSvgNode(graph);
}

function serializeExportSvg(svgNode) {
  let markup = "";
  try {
    markup = new XMLSerializer().serializeToString(svgNode);
  } catch {
    markup = "";
  }
  if (!markup) {
    try {
      markup = window.mxUtils?.getXml?.(svgNode) || "";
    } catch {
      markup = "";
    }
  }
  if (!markup) throw new Error(t("无法生成 SVG。", "Unable to generate SVG."));
  markup = markup.replace(/^\s*<\?xml[^>]*\?>\s*/i, "");
  markup = ensureSvgNamespaces(markup);
  let declaration = '<?xml version="1.0" encoding="UTF-8"?>';
  try {
    if (typeof window.Graph?.xmlDeclaration === "string" && window.Graph.xmlDeclaration) {
      declaration = window.Graph.xmlDeclaration;
    }
  } catch {
    // keep default declaration
  }
  return `${declaration}\n${markup}`;
}

function sanitizeSvgForRaster(svgText, dropImages) {
  try {
    const doc = new DOMParser().parseFromString(svgText, "image/svg+xml");
    if (!doc || doc.getElementsByTagName("parsererror").length) return svgText;
    const root = doc.documentElement;
    if (!root || localTag(root).toLowerCase() !== "svg") return svgText;
    const isExternal = (value) => {
      const trimmed = String(value ?? "").trim();
      return Boolean(trimmed) && !trimmed.startsWith("#") && !/^data:/i.test(trimmed);
    };
    const nodes = Array.from(root.getElementsByTagName("*"));
    for (const el of nodes) {
      if (!el || !el.parentNode) continue;
      const tag = localTag(el).toLowerCase();
      if (tag === "script") {
        el.remove();
        continue;
      }
      if (dropImages && (tag === "image" || tag === "feimage" || tag === "foreignobject")) {
        el.remove();
        continue;
      }
      for (const attr of Array.from(el.attributes || [])) {
        const name = attr.name.toLowerCase().replace(/^.*:/, "");
        if (name !== "href" && name !== "src") continue;
        if (!isExternal(attr.value)) continue;
        if (tag === "a") continue;
        if (
          tag === "image" ||
          tag === "img" ||
          tag === "feimage" ||
          tag === "use" ||
          tag === "iframe" ||
          tag === "video" ||
          tag === "audio" ||
          tag === "source" ||
          tag === "embed" ||
          tag === "object"
        ) {
          el.remove();
          break;
        }
      }
    }
    return new XMLSerializer().serializeToString(root);
  } catch {
    return svgText;
  }
}

function loadSvgImage(svgText) {
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.decoding = "async";
    img.onload = () => resolve(img);
    img.onerror = () => reject(new Error(t("SVG 渲染失败。", "SVG rasterization failed.")));
    try {
      const bytes = new TextEncoder().encode(svgText);
      let binary = "";
      const chunk = 0x8000;
      for (let index = 0; index < bytes.length; index += chunk) {
        binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunk));
      }
      img.src = `data:image/svg+xml;base64,${btoa(binary)}`;
    } catch (err) {
      reject(err);
    }
  });
}

async function drawSvgToPngBlob(svgText, backgroundColor) {
  const img = await loadSvgImage(svgText);
  const size = parseSvgSize(svgText);
  const width = size?.width || Number(img.naturalWidth) || 0;
  const height = size?.height || Number(img.naturalHeight) || 0;
  if (!(width > 0 && height > 0)) {
    throw new Error(t("SVG 尺寸无效。", "Invalid SVG dimensions."));
  }
  const dpr = Math.max(1, Number(window.devicePixelRatio) || 1);
  let scale = 2 * dpr;
  const maxDimension = 16384;
  const longest = Math.max(width, height);
  if (longest * scale > maxDimension) scale = Math.max(1, maxDimension / longest);
  const canvas = document.createElement("canvas");
  canvas.width = Math.max(1, Math.round(width * scale));
  canvas.height = Math.max(1, Math.round(height * scale));
  const ctx = canvas.getContext("2d");
  if (!ctx) throw new Error(t("无法创建画布。", "Unable to create canvas."));
  ctx.fillStyle = backgroundColor || "#ffffff";
  ctx.fillRect(0, 0, canvas.width, canvas.height);
  ctx.drawImage(img, 0, 0, canvas.width, canvas.height);
  return await new Promise((resolve, reject) => {
    try {
      canvas.toBlob((blob) => {
        if (blob) resolve(blob);
        else reject(new Error(t("PNG 编码失败。", "PNG encoding failed.")));
      }, "image/png");
    } catch (err) {
      reject(err);
    }
  });
}

async function rasterizeSvgToPng(svgText, backgroundColor) {
  const safeSvg = sanitizeSvgForRaster(svgText, false);
  try {
    return await drawSvgToPngBlob(safeSvg, backgroundColor);
  } catch (firstError) {
    const strippedSvg = sanitizeSvgForRaster(svgText, true);
    if (!strippedSvg || strippedSvg === safeSvg) throw firstError;
    try {
      return await drawSvgToPngBlob(strippedSvg, backgroundColor);
    } catch (retryError) {
      throw retryError || firstError;
    }
  }
}

function extractDocumentBaseName(doc) {
  if (!doc || typeof doc !== "object") return "";
  for (const key of ["fileName", "filename", "name", "filePath", "path", "uri", "title"]) {
    const value = doc[key];
    if (typeof value !== "string" || !value.trim()) continue;
    const leaf = value.trim().split(/[\\/]/).pop() || "";
    const stripped = leaf.replace(/\.[^.]+$/, "");
    if (stripped.trim()) return stripped;
  }
  return "";
}

export async function mountDrawioViewer(
  container,
  { text, bytes, fileType, readOnly = false, initialSheetIndex = 0, onDirty, onSaveRequest } = {},
) {
  container.innerHTML = `
    <div class="editor-root drawio-root">
      <header class="toolbar drawio-toolbar">
        <span class="badge badge-drawio">${String(fileType || "DRAWIO").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="drawio-meta" class="meta-text">0 图形</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <span data-role="drawio-hint" class="meta-text drawio-hint"></span>
        <div class="divider"></div>
        <select data-role="drawio-sheet" class="select-ctrl" title="Sheet" data-i18n-skip hidden></select>
        <div class="toolbar-group">
          <button data-act="drawio-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="drawio-fit" class="btn btn-icon icon-btn" title="适应窗口">${ICONS.fit}</button>
          <button data-act="drawio-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="drawio-zoom" class="meta-text">100%</span>
          <button data-act="drawio-zoom-reset" class="btn" title="重置缩放">100%</button>
        </div>
        <div class="toolbar-group" data-role="drawio-export-group">
          <button data-act="drawio-export-svg" class="btn" disabled>${ICONS.download} SVG</button>
          <button data-act="drawio-export-png" class="btn" disabled>${ICONS.download} PNG</button>
        </div>
        <div class="divider drawio-edit-divider" hidden></div>
        <div class="toolbar-group drawio-edit-group" data-role="drawio-edit-group" hidden>
          <button data-act="drawio-undo" class="btn btn-icon icon-btn" title="撤销 (Ctrl+Z)">${ICONS.undo}</button>
          <button data-act="drawio-redo" class="btn btn-icon icon-btn" title="重做 (Ctrl+Shift+Z)">${ICONS.redo}</button>
          <button data-act="drawio-add-rect" class="btn btn-icon icon-btn" title="添加矩形">${ICONS.shapeRect}</button>
          <button data-act="drawio-add-text" class="btn btn-icon icon-btn" title="添加文本">${ICONS.shapeText}</button>
          <button data-act="drawio-shape-ellipse" class="btn btn-icon icon-btn" title="圆 / 椭圆">${ICONS.shapeEllipse}</button>
          <button data-act="drawio-shape-rhombus" class="btn btn-icon icon-btn" title="菱形">${ICONS.shapeRhombus}</button>
          <button data-act="drawio-shape-rounded" class="btn btn-icon icon-btn" title="圆角矩形">${ICONS.shapeRect}</button>
          <button data-act="drawio-shape-rect" class="btn btn-icon icon-btn" title="直角矩形">${ICONS.shapeSharpRect}</button>
          <button data-act="drawio-connect" class="btn btn-icon icon-btn" title="连接图形">${ICONS.connect}</button>
          <button data-act="drawio-duplicate" class="btn btn-icon icon-btn" title="复制图形 (Ctrl+D)">${ICONS.duplicate}</button>
          <button data-act="drawio-rename" class="btn btn-icon icon-btn" title="编辑文字">${ICONS.mdEdit}</button>
          <button data-act="drawio-delete" class="btn btn-icon icon-btn" title="删除">${ICONS.trash}</button>
          <label class="toolbar-color" title="填充颜色"><input type="color" data-role="drawio-fill" value="#dae8fc" /></label>
          <label class="toolbar-color" title="文字颜色"><input type="color" data-role="drawio-font" value="#111827" /></label>
          <label class="toolbar-color" title="边框颜色"><input type="color" data-role="drawio-stroke" value="#6c8ebf" /></label>
          <button data-act="drawio-bold" class="btn btn-icon icon-btn" title="加粗"><b>B</b></button>
          <button data-act="drawio-italic" class="btn btn-icon icon-btn" title="斜体"><i>I</i></button>
          <input type="number" data-role="drawio-font-size" class="size-input" min="8" max="72" step="1" value="12" title="字号(pt)" />
          <button data-act="drawio-align-left" class="btn btn-icon icon-btn" title="左对齐">${ICONS.alignLeft}</button>
          <button data-act="drawio-align-center" class="btn btn-icon icon-btn" title="水平居中">${ICONS.alignCenter}</button>
          <button data-act="drawio-align-right" class="btn btn-icon icon-btn" title="右对齐">${ICONS.alignRight}</button>
          <button data-act="drawio-align-top" class="btn btn-icon icon-btn" title="顶对齐">${ICONS.valignTop}</button>
          <button data-act="drawio-align-middle" class="btn btn-icon icon-btn" title="垂直居中">${ICONS.valignMiddle}</button>
          <button data-act="drawio-align-bottom" class="btn btn-icon icon-btn" title="底对齐">${ICONS.valignBottom}</button>
          <button data-act="drawio-dist-h" class="btn btn-icon icon-btn" title="水平分布">${ICONS.distH}</button>
          <button data-act="drawio-dist-v" class="btn btn-icon icon-btn" title="垂直分布">${ICONS.distV}</button>
          <button data-act="drawio-add-page" class="btn btn-icon icon-btn" title="新增页面">${ICONS.plus}</button>
          <button data-act="drawio-dup-page" class="btn btn-icon icon-btn">${ICONS.duplicate}</button>
          <button data-act="drawio-rename-page" class="btn btn-icon icon-btn" title="重命名页面">${ICONS.mdEdit}</button>
          <button data-act="drawio-page-up" class="btn btn-icon icon-btn">${ICONS.arrowUp}</button>
          <button data-act="drawio-page-down" class="btn btn-icon icon-btn">${ICONS.arrowDown}</button>
          <button data-act="drawio-delete-page" class="btn btn-icon icon-btn" title="删除页面">${ICONS.trash}</button>
          <button data-act="drawio-save" class="btn btn-icon icon-btn" title="保存 (Ctrl+S)">${ICONS.save}</button>
        </div>
      </header>
      <div data-role="drawio-status" class="status-view drawio-status" data-state="loading">正在加载 Draw.io…</div>
      <main data-role="drawio-host" class="drawio-host" hidden data-i18n-skip></main>
    </div>
  `;

  const rootEl = container.querySelector(".drawio-root");
  const metaEl = rootEl.querySelector('[data-role="drawio-meta"]');
  const statusEl = rootEl.querySelector('[data-role="drawio-status"]');
  const hostEl = rootEl.querySelector('[data-role="drawio-host"]');
  const savePillEl = rootEl.querySelector(".save-pill");
  const hintEl = rootEl.querySelector('[data-role="drawio-hint"]');
  const sheetSelectEl = rootEl.querySelector('[data-role="drawio-sheet"]');
  const editGroupEl = rootEl.querySelector('[data-role="drawio-edit-group"]');
  const editDividerEl = rootEl.querySelector(".drawio-edit-divider");
  const fillInputEl = rootEl.querySelector('[data-role="drawio-fill"]');
  const fontInputEl = rootEl.querySelector('[data-role="drawio-font"]');
  const strokeInputEl = rootEl.querySelector('[data-role="drawio-stroke"]');
  const fontSizeInputEl = rootEl.querySelector('[data-role="drawio-font-size"]');
  const zoomEl = rootEl.querySelector('[data-role="drawio-zoom"]');
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let disposed = false;
  let editable = false;
  let pages = [];
  let pageIndex = 0;
  let originalRootIsMxfile = true;
  let originalRootAttrs = [];
  let graph = null;
  let model = null;
  let undoManager = null;
  let viewerSeq = 0;
  let connectSourceId = null;
  let clipboard = null;
  let keyListenerAttached = false;
  let initialRaf = 0;
  let activeModal = null;
  let exporting = false;
  let exportNotice = "";
  let exportNoticeTimer = 0;
  let docBaseName = "";

  const offLanguage = onLanguageChange(() => {
    if (disposed) return;
    updateToolbar();
  });

  function setSaveState(kind, label) {
    if (!savePillEl) return;
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function currentPage() {
    return pages[pageIndex] || null;
  }

  function saveCurrentModel() {
    if (graph && editable && currentPage()) currentPage().modelXml = encodeGraphModel();
  }

  function refreshPageSelect() {
    if (pages.length > 1) {
      sheetSelectEl.hidden = false;
      sheetSelectEl.textContent = "";
      for (let index = 0; index < pages.length; index++) {
        const option = document.createElement("option");
        option.value = String(index);
        option.textContent = pages[index].title;
        sheetSelectEl.appendChild(option);
      }
      sheetSelectEl.value = String(Math.min(pageIndex, pages.length - 1));
    } else {
      sheetSelectEl.hidden = true;
      sheetSelectEl.textContent = "";
    }
  }

  function closeEditorModal() {
    activeModal?.close?.();
    activeModal = null;
  }

  function openEditorModal({ title, value, onConfirm }) {
    closeEditorModal();
    const backdrop = document.createElement("div");
    backdrop.className = "editor-modal-backdrop";
    backdrop.setAttribute("data-i18n-skip", "");
    const box = document.createElement("div");
    box.className = "editor-modal";
    const titleEl = document.createElement("div");
    titleEl.className = "editor-modal-title";
    titleEl.textContent = title;
    const field = document.createElement("input");
    field.type = "text";
    field.className = "editor-modal-field";
    field.setAttribute("data-i18n-skip", "");
    field.value = value || "";
    const actions = document.createElement("div");
    actions.className = "editor-modal-actions";
    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "editor-modal-btn";
    cancelBtn.textContent = t("取消", "Cancel");
    const okBtn = document.createElement("button");
    okBtn.type = "button";
    okBtn.className = "editor-modal-btn primary";
    okBtn.textContent = t("确定", "OK");
    actions.append(cancelBtn, okBtn);
    box.append(titleEl, field, actions);
    backdrop.appendChild(box);
    const close = () => {
      backdrop.remove();
      if (activeModal?.backdrop === backdrop) activeModal = null;
    };
    const confirm = () => {
      const next = field.value;
      close();
      if (!disposed) onConfirm?.(next);
    };
    cancelBtn.addEventListener("click", close);
    okBtn.addEventListener("click", confirm);
    backdrop.addEventListener("pointerdown", (event) => {
      if (event.target === backdrop) close();
    });
    field.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.key === "Escape") {
        event.preventDefault();
        close();
      } else if (event.key === "Enter") {
        event.preventDefault();
        confirm();
      }
    });
    rootEl.appendChild(backdrop);
    activeModal = { backdrop, close };
    field.focus();
    field.select();
  }

  function openConfirmModal({ title, message, onConfirm }) {
    closeEditorModal();
    const backdrop = document.createElement("div");
    backdrop.className = "editor-modal-backdrop";
    backdrop.setAttribute("data-i18n-skip", "");
    const box = document.createElement("div");
    box.className = "editor-modal";
    const titleEl = document.createElement("div");
    titleEl.className = "editor-modal-title";
    titleEl.textContent = title;
    const messageEl = document.createElement("div");
    messageEl.className = "editor-modal-message";
    messageEl.textContent = message || "";
    const actions = document.createElement("div");
    actions.className = "editor-modal-actions";
    const cancelBtn = document.createElement("button");
    cancelBtn.type = "button";
    cancelBtn.className = "editor-modal-btn";
    cancelBtn.textContent = t("取消", "Cancel");
    const okBtn = document.createElement("button");
    okBtn.type = "button";
    okBtn.className = "editor-modal-btn primary";
    okBtn.textContent = t("删除", "Delete");
    actions.append(cancelBtn, okBtn);
    box.append(titleEl, messageEl, actions);
    backdrop.appendChild(box);
    const close = () => {
      backdrop.remove();
      if (activeModal?.backdrop === backdrop) activeModal = null;
    };
    cancelBtn.addEventListener("click", close);
    okBtn.addEventListener("click", () => {
      close();
      if (!disposed) onConfirm?.();
    });
    backdrop.addEventListener("pointerdown", (event) => {
      if (event.target === backdrop) close();
    });
    backdrop.addEventListener("keydown", (event) => {
      if (event.key === "Escape") close();
    });
    rootEl.appendChild(backdrop);
    activeModal = { backdrop, close };
    okBtn.focus();
  }

  function parseStyleColor(cell, key) {
    const match = new RegExp(`(?:^|;)${key}=([^;]+)`).exec(String(cell?.style || ""));
    const raw = match?.[1]?.trim() || "";
    if (/^#[0-9a-fA-F]{6}$/.test(raw)) return raw;
    if (/^#[0-9a-fA-F]{3}$/.test(raw)) {
      return `#${raw[1]}${raw[1]}${raw[2]}${raw[2]}${raw[3]}${raw[3]}`;
    }
    return "";
  }

  function selectableSelection(selection) {
    const cells = Array.isArray(selection) ? selection : [selection];
    return cells.filter(
      (cell) =>
        cell &&
        model &&
        !model.isLayer(cell) &&
        cell !== model.getRoot() &&
        (model.isVertex(cell) || model.isEdge(cell)),
    );
  }

  function styleOfCell(cell) {
    return cell?.getStyle?.() ?? cell?.style ?? "";
  }

  function syncColorInputs(selection) {
    const cells = selectableSelection(selection);
    const vertex = cells.find((cell) => model.isVertex(cell)) || null;
    const first = cells[0] || null;
    if (fillInputEl) {
      fillInputEl.disabled = !vertex;
      const fill = parseStyleColor(vertex, "fillColor");
      if (fill) fillInputEl.value = fill;
    }
    if (fontInputEl) {
      fontInputEl.disabled = !first;
      const font = parseStyleColor(first, "fontColor");
      if (font) fontInputEl.value = font;
    }
    if (strokeInputEl) {
      strokeInputEl.disabled = !first;
      // strokeColor may be "none"/"transparent"/a named color; keep the last hex value then.
      const stroke = parseStyleColor(first, "strokeColor");
      if (stroke) strokeInputEl.value = stroke;
    }
    if (fontSizeInputEl) {
      fontSizeInputEl.disabled = !first;
      if (first) {
        const size = fontSizeOfStyle(styleOfCell(first), 12);
        fontSizeInputEl.value = String(
          Math.min(FONT_SIZE_MAX, Math.max(FONT_SIZE_MIN, Math.round(size))),
        );
      }
    }
  }

  function encodeGraphModel() {
    if (!graph || !window.mxCodec || !window.mxUtils) return "";
    const codec = new window.mxCodec();
    const node = codec.encode(graph.getModel());
    const xml = window.mxUtils.getXml(node);
    const page = currentPage();
    if (!page?.modelAttrs || !Object.keys(page.modelAttrs).length) return xml;
    try {
      const parsed = window.mxUtils.parseXml(xml);
      const modelEl = parsed.documentElement;
      for (const [name, value] of Object.entries(page.modelAttrs)) {
        if (!modelEl.hasAttribute(name)) modelEl.setAttribute(name, value);
      }
      return window.mxUtils.getXml(modelEl);
    } catch {
      return xml;
    }
  }

  function serializeFile() {
    const page = currentPage();
    if (!page) return "";
    if (!originalRootIsMxfile) return page.modelXml || "";
    const doc = window.mxUtils.createXmlDocument();
    const mxfile = doc.createElement("mxfile");
    for (const attr of originalRootAttrs) mxfile.setAttribute(attr.name, attr.value);
    for (const p of pages) {
      const diagram = doc.createElement("diagram");
      for (const [key, value] of Object.entries(p.diagramAttrs || {})) diagram.setAttribute(key, value);
      if (p.modelXml) {
        const parsed = window.mxUtils.parseXml(p.modelXml);
        diagram.appendChild(doc.importNode(parsed.documentElement, true));
      }
      mxfile.appendChild(diagram);
    }
    return new XMLSerializer().serializeToString(mxfile);
  }

  function setExportNotice(text, duration = 0) {
    if (exportNoticeTimer) {
      clearTimeout(exportNoticeTimer);
      exportNoticeTimer = 0;
    }
    exportNotice = text || "";
    updateHint();
    if (exportNotice && duration > 0) {
      exportNoticeTimer = setTimeout(() => {
        exportNoticeTimer = 0;
        if (disposed) return;
        exportNotice = "";
        updateHint();
      }, duration);
    }
  }

  function updateHint() {
    if (!hintEl) return;
    if (exporting) {
      hintEl.textContent = t("正在导出…", "Exporting…");
      return;
    }
    if (exportNotice) {
      hintEl.textContent = exportNotice;
      return;
    }
    hintEl.textContent = connectSourceId
      ? t("点击目标图形完成连线，点击空白取消", "Select target shape to connect; click empty to cancel")
      : "";
  }

  function updateExportControls() {
    const svgBtn = qAct("drawio-export-svg");
    const pngBtn = qAct("drawio-export-png");
    if (!svgBtn && !pngBtn) return;
    const available = Boolean(getHostSaveAs());
    const ready = Boolean(graph && model && currentPage());
    const canExport = available && ready && !exporting && !disposed;
    let baseTitle = "";
    if (!available) {
      baseTitle = t("当前环境不支持导出保存", "Export is unavailable in this environment");
    } else if (exporting) {
      baseTitle = t("正在导出…", "Exporting…");
    } else if (!ready) {
      baseTitle = t("正在加载图形…", "Loading diagram…");
    }
    if (svgBtn) {
      svgBtn.disabled = !canExport;
      svgBtn.title = baseTitle || t("导出 SVG（当前页面）", "Export SVG (current page)");
    }
    if (pngBtn) {
      pngBtn.disabled = !canExport;
      pngBtn.title = baseTitle || t("导出 PNG（当前页面）", "Export PNG (current page)");
    }
  }

  async function refreshDocumentBaseName() {
    try {
      const docApi = window.orca?.document;
      if (!docApi) return;
      const direct = extractDocumentBaseName(docApi);
      if (direct) docBaseName = direct;
      if (typeof docApi.get === "function") {
        const doc = await docApi.get();
        const base = extractDocumentBaseName(doc);
        if (base) docBaseName = base;
      }
    } catch {
      // Document metadata is optional; filename falls back to "diagram".
    }
  }

  async function exportCurrentPage(kind) {
    if (disposed || exporting) return;
    if (!graph || !model || !currentPage()) return;
    const saveAs = getHostSaveAs();
    if (!saveAs) {
      updateExportControls();
      return;
    }
    exporting = true;
    setExportNotice("");
    updateToolbar();
    try {
      if (editable) {
        try {
          graph.stopEditing?.(false);
        } catch {
          // ignore pending editor shutdown errors
        }
      }
      const svgNode = createExportSvg(graph);
      const svgText = serializeExportSvg(svgNode);
      const page = currentPage();
      const extension = kind === "png" ? "png" : "svg";
      const filename = buildPageExportFilename(
        docBaseName || "diagram",
        page?.title || "",
        pageIndex + 1,
        pages.length,
        extension,
      );
      let result;
      if (kind === "png") {
        const background = resolveExportBackground(graph) || "#ffffff";
        const blob = await rasterizeSvgToPng(svgText, background);
        const data = await blob.arrayBuffer();
        result = await saveAs({ data, suggestedName: filename, mimeType: "image/png" });
      } else {
        const bytes = new TextEncoder().encode(svgText);
        const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
        result = await saveAs({ data, suggestedName: filename, mimeType: "image/svg+xml" });
      }
      if (disposed) return;
      if (result?.status === "cancelled" || result?.status === "canceled") return;
      setExportNotice(`${t("已导出", "Exported")} ${filename}`, 3500);
    } catch (err) {
      if (disposed) return;
      const code = String(err?.code || "").toLowerCase();
      if (code === "cancelled" || code === "canceled" || err?.name === "AbortError") return;
      try {
        console.error("[orca-office-studio] Draw.io export failed", err);
      } catch {
        // ignore console failures
      }
      const message = err instanceof Error ? err.message : String(err);
      setExportNotice(`${t("导出失败：", "Export failed: ")}${message}`, 6000);
    } finally {
      exporting = false;
      if (!disposed) updateToolbar();
    }
  }

  function updateToolbar() {
    updateExportControls();
    const cell = graph?.getSelectionCell?.() || null;
    const selection = graph?.getSelectionCells?.() || [];
    const selectedVertices = (selection || []).filter((item) => item && model?.isVertex(item));
    const isVertex = Boolean(cell && model?.isVertex(cell));
    const isCell = Boolean(cell && graph && model && !model.isLayer(cell) && cell !== model.getRoot());
    if (metaEl) {
      const count = countVertices(model);
      metaEl.textContent = t(
        `${count} 图形`,
        `${count} ${count === 1 ? "shape" : "shapes"}`,
      );
    }
    if (editable) {
      qAct("drawio-undo").disabled = !undoManager?.canUndo?.();
      qAct("drawio-redo").disabled = !undoManager?.canRedo?.();
      qAct("drawio-connect").disabled = !isVertex && !connectSourceId;
      qAct("drawio-connect").classList.toggle("active", Boolean(connectSourceId));
      qAct("drawio-connect").title = connectSourceId
        ? t("取消连接", "Cancel connect")
        : t("连接图形", "Connect shapes");
      qAct("drawio-duplicate").disabled = !selectedVertices.length;
      for (const preset of SHAPE_PRESETS) {
        const shapeBtn = qAct(`drawio-shape-${preset}`);
        if (!shapeBtn) continue;
        shapeBtn.disabled = !selectedVertices.length;
        const shapeActive =
          selectedVertices.length > 0 &&
          selectedVertices.every((item) => shapeOfStyle(item.style) === preset);
        shapeBtn.classList.toggle("active", shapeActive);
        shapeBtn.setAttribute("aria-pressed", shapeActive ? "true" : "false");
      }
      qAct("drawio-rename").disabled = !isCell;
      qAct("drawio-delete").disabled = !isCell;
      const alignDisabled = selectedVertices.length < 2;
      for (const name of [
        "drawio-align-left",
        "drawio-align-center",
        "drawio-align-right",
        "drawio-align-top",
        "drawio-align-middle",
        "drawio-align-bottom",
      ]) {
        qAct(name).disabled = alignDisabled;
      }
      const distDisabled = selectedVertices.length < 3;
      qAct("drawio-dist-h").disabled = distDisabled;
      qAct("drawio-dist-v").disabled = distDisabled;
      qAct("drawio-add-page").disabled = !originalRootIsMxfile;
      qAct("drawio-dup-page").disabled = !originalRootIsMxfile || !pages.length;
      qAct("drawio-dup-page").title = t("复制页面", "Duplicate page");
      qAct("drawio-rename-page").disabled = !pages.length;
      const canReorder = originalRootIsMxfile && pages.length > 1;
      qAct("drawio-page-up").disabled = !canReorder || pageIndex <= 0;
      qAct("drawio-page-up").title = t("上移页面", "Move page up");
      qAct("drawio-page-down").disabled = !canReorder || pageIndex >= pages.length - 1;
      qAct("drawio-page-down").title = t("下移页面", "Move page down");
      qAct("drawio-delete-page").disabled = !originalRootIsMxfile || pages.length <= 1;
      const firstTextCell = selectableSelection(selection)[0] || null;
      const firstFontBits = fontStyleBits(styleOfCell(firstTextCell));
      for (const [name, bit] of [
        ["drawio-bold", FONT_STYLE_BOLD],
        ["drawio-italic", FONT_STYLE_ITALIC],
      ]) {
        const button = qAct(name);
        if (!button) continue;
        button.disabled = !firstTextCell;
        const active = Boolean(firstTextCell && (firstFontBits & bit) === bit);
        button.classList.toggle("active", active);
        button.setAttribute("aria-pressed", active ? "true" : "false");
      }
      syncColorInputs(selection);
    }
    updateHint();
  }

  function alignSelection(mode) {
    if (!editable || !graph || !model || !window.mxConstants) return;
    const cells = (graph.getSelectionCells() || []).filter((cell) => cell && model.isVertex(cell));
    if (cells.length < 2) return;
    const constants = window.mxConstants;
    const map = {
      left: constants.ALIGN_LEFT,
      center: constants.ALIGN_CENTER,
      right: constants.ALIGN_RIGHT,
      top: constants.ALIGN_TOP,
      middle: constants.ALIGN_MIDDLE,
      bottom: constants.ALIGN_BOTTOM,
    };
    const align = map[mode];
    if (!align) return;
    graph.alignCells(align, cells);
  }

  function distributeSelection(horizontal) {
    if (!editable || !graph || !model) return;
    const cells = (graph.getSelectionCells() || []).filter((cell) => cell && model.isVertex(cell));
    if (cells.length < 3) return;
    graph.distributeCells(Boolean(horizontal), cells);
  }

  function applyColorStyle(styleKey, value) {
    if (!editable || !graph || !model || !styleKey || !value) return;
    const isFill = styleKey === (window.mxConstants?.STYLE_FILLCOLOR || "fillColor");
    const cells = (graph.getSelectionCells() || []).filter((cell) => {
      if (!cell || model.isLayer(cell) || cell === model.getRoot()) return false;
      return isFill ? model.isVertex(cell) : model.isVertex(cell) || model.isEdge(cell);
    });
    if (!cells.length) return;
    graph.setCellStyles(styleKey, value, cells);
  }

  function textStyleTargets() {
    return selectableSelection(graph?.getSelectionCells?.() || []);
  }

  function applyFontBit(bit) {
    if (!editable || !graph || !model) return;
    const cells = textStyleTargets();
    if (!cells.length) return;
    const firstBits = fontStyleBits(styleOfCell(cells[0]));
    const enabled = (firstBits & bit) !== bit;
    model.beginUpdate();
    try {
      for (const cell of cells) {
        const current = styleOfCell(cell);
        const next = toggleFontStyle(current, bit, enabled);
        if (next !== current) model.setStyle(cell, next);
      }
    } finally {
      model.endUpdate();
    }
    updateToolbar();
  }

  function applyFontSize() {
    if (!editable || !graph || !model || !fontSizeInputEl) return;
    const size = Number(fontSizeInputEl.value);
    const cells = textStyleTargets();
    if (!cells.length || !Number.isFinite(size)) {
      updateToolbar();
      return;
    }
    model.beginUpdate();
    try {
      for (const cell of cells) {
        const current = styleOfCell(cell);
        const next = setFontSizeStyle(current, size);
        if (next !== current) model.setStyle(cell, next);
      }
    } finally {
      model.endUpdate();
    }
    updateToolbar();
  }

  function reloadPageViewer() {
    connectSourceId = null;
    undoManager = null;
    graph = null;
    model = null;
    createViewerForPage();
    updateToolbar();
  }

  function addPage() {
    if (!editable || !originalRootIsMxfile) return;
    saveCurrentModel();
    const title = `${t("新页面", "New page")} ${pages.length + 1}`;
    const id = `page-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
    pages.push({
      title,
      modelXml: '<mxGraphModel><root><mxCell id="0"/><mxCell id="1" parent="0"/></root></mxGraphModel>',
      diagramAttrs: { id, name: title },
      modelAttrs: {},
    });
    pageIndex = pages.length - 1;
    refreshPageSelect();
    reloadPageViewer();
    onDirty?.();
  }

  function renamePage() {
    const page = currentPage();
    if (!editable || !page) return;
    openEditorModal({
      title: t("重命名页面", "Rename page"),
      value: page.title,
      onConfirm: (value) => {
        const next = String(value || "").trim();
        if (!next || next === page.title) return;
        saveCurrentModel();
        page.title = next;
        page.diagramAttrs = { ...(page.diagramAttrs || {}), name: next };
        refreshPageSelect();
        onDirty?.();
      },
    });
  }

  function removeCurrentPage() {
    if (!editable || !originalRootIsMxfile || pages.length <= 1) return;
    saveCurrentModel();
    pages.splice(pageIndex, 1);
    pageIndex = Math.min(pageIndex, pages.length - 1);
    refreshPageSelect();
    reloadPageViewer();
    onDirty?.();
  }

  function deletePage() {
    if (!editable || !originalRootIsMxfile || pages.length <= 1) return;
    const page = currentPage();
    openConfirmModal({
      title: t("删除当前页面？", "Delete current page?"),
      message: page?.title || "",
      onConfirm: removeCurrentPage,
    });
  }

  function nextDiagramId() {
    const used = new Set();
    for (const page of pages) {
      const id = page?.diagramAttrs?.id;
      if (id) used.add(String(id));
    }
    let id = "";
    do {
      id = `page-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 6)}`;
    } while (!id || used.has(id));
    return id;
  }

  function duplicateCurrentPage() {
    if (!editable || !originalRootIsMxfile || !currentPage()) return;
    commitPendingEdits();
    saveCurrentModel();
    const source = currentPage();
    const title = `${source.title || t("新页面", "New page")} (copy)`;
    let modelXml = source.modelXml || "";
    try {
      if (modelXml) {
        const doc = parseXmlDocument(modelXml);
        modelXml = serializeXml(doc.documentElement);
      }
    } catch {
      modelXml = String(source.modelXml || "");
    }
    const copy = {
      title,
      modelXml,
      diagramAttrs: { ...(source.diagramAttrs || {}), id: nextDiagramId(), name: title },
      modelAttrs: { ...(source.modelAttrs || {}) },
    };
    pages.splice(pageIndex + 1, 0, copy);
    pageIndex += 1;
    refreshPageSelect();
    reloadPageViewer();
    onDirty?.();
  }

  function moveCurrentPage(delta) {
    if (!editable || !originalRootIsMxfile || pages.length <= 1) return;
    const nextIndex = pageIndex + delta;
    if (!Number.isFinite(nextIndex) || nextIndex < 0 || nextIndex >= pages.length) return;
    commitPendingEdits();
    saveCurrentModel();
    const [page] = pages.splice(pageIndex, 1);
    pages.splice(nextIndex, 0, page);
    pageIndex = nextIndex;
    refreshPageSelect();
    updateToolbar();
    onDirty?.();
  }

  function insertEdge(sourceId, targetCell) {
    if (!graph || !model) return;
    const source = model.getCell(sourceId);
    if (!source || !targetCell || source === targetCell || !model.isVertex(targetCell)) {
      connectSourceId = null;
      updateToolbar();
      return;
    }
    model.beginUpdate();
    try {
      const edge = graph.insertEdge(
        graph.getDefaultParent(),
        nextCellId(),
        "",
        source,
        targetCell,
        "edgeStyle=orthogonalEdgeStyle;rounded=0;html=1;endArrow=classic;strokeColor=#4b5563;strokeWidth=1.5;",
      );
      graph.setSelectionCell(edge);
    } finally {
      model.endUpdate();
    }
    connectSourceId = null;
    updateToolbar();
  }

  function setupEditing() {
    if (!graph || !model) return;
    const view = graph.view;
    if (view && typeof view.addListener === "function" && window.mxEvent?.SCALE) {
      view.addListener(window.mxEvent.SCALE, () => {
        if (!disposed) updateZoomIndicator();
      });
    }
    updateZoomIndicator();
    graph.setEnabled(editable);
    if (!editable) {
      updateToolbar();
      return;
    }
    graph.setCellsEditable(true);
    graph.setCellsMovable(true);
    graph.setCellsResizable(true);
    graph.setCellsSelectable(true);
    graph.setConnectable(true);
    graph.setTooltips(false);
    graph.autoExtend = false;
    graph.allowDanglingEdges = false;

    undoManager = new window.mxUndoManager();
    const historyListener = (sender, evt) => {
      const edit = evt.getProperty("edit");
      if (edit) undoManager.undoableEditHappened(edit);
    };
    model.addListener(window.mxEvent.UNDO, historyListener);
    model.addListener(window.mxEvent.CHANGE, historyListener);
    model.addListener(window.mxEvent.CHANGE, () => {
      if (disposed) return;
      updateToolbar();
      onDirty?.();
    });
    graph.getSelectionModel().addListener(window.mxEvent.CHANGE, () => {
      if (disposed) return;
      if (connectSourceId) {
        const target = graph.getSelectionCell();
        if (target && target.id !== connectSourceId && model.isVertex(target)) {
          const sourceId = connectSourceId;
          connectSourceId = null;
          insertEdge(sourceId, target);
          return;
        }
        if (!target) {
          connectSourceId = null;
        }
      }
      updateToolbar();
    });
    updateToolbar();
  }

  function createViewerForPage() {
    const page = currentPage();
    if (!page) return;
    if (!window.GraphViewer || !window.mxEvent || !window.mxCodec || !window.mxUtils) {
      throw new Error(t("Draw.io 查看器脚本未加载。", "Draw.io viewer script is not loaded."));
    }
    const seq = ++viewerSeq;
    hostEl.textContent = "";
    const target = document.createElement("div");
    target.className = "drawio-graph";
    target.setAttribute("data-i18n-skip", "");
    target.setAttribute(
      "data-mxgraph",
      JSON.stringify({
        xml: page.modelXml,
        border: 16,
        "auto-fit": true,
        resize: true,
        center: false,
        nav: false,
        lightbox: false,
        toolbar: "",
        "dark-mode": "light",
        editable: false,
      }),
    );
    hostEl.appendChild(target);
    window.GraphViewer.createViewerForElement(target, (nextViewer) => {
      if (disposed || seq !== viewerSeq) return;
      graph = nextViewer.graph;
      model = graph.getModel();
      connectSourceId = null;
      undoManager = null;
      setupEditing();
    });
  }

  function scheduleInitialViewer() {
    const seq = viewerSeq;
    const tryAttach = () => {
      if (disposed || seq !== viewerSeq) return;
      if (!hostEl.isConnected || hostEl.offsetWidth < 10 || hostEl.offsetHeight < 10) {
        initialRaf = requestAnimationFrame(tryAttach);
        return;
      }
      initialRaf = 0;
      createViewerForPage();
    };
    initialRaf = requestAnimationFrame(tryAttach);
  }

  function styleFor(kind) {
    return kind === "text"
      ? "text;html=1;strokeColor=none;fillColor=none;align=center;verticalAlign=middle;whiteSpace=wrap;rounded=0;"
      : "rounded=1;whiteSpace=wrap;html=1;fillColor=#dae8fc;strokeColor=#6c8ebf;arcSize=12;";
  }

  function addVertex(kind) {
    if (!editable || !graph || !model) return;
    const selected = graph.getSelectionCell();
    const selectedGeo =
      selected && model.isVertex(selected) ? graph.getCellGeometry(selected) : null;
    let x = 80;
    let y = 80;
    if (selectedGeo) {
      x = Math.round(selectedGeo.x + selectedGeo.width + 32);
      y = Math.round(selectedGeo.y);
    } else {
      const cont = graph.container;
      const scale = graph.view.scale || 1;
      const translate = graph.view.translate;
      if (cont && Number.isFinite(cont.clientWidth) && cont.clientWidth > 0) {
        x = Math.round((cont.scrollLeft + cont.clientWidth / 2) / scale - translate.x - 70);
        y = Math.round((cont.scrollTop + cont.clientHeight / 2) / scale - translate.y - 35);
      }
    }
    const isText = kind === "text";
    const value = isText ? t("文本", "Text") : t("新形状", "New shape");
    let added = null;
    model.beginUpdate();
    try {
      added = graph.insertVertex(
        graph.getDefaultParent(),
        nextCellId(),
        value,
        x,
        y,
        isText ? 110 : 140,
        isText ? 40 : 70,
        styleFor(kind),
      );
      graph.setSelectionCell(added);
    } finally {
      model.endUpdate();
    }
    updateToolbar();
    return added;
  }

  function duplicateSelected() {
    if (!editable || !graph || !model) return;
    if (!window.mxCell || !window.mxGeometry || !window.mxPoint) return;
    const selection = graph.getSelectionCells() || [];
    if (!selection.some((cell) => cell && model.isVertex(cell))) return;
    const snapshot = snapshotSelectionForClipboard();
    if (!snapshot.length) return;
    const remapped = remapClipboardCells(snapshot, nextUniquePasteCellId, CLIPBOARD_PASTE_OFFSET);
    if (!remapped.length) return;
    insertClipboardSnapshots(remapped);
    updateToolbar();
  }

  function deleteSelected() {
    if (!editable || !graph || !model) return;
    const cells = (graph.getSelectionCells() || []).filter(
      (cell) => cell && !model.isLayer(cell) && cell !== model.getRoot(),
    );
    if (!cells.length) return;
    graph.removeCells(cells);
    updateToolbar();
  }

  function cellDepth(cell) {
    let depth = 0;
    let current = cell;
    while (current && model && current !== model.getRoot() && depth < 1024) {
      current = model.getParent(current);
      depth++;
    }
    return depth;
  }

  function snapshotPointForClipboard(point) {
    return point ? { x: Number(point.x) || 0, y: Number(point.y) || 0 } : null;
  }

  function snapshotGeometryForClipboard(geometry) {
    if (!geometry) return null;
    return {
      x: Number(geometry.x) || 0,
      y: Number(geometry.y) || 0,
      width: Number(geometry.width) || 0,
      height: Number(geometry.height) || 0,
      relative: Boolean(geometry.relative),
      sourcePoint: snapshotPointForClipboard(geometry.sourcePoint),
      targetPoint: snapshotPointForClipboard(geometry.targetPoint),
      points: Array.isArray(geometry.points) ? geometry.points.map(snapshotPointForClipboard) : null,
      offset: snapshotPointForClipboard(geometry.offset),
    };
  }

  function snapshotCellForClipboard(cell, kind, sourceId, targetId) {
    return {
      id: cell.id,
      kind,
      value: cloneSnapshotValue(cell.getValue?.() ?? cell.value ?? null),
      style: cell.getStyle?.() ?? cell.style ?? null,
      geometry: snapshotGeometryForClipboard(cell.getGeometry?.() ?? cell.geometry ?? null),
      parentId: model.getParent(cell)?.id ?? null,
      sourceId: kind === "edge" ? sourceId : null,
      targetId: kind === "edge" ? targetId : null,
      connectable: cell.connectable !== false,
      visible: cell.visible !== false,
      collapsed: cell.collapsed === true,
    };
  }

  function snapshotSelectionForClipboard() {
    const selection = (graph.getSelectionCells() || []).filter(
      (cell) => cell && cell !== model.getRoot() && !model.isLayer(cell),
    );
    if (!selection.length) return [];
    const seen = new Set();
    const gathered = [];
    const visit = (cell) => {
      if (!cell || seen.has(cell) || cell === model.getRoot() || model.isLayer(cell)) return;
      seen.add(cell);
      gathered.push(cell);
      const count = model.getChildCount(cell);
      for (let i = 0; i < count; i++) visit(model.getChildAt(cell, i));
    };
    for (const cell of selection) visit(cell);
    const vertices = gathered
      .filter((cell) => model.isVertex(cell))
      .sort((a, b) => cellDepth(a) - cellDepth(b));
    const vertexIds = new Set(vertices.map((cell) => cell.id));
    const cells = vertices.map((cell) => snapshotCellForClipboard(cell, "vertex", null, null));
    for (const cell of gathered) {
      if (!model.isEdge(cell)) continue;
      const source = model.getTerminal(cell, true);
      const target = model.getTerminal(cell, false);
      if (!source || !target || !vertexIds.has(source.id) || !vertexIds.has(target.id)) continue;
      cells.push(snapshotCellForClipboard(cell, "edge", source.id, target.id));
    }
    return cells;
  }

  function nextUniquePasteCellId() {
    let id = nextCellId();
    while (model?.getCell?.(id)) id = nextCellId();
    return id;
  }

  function geometryFromClipboardSnapshot(geometry) {
    if (!geometry || !window.mxGeometry || !window.mxPoint) return null;
    const toPoint = (point) =>
      point ? new window.mxPoint(Number(point.x) || 0, Number(point.y) || 0) : null;
    const result = new window.mxGeometry(
      Number(geometry.x) || 0,
      Number(geometry.y) || 0,
      Number(geometry.width) || 0,
      Number(geometry.height) || 0,
    );
    result.relative = Boolean(geometry.relative);
    if (geometry.sourcePoint) result.sourcePoint = toPoint(geometry.sourcePoint);
    if (geometry.targetPoint) result.targetPoint = toPoint(geometry.targetPoint);
    if (Array.isArray(geometry.points)) result.points = geometry.points.map(toPoint);
    if (geometry.offset) result.offset = toPoint(geometry.offset);
    return result;
  }

  function cellFromClipboardSnapshot(snapshot) {
    if (!window.mxCell) return null;
    const cell = new window.mxCell(
      snapshot.value ?? null,
      geometryFromClipboardSnapshot(snapshot.geometry),
      snapshot.style ?? null,
    );
    cell.setId(snapshot.id);
    if (snapshot.kind === "edge") cell.setEdge(true);
    else cell.setVertex(true);
    if (snapshot.connectable === false) cell.setConnectable(false);
    if (snapshot.visible === false) cell.setVisible(false);
    if (snapshot.collapsed === true) cell.setCollapsed(true);
    return cell;
  }

  function copySelection() {
    if (!editable || !graph || !model) return false;
    const snapshot = snapshotSelectionForClipboard();
    if (!snapshot.length) return false;
    clipboard = snapshot;
    updateToolbar();
    return true;
  }

  function insertClipboardSnapshots(remapped) {
    if (!graph || !model || !window.mxCell || !window.mxGeometry || !window.mxPoint) return [];
    const defaultParent = graph.getDefaultParent() || model.getRoot();
    if (!defaultParent) return [];
    const clonesById = new Map();
    const clones = [];
    connectSourceId = null;
    model.beginUpdate();
    try {
      // Add each clone only after its parent/terminal clones exist (e.g. edge labels hang off edges).
      const pending = remapped.slice();
      while (pending.length) {
        const index = pending.findIndex((snapshot) => {
          if (snapshot.parentId && !clonesById.has(snapshot.parentId)) return false;
          if (snapshot.kind === "edge") {
            if (snapshot.sourceId && !clonesById.has(snapshot.sourceId)) return false;
            if (snapshot.targetId && !clonesById.has(snapshot.targetId)) return false;
          }
          return true;
        });
        if (index < 0) break;
        const [snapshot] = pending.splice(index, 1);
        const cell = cellFromClipboardSnapshot(snapshot);
        if (!cell) continue;
        const mappedParent = snapshot.parentId ? clonesById.get(snapshot.parentId) : null;
        const parent = mappedParent || defaultParent;
        model.add(parent, cell, model.getChildCount(parent));
        clonesById.set(snapshot.id, cell);
        clones.push(cell);
        if (snapshot.kind === "edge") {
          const source = snapshot.sourceId ? clonesById.get(snapshot.sourceId) : null;
          const target = snapshot.targetId ? clonesById.get(snapshot.targetId) : null;
          if (source) model.setTerminal(cell, source, true);
          if (target) model.setTerminal(cell, target, false);
        }
      }
      if (clones.length) graph.setSelectionCells(clones);
    } finally {
      model.endUpdate();
    }
    return clones;
  }

  function pasteClipboard() {
    if (!editable || !graph || !model || !clipboard?.length) return false;
    if (!window.mxCell || !window.mxGeometry || !window.mxPoint) return false;
    const remapped = remapClipboardCells(clipboard, nextUniquePasteCellId, CLIPBOARD_PASTE_OFFSET);
    if (!remapped.length) return false;
    const clones = insertClipboardSnapshots(remapped);
    updateToolbar();
    return clones.length > 0;
  }

  function applyShapePreset(preset) {
    if (!editable || !graph || !model || !SHAPE_PRESETS.includes(preset)) return;
    const cells = (graph.getSelectionCells() || []).filter(
      (cell) => cell && model.isVertex(cell) && !model.isLayer(cell),
    );
    if (cells.length) {
      model.beginUpdate();
      try {
        for (const cell of cells) {
          const current = cell.getStyle?.() ?? cell.style ?? "";
          const next = rewriteVertexShape(current, preset);
          if (next !== current) model.setStyle(cell, next);
        }
      } finally {
        model.endUpdate();
      }
    }
    updateToolbar();
  }

  function renameSelected() {
    if (!editable || !graph || !model) return;
    const cell = graph.getSelectionCell();
    if (!cell || model.isLayer(cell) || cell === model.getRoot()) return;
    graph.startEditingAtCell(cell);
  }

  function connectSelected() {
    if (!editable || !graph || !model) return;
    const cell = graph.getSelectionCell();
    if (!cell || !model.isVertex(cell)) return;
    connectSourceId = connectSourceId === cell.id ? null : cell.id;
    updateToolbar();
  }

  function undo() {
    if (!undoManager) return;
    undoManager.undo();
    graph?.refresh?.();
    updateToolbar();
    onDirty?.();
  }

  function redo() {
    if (!undoManager) return;
    undoManager.redo();
    graph?.refresh?.();
    updateToolbar();
    onDirty?.();
  }

  function updateZoomIndicator() {
    if (!zoomEl) return;
    const scale = Number(graph?.view?.scale);
    const percent = Number.isFinite(scale) && scale > 0 ? Math.round(scale * 100) : 100;
    zoomEl.textContent = `${percent}%`;
  }

  function zoomIn() {
    graph?.zoomIn?.();
    updateZoomIndicator();
  }

  function zoomOut() {
    graph?.zoomOut?.();
    updateZoomIndicator();
  }

  function zoomReset() {
    if (graph?.zoomTo) graph.zoomTo(1);
    updateZoomIndicator();
  }

  function fitView() {
    if (!graph) return;
    if (graph.initialViewState) {
      graph.view.scaleAndTranslate(
        graph.initialViewState.scale,
        graph.initialViewState.translate.x,
        graph.initialViewState.translate.y,
      );
    } else {
      graph.fit?.();
    }
    updateZoomIndicator();
  }

  function commitPendingEdits() {
    if (graph && editable) {
      graph.stopEditing?.(false);
    }
  }

  function exportText() {
    if (graph && editable) {
      graph.stopEditing?.(false);
      saveCurrentModel();
    }
    return serializeFile();
  }

  function onKeyDown(event) {
    if (!editable || disposed) return;
    const target = event.target;
    const typing =
      target instanceof HTMLInputElement ||
      target instanceof HTMLTextAreaElement ||
      target instanceof HTMLSelectElement ||
      Boolean(target?.isContentEditable);
    const mod = event.ctrlKey || event.metaKey;
    const key = String(event.key || "").toLowerCase();
    if (mod && key === "s") {
      // Orca's save shortcut emits editor.flush, which commits and syncs.
      return;
    } else if (mod && key === "z" && !typing) {
      event.preventDefault();
      if (event.shiftKey) redo();
      else undo();
    } else if (mod && key === "y" && !typing) {
      event.preventDefault();
      redo();
    } else if (mod && key === "d" && !typing) {
      event.preventDefault();
      duplicateSelected();
    } else if (mod && key === "c" && !typing) {
      if (copySelection()) event.preventDefault();
    } else if (mod && key === "v" && !typing && !event.repeat) {
      if (pasteClipboard()) event.preventDefault();
    } else if ((key === "delete" || key === "backspace") && !typing) {
      event.preventDefault();
      deleteSelected();
    } else if (key === "f2" && !typing) {
      event.preventDefault();
      renameSelected();
    } else if (key === "escape" && connectSourceId) {
      connectSourceId = null;
      updateToolbar();
    }
  }

  qAct("drawio-zoom-out").addEventListener("click", zoomOut);
  qAct("drawio-zoom-in").addEventListener("click", zoomIn);
  qAct("drawio-zoom-reset").addEventListener("click", zoomReset);
  qAct("drawio-fit").addEventListener("click", fitView);
  qAct("drawio-undo").addEventListener("click", undo);
  qAct("drawio-redo").addEventListener("click", redo);
  qAct("drawio-add-rect").addEventListener("click", () => addVertex("rect"));
  qAct("drawio-add-text").addEventListener("click", () => addVertex("text"));
  qAct("drawio-connect").addEventListener("click", connectSelected);
  for (const preset of SHAPE_PRESETS) {
    qAct(`drawio-shape-${preset}`)?.addEventListener("click", () => applyShapePreset(preset));
  }
  qAct("drawio-duplicate").addEventListener("click", duplicateSelected);
  qAct("drawio-rename").addEventListener("click", renameSelected);
  qAct("drawio-delete").addEventListener("click", deleteSelected);
  qAct("drawio-bold").addEventListener("click", () => applyFontBit(FONT_STYLE_BOLD));
  qAct("drawio-italic").addEventListener("click", () => applyFontBit(FONT_STYLE_ITALIC));
  fontSizeInputEl?.addEventListener("change", applyFontSize);
  qAct("drawio-align-left").addEventListener("click", () => alignSelection("left"));
  qAct("drawio-align-center").addEventListener("click", () => alignSelection("center"));
  qAct("drawio-align-right").addEventListener("click", () => alignSelection("right"));
  qAct("drawio-align-top").addEventListener("click", () => alignSelection("top"));
  qAct("drawio-align-middle").addEventListener("click", () => alignSelection("middle"));
  qAct("drawio-align-bottom").addEventListener("click", () => alignSelection("bottom"));
  qAct("drawio-dist-h").addEventListener("click", () => distributeSelection(true));
  qAct("drawio-dist-v").addEventListener("click", () => distributeSelection(false));
  qAct("drawio-add-page").addEventListener("click", () => addPage());
  qAct("drawio-rename-page").addEventListener("click", () => renamePage());
  qAct("drawio-delete-page").addEventListener("click", () => deletePage());
  qAct("drawio-dup-page").addEventListener("click", () => duplicateCurrentPage());
  qAct("drawio-page-up").addEventListener("click", () => moveCurrentPage(-1));
  qAct("drawio-page-down").addEventListener("click", () => moveCurrentPage(1));
  qAct("drawio-export-svg").addEventListener("click", () => void exportCurrentPage("svg"));
  qAct("drawio-export-png").addEventListener("click", () => void exportCurrentPage("png"));
  fillInputEl?.addEventListener("change", () => {
    applyColorStyle(window.mxConstants?.STYLE_FILLCOLOR || "fillColor", fillInputEl.value);
  });
  fontInputEl?.addEventListener("change", () => {
    applyColorStyle(window.mxConstants?.STYLE_FONTCOLOR || "fontColor", fontInputEl.value);
  });
  strokeInputEl?.addEventListener("change", () => {
    applyColorStyle(window.mxConstants?.STYLE_STROKECOLOR || "strokeColor", strokeInputEl.value);
  });
  qAct("drawio-save").addEventListener("click", () => {
    commitPendingEdits();
    onSaveRequest?.();
  });
  sheetSelectEl.addEventListener("change", () => {
    const nextIndex = Math.min(Math.max(0, Number(sheetSelectEl.value) || 0), pages.length - 1);
    if (nextIndex === pageIndex) return;
    saveCurrentModel();
    pageIndex = nextIndex;
    reloadPageViewer();
  });

  updateExportControls();
  void refreshDocumentBaseName();

  let editor;
  try {
    const xmlText =
      typeof text === "string"
        ? text
        : new TextDecoder("utf-8").decode(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    const doc = parseXmlDocument(xmlText);
    const root = doc.documentElement;
    const rootTag = localTag(root);
    originalRootIsMxfile = rootTag === "mxfile";
    if (originalRootIsMxfile) {
      originalRootAttrs = Array.from(root.attributes || [])
        .filter((a) => a.name !== "compressed")
        .map((a) => ({ name: a.name, value: a.value }));
      const diagrams = childEls(root, "diagram");
      for (let index = 0; index < diagrams.length; index++) {
        const diagramEl = diagrams[index];
        const modelEl = await extractModelElement(diagramEl);
        if (!modelEl) continue;
        const diagramAttrs = {};
        for (const attr of Array.from(diagramEl.attributes || [])) diagramAttrs[attr.name] = attr.value;
        const modelAttrs = {};
        for (const attr of Array.from(modelEl.attributes || [])) modelAttrs[attr.name] = attr.value;
        pages.push({
          title: diagramEl.getAttribute("name") || `Page ${index + 1}`,
          modelXml: serializeXml(modelEl),
          diagramAttrs,
          modelAttrs,
        });
      }
    } else if (rootTag === "mxGraphModel") {
      const modelAttrs = {};
      for (const attr of Array.from(root.attributes || [])) modelAttrs[attr.name] = attr.value;
      pages.push({ title: "Page 1", modelXml: serializeXml(root), diagramAttrs: {}, modelAttrs });
    } else {
      const modelEl = await extractModelElement(root);
      if (modelEl) {
        const modelAttrs = {};
        for (const attr of Array.from(modelEl.attributes || [])) modelAttrs[attr.name] = attr.value;
        pages.push({ title: "Page 1", modelXml: serializeXml(modelEl), diagramAttrs: {}, modelAttrs });
      }
    }
    if (!pages.length) throw new Error(t("未找到图形内容", "No diagram content found"));
    if (disposed) {
      return {
        kind: "drawio",
        getState: () => ({}),
        setSaveState,
        commitPendingEdits() {},
        exportText: () => "",
        dispose() {},
      };
    }
    editable = !readOnly;
    pageIndex = Math.min(Math.max(0, initialSheetIndex || 0), pages.length - 1);
    if (editable) {
      editGroupEl.hidden = false;
      editGroupEl.style.display = "";
      editDividerEl.hidden = false;
      editDividerEl.style.display = "";
      savePillEl.textContent = t("已保存", "Saved");
    } else {
      savePillEl.textContent = t("只读", "Read-only");
    }
    refreshPageSelect();
    statusEl.hidden = true;
    hostEl.hidden = false;
    updateToolbar();
    scheduleInitialViewer();
    if (editable && typeof window !== "undefined") {
      window.addEventListener("keydown", onKeyDown);
      keyListenerAttached = true;
    }
    editor = {
      kind: "drawio",
      getState: () => ({ sheetIndex: pageIndex }),
      setSaveState,
      commitPendingEdits,
      exportText,
      dispose: () => {
        disposed = true;
        offLanguage();
        closeEditorModal();
        cancelAnimationFrame(initialRaf);
        if (exportNoticeTimer) {
          clearTimeout(exportNoticeTimer);
          exportNoticeTimer = 0;
        }
        if (keyListenerAttached) window.removeEventListener("keydown", onKeyDown);
        viewerSeq++;
        clipboard = null;
        connectSourceId = null;
        graph = null;
        model = null;
        undoManager = null;
        rootEl.remove();
      },
    };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    statusEl.dataset.state = "error";
    statusEl.textContent = `${t("无法打开 Draw.io 文件。", "Unable to open Draw.io file.")}\n${message}`;
    editor = {
      kind: "drawio",
      getState: () => ({}),
      setSaveState,
      commitPendingEdits() {},
      exportText: () => "",
      dispose: () => {
        disposed = true;
        offLanguage();
        closeEditorModal();
        rootEl.remove();
      },
    };
  }
  return editor;
}
