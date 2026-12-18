/**
 * Read-only draw.io (.drawio) diagram viewer for Orca custom editor frames.
 * Supports uncompressed and deflate+base64 compressed pages, basic vertex/edge shapes and labels.
 */

import { ICONS } from "./icons.mjs";
import { t } from "./i18n.mjs";

function localTag(el) {
  return String(el.localName || el.nodeName || "").replace(/^.*:/, "");
}

function childEls(el, tag) {
  return Array.from(el.children || []).filter((child) => !tag || localTag(child) === tag);
}

function escapeXml(value) {
  return String(value ?? "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

function safeColor(value, fallback) {
  const color = String(value ?? "").trim();
  if (!color) return fallback;
  if (color === "none" || color === "transparent") return "none";
  if (/^#[0-9a-fA-F]{3,8}$/.test(color)) return color;
  if (/^rgba?\(\s*[\d.\s,%]+\)$/i.test(color)) return color;
  if (/^[a-zA-Z]{3,20}$/.test(color)) return color;
  return fallback;
}

function parseStyle(styleText) {
  const style = {};
  for (const part of String(styleText || "").split(";")) {
    const trimmed = part.trim();
    if (!trimmed) continue;
    const eq = trimmed.indexOf("=");
    if (eq === -1) style[trimmed] = "1";
    else style[trimmed.slice(0, eq)] = trimmed.slice(eq + 1);
  }
  return style;
}

function flag(style, key) {
  const value = style[key];
  return value === "1" || value === "true" || value === "";
}

function plainLabel(value) {
  return String(value ?? "")
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/div>\s*<div[^>]*>/gi, "\n")
    .replace(/<[^>]*>/g, "")
    .replace(/&nbsp;/gi, " ")
    .replace(/&amp;/gi, "&")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/g, "'")
    .trim();
}

function charWidth(ch, fontSize) {
  return /[\u1100-\u11ff\u2e80-\u9fff\uac00-\ud7af\uf900-\ufaff\uff00-\uffef]/.test(ch)
    ? fontSize
    : fontSize * 0.58;
}

function wrapLabel(text, maxWidth, fontSize) {
  const result = [];
  for (const rawLine of text.split("\n")) {
    if (!rawLine) {
      result.push("");
      continue;
    }
    let line = "";
    let width = 0;
    for (const ch of rawLine) {
      const w = charWidth(ch, fontSize);
      if (line && width + w > maxWidth) {
        result.push(line);
        line = ch;
        width = w;
      } else {
        line += ch;
        width += w;
      }
    }
    result.push(line);
  }
  return result.slice(0, 12);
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

function parseXmlDocument(text) {
  const doc = new DOMParser().parseFromString(text, "application/xml");
  if (doc.getElementsByTagName("parsererror").length) throw new Error("Invalid draw.io XML");
  return doc;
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

function buildPage(modelEl) {
  const cells = Array.from(modelEl.getElementsByTagName("*")).filter((el) => localTag(el) === "mxCell");
  const vertices = new Map();
  const edges = [];

  for (const cell of cells) {
    const id = cell.getAttribute("id") || "";
    const parent = cell.getAttribute("parent") || "";
    const value = cell.getAttribute("value") || "";
    const style = parseStyle(cell.getAttribute("style") || "");
    const isVertex = cell.getAttribute("vertex") === "1";
    const isEdge = cell.getAttribute("edge") === "1";
    if (isVertex) {
      const geometry = childEls(cell, "mxGeometry")[0];
      if (!geometry) continue;
      const x = Number(geometry.getAttribute("x")) || 0;
      const y = Number(geometry.getAttribute("y")) || 0;
      const w = Math.max(1, Number(geometry.getAttribute("width")) || 0);
      const h = Math.max(1, Number(geometry.getAttribute("height")) || 0);
      vertices.set(id, { id, parent, value, style, x, y, w, h, absX: x, absY: y });
    } else if (isEdge) {
      const geometry = childEls(cell, "mxGeometry")[0];
      const points = [];
      let sourcePoint = null;
      let targetPoint = null;
      if (geometry) {
        for (const child of Array.from(geometry.children || [])) {
          if (localTag(child) === "Array" && child.getAttribute("as") === "points") {
            for (const pt of childEls(child, "mxPoint")) {
              points.push({ x: Number(pt.getAttribute("x")) || 0, y: Number(pt.getAttribute("y")) || 0 });
            }
          } else if (localTag(child) === "mxPoint") {
            const as = child.getAttribute("as");
            const pt = { x: Number(child.getAttribute("x")) || 0, y: Number(child.getAttribute("y")) || 0 };
            if (as === "sourcePoint") sourcePoint = pt;
            else if (as === "targetPoint") targetPoint = pt;
          }
        }
      }
      edges.push({
        id,
        parent,
        value,
        style,
        source: cell.getAttribute("source") || "",
        target: cell.getAttribute("target") || "",
        points,
        sourcePoint,
        targetPoint,
      });
    }
  }

  const resolving = new Set();
  const resolveAbs = (id) => {
    const v = vertices.get(id);
    if (!v) return { x: 0, y: 0 };
    if (v._abs) return { x: v.absX, y: v.absY };
    if (resolving.has(id)) return { x: v.x, y: v.y };
    resolving.add(id);
    const parentV = v.parent && vertices.get(v.parent) ? resolveAbs(v.parent) : { x: 0, y: 0 };
    v.absX = parentV.x + v.x;
    v.absY = parentV.y + v.y;
    v._abs = true;
    resolving.delete(id);
    return { x: v.absX, y: v.absY };
  };
  for (const id of vertices.keys()) resolveAbs(id);
  for (const v of vertices.values()) {
    v.x = v.absX;
    v.y = v.absY;
  }

  return { vertices, edges };
}

function boxAnchor(vertex, towardX, towardY) {
  const cx = vertex.x + vertex.w / 2;
  const cy = vertex.y + vertex.h / 2;
  const dx = towardX - cx;
  const dy = towardY - cy;
  if (!dx && !dy) return { x: cx, y: cy };
  const sx = dx !== 0 ? vertex.w / 2 / Math.abs(dx) : Infinity;
  const sy = dy !== 0 ? vertex.h / 2 / Math.abs(dy) : Infinity;
  const scale = Math.min(sx, sy, 1);
  return { x: cx + dx * scale, y: cy + dy * scale };
}

function styleAnchor(vertex, style, prefix, towardX, towardY) {
  const ex = Number.parseFloat(style[`${prefix}X`]);
  const ey = Number.parseFloat(style[`${prefix}Y`]);
  if (Number.isFinite(ex) && Number.isFinite(ey)) {
    return { x: vertex.x + vertex.w * ex, y: vertex.y + vertex.h * ey };
  }
  return boxAnchor(vertex, towardX, towardY);
}

function renderLabelLines(value, maxWidth, fontSize) {
  const label = plainLabel(value);
  if (!label) return [];
  return wrapLabel(label, maxWidth, fontSize);
}

function buildSvg(page) {
  const { vertices, edges } = page;
  const parts = [];
  const edgeGeometry = [];

  for (const edge of edges) {
    const style = edge.style;
    const source = edge.source ? vertices.get(edge.source) : null;
    const target = edge.target ? vertices.get(edge.target) : null;
    const sourcePoint = source
      ? { x: source.x + source.w / 2, y: source.y + source.h / 2 }
      : edge.sourcePoint || edge.points[0] || null;
    const targetPoint = target
      ? { x: target.x + target.w / 2, y: target.y + target.h / 2 }
      : edge.targetPoint || edge.points[edge.points.length - 1] || null;
    if (!sourcePoint || !targetPoint) continue;
    const firstToward = edge.points[0] || targetPoint;
    const lastToward = edge.points[edge.points.length - 1] || sourcePoint;
    const start = source
      ? styleAnchor(source, style, "exit", firstToward.x, firstToward.y)
      : sourcePoint;
    const end = target ? styleAnchor(target, style, "entry", lastToward.x, lastToward.y) : targetPoint;
    const pts = [start, ...edge.points, end];
    const color = safeColor(style.strokeColor, "#4b5563");
    const width = Math.max(1, Number.parseFloat(style.strokeWidth) || 1.5);
    const dashed = flag(style, "dashed") ? ' stroke-dasharray="6 4"' : "";
    const opacity = Math.max(0, Math.min(1, (Number.parseFloat(style.opacity ?? "100") || 100) / 100));
    const d = pts.map((p, i) => `${i === 0 ? "M" : "L"} ${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join(" ");
    parts.push(`<path d="${d}" fill="none" stroke="${color}" stroke-width="${width}" stroke-linejoin="round" stroke-linecap="round" opacity="${opacity}"${dashed}/>`);
    if (style.endArrow !== "none" && style.endFill !== "0") {
      const a = edge.points.length ? end : targetPoint;
      const prev = edge.points.length ? edge.points[edge.points.length - 1] : start;
      const angle = Math.atan2(a.y - prev.y, a.x - prev.x);
      const size = 9 + width * 2;
      const p1 = `${(a.x + Math.cos(angle + Math.PI * 0.82) * size).toFixed(1)},${(a.y + Math.sin(angle + Math.PI * 0.82) * size).toFixed(1)}`;
      const p2 = `${(a.x + Math.cos(angle - Math.PI * 0.82) * size).toFixed(1)},${(a.y + Math.sin(angle - Math.PI * 0.82) * size).toFixed(1)}`;
      parts.push(`<polygon points="${a.x.toFixed(1)},${a.y.toFixed(1)} ${p1} ${p2}" fill="${color}" opacity="${opacity}"/>`);
    }
    const label = plainLabel(edge.value);
    if (label) {
      const mid = edge.points.length ? edge.points[Math.floor(edge.points.length / 2)] : { x: (start.x + end.x) / 2, y: (start.y + end.y) / 2 };
      const fontSize = Number.parseFloat(style.fontSize) || 11;
      const lines = label.split("\n");
      const lineHeight = fontSize * 1.25;
      const tspans = lines
        .map((line, i) => `<tspan x="${mid.x.toFixed(1)}" ${i === 0 ? `y="${(mid.y - (lines.length - 1) * lineHeight / 2 + fontSize * 0.35).toFixed(1)}"` : `dy="${lineHeight}"`}>${escapeXml(line)}</tspan>`)
        .join("");
      parts.push(`<text text-anchor="middle" font-size="${fontSize}" fill="${safeColor(style.fontColor, "#374151")}" font-family="Segoe UI, sans-serif">${tspans}</text>`);
    }
    edgeGeometry.push(start, end, ...edge.points);
  }

  for (const vertex of vertices.values()) {
    const style = vertex.style;
    const textOnly = flag(style, "text");
    const fillColor = safeColor(style.fillColor, "#ffffff");
    const strokeColor = safeColor(style.strokeColor, "#4b5563");
    const hasFill = !textOnly && fillColor !== "none";
    const hasStroke = !textOnly && strokeColor !== "none";
    const strokeWidth = Math.max(1, Number.parseFloat(style.strokeWidth) || 1.4);
    const opacity = Math.max(0, Math.min(1, (Number.parseFloat(style.opacity ?? "100") || 100) / 100));
    const dash = flag(style, "dashed") ? ' stroke-dasharray="6 4"' : "";
    const fillOpacity = Number.parseFloat(style.fillOpacity);
    const fillAttr = hasFill ? `fill="${fillColor}"${Number.isFinite(fillOpacity) ? ` fill-opacity="${Math.max(0, Math.min(1, fillOpacity))}"` : ""}` : 'fill="none"';
    const strokeAttr = hasStroke ? `stroke="${strokeColor}" stroke-width="${strokeWidth}"${dash}` : 'stroke="none"';
    const x = vertex.x;
    const y = vertex.y;
    const w = vertex.w;
    const h = vertex.h;

    if (!textOnly) {
      if (flag(style, "ellipse") || style.shape === "ellipse") {
        parts.push(`<ellipse cx="${(x + w / 2).toFixed(1)}" cy="${(y + h / 2).toFixed(1)}" rx="${(w / 2).toFixed(1)}" ry="${(h / 2).toFixed(1)}" ${fillAttr} ${strokeAttr} opacity="${opacity}"/>`);
      } else if (flag(style, "rhombus") || style.shape === "rhombus") {
        parts.push(`<polygon points="${(x + w / 2).toFixed(1)},${y.toFixed(1)} ${(x + w).toFixed(1)},${(y + h / 2).toFixed(1)} ${(x + w / 2).toFixed(1)},${(y + h).toFixed(1)} ${x.toFixed(1)},${(y + h / 2).toFixed(1)}" ${fillAttr} ${strokeAttr} opacity="${opacity}"/>`);
      } else {
        const rounded = (flag(style, "rounded") || style.rounded === "1" || style.shape === "label" || style.shape === "note") ? Math.min(w, h) * 0.16 : 0;
        parts.push(`<rect x="${x.toFixed(1)}" y="${y.toFixed(1)}" width="${w.toFixed(1)}" height="${h.toFixed(1)}" rx="${rounded.toFixed(1)}" ${fillAttr} ${strokeAttr} opacity="${opacity}"/>`);
      }
      if (style.shape === "cylinder" || style.shape === "cylinder3") {
        const ry = Math.min(h * 0.16, 14);
        parts.push(`<ellipse cx="${(x + w / 2).toFixed(1)}" cy="${(y + ry).toFixed(1)}" rx="${(w / 2).toFixed(1)}" ry="${ry.toFixed(1)}" ${fillAttr} ${strokeAttr}/>`);
        parts.push(`<path d="M ${x.toFixed(1)} ${(y + ry).toFixed(1)} V ${(y + h - ry).toFixed(1)} A ${(w / 2).toFixed(1)} ${ry.toFixed(1)} 0 0 0 ${(x + w).toFixed(1)} ${(y + h - ry).toFixed(1)} V ${(y + ry).toFixed(1)}" ${fillAttr} ${strokeAttr}/>`);
      }
    }

    const fontSize = Math.max(8, Number.parseFloat(style.fontSize) || 12);
    const lines = renderLabelLines(vertex.value, Math.max(20, w - 12), fontSize);
    if (lines.length) {
      const lineHeight = fontSize * 1.25;
      const align = style.align === "left" ? "start" : style.align === "right" ? "end" : "middle";
      const tx = align === "start" ? x + 6 : align === "end" ? x + w - 6 : x + w / 2;
      const vAlign = style.verticalAlign;
      const totalHeight = lines.length * lineHeight;
      let firstBaseline;
      if (vAlign === "top") firstBaseline = y + 4 + fontSize;
      else if (vAlign === "bottom") firstBaseline = y + h - 4 - totalHeight + fontSize;
      else firstBaseline = y + h / 2 - totalHeight / 2 + fontSize * 0.82;
      const tspans = lines
        .map((line, i) => `<tspan x="${tx.toFixed(1)}" ${i === 0 ? `y="${firstBaseline.toFixed(1)}"` : `dy="${lineHeight}"`}>${escapeXml(line)}</tspan>`)
        .join("");
      parts.push(
        `<text text-anchor="${align}" font-size="${fontSize}" font-family="Segoe UI, 'Microsoft YaHei', sans-serif" fill="${safeColor(style.fontColor, "#111827")}" opacity="${opacity}">${tspans}</text>`,
      );
    }
    edgeGeometry.push({ x, y }, { x: x + w, y: y + h });
  }

  let minX = Infinity;
  let minY = Infinity;
  let maxX = -Infinity;
  let maxY = -Infinity;
  for (const p of edgeGeometry) {
    minX = Math.min(minX, p.x);
    minY = Math.min(minY, p.y);
    maxX = Math.max(maxX, p.x);
    maxY = Math.max(maxY, p.y);
  }
  for (const v of vertices.values()) {
    minX = Math.min(minX, v.x);
    minY = Math.min(minY, v.y);
    maxX = Math.max(maxX, v.x + v.w);
    maxY = Math.max(maxY, v.y + v.h);
  }
  if (!Number.isFinite(minX)) {
    minX = 0;
    minY = 0;
    maxX = 400;
    maxY = 300;
  }
  const padding = 32;
  const width = Math.ceil(maxX - minX + padding * 2);
  const height = Math.ceil(maxY - minY + padding * 2);
  const ox = padding - minX;
  const oy = padding - minY;
  const inner = parts.join("");
  const wrapped = `<g transform="translate(${ox.toFixed(1)} ${oy.toFixed(1)})">${inner}</g>`;
  return {
    width,
    height,
    svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${width}" height="${height}" viewBox="0 0 ${width} ${height}">${wrapped}</svg>`,
    shapeCount: vertices.size,
  };
}

export async function mountDrawioViewer(container, { text, bytes, fileType, initialSheetIndex = 0 }) {
  container.innerHTML = `
    <div class="editor-root drawio-root">
      <header class="toolbar drawio-toolbar">
        <span class="badge badge-drawio">${String(fileType || "DRAWIO").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="drawio-meta" class="meta-text">0 图形</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <div class="divider"></div>
        <select data-role="drawio-sheet" class="select-ctrl" title="Sheet" data-i18n-skip hidden></select>
        <div class="toolbar-group">
          <button data-act="drawio-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="drawio-fit" class="btn btn-icon icon-btn" title="适应窗口">${ICONS.fit}</button>
          <button data-act="drawio-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="drawio-zoom" class="meta-text">100%</span>
        </div>
      </header>
      <div data-role="drawio-status" class="status-view drawio-status" data-state="loading">正在加载 Draw.io…</div>
      <main data-role="drawio-viewport" class="drawio-viewport" hidden data-i18n-skip>
        <div data-role="drawio-scaler" class="drawio-scaler">
          <div data-role="drawio-canvas" class="drawio-canvas"></div>
        </div>
      </main>
    </div>
  `;

  const rootEl = container.querySelector(".drawio-root");
  const metaEl = rootEl.querySelector('[data-role="drawio-meta"]');
  const zoomEl = rootEl.querySelector('[data-role="drawio-zoom"]');
  const statusEl = rootEl.querySelector('[data-role="drawio-status"]');
  const viewportEl = rootEl.querySelector('[data-role="drawio-viewport"]');
  const scalerEl = rootEl.querySelector('[data-role="drawio-scaler"]');
  const canvasEl = rootEl.querySelector('[data-role="drawio-canvas"]');
  const savePillEl = rootEl.querySelector(".save-pill");
  const sheetSelectEl = rootEl.querySelector('[data-role="drawio-sheet"]');
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let disposed = false;
  let pages = [];
  let pageIndex = 0;
  let zoom = 1;
  let userZoomed = false;
  let mapWidth = 400;
  let mapHeight = 300;
  let resizeObserver = null;
  let fitFrame = 0;

  function setSaveState(kind, label) {
    if (!savePillEl) return;
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function applyZoom() {
    const scaledW = Math.max(1, Math.round(mapWidth * zoom));
    const scaledH = Math.max(1, Math.round(mapHeight * zoom));
    scalerEl.style.width = `${scaledW}px`;
    scalerEl.style.height = `${scaledH}px`;
    canvasEl.style.transform = `scale(${zoom})`;
    const viewportW = viewportEl.clientWidth || 0;
    const left = viewportW > scaledW ? Math.floor((viewportW - scaledW) / 2) : 0;
    scalerEl.style.marginLeft = `${Math.max(12, left)}px`;
    scalerEl.style.marginTop = "12px";
    zoomEl.textContent = `${Math.round(zoom * 100)}%`;
  }

  function fitToView() {
    const viewportW = viewportEl.clientWidth;
    const viewportH = viewportEl.clientHeight;
    if (viewportW < 20 || viewportH < 20) return;
    const availableW = Math.max(120, viewportW - 24);
    const availableH = Math.max(120, viewportH - 24);
    zoom = Math.max(0.15, Math.min(1.25, availableW / Math.max(1, mapWidth), availableH / Math.max(1, mapHeight)));
    userZoomed = false;
    applyZoom();
  }

  function setZoom(next) {
    zoom = Math.min(4, Math.max(0.1, next));
    userZoomed = true;
    applyZoom();
  }

  function renderPage() {
    const page = pages[pageIndex];
    if (!page) return;
    const model = buildPage(page.model);
    const rendered = buildSvg(model);
    mapWidth = rendered.width;
    mapHeight = rendered.height;
    canvasEl.style.width = `${mapWidth}px`;
    canvasEl.style.height = `${mapHeight}px`;
    canvasEl.innerHTML = rendered.svg;
    metaEl.textContent = t(
      `${rendered.shapeCount} 图形`,
      `${rendered.shapeCount} ${rendered.shapeCount === 1 ? "shape" : "shapes"}`,
    );
    applyZoom();
  }

  qAct("drawio-zoom-out").addEventListener("click", () => setZoom(zoom / 1.2));
  qAct("drawio-zoom-in").addEventListener("click", () => setZoom(zoom * 1.2));
  qAct("drawio-fit").addEventListener("click", () => fitToView());
  sheetSelectEl.addEventListener("change", () => {
    pageIndex = Math.min(Math.max(0, Number(sheetSelectEl.value) || 0), pages.length - 1);
    renderPage();
    fitToView();
  });

  let editor;
  try {
    const xmlText =
      typeof text === "string"
        ? text
        : new TextDecoder("utf-8").decode(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    const doc = parseXmlDocument(xmlText);
    const root = doc.documentElement;
    const diagrams = localTag(root) === "mxfile" ? childEls(root, "diagram") : [];
    if (diagrams.length) {
      for (let index = 0; index < diagrams.length; index++) {
        const model = await extractModelElement(diagrams[index]);
        if (model) pages.push({ title: diagrams[index].getAttribute("name") || `Page ${index + 1}`, model });
      }
    } else if (localTag(root) === "mxGraphModel") {
      pages.push({ title: "Page 1", model: root });
    } else {
      const model = await extractModelElement(root);
      if (model) pages.push({ title: "Page 1", model });
    }
    if (!pages.length) throw new Error(t("未找到图形内容", "No diagram content found"));
    if (disposed) {
      return { kind: "drawio", getState: () => ({}), setSaveState, commitPendingEdits() {}, dispose() {} };
    }
    pageIndex = Math.min(Math.max(0, initialSheetIndex || 0), pages.length - 1);
    if (pages.length > 1) {
      sheetSelectEl.hidden = false;
      for (let index = 0; index < pages.length; index++) {
        const option = document.createElement("option");
        option.value = String(index);
        option.textContent = pages[index].title;
        sheetSelectEl.appendChild(option);
      }
      sheetSelectEl.value = String(pageIndex);
    }
    statusEl.hidden = true;
    viewportEl.hidden = false;
    renderPage();
    fitToView();
    if (typeof ResizeObserver === "function") {
      resizeObserver = new ResizeObserver(() => {
        if (fitFrame) cancelAnimationFrame(fitFrame);
        fitFrame = requestAnimationFrame(() => {
          fitFrame = 0;
          if (!disposed && pages.length && !userZoomed) fitToView();
        });
      });
      resizeObserver.observe(viewportEl);
    }
    requestAnimationFrame(() => {
      if (!disposed && !userZoomed) fitToView();
    });
    editor = {
      kind: "drawio",
      getState: () => ({ sheetIndex: pageIndex }),
      setSaveState,
      commitPendingEdits: () => {},
      dispose: () => {
        disposed = true;
        cancelAnimationFrame(fitFrame);
        resizeObserver?.disconnect();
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
      commitPendingEdits: () => {},
      dispose: () => {
        disposed = true;
        rootEl.remove();
      },
    };
  }
  return editor;
}
