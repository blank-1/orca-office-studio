/**
 * Read-only Excalidraw scene viewer for Orca custom editor frames.
 * Parses `.excalidraw` JSON and renders elements to SVG with zoom / fit controls.
 */

import { ICONS } from "./icons.mjs";
import { t } from "./i18n.mjs";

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
  if (color === "transparent" || color === "none") return "none";
  if (/^#[0-9a-fA-F]{3,8}$/.test(color)) return color;
  if (/^rgba?\(\s*[\d.\s,%]+\)$/i.test(color)) return color;
  if (/^hsla?\(\s*[\d.\s,%deg]+\)$/i.test(color)) return color;
  if (/^[a-zA-Z]{3,20}$/.test(color)) return color;
  return fallback;
}

/** Parse an `.excalidraw` file. Exported for tests. */
export function parseExcalidraw(text) {
  const parsed = JSON.parse(String(text));
  const elements = Array.isArray(parsed) ? parsed : Array.isArray(parsed?.elements) ? parsed.elements : [];
  return {
    elements: elements.filter((el) => el && typeof el === "object" && el.type && !el.isDeleted),
    files: parsed && !Array.isArray(parsed) && parsed.files && typeof parsed.files === "object" ? parsed.files : {},
    appState: parsed && !Array.isArray(parsed) && parsed.appState ? parsed.appState : {},
  };
}

export async function mountExcalidrawViewer(container, { text: inputText, bytes, fileType }) {
  container.innerHTML = `
    <div class="editor-root exc-root">
      <header class="toolbar exc-toolbar">
        <span class="badge badge-exc">${String(fileType || "EXCALIDRAW").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="exc-meta" class="meta-text">0 元素</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="exc-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="exc-fit" class="btn btn-icon icon-btn" title="适应窗口">${ICONS.fit}</button>
          <button data-act="exc-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="exc-zoom" class="meta-text">100%</span>
        </div>
      </header>
      <div data-role="exc-status" class="status-view exc-status" data-state="loading">正在加载 Excalidraw…</div>
      <main data-role="exc-viewport" class="exc-viewport" hidden data-i18n-skip>
        <div data-role="exc-scaler" class="exc-scaler">
          <div data-role="excalidraw-canvas" class="exc-canvas"></div>
        </div>
      </main>
    </div>
  `;

  const rootEl = container.querySelector(".exc-root");
  const metaEl = rootEl.querySelector('[data-role="exc-meta"]');
  const zoomEl = rootEl.querySelector('[data-role="exc-zoom"]');
  const statusEl = rootEl.querySelector('[data-role="exc-status"]');
  const viewportEl = rootEl.querySelector('[data-role="exc-viewport"]');
  const scalerEl = rootEl.querySelector('[data-role="exc-scaler"]');
  const canvasEl = rootEl.querySelector('[data-role="excalidraw-canvas"]');
  const savePillEl = rootEl.querySelector(".save-pill");
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let disposed = false;
  let zoom = 1;
  let userZoomed = false;
  let mapWidth = 400;
  let mapHeight = 300;
  let naturalWidth = 400;
  let naturalHeight = 300;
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
    zoom = Math.max(0.15, Math.min(1.2, availableW / Math.max(1, mapWidth), availableH / Math.max(1, mapHeight)));
    userZoomed = false;
    applyZoom();
  }

  function setZoom(next) {
    zoom = Math.min(4, Math.max(0.1, next));
    userZoomed = true;
    applyZoom();
  }

  function elementBounds(el) {
    if (el.type === "line" || el.type === "arrow" || el.type === "freedraw") {
      const points = Array.isArray(el.points) ? el.points : [[0, 0]];
      let minX = Infinity;
      let minY = Infinity;
      let maxX = -Infinity;
      let maxY = -Infinity;
      for (const [px, py] of points) {
        minX = Math.min(minX, el.x + px);
        minY = Math.min(minY, el.y + py);
        maxX = Math.max(maxX, el.x + px);
        maxY = Math.max(maxY, el.y + py);
      }
      return { x: minX, y: minY, w: Math.max(1, maxX - minX), h: Math.max(1, maxY - minY), minX, minY, maxX, maxY };
    }
    let w = Number(el.width) || 0;
    let h = Number(el.height) || 0;
    if (el.type === "text") {
      const lines = String(el.text ?? "").split("\n");
      const fontSize = Number(el.fontSize) || 20;
      if (!w) w = Math.max(...lines.map((line) => line.length)) * fontSize * 0.62;
      if (!h) h = lines.length * fontSize * 1.25;
    }
    if (w < 0) { w = -w; }
    if (h < 0) { h = -h; }
    const x = Number(el.x) || 0;
    const y = Number(el.y) || 0;
    return { x, y, w: Math.max(1, w), h: Math.max(1, h), minX: x, minY: y, maxX: x + Math.max(1, w), maxY: y + Math.max(1, h) };
  }

  function renderScene(scene) {
    const { elements, files } = scene;
    let minX = Infinity;
    let minY = Infinity;
    let maxX = -Infinity;
    let maxY = -Infinity;
    const boxes = elements.map((el) => {
      const b = elementBounds(el);
      minX = Math.min(minX, b.minX);
      minY = Math.min(minY, b.minY);
      maxX = Math.max(maxX, b.maxX);
      maxY = Math.max(maxY, b.maxY);
      return b;
    });
    if (!elements.length || !Number.isFinite(minX)) {
      minX = 0;
      minY = 0;
      maxX = 400;
      maxY = 300;
    }
    const padding = 32;
    mapWidth = Math.ceil(maxX - minX + padding * 2);
    mapHeight = Math.ceil(maxY - minY + padding * 2);
    const ox = padding - minX;
    const oy = padding - minY;

    const parts = [];
    const arrowHead = (x1, y1, x2, y2, color, size) => {
      const angle = Math.atan2(y2 - y1, x2 - x1);
      const a1 = angle + Math.PI * 0.84;
      const a2 = angle - Math.PI * 0.84;
      const p1 = `${(x2 + Math.cos(a1) * size).toFixed(1)},${(y2 + Math.sin(a1) * size).toFixed(1)}`;
      const p2 = `${(x2 + Math.cos(a2) * size).toFixed(1)},${(y2 + Math.sin(a2) * size).toFixed(1)}`;
      return `<polygon points="${x2.toFixed(1)},${y2.toFixed(1)} ${p1} ${p2}" fill="${color}" stroke="${color}" stroke-width="1"/>`;
    };

    for (let index = 0; index < elements.length; index++) {
      const el = elements[index];
      const b = boxes[index];
      const cx = b.x + b.w / 2;
      const cy = b.y + b.h / 2;
      const angleDeg = ((Number(el.angle) || 0) * 180) / Math.PI;
      const transform = angleDeg ? ` transform="rotate(${angleDeg.toFixed(2)} ${cx.toFixed(1)} ${cy.toFixed(1)})"` : "";
      const stroke = safeColor(el.strokeColor, "#1e1e1e");
      const background = safeColor(el.backgroundColor, "none");
      const hasFill = background !== "none" && background !== "transparent";
      const fillOpacity = el.fillStyle === "solid" ? 1 : 0.35;
      const strokeWidth = Math.max(1, Number(el.strokeWidth) || 2);
      const opacity = Math.max(0, Math.min(1, (Number(el.opacity) ?? 100) / 100));
      const dash = el.strokeStyle === "dashed" ? ' stroke-dasharray="8 6"' : el.strokeStyle === "dotted" ? ' stroke-dasharray="2 4"' : "";
      const common = `stroke="${stroke}" stroke-width="${strokeWidth}"${dash} opacity="${opacity}"`;
      const fillAttrs = hasFill ? `fill="${background}" fill-opacity="${fillOpacity}"` : 'fill="none"';
      const type = el.type;

      if (type === "rectangle" || type === "iframe" || type === "frame" || type === "embeddable") {
        const rounded = el.roundness && el.roundness.type ? Math.min(b.w, b.h) * 0.22 : 0;
        parts.push(
          `<rect x="${(b.x + ox).toFixed(1)}" y="${(b.y + oy).toFixed(1)}" width="${b.w.toFixed(1)}" height="${b.h.toFixed(1)}" rx="${rounded.toFixed(1)}" ${fillAttrs} ${common}${transform}/>`,
        );
      } else if (type === "ellipse") {
        parts.push(
          `<ellipse cx="${(b.x + ox + b.w / 2).toFixed(1)}" cy="${(b.y + oy + b.h / 2).toFixed(1)}" rx="${(b.w / 2).toFixed(1)}" ry="${(b.h / 2).toFixed(1)}" ${fillAttrs} ${common}${transform}/>`,
        );
      } else if (type === "diamond") {
        const x0 = b.x + ox;
        const y0 = b.y + oy;
        const pts = `${x0 + b.w / 2},${y0} ${x0 + b.w},${y0 + b.h / 2} ${x0 + b.w / 2},${y0 + b.h} ${x0},${y0 + b.h / 2}`;
        parts.push(`<polygon points="${pts}" ${fillAttrs} ${common}${transform}/>`);
      } else if (type === "line" || type === "arrow" || type === "freedraw") {
        const points = (Array.isArray(el.points) ? el.points : []).map(([px, py]) => [el.x + px + ox, el.y + py + oy]);
        if (points.length) {
          const d = points.map(([px, py], i) => `${i === 0 ? "M" : "L"} ${px.toFixed(1)} ${py.toFixed(1)}`).join(" ");
          parts.push(
            `<path d="${d}" fill="none" ${common} stroke-linecap="round" stroke-linejoin="round"${transform}/>`,
          );
          if (type === "arrow" && points.length >= 2) {
            const [x1, y1] = points[points.length - 2];
            const [x2, y2] = points[points.length - 1];
            const headSize = 8 + strokeWidth * 2.2;
            if (el.endArrowhead !== null) parts.push(`<g opacity="${opacity}"${transform}>${arrowHead(x1, y1, x2, y2, stroke, headSize)}</g>`);
            if (el.startArrowhead) {
              parts.push(`<g opacity="${opacity}"${transform}>${arrowHead(x2, y2, x1, y1, stroke, headSize)}</g>`);
            }
          }
        }
      } else if (type === "text") {
        const fontSize = Number(el.fontSize) || 20;
        const lines = String(el.text ?? "").split("\n");
        const lineHeight = fontSize * 1.25;
        const align = el.textAlign === "right" ? "end" : el.textAlign === "center" ? "middle" : "start";
        const tx =
          align === "middle" ? b.x + ox + b.w / 2 : align === "end" ? b.x + ox + b.w : b.x + ox;
        const startY = b.y + oy + Math.max(fontSize, (b.h - lines.length * lineHeight) / 2 + fontSize);
        const tspans = lines
          .map((line, i) =>
            `<tspan x="${tx.toFixed(1)}" ${i === 0 ? `y="${startY.toFixed(1)}"` : `dy="${lineHeight}"`}>${escapeXml(line)}</tspan>`,
          )
          .join("");
        parts.push(
          `<text font-size="${fontSize}" font-family="Virgil, Segoe UI, sans-serif" fill="${stroke}" text-anchor="${align}" opacity="${opacity}"${transform}>${tspans}</text>`,
        );
      } else if (type === "image") {
        const file = el.fileId ? files[el.fileId] : null;
        const dataURL = typeof file?.dataURL === "string" && /^data:image\//.test(file.dataURL) ? file.dataURL : "";
        if (dataURL) {
          parts.push(
            `<image x="${(b.x + ox).toFixed(1)}" y="${(b.y + oy).toFixed(1)}" width="${b.w.toFixed(1)}" height="${b.h.toFixed(1)}" href="${escapeXml(dataURL)}" opacity="${opacity}" preserveAspectRatio="none"${transform}/>`,
          );
        } else {
          parts.push(
            `<rect x="${(b.x + ox).toFixed(1)}" y="${(b.y + oy).toFixed(1)}" width="${b.w.toFixed(1)}" height="${b.h.toFixed(1)}" fill="none" stroke="#9ca3af" stroke-dasharray="4 4"${transform}/>`,
          );
        }
      } else {
        // Fallback: outline shape for unsupported/unknown element types.
        parts.push(
          `<rect x="${(b.x + ox).toFixed(1)}" y="${(b.y + oy).toFixed(1)}" width="${b.w.toFixed(1)}" height="${b.h.toFixed(1)}" ${fillAttrs} ${common}${transform}/>`,
        );
      }
    }

    naturalWidth = mapWidth;
    naturalHeight = mapHeight;
    canvasEl.style.width = `${mapWidth}px`;
    canvasEl.style.height = `${mapHeight}px`;
    canvasEl.innerHTML = `<svg xmlns="http://www.w3.org/2000/svg" width="${mapWidth}" height="${mapHeight}" viewBox="0 0 ${mapWidth} ${mapHeight}">${parts.join("")}</svg>`;
    metaEl.textContent = t(`${elements.length} 元素`, `${elements.length} ${elements.length === 1 ? "element" : "elements"}`);
    applyZoom();
  }

  qAct("exc-zoom-out").addEventListener("click", () => setZoom(zoom / 1.2));
  qAct("exc-zoom-in").addEventListener("click", () => setZoom(zoom * 1.2));
  qAct("exc-fit").addEventListener("click", () => fitToView());

  let editor;
  try {
    const text =
      typeof inputText === "string"
        ? inputText
        : new TextDecoder("utf-8").decode(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    const scene = parseExcalidraw(text);
    if (disposed) {
      return { kind: "excalidraw", getState: () => ({}), setSaveState, commitPendingEdits() {}, dispose() {} };
    }
    statusEl.hidden = true;
    viewportEl.hidden = false;
    renderScene(scene);
    fitToView();
    if (typeof ResizeObserver === "function") {
      resizeObserver = new ResizeObserver(() => {
        if (fitFrame) cancelAnimationFrame(fitFrame);
        fitFrame = requestAnimationFrame(() => {
          fitFrame = 0;
          if (!disposed && !userZoomed) fitToView();
        });
      });
      resizeObserver.observe(viewportEl);
    }
    requestAnimationFrame(() => {
      if (!disposed && !userZoomed) fitToView();
    });
    editor = {
      kind: "excalidraw",
      getState: () => ({}),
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
    statusEl.textContent = `${t("无法打开 Excalidraw 文件。", "Unable to open Excalidraw file.")}\n${message}`;
    editor = {
      kind: "excalidraw",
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
