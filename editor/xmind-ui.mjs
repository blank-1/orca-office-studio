/**
 * Read-only XMind mind map viewer for Orca custom editor frames.
 * Supports modern `.xmind` (ZIP with content.json / content.xml) and legacy raw-XML `.xmind`.
 */

import { JSZip } from "./vendor/jszip.mjs";
import { ICONS } from "./icons.mjs";
import { onLanguageChange, t } from "./i18n.mjs";

const PALETTE = ["#2563eb", "#0d9488", "#d97706", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#4d7c0f"];
const TOPIC_GAP_X = 56;
const TOPIC_GAP_Y = 12;
const MAP_PADDING = 32;

function topicFromJson(raw) {
  if (!raw || typeof raw !== "object") return null;
  const node = {
    id: raw.id ? String(raw.id) : "",
    title: String(raw.title ?? "").trim(),
    notes: "",
    color: "",
    children: [],
  };
  if (raw.notes) {
    if (typeof raw.notes === "string") node.notes = raw.notes;
    else if (raw.notes.plain && typeof raw.notes.plain.content === "string") node.notes = raw.notes.plain.content;
    else if (typeof raw.notes.content === "string") node.notes = raw.notes.content;
  }
  const fill = raw.style?.properties?.["svg:fill"];
  if (typeof fill === "string" && fill.startsWith("#")) node.color = fill;
  const children = raw.children;
  if (children && typeof children === "object") {
    for (const key of ["attached", "detached", "summary", "callout"]) {
      const list = children[key];
      if (!Array.isArray(list)) continue;
      for (const child of list) {
        const parsed = topicFromJson(child);
        if (parsed) node.children.push(parsed);
      }
    }
  }
  return node;
}

function localTag(el) {
  return String(el.localName || el.nodeName || "").replace(/^.*:/, "");
}

function childElements(el, tagName) {
  return Array.from(el.children || []).filter((child) => !tagName || localTag(child) === tagName);
}

function topicFromXml(el) {
  const tag = localTag(el);
  let title = "";
  if (tag === "node") {
    title = el.getAttribute("TEXT") || el.getAttribute("text") || "";
  } else {
    const titleEl = childElements(el, "title")[0];
    title = titleEl ? titleEl.textContent || "" : el.getAttribute("title") || "";
  }
  const node = {
    id: el.getAttribute("id") || "",
    title: String(title).trim(),
    notes: "",
    color: el.getAttribute("COLOR") || el.getAttribute("color") || "",
    children: [],
  };
  if (tag === "node") {
    for (const child of childElements(el, "node")) {
      const parsed = topicFromXml(child);
      if (parsed) node.children.push(parsed);
    }
    return node;
  }
  const notesEl = childElements(el, "notes")[0];
  if (notesEl) {
    const plain = childElements(notesEl, "plain")[0] || childElements(notesEl, "html")[0];
    node.notes = (plain?.textContent || notesEl.textContent || "").trim();
  }
  for (const childrenEl of childElements(el, "children")) {
    for (const topicsEl of childElements(childrenEl, "topics")) {
      for (const topicEl of childElements(topicsEl, "topic")) {
        const parsed = topicFromXml(topicEl);
        if (parsed) node.children.push(parsed);
      }
    }
    for (const topicEl of childElements(childrenEl, "topic")) {
      const parsed = topicFromXml(topicEl);
      if (parsed) node.children.push(parsed);
    }
  }
  return node;
}

function sheetsFromXmlDocument(doc) {
  if (doc.querySelector("parsererror")) throw new Error("Invalid XMind XML");
  const all = Array.from(doc.getElementsByTagName("*"));
  const sheetEls = all.filter((el) => localTag(el) === "sheet");
  if (sheetEls.length) {
    const sheets = [];
    for (let index = 0; index < sheetEls.length; index++) {
      const sheet = sheetEls[index];
      const rootEl = childElements(sheet, "topic")[0] || childElements(sheet, "node")[0];
      if (!rootEl) continue;
      const root = topicFromXml(rootEl);
      if (root) sheets.push({ title: sheet.getAttribute("title") || `Sheet ${index + 1}`, root });
    }
    if (sheets.length) return sheets;
  }
  const mapEl =
    all.find((el) => localTag(el) === "map") ||
    all.find((el) => localTag(el) === "xmap-content") ||
    all[0];
  if (!mapEl) throw new Error("Empty XMind XML");
  const nodeEl = childElements(mapEl, "node")[0] || childElements(mapEl, "topic")[0] || mapEl;
  const root = topicFromXml(nodeEl);
  if (!root) throw new Error("No topics found");
  return [{ title: "Sheet 1", root }];
}

/** Parse an `.xmind` file into `[{ title, root }]` sheets. Exported for tests. */
export async function parseXmind(bytes) {
  let zip = null;
  try {
    zip = await JSZip.loadAsync(bytes);
  } catch {
    zip = null;
  }
  if (zip) {
    const jsonFile = zip.file("content.json");
    if (jsonFile) {
      const parsed = JSON.parse(await jsonFile.async("string"));
      const list = Array.isArray(parsed) ? parsed : [parsed];
      const sheets = list
        .map((sheet, index) => ({
          title: String(sheet?.title || `Sheet ${index + 1}`),
          root: topicFromJson(sheet?.rootTopic),
        }))
        .filter((sheet) => sheet.root);
      if (sheets.length) return sheets;
    }
    const xmlFile = zip.file("content.xml");
    if (xmlFile) {
      const text = await xmlFile.async("string");
      const doc = new DOMParser().parseFromString(text, "application/xml");
      return sheetsFromXmlDocument(doc);
    }
    throw new Error("No content.json or content.xml found in .xmind archive");
  }
  const text = new TextDecoder("utf-8").decode(bytes);
  if (text.trimStart().startsWith("<")) {
    const doc = new DOMParser().parseFromString(text, "application/xml");
    return sheetsFromXmlDocument(doc);
  }
  throw new Error("Unsupported .xmind file");
}

function countTopics(node) {
  let total = 1;
  for (const child of node.children) total += countTopics(child);
  return total;
}

function collectCollapsible(node, path, out) {
  for (let index = 0; index < node.children.length; index++) {
    const child = node.children[index];
    const childPath = `${path}.${index}`;
    if (child.children.length) out.push(childPath);
    collectCollapsible(child, childPath, out);
  }
}

export async function mountXmindViewer(container, { bytes, fileType, initialSheetIndex = 0 }) {
  container.innerHTML = `
    <div class="editor-root xm-root">
      <header class="toolbar xm-toolbar">
        <span class="badge badge-xmind">${String(fileType || "XMIND").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="xm-meta" class="meta-text">0 主题</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <div class="divider"></div>
        <select data-role="xm-sheet" class="select-ctrl" title="Sheet" data-i18n-skip hidden></select>
        <div class="toolbar-group">
          <button data-act="xm-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="xm-fit" class="btn btn-icon icon-btn" title="适应窗口">${ICONS.fit}</button>
          <button data-act="xm-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="xm-zoom" class="meta-text">100%</span>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="xm-expand-all" class="btn btn-icon icon-btn" title="展开全部">${ICONS.expandAll}</button>
          <button data-act="xm-collapse-all" class="btn btn-icon icon-btn" title="折叠全部">${ICONS.collapseAll}</button>
        </div>
      </header>
      <div data-role="xm-status" class="status-view xm-status" data-state="loading">正在加载 XMind…</div>
      <main data-role="xm-viewport" class="xm-viewport" hidden>
        <div data-role="xm-scaler" class="xm-scaler">
          <div data-role="xmind-map" class="xm-map" data-i18n-skip></div>
        </div>
      </main>
    </div>
  `;

  const rootEl = container.querySelector(".xm-root");
  const metaEl = rootEl.querySelector('[data-role="xm-meta"]');
  const savePillEl = rootEl.querySelector(".save-pill");
  const sheetSelectEl = rootEl.querySelector('[data-role="xm-sheet"]');
  const zoomEl = rootEl.querySelector('[data-role="xm-zoom"]');
  const statusEl = rootEl.querySelector('[data-role="xm-status"]');
  const viewportEl = rootEl.querySelector('[data-role="xm-viewport"]');
  const scalerEl = rootEl.querySelector('[data-role="xm-scaler"]');
  const mapEl = rootEl.querySelector('[data-role="xmind-map"]');
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let sheets = [];
  let sheetIndex = 0;
  let collapsed = new Set();
  let zoom = 1;
  let userZoomed = false;
  let mapWidth = 0;
  let mapHeight = 0;
  let disposed = false;
  const offLanguage = onLanguageChange(() => {
    if (!disposed && sheets.length) renderSheet();
  });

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
    mapEl.style.transform = `scale(${zoom})`;
    const viewportW = viewportEl.clientWidth || 0;
    const left = viewportW > scaledW ? Math.floor((viewportW - scaledW) / 2) : 0;
    scalerEl.style.marginLeft = `${Math.max(12, left)}px`;
    scalerEl.style.marginTop = "12px";
    zoomEl.textContent = `${Math.round(zoom * 100)}%`;
  }

  function centerScroll() {
    const scaledW = mapWidth * zoom;
    const scaledH = mapHeight * zoom;
    viewportEl.scrollLeft = Math.max(0, (scaledW - viewportEl.clientWidth) / 2);
    viewportEl.scrollTop = Math.max(0, (scaledH - viewportEl.clientHeight) / 2);
  }

  /** Readable default: fit the map width, never below 60% zoom; vertical scroll is expected. */
  function fitWidth() {
    if (!mapWidth || !mapHeight) return;
    const viewportW = viewportEl.clientWidth;
    if (viewportW < 20) return;
    zoom = Math.min(1, Math.max(0.6, (viewportW - 32) / mapWidth));
    userZoomed = false;
    applyZoom();
    centerScroll();
  }

  function fitToView() {
    if (!mapWidth || !mapHeight) return;
    const viewportW = viewportEl.clientWidth;
    const viewportH = viewportEl.clientHeight;
    if (viewportW < 20 || viewportH < 20) return;
    const availableW = Math.max(120, viewportW - 24);
    const availableH = Math.max(120, viewportH - 24);
    zoom = Math.min(1.2, availableW / mapWidth, availableH / mapHeight);
    zoom = Math.max(0.2, zoom);
    userZoomed = false;
    applyZoom();
    centerScroll();
  }

  function setZoom(next) {
    zoom = Math.min(2.5, Math.max(0.15, next));
    userZoomed = true;
    applyZoom();
  }

  function buildVisibleTree(raw, path) {
    const hasChildren = raw.children.length > 0;
    const isCollapsed = hasChildren && collapsed.has(path);
    const node = {
      raw,
      path,
      title: raw.title || "",
      hasChildren,
      collapsed: isCollapsed,
      children: [],
      el: null,
      w: 0,
      h: 0,
      x: 0,
      y: 0,
      span: 0,
      side: "right",
      branchIndex: 0,
    };
    if (!isCollapsed) {
      node.children = raw.children.map((child, index) => buildVisibleTree(child, `${path}.${index}`));
    }
    return node;
  }

  function renderSheet() {
    const sheet = sheets[sheetIndex];
    if (!sheet) return;
    metaEl.textContent = t(`${countTopics(sheet.root)} 主题`, `${countTopics(sheet.root)} topics`);
    mapEl.textContent = "";
    mapEl.style.width = "";
    mapEl.style.height = "";
    const rootTree = buildVisibleTree(sheet.root, "0");

    const allNodes = [];
    const assignDepth = (node, depth) => {
      node.depth = depth;
      allNodes.push(node);
      for (const child of node.children) assignDepth(child, depth + 1);
    };
    assignDepth(rootTree, 0);
    rootTree.branchIndex = -1;

    const svg = document.createElementNS("http://www.w3.org/2000/svg", "svg");
    svg.setAttribute("class", "xm-edges");
    svg.setAttribute("aria-hidden", "true");
    mapEl.appendChild(svg);

    for (const node of allNodes) {
      const el = document.createElement("div");
      el.className = `xm-node xm-depth-${Math.min(node.depth, 4)}`;
      if (node.depth === 0) el.classList.add("xm-root-node");
      if (node.hasChildren) el.classList.add("xm-has-children");
      if (node.collapsed) el.classList.add("xm-collapsed");
      el.textContent = node.title || t("未命名", "Untitled");
      if (node.raw.notes) el.title = node.raw.notes;
      el.addEventListener("click", (event) => {
        event.stopPropagation();
        if (!node.hasChildren) return;
        if (collapsed.has(node.path)) collapsed.delete(node.path);
        else collapsed.add(node.path);
        renderSheet();
      });
      node.el = el;
      mapEl.appendChild(el);
    }

    // Measure real rendered sizes (CJK/Latin wrapping handled by the browser).
    for (const node of allNodes) {
      node.w = Math.max(32, node.el.offsetWidth);
      node.h = Math.max(24, node.el.offsetHeight);
    }

    const measureSpan = (node) => {
      if (!node.children.length) {
        node.span = node.h;
        return node.span;
      }
      let total = 0;
      for (const child of node.children) total += measureSpan(child);
      total += TOPIC_GAP_Y * (node.children.length - 1);
      node.span = Math.max(node.h, total);
      return node.span;
    };
    measureSpan(rootTree);

    const place = (node, x, top, side, branchIndex) => {
      node.x = x;
      node.y = top + (node.span - node.h) / 2;
      node.side = side;
      node.branchIndex = branchIndex;
      if (!node.children.length) return;
      const childTotal =
        node.children.reduce((sum, child) => sum + child.span, 0) +
        TOPIC_GAP_Y * (node.children.length - 1);
      let cursor = top + (node.span - childTotal) / 2;
      for (let index = 0; index < node.children.length; index++) {
        const child = node.children[index];
        const childX =
          side === "right" ? node.x + node.w + TOPIC_GAP_X : node.x - TOPIC_GAP_X - child.w;
        place(child, childX, cursor, side, branchIndex);
        cursor += child.span + TOPIC_GAP_Y;
      }
    };

    rootTree.x = 0;
    rootTree.y = -rootTree.h / 2;
    rootTree.side = "root";
    rootTree.branchIndex = -1;

    const rootChildren = rootTree.children;
    const rightChildren = [];
    const leftChildren = [];
    rootChildren.forEach((child, index) => {
      if (index % 2 === 0) rightChildren.push({ child, index });
      else leftChildren.push({ child, index });
    });

    const layoutSide = (items, side) => {
      if (!items.length) return;
      const totalHeight =
        items.reduce((sum, item) => sum + item.child.span, 0) + TOPIC_GAP_Y * (items.length - 1);
      let cursor = -totalHeight / 2;
      for (const item of items) {
        const startX =
          side === "right" ? rootTree.w + TOPIC_GAP_X : -TOPIC_GAP_X - item.child.w;
        place(item.child, startX, cursor, side, item.index);
        cursor += item.child.span + TOPIC_GAP_Y;
      }
    };
    layoutSide(rightChildren, "right");
    layoutSide(leftChildren, "left");

    // Branch colors: root children in palette order, descendants inherit.
    const colorFor = (node) => {
      if (node.depth === 0) return "";
      if (node.raw.color) return node.raw.color;
      const rootChildIndex = Number(node.path.split(".")[1] ?? 0);
      return PALETTE[rootChildIndex % PALETTE.length];
    };

    let minX = Infinity;
    let maxX = -Infinity;
    let minY = Infinity;
    let maxY = -Infinity;
    for (const node of allNodes) {
      minX = Math.min(minX, node.x);
      maxX = Math.max(maxX, node.x + node.w);
      minY = Math.min(minY, node.y);
      maxY = Math.max(maxY, node.y + node.h);
    }
    const offsetX = MAP_PADDING - minX;
    const offsetY = MAP_PADDING - minY;
    mapWidth = Math.ceil(maxX - minX + MAP_PADDING * 2);
    mapHeight = Math.ceil(maxY - minY + MAP_PADDING * 2);
    mapEl.style.width = `${mapWidth}px`;
    mapEl.style.height = `${mapHeight}px`;
    svg.setAttribute("width", String(mapWidth));
    svg.setAttribute("height", String(mapHeight));
    svg.setAttribute("viewBox", `0 0 ${mapWidth} ${mapHeight}`);

    const paths = [];
    const drawEdges = (node) => {
      for (const child of node.children) {
        const color = colorFor(child);
        const dir = node.side === "left" ? -1 : 1;
        const px = node.x + offsetX + (dir === 1 ? node.w : 0);
        const py = node.y + offsetY + node.h / 2;
        const cx = child.x + offsetX + (dir === 1 ? 0 : child.w);
        const cy = child.y + offsetY + child.h / 2;
        const bend = Math.max(24, Math.abs(cx - px) * 0.5);
        paths.push(
          `<path d="M ${px.toFixed(1)} ${py.toFixed(1)} C ${(px + dir * bend).toFixed(1)} ${py.toFixed(1)}, ${(cx - dir * bend).toFixed(1)} ${cy.toFixed(1)}, ${cx.toFixed(1)} ${cy.toFixed(1)}" stroke="${color}" />`,
        );
        drawEdges(child);
      }
    };
    drawEdges(rootTree);
    svg.innerHTML = paths.join("");

    for (const node of allNodes) {
      const el = node.el;
      el.style.left = `${Math.round(node.x + offsetX)}px`;
      el.style.top = `${Math.round(node.y + offsetY)}px`;
      const color = colorFor(node);
      if (node.depth === 0) {
        el.style.background = "var(--primary)";
        el.style.borderColor = "var(--primary)";
        el.style.color = "var(--primary-fg)";
      } else if (node.depth === 1) {
        el.style.borderColor = color;
        el.style.background = color;
        el.style.color = "#ffffff";
      } else {
        el.style.borderColor = color;
      }
    }
    applyZoom();
  }

  qAct("xm-zoom-out").addEventListener("click", () => setZoom(zoom / 1.2));
  qAct("xm-zoom-in").addEventListener("click", () => setZoom(zoom * 1.2));
  qAct("xm-fit").addEventListener("click", () => fitToView());
  qAct("xm-expand-all").addEventListener("click", () => {
    collapsed = new Set();
    renderSheet();
  });
  qAct("xm-collapse-all").addEventListener("click", () => {
    const sheet = sheets[sheetIndex];
    if (!sheet) return;
    const next = new Set();
    collectCollapsible(sheet.root, "0", next);
    collapsed = new Set(next);
    renderSheet();
  });
  sheetSelectEl.addEventListener("change", () => {
    sheetIndex = Math.min(Math.max(0, Number(sheetSelectEl.value) || 0), sheets.length - 1);
    collapsed = new Set();
    renderSheet();
    fitWidth();
  });

  let editor;
  try {
    sheets = await parseXmind(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes));
    if (!sheets.length) throw new Error(t("未找到思维导图内容", "No mind map content found"));
    if (disposed) {
      return { kind: "xmind", getState: () => ({}), setSaveState, commitPendingEdits() {}, dispose() {} };
    }
    sheetIndex = Math.min(Math.max(0, initialSheetIndex || 0), sheets.length - 1);
    if (sheets.length > 1) {
      sheetSelectEl.hidden = false;
      for (let index = 0; index < sheets.length; index++) {
        const option = document.createElement("option");
        option.value = String(index);
        option.textContent = sheets[index].title;
        sheetSelectEl.appendChild(option);
      }
      sheetSelectEl.value = String(sheetIndex);
    }
    statusEl.hidden = true;
    viewportEl.hidden = false;
    renderSheet();
    fitWidth();
    let fitRaf = 0;
    if (typeof ResizeObserver === "function") {
      const ro = new ResizeObserver(() => {
        if (fitRaf) cancelAnimationFrame(fitRaf);
        fitRaf = requestAnimationFrame(() => {
          fitRaf = 0;
          if (disposed || !sheets.length) return;
          if (!userZoomed) fitWidth();
          else applyZoom();
        });
      });
      ro.observe(viewportEl);
      requestAnimationFrame(() => {
        if (!disposed && sheets.length && !userZoomed) fitWidth();
      });
      editor = {
        kind: "xmind",
        getState: () => ({ sheetIndex }),
        setSaveState,
        commitPendingEdits: () => {},
        dispose: () => {
          disposed = true;
          offLanguage();
          cancelAnimationFrame(fitRaf);
          ro.disconnect();
          rootEl.remove();
        },
      };
    } else {
      editor = {
        kind: "xmind",
        getState: () => ({ sheetIndex }),
        setSaveState,
        commitPendingEdits: () => {},
        dispose: () => {
          disposed = true;
          offLanguage();
          rootEl.remove();
        },
      };
    }
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    statusEl.dataset.state = "error";
    statusEl.textContent = `${t("无法打开 XMind 文件。", "Unable to open XMind file.")}\n${message}`;
    editor = {
      kind: "xmind",
      getState: () => ({}),
      setSaveState,
      commitPendingEdits: () => {},
      dispose: () => {
        disposed = true;
        offLanguage();
        rootEl.remove();
      },
    };
  }
  return editor;
}
