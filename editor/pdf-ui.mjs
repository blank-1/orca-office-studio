/**
 * Read-only PDF viewer for Orca custom editor frames, backed by the bundled pdf.js.
 * Pages are stacked and rendered lazily as they scroll into view; page input and zoom controls.
 */

import * as pdfjs from "./vendor/pdfjs/pdf.mjs";
import { ICONS } from "./icons.mjs";
import { t } from "./i18n.mjs";
import {
  FALLBACK_PAGE_HEIGHT,
  FALLBACK_PAGE_WIDTH,
  MIN_FIT_SCALE,
  computeFitScale,
  maxDimensions,
  normalizeRotation,
  rotatedDimensions,
} from "./pdf-layout.mjs";

pdfjs.GlobalWorkerOptions.workerSrc = new URL("./vendor/pdfjs/pdf.worker.mjs", import.meta.url).href;

const GAP = 12;
const PADDING = 16;

export async function mountPdfViewer(container, { bytes, fileType, readOnly = true, initialPageIndex = 0 }) {
  container.innerHTML = `
    <div class="editor-root pdf-root">
      <header class="toolbar pdf-toolbar">
        <span class="badge badge-pdf">${String(fileType || "PDF").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="pdf-count" class="meta-text">0 / 0</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="pdf-prev" class="btn btn-icon icon-btn" title="上一页">${ICONS.chevronLeft}</button>
          <input data-role="pdf-page-input" class="size-input" type="number" min="1" value="1" title="页码" />
          <span data-role="pdf-page-total" class="meta-text">/ 0</span>
          <button data-act="pdf-next" class="btn btn-icon icon-btn" title="下一页">${ICONS.chevronRight}</button>
          <select data-role="pdf-outline" class="select-ctrl pdf-outline" title="书签" data-i18n-skip hidden></select>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <input data-role="pdf-search" class="size-input pdf-search" type="search" placeholder="搜索 PDF…" title="搜索 PDF (Ctrl+F)" />
          <span data-role="pdf-search-count" class="meta-text"></span>
          <button data-act="pdf-search-prev" class="btn btn-icon icon-btn" title="上一个匹配">${ICONS.chevronLeft}</button>
          <button data-act="pdf-search-next" class="btn btn-icon icon-btn" title="下一个匹配">${ICONS.chevronRight}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-act="pdf-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="pdf-fit" class="btn btn-icon icon-btn" title="适应宽度">${ICONS.fit}</button>
          <button data-act="pdf-fit-page" class="btn btn-icon icon-btn" title="适应页面">${ICONS.fitPage}</button>
          <button data-act="pdf-rotate-left" class="btn btn-icon icon-btn" title="向左旋转">${ICONS.rotateLeft}</button>
          <button data-act="pdf-rotate-right" class="btn btn-icon icon-btn" title="向右旋转">${ICONS.rotateRight}</button>
          <button data-act="pdf-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="pdf-zoom" class="meta-text">100%</span>
        </div>
      </header>
      <div data-role="pdf-status" class="status-view pdf-status" data-state="loading">正在加载 PDF…</div>
      <main data-role="pdf-scroll" class="pdf-scroll" hidden>
        <div data-role="pdf-pages" class="pdf-pages"></div>
      </main>
    </div>
  `;

  const rootEl = container.querySelector(".pdf-root");
  const countEl = rootEl.querySelector('[data-role="pdf-count"]');
  const pageInputEl = rootEl.querySelector('[data-role="pdf-page-input"]');
  const pageTotalEl = rootEl.querySelector('[data-role="pdf-page-total"]');
  const zoomEl = rootEl.querySelector('[data-role="pdf-zoom"]');
  const statusEl = rootEl.querySelector('[data-role="pdf-status"]');
  const scrollerEl = rootEl.querySelector('[data-role="pdf-scroll"]');
  const pagesEl = rootEl.querySelector('[data-role="pdf-pages"]');
  const outlineSelectEl = rootEl.querySelector('[data-role="pdf-outline"]');
  const searchInputEl = rootEl.querySelector('[data-role="pdf-search"]');
  const searchCountEl = rootEl.querySelector('[data-role="pdf-search-count"]');
  const savePillEl = rootEl.querySelector(".save-pill");
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let disposed = false;
  let pdf = null;
  let generation = 0;
  let zoom = 1;
  let fitMode = "width";
  let fitScale = 1;
  let rotation = 0;
  let pageDims = [];
  let maxPageWidth = FALLBACK_PAGE_WIDTH;
  let maxPageHeight = FALLBACK_PAGE_HEIGHT;
  let currentPage = 1;
  let slots = [];
  let visible = new Set();
  let io = null;
  let ro = null;
  let resizeFrame = 0;
  let layoutFrame = 0;
  let scrollFrame = 0;
  let initialFrame = 0;
  let lastViewportWidth = 0;
  let lastViewportHeight = 0;
  let searchTimer = 0;
  let searchSeq = 0;
  let searchMatches = [];
  let searchByPage = new Map();
  let currentMatch = null;
  let currentMatchIndex = -1;
  const textContentCache = new Map();
  const canHighlight =
    typeof globalThis.Highlight === "function" && Boolean(globalThis.CSS?.highlights);

  function setSaveState(kind, label) {
    if (!savePillEl) return;
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function showStatus(message) {
    statusEl.textContent = message;
    statusEl.dataset.state = "error";
    statusEl.hidden = false;
  }

  const scale = () => fitScale * zoom;

  function destroyDocument() {
    const doc = pdf;
    pdf = null;
    if (!doc) return;
    try {
      const pending = doc.destroy?.();
      pending?.catch?.(() => {});
    } catch {
      // ignore
    }
  }

  function refreshMaxDimensions() {
    const next = maxDimensions(pageDims, rotation);
    maxPageWidth = next.width;
    maxPageHeight = next.height;
  }

  function pageDisplayDimensions(pageNumber) {
    const dims = pageDims[pageNumber - 1];
    if (dims) return rotatedDimensions(dims.width, dims.height, rotation);
    return { width: maxPageWidth, height: maxPageHeight };
  }

  function shouldRenderSlot(slot) {
    return visible.has(slot.box) || slot.pageNumber === currentPage;
  }

  function cancelTextLayer(slot) {
    try {
      slot.textLayer?.cancel?.();
    } catch {
      // ignore
    }
    slot.textLayer = null;
    slot.textDivs = null;
  }

  function cancelSlotWork(slot) {
    try {
      slot.renderTask?.cancel?.();
    } catch {
      // ignore
    }
    slot.renderTask = null;
    cancelTextLayer(slot);
  }

  function invalidateRenderedSlots({ clearTextLayers = false } = {}) {
    generation++;
    for (const slot of slots) {
      slot.rendered = -1;
      try {
        slot.renderTask?.cancel?.();
      } catch {
        // ignore
      }
      slot.renderTask = null;
      if (clearTextLayers) cancelTextLayer(slot);
    }
  }

  async function getPageTextContent(pageNumber) {
    let pending = textContentCache.get(pageNumber);
    if (!pending) {
      pending = pdf.getPage(pageNumber).then((page) => page.getTextContent());
      textContentCache.set(pageNumber, pending);
    }
    return await pending;
  }

  function rebuildSearchHighlights() {
    if (!canHighlight) return;
    const highlights = globalThis.CSS.highlights;
    const allRanges = [];
    const currentRanges = [];
    for (const [pageNumber, list] of searchByPage) {
      const slot = slots[pageNumber - 1];
      if (!slot?.textDivs) continue;
      for (const match of list) {
        for (const piece of match.pieces) {
          const div = slot.textDivs[piece.itemIndex];
          const node = div?.firstChild;
          if (!node || node.nodeType !== 3) continue;
          const length = node.nodeValue?.length || 0;
          const start = Math.max(0, Math.min(piece.start, length));
          const end = Math.max(start, Math.min(piece.end, length));
          if (end <= start) continue;
          const range = document.createRange();
          range.setStart(node, start);
          range.setEnd(node, end);
          allRanges.push(range);
          if (match === currentMatch) currentRanges.push(range);
        }
      }
    }
    highlights.set("pdf-search", new Highlight(...allRanges));
    highlights.set("pdf-search-current", new Highlight(...currentRanges));
  }

  function applySearchHighlightsToSlot(slot) {
    if (!searchByPage.size) return;
    if (slot && searchByPage.has(slot.pageNumber)) rebuildSearchHighlights();
  }

  async function searchPageFor(pageNumber, needle) {
    const content = await getPageTextContent(pageNumber);
    const parts = [];
    let full = "";
    let divIndex = 0;
    for (const item of content?.items || []) {
      if (typeof item.str !== "string") continue;
      parts.push({ divIndex, start: full.length, str: item.str });
      full += item.str;
      if (item.hasEOL) full += "\n";
      divIndex++;
    }
    if (!needle) return [];
    const haystack = full.toLowerCase();
    const results = [];
    let from = 0;
    while (results.length < 200) {
      const index = haystack.indexOf(needle, from);
      if (index === -1) break;
      const end = index + needle.length;
      const pieces = [];
      for (const part of parts) {
        const partStart = part.start;
        const partEnd = part.start + part.str.length;
        if (partEnd <= index || partStart >= end) continue;
        const start = Math.max(index, partStart) - partStart;
        const pieceEnd = Math.min(end, partEnd) - partStart;
        if (pieceEnd > start && part.str.length) {
          pieces.push({ itemIndex: part.divIndex, start, end: pieceEnd });
        }
      }
      if (pieces.length) results.push({ pageNumber, pieces });
      from = end;
    }
    return results;
  }

  function updateSearchCount() {
    if (!searchCountEl) return;
    if (!searchMatches.length) {
      searchCountEl.textContent = searchInputEl.value.trim() ? "0 / 0" : "";
      return;
    }
    searchCountEl.textContent = `${Math.max(0, currentMatchIndex) + 1} / ${searchMatches.length}`;
  }

  function showSearchMatch(index) {
    if (!searchMatches.length) {
      currentMatch = null;
      currentMatchIndex = -1;
      updateSearchCount();
      rebuildSearchHighlights();
      return;
    }
    const total = searchMatches.length;
    currentMatchIndex = ((index % total) + total) % total;
    currentMatch = searchMatches[currentMatchIndex];
    updateSearchCount();
    goToPage(currentMatch.pageNumber);
    const slot = slots[currentMatch.pageNumber - 1];
    if (slot && slot.rendered !== generation && visible.has(slot.box)) {
      void renderSlot(slot);
    }
    rebuildSearchHighlights();
  }

  async function performSearch(rawQuery) {
    clearTimeout(searchTimer);
    searchTimer = 0;
    const query = String(rawQuery ?? "").trim();
    const seq = ++searchSeq;
    if (!query) {
      searchMatches = [];
      searchByPage = new Map();
      currentMatch = null;
      currentMatchIndex = -1;
      updateSearchCount();
      rebuildSearchHighlights();
      return;
    }
    searchCountEl.textContent = "…";
    const needle = query.toLowerCase();
    const results = [];
    const pageCount = pdf?.numPages || 0;
    for (let pageNumber = 1; pageNumber <= pageCount; pageNumber++) {
      if (disposed || seq !== searchSeq) return;
      try {
        const pageResults = await searchPageFor(pageNumber, needle);
        if (disposed || seq !== searchSeq) return;
        results.push(...pageResults);
      } catch {
        // Skip unreadable text pages
      }
      if (results.length >= 500) break;
    }
    if (disposed || seq !== searchSeq) return;
    searchMatches = results.slice(0, 500);
    searchByPage = new Map();
    for (const match of searchMatches) {
      const list = searchByPage.get(match.pageNumber);
      if (list) list.push(match);
      else searchByPage.set(match.pageNumber, [match]);
    }
    currentMatch = null;
    currentMatchIndex = -1;
    if (searchMatches.length) showSearchMatch(0);
    else {
      updateSearchCount();
      rebuildSearchHighlights();
    }
  }

  function layout() {
    if (!slots.length) return { scaleChanged: false, slotChanged: false };
    const previousScale = fitScale;
    fitScale = computeFitScale({
      viewportWidth: scrollerEl.clientWidth,
      viewportHeight: scrollerEl.clientHeight,
      maxWidth: maxPageWidth,
      maxHeight: maxPageHeight,
      fitMode,
      padding: PADDING,
      minScale: MIN_FIT_SCALE,
    });
    const s = scale();
    let slotChanged = false;
    for (const slot of slots) {
      const dims = pageDisplayDimensions(slot.pageNumber);
      const w = Math.max(1, Math.round(dims.width * s));
      const h = Math.max(1, Math.round(dims.height * s));
      if (slot.layoutWidth !== w || slot.layoutHeight !== h) slotChanged = true;
      slot.layoutWidth = w;
      slot.layoutHeight = h;
      slot.box.style.width = `${w}px`;
      slot.box.style.height = `${h}px`;
    }
    zoomEl.textContent = `${Math.round(zoom * 100)}%`;
    return { scaleChanged: fitScale !== previousScale, slotChanged };
  }

  function scheduleDimensionRefresh() {
    if (disposed || layoutFrame) return;
    layoutFrame = requestAnimationFrame(() => {
      layoutFrame = 0;
      if (disposed) return;
      refreshMaxDimensions();
      const { scaleChanged, slotChanged } = layout();
      if (!scaleChanged && !slotChanged) return;
      syncCurrentPageFromScroll();
      if (!scaleChanged) return;
      invalidateRenderedSlots();
      for (const slot of slots) {
        if (shouldRenderSlot(slot)) void renderSlot(slot);
      }
    });
  }

  async function fetchPageDimensions(doc, pageNumber) {
    const page = await doc.getPage(pageNumber);
    const viewport = page.getViewport({ scale: 1 });
    return {
      width:
        Number.isFinite(viewport.width) && viewport.width > 0
          ? viewport.width
          : FALLBACK_PAGE_WIDTH,
      height:
        Number.isFinite(viewport.height) && viewport.height > 0
          ? viewport.height
          : FALLBACK_PAGE_HEIGHT,
    };
  }

  async function discoverPageDimensions() {
    const doc = pdf;
    if (!doc) return;
    for (let pageNumber = 1; pageNumber <= doc.numPages; pageNumber++) {
      if (disposed || pdf !== doc) return;
      if (pageDims[pageNumber - 1]) continue;
      let dims;
      try {
        dims = await fetchPageDimensions(doc, pageNumber);
      } catch {
        continue;
      }
      if (disposed || pdf !== doc) return;
      const previous = pageDims[pageNumber - 1];
      if (previous && previous.width === dims.width && previous.height === dims.height) {
        continue;
      }
      pageDims[pageNumber - 1] = dims;
      scheduleDimensionRefresh();
    }
  }

  async function renderSlot(slot) {
    if (slot.rendered === generation || disposed) return;
    slot.rendered = generation;
    const gen = generation;
    let renderTask = null;
    try {
      try {
        slot.renderTask?.cancel?.();
      } catch {
        // ignore
      }
      slot.renderTask = null;
      cancelTextLayer(slot);
      const page = await pdf.getPage(slot.pageNumber);
      if (disposed || gen !== generation) return;
      const pageRotation = normalizeRotation((Number(page.rotate) || 0) + rotation);
      const viewport = page.getViewport({ scale: scale(), rotation: pageRotation });
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      const canvas = document.createElement("canvas");
      canvas.width = Math.max(1, Math.floor(viewport.width * dpr));
      canvas.height = Math.max(1, Math.floor(viewport.height * dpr));
      canvas.style.width = `${viewport.width}px`;
      canvas.style.height = `${viewport.height}px`;
      renderTask = page.render({
        canvasContext: canvas.getContext("2d"),
        viewport,
        transform: dpr === 1 ? undefined : [dpr, 0, 0, dpr, 0, 0],
        intent: "display",
      });
      slot.renderTask = renderTask;
      await renderTask.promise;
      if (slot.renderTask === renderTask) slot.renderTask = null;
      if (disposed || gen !== generation) return;
      slot.box.style.width = `${Math.max(1, Math.round(viewport.width))}px`;
      slot.box.style.height = `${Math.max(1, Math.round(viewport.height))}px`;
      slot.box.replaceChildren(canvas);
      if (pdfjs.TextLayer) {
        try {
          const textDiv = document.createElement("div");
          textDiv.className = "textLayer pdf-text-layer";
          textDiv.style.setProperty("--scale-factor", String(viewport.scale));
          slot.box.appendChild(textDiv);
          const textContent = await getPageTextContent(slot.pageNumber);
          if (disposed || gen !== generation) return;
          const textLayer = new pdfjs.TextLayer({
            textContentSource: textContent,
            container: textDiv,
            viewport,
          });
          slot.textLayer = textLayer;
          await textLayer.render();
          if (disposed || gen !== generation || slot.textLayer !== textLayer) return;
          slot.textDivs = textLayer.textDivs;
          applySearchHighlightsToSlot(slot);
        } catch (err) {
          if (disposed || gen !== generation) return;
          console.warn(`PDF text layer ${slot.pageNumber} failed`, err);
        }
      }
    } catch (err) {
      if (renderTask && slot.renderTask === renderTask) slot.renderTask = null;
      if (disposed || gen !== generation) return;
      slot.rendered = -1;
      console.error(`PDF page ${slot.pageNumber} failed to render`, err);
    }
  }

  function rerender() {
    invalidateRenderedSlots();
    layout();
    for (const slot of slots) {
      if (shouldRenderSlot(slot)) void renderSlot(slot);
    }
  }

  function rotateDocument(delta) {
    const next = normalizeRotation(rotation + delta);
    if (next === rotation) return;
    rotation = next;
    refreshMaxDimensions();
    invalidateRenderedSlots({ clearTextLayers: true });
    rebuildSearchHighlights();
    layout();
    for (const slot of slots) {
      if (shouldRenderSlot(slot)) void renderSlot(slot);
    }
    goToPage(currentPage);
  }

  function setZoom(next) {
    const ratio = scrollerEl.scrollTop / Math.max(1, scrollerEl.scrollHeight);
    zoom = Math.min(5, Math.max(0.25, next));
    rerender();
    scrollerEl.scrollTop = ratio * scrollerEl.scrollHeight;
    syncCurrentPageFromScroll();
  }

  function updatePageIndicator() {
    countEl.textContent = `${currentPage} / ${pdf?.numPages || 0}`;
    if (document.activeElement !== pageInputEl) pageInputEl.value = String(currentPage);
    if (outlineSelectEl && !outlineSelectEl.hidden) {
      const match = Array.from(outlineSelectEl.options).find(
        (option) => Number(option.dataset.page) === currentPage,
      );
      outlineSelectEl.value = match ? match.value : "";
    }
  }

  async function loadOutline() {
    if (!pdf) return;
    try {
      const outline = await pdf.getOutline();
      if (!Array.isArray(outline) || !outline.length || disposed) return;
      const items = [];
      const walk = async (entries, depth) => {
        for (const entry of entries || []) {
          if (disposed || items.length >= 300) return;
          if (entry?.title && entry.dest) {
            let dest = entry.dest;
            if (typeof dest === "string") {
              try {
                dest = await pdf.getDestination(dest);
              } catch {
                dest = null;
              }
            }
            if (Array.isArray(dest) && dest[0]) {
              try {
                const pageIndex = await pdf.getPageIndex(dest[0]);
                if (Number.isInteger(pageIndex) && pageIndex >= 0) {
                  items.push({
                    title: String(entry.title).trim() || `${t("第", "Page")} ${pageIndex + 1}`,
                    depth,
                    pageNumber: pageIndex + 1,
                  });
                }
              } catch {
                // ignore broken destinations
              }
            }
          }
          if (entry?.items?.length) await walk(entry.items, depth + 1);
        }
      };
      await walk(outline, 0);
      if (disposed || !items.length) return;
      outlineSelectEl.textContent = "";
      const placeholder = document.createElement("option");
      placeholder.value = "";
      placeholder.textContent = t("书签", "Bookmarks");
      outlineSelectEl.appendChild(placeholder);
      items.forEach((item, index) => {
        const option = document.createElement("option");
        option.value = String(index + 1);
        option.dataset.page = String(item.pageNumber);
        option.textContent = `${"　".repeat(Math.min(item.depth, 4))}${item.title}`;
        outlineSelectEl.appendChild(option);
      });
      outlineSelectEl.hidden = false;
      updatePageIndicator();
    } catch {
      outlineSelectEl.hidden = true;
    }
  }

  function goToPage(pageNumber) {
    if (!slots.length) return;
    const target = Math.min(Math.max(1, pageNumber), slots.length);
    const slot = slots[target - 1];
    scrollerEl.scrollTo({ top: Math.max(0, slot.box.offsetTop - PADDING), behavior: "auto" });
    currentPage = target;
    updatePageIndicator();
  }

  function syncCurrentPageFromScroll() {
    if (!slots.length) return;
    const mark = scrollerEl.scrollTop + scrollerEl.clientHeight / 3;
    const found = slots.find((slot) => slot.box.offsetTop + slot.box.offsetHeight > mark);
    const nextPage = found ? found.pageNumber : slots.length;
    if (nextPage !== currentPage) {
      currentPage = nextPage;
      updatePageIndicator();
    }
  }

  let ticking = false;
  function onScroll() {
    if (ticking || disposed) return;
    ticking = true;
    scrollFrame = requestAnimationFrame(() => {
      scrollFrame = 0;
      ticking = false;
      if (disposed || !slots.length) return;
      syncCurrentPageFromScroll();
    });
  }

  qAct("pdf-prev").addEventListener("click", () => goToPage(currentPage - 1));
  qAct("pdf-next").addEventListener("click", () => goToPage(currentPage + 1));
  qAct("pdf-zoom-out").addEventListener("click", () => setZoom(zoom / 1.25));
  qAct("pdf-zoom-in").addEventListener("click", () => setZoom(zoom * 1.25));
  qAct("pdf-fit").addEventListener("click", () => {
    fitMode = "width";
    setZoom(1);
  });
  qAct("pdf-fit-page").addEventListener("click", () => {
    fitMode = "page";
    setZoom(1);
  });
  qAct("pdf-rotate-left").addEventListener("click", () => rotateDocument(-90));
  qAct("pdf-rotate-right").addEventListener("click", () => rotateDocument(90));
  pageInputEl.addEventListener("change", () => {
    const value = Number.parseInt(pageInputEl.value, 10);
    if (Number.isFinite(value)) goToPage(value);
    else updatePageIndicator();
  });
  pageInputEl.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      pageInputEl.blur();
      const value = Number.parseInt(pageInputEl.value, 10);
      if (Number.isFinite(value)) goToPage(value);
    }
  });
  outlineSelectEl.addEventListener("change", () => {
    const option = outlineSelectEl.selectedOptions?.[0];
    const pageNumber = Number(option?.dataset.page);
    if (Number.isFinite(pageNumber) && pageNumber > 0) goToPage(pageNumber);
  });
  searchInputEl.addEventListener("input", () => {
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      void performSearch(searchInputEl.value);
    }, 240);
  });
  searchInputEl.addEventListener("keydown", (event) => {
    event.stopPropagation();
    if (event.key === "Enter") {
      event.preventDefault();
      clearTimeout(searchTimer);
      searchTimer = 0;
      if (searchMatches.length) {
        showSearchMatch(
          (currentMatchIndex < 0 ? 0 : currentMatchIndex) + (event.shiftKey ? -1 : 1),
        );
      } else {
        void performSearch(searchInputEl.value);
      }
    } else if (event.key === "Escape") {
      event.preventDefault();
      searchInputEl.value = "";
      void performSearch("");
      searchInputEl.blur();
    }
  });
  qAct("pdf-search-prev").addEventListener("click", () => {
    showSearchMatch((currentMatchIndex < 0 ? 0 : currentMatchIndex) - 1);
  });
  qAct("pdf-search-next").addEventListener("click", () => {
    showSearchMatch((currentMatchIndex < 0 ? 0 : currentMatchIndex) + 1);
  });
  scrollerEl.addEventListener("scroll", onScroll, { passive: true });

  function onKeyDown(event) {
    if (disposed) return;
    const mod = event.ctrlKey || event.metaKey;
    const key = String(event.key || "").toLowerCase();
    if (mod && key === "f") {
      event.preventDefault();
      searchInputEl.focus();
      searchInputEl.select();
      return;
    }
    const target = event.target;
    if (
      target instanceof HTMLInputElement ||
      target instanceof HTMLTextAreaElement ||
      target instanceof HTMLSelectElement ||
      Boolean(target?.isContentEditable)
    ) {
      return;
    }
    if (key === "pagedown") {
      event.preventDefault();
      goToPage(currentPage + 1);
    } else if (key === "pageup") {
      event.preventDefault();
      goToPage(currentPage - 1);
    } else if (mod && key === "home") {
      event.preventDefault();
      goToPage(1);
    } else if (mod && key === "end") {
      event.preventDefault();
      goToPage(slots.length);
    } else if (mod && (key === "=" || key === "+")) {
      event.preventDefault();
      setZoom(zoom * 1.25);
    } else if (mod && key === "-") {
      event.preventDefault();
      setZoom(zoom / 1.25);
    } else if (mod && key === "0") {
      event.preventDefault();
      setZoom(1);
    }
  }
  window.addEventListener("keydown", onKeyDown);

  let editor;
  try {
    pdf = await pdfjs.getDocument({
      data: bytes instanceof Uint8Array ? bytes.slice() : new Uint8Array(bytes.slice(0)),
      isEvalSupported: false,
    }).promise;
    if (disposed) {
      destroyDocument();
      return { kind: "pdf", getState: () => ({}), setSaveState, commitPendingEdits() {}, dispose() {} };
    }
    pageInputEl.max = String(pdf.numPages);
    pageTotalEl.textContent = `/ ${pdf.numPages}`;
    pagesEl.textContent = "";
    pageDims = new Array(pdf.numPages).fill(null);
    pageDims[0] = await fetchPageDimensions(pdf, 1);
    if (disposed) {
      destroyDocument();
      return { kind: "pdf", getState: () => ({}), setSaveState, commitPendingEdits() {}, dispose() {} };
    }
    refreshMaxDimensions();
    slots = [];
    for (let pageNumber = 1; pageNumber <= pdf.numPages; pageNumber++) {
      const box = document.createElement("div");
      box.className = "pdf-page";
      box.dataset.page = String(pageNumber);
      pagesEl.appendChild(box);
      slots.push({
        pageNumber,
        box,
        rendered: -1,
        renderTask: null,
        textLayer: null,
        textDivs: null,
        layoutWidth: 0,
        layoutHeight: 0,
      });
    }
    statusEl.hidden = true;
    scrollerEl.hidden = false;
    for (let pass = 0; pass < 2; pass++) {
      const width = scrollerEl.clientWidth;
      const height = scrollerEl.clientHeight;
      layout();
      if (width === scrollerEl.clientWidth && height === scrollerEl.clientHeight) break;
    }
    lastViewportWidth = scrollerEl.clientWidth;
    lastViewportHeight = scrollerEl.clientHeight;
    void discoverPageDimensions();
    if (typeof IntersectionObserver === "function") {
      io = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (entry.isIntersecting) visible.add(entry.target);
            else visible.delete(entry.target);
          }
          for (const slot of slots) {
            if (visible.has(slot.box)) void renderSlot(slot);
          }
        },
        { root: scrollerEl, rootMargin: "700px 0px" },
      );
      for (const slot of slots) io.observe(slot.box);
    } else {
      for (const slot of slots) visible.add(slot.box);
      for (const slot of slots) void renderSlot(slot);
    }
    if (typeof ResizeObserver === "function") {
      ro = new ResizeObserver(() => {
        if (resizeFrame) cancelAnimationFrame(resizeFrame);
        resizeFrame = requestAnimationFrame(() => {
          resizeFrame = 0;
          if (disposed) return;
          const width = scrollerEl.clientWidth;
          const height = scrollerEl.clientHeight;
          if (width === lastViewportWidth && height === lastViewportHeight) return;
          lastViewportWidth = width;
          lastViewportHeight = height;
          rerender();
          syncCurrentPageFromScroll();
        });
      });
      ro.observe(scrollerEl);
    }
    if (initialPageIndex > 0) {
      initialFrame = requestAnimationFrame(() => {
        initialFrame = 0;
        if (disposed) return;
        goToPage(initialPageIndex + 1);
      });
    } else {
      updatePageIndicator();
    }
    // Render the first page eagerly so the tab is not blank before observers fire.
    void renderSlot(slots[0]);
    void loadOutline();
    editor = {
      kind: "pdf",
      getState: () => ({ pageIndex: Math.max(0, currentPage - 1) }),
      setSaveState,
      commitPendingEdits: () => {},
      dispose: () => {
        if (disposed) return;
        disposed = true;
        generation++;
        searchSeq++;
        clearTimeout(searchTimer);
        searchTimer = 0;
        cancelAnimationFrame(resizeFrame);
        resizeFrame = 0;
        cancelAnimationFrame(layoutFrame);
        layoutFrame = 0;
        cancelAnimationFrame(scrollFrame);
        scrollFrame = 0;
        cancelAnimationFrame(initialFrame);
        initialFrame = 0;
        if (canHighlight) {
          globalThis.CSS.highlights.delete("pdf-search");
          globalThis.CSS.highlights.delete("pdf-search-current");
        }
        for (const slot of slots) {
          cancelSlotWork(slot);
          slot.rendered = -1;
        }
        textContentCache.clear();
        window.removeEventListener("keydown", onKeyDown);
        try {
          io?.disconnect();
        } catch {}
        try {
          ro?.disconnect();
        } catch {}
        destroyDocument();
        rootEl.remove();
      },
    };
  } catch (err) {
    const message = err instanceof Error ? err.message : String(err);
    showStatus(`${t("无法打开 PDF 文档。", "Unable to open PDF document.")}\n${message}`);
    window.removeEventListener("keydown", onKeyDown);
    clearTimeout(searchTimer);
    searchTimer = 0;
    cancelAnimationFrame(resizeFrame);
    resizeFrame = 0;
    cancelAnimationFrame(layoutFrame);
    layoutFrame = 0;
    cancelAnimationFrame(scrollFrame);
    scrollFrame = 0;
    cancelAnimationFrame(initialFrame);
    initialFrame = 0;
    if (canHighlight) {
      globalThis.CSS.highlights.delete("pdf-search");
      globalThis.CSS.highlights.delete("pdf-search-current");
    }
    for (const slot of slots) {
      cancelSlotWork(slot);
      slot.rendered = -1;
    }
    textContentCache.clear();
    try {
      io?.disconnect();
    } catch {}
    try {
      ro?.disconnect();
    } catch {}
    destroyDocument();
    editor = {
      kind: "pdf",
      getState: () => ({}),
      setSaveState,
      commitPendingEdits: () => {},
      dispose: () => {
        if (disposed) return;
        disposed = true;
        window.removeEventListener("keydown", onKeyDown);
        destroyDocument();
        rootEl.remove();
      },
    };
  }
  return editor;
}
