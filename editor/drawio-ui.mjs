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

function countVertices(model) {
  if (!model || !model.cells) return 0;
  let total = 0;
  for (const id of Object.keys(model.cells)) {
    const cell = model.cells[id];
    if (cell && model.isVertex(cell)) total++;
  }
  return total;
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
        </div>
        <div class="divider drawio-edit-divider" hidden></div>
        <div class="toolbar-group drawio-edit-group" data-role="drawio-edit-group" hidden>
          <button data-act="drawio-undo" class="btn btn-icon icon-btn" title="撤销 (Ctrl+Z)">${ICONS.undo}</button>
          <button data-act="drawio-redo" class="btn btn-icon icon-btn" title="重做 (Ctrl+Shift+Z)">${ICONS.redo}</button>
          <button data-act="drawio-add-rect" class="btn btn-icon icon-btn" title="添加矩形">${ICONS.shapeRect}</button>
          <button data-act="drawio-add-text" class="btn btn-icon icon-btn" title="添加文本">${ICONS.shapeText}</button>
          <button data-act="drawio-connect" class="btn btn-icon icon-btn" title="连接图形">${ICONS.connect}</button>
          <button data-act="drawio-duplicate" class="btn btn-icon icon-btn" title="复制图形">${ICONS.duplicate}</button>
          <button data-act="drawio-rename" class="btn btn-icon icon-btn" title="编辑文字">${ICONS.mdEdit}</button>
          <button data-act="drawio-delete" class="btn btn-icon icon-btn" title="删除">${ICONS.trash}</button>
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
  let keyListenerAttached = false;
  let initialRaf = 0;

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

  function updateHint() {
    if (!hintEl) return;
    hintEl.textContent = connectSourceId
      ? t("点击目标图形完成连线，点击空白取消", "Select target shape to connect; click empty to cancel")
      : "";
  }

  function updateToolbar() {
    const cell = graph?.getSelectionCell?.() || null;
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
      qAct("drawio-duplicate").disabled = !isVertex;
      qAct("drawio-rename").disabled = !isCell;
      qAct("drawio-delete").disabled = !isCell;
    }
    updateHint();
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
      if (!disposed) updateToolbar();
    });
    graph.addListener(window.mxEvent.CLICK, (sender, evt) => {
      if (!connectSourceId) return;
      const cell = evt.getProperty("cell");
      insertEdge(connectSourceId, cell);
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
    const cell = graph.getSelectionCell();
    if (!cell || !model.isVertex(cell)) return;
    const parent = model.getParent(cell);
    const clone = graph.cloneCell(cell);
    clone.id = nextCellId();
    const geo = graph.getCellGeometry(clone);
    model.beginUpdate();
    try {
      if (geo) {
        geo.x = (Number(geo.x) || 0) + 24;
        geo.y = (Number(geo.y) || 0) + 24;
        model.setGeometry(clone, geo);
      }
      model.add(parent, clone);
      graph.setSelectionCell(clone);
    } finally {
      model.endUpdate();
    }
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

  function zoomIn() {
    graph?.zoomIn?.();
  }

  function zoomOut() {
    graph?.zoomOut?.();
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
  }

  function commitPendingEdits() {
    if (graph && editable) {
      graph.stopEditing?.(false);
    }
  }

  function exportText() {
    if (graph && editable) {
      graph.stopEditing?.(false);
      if (currentPage()) currentPage().modelXml = encodeGraphModel();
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
  qAct("drawio-fit").addEventListener("click", fitView);
  qAct("drawio-undo").addEventListener("click", undo);
  qAct("drawio-redo").addEventListener("click", redo);
  qAct("drawio-add-rect").addEventListener("click", () => addVertex("rect"));
  qAct("drawio-add-text").addEventListener("click", () => addVertex("text"));
  qAct("drawio-connect").addEventListener("click", connectSelected);
  qAct("drawio-duplicate").addEventListener("click", duplicateSelected);
  qAct("drawio-rename").addEventListener("click", renameSelected);
  qAct("drawio-delete").addEventListener("click", deleteSelected);
  qAct("drawio-save").addEventListener("click", () => {
    commitPendingEdits();
    onSaveRequest?.();
  });
  sheetSelectEl.addEventListener("change", () => {
    const nextIndex = Math.min(Math.max(0, Number(sheetSelectEl.value) || 0), pages.length - 1);
    if (nextIndex === pageIndex) return;
    if (graph && editable && currentPage()) currentPage().modelXml = encodeGraphModel();
    pageIndex = nextIndex;
    connectSourceId = null;
    undoManager = null;
    graph = null;
    model = null;
    createViewerForPage();
    updateToolbar();
  });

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
    hostEl.hidden = false;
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
        cancelAnimationFrame(initialRaf);
        if (keyListenerAttached) window.removeEventListener("keydown", onKeyDown);
        viewerSeq++;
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
        rootEl.remove();
      },
    };
  }
  return editor;
}
