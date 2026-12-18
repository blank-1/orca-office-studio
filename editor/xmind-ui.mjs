/**
 * Lightweight XMind mind map editor/viewer for Orca custom editor frames.
 * - Modern `.xmind` with `content.json`: edit titles, add/delete topics, move order via
 *   parent commands, collapse/expand, undo/redo and lossless zip save back to Orca.
 * - Legacy `content.xml` / raw XML files: read-only fallback.
 */

import { ZipArchive } from "./zip.mjs";
import { ICONS } from "./icons.mjs";
import { onLanguageChange, t } from "./i18n.mjs";

const PALETTE = ["#2563eb", "#0d9488", "#d97706", "#dc2626", "#7c3aed", "#0891b2", "#db2777", "#4d7c0f"];
const TOPIC_GAP_X = 56;
const TOPIC_GAP_Y = 14;
const MAP_PADDING = 32;
const CHILD_BUCKETS = ["attached", "detached", "summary", "callout"];

function rawNotesText(raw) {
  const notes = raw?.notes;
  if (!notes) return "";
  if (typeof notes === "string") return notes;
  if (typeof notes.plain?.content === "string") return notes.plain.content;
  if (typeof notes.content === "string") return notes.content;
  return "";
}

function newTopicId() {
  try {
    if (globalThis.crypto?.randomUUID) return globalThis.crypto.randomUUID();
  } catch {
    // ignore
  }
  return `topic-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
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
 * Deep-clone a raw topic subtree and regenerate every topic `id`.
 * All other properties (notes, styles, unknown keys) and child buckets are preserved.
 */
export function cloneTopicTree(raw, makeId = newTopicId) {
  if (!raw || typeof raw !== "object") return raw;
  const nextId = typeof makeId === "function" ? makeId : newTopicId;
  const clone = JSON.parse(JSON.stringify(raw));
  const assignIds = (topic) => {
    if (!topic || typeof topic !== "object") return;
    topic.id = nextId();
    const children = topic.children;
    if (Array.isArray(children)) {
      for (const child of children) assignIds(child);
    } else if (children && typeof children === "object") {
      for (const key of Object.keys(children)) {
        const list = children[key];
        if (!Array.isArray(list)) continue;
        for (const child of list) assignIds(child);
      }
    }
  };
  assignIds(clone);
  return clone;
}

function markdownTitle(raw) {
  const title = String(raw?.title ?? "")
    .replace(/\s*\r?\n\s*/g, " ")
    .trim();
  return title || t("未命名", "Untitled");
}

function rawChildrenInOrder(raw) {
  if (!raw || typeof raw !== "object") return [];
  if (Array.isArray(raw.children)) return raw.children;
  if (!raw.children || typeof raw.children !== "object") return [];
  const out = [];
  for (const key of CHILD_BUCKETS) {
    const list = raw.children[key];
    if (!Array.isArray(list)) continue;
    for (const child of list) if (child && typeof child === "object") out.push(child);
  }
  return out;
}

/**
 * Render a sheet (raw `{ title, rootTopic }` or normalized `{ title, root }`) as a
 * readable Markdown outline. Never mutates the input.
 */
export function sheetToMarkdown(sheet) {
  if (!sheet || typeof sheet !== "object") return "";
  const root =
    sheet.rootTopic && typeof sheet.rootTopic === "object" ? sheet.rootTopic : sheet.root;
  if (!root || typeof root !== "object") return "";
  const lines = [];
  const notesOf = (raw) => {
    const text = rawNotesText(raw);
    if (text) return text;
    return typeof raw?.notes === "string" ? raw.notes : "";
  };
  const emitNotes = (raw, depth) => {
    const text = notesOf(raw);
    if (!text) return;
    const indent = "  ".repeat(depth + 1);
    for (const line of String(text).replace(/\r\n?/g, "\n").split("\n")) {
      const trimmed = line.trim();
      if (trimmed) lines.push(`${indent}> ${trimmed}`);
    }
  };
  const visit = (raw, depth) => {
    if (!raw || typeof raw !== "object") return;
    const title = markdownTitle(raw);
    lines.push(depth === 0 ? `# ${title}` : `${"  ".repeat(depth)}- ${title}`);
    emitNotes(raw, depth);
    for (const child of rawChildrenInOrder(raw)) visit(child, depth + 1);
  };
  visit(root, 0);
  return lines.join("\n");
}

function normalizeHexColor(value) {
  if (typeof value !== "string") return "";
  const text = value.trim();
  let match = /^#([0-9a-fA-F]{6})$/.exec(text);
  if (match) return `#${match[1].toLowerCase()}`;
  match = /^#([0-9a-fA-F]{3})$/.exec(text);
  if (match) {
    const hex = match[1].toLowerCase();
    return `#${hex[0]}${hex[0]}${hex[1]}${hex[1]}${hex[2]}${hex[2]}`;
  }
  return "";
}

function topicFromJson(raw) {
  if (!raw || typeof raw !== "object") return null;
  const node = {
    _raw: raw,
    id: raw.id ? String(raw.id) : "",
    title: String(raw.title ?? "").trim(),
    notes: "",
    color: "",
    children: [],
  };
  node.notes = rawNotesText(raw);
  const fill = raw.style?.properties?.["svg:fill"];
  if (typeof fill === "string" && fill.startsWith("#")) node.color = normalizeHexColor(fill) || fill;
  const children = raw.children;
  if (children && typeof children === "object") {
    for (const key of CHILD_BUCKETS) {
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
    _raw: null,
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
    zip = await ZipArchive.loadAsync(bytes);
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

/**
 * Find topics whose title or notes contain `query` (case-insensitive, trimmed).
 * Accepts raw modern sheets (`[{ title, rootTopic }]`) or normalized viewer sheets
 * (`[{ title, root }]`); returns `{ sheetIndex, sheetTitle, path, raw, title, notes, inTitle, inNotes }`.
 * Paths use the same flattened-child numbering as the viewer (`0`, `0.1`, ...). Never mutates input.
 */
export function findTopicMatches(rawData, query) {
  const needle = String(query ?? "").trim().toLowerCase();
  if (!needle || !Array.isArray(rawData)) return [];
  const matches = [];
  const record = (raw, sheetIndex, sheetTitle, path, title, notes) => {
    const inTitle = title.toLowerCase().includes(needle);
    const inNotes = notes.toLowerCase().includes(needle);
    if (inTitle || inNotes) {
      matches.push({ sheetIndex, sheetTitle, path, raw, title, notes, inTitle, inNotes });
    }
  };
  const visitNormalized = (node, sheetIndex, sheetTitle, path) => {
    if (!node || typeof node !== "object") return;
    record(
      node._raw || null,
      sheetIndex,
      sheetTitle,
      path,
      String(node.title ?? "").trim(),
      String(node.notes ?? ""),
    );
    const children = Array.isArray(node.children) ? node.children : [];
    for (let index = 0; index < children.length; index++) {
      visitNormalized(children[index], sheetIndex, sheetTitle, `${path}.${index}`);
    }
  };
  const visitRaw = (raw, sheetIndex, sheetTitle, path) => {
    if (!raw || typeof raw !== "object") return;
    record(raw, sheetIndex, sheetTitle, path, String(raw.title ?? "").trim(), rawNotesText(raw));
    const children = raw.children;
    if (!children || typeof children !== "object") return;
    let childIndex = 0;
    for (const key of CHILD_BUCKETS) {
      const list = children[key];
      if (!Array.isArray(list)) continue;
      for (const child of list) {
        if (!child || typeof child !== "object") continue;
        visitRaw(child, sheetIndex, sheetTitle, `${path}.${childIndex}`);
        childIndex++;
      }
    }
  };
  for (let sheetIndex = 0; sheetIndex < rawData.length; sheetIndex++) {
    const sheet = rawData[sheetIndex];
    if (!sheet || typeof sheet !== "object") continue;
    const sheetTitle = String(sheet.title || `Sheet ${sheetIndex + 1}`);
    if (sheet.rootTopic && typeof sheet.rootTopic === "object") {
      visitRaw(sheet.rootTopic, sheetIndex, sheetTitle, "0");
    } else if (sheet.root && typeof sheet.root === "object") {
      visitNormalized(sheet.root, sheetIndex, sheetTitle, "0");
    }
  }
  return matches;
}

function collectCollapsible(node, path, out) {
  for (let index = 0; index < node.children.length; index++) {
    const child = node.children[index];
    const childPath = `${path}.${index}`;
    if (child.children.length) out.push(childPath);
    collectCollapsible(child, childPath, out);
  }
}

export async function mountXmindViewer(
  container,
  { bytes, fileType, readOnly = false, initialSheetIndex = 0, onDirty, onSaveRequest } = {},
) {
  container.innerHTML = `
    <div class="editor-root xm-root">
      <header class="toolbar xm-toolbar">
        <span class="badge badge-xmind">${String(fileType || "XMIND").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="xm-meta" class="meta-text">0 主题</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">只读</span>
        <span data-role="xm-hint" class="meta-text"></span>
        <div class="divider"></div>
        <select data-role="xm-sheet" class="select-ctrl" title="Sheet" data-i18n-skip hidden></select>
        <div class="divider"></div>
        <div class="toolbar-group xm-search-group" data-role="xm-search-group">
          <span class="xm-search-icon" aria-hidden="true">${ICONS.find}</span>
          <input type="search" data-role="xm-search" class="search-input xm-search-input" placeholder="搜索主题或备注" title="搜索主题或备注 (Ctrl+F)" aria-label="搜索主题或备注" autocomplete="off" spellcheck="false">
          <span data-role="xm-search-count" class="meta-text xm-search-count" hidden></span>
          <button data-act="xm-search-prev" class="btn btn-icon icon-btn" title="上一个匹配 (Shift+Enter)" disabled>${ICONS.chevronLeft}</button>
          <button data-act="xm-search-next" class="btn btn-icon icon-btn" title="下一个匹配 (Enter)" disabled>${ICONS.chevronRight}</button>
        </div>
        <div class="toolbar-group">
          <button data-act="xm-zoom-out" class="btn btn-icon icon-btn" title="缩小">${ICONS.minus}</button>
          <button data-act="xm-fit" class="btn btn-icon icon-btn" title="适应窗口">${ICONS.fit}</button>
          <button data-act="xm-zoom-in" class="btn btn-icon icon-btn" title="放大">${ICONS.plus}</button>
          <span data-role="xm-zoom" class="meta-text">100%</span>
        </div>
        <div class="toolbar-group" data-role="xm-export-group">
          <button data-act="xm-export-md" class="btn btn-icon icon-btn" title="导出 Markdown" disabled>${ICONS.download}</button>
        </div>
        <div class="divider xm-edit-divider" hidden></div>
        <div class="toolbar-group xm-edit-group" data-role="xm-edit-group" hidden>
          <button data-act="xm-undo" class="btn btn-icon icon-btn" title="撤销 (Ctrl+Z)">${ICONS.undo}</button>
          <button data-act="xm-redo" class="btn btn-icon icon-btn" title="重做 (Ctrl+Shift+Z)">${ICONS.redo}</button>
          <button data-act="xm-add-child" class="btn btn-icon icon-btn" title="新增子主题 (Tab)">${ICONS.plus}</button>
          <button data-act="xm-add-sibling" class="btn btn-icon icon-btn" title="新增同级主题 (Enter)">${ICONS.duplicate}</button>
          <button data-act="xm-duplicate" class="btn btn-icon icon-btn" title="复制主题 (Ctrl+D)" disabled>${ICONS.duplicate}</button>
          <button data-act="xm-rename" class="btn btn-icon icon-btn" title="重命名">${ICONS.mdEdit}</button>
          <button data-act="xm-delete" class="btn btn-icon icon-btn" title="删除主题">${ICONS.trash}</button>
          <button data-act="xm-note" class="btn btn-icon icon-btn" title="编辑备注">${ICONS.note}</button>
          <label class="toolbar-color" title="填充颜色"><input type="color" data-role="xm-fill" value="#ffffff" disabled /></label>
          <button data-act="xm-fill-reset" class="btn btn-icon icon-btn" title="无填充" disabled>${ICONS.noFill}</button>
          <button data-act="xm-outdent" class="btn btn-icon icon-btn" title="减少缩进 (Alt+Shift+←)" disabled>${ICONS.chevronLeft}</button>
          <button data-act="xm-indent" class="btn btn-icon icon-btn" title="增加缩进 (Alt+Shift+→)" disabled>${ICONS.chevronRight}</button>
          <button data-act="xm-move-up" class="btn btn-icon icon-btn" title="上移主题">${ICONS.arrowUp}</button>
          <button data-act="xm-move-down" class="btn btn-icon icon-btn" title="下移主题">${ICONS.arrowDown}</button>
          <button data-act="xm-add-sheet" class="btn btn-icon icon-btn" title="新增画布">${ICONS.plus}</button>
          <button data-act="xm-duplicate-sheet" class="btn btn-icon icon-btn" title="复制画布" disabled>${ICONS.duplicate}</button>
          <button data-act="xm-rename-sheet" class="btn btn-icon icon-btn" title="重命名画布">${ICONS.mdEdit}</button>
          <button data-act="xm-delete-sheet" class="btn btn-icon icon-btn" title="删除画布">${ICONS.trash}</button>
          <button data-act="xm-save" class="btn btn-icon icon-btn" title="保存 (Ctrl+S)">${ICONS.save}</button>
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
  const hintEl = rootEl.querySelector('[data-role="xm-hint"]');
  const sheetSelectEl = rootEl.querySelector('[data-role="xm-sheet"]');
  const zoomEl = rootEl.querySelector('[data-role="xm-zoom"]');
  const statusEl = rootEl.querySelector('[data-role="xm-status"]');
  const viewportEl = rootEl.querySelector('[data-role="xm-viewport"]');
  const scalerEl = rootEl.querySelector('[data-role="xm-scaler"]');
  const mapEl = rootEl.querySelector('[data-role="xmind-map"]');
  const editGroupEl = rootEl.querySelector('[data-role="xm-edit-group"]');
  const editDividerEl = rootEl.querySelector(".xm-edit-divider");
  const fillInputEl = rootEl.querySelector('[data-role="xm-fill"]');
  const searchInputEl = rootEl.querySelector('[data-role="xm-search"]');
  const searchCountEl = rootEl.querySelector('[data-role="xm-search-count"]');
  const qAct = (name) => rootEl.querySelector(`[data-act="${name}"]`);

  let sheets = [];
  let sheetIndex = 0;
  let collapsed = new Set();
  let zoom = 1;
  let userZoomed = false;
  let mapWidth = 0;
  let mapHeight = 0;
  let disposed = false;
  let editable = false;
  let rawData = null;
  let zip = null;
  let sourceBytes = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes || 0);
  let selectedJson = null;
  let renderedNodes = [];
  let finishInlineEdit = null;
  let activeModal = null;
  const undoStack = [];
  const redoStack = [];
  let searchQuery = "";
  let searchMatches = [];
  let searchCurrent = null;
  let searchTimer = 0;
  let searchPending = false;
  let exporting = false;
  let exportNotice = "";
  let exportNoticeTimer = 0;
  let docBaseName = "";

  const offLanguage = onLanguageChange(() => {
    if (!disposed && sheets.length) renderSheet();
  });

  function setSaveState(kind, label) {
    if (!savePillEl) return;
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  function updateHint() {
    if (!hintEl) return;
    if (exporting) {
      hintEl.textContent = t("正在导出…", "Exporting…");
      return;
    }
    hintEl.textContent = exportNotice || "";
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

  function updateExportControls() {
    const btn = qAct("xm-export-md");
    if (!btn) return;
    const available = Boolean(getHostSaveAs());
    const ready = Boolean(sheets[sheetIndex] || (Array.isArray(rawData) && rawData[sheetIndex]));
    btn.disabled = !available || !ready || exporting || disposed;
    if (!available) {
      btn.title = t("当前环境不支持导出保存", "Export is unavailable in this environment");
    } else if (exporting) {
      btn.title = t("正在导出…", "Exporting…");
    } else if (!ready) {
      btn.title = t("正在加载…", "Loading…");
    } else {
      btn.title = t("导出 Markdown", "Export Markdown");
    }
  }

  async function refreshDocumentBaseName() {
    try {
      if (typeof window === "undefined") return;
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
      // Document metadata is optional; filename falls back to the sheet title.
    }
  }

  async function exportCurrentSheetMarkdown() {
    if (disposed || exporting) return;
    const sheet = rawData?.[sheetIndex] || sheets[sheetIndex];
    if (!sheet) return;
    const saveAs = getHostSaveAs();
    if (!saveAs) {
      updateExportControls();
      return;
    }
    exporting = true;
    setExportNotice("");
    updateExportControls();
    try {
      if (!docBaseName) await refreshDocumentBaseName();
      const fallback = sheets[sheetIndex]?.title || t("思维导图", "mind map");
      const base = sanitizeFilenamePart(docBaseName || fallback, "xmind");
      const filename = `${base}.md`;
      const bytes = new TextEncoder().encode(sheetToMarkdown(sheet));
      const data = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
      const result = await saveAs({ data, suggestedName: filename, mimeType: "text/markdown" });
      if (disposed) return;
      if (result?.status === "cancelled" || result?.status === "canceled") return;
      setExportNotice(`${t("已导出", "Exported")} ${filename}`, 3500);
    } catch (err) {
      if (disposed) return;
      const code = String(err?.code || "").toLowerCase();
      if (code === "cancelled" || code === "canceled" || err?.name === "AbortError") return;
      try {
        console.error("[orca-office-studio] XMind Markdown export failed", err);
      } catch {
        // ignore console failures
      }
      const message = err instanceof Error ? err.message : String(err);
      setExportNotice(`${t("导出失败：", "Export failed: ")}${message}`, 6000);
    } finally {
      exporting = false;
      if (!disposed) {
        updateExportControls();
        updateHint();
      }
    }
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

  /** Readable default: fit the map width, never below 50% zoom; vertical scroll is expected. */
  function fitWidth() {
    if (!mapWidth || !mapHeight) return;
    const viewportW = viewportEl.clientWidth;
    if (viewportW < 20) return;
    zoom = Math.min(1, Math.max(0.35, (viewportW - 32) / mapWidth));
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

  function refreshSheetSelect() {
    if (sheets.length > 1) {
      sheetSelectEl.hidden = false;
      sheetSelectEl.textContent = "";
      for (let index = 0; index < sheets.length; index++) {
        const option = document.createElement("option");
        option.value = String(index);
        option.textContent = sheets[index].title;
        sheetSelectEl.appendChild(option);
      }
      sheetSelectEl.value = String(Math.min(sheetIndex, sheets.length - 1));
    } else {
      sheetSelectEl.hidden = true;
      sheetSelectEl.textContent = "";
    }
  }

  function rebuildSheetsFromRaw() {
    if (!Array.isArray(rawData)) return;
    sheets = rawData
      .map((sheet, index) => ({
        title: String(sheet?.title || `Sheet ${index + 1}`),
        root: topicFromJson(sheet?.rootTopic),
      }))
      .filter((sheet) => sheet.root);
    if (!sheets.length) throw new Error(t("未找到思维导图内容", "No mind map content found"));
    sheetIndex = Math.min(Math.max(0, sheetIndex), sheets.length - 1);
    refreshSheetSelect();
  }

  function buildVisibleTree(raw, path, parent = null) {
    const hasChildren = raw.children.length > 0;
    const isCollapsed = hasChildren && collapsed.has(path);
    const node = {
      raw,
      json: raw._raw || null,
      parent,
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
      node.children = raw.children.map((child, index) => buildVisibleTree(child, `${path}.${index}`, node));
    }
    return node;
  }

  function findVisibleNode(json) {
    return renderedNodes.find((node) => node.json === json) || null;
  }

  function childListOf(raw, create = false) {
    if (!raw || typeof raw !== "object") return null;
    if (!raw.children || typeof raw.children !== "object") {
      if (!create) return null;
      raw.children = {};
    }
    if (!Array.isArray(raw.children.attached)) {
      if (!create) return null;
      raw.children.attached = [];
    }
    return raw.children.attached;
  }

  function insertSiblingAfter(parentRaw, targetRaw, newRaw) {
    const buckets = parentRaw?.children;
    if (!buckets || typeof buckets !== "object") return false;
    for (const key of CHILD_BUCKETS) {
      const list = buckets[key];
      if (!Array.isArray(list)) continue;
      const idx = list.indexOf(targetRaw);
      if (idx !== -1) {
        list.splice(idx + 1, 0, newRaw);
        return true;
      }
    }
    return false;
  }

  function removeFromParent(parentRaw, targetRaw) {
    const buckets = parentRaw?.children;
    if (!buckets || typeof buckets !== "object") return false;
    for (const key of CHILD_BUCKETS) {
      const list = buckets[key];
      if (!Array.isArray(list)) continue;
      const idx = list.indexOf(targetRaw);
      if (idx !== -1) {
        list.splice(idx, 1);
        return true;
      }
    }
    return false;
  }

  function findRawBucket(parentRaw, targetRaw) {
    const buckets = parentRaw?.children;
    if (!buckets || typeof buckets !== "object") return null;
    for (const key of CHILD_BUCKETS) {
      const list = buckets[key];
      if (!Array.isArray(list)) continue;
      const idx = list.indexOf(targetRaw);
      if (idx !== -1) return { list, idx, key };
    }
    return null;
  }

  function orderedSiblingEntries(parentRaw) {
    const buckets = parentRaw?.children;
    if (!buckets || typeof buckets !== "object" || Array.isArray(buckets)) return [];
    const entries = [];
    for (const key of CHILD_BUCKETS) {
      const list = buckets[key];
      if (!Array.isArray(list)) continue;
      for (let idx = 0; idx < list.length; idx++) {
        if (list[idx] && typeof list[idx] === "object") entries.push({ raw: list[idx], key, idx, list });
      }
    }
    return entries;
  }

  function ensureBucket(raw, key) {
    if (!raw.children || typeof raw.children !== "object" || Array.isArray(raw.children)) raw.children = {};
    if (!Array.isArray(raw.children[key])) raw.children[key] = [];
    return raw.children[key];
  }

  /** Preserve non-attached bucket kinds when the destination already has that bucket; else attached. */
  function pickMoveBucketKey(targetRaw, sourceKey) {
    if (sourceKey === "attached") return "attached";
    const buckets = targetRaw?.children;
    if (buckets && typeof buckets === "object" && Array.isArray(buckets[sourceKey])) return sourceKey;
    return "attached";
  }

  function fillPropertyOf(raw) {
    const props = raw?.style && typeof raw.style === "object" ? raw.style.properties : null;
    if (!props || typeof props !== "object" || Array.isArray(props)) return undefined;
    return props["svg:fill"];
  }

  function hasFillProperty(raw) {
    const props = raw?.style && typeof raw.style === "object" ? raw.style.properties : null;
    return Boolean(
      props &&
        typeof props === "object" &&
        !Array.isArray(props) &&
        Object.prototype.hasOwnProperty.call(props, "svg:fill"),
    );
  }

  function closeEditorModal() {
    activeModal?.close?.();
    activeModal = null;
  }

  function openEditorModal({ title, value, multiline = true, onConfirm }) {
    closeEditorModal();
    const backdrop = document.createElement("div");
    backdrop.className = "editor-modal-backdrop";
    backdrop.setAttribute("data-i18n-skip", "");
    const box = document.createElement("div");
    box.className = "editor-modal";
    const titleEl = document.createElement("div");
    titleEl.className = "editor-modal-title";
    titleEl.textContent = title;
    const field = document.createElement(multiline ? "textarea" : "input");
    field.className = "editor-modal-field";
    if (!multiline) field.type = "text";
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
      } else if (event.key === "Enter" && (!multiline || event.ctrlKey || event.metaKey)) {
        event.preventDefault();
        confirm();
      }
    });
    rootEl.appendChild(backdrop);
    activeModal = { backdrop, close };
    field.focus();
    if (!multiline) field.select();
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

  function updateEditButtons() {
    if (!editable) return;
    const rootRaw = sheets[sheetIndex]?.root?._raw || null;
    const hasSelection = Boolean(selectedJson);
    const node = hasSelection ? findVisibleNode(selectedJson) : null;
    const parentRaw = node?.parent?.json || null;
    const bucket = parentRaw ? findRawBucket(parentRaw, selectedJson) : null;
    const siblings = parentRaw ? orderedSiblingEntries(parentRaw) : [];
    const siblingIndex = siblings.findIndex((entry) => entry.raw === selectedJson);
    const canIndent = Boolean(bucket && siblingIndex > 0);
    const canOutdent = Boolean(bucket && parentRaw && node?.parent?.parent?.json);
    qAct("xm-undo").disabled = undoStack.length === 0;
    qAct("xm-redo").disabled = redoStack.length === 0;
    qAct("xm-add-child").disabled = !hasSelection;
    qAct("xm-add-sibling").disabled = !hasSelection || selectedJson === rootRaw;
    qAct("xm-duplicate").disabled = !hasSelection || selectedJson === rootRaw;
    qAct("xm-rename").disabled = !hasSelection;
    qAct("xm-delete").disabled = !hasSelection || selectedJson === rootRaw;
    qAct("xm-note").disabled = !hasSelection;
    qAct("xm-outdent").disabled = !canOutdent;
    qAct("xm-indent").disabled = !canIndent;
    qAct("xm-move-up").disabled = !bucket || bucket.idx <= 0;
    qAct("xm-move-down").disabled = !bucket || bucket.idx >= bucket.list.length - 1;
    qAct("xm-fill-reset").disabled = !hasSelection || !hasFillProperty(selectedJson);
    if (fillInputEl) {
      fillInputEl.disabled = !hasSelection;
      fillInputEl.value = (hasSelection && normalizeHexColor(fillPropertyOf(selectedJson))) || "#ffffff";
    }
    qAct("xm-add-sheet").disabled = !editable || !Array.isArray(rawData);
    qAct("xm-duplicate-sheet").disabled = !Array.isArray(rawData) || !rawData[sheetIndex];
    qAct("xm-rename-sheet").disabled = !Array.isArray(rawData) || !rawData[sheetIndex];
    qAct("xm-delete-sheet").disabled = !Array.isArray(rawData) || rawData.length <= 1;
  }

  function findNormalizedPath(node, raw, path = "0") {
    if (!node) return null;
    if (node._raw === raw) return path;
    for (let index = 0; index < node.children.length; index++) {
      const found = findNormalizedPath(node.children[index], raw, `${path}.${index}`);
      if (found) return found;
    }
    return null;
  }

  function applyMutation(mutator, { select, reveal = false } = {}) {
    if (!editable || !rawData) return;
    undoStack.push(JSON.stringify(rawData));
    if (undoStack.length > 40) undoStack.shift();
    redoStack.length = 0;
    mutator();
    rebuildSheetsFromRaw();
    if (select !== undefined) selectedJson = select;
    if (reveal && selectedJson) {
      const path = findNormalizedPath(sheets[sheetIndex]?.root, selectedJson);
      if (path) {
        const parts = path.split(".");
        for (let index = 1; index < parts.length; index++) {
          collapsed.delete(parts.slice(0, index).join("."));
        }
      }
    }
    refreshSearchForDataChange();
    renderSheet();
    onDirty?.();
  }

  function startInlineEdit(node) {
    if (!editable || !node || !node.json || !node.el) return;
    const label = node.el.querySelector(".xm-label");
    if (!label || label.querySelector("input")) return;
    const input = document.createElement("input");
    input.type = "text";
    input.className = "xm-inline-input";
    input.value = node.title || "";
    input.setAttribute("data-i18n-skip", "");
    label.textContent = "";
    label.appendChild(input);
    input.focus();
    input.select();
    let done = false;
    const finish = (commit) => {
      if (done) return;
      done = true;
      if (finishInlineEdit === commitFn) finishInlineEdit = null;
      const value = input.value.trim();
      if (commit && value && value !== node.title) {
        applyMutation(() => {
          node.json.title = value;
        });
      } else {
        renderSheet();
      }
    };
    const commitFn = () => finish(true);
    finishInlineEdit = commitFn;
    input.addEventListener("click", (event) => event.stopPropagation());
    input.addEventListener("dblclick", (event) => event.stopPropagation());
    input.addEventListener("keydown", (event) => {
      event.stopPropagation();
      if (event.key === "Enter") {
        event.preventDefault();
        finish(true);
      } else if (event.key === "Escape") {
        event.preventDefault();
        finish(false);
      }
    });
    input.addEventListener("blur", () => finish(true));
  }

  function addChildTopic() {
    if (!selectedJson) return;
    const newRaw = { id: newTopicId(), title: t("新主题", "New topic") };
    applyMutation(() => {
      const list = childListOf(selectedJson, true);
      list.push(newRaw);
    }, { select: newRaw });
  }

  function addSiblingTopic() {
    if (!selectedJson) return;
    const node = findVisibleNode(selectedJson);
    const parent = node?.parent;
    if (!parent || !parent.json) return;
    const newRaw = { id: newTopicId(), title: t("新主题", "New topic") };
    applyMutation(() => {
      const ok = insertSiblingAfter(parent.json, selectedJson, newRaw);
      if (!ok) {
        const list = childListOf(parent.json, true);
        list.push(newRaw);
      }
    }, { select: newRaw });
  }

  function duplicateSelectedTopic() {
    if (!editable || !selectedJson) return;
    const findParentRaw = (node, target) => {
      if (!node) return null;
      for (const child of node.children || []) {
        if (child._raw === target) return node._raw || null;
        const found = findParentRaw(child, target);
        if (found) return found;
      }
      return null;
    };
    const parentRaw = findParentRaw(sheets[sheetIndex]?.root, selectedJson);
    if (!parentRaw) return;
    const clone = cloneTopicTree(selectedJson);
    applyMutation(() => {
      const ok = insertSiblingAfter(parentRaw, selectedJson, clone);
      if (!ok) {
        const list = childListOf(parentRaw, true);
        list.push(clone);
      }
    }, { select: clone, reveal: true });
  }

  function deleteSelectedTopic() {
    if (!selectedJson) return;
    const node = findVisibleNode(selectedJson);
    const parent = node?.parent;
    if (!parent || !parent.json) return;
    const parentJson = parent.json;
    applyMutation(() => {
      removeFromParent(parentJson, selectedJson);
    }, { select: parentJson });
  }

  function renameSelectedTopic() {
    if (!selectedJson) return;
    const node = findVisibleNode(selectedJson);
    if (node) startInlineEdit(node);
  }

  function notesTextOf(raw) {
    return rawNotesText(raw);
  }

  function editSelectedNotes() {
    if (!selectedJson) return;
    const raw = selectedJson;
    const current = notesTextOf(raw);
    openEditorModal({
      title: t("编辑备注", "Edit notes"),
      value: current,
      multiline: true,
      onConfirm: (value) => {
        const next = String(value ?? "").trim();
        if (next === current.trim()) return;
        applyMutation(() => {
          if (!next) {
            delete raw.notes;
            return;
          }
          if (raw.notes && typeof raw.notes === "object") {
            if (!raw.notes.plain || typeof raw.notes.plain !== "object") raw.notes.plain = {};
            raw.notes.plain.content = next;
          } else {
            raw.notes = { plain: { content: next } };
          }
        });
      },
    });
  }

  function toggleSelectedCollapse() {
    if (!selectedJson) return;
    const node = findVisibleNode(selectedJson);
    if (!node || !node.hasChildren) return;
    if (collapsed.has(node.path)) collapsed.delete(node.path);
    else collapsed.add(node.path);
    renderSheet();
  }

  function moveSelectedTopic(direction) {
    if (!selectedJson) return;
    const node = findVisibleNode(selectedJson);
    const parent = node?.parent;
    if (!parent || !parent.json) return;
    const bucket = findRawBucket(parent.json, selectedJson);
    if (!bucket) return;
    const target = bucket.idx + direction;
    if (target < 0 || target >= bucket.list.length) return;
    applyMutation(() => {
      const [item] = bucket.list.splice(bucket.idx, 1);
      bucket.list.splice(target, 0, item);
    }, { select: selectedJson });
  }

  function setSelectedFill(value) {
    if (!editable || !selectedJson) return;
    const hex = normalizeHexColor(value);
    if (!hex) return;
    const raw = selectedJson;
    if (fillPropertyOf(raw) === hex) return;
    applyMutation(() => {
      if (!raw.style || typeof raw.style !== "object" || Array.isArray(raw.style)) raw.style = {};
      if (
        !raw.style.properties ||
        typeof raw.style.properties !== "object" ||
        Array.isArray(raw.style.properties)
      ) {
        raw.style.properties = {};
      }
      raw.style.properties["svg:fill"] = hex;
    }, { select: raw });
  }

  function clearSelectedFill() {
    if (!editable || !selectedJson) return;
    const raw = selectedJson;
    if (!hasFillProperty(raw)) return;
    applyMutation(() => {
      delete raw.style.properties["svg:fill"];
    }, { select: raw });
  }

  function indentSelectedTopic() {
    if (!editable || !selectedJson) return;
    const node = findVisibleNode(selectedJson);
    const parentRaw = node?.parent?.json;
    if (!node || !parentRaw) return;
    const siblings = orderedSiblingEntries(parentRaw);
    const position = siblings.findIndex((entry) => entry.raw === selectedJson);
    if (position <= 0) return;
    const previousRaw = siblings[position - 1].raw;
    if (!previousRaw || previousRaw === selectedJson) return;
    const sourceBucket = findRawBucket(parentRaw, selectedJson);
    if (!sourceBucket) return;
    applyMutation(() => {
      sourceBucket.list.splice(sourceBucket.idx, 1);
      const targetKey = pickMoveBucketKey(previousRaw, sourceBucket.key);
      const targetList = ensureBucket(previousRaw, targetKey);
      targetList.push(selectedJson);
    }, { select: selectedJson, reveal: true });
  }

  function outdentSelectedTopic() {
    if (!editable || !selectedJson) return;
    const node = findVisibleNode(selectedJson);
    const parentNode = node?.parent;
    const parentRaw = parentNode?.json;
    const grandRaw = parentNode?.parent?.json;
    if (!node || !parentRaw || !grandRaw || selectedJson === grandRaw) return;
    const sourceBucket = findRawBucket(parentRaw, selectedJson);
    const parentBucket = findRawBucket(grandRaw, parentRaw);
    if (!sourceBucket || !parentBucket) return;
    applyMutation(() => {
      sourceBucket.list.splice(sourceBucket.idx, 1);
      const targetKey = pickMoveBucketKey(grandRaw, sourceBucket.key);
      const targetList = ensureBucket(grandRaw, targetKey);
      let insertAt = targetList.length;
      if (parentBucket.key === targetKey) {
        const parentIndex = targetList.indexOf(parentRaw);
        if (parentIndex !== -1) insertAt = parentIndex + 1;
      }
      targetList.splice(insertAt, 0, selectedJson);
    }, { select: selectedJson });
  }

  function addSheet() {
    if (!editable || !Array.isArray(rawData)) return;
    undoStack.push(JSON.stringify(rawData));
    if (undoStack.length > 40) undoStack.shift();
    redoStack.length = 0;
    const template = rawData[sheetIndex] ? JSON.parse(JSON.stringify(rawData[sheetIndex])) : {};
    template.id = newTopicId();
    template.title = `${t("新画布", "New sheet")} ${rawData.length + 1}`;
    template.rootTopic = {
      id: newTopicId(),
      title: t("中心主题", "Central Topic"),
      children: { attached: [] },
    };
    rawData.push(template);
    sheetIndex = rawData.length - 1;
    rebuildSheetsFromRaw();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    collapsed = new Set();
    searchCurrent = null;
    refreshSearchForDataChange();
    renderSheet();
    fitWidth();
    onDirty?.();
  }

  function duplicateCurrentSheet() {
    if (!editable || !Array.isArray(rawData) || !rawData[sheetIndex]) return;
    undoStack.push(JSON.stringify(rawData));
    if (undoStack.length > 40) undoStack.shift();
    redoStack.length = 0;
    const source = rawData[sheetIndex];
    const baseTitle = String(source.title || sheets[sheetIndex]?.title || `Sheet ${sheetIndex + 1}`).trim();
    const clone = JSON.parse(JSON.stringify(source));
    clone.id = newTopicId();
    clone.title = `${baseTitle} (${t("副本", "copy")})`;
    if (clone.rootTopic && typeof clone.rootTopic === "object") {
      clone.rootTopic = cloneTopicTree(clone.rootTopic);
    }
    rawData.splice(sheetIndex + 1, 0, clone);
    sheetIndex += 1;
    rebuildSheetsFromRaw();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    collapsed = new Set();
    searchCurrent = null;
    refreshSearchForDataChange();
    renderSheet();
    fitWidth();
    onDirty?.();
  }

  function removeCurrentSheet() {
    if (!editable || !Array.isArray(rawData) || rawData.length <= 1) return;
    undoStack.push(JSON.stringify(rawData));
    if (undoStack.length > 40) undoStack.shift();
    redoStack.length = 0;
    rawData.splice(sheetIndex, 1);
    if (sheetIndex >= rawData.length) sheetIndex = rawData.length - 1;
    rebuildSheetsFromRaw();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    collapsed = new Set();
    searchCurrent = null;
    refreshSearchForDataChange();
    renderSheet();
    fitWidth();
    onDirty?.();
  }

  function renameCurrentSheet() {
    if (!editable || !Array.isArray(rawData) || !rawData[sheetIndex]) return;
    const current = rawData[sheetIndex].title || sheets[sheetIndex]?.title || "";
    openEditorModal({
      title: t("重命名画布", "Rename sheet"),
      value: current,
      multiline: false,
      onConfirm: (value) => {
        const next = String(value ?? "").trim();
        if (!next || next === current) return;
        applyMutation(() => {
          rawData[sheetIndex].title = next;
        });
      },
    });
  }

  function deleteCurrentSheet() {
    if (!editable || !Array.isArray(rawData) || rawData.length <= 1) return;
    openConfirmModal({
      title: t("删除当前画布？", "Delete current sheet?"),
      message: sheets[sheetIndex]?.title || "",
      onConfirm: removeCurrentSheet,
    });
  }

  function undo() {
    if (!editable || !undoStack.length) return;
    const current = JSON.stringify(rawData);
    rawData = JSON.parse(undoStack.pop());
    redoStack.push(current);
    rebuildSheetsFromRaw();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    refreshSearchForDataChange({ preserveByPath: true });
    if (searchCurrent?.raw) selectedJson = searchCurrent.raw;
    renderSheet();
    onDirty?.();
  }

  function redo() {
    if (!editable || !redoStack.length) return;
    const current = JSON.stringify(rawData);
    rawData = JSON.parse(redoStack.pop());
    undoStack.push(current);
    rebuildSheetsFromRaw();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    refreshSearchForDataChange({ preserveByPath: true });
    if (searchCurrent?.raw) selectedJson = searchCurrent.raw;
    renderSheet();
    onDirty?.();
  }

  function commitPendingEdits() {
    const fn = finishInlineEdit;
    if (fn) {
      finishInlineEdit = null;
      fn();
    }
  }

  async function exportBytes() {
    if (!editable || !zip || !rawData) {
      return sourceBytes.buffer.slice(
        sourceBytes.byteOffset,
        sourceBytes.byteOffset + sourceBytes.byteLength,
      );
    }
    zip.file("content.json", JSON.stringify(rawData), { compression: "DEFLATE" });
    return await zip.generateAsync({ type: "arraybuffer" });
  }

  function searchOrder() {
    if (searchMatches.length <= 1) return searchMatches.slice();
    const sameSheet = [];
    const otherSheets = [];
    for (const match of searchMatches) {
      if (match.sheetIndex === sheetIndex) sameSheet.push(match);
      else otherSheets.push(match);
    }
    return sameSheet.concat(otherSheets);
  }

  function updateSearchUi() {
    const query = searchQuery.trim();
    const total = searchMatches.length;
    if (searchCountEl) {
      if (!query) {
        searchCountEl.textContent = "";
        searchCountEl.hidden = true;
      } else {
        const order = searchOrder();
        const currentIndex = searchCurrent ? order.indexOf(searchCurrent) : -1;
        searchCountEl.textContent = `${currentIndex >= 0 ? currentIndex + 1 : 0} / ${total}`;
        searchCountEl.hidden = false;
      }
    }
    const disabled = !query || total === 0;
    const prevBtn = qAct("xm-search-prev");
    const nextBtn = qAct("xm-search-next");
    if (prevBtn) prevBtn.disabled = disabled;
    if (nextBtn) nextBtn.disabled = disabled;
  }

  function scrollNodeIntoView(node) {
    const el = node?.el;
    if (!el || !viewportEl) return;
    const vpRect =
      typeof viewportEl.getBoundingClientRect === "function" ? viewportEl.getBoundingClientRect() : null;
    const elRect = typeof el.getBoundingClientRect === "function" ? el.getBoundingClientRect() : null;
    let left;
    let top;
    if (vpRect && elRect && vpRect.width > 0 && vpRect.height > 0 && elRect.width > 0) {
      left = viewportEl.scrollLeft + (elRect.left + elRect.width / 2) - (vpRect.left + vpRect.width / 2);
      top = viewportEl.scrollTop + (elRect.top + elRect.height / 2) - (vpRect.top + vpRect.height / 2);
    } else {
      const baseLeft = Number.parseFloat(el.style.left) || 0;
      const baseTop = Number.parseFloat(el.style.top) || 0;
      left = (baseLeft + node.w / 2) * zoom - (viewportEl.clientWidth || 0) / 2;
      top = (baseTop + node.h / 2) * zoom - (viewportEl.clientHeight || 0) / 2;
    }
    left = Math.max(0, left);
    top = Math.max(0, top);
    if (typeof viewportEl.scrollTo === "function") viewportEl.scrollTo({ left, top });
    else {
      viewportEl.scrollLeft = left;
      viewportEl.scrollTop = top;
    }
  }

  function activateSearchMatch(match) {
    if (!match) return;
    const sheetChanged = match.sheetIndex !== sheetIndex;
    sheetIndex = Math.min(Math.max(0, match.sheetIndex), Math.max(0, sheets.length - 1));
    if (sheetChanged) refreshSheetSelect();
    collapsed = new Set();
    if (match.raw) selectedJson = match.raw;
    searchCurrent = match;
    renderSheet();
    const node =
      (match.raw && findVisibleNode(match.raw)) ||
      renderedNodes.find((item) => item.path === match.path) ||
      null;
    scrollNodeIntoView(node);
    updateSearchUi();
  }

  function jumpSearch(direction) {
    const order = searchOrder();
    if (!order.length) return;
    const currentIndex = searchCurrent ? order.indexOf(searchCurrent) : -1;
    let nextIndex;
    if (currentIndex < 0) nextIndex = direction < 0 ? order.length - 1 : 0;
    else nextIndex = (currentIndex + direction + order.length) % order.length;
    activateSearchMatch(order[nextIndex]);
  }

  function applySearchQuery() {
    const query = searchQuery.trim();
    if (!query) {
      searchMatches = [];
      searchCurrent = null;
      updateSearchUi();
      renderSheet();
      return;
    }
    const source = Array.isArray(rawData) ? rawData : sheets;
    searchMatches = findTopicMatches(source, query);
    searchCurrent = searchMatches.length ? searchOrder()[0] || null : null;
    if (searchCurrent) {
      activateSearchMatch(searchCurrent);
    } else {
      updateSearchUi();
      renderSheet();
    }
  }

  function refreshSearchForDataChange({ preserveByPath = false } = {}) {
    const previous = searchCurrent;
    const query = searchQuery.trim();
    if (!query) {
      searchMatches = [];
      searchCurrent = null;
      updateSearchUi();
      return;
    }
    const source = Array.isArray(rawData) ? rawData : sheets;
    searchMatches = findTopicMatches(source, query);
    let nextCurrent = null;
    if (previous) {
      if (previous.raw) nextCurrent = searchMatches.find((match) => match.raw === previous.raw) || null;
      if (!nextCurrent && preserveByPath) {
        nextCurrent =
          searchMatches.find(
            (match) => match.sheetIndex === previous.sheetIndex && match.path === previous.path,
          ) || null;
      }
    }
    searchCurrent = nextCurrent;
    updateSearchUi();
  }

  function cancelPendingSearch() {
    clearTimeout(searchTimer);
    searchTimer = 0;
    searchPending = false;
  }

  function flushPendingSearch() {
    clearTimeout(searchTimer);
    searchTimer = 0;
    if (!searchPending) return false;
    searchPending = false;
    searchQuery = String(searchInputEl?.value ?? "");
    applySearchQuery();
    return true;
  }

  function clearSearch() {
    cancelPendingSearch();
    if (searchInputEl && searchInputEl.value) searchInputEl.value = "";
    const hadQuery = Boolean(searchQuery.trim()) || searchMatches.length > 0 || Boolean(searchCurrent);
    searchQuery = "";
    searchMatches = [];
    searchCurrent = null;
    updateSearchUi();
    if (hadQuery) renderSheet();
  }

  function focusSearchInput() {
    if (!searchInputEl) return;
    try {
      searchInputEl.focus({ preventScroll: true });
    } catch {
      searchInputEl.focus();
    }
    if (typeof searchInputEl.select === "function") searchInputEl.select();
  }

  function onKeyDown(event) {
    if (disposed) return;
    const target = event.target;
    const typing =
      target instanceof HTMLInputElement ||
      target instanceof HTMLTextAreaElement ||
      Boolean(target?.isContentEditable);
    const mod = event.ctrlKey || event.metaKey;
    const key = String(event.key || "").toLowerCase();
    if (mod && !event.altKey && !event.shiftKey && key === "f" && !activeModal) {
      event.preventDefault();
      focusSearchInput();
      return;
    }
    if (!editable) return;
    if (!typing && !mod && !event.altKey && event.key === "Tab") {
      event.preventDefault();
      addChildTopic();
      return;
    }
    if (!typing && !mod && !event.altKey && event.key === "Enter") {
      event.preventDefault();
      addSiblingTopic();
      return;
    }
    if (!typing && !mod && !event.altKey && event.key === " ") {
      event.preventDefault();
      toggleSelectedCollapse();
      return;
    }
    if (!typing && mod && !event.altKey && !event.shiftKey && key === "d" && !activeModal) {
      event.preventDefault();
      duplicateSelectedTopic();
      return;
    }
    if (mod && key === "s") {
      // Orca's native save shortcut emits editor.flush, which commits and syncs.
      return;
    } else if (mod && key === "z" && !typing) {
      event.preventDefault();
      if (event.shiftKey) redo();
      else undo();
    } else if ((key === "delete" || key === "backspace") && !typing && selectedJson) {
      if (selectedJson !== (sheets[sheetIndex]?.root?._raw || null)) {
        event.preventDefault();
        deleteSelectedTopic();
      }
    } else if (event.altKey && key === "arrowup" && !typing) {
      event.preventDefault();
      moveSelectedTopic(-1);
    } else if (event.altKey && key === "arrowdown" && !typing) {
      event.preventDefault();
      moveSelectedTopic(1);
    } else if (event.altKey && event.shiftKey && key === "arrowleft" && !typing) {
      event.preventDefault();
      outdentSelectedTopic();
    } else if (event.altKey && event.shiftKey && key === "arrowright" && !typing) {
      event.preventDefault();
      indentSelectedTopic();
    } else if (key === "f2" && !typing && selectedJson) {
      event.preventDefault();
      renameSelectedTopic();
    }
  }

  function renderSheet() {
    const sheet = sheets[sheetIndex];
    if (!sheet) return;
    metaEl.textContent = t(`${countTopics(sheet.root)} 主题`, `${countTopics(sheet.root)} topics`);
    mapEl.textContent = "";
    mapEl.style.width = "";
    mapEl.style.height = "";
    const rootTree = buildVisibleTree(sheet.root, "0");
    const searchHitPaths = new Set();
    for (const match of searchMatches) {
      if (match.sheetIndex === sheetIndex) searchHitPaths.add(match.path);
    }
    const currentSearchPath =
      searchCurrent && searchCurrent.sheetIndex === sheetIndex ? searchCurrent.path : "";

    const allNodes = [];
    const assignDepth = (node, depth) => {
      node.depth = depth;
      allNodes.push(node);
      for (const child of node.children) assignDepth(child, depth + 1);
    };
    assignDepth(rootTree, 0);
    renderedNodes = allNodes;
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
      const isSearchCurrent = Boolean(currentSearchPath) && node.path === currentSearchPath;
      if (node.json && node.json === selectedJson) el.classList.add("xm-selected");
      else if (!node.json && isSearchCurrent) el.classList.add("xm-selected");
      if (searchHitPaths.has(node.path)) el.classList.add("xm-search-hit");
      const label = document.createElement("span");
      label.className = "xm-label";
      label.textContent = node.title || t("未命名", "Untitled");
      el.appendChild(label);
      if (node.hasChildren) {
        const toggle = document.createElement("span");
        toggle.className = "xm-toggle";
        toggle.textContent = node.collapsed ? "+" : "−";
        toggle.title = node.collapsed ? t("展开", "Expand") : t("折叠", "Collapse");
        toggle.addEventListener("click", (event) => {
          event.stopPropagation();
          if (collapsed.has(node.path)) collapsed.delete(node.path);
          else collapsed.add(node.path);
          renderSheet();
        });
        el.appendChild(toggle);
      }
      if (node.raw.notes) el.title = node.raw.notes;
      el.addEventListener("click", (event) => {
        event.stopPropagation();
        if (editable) {
          if (node.json && selectedJson !== node.json) {
            selectedJson = node.json;
            renderSheet();
          }
          return;
        }
        if (!node.hasChildren) return;
        if (collapsed.has(node.path)) collapsed.delete(node.path);
        else collapsed.add(node.path);
        renderSheet();
      });
      el.addEventListener("dblclick", (event) => {
        event.stopPropagation();
        if (editable) startInlineEdit(node);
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

    const rightChildren = [];
    const leftChildren = [];
    rootTree.children.forEach((child, index) => {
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

    // Branch colors: root children in palette order; descendants inherit.
    const colorFor = (node) => {
      if (node.raw.color) return node.raw.color;
      if (node.depth === 0) return "";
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
        const fill = node.raw.color || "";
        el.style.background = fill || "var(--primary)";
        el.style.borderColor = fill || "var(--primary)";
        el.style.color = fill ? "#ffffff" : "var(--primary-fg)";
      } else if (node.depth === 1) {
        el.style.borderColor = color;
        el.style.background = color;
        el.style.color = "#ffffff";
      } else {
        el.style.borderColor = color;
      }
    }
    applyZoom();
    updateEditButtons();
    updateExportControls();
    updateHint();
    updateSearchUi();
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
  qAct("xm-undo").addEventListener("click", () => undo());
  qAct("xm-redo").addEventListener("click", () => redo());
  qAct("xm-add-child").addEventListener("click", () => addChildTopic());
  qAct("xm-add-sibling").addEventListener("click", () => addSiblingTopic());
  qAct("xm-duplicate").addEventListener("click", () => duplicateSelectedTopic());
  qAct("xm-rename").addEventListener("click", () => renameSelectedTopic());
  qAct("xm-delete").addEventListener("click", () => deleteSelectedTopic());
  qAct("xm-note").addEventListener("click", () => editSelectedNotes());
  qAct("xm-move-up").addEventListener("click", () => moveSelectedTopic(-1));
  qAct("xm-move-down").addEventListener("click", () => moveSelectedTopic(1));
  qAct("xm-outdent").addEventListener("click", () => outdentSelectedTopic());
  qAct("xm-indent").addEventListener("click", () => indentSelectedTopic());
  fillInputEl.addEventListener("input", () => setSelectedFill(fillInputEl.value));
  fillInputEl.addEventListener("change", () => setSelectedFill(fillInputEl.value));
  qAct("xm-fill-reset").addEventListener("click", () => clearSelectedFill());
  qAct("xm-add-sheet").addEventListener("click", () => addSheet());
  qAct("xm-duplicate-sheet").addEventListener("click", () => duplicateCurrentSheet());
  qAct("xm-rename-sheet").addEventListener("click", () => renameCurrentSheet());
  qAct("xm-delete-sheet").addEventListener("click", () => deleteCurrentSheet());
  qAct("xm-export-md").addEventListener("click", () => void exportCurrentSheetMarkdown());
  qAct("xm-save").addEventListener("click", () => {
    commitPendingEdits();
    onSaveRequest?.();
  });
  qAct("xm-search-prev").addEventListener("click", () => {
    if (flushPendingSearch()) return;
    jumpSearch(-1);
  });
  qAct("xm-search-next").addEventListener("click", () => {
    if (flushPendingSearch()) return;
    jumpSearch(1);
  });
  searchInputEl.addEventListener("input", () => {
    searchPending = true;
    clearTimeout(searchTimer);
    searchTimer = setTimeout(() => {
      searchTimer = 0;
      searchPending = false;
      if (disposed) return;
      searchQuery = String(searchInputEl.value ?? "");
      applySearchQuery();
    }, 120);
  });
  searchInputEl.addEventListener("search", () => {
    if (searchInputEl.value !== searchQuery) {
      searchPending = true;
      flushPendingSearch();
    }
  });
  searchInputEl.addEventListener("keydown", (event) => {
    if (event.isComposing) return;
    if (event.key === "Enter") {
      event.preventDefault();
      if (flushPendingSearch()) return;
      jumpSearch(event.shiftKey ? -1 : 1);
    } else if (event.key === "Escape") {
      event.preventDefault();
      clearSearch();
      searchInputEl.blur();
    }
  });
  sheetSelectEl.addEventListener("change", () => {
    sheetIndex = Math.min(Math.max(0, Number(sheetSelectEl.value) || 0), sheets.length - 1);
    collapsed = new Set();
    selectedJson = sheets[sheetIndex]?.root?._raw || null;
    undoStack.length = 0;
    redoStack.length = 0;
    searchCurrent = null;
    refreshSearchForDataChange();
    renderSheet();
    fitWidth();
  });

  let keyListenerAttached = false;
  let editor;
  try {
    sourceBytes = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    try {
      zip = await ZipArchive.loadAsync(sourceBytes);
    } catch {
      zip = null;
    }
    if (zip) {
      const jsonFile = zip.file("content.json");
      if (jsonFile) {
        const parsed = JSON.parse(await jsonFile.async("string"));
        rawData = Array.isArray(parsed) ? parsed : [parsed];
        sheets = rawData
          .map((sheet, index) => ({
            title: String(sheet?.title || `Sheet ${index + 1}`),
            root: topicFromJson(sheet?.rootTopic),
          }))
          .filter((sheet) => sheet.root);
        editable = sheets.length > 0 && !readOnly;
      }
    }
    if (!sheets.length) {
      sheets = await parseXmind(sourceBytes);
      editable = false;
    }
    if (!sheets.length) throw new Error(t("未找到思维导图内容", "No mind map content found"));
    if (disposed) {
      return {
        kind: "xmind",
        getState: () => ({}),
        setSaveState,
        commitPendingEdits() {},
        dispose() {},
      };
    }
    if (editable) {
      editGroupEl.hidden = false;
      editGroupEl.style.display = "";
      editDividerEl.hidden = false;
      editDividerEl.style.display = "";
      savePillEl.textContent = t("已保存", "Saved");
      selectedJson = sheets[0]?.root?._raw || null;
    } else {
      savePillEl.textContent = t("只读", "Read-only");
    }
    sheetIndex = Math.min(Math.max(0, initialSheetIndex || 0), sheets.length - 1);
    if (editable) selectedJson = sheets[sheetIndex]?.root?._raw || null;
    refreshSheetSelect();
    statusEl.hidden = true;
    viewportEl.hidden = false;
    renderSheet();
    fitWidth();
    if (typeof window !== "undefined") {
      window.addEventListener("keydown", onKeyDown);
      keyListenerAttached = true;
    }
    void refreshDocumentBaseName();
    const cleanup = () => {
      disposed = true;
      if (exportNoticeTimer) {
        clearTimeout(exportNoticeTimer);
        exportNoticeTimer = 0;
      }
      offLanguage();
      closeEditorModal();
      if (keyListenerAttached) window.removeEventListener("keydown", onKeyDown);
      rootEl.remove();
    };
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
        commitPendingEdits,
        exportBytes,
        dispose: () => {
          cancelAnimationFrame(fitRaf);
          ro.disconnect();
          cleanup();
        },
      };
    } else {
      editor = {
        kind: "xmind",
        getState: () => ({ sheetIndex }),
        setSaveState,
        commitPendingEdits,
        exportBytes,
        dispose: cleanup,
      };
    }
  } catch (err) {
    updateExportControls();
    const message = err instanceof Error ? err.message : String(err);
    statusEl.dataset.state = "error";
    statusEl.textContent = `${t("无法打开 XMind 文件。", "Unable to open XMind file.")}\n${message}`;
    editor = {
      kind: "xmind",
      getState: () => ({}),
      setSaveState,
      commitPendingEdits() {},
      exportBytes: async () =>
        sourceBytes.buffer.slice(
          sourceBytes.byteOffset,
          sourceBytes.byteOffset + sourceBytes.byteLength,
        ),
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
