/**
 * Unified Office Studio entry controller for Orca custom editor frames.
 * Dispatches `.pptx`/`.pptm`/`.ppsx`/`.potx`, `.docx`/`.docm`, and `.xlsx`/`.xlsm`
 * into dedicated lossless OOXML editors and syncs binary bytes with Orca.
 */

import { applyI18n, getLang, initI18n, onLanguageChange, setLang, t } from "./i18n.mjs";
import { ICONS } from "./icons.mjs";

// Load only the editor implementation needed by the opened format.
const EDITOR_LOADERS = Object.freeze({
  pptx: () => import("./pptx-ui.mjs").then((mod) => mod.mountPptxEditor),
  docx: () => import("./docx-ui.mjs").then((mod) => mod.mountDocxEditor),
  xlsx: () => import("./xlsx-ui.mjs").then((mod) => mod.mountXlsxEditor),
  xmind: () => import("./xmind-ui.mjs").then((mod) => mod.mountXmindViewer),
  excalidraw: () => import("./excalidraw-ui.mjs").then((mod) => mod.mountExcalidrawViewer),
  markdown: () => import("./markdown-ui.mjs").then((mod) => mod.mountMarkdownEditor),
});

const statusViewEl = document.getElementById("status-view");
const modeRootEl = document.getElementById("mode-root");

const DEBOUNCE_SYNC_MS = 350;

const OFFICE_EDITOR_KINDS = new Set(["pptx", "docx", "xlsx"]);

const FORMAT_MAP = Object.freeze({
  pptx: "pptx",
  pptm: "pptx",
  ppsx: "pptx",
  ppsm: "pptx",
  potx: "pptx",
  potm: "pptx",
  docx: "docx",
  docm: "docx",
  dotx: "docx",
  dotm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
  xltx: "xlsx",
  xltm: "xlsx",
  xmind: "xmind",
  excalidraw: "excalidraw",
  doc: "legacy",
  dot: "legacy",
  xls: "legacy",
  xlt: "legacy",
  ppt: "legacy",
  pps: "legacy",
  pot: "legacy",
  md: "markdown",
  mdx: "markdown",
  markdown: "markdown",
  mdown: "markdown",
  mkd: "markdown",
});

function cleanFileType(fileType) {
  return String(fileType || "").trim().replace(/^\.+/, "").toLowerCase();
}

function toArrayBuffer(value) {
  if (value instanceof ArrayBuffer) return value;
  if (ArrayBuffer.isView(value)) {
    return value.buffer.slice(value.byteOffset, value.byteOffset + value.byteLength);
  }
  return new Uint8Array(value || []).buffer;
}

function bytesToBase64(value) {
  const bytes = value instanceof Uint8Array ? value : new Uint8Array(toArrayBuffer(value));
  let binary = "";
  const chunk = 0x8000;
  for (let index = 0; index < bytes.length; index += chunk) {
    binary += String.fromCharCode.apply(null, bytes.subarray(index, index + chunk));
  }
  return btoa(binary);
}

function base64ToBytes(base64) {
  const binary = atob(base64);
  const bytes = new Uint8Array(binary.length);
  for (let index = 0; index < binary.length; index++) {
    bytes[index] = binary.charCodeAt(index);
  }
  return bytes;
}

async function requestLegacyConversion(direction, fileType, bytes) {
  const bridge = window.orca?.plugin;
  if (!bridge || typeof bridge.request !== "function") {
    throw new Error(
      t("旧格式转换服务不可用。", "Legacy conversion service is unavailable."),
    );
  }
  const inputBytes = new Uint8Array(toArrayBuffer(bytes));
  if (!inputBytes.length) throw new Error(t("文件内容为空。", "File content is empty."));
  const normalizedType = cleanFileType(fileType);
  const begin = await bridge.request(
    "legacy.begin",
    { direction, fileType: normalizedType, totalBytes: inputBytes.length },
    { timeoutMs: 30000 },
  );
  if (!begin || typeof begin.id !== "string") {
    throw new Error(t("旧格式转换服务返回了无效结果。", "Legacy conversion returned an invalid result."));
  }
  const id = begin.id;
  const rawChunkSize = Number(begin.chunkSize);
  const chunkSize =
    Number.isFinite(rawChunkSize) && rawChunkSize > 0
      ? Math.min(16 * 1024, Math.floor(rawChunkSize))
      : 16 * 1024;
  let transferEnded = false;
  try {
    let index = 0;
    for (let offset = 0; offset < inputBytes.length; offset += chunkSize) {
      const slice = inputBytes.subarray(offset, Math.min(inputBytes.length, offset + chunkSize));
      await bridge.request(
        "legacy.chunk",
        { id, index, dataBase64: bytesToBase64(slice) },
        { timeoutMs: 30000 },
      );
      index++;
    }
    const finished = await bridge.request("legacy.finish", { id }, { timeoutMs: 180000 });
    if (
      !finished ||
      typeof finished.fileType !== "string" ||
      !Number.isInteger(finished.totalBytes) ||
      finished.totalBytes <= 0
    ) {
      throw new Error(t("旧格式转换服务返回了无效结果。", "Legacy conversion returned an invalid result."));
    }
    const totalBytes = finished.totalBytes;
    const output = new Uint8Array(totalBytes);
    let offset = 0;
    while (offset < totalBytes) {
      const part = await bridge.request(
        "legacy.read",
        { id, offset, length: chunkSize },
        { timeoutMs: 30000 },
      );
      if (!part || typeof part.dataBase64 !== "string") {
        throw new Error(
          t("旧格式转换结果读取失败。", "Failed to read legacy conversion output."),
        );
      }
      const chunk = base64ToBytes(part.dataBase64);
      if (!chunk.length || offset + chunk.length > totalBytes) {
        throw new Error(
          t("旧格式转换结果读取失败。", "Failed to read legacy conversion output."),
        );
      }
      output.set(chunk, offset);
      offset += chunk.length;
      if (part.done || offset >= totalBytes) break;
    }
    if (offset !== totalBytes) {
      throw new Error(
        t("旧格式转换结果不完整。", "Legacy conversion output is incomplete."),
      );
    }
    transferEnded = true;
    return {
      fileType: cleanFileType(finished.fileType),
      bytes: output.buffer,
      converter: typeof finished.converter === "string" ? finished.converter : "",
    };
  } finally {
    if (!transferEnded) {
      try {
        await bridge.request("legacy.abort", { id }, { timeoutMs: 5000 });
      } catch {
        // best-effort cleanup
      }
    }
  }
}

function legacyConversionErrorMessage(err) {
  const detail = err instanceof Error ? err.message : String(err);
  if (/No legacy Office converter found/i.test(detail)) {
    return t(
      "未找到可用的旧格式转换器。请安装 Microsoft Office、WPS Office 或 LibreOffice（soffice）。",
      "No legacy Office converter is available. Install Microsoft Office, WPS Office, or LibreOffice (soffice).",
    );
  }
  if (/Unsupported legacy Office format/i.test(detail)) {
    return t("不支持的旧版 Office 格式。", "Unsupported legacy Office format.");
  }
  if (/File is too large for legacy conversion/i.test(detail)) {
    return t("文件过大，无法转换旧格式。", "File is too large for legacy conversion.");
  }
  return detail;
}

function getHostSaveAs() {
  try {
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

function sourceBaseName(doc) {
  let raw = "";
  for (const key of ["fileName", "filename", "name", "filePath", "path", "title"]) {
    const value = doc?.[key];
    if (typeof value === "string" && value.trim()) {
      raw = value.trim();
      break;
    }
  }
  const leaf = raw.split(/[\\/]/).pop() || "";
  const base = leaf.replace(/\.[^.]+$/, "").trim();
  return (base.replace(/[<>:"/\\|?*\u0000-\u001f]/g, "_").slice(0, 80) || "document");
}

function friendlyConverter(converter) {
  const key = String(converter || "").trim().toLowerCase();
  if (key === "word") return "Microsoft Word";
  if (key === "excel") return "Microsoft Excel";
  if (key === "powerpoint") return "Microsoft PowerPoint";
  if (key === "libreoffice" || key === "soffice") return "LibreOffice";
  if (key === "wps") return "WPS Office";
  if (key === "office") return "Microsoft Office";
  return converter || "Office";
}

const MODERN_EXT_BY_LEGACY = Object.freeze({
  doc: "docx",
  dot: "docx",
  xls: "xlsx",
  xlt: "xlsx",
  ppt: "pptx",
  pps: "pptx",
  pot: "pptx",
});

const OFFICE_MIME_BY_EXT = Object.freeze({
  docx: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
  docm: "application/vnd.ms-word.document.macroEnabled.12",
  dotx: "application/vnd.openxmlformats-officedocument.wordprocessingml.template",
  dotm: "application/vnd.ms-word.template.macroEnabled.12",
  xlsx: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
  xlsm: "application/vnd.ms-excel.sheet.macroEnabled.12",
  xltx: "application/vnd.openxmlformats-officedocument.spreadsheetml.template",
  xltm: "application/vnd.ms-excel.template.macroEnabled.12",
  pptx: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  pptm: "application/vnd.ms-powerpoint.presentation.macroEnabled.12",
  ppsx: "application/vnd.openxmlformats-officedocument.presentationml.slideshow",
  ppsm: "application/vnd.ms-powerpoint.slideshow.macroEnabled.12",
  potx: "application/vnd.openxmlformats-officedocument.presentationml.template",
  potm: "application/vnd.ms-powerpoint.template.macroEnabled.12",
});

function modernExtForLegacy(fileType) {
  const clean = cleanFileType(fileType);
  return MODERN_EXT_BY_LEGACY[clean] || clean;
}

function officeMimeType(ext) {
  return OFFICE_MIME_BY_EXT[cleanFileType(ext)] || "application/octet-stream";
}

function decorateOfficeBar(container, meta) {
  const rootEl = container.querySelector(".editor-root");
  const toolbarEl = rootEl?.querySelector(".toolbar");
  if (!rootEl || !toolbarEl) return null;
  const legacy = meta.mode === "legacy";
  const mode = legacy ? "legacy" : "standard";
  const originalExt = cleanFileType(meta.originalFileType).toUpperCase();
  const targetExt = cleanFileType(meta.targetType).toUpperCase();
  const tagText = legacy ? "兼容模式" : "标准模式";
  const summaryText = legacy
    ? "旧格式编辑 · 保存时自动写回原格式"
    : "OOXML 直接编辑 · 保存时原样写回";
  const engineLabel = legacy ? "转换引擎" : "编辑引擎";
  const actionText = legacy ? "另存为新版" : "另存为副本";
  const actionTitle = legacy ? "另存为新版 Office 格式" : "另存为 Office 副本";

  rootEl.classList.add(legacy ? "legacy-mode" : "standard-mode");
  rootEl.classList.add("office-mode");
  const bar = document.createElement("div");
  bar.className = `office-bar ${mode}`;
  bar.dataset.role = "office-bar";
  bar.dataset.mode = mode;
  bar.innerHTML = `
    <span class="office-tag">${tagText}</span>
    <span class="office-summary">${summaryText}</span>
    <span class="office-ext" data-i18n-skip></span>
    <span class="office-engine"><span>${engineLabel}</span><b data-i18n-skip></b></span>
    <span class="spacer"></span>
    <button type="button" data-act="office-save-as" class="btn office-save-as" title="${actionTitle}">${ICONS.download}<span>${actionText}</span><b data-i18n-skip></b></button>
    <span data-role="office-notice" class="office-notice" data-i18n-skip hidden></span>
  `;
  bar.querySelector(".office-ext").textContent = `.${originalExt}`;
  const engineNameEl = bar.querySelector(".office-engine b");
  const saveBtn = bar.querySelector('[data-act="office-save-as"]');
  saveBtn.querySelector("b").textContent = `.${targetExt}`;
  const noticeEl = bar.querySelector('[data-role="office-notice"]');
  let noticeState = null;

  function renderMeta() {
    engineNameEl.textContent = legacy
      ? friendlyConverter(meta.converter)
      : t("内置无损编辑器", "Built-in lossless editor");
    if (!noticeState) {
      noticeEl.hidden = true;
      noticeEl.textContent = "";
      noticeEl.classList.remove("error");
      return;
    }
    noticeEl.hidden = false;
    noticeEl.classList.toggle("error", noticeState.kind === "error");
    if (noticeState.kind === "working") {
      noticeEl.textContent = t("正在准备副本…", "Preparing copy…");
    } else if (noticeState.kind === "saved") {
      noticeEl.textContent = `${t("已另存为", "Saved as")} ${noticeState.filename}`;
    } else {
      noticeEl.textContent = `${t("另存失败：", "Save As failed: ")}${noticeState.message || ""}`;
    }
  }
  const offLanguage = onLanguageChange(renderMeta);
  const saveAs = getHostSaveAs();
  if (!saveAs) {
    saveBtn.hidden = true;
  } else {
    let saving = false;
    saveBtn.addEventListener("click", async () => {
      if (saving) return;
      saving = true;
      saveBtn.disabled = true;
      noticeState = { kind: "working" };
      renderMeta();
      try {
        const bytes = toArrayBuffer(await meta.getBytes());
        const filename = `${meta.sourceName || "document"}.${targetExt.toLowerCase()}`;
        const result = await saveAs({
          data: bytes,
          suggestedName: filename,
          mimeType: officeMimeType(targetExt),
        });
        if (result?.status === "cancelled" || result?.status === "canceled") {
          noticeState = null;
          renderMeta();
        } else {
          noticeState = { kind: "saved", filename };
          renderMeta();
        }
      } catch (err) {
        noticeState = {
          kind: "error",
          message: err instanceof Error ? err.message : String(err),
        };
        renderMeta();
      } finally {
        saving = false;
        saveBtn.disabled = false;
      }
    });
  }
  toolbarEl.insertAdjacentElement("afterend", bar);
  renderMeta();
  return offLanguage;
}

function wrapLegacyEditor(inner, originalFileType) {
  const exportOoxml = async () => toArrayBuffer(await inner.exportBytes());
  return {
    kind: "legacy",
    getState: () => inner.getState?.() || {},
    setSaveState: (kind, label) => inner.setSaveState?.(kind, label),
    commitPendingEdits: () => inner.commitPendingEdits?.(),
    relayout: () => inner.relayout?.(),
    exportOoxml,
    exportBytes: async () => {
      const ooxmlBytes = await exportOoxml();
      const converted = await requestLegacyConversion("fromOoxml", originalFileType, ooxmlBytes);
      return converted.bytes;
    },
    dispose: () => inner.dispose?.(),
  };
}

function detectFormat(fileType) {
  const cleaned = String(fileType || "").trim().replace(/^\.+/, "").toLowerCase();
  return FORMAT_MAP[cleaned] || null;
}

const hostState = {
  activeEditor: null,
  version: -1,
  readOnly: false,
  dirty: false,
  syncTimer: null,
  inFlightSync: null,
  loadSeq: 0,
  statusState: null,
  saveState: null,
  contentKind: "bytes",
};

function setStatus(kind, zh, en) {
  hostState.statusState = { kind, zh, en };
  statusViewEl.dataset.state = kind;
  statusViewEl.textContent = t(zh, en);
  statusViewEl.hidden = kind === "ready";
  modeRootEl.hidden = kind !== "ready";
}

function setEditorSaveState(editor, kind, zh, en) {
  hostState.saveState = { kind, zh, en };
  editor?.setSaveState(kind, t(zh, en));
}

function scheduleSync() {
  if (hostState.readOnly || !hostState.activeEditor) return;
  hostState.dirty = true;
  setEditorSaveState(hostState.activeEditor, "dirty", "已修改", "Modified");
  if (hostState.syncTimer) clearTimeout(hostState.syncTimer);
  hostState.syncTimer = setTimeout(() => {
    hostState.syncTimer = null;
    void flushSync();
  }, DEBOUNCE_SYNC_MS);
}

async function flushSync() {
  if (hostState.syncTimer) {
    clearTimeout(hostState.syncTimer);
    hostState.syncTimer = null;
  }
  const editor = hostState.activeEditor;
  if (!hostState.dirty || hostState.readOnly || !editor || !window.orca?.document) {
    return;
  }
  if (hostState.inFlightSync) {
    await hostState.inFlightSync;
    if (!hostState.dirty) return;
  }

  const run = async () => {
    hostState.dirty = false;
    setEditorSaveState(editor, "saving", "保存中…", "Saving…");
    try {
      const content =
        hostState.contentKind === "text"
          ? { kind: "text", text: await editor.exportText() }
          : { kind: "bytes", bytes: await editor.exportBytes() };
      await window.orca.document.applyEdit({
        baseVersion: hostState.version,
        content,
      });
      if (!hostState.dirty) {
        setEditorSaveState(editor, "saved", "已保存", "Saved");
      }
    } catch (err) {
      hostState.dirty = true;
      const code = err?.code || "";
      if (code === "conflict") {
        setEditorSaveState(editor, "error", "外部修改冲突", "External change conflict");
      } else if (code === "too_large") {
        setEditorSaveState(editor, "error", "文件过大", "File too large");
      } else {
        setEditorSaveState(editor, "error", "保存失败", "Save failed");
      }
    }
  };

  hostState.inFlightSync = run().finally(() => {
    hostState.inFlightSync = null;
  });
  await hostState.inFlightSync;
}

function attachLanguageSwitcher(root) {
  const pill = root.querySelector(".save-pill");
  if (!pill || root.querySelector('[data-role="lang-select"]')) return;
  const wrap = document.createElement("span");
  wrap.className = "lang-switch";
  wrap.setAttribute("data-i18n-skip", "");
  const select = document.createElement("select");
  select.className = "select-ctrl lang-select";
  select.setAttribute("data-role", "lang-select");
  select.title = "Language / 语言";
  for (const [value, label] of [["zh", "中文"], ["en", "English"]]) {
    const option = document.createElement("option");
    option.value = value;
    option.textContent = label;
    select.appendChild(option);
  }
  select.value = getLang();
  select.addEventListener("change", () => setLang(select.value));
  wrap.appendChild(select);
  pill.insertAdjacentElement("afterend", wrap);
}

 function refreshLanguageUi() {
  document.documentElement.lang = getLang() === "zh" ? "zh-CN" : "en";
  applyI18n(document.body);
  for (const select of document.querySelectorAll('[data-role="lang-select"]')) {
    select.value = getLang();
  }
  if (hostState.statusState && hostState.statusState.kind !== "ready") {
    const status = hostState.statusState;
    statusViewEl.textContent = t(status.zh, status.en);
  }
  if (hostState.saveState && hostState.activeEditor) {
    const save = hostState.saveState;
    hostState.activeEditor.setSaveState(save.kind, t(save.zh, save.en));
  }
}

onLanguageChange(refreshLanguageUi);

async function handleDocument(doc) {
  if (!doc || typeof doc !== "object") return;
  if (typeof doc.version === "number" && doc.version === hostState.version) return;

  const seq = ++hostState.loadSeq;
  hostState.version = typeof doc.version === "number" ? doc.version : hostState.version + 1;
  hostState.readOnly = Boolean(doc.readOnly);

  const content = doc.content;
  // Text documents (contentKind: "text") do not carry `fileType` in Orca's frame API;
  // each text entry page sets window.__OFFICE_FORMAT__ before loading this controller.
  const hint = typeof window.__OFFICE_FORMAT__ === "string" ? window.__OFFICE_FORMAT__ : null;
  const kind = detectFormat(doc.fileType) || (hint && FORMAT_MAP[hint]) || (content?.kind === "text" ? "markdown" : null);
  if (!kind) {
    setStatus(
      "error",
      `不支持的 Office 格式（${doc.fileType || "未知"}）。`,
      `Unsupported Office format (${doc.fileType || "unknown"}).`,
    );
    return;
  }

  const isTextKind = kind === "markdown" || kind === "excalidraw";
  if (isTextKind) {
    if (!content || content.kind !== "text" || typeof content.text !== "string") {
      setStatus(
        "error",
        "Orca 未提供该文件的文本内容。",
        "Orca did not provide the text content for this file.",
      );
      return;
    }
  } else if (!content || content.kind !== "bytes" || !(content.bytes instanceof ArrayBuffer)) {
    setStatus(
      "error",
      "Orca 未提供该文件的二进制内容。",
      "Orca did not provide the binary content for this file.",
    );
    return;
  }
  hostState.contentKind = isTextKind ? "text" : "bytes";

  const prevState = hostState.activeEditor?.kind === kind ? hostState.activeEditor.getState() : {};
  if (kind === "legacy") {
    setStatus(
      "loading",
      "正在转换旧格式文档…",
      "Converting legacy document…",
    );
  } else if (!hostState.activeEditor) {
    setStatus(
      "loading",
      `${kind.toUpperCase()} 文档加载中…`,
      `Loading ${kind.toUpperCase()} document…`,
    );
  }

  try {
    const tempHost = document.createElement("div");
    tempHost.className = "mode-inner";

    const mountOpts = {
      bytes: !isTextKind ? content.bytes : undefined,
      text: isTextKind ? content.text : undefined,
      fileType: doc.fileType,
      readOnly: kind === "excalidraw" ? true : hostState.readOnly,
      initialSlideIndex: prevState.slideIndex || 0,
      initialSheetIndex: prevState.sheetIndex || 0,
      initialPageIndex: prevState.pageIndex || 0,
      onDirty: scheduleSync,
      onSaveRequest: () => void flushSync(),
    };

    let nextEditor;
    let legacyConverted = null;
    if (kind === "legacy") {
      let converted;
      try {
        converted = await requestLegacyConversion("toOoxml", doc.fileType, content.bytes);
      } catch (err) {
        throw new Error(
          `${t("旧格式转换失败：", "Legacy conversion failed: ")}${legacyConversionErrorMessage(err)}`,
        );
      }
      if (seq !== hostState.loadSeq) return;
      const convertedKind = detectFormat(converted.fileType);
      const loadConverted = convertedKind ? EDITOR_LOADERS[convertedKind] : null;
      if (!loadConverted) {
        throw new Error(
          t(
            `旧格式转换结果不受支持：${converted.fileType}`,
            `Unsupported legacy conversion output: ${converted.fileType}`,
          ),
        );
      }
      const mountConverted = await loadConverted();
      if (seq !== hostState.loadSeq) return;
      const inner = await mountConverted(tempHost, {
        ...mountOpts,
        bytes: converted.bytes,
        fileType: doc.fileType,
      });
      legacyConverted = converted;
      nextEditor = wrapLegacyEditor(inner, doc.fileType);
    } else {
      const loadMount = EDITOR_LOADERS[kind];
      if (!loadMount) {
        throw new Error(`No editor loader for format: ${kind}`);
      }
      const mountEditor = await loadMount();
      if (seq !== hostState.loadSeq) return;
      nextEditor = await mountEditor(tempHost, mountOpts);
    }

    if (kind === "legacy" || OFFICE_EDITOR_KINDS.has(kind)) {
      const mounted = nextEditor;
      const originalFileType = doc.fileType;
      const disposeBar = decorateOfficeBar(tempHost, {
        mode: kind === "legacy" ? "legacy" : "standard",
        originalFileType,
        targetType:
          kind === "legacy" ? modernExtForLegacy(originalFileType) : cleanFileType(originalFileType),
        converter: kind === "legacy" ? legacyConverted?.converter : "",
        sourceName: sourceBaseName(doc),
        getBytes:
          kind === "legacy"
            ? async () => {
                await mounted.commitPendingEdits?.();
                const ooxmlBytes = await mounted.exportOoxml();
                const converted = await requestLegacyConversion(
                  "toModern",
                  originalFileType,
                  ooxmlBytes,
                );
                return toArrayBuffer(converted.bytes);
              }
            : async () => {
                await mounted.commitPendingEdits?.();
                return toArrayBuffer(await mounted.exportBytes());
              },
      });
      if (disposeBar) {
        const baseDispose = mounted.dispose?.bind(mounted);
        nextEditor = {
          ...mounted,
          dispose: () => {
            try {
              disposeBar();
            } catch {
              // listener cleanup is best-effort
            }
            baseDispose?.();
          },
        };
      }
    }

    if (seq !== hostState.loadSeq) {
      nextEditor.dispose();
      return;
    }

    if (hostState.activeEditor) {
      hostState.activeEditor.dispose();
    }
    modeRootEl.textContent = "";
    modeRootEl.appendChild(tempHost);
    hostState.activeEditor = nextEditor;
    hostState.dirty = false;
    hostState.saveState = null;
    applyI18n(modeRootEl);
    attachLanguageSwitcher(modeRootEl);
    setStatus("ready", "", "");
    requestAnimationFrame(() => {
      try {
        nextEditor.relayout?.();
      } catch {
        // layout refresh is best-effort
      }
    });
  } catch (err) {
    if (seq !== hostState.loadSeq) return;
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("error", `无法打开文档。\n${msg}`, `Unable to open document.\n${msg}`);
  }
}

 async function start() {
  await initI18n();
  document.documentElement.lang = getLang() === "zh" ? "zh-CN" : "en";
  applyI18n(document.body);
  const api = window.orca;
  if (!api || !api.document) {
    setStatus(
      "error",
      "Orca 自定义编辑器 API 不可用。",
      "Orca custom editor API is unavailable.",
    );
    return;
  }
  api.on?.("editor.flush", () => {
    hostState.activeEditor?.commitPendingEdits?.();
    return flushSync();
  });
  api.document.onDidChange((doc) => {
    void handleDocument(doc);
  });
  try {
    const initial = await api.document.get();
    await handleDocument(initial);
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    setStatus("error", `加载文档失败。\n${msg}`, `Failed to load document.\n${msg}`);
  }
}

void start();
