/**
 * Unified Office Studio entry controller for Orca custom editor frames.
 * Dispatches `.pptx`/`.pptm`/`.ppsx`/`.potx`, `.docx`/`.docm`, and `.xlsx`/`.xlsm`
 * into dedicated lossless OOXML editors and syncs binary bytes with Orca.
 */

import { mountPptxEditor } from "./pptx-ui.mjs";
import { mountDocxEditor } from "./docx-ui.mjs";
import { mountXlsxEditor } from "./xlsx-ui.mjs";
import { applyI18n, getLang, initI18n, onLanguageChange, setLang, t } from "./i18n.mjs";

const statusViewEl = document.getElementById("status-view");
const modeRootEl = document.getElementById("mode-root");

const DEBOUNCE_SYNC_MS = 350;

const FORMAT_MAP = Object.freeze({
  pptx: "pptx",
  pptm: "pptx",
  ppsx: "pptx",
  potx: "pptx",
  docx: "docx",
  docm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
});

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
      const bytes = await editor.exportBytes();
      await window.orca.document.applyEdit({
        baseVersion: hostState.version,
        content: { kind: "bytes", bytes },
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

  const kind = detectFormat(doc.fileType);
  if (!kind) {
    setStatus(
      "error",
      `不支持的 Office 格式（${doc.fileType || "未知"}）。`,
      `Unsupported Office format (${doc.fileType || "unknown"}).`,
    );
    return;
  }

  const content = doc.content;
  if (!content || content.kind !== "bytes" || !(content.bytes instanceof ArrayBuffer)) {
    setStatus(
      "error",
      "Orca 未提供该文件的二进制内容。",
      "Orca did not provide the binary content for this file.",
    );
    return;
  }

  const prevState = hostState.activeEditor?.kind === kind ? hostState.activeEditor.getState() : {};
  if (!hostState.activeEditor) {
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
      bytes: content.bytes,
      fileType: doc.fileType,
      readOnly: hostState.readOnly,
      initialSlideIndex: prevState.slideIndex || 0,
      initialSheetIndex: prevState.sheetIndex || 0,
      onDirty: scheduleSync,
      onSaveRequest: () => void flushSync(),
    };

    const nextEditor =
      kind === "pptx"
        ? await mountPptxEditor(tempHost, mountOpts)
        : kind === "docx"
          ? await mountDocxEditor(tempHost, mountOpts)
          : await mountXlsxEditor(tempHost, mountOpts);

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
