/**
 * Markdown viewer / editor with live preview for Orca custom editor frames.
 * - Plain `.md` text documents: edits are synced as text through `exportText()`.
 * - Preview is rendered with a small dependency-free renderer (raw HTML is escaped).
 * - UI strings are translated by i18n.mjs; document text is never translated.
 */

import { ICONS } from "./icons.mjs";
import { onLanguageChange, t } from "./i18n.mjs";

/**
 * Find literal, case-insensitive, non-overlapping matches of `query` in `text`.
 * Returns the start index of each match. Exported for tests.
 */
export function findSourceMatches(text, query) {
  const source = String(text ?? "");
  const needle = String(query ?? "");
  if (!needle) return [];
  const escaped = needle.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const matcher = new RegExp(escaped, "gi");
  const matches = [];
  let match;
  while ((match = matcher.exec(source)) !== null) {
    matches.push(match.index);
    matcher.lastIndex = match.index + Math.max(1, match[0].length);
  }
  return matches;
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function safeUrl(url) {
  const raw = String(url || "").trim();
  if (/^(https?:|mailto:|#|\/|\.\/|\.\.\/)/i.test(raw)) return raw;
  return "#";
}

function decodeHtmlEntities(s) {
  return String(s)
    .replace(/&quot;/g, '"')
    .replace(/&gt;/g, ">")
    .replace(/&lt;/g, "<")
    .replace(/&amp;/g, "&");
}

// Only inline raster data URIs are previewed; SVG data URIs stay textual (XSS risk).
const DATA_RASTER_IMAGE_RE = /^data:image\/(?:png|jpe?g|gif|webp);base64,[a-z0-9+/]+={0,2}$/i;
const HTTP_IMAGE_RE = /^https?:\/\/[^\s"'<>\u0000]+$/i;

function inlineMarkdown(raw) {
  const code = [];
  let s = escapeHtml(raw);
  s = s.replace(/`([^`\n]+)`/g, (_, body) => {
    code.push(`<code>${body}</code>`);
    return `\u0000${code.length - 1}\u0000`;
  });
  s = s.replace(
    /!\[([^\]]*)\]\(([^)\s]+)(?:\s+&quot;[^&]*&quot;)?\)/g,
    (_, altEscaped, urlEscaped) => {
      const alt = decodeHtmlEntities(altEscaped);
      const url = decodeHtmlEntities(urlEscaped);
      const label = `[${t("图片", "image")}${alt ? `: ${alt}` : ""}]`;
      let html;
      if (DATA_RASTER_IMAGE_RE.test(url)) {
        html = `<img class="md-image md-image-inline" src="${escapeHtml(url)}" alt="${escapeHtml(alt)}" loading="lazy">`;
      } else if (HTTP_IMAGE_RE.test(url)) {
        html = `<a class="md-image md-image-link" href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${escapeHtml(label)}</a>`;
      } else {
        html = `<span class="md-image">${escapeHtml(label)}</span>`;
      }
      code.push(html);
      return `\u0000${code.length - 1}\u0000`;
    },
  );
  s = s.replace(/\[([^\]]+)\]\(([^)\s]+)(?:\s+&quot;[^&]*&quot;)?\)/g, (_, label, url) => {
    const href = safeUrl(url);
    const external = /^https?:/i.test(href);
    return `<a href="${escapeHtml(href)}"${external ? ' target="_blank" rel="noreferrer"' : ""}>${label}</a>`;
  });
  // Autolinks: only safe http(s) URLs inside angle brackets become anchors.
  s = s.replace(
    /&lt;(https?:\/\/[^\s&]+(?:&amp;[^\s&]+)*)&gt;/gi,
    (match, urlEscaped) => {
      const url = decodeHtmlEntities(urlEscaped);
      if (!/^https?:\/\//i.test(url) || /[\s"'<>]/.test(url)) return match;
      code.push(
        `<a href="${escapeHtml(url)}" target="_blank" rel="noreferrer">${urlEscaped}</a>`,
      );
      return `\u0000${code.length - 1}\u0000`;
    },
  );
  s = s
    .replace(/\*\*([^*\n]+)\*\*/g, "<strong>$1</strong>")
    .replace(/__([^_\n]+)__/g, "<strong>$1</strong>")
    .replace(/~~([^~\n]+)~~/g, "<del>$1</del>")
    .replace(/(^|[^*])\*([^*\s][^*\n]*?)\*/g, "$1<em>$2</em>")
    .replace(/(^|[^_\w])_([^_\s][^_\n]*?)_/g, "$1<em>$2</em>");
  s = s.replace(/\u0000(\d+)\u0000/g, (_, index) => code[Number(index)]);
  return s;
}

function splitTableRow(line) {
  let value = String(line ?? "").trim();
  if (value.startsWith("|")) value = value.slice(1);
  if (value.endsWith("|")) value = value.slice(0, -1);
  return value.split("|").map((cell) => cell.trim());
}

const TABLE_SEPARATOR = /^\s*\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+\|?\s*$/;
const LIST_ITEM_RE = /^([ \t]*)([-*+]|\d+[.)])[ \t]+(.*)$/;
const HR_RE = /^\s*(?:-{3,}|\*{3,}|_{3,})\s*$/;
const CODE_LANG_RE = /^[A-Za-z0-9_+#.-]{1,32}$/;

function safeCodeLang(raw) {
  const token = String(raw ?? "").trim().split(/\s+/)[0] || "";
  return CODE_LANG_RE.test(token) ? token : "";
}

function indentWidth(whitespace) {
  return String(whitespace).replace(/\t/g, "    ").length;
}

function renderListBlock(rootLists) {
  const renderList = (list) =>
    `<${list.type}>${list.items
      .map((item) => `<li${item.cls}>${item.inner}${renderListBlock(item.children)}</li>`)
      .join("")}</${list.type}>`;
  return rootLists.map(renderList).join("");
}

function buildListBlock(lines, startIndex, interactive) {
  const rootLists = [];
  const stack = [];
  let lineIndex = startIndex;
  while (lineIndex < lines.length) {
    const line = lines[lineIndex];
    if (HR_RE.test(line)) break;
    const match = line.match(LIST_ITEM_RE);
    if (!match) break;
    const indent = indentWidth(match[1]);
    const type = /^\d/.test(match[2]) ? "ol" : "ul";
    const content = match[3];
    const task = content.match(/^\[([ xX])\]\s+(.*)$/);
    let inner;
    let cls = "";
    if (task) {
      const checked = task[1].toLowerCase() === "x" ? " checked" : "";
      const disabled = interactive ? "" : " disabled";
      cls = ' class="md-task"';
      inner = `<input type="checkbox" data-md-task="${lineIndex}"${disabled}${checked}> ${inlineMarkdown(task[2])}`;
    } else {
      inner = inlineMarkdown(content);
    }
    const item = { cls, inner, children: [] };

    while (stack.length && indent < stack[stack.length - 1].indent) stack.pop();
    const top = stack[stack.length - 1];
    if (top && indent === top.indent) {
      if (top.type === type) {
        top.list.items.push(item);
        top.item = item;
      } else {
        stack.pop();
        const parent = stack[stack.length - 1];
        const list = { type, items: [item] };
        if (parent) parent.item.children.push(list);
        else rootLists.push(list);
        stack.push({ indent, type, list, item });
      }
    } else if (top && indent > top.indent) {
      let childList = top.item.children[top.item.children.length - 1];
      if (!childList || childList.type !== type) {
        childList = { type, items: [] };
        top.item.children.push(childList);
      }
      childList.items.push(item);
      stack.push({ indent, type, list: childList, item });
    } else {
      let list = rootLists[rootLists.length - 1];
      if (!list || list.type !== type) {
        list = { type, items: [] };
        rootLists.push(list);
      }
      list.items.push(item);
      stack.push({ indent, type, list, item });
    }
    lineIndex++;
  }
  return { html: renderListBlock(rootLists), nextIndex: lineIndex };
}

/** Convert Markdown text to safe HTML. Exported for tests. */
export function renderMarkdown(source, options = {}) {
  const interactive = options.interactive === true;
  const lines = String(source ?? "").replace(/\r\n?/g, "\n").split("\n");
  const out = [];
  let inCode = false;
  let codeLines = [];
  let codeLang = "";
  let paragraph = [];

  const closeParagraph = () => {
    if (!paragraph.length) return;
    out.push(`<p>${paragraph.map((line) => inlineMarkdown(line)).join("<br>")}</p>`);
    paragraph = [];
  };
  const flushCode = () => {
    const body = escapeHtml(codeLines.join("\n"));
    if (codeLang) {
      const langClass = codeLang.replace(/[^A-Za-z0-9_-]/g, "-");
      out.push(
        `<div class="md-code-block" data-lang="${escapeHtml(codeLang)}"><span class="md-code-lang language-${langClass}">${escapeHtml(codeLang)}</span><pre><code>${body}</code></pre></div>`,
      );
    } else {
      out.push(`<pre><code>${body}</code></pre>`);
    }
    codeLines = [];
    codeLang = "";
  };

  for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
    const line = lines[lineIndex];
    const fence = line.match(/^\s*```(.*)$/);
    if (fence) {
      if (inCode) {
        flushCode();
        inCode = false;
      } else {
        closeParagraph();
        inCode = true;
        codeLines = [];
        codeLang = safeCodeLang(fence[1]);
      }
      continue;
    }
    if (inCode) {
      codeLines.push(line);
      continue;
    }
    if (!line.trim()) {
      closeParagraph();
      continue;
    }
    if (
      line.includes("|") &&
      lineIndex + 1 < lines.length &&
      TABLE_SEPARATOR.test(lines[lineIndex + 1])
    ) {
      closeParagraph();
      const header = splitTableRow(line);
      const spec = splitTableRow(lines[lineIndex + 1]);
      const aligns = header.map((_, index) => {
        const cell = spec[index] || "";
        const left = cell.startsWith(":");
        const right = cell.endsWith(":");
        if (left && right) return "center";
        if (right) return "right";
        if (left) return "left";
        return "";
      });
      const alignAttr = (index) => (aligns[index] ? ` class="md-align-${aligns[index]}"` : "");
      const rows = [];
      let rowIndex = lineIndex + 2;
      while (
        rowIndex < lines.length &&
        lines[rowIndex].trim() &&
        lines[rowIndex].includes("|") &&
        !/^\s*```/.test(lines[rowIndex])
      ) {
        rows.push(splitTableRow(lines[rowIndex]));
        rowIndex++;
      }
      const headHtml = header
        .map((cell, index) => `<th${alignAttr(index)}>${inlineMarkdown(cell)}</th>`)
        .join("");
      const bodyHtml = rows
        .map(
          (row) =>
            `<tr>${header
              .map((_, index) => `<td${alignAttr(index)}>${inlineMarkdown(row[index] ?? "")}</td>`)
              .join("")}</tr>`,
        )
        .join("");
      out.push(
        `<div class="md-table-wrap"><table><thead><tr>${headHtml}</tr></thead><tbody>${bodyHtml}</tbody></table></div>`,
      );
      lineIndex = rowIndex - 1;
      continue;
    }
    const heading = line.match(/^\s*(#{1,6})\s+(.*)$/);
    if (heading) {
      closeParagraph();
      const level = heading[1].length;
      out.push(`<h${level}>${inlineMarkdown(heading[2])}</h${level}>`);
      continue;
    }
    if (HR_RE.test(line)) {
      closeParagraph();
      out.push("<hr>");
      continue;
    }
    if (/^\s*>/.test(line)) {
      const quoteLines = [];
      let quoteIndex = lineIndex;
      while (quoteIndex < lines.length) {
        const quoteMatch = lines[quoteIndex].match(/^\s*>\s?(.*)$/);
        if (!quoteMatch) break;
        quoteLines.push(quoteMatch[1]);
        quoteIndex++;
      }
      closeParagraph();
      if (quoteLines.length === 1) {
        out.push(`<blockquote>${inlineMarkdown(quoteLines[0])}</blockquote>`);
      } else {
        out.push(
          `<blockquote><p>${quoteLines.map((quoteLine) => inlineMarkdown(quoteLine)).join("<br>")}</p></blockquote>`,
        );
      }
      lineIndex = quoteIndex - 1;
      continue;
    }
    if (LIST_ITEM_RE.test(line) && !HR_RE.test(line)) {
      closeParagraph();
      const { html, nextIndex } = buildListBlock(lines, lineIndex, interactive);
      out.push(html);
      lineIndex = nextIndex - 1;
      continue;
    }
    paragraph.push(line);
  }
  if (inCode) flushCode();
  closeParagraph();
  return out.join("\n");
}

export async function mountMarkdownEditor(
  container,
  { text, fileType, readOnly = false, onDirty, onSaveRequest },
) {
  let currentText = String(text ?? "");

  container.innerHTML = `
    <div class="editor-root md-root">
      <header class="toolbar md-toolbar">
        <span class="badge badge-md">${String(fileType || "MD").replace(/^\.+/, "").toUpperCase()}</span>
        <span data-role="md-meta" class="meta-text">0 字符</span>
        <span data-role="save-pill" class="save-pill" data-state="saved">${readOnly ? "只读" : "已保存"}</span>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-md="bold" class="btn btn-icon" title="加粗 (Ctrl+B)"><b>B</b></button>
          <button data-md="italic" class="btn btn-icon" title="斜体 (Ctrl+I)"><i>I</i></button>
          <button data-md="strike" class="btn btn-icon" title="删除线"><s>S</s></button>
          <button data-md="h1" class="btn btn-icon" title="标题 1">H1</button>
          <button data-md="h2" class="btn btn-icon" title="标题 2">H2</button>
          <button data-md="h3" class="btn btn-icon" title="标题 3">H3</button>
          <button data-md="hr" class="btn btn-icon icon-btn" title="分割线">${ICONS.mdHr}</button>
          <button data-md="quote" class="btn btn-icon icon-btn" title="引用">${ICONS.mdQuote}</button>
        </div>
        <div class="divider"></div>
        <div class="toolbar-group">
          <button data-md="inline-code" class="btn btn-icon icon-btn" title="行内代码">${ICONS.mdCode}</button>
          <button data-md="code-block" class="btn btn-icon" title="代码块">{ }</button>
          <button data-md="ul" class="btn btn-icon icon-btn" title="无序列表">${ICONS.bulletList}</button>
          <button data-md="ol" class="btn btn-icon icon-btn" title="有序列表">${ICONS.numberList}</button>
          <button data-md="task" class="btn btn-icon icon-btn" title="任务列表">${ICONS.mdTask}</button>
          <button data-md="table" class="btn btn-icon icon-btn" title="表格">${ICONS.mdTable}</button>
          <button data-md="link" class="btn btn-icon icon-btn" title="链接">${ICONS.mdLink}</button>
          <button data-md="image" class="btn btn-icon icon-btn" title="插入图片">${ICONS.mdImage}</button>
        </div>
        <span class="spacer"></span>
        <div class="toolbar-group md-view-group">
          <button data-md-view="split" class="btn btn-icon icon-btn active" title="分栏">${ICONS.mdSplit}</button>
          <button data-md-view="edit" class="btn btn-icon icon-btn" title="编辑">${ICONS.mdEdit}</button>
          <button data-md-view="preview" class="btn btn-icon icon-btn" title="预览">${ICONS.mdPreview}</button>
        </div>
        <div class="divider"></div>
        <button data-role="md-save" class="btn btn-primary" title="保存 (Ctrl+S)"${readOnly ? " disabled" : ""}>保存</button>
      </header>
      <div data-role="md-search-bar" class="search-bar" hidden>
        <input data-role="md-find" class="search-input" type="text" placeholder="查找…" title="查找" />
        <span data-role="md-count" class="meta-text">0 / 0</span>
        <button data-role="md-prev" class="btn btn-icon">‹</button>
        <button data-role="md-next" class="btn btn-icon">›</button>
        <input data-role="md-replace" class="search-input" type="text" placeholder="替换为…" title="替换为"${readOnly ? " disabled" : ""} />
        <button data-role="md-replace-current" class="btn" title="替换"${readOnly ? " disabled" : ""}>替换</button>
        <button data-role="md-replace-all" class="btn" title="全部替换"${readOnly ? " disabled" : ""}>全部替换</button>
        <span data-role="md-status" class="meta-text" hidden></span>
        <span class="spacer"></span>
        <button data-role="md-search-close" class="btn btn-icon" title="关闭">✕</button>
      </div>
      <div class="md-workspace" data-view-mode="split">
        <section class="md-pane md-edit-pane">
          <textarea data-role="md-textarea" class="md-textarea" spellcheck="false" placeholder="在此输入 Markdown…"${readOnly ? " readonly" : ""}></textarea>
        </section>
        <section class="md-pane md-preview-pane">
          <article data-role="md-preview" class="md-preview"></article>
        </section>
      </div>
    </div>
  `;

  const rootEl = container.querySelector(".md-root");
  const metaEl = rootEl.querySelector('[data-role="md-meta"]');
  const savePillEl = rootEl.querySelector('[data-role="save-pill"]');
  const saveBtn = rootEl.querySelector('[data-role="md-save"]');
  const textareaEl = rootEl.querySelector('[data-role="md-textarea"]');
  const previewEl = rootEl.querySelector('[data-role="md-preview"]');
  const workspaceEl = rootEl.querySelector(".md-workspace");
  const viewButtons = [...rootEl.querySelectorAll("[data-md-view]")];
  const mdButtons = [...rootEl.querySelectorAll("[data-md]")];
  const searchBarEl = rootEl.querySelector('[data-role="md-search-bar"]');
  const findInputEl = rootEl.querySelector('[data-role="md-find"]');
  const replaceInputEl = rootEl.querySelector('[data-role="md-replace"]');
  const searchCountEl = rootEl.querySelector('[data-role="md-count"]');
  const searchStatusEl = rootEl.querySelector('[data-role="md-status"]');
  const prevMatchBtn = rootEl.querySelector('[data-role="md-prev"]');
  const nextMatchBtn = rootEl.querySelector('[data-role="md-next"]');
  const replaceCurrentBtn = rootEl.querySelector('[data-role="md-replace-current"]');
  const replaceAllBtn = rootEl.querySelector('[data-role="md-replace-all"]');
  const searchCloseBtn = rootEl.querySelector('[data-role="md-search-close"]');
  let searchMatches = [];
  let searchIndex = -1;
  let replacedCount = 0;

  textareaEl.value = currentText;

  function updateMeta() {
    const value = textareaEl.value;
    metaEl.textContent = t(`${value.length} 字符`, `${value.length} chars`);
  }

  let previewFrame = 0;
  let scrollSyncFrame = 0;
  let scrollEchoFrame = 0;
  let scrollSyncSource = null;
  let scrollEchoTarget = null;

  function guardScrollEcho(target) {
    scrollEchoTarget = target;
    if (scrollEchoFrame) cancelAnimationFrame(scrollEchoFrame);
    scrollEchoFrame = requestAnimationFrame(() => {
      scrollEchoFrame = 0;
      scrollEchoTarget = null;
    });
  }

  function updatePreview() {
    const previousRange = previewEl.scrollHeight - previewEl.clientHeight;
    const ratio = previousRange > 0 ? previewEl.scrollTop / previousRange : 0;
    previewEl.innerHTML = renderMarkdown(textareaEl.value, { interactive: !readOnly });
    if (ratio <= 0) return;
    const nextRange = previewEl.scrollHeight - previewEl.clientHeight;
    if (nextRange <= 0) return;
    const nextTop = Math.round(ratio * nextRange);
    if (Math.abs(previewEl.scrollTop - nextTop) < 1) return;
    guardScrollEcho(previewEl);
    previewEl.scrollTop = nextTop;
  }

  function schedulePreview() {
    if (previewFrame) return;
    previewFrame = requestAnimationFrame(() => {
      previewFrame = 0;
      updatePreview();
    });
  }

  function applyScrollSync() {
    scrollSyncFrame = 0;
    const source = scrollSyncSource;
    scrollSyncSource = null;
    if (!source || workspaceEl.dataset.viewMode !== "split") return;
    const target = source === textareaEl ? previewEl : textareaEl;
    const sourceRange = source.scrollHeight - source.clientHeight;
    const targetRange = target.scrollHeight - target.clientHeight;
    if (sourceRange <= 0 || targetRange <= 0) return;
    const ratio = Math.min(1, Math.max(0, source.scrollTop / sourceRange));
    const nextTop = Math.round(ratio * targetRange);
    if (Math.abs(target.scrollTop - nextTop) < 1) return;
    guardScrollEcho(target);
    target.scrollTop = nextTop;
  }

  function handlePaneScroll(source) {
    if (scrollEchoTarget === source) return;
    if (workspaceEl.dataset.viewMode !== "split") return;
    scrollSyncSource = source;
    if (scrollSyncFrame) return;
    scrollSyncFrame = requestAnimationFrame(applyScrollSync);
  }

  function requestScrollSync(source) {
    if (workspaceEl.dataset.viewMode !== "split") return;
    scrollSyncSource = source;
    if (scrollSyncFrame) return;
    scrollSyncFrame = requestAnimationFrame(applyScrollSync);
  }

  const handleTextareaScroll = () => handlePaneScroll(textareaEl);
  const handlePreviewScroll = () => handlePaneScroll(previewEl);
  textareaEl.addEventListener("scroll", handleTextareaScroll, { passive: true });
  previewEl.addEventListener("scroll", handlePreviewScroll, { passive: true });

  function handleInput() {
    if (readOnly) return;
    currentText = textareaEl.value;
    updateMeta();
    schedulePreview();
    if (!searchBarEl.hidden) {
      refreshSearchMatches();
      clearSearchStatus();
    }
    onDirty?.();
  }

  function setViewMode(mode) {
    workspaceEl.dataset.viewMode = mode;
    for (const btn of viewButtons) {
      btn.classList.toggle("active", btn.dataset.mdView === mode);
    }
    if (scrollSyncFrame) {
      cancelAnimationFrame(scrollSyncFrame);
      scrollSyncFrame = 0;
    }
    scrollSyncSource = null;
    if (mode === "split") requestScrollSync(textareaEl);
  }

  function replaceSelection(before, after = before, placeholder = "") {
    if (readOnly) return;
    const start = textareaEl.selectionStart ?? textareaEl.value.length;
    const end = textareaEl.selectionEnd ?? start;
    const selected = textareaEl.value.slice(start, end) || placeholder;
    textareaEl.setRangeText(before + selected + after, start, end, "end");
    if (!textareaEl.value.slice(start, end)) {
      const caret = start + before.length + selected.length;
      textareaEl.setSelectionRange(caret, caret);
    }
    textareaEl.focus();
    handleInput();
  }

  function prefixLines(prefix) {
    if (readOnly) return;
    const value = textareaEl.value;
    const start = textareaEl.selectionStart ?? 0;
    const end = textareaEl.selectionEnd ?? start;
    const lineStart = value.lastIndexOf("\n", start - 1) + 1;
    const nextBreak = value.indexOf("\n", end);
    const lineEnd = nextBreak === -1 ? value.length : nextBreak;
    const block = value.slice(lineStart, lineEnd);
    const prefixed = block
      .split("\n")
      .map((line) => (line.startsWith(prefix) ? line : prefix + line))
      .join("\n");
    textareaEl.setRangeText(prefixed, lineStart, lineEnd, "end");
    textareaEl.focus();
    handleInput();
  }

  function handleFormat(action) {
    if (readOnly) return;
    switch (action) {
      case "bold":
        replaceSelection("**", "**", t("粗体", "bold"));
        break;
      case "italic":
        replaceSelection("*", "*", t("斜体", "italic"));
        break;
      case "strike":
        replaceSelection("~~", "~~", t("删除线", "strike"));
        break;
      case "inline-code":
        replaceSelection("`", "`", "code");
        break;
      case "h1":
        prefixLines("# ");
        break;
      case "h2":
        prefixLines("## ");
        break;
      case "h3":
        prefixLines("### ");
        break;
      case "hr": {
        const start = textareaEl.selectionStart ?? 0;
        const end = textareaEl.selectionEnd ?? start;
        const value = textareaEl.value;
        const before = value.slice(0, start);
        const after = value.slice(end);
        const prefix =
          before && !before.endsWith("\n\n") ? (before.endsWith("\n") ? "\n" : "\n\n") : "";
        const suffix =
          after && !after.startsWith("\n\n") ? (after.startsWith("\n") ? "\n" : "\n\n") : "";
        textareaEl.setRangeText(`${prefix}---${suffix}`, start, end, "end");
        textareaEl.focus();
        handleInput();
        break;
      }
      case "quote":
        prefixLines("> ");
        break;
      case "code-block": {
        const start = textareaEl.selectionStart ?? 0;
        const end = textareaEl.selectionEnd ?? start;
        const selected = textareaEl.value.slice(start, end) || "code";
        textareaEl.setRangeText("```\n" + selected + "\n```", start, end, "end");
        textareaEl.focus();
        handleInput();
        break;
      }
      case "ul":
        prefixLines("- ");
        break;
      case "ol":
        prefixLines("1. ");
        break;
      case "task":
        prefixLines("- [ ] ");
        break;
      case "table": {
        const start = textareaEl.selectionStart ?? 0;
        const end = textareaEl.selectionEnd ?? start;
        const value = textareaEl.value;
        const table = t(
          "| 列 1 | 列 2 |\n| --- | --- |\n| 内容 | 内容 |",
          "| Column 1 | Column 2 |\n| --- | --- |\n| Cell | Cell |",
        );
        const prefix = start > 0 && value[start - 1] !== "\n" ? "\n" : "";
        const suffix = end < value.length && value[end] !== "\n" ? "\n" : "";
        textareaEl.setRangeText(prefix + table + suffix, start, end, "end");
        textareaEl.focus();
        handleInput();
        break;
      }
      case "link": {
        const start = textareaEl.selectionStart ?? 0;
        const end = textareaEl.selectionEnd ?? start;
        const selected = textareaEl.value.slice(start, end) || t("链接文字", "link text");
        textareaEl.setRangeText(`[${selected}](https://)`, start, end, "end");
        textareaEl.focus();
        handleInput();
        break;
      }
      case "image": {
        const start = textareaEl.selectionStart ?? 0;
        const end = textareaEl.selectionEnd ?? start;
        const alt = textareaEl.value.slice(start, end) || t("图片描述", "alt text");
        textareaEl.setRangeText(`![${alt}](https://)`, start, end, "end");
        textareaEl.focus();
        handleInput();
        break;
      }
      default:
        break;
    }
  }

  function formatReplaceStatus(count) {
    return t(
      `已替换 ${count} 处`,
      `Replaced ${count === 1 ? "1 match" : `${count} matches`}`,
    );
  }

  function clearSearchStatus() {
    replacedCount = 0;
    searchStatusEl.hidden = true;
    searchStatusEl.textContent = "";
  }

  function setReplaceStatus(count) {
    replacedCount = count;
    searchStatusEl.textContent = formatReplaceStatus(count);
    searchStatusEl.hidden = false;
  }

  function updateSearchCount() {
    searchCountEl.textContent = searchMatches.length
      ? `${searchIndex + 1} / ${searchMatches.length}`
      : "0 / 0";
  }

  function refreshSearchMatches() {
    searchMatches = findSourceMatches(textareaEl.value, findInputEl.value);
    if (!searchMatches.length) searchIndex = -1;
    else if (searchIndex < 0) searchIndex = 0;
    else if (searchIndex >= searchMatches.length) searchIndex = searchMatches.length - 1;
    updateSearchCount();
  }

  function scrollSelectionIntoView(start) {
    if (typeof getComputedStyle !== "function") return;
    const viewHeight = textareaEl.clientHeight;
    if (!viewHeight) return;
    const linesBefore = textareaEl.value.slice(0, start).split("\n").length - 1;
    const lineHeight = Number.parseFloat(getComputedStyle(textareaEl).lineHeight) || 20;
    const lineTop = linesBefore * lineHeight;
    const viewTop = textareaEl.scrollTop;
    if (lineTop < viewTop) {
      textareaEl.scrollTop = Math.max(0, lineTop - lineHeight);
    } else if (lineTop + lineHeight > viewTop + viewHeight) {
      textareaEl.scrollTop = Math.max(0, lineTop - viewHeight / 2);
    }
  }

  function selectSearchMatch(index, focus) {
    if (index < 0 || index >= searchMatches.length) return;
    searchIndex = index;
    if (workspaceEl.dataset.viewMode === "preview") setViewMode("split");
    const start = searchMatches[index];
    const end = start + findInputEl.value.length;
    if (focus) textareaEl.focus();
    textareaEl.setSelectionRange(start, end);
    scrollSelectionIntoView(start);
    updateSearchCount();
  }

  function stepSearch(delta) {
    if (searchBarEl.hidden) return;
    const wasActive = searchIndex >= 0 && searchIndex < searchMatches.length;
    refreshSearchMatches();
    if (!searchMatches.length) return;
    let next;
    if (!wasActive) next = delta > 0 ? 0 : searchMatches.length - 1;
    else next = (searchIndex + delta + searchMatches.length) % searchMatches.length;
    selectSearchMatch(next, true);
  }

  function openSearch() {
    searchBarEl.hidden = false;
    findInputEl.focus();
    findInputEl.select();
  }

  function closeSearch() {
    searchBarEl.hidden = true;
    findInputEl.value = "";
    replaceInputEl.value = "";
    searchMatches = [];
    searchIndex = -1;
    clearSearchStatus();
    updateSearchCount();
    textareaEl.focus();
  }

  function replaceCurrentMatch() {
    if (readOnly || searchBarEl.hidden) return;
    const query = findInputEl.value;
    if (!query) return;
    refreshSearchMatches();
    if (!searchMatches.length) return;
    const replacement = replaceInputEl.value;
    const selStart = textareaEl.selectionStart ?? 0;
    const selEnd = textareaEl.selectionEnd ?? selStart;
    let index = -1;
    if (selEnd - selStart === query.length) {
      const selectedIndex = searchMatches.indexOf(selStart);
      if (selectedIndex >= 0) index = selectedIndex;
    }
    if (index < 0) index = searchIndex >= 0 ? searchIndex : 0;
    const start = searchMatches[index];
    textareaEl.setRangeText(replacement, start, start + query.length, "end");
    textareaEl.focus();
    handleInput();
    const nextStart = start + replacement.length;
    searchMatches = findSourceMatches(textareaEl.value, query);
    if (!searchMatches.length) {
      searchIndex = -1;
      updateSearchCount();
    } else {
      let nextIndex = searchMatches.findIndex((matchStart) => matchStart >= nextStart);
      if (nextIndex < 0) nextIndex = 0;
      selectSearchMatch(nextIndex, true);
    }
    setReplaceStatus(1);
  }

  function replaceAllMatches() {
    if (readOnly || searchBarEl.hidden) return;
    const query = findInputEl.value;
    if (!query) return;
    const matches = findSourceMatches(textareaEl.value, query);
    if (!matches.length) {
      refreshSearchMatches();
      return;
    }
    const replacement = replaceInputEl.value;
    const value = textareaEl.value;
    let next = "";
    let last = 0;
    for (const start of matches) {
      next += value.slice(last, start) + replacement;
      last = start + query.length;
    }
    next += value.slice(last);
    textareaEl.setRangeText(next, 0, value.length, "preserve");
    textareaEl.focus();
    handleInput();
    searchMatches = findSourceMatches(textareaEl.value, query);
    searchIndex = searchMatches.length ? 0 : -1;
    updateSearchCount();
    if (searchIndex === 0) selectSearchMatch(0, true);
    setReplaceStatus(matches.length);
  }

  findInputEl.addEventListener("input", () => {
    clearSearchStatus();
    searchIndex = 0;
    refreshSearchMatches();
    if (searchMatches.length) selectSearchMatch(0, false);
  });
  findInputEl.addEventListener("keydown", (event) => {
    if (event.key === "Enter") {
      event.preventDefault();
      stepSearch(event.shiftKey ? -1 : 1);
    }
  });
  prevMatchBtn.addEventListener("click", () => stepSearch(-1));
  nextMatchBtn.addEventListener("click", () => stepSearch(1));
  replaceCurrentBtn.addEventListener("click", replaceCurrentMatch);
  replaceAllBtn.addEventListener("click", replaceAllMatches);
  searchCloseBtn.addEventListener("click", closeSearch);
  rootEl.addEventListener("keydown", (event) => {
    const mod = event.ctrlKey || event.metaKey;
    if (mod && !event.altKey && event.key.toLowerCase() === "f") {
      event.preventDefault();
      openSearch();
      return;
    }
    if (event.key === "Escape" && !searchBarEl.hidden) {
      event.preventDefault();
      closeSearch();
    }
  });

  for (const btn of mdButtons) {
    btn.addEventListener("click", () => handleFormat(btn.dataset.md));
  }
  for (const btn of viewButtons) {
    btn.addEventListener("click", () => setViewMode(btn.dataset.mdView));
  }
  saveBtn.addEventListener("click", () => onSaveRequest?.());
  textareaEl.addEventListener("input", handleInput);
  function insertTabIndent(shift) {
    if (readOnly) return;
    const value = textareaEl.value;
    const start = textareaEl.selectionStart ?? 0;
    const end = textareaEl.selectionEnd ?? start;
    const lineStart = value.lastIndexOf("\n", start - 1) + 1;
    const nextBreak = value.indexOf("\n", end);
    const lineEnd = nextBreak === -1 ? value.length : nextBreak;
    const block = value.slice(lineStart, lineEnd);
    const lines = block.split("\n");
    const nextBlock = shift
      ? lines.map((line) => line.replace(/^(?: {1,2}|\t)/, "")).join("\n")
      : lines.map((line) => `  ${line}`).join("\n");
    if (!shift && start === end && lines.length === 1) {
      textareaEl.setRangeText("  ", start, end, "end");
    } else {
      textareaEl.setRangeText(nextBlock, lineStart, lineEnd, "end");
      textareaEl.setSelectionRange(lineStart, lineStart + nextBlock.length);
    }
    textareaEl.focus();
    handleInput();
  }

  function continueListOnEnter(event) {
    if (readOnly || event.shiftKey || event.altKey || event.ctrlKey || event.metaKey) return false;
    const value = textareaEl.value;
    const start = textareaEl.selectionStart ?? 0;
    const end = textareaEl.selectionEnd ?? start;
    const lineStart = value.lastIndexOf("\n", start - 1) + 1;
    const before = value.slice(lineStart, start);
    const match = /^(\s*)([-*+]|\d+[.)])\s+(?:\[([ xX])\]\s+)?/.exec(before);
    if (!match) return false;
    const lineEnd = value.indexOf("\n", start) === -1 ? value.length : value.indexOf("\n", start);
    const after = value.slice(start, lineEnd);
    if (!before.slice(match[0].length).trim() && !after.trim()) {
      event.preventDefault();
      textareaEl.setRangeText("", lineStart, lineEnd, "end");
      textareaEl.focus();
      handleInput();
      return true;
    }
    const marker = /^[-*+]$/.test(match[2])
      ? `${match[2]}${match[3] !== undefined ? " [ ]" : ""}`
      : `${Number.parseInt(match[2], 10) + 1}${match[2].slice(-1)}`;
    event.preventDefault();
    textareaEl.setRangeText(`\n${match[1]}${marker} `, start, end, "end");
    textareaEl.focus();
    handleInput();
    return true;
  }

  textareaEl.addEventListener("keydown", (event) => {
    const mod = event.ctrlKey || event.metaKey;
    const key = event.key.toLowerCase();
    if (mod && key === "s") {
      // Orca's save shortcut emits editor.flush, which commits and syncs.
      return;
    }
    if (!readOnly && !mod && event.key === "Tab") {
      event.preventDefault();
      insertTabIndent(event.shiftKey);
      return;
    }
    if (!mod && !readOnly && event.key === "Enter" && continueListOnEnter(event)) {
      return;
    }
    if (!mod || readOnly) return;
    if (key === "b") {
      event.preventDefault();
      handleFormat("bold");
    } else if (key === "i") {
      event.preventDefault();
      handleFormat("italic");
    }
  });
  previewEl.addEventListener("click", (event) => {
    const taskInput = event.target?.closest?.("input[data-md-task]");
    if (taskInput) {
      event.preventDefault();
      if (readOnly) return;
      const lineIndex = Number(taskInput.dataset.mdTask);
      const lines = textareaEl.value.split("\n");
      if (Number.isInteger(lineIndex) && typeof lines[lineIndex] === "string") {
        lines[lineIndex] = lines[lineIndex].replace(
          /^(\s*[-*+]\s+\[)([ xX])(\])/,
          (_, lead, mark, tail) => `${lead}${mark.toLowerCase() === "x" ? " " : "x"}${tail}`,
        );
        textareaEl.value = lines.join("\n");
        handleInput();
        updatePreview();
      }
      return;
    }
    const anchor = event.target?.closest?.("a[href]");
    if (!anchor) return;
    const href = anchor.getAttribute("href") || "";
    if (/^https?:/i.test(href) && window.orca?.shell?.openExternal) {
      event.preventDefault();
      void window.orca.shell.openExternal(href).catch(() => {});
    }
  });

  function setSaveState(kind, label) {
    savePillEl.dataset.state = kind;
    savePillEl.textContent = label;
  }

  const offLanguage = onLanguageChange(() => {
    updateMeta();
    updatePreview();
    if (!searchStatusEl.hidden && replacedCount) {
      searchStatusEl.textContent = formatReplaceStatus(replacedCount);
    }
  });

  if (readOnly) {
    for (const btn of mdButtons) btn.disabled = true;
    saveBtn.disabled = true;
    replaceInputEl.disabled = true;
    replaceCurrentBtn.disabled = true;
    replaceAllBtn.disabled = true;
  }
  updateMeta();
  updatePreview();

  return {
    kind: "markdown",
    getState: () => ({}),
    setSaveState,
    commitPendingEdits: () => {},
    exportText: async () => textareaEl.value,
    dispose: () => {
      if (previewFrame) cancelAnimationFrame(previewFrame);
      if (scrollSyncFrame) cancelAnimationFrame(scrollSyncFrame);
      if (scrollEchoFrame) cancelAnimationFrame(scrollEchoFrame);
      textareaEl.removeEventListener("scroll", handleTextareaScroll);
      previewEl.removeEventListener("scroll", handlePreviewScroll);
      offLanguage();
      rootEl.remove();
    },
  };
}
