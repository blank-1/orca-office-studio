import test from "node:test";
import assert from "node:assert/strict";
import { findSourceMatches, renderMarkdown } from "./editor/markdown-ui.mjs";

test("Markdown renders nested bullet, ordered and task lists with source line indices", () => {
  const source = [
    "- [ ] parent",
    "  - [x] child",
    "    1. deep",
    "- after",
  ].join("\n");
  const live = renderMarkdown(source, { interactive: true });
  assert.equal(
    live,
    '<ul><li class="md-task"><input type="checkbox" data-md-task="0"> parent' +
      '<ul><li class="md-task"><input type="checkbox" data-md-task="1" checked> child' +
      "<ol><li>deep</li></ol></li></ul></li><li>after</li></ul>",
  );

  const staticHtml = renderMarkdown("- parent\n  - [x] done");
  assert.ok(staticHtml.includes('data-md-task="1" disabled checked'));
  assert.ok(staticHtml.includes("<ul><li>parent<ul>"));
});

test("Markdown groups consecutive blockquote lines into one blockquote", () => {
  const html = renderMarkdown("> first <b>x</b>\n> second **bold**");
  assert.ok(
    html.includes(
      "<blockquote><p>first &lt;b&gt;x&lt;/b&gt;<br>second <strong>bold</strong></p></blockquote>",
    ),
  );
  assert.equal(renderMarkdown("> 引用").trim(), "<blockquote>引用</blockquote>");
  assert.ok(!html.includes("<b>"));
});

test("Markdown keeps fenced code languages safe and syntax-visible", () => {
  const html = renderMarkdown("```js\nconst a = 1 < 2;\n```");
  assert.ok(html.includes('class="md-code-block"'));
  assert.ok(html.includes('data-lang="js"'));
  assert.ok(html.includes('class="md-code-lang language-js"'));
  assert.ok(html.includes("<pre><code>const a = 1 &lt; 2;</code></pre>"));

  const injected = renderMarkdown('```js" onmouseover="alert(1)\n<x>\n```');
  assert.ok(!injected.includes("onmouseover="));
  assert.ok(injected.includes("&lt;x&gt;"));
  assert.ok(!injected.includes("<x>"));
});

test("Markdown renders safe angle-bracket autolinks and blocks unsafe schemes", () => {
  const html = renderMarkdown(
    "<https://example.com/a?x=1&y=2> <javascript:alert(1)> <vbscript:msgbox(1)>",
  );
  assert.ok(
    html.includes(
      '<a href="https://example.com/a?x=1&amp;y=2" target="_blank" rel="noreferrer">https://example.com/a?x=1&amp;y=2</a>',
    ),
  );
  assert.ok(!html.includes('href="javascript:'));
  assert.ok(!html.includes('href="vbscript:'));
  assert.ok(html.includes("&lt;javascript:alert(1)&gt;"));
  assert.ok(html.includes("&lt;vbscript:msgbox(1)&gt;"));

  const code = renderMarkdown("`<https://example.com>`");
  assert.ok(!code.includes("<a "));
  assert.ok(code.includes("&lt;https://example.com&gt;"));
});

test("Markdown findSourceMatches matches literally, case-insensitively and without overlap", () => {
  assert.deepEqual(findSourceMatches("a.b A.B axb", "a.b"), [0, 4]);
  assert.deepEqual(findSourceMatches("a.*b a.*b", "a.*b"), [0, 5]);
  assert.deepEqual(findSourceMatches("(x)[y]+?$^ (x)[y]+?$^", "(x)[y]+?$^"), [0, 11]);
  assert.deepEqual(findSourceMatches("aaaa", "aa"), [0, 2]);
  assert.deepEqual(findSourceMatches("Hello hello HELLO", "hello"), [0, 6, 12]);
  assert.deepEqual(findSourceMatches("plain", ""), []);
  assert.deepEqual(findSourceMatches("plain", "missing"), []);
  assert.deepEqual(findSourceMatches(null, "x"), []);
});

test("Markdown escaped raw HTML throughout nested blocks", () => {
  const html = renderMarkdown(
    "- <img src=x onerror=alert(1)>\n  > <script>alert(2)</script>\n\n> <svg onload=alert(3)>",
  );
  assert.ok(!html.includes("<img"));
  assert.ok(!html.includes("<script"));
  assert.ok(!html.includes("<svg"));
  assert.ok(html.includes("&lt;script&gt;alert(2)&lt;/script&gt;"));
});
