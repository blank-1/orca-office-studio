import test from "node:test";
import assert from "node:assert/strict";
import { renderMarkdown } from "./editor/markdown-ui.mjs";

const PNG_DATA_URI =
  "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";

test("Markdown renders raster data URI images with escaped alt and lazy loading", () => {
  const alt = 'diagram "1" <tag> & more';
  const html = renderMarkdown(`Before ![${alt}](${PNG_DATA_URI}) after`);

  assert.ok(html.includes("<img "));
  assert.ok(html.includes('class="md-image md-image-inline"'));
  assert.ok(html.includes(`src="${PNG_DATA_URI}"`));
  assert.ok(html.includes('alt="diagram &quot;1&quot; &lt;tag&gt; &amp; more"'));
  assert.ok(html.includes('loading="lazy"'));
  assert.ok(!html.includes("<tag>"));
});

test("Markdown supports jpeg, gif and webp raster data URIs and ignores code spans", () => {
  for (const mime of ["jpeg", "jpg", "gif", "webp"]) {
    const html = renderMarkdown(`![x](data:image/${mime};base64,AAAA+/==)`);
    assert.ok(html.includes("<img "), mime);
    assert.ok(html.includes(`src="data:image/${mime};base64,AAAA+/=="`), mime);
  }
  const codeHtml = renderMarkdown(`\`![x](${PNG_DATA_URI})\``);
  assert.ok(!codeHtml.includes("<img"));
  assert.ok(codeHtml.includes("<code>"));
});

test("Markdown keeps SVG, unsafe schemes and malformed data URIs as textual placeholders", () => {
  const svg = "data:image/svg+xml;base64,PHN2ZyBvbmxvYWQ9YWxlcnQoMSk+";
  const cases = [
    `![svg](${svg})`,
    "![js](javascript:alert(1))",
    "![vb](vbscript:msgbox(1))",
    "![empty](data:image/png;base64,)",
    "![raw](data:image/png,notbase64)",
    "![bad](data:image/png;base64,not!valid)",
  ];
  for (const markdown of cases) {
    const html = renderMarkdown(markdown);
    assert.ok(!html.includes("<img"), markdown);
    assert.ok(!html.includes("<a "), markdown);
    assert.ok(html.includes('<span class="md-image">'), markdown);
  }
  const xssHtml = renderMarkdown(`![<svg onload=alert(1)>](${svg})`);
  assert.ok(!xssHtml.includes("<svg"));
  assert.ok(xssHtml.includes("&lt;svg onload=alert(1)&gt;"));
});

test("Markdown renders http(s) image URLs as escaped external-link placeholders", () => {
  const html = renderMarkdown('![chart "A" <B>](https://example.com/chart.png?w=1&h=2)');
  assert.ok(!html.includes("<img"));
  assert.ok(
    html.includes(
      '<a class="md-image md-image-link" href="https://example.com/chart.png?w=1&amp;h=2" target="_blank" rel="noreferrer">',
    ),
  );
  assert.ok(html.includes("&quot;A&quot; &lt;B&gt;"));
  const httpHtml = renderMarkdown("![logo](http://example.com/logo.png)");
  assert.ok(httpHtml.includes('href="http://example.com/logo.png"'));
  assert.ok(!httpHtml.includes("<img"));
});

test("Markdown default renderer keeps HTML escaped and task checkboxes disabled", () => {
  const html = renderMarkdown("# Title\n\n- [x] done\n\n<script>alert(1)</script>");
  assert.ok(html.includes("<h1>Title</h1>"));
  assert.ok(html.includes('data-md-task="2" disabled checked'));
  assert.ok(!html.includes("<script>"));
  assert.ok(html.includes("&lt;script&gt;alert(1)&lt;/script&gt;"));
  const live = renderMarkdown("- [ ] todo", { interactive: true });
  assert.ok(!live.includes(" disabled"));
});
