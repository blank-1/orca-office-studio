import assert from "node:assert/strict";
import test from "node:test";
import { cloneTopicTree, sheetToMarkdown } from "./editor/xmind-ui.mjs";

test("cloneTopicTree deep clones with fresh ids and preserves notes, styles and buckets", () => {
  const original = {
    id: "topic-1",
    title: "Root branch",
    notes: { plain: { content: "Root note" } },
    style: { id: "style-1", properties: { "svg:fill": "#ff0000" } },
    structureClass: "org.xmind.ui.logic.right",
    children: {
      attached: [
        { id: "a1", title: "Attached 1", notes: { plain: { content: "Note A" } } },
        {
          id: "a2",
          title: "Attached 2",
          children: { attached: [{ id: "a2-1", title: "Grandchild" }] },
        },
      ],
      detached: [{ id: "d1", title: "Detached" }],
      summary: [{ id: "s1", title: "Summary" }],
      callout: [{ id: "c1", title: "Callout" }],
    },
  };
  const snapshot = JSON.stringify(original);
  let seq = 0;
  const clone = cloneTopicTree(original, () => `fresh-${++seq}`);

  assert.notEqual(clone, original);
  assert.equal(clone.id, "fresh-1");
  assert.equal(clone.children.attached[0].id, "fresh-2");
  assert.equal(clone.children.attached[1].id, "fresh-3");
  assert.equal(clone.children.attached[1].children.attached[0].id, "fresh-4");
  assert.equal(clone.children.detached[0].id, "fresh-5");
  assert.equal(clone.children.summary[0].id, "fresh-6");
  assert.equal(clone.children.callout[0].id, "fresh-7");

  assert.deepEqual(clone.notes, original.notes);
  assert.deepEqual(clone.style, original.style);
  assert.equal(clone.structureClass, original.structureClass);
  assert.equal(clone.children.attached[0].notes.plain.content, "Note A");
  assert.equal(clone.children.attached[1].title, "Attached 2");
  assert.equal(clone.children.attached[1].children.attached[0].title, "Grandchild");

  clone.title = "Changed";
  clone.notes.plain.content = "Changed note";
  clone.style.properties["svg:fill"] = "#000000";
  clone.children.attached[0].title = "Changed child";
  clone.children.attached[1].children.attached[0].children = { attached: [] };
  assert.equal(original.title, "Root branch");
  assert.equal(original.notes.plain.content, "Root note");
  assert.equal(original.style.properties["svg:fill"], "#ff0000");
  assert.equal(original.children.attached[0].title, "Attached 1");
  assert.equal(original.children.attached[1].children.attached[0].children, undefined);
  assert.equal(JSON.stringify(original), snapshot);
});

test("sheetToMarkdown renders nested headings, ordered children and notes", () => {
  const sheet = {
    id: "sheet-1",
    title: "规划",
    rootTopic: {
      id: "root",
      title: "产品 Roadmap",
      notes: { plain: { content: "根备注" } },
      children: {
        attached: [
          {
            id: "a1",
            title: "Alpha",
            children: { attached: [{ id: "a1-1", title: "Alpha child" }] },
          },
          {
            id: "a2",
            title: "Beta",
            notes: { plain: { content: "第一行\n第二行" } },
            children: { attached: [{ id: "a2-1", title: "Beta child" }] },
          },
        ],
        detached: [{ id: "d1", title: "Detached" }],
        summary: [{ id: "s1", title: "Summary" }],
        callout: [{ id: "c1", title: "Callout" }],
      },
    },
  };
  const snapshot = JSON.stringify(sheet);
  const markdown = sheetToMarkdown(sheet);
  assert.equal(JSON.stringify(sheet), snapshot);
  assert.deepEqual(markdown.split("\n"), [
    "# 产品 Roadmap",
    "  > 根备注",
    "  - Alpha",
    "    - Alpha child",
    "  - Beta",
    "    > 第一行",
    "    > 第二行",
    "    - Beta child",
    "  - Detached",
    "  - Summary",
    "  - Callout",
  ]);
});
