import assert from "node:assert/strict";
import test from "node:test";
import {
  CLIPBOARD_PASTE_OFFSET,
  FONT_SIZE_MAX,
  FONT_SIZE_MIN,
  FONT_STYLE_BOLD,
  FONT_STYLE_ITALIC,
  fontSizeOfStyle,
  fontStyleBits,
  remapClipboardCells,
  rewriteVertexShape,
  setFontSizeStyle,
  shapeOfStyle,
  toggleFontStyle,
} from "./editor/drawio-ui.mjs";

test("Draw.io shape presets rewrite only shape tokens and preserve styling", () => {
  const base = "rounded=0;whiteSpace=wrap;html=1;fillColor=#dae8fc;fontColor=#111827;strokeColor=#6c8ebf;fontSize=14;";
  const ellipse = rewriteVertexShape(base, "ellipse");
  assert.ok(ellipse.startsWith("ellipse;"));
  assert.ok(ellipse.includes("fillColor=#dae8fc"));
  assert.ok(ellipse.includes("fontColor=#111827"));
  assert.ok(ellipse.includes("strokeColor=#6c8ebf"));
  assert.ok(ellipse.includes("fontSize=14"));
  assert.ok(!ellipse.includes("rounded="));
  assert.equal(shapeOfStyle(ellipse), "ellipse");

  const rhombus = rewriteVertexShape(base, "rhombus");
  assert.ok(rhombus.startsWith("rhombus;"));
  assert.equal(shapeOfStyle(rhombus), "rhombus");

  const rounded = rewriteVertexShape(ellipse, "rounded");
  assert.ok(rounded.startsWith("rounded=1;"));
  assert.equal(shapeOfStyle(rounded), "rounded");

  const rect = rewriteVertexShape(rounded, "rect");
  assert.ok(rect.startsWith("rounded=0;"));
  assert.equal(shapeOfStyle(rect), "rect");
  assert.equal(rewriteVertexShape(base, "unknown"), base);
});

test("Draw.io clipboard remaps ids/edges, drops dangling edges and offsets vertices", () => {
  let n = 0;
  const nextId = () => `new-${++n}`;
  const cloned = remapClipboardCells(
    [
      {
        id: "a",
        kind: "vertex",
        parentId: "root",
        style: "rounded=1;fillColor=#fff;",
        value: "A",
        geometry: { x: 10, y: 20, width: 100, height: 60 },
      },
      {
        id: "b",
        kind: "vertex",
        parentId: "root",
        style: "ellipse;fillColor=#eee;",
        value: "B",
        geometry: { x: 200, y: 20, width: 80, height: 60 },
      },
      {
        id: "e1",
        kind: "edge",
        parentId: "root",
        sourceId: "a",
        targetId: "b",
        style: "endArrow=classic;",
        geometry: { relative: true, points: [{ x: 40, y: 80 }] },
      },
      {
        id: "e2",
        kind: "edge",
        parentId: "root",
        sourceId: "a",
        targetId: "outside",
        style: "endArrow=classic;",
        geometry: {},
      },
    ],
    nextId,
  );

  assert.equal(cloned.length, 3);
  const byOldValue = Object.fromEntries(cloned.filter((c) => c.kind === "vertex").map((c) => [c.value, c]));
  assert.equal(byOldValue.A.id, "new-1");
  assert.equal(byOldValue.B.id, "new-2");
  assert.equal(byOldValue.A.geometry.x, 10 + CLIPBOARD_PASTE_OFFSET);
  assert.equal(byOldValue.A.geometry.y, 20 + CLIPBOARD_PASTE_OFFSET);
  assert.equal(byOldValue.A.style, "rounded=1;fillColor=#fff;");
  const edge = cloned.find((c) => c.kind === "edge");
  assert.ok(edge);
  assert.equal(edge.sourceId, "new-1");
  assert.equal(edge.targetId, "new-2");
  assert.equal(edge.geometry.points[0].x, 40 + CLIPBOARD_PASTE_OFFSET);
  assert.ok(!cloned.some((c) => c.geometry && c.geometry.x === 200));
});

test("Draw.io clipboard preserves nested children and remaps their parent", () => {
  let n = 0;
  const cloned = remapClipboardCells(
    [
      {
        id: "group",
        kind: "vertex",
        parentId: "root",
        style: "swimlane;",
        value: "Group",
        geometry: { x: 0, y: 0, width: 200, height: 100 },
      },
      {
        id: "child",
        kind: "vertex",
        parentId: "group",
        style: "rounded=1;",
        value: "Child",
        geometry: { x: 15, y: 20, width: 60, height: 30 },
      },
    ],
    () => `id-${++n}`,
  );
  const group = cloned.find((c) => c.value === "Group");
  const child = cloned.find((c) => c.value === "Child");
  assert.equal(group.parentId, null);
  assert.equal(child.parentId, group.id);
  assert.equal(child.geometry.x, 15);
  assert.equal(group.geometry.x, CLIPBOARD_PASTE_OFFSET);
});

test("Draw.io font style helper toggles bold/italic bits and preserves other tokens", () => {
  const base = "rounded=1;whiteSpace=wrap;html=1;fontStyle=4;fillColor=#dae8fc;";
  const bold = toggleFontStyle(base, FONT_STYLE_BOLD, true);
  assert.equal(fontStyleBits(bold), 5);
  assert.ok(bold.includes("fontStyle=5;"));
  assert.ok(bold.includes("fillColor=#dae8fc;"));
  assert.ok(bold.includes("rounded=1;"));
  assert.ok(bold.includes("html=1;"));

  const italic = toggleFontStyle(bold, FONT_STYLE_ITALIC, true);
  assert.equal(fontStyleBits(italic), 7);

  const toggled = toggleFontStyle(italic, FONT_STYLE_BOLD);
  assert.equal(fontStyleBits(toggled), 6);

  const cleared = toggleFontStyle(toggled, FONT_STYLE_ITALIC, false);
  assert.equal(fontStyleBits(cleared), 4);

  const fromEmpty = toggleFontStyle("text;html=1;", FONT_STYLE_BOLD);
  assert.equal(fontStyleBits(fromEmpty), 1);
  assert.ok(fromEmpty.startsWith("text;html=1;"));
  assert.equal(fontStyleBits("plain;"), 0);
  assert.equal(toggleFontStyle(base, 0, true), base);
});

test("Draw.io font size helper sets and clamps fontSize while preserving tokens", () => {
  const base = "text;html=1;fontSize=14;fontColor=#111827;";
  const next = setFontSizeStyle(base, 20);
  assert.equal(fontSizeOfStyle(next), 20);
  assert.ok(next.includes("fontSize=20;"));
  assert.ok(!next.includes("fontSize=14"));
  assert.ok(next.includes("html=1;"));
  assert.ok(next.includes("fontColor=#111827;"));

  assert.equal(fontSizeOfStyle(setFontSizeStyle(base, 100)), FONT_SIZE_MAX);
  assert.equal(fontSizeOfStyle(setFontSizeStyle(base, 1)), FONT_SIZE_MIN);
  assert.equal(fontSizeOfStyle(setFontSizeStyle(base, 13.6)), 14);
  assert.equal(fontSizeOfStyle(setFontSizeStyle(base, "abc")), 14);

  const added = setFontSizeStyle("rounded=0;fontStyle=1;", 18);
  assert.ok(added.includes("fontStyle=1;"));
  assert.equal(fontSizeOfStyle(added), 18);
  assert.equal(fontSizeOfStyle("rounded=0;", 12), 12);
});
