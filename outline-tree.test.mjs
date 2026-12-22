import assert from "node:assert/strict";
import test from "node:test";
import {
  buildOutlineTree,
  collectCollapsibleBlocks,
  filterOutlineTree,
  flattenOutlineTree,
} from "./editor/outline-tree.mjs";

const items = [
  { blockIndex: 0, level: 1, text: "1 概述" },
  { blockIndex: 2, level: 2, text: "1.1 背景" },
  { blockIndex: 4, level: 3, text: "1.1.1 目标" },
  { blockIndex: 7, level: 2, text: "1.2 范围" },
  { blockIndex: 9, level: 1, text: "2 设计" },
  { blockIndex: 11, level: 2, text: "2.1 架构" },
];

test("buildOutlineTree derives hierarchy from heading levels", () => {
  const roots = buildOutlineTree(items);
  assert.equal(roots.length, 2);
  assert.equal(roots[0].text, "1 概述");
  assert.equal(roots[0].children.length, 2);
  assert.equal(roots[0].children[0].children[0].text, "1.1.1 目标");
  assert.equal(roots[0].children[0].depth, 1);
  assert.equal(roots[0].children[0].children[0].depth, 2);
  assert.equal(roots[0].descendantCount, 3);
  assert.equal(roots[1].descendantCount, 1);
});

test("headings with skipped levels nest under the nearest parent", () => {
  const roots = buildOutlineTree([
    { blockIndex: 0, level: 1, text: "A" },
    { blockIndex: 1, level: 4, text: "A.1" },
    { blockIndex: 2, level: 2, text: "A.2" },
  ]);
  assert.equal(roots.length, 1);
  assert.equal(roots[0].children.length, 2);
  assert.equal(roots[0].children[0].depth, 1);
  assert.equal(roots[0].children[1].depth, 1);
});

test("filterOutlineTree keeps matches and ancestor context", () => {
  const roots = buildOutlineTree(items);
  const { roots: filtered, matchCount } = filterOutlineTree(roots, "目标");
  assert.equal(matchCount, 1);
  assert.equal(filtered.length, 1);
  assert.equal(filtered[0].text, "1 概述");
  assert.equal(filtered[0].children.length, 1);
  assert.equal(filtered[0].children[0].text, "1.1 背景");
  assert.equal(filtered[0].children[0].children[0].text, "1.1.1 目标");
  assert.equal(flattenOutlineTree(filtered, { forceExpand: true }).length, 3);

  const none = filterOutlineTree(roots, "不存在");
  assert.equal(none.matchCount, 0);
  assert.deepEqual(none.roots, []);
});

test("flattenOutlineTree hides descendants of collapsed headings", () => {
  const roots = buildOutlineTree(items);
  const all = flattenOutlineTree(roots).map((row) => row.blockIndex);
  assert.deepEqual(all, [0, 2, 4, 7, 9, 11]);

  const collapsed = new Set([0]);
  const rows = flattenOutlineTree(roots, { collapsed });
  assert.deepEqual(rows.map((row) => row.blockIndex), [0, 9, 11]);
  assert.equal(rows[0].expanded, false);
  assert.equal(rows[0].hasChildren, true);
  assert.equal(rows[0].descendantCount, 3);
  assert.equal(rows[1].blockIndex, 9);
  assert.equal(rows[1].expanded, true);

  const forced = flattenOutlineTree(roots, { collapsed, forceExpand: true });
  assert.equal(forced.length, 6);
});

test("collectCollapsibleBlocks returns only headings with children", () => {
  const roots = buildOutlineTree(items);
  assert.deepEqual([...collectCollapsibleBlocks(roots)].sort((a, b) => a - b), [0, 2, 9]);
});
