import assert from "node:assert/strict";
import test from "node:test";
import { findTopicMatches } from "./editor/xmind-ui.mjs";

function sampleSheets() {
  return [
    {
      title: "规划",
      rootTopic: {
        id: "root-1",
        title: "产品 Roadmap",
        notes: { plain: { content: "背景说明 Alpha 计划" } },
        children: {
          attached: [
            { id: "a1", title: "Alpha Feature" },
            {
              id: "a2",
              title: "Beta 功能",
              notes: { plain: { content: "包含需要搜索的备注" } },
              children: { attached: [{ id: "a2-1", title: "Café Note" }] },
            },
          ],
          detached: [{ id: "d1", title: "Detached alpha topic" }],
          summary: [{ id: "s1", title: "Summary", notes: "plain string alpha" }],
          callout: [{ id: "c1", title: "Callout", notes: { content: "object content alpha" } }],
        },
      },
    },
    {
      title: "Second",
      rootTopic: {
        id: "root-2",
        title: "Second sheet",
        children: {
          attached: [{ id: "s2-1", title: "ALPHA 第二画布" }],
        },
      },
    },
  ];
}

test("findTopicMatches matches titles and notes case-insensitively across sheets", () => {
  const sheets = sampleSheets();
  const matches = findTopicMatches(sheets, "alpha");
  assert.deepEqual(
    matches.map((match) => [match.sheetIndex, match.path, match.inTitle, match.inNotes]),
    [
      [0, "0", false, true],
      [0, "0.0", true, false],
      [0, "0.2", true, false],
      [0, "0.3", false, true],
      [0, "0.4", false, true],
      [1, "0.0", true, false],
    ],
  );
  assert.equal(matches[0].sheetTitle, "规划");
  assert.equal(matches[5].sheetTitle, "Second");
  assert.equal(matches[0].raw, sheets[0].rootTopic);
  assert.equal(matches[1].raw, sheets[0].rootTopic.children.attached[0]);
});

test("findTopicMatches trims the query and handles Unicode/CJK", () => {
  const sheets = sampleSheets();
  assert.equal(findTopicMatches(sheets, "  ALPHA  ").length, 6);
  assert.deepEqual(
    findTopicMatches(sheets, "功能").map((match) => [match.sheetIndex, match.path]),
    [[0, "0.1"]],
  );
  assert.deepEqual(
    findTopicMatches(sheets, "需要搜索").map((match) => [match.sheetIndex, match.path, match.inNotes]),
    [[0, "0.1", true]],
  );
  assert.deepEqual(
    findTopicMatches(sheets, "CAFÉ").map((match) => [match.path, match.title]),
    [["0.1.0", "Café Note"]],
  );
  assert.deepEqual(
    findTopicMatches(sheets, "第二画布").map((match) => [match.sheetIndex, match.path]),
    [[1, "0.0"]],
  );
});

test("findTopicMatches returns [] for empty queries and no matches", () => {
  const sheets = sampleSheets();
  assert.deepEqual(findTopicMatches(sheets, ""), []);
  assert.deepEqual(findTopicMatches(sheets, "   "), []);
  assert.deepEqual(findTopicMatches(sheets, null), []);
  assert.deepEqual(findTopicMatches(sheets, undefined), []);
  assert.deepEqual(findTopicMatches(sheets, "不存在的词"), []);
  assert.deepEqual(findTopicMatches(null, "alpha"), []);
  assert.deepEqual(findTopicMatches([], "alpha"), []);
});

test("findTopicMatches does not mutate input data", () => {
  const sheets = sampleSheets();
  const snapshot = JSON.stringify(sheets);
  findTopicMatches(sheets, "alpha");
  findTopicMatches(sheets, "需要搜索");
  assert.equal(JSON.stringify(sheets), snapshot);
});

test("findTopicMatches supports normalized viewer sheets as fallback", () => {
  const normalized = [
    {
      title: "Legacy",
      root: {
        _raw: null,
        title: "Root",
        notes: "",
        children: [{ _raw: null, title: "Child Alpha", notes: "note", children: [] }],
      },
    },
  ];
  const matches = findTopicMatches(normalized, "alpha");
  assert.deepEqual(
    matches.map((match) => [match.sheetIndex, match.path, match.raw, match.title]),
    [[0, "0.0", null, "Child Alpha"]],
  );
});
