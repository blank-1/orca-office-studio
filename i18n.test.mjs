import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
 import test from "node:test";
import { fileURLToPath } from "node:url";
import { friendlyConverter } from "./editor/i18n.mjs";

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const EDITOR = path.join(ROOT, "editor");

function readEnglishDictionary() {
  const source = fs.readFileSync(path.join(EDITOR, "i18n.mjs"), "utf8");
  const start = source.indexOf("const EN = {");
  const end = source.indexOf("\n};", start);
  assert.ok(start >= 0 && end > start, "i18n.mjs must define const EN = {...};");
  const keys = new Set();
  for (const match of source.slice(start, end).matchAll(/^\s*"((?:[^"\\]|\\.)*)"\s*:/gm)) {
    keys.add(JSON.parse(`"${match[1]}"`));
  }
  return keys;
}

function collectUiStrings(file) {
  const source = fs.readFileSync(file, "utf8");
  const found = new Map();
  const add = (value, kind) => {
    if (!value || value.includes("${")) return;
    if (!/[\u4e00-\u9fff]/.test(value)) return;
    if (!found.has(value)) found.set(value, kind);
  };
  // t("中文", "English") carries its own English text; static markup attributes
  // are translated in place by applyI18n and therefore must exist in the dictionary.
  for (const match of source.matchAll(/\b(?:title|placeholder|aria-label)="([^"]*)"/g)) {
    add(match[1], "attribute");
  }
  return found;
}

test("all static Chinese UI strings have English translations", () => {
  const dictionary = readEnglishDictionary();
  const files = fs
    .readdirSync(EDITOR)
    .filter((name) => name.endsWith(".mjs") && name !== "i18n.mjs")
    .map((name) => path.join(EDITOR, name));
  const missing = [];
  for (const file of files) {
    for (const [value, kind] of collectUiStrings(file)) {
      if (!dictionary.has(value)) {
        missing.push(`${path.basename(file)}: ${kind} ${JSON.stringify(value)}`);
      }
    }
  }
  assert.deepEqual(missing, []);
});

test("converter identifiers display friendly Office/WPS/LibreOffice names", () => {
  assert.equal(friendlyConverter("powerpoint"), "Microsoft PowerPoint");
  assert.equal(friendlyConverter("WORD"), "Microsoft Word");
  assert.equal(friendlyConverter("excel"), "Microsoft Excel");
  assert.equal(friendlyConverter("kwps"), "WPS Office");
  assert.equal(friendlyConverter("ket"), "WPS Office");
  assert.equal(friendlyConverter("KWPP"), "WPS Office");
  assert.equal(friendlyConverter("soffice"), "LibreOffice");
  assert.equal(friendlyConverter(""), "Office");
});
