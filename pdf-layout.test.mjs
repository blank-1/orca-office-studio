import assert from "node:assert/strict";
import test from "node:test";
import {
  FALLBACK_PAGE_HEIGHT,
  FALLBACK_PAGE_WIDTH,
  MIN_FIT_SCALE,
  computeFitScale,
  maxDimensions,
  normalizeRotation,
  rotatedDimensions,
} from "./editor/pdf-layout.mjs";

test("normalizeRotation wraps to 0/90/180/270", () => {
  assert.equal(normalizeRotation(0), 0);
  assert.equal(normalizeRotation(90), 90);
  assert.equal(normalizeRotation(180), 180);
  assert.equal(normalizeRotation(270), 270);
  assert.equal(normalizeRotation(360), 0);
  assert.equal(normalizeRotation(-90), 270);
  assert.equal(normalizeRotation(-180), 180);
  assert.equal(normalizeRotation(450), 90);
  assert.equal(normalizeRotation(720), 0);
  assert.equal(normalizeRotation(undefined), 0);
  assert.equal(normalizeRotation(null), 0);
  assert.equal(normalizeRotation(NaN), 0);
  assert.equal(normalizeRotation(Infinity), 0);
});

test("rotatedDimensions swaps axes only for quarter turns", () => {
  assert.deepEqual(rotatedDimensions(612, 792, 0), { width: 612, height: 792 });
  assert.deepEqual(rotatedDimensions(612, 792, 180), { width: 612, height: 792 });
  assert.deepEqual(rotatedDimensions(612, 792, 90), { width: 792, height: 612 });
  assert.deepEqual(rotatedDimensions(612, 792, 270), { width: 792, height: 612 });
  assert.deepEqual(rotatedDimensions(612, 792, -90), { width: 792, height: 612 });
  assert.deepEqual(rotatedDimensions(612, 792, 450), { width: 792, height: 612 });
});

test("rotatedDimensions falls back safely for empty or invalid sizes", () => {
  assert.deepEqual(rotatedDimensions(0, -1, 0), {
    width: FALLBACK_PAGE_WIDTH,
    height: FALLBACK_PAGE_HEIGHT,
  });
  assert.deepEqual(rotatedDimensions(undefined, NaN, 90), {
    width: FALLBACK_PAGE_HEIGHT,
    height: FALLBACK_PAGE_WIDTH,
  });
  assert.deepEqual(rotatedDimensions(0.1, 0.2, 0), { width: 1, height: 1 });
});

test("maxDimensions uses the largest width and height across mixed pages", () => {
  const pages = [
    { width: 595, height: 842 },
    { width: 842, height: 595 },
    { width: 612, height: 792 },
    null,
    { width: 0, height: 500 },
  ];
  assert.deepEqual(maxDimensions(pages, 0), { width: 842, height: 842 });
  assert.deepEqual(maxDimensions(pages, 90), { width: 842, height: 842 });
  assert.deepEqual(maxDimensions(pages, 180), { width: 842, height: 842 });

  const portraitAndWide = [
    { width: 400, height: 800 },
    { width: 900, height: 300 },
  ];
  assert.deepEqual(maxDimensions(portraitAndWide, 0), { width: 900, height: 800 });
  assert.deepEqual(maxDimensions(portraitAndWide, 90), { width: 800, height: 900 });
});

test("maxDimensions falls back for empty input and respects rotation", () => {
  assert.deepEqual(maxDimensions([], 0), {
    width: FALLBACK_PAGE_WIDTH,
    height: FALLBACK_PAGE_HEIGHT,
  });
  assert.deepEqual(maxDimensions([], 90), {
    width: FALLBACK_PAGE_HEIGHT,
    height: FALLBACK_PAGE_WIDTH,
  });
  assert.deepEqual(maxDimensions(undefined, 0), {
    width: FALLBACK_PAGE_WIDTH,
    height: FALLBACK_PAGE_HEIGHT,
  });
  assert.deepEqual(maxDimensions([null, { width: -5, height: 10 }], 0), {
    width: FALLBACK_PAGE_WIDTH,
    height: FALLBACK_PAGE_HEIGHT,
  });
});

test("computeFitScale fits width using the document's maximum width", () => {
  const scale = computeFitScale({
    viewportWidth: 832,
    viewportHeight: 600,
    maxWidth: 800,
    maxHeight: 2000,
    padding: 16,
  });
  assert.equal(scale, 1);
  assert.equal(
    computeFitScale({
      viewportWidth: 432,
      viewportHeight: 600,
      maxWidth: 800,
      maxHeight: 2000,
      padding: 16,
    }),
    0.5,
  );
});

test("computeFitScale fits page using the smaller of max width and height scales", () => {
  const scale = computeFitScale({
    viewportWidth: 832,
    viewportHeight: 632,
    maxWidth: 400,
    maxHeight: 800,
    fitMode: "page",
    padding: 16,
  });
  assert.equal(scale, 0.75);

  const widthLimited = computeFitScale({
    viewportWidth: 432,
    viewportHeight: 1632,
    maxWidth: 800,
    maxHeight: 800,
    fitMode: "page",
    padding: 16,
  });
  assert.equal(widthLimited, 0.5);
});

test("computeFitScale enforces safe minimums for empty input", () => {
  const scale = computeFitScale({
    viewportWidth: 0,
    viewportHeight: 0,
    maxWidth: 0,
    maxHeight: 0,
    padding: 16,
  });
  assert.equal(scale, MIN_FIT_SCALE);
  assert.equal(
    computeFitScale({
      viewportWidth: 0,
      viewportHeight: 0,
      maxWidth: NaN,
      maxHeight: NaN,
      fitMode: "page",
      padding: 16,
      minScale: 0,
    }),
    MIN_FIT_SCALE,
  );
  assert.equal(MIN_FIT_SCALE, 0.1);
});
