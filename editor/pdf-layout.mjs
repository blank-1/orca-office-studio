/**
 * Pure layout helpers for the PDF viewer: rotation normalization, page dimensions
 * at scale 1 (including each page's built-in rotation), document maxima, and fit scale.
 */

export const FALLBACK_PAGE_WIDTH = 612;
export const FALLBACK_PAGE_HEIGHT = 792;
export const MIN_FIT_SCALE = 0.1;

const MIN_PAGE_DIMENSION = 1;

function positiveDimension(value, fallback) {
  const n = Number(value);
  return Number.isFinite(n) && n > 0 ? Math.max(MIN_PAGE_DIMENSION, n) : fallback;
}

export function normalizeRotation(value) {
  const n = Number(value);
  if (!Number.isFinite(n)) return 0;
  const quarter = Math.round(n / 90);
  return ((((quarter * 90) % 360) + 360) % 360);
}

export function rotatedDimensions(width, height, rotation = 0) {
  const w = positiveDimension(width, FALLBACK_PAGE_WIDTH);
  const h = positiveDimension(height, FALLBACK_PAGE_HEIGHT);
  const normalized = normalizeRotation(rotation);
  return normalized === 90 || normalized === 270
    ? { width: h, height: w }
    : { width: w, height: h };
}

export function maxDimensions(pages, rotation = 0) {
  let width = 0;
  let height = 0;
  for (const page of pages || []) {
    if (!page) continue;
    const w = Number(page.width);
    const h = Number(page.height);
    if (!Number.isFinite(w) || !Number.isFinite(h) || w <= 0 || h <= 0) continue;
    const dims = rotatedDimensions(w, h, rotation);
    if (dims.width > width) width = dims.width;
    if (dims.height > height) height = dims.height;
  }
  if (width <= 0 || height <= 0) {
    return rotatedDimensions(FALLBACK_PAGE_WIDTH, FALLBACK_PAGE_HEIGHT, rotation);
  }
  return { width, height };
}

export function computeFitScale({
  viewportWidth = 0,
  viewportHeight = 0,
  maxWidth = FALLBACK_PAGE_WIDTH,
  maxHeight = FALLBACK_PAGE_HEIGHT,
  fitMode = "width",
  padding = 0,
  minScale = MIN_FIT_SCALE,
} = {}) {
  const pageWidth = positiveDimension(maxWidth, FALLBACK_PAGE_WIDTH);
  const pageHeight = positiveDimension(maxHeight, FALLBACK_PAGE_HEIGHT);
  const padValue = Number(padding);
  const pad = Number.isFinite(padValue) ? Math.max(0, padValue) : 0;
  const viewW = Number(viewportWidth);
  const viewH = Number(viewportHeight);
  const floorValue = Number(minScale);
  const floor =
    Number.isFinite(floorValue) && floorValue > 0 ? floorValue : MIN_FIT_SCALE;
  const widthScale = Math.max(
    floor,
    ((Number.isFinite(viewW) ? viewW : 0) - pad * 2) / pageWidth,
  );
  if (fitMode === "page") {
    const heightScale = Math.max(
      floor,
      ((Number.isFinite(viewH) ? viewH : 0) - pad * 2) / pageHeight,
    );
    return Math.min(widthScale, heightScale);
  }
  return widthScale;
}
