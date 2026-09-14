"use strict";

/**
 * Canonical Slide Coordinate System
 * 16:9 standard: 10.0 x 5.625 inches (PowerPoint / PptxGenJS standard)
 * Fonts are in POINTS, coordinates are in INCHES.
 */

const SLIDE_METRICS = Object.freeze({
  aspectRatio: "16:9",
  width: 10.0,
  height: 5.625,
  dpi: 96,
  safeMargin: Object.freeze({
    left: 0.4,
    right: 0.4,
    top: 0.3,
    bottom: 0.3
  }),
  contentArea: Object.freeze({
    x: 0.4,
    y: 0.3,
    width: 10.0 - 0.4 - 0.4, // 9.2 in
    height: 5.625 - 0.3 - 0.3 // 5.025 in
  })
});

/**
 * Convert inches to screen pixels (default 96 DPI)
 * Only TextMeasurer / Skia are permitted to call this.
 */
function inchToPx(inches, dpi = SLIDE_METRICS.dpi) {
  return Number((inches * dpi).toFixed(2));
}

/**
 * Convert pixels to inches (default 96 DPI)
 */
function pxToInch(px, dpi = SLIDE_METRICS.dpi) {
  return Number((px / dpi).toFixed(4));
}

/**
 * Convert points to inches (72 points = 1 inch)
 */
function ptToInch(pt) {
  return Number((pt / 72).toFixed(4));
}

/**
 * Convert inches to points (1 inch = 72 points)
 */
function inchToPt(inches) {
  return Number((inches * 72).toFixed(2));
}

/**
 * Strictly clamp a bounding box inside the canonical slide boundaries (10.0 x 5.625 in)
 */
function clampToSlide(x, y, width, height) {
  const minW = 0.2;
  const minH = 0.2;
  const clampedX = Math.max(0, Math.min(SLIDE_METRICS.width - minW, Number(x) || 0));
  const clampedY = Math.max(0, Math.min(SLIDE_METRICS.height - minH, Number(y) || 0));
  const maxW = Math.max(minW, SLIDE_METRICS.width - clampedX);
  const maxH = Math.max(minH, SLIDE_METRICS.height - clampedY);
  const clampedW = Math.max(minW, Math.min(maxW, Number(width) || minW));
  const clampedH = Math.max(minH, Math.min(maxH, Number(height) || minH));

  return {
    x: Number(clampedX.toFixed(3)),
    y: Number(clampedY.toFixed(3)),
    width: Number(clampedW.toFixed(3)),
    height: Number(clampedH.toFixed(3))
  };
}

/**
 * Verify whether a box strictly resides within the slide boundaries
 */
function isInsideSlide(box) {
  if (!box || typeof box !== "object") return false;
  const { x, y, width, height } = box;
  const EPSILON = 0.001;
  return (
    x >= -EPSILON &&
    y >= -EPSILON &&
    width > 0 &&
    height > 0 &&
    (x + width) <= (SLIDE_METRICS.width + EPSILON) &&
    (y + height) <= (SLIDE_METRICS.height + EPSILON)
  );
}

/**
 * Verify whether a box resides within safe margins
 */
function isInsideSafeArea(box) {
  if (!box || typeof box !== "object") return false;
  const { x, y, width, height } = box;
  const safe = SLIDE_METRICS.contentArea;
  const EPSILON = 0.001;
  return (
    x >= safe.x - EPSILON &&
    y >= safe.y - EPSILON &&
    (x + width) <= (safe.x + safe.width + EPSILON) &&
    (y + height) <= (safe.y + safe.height + EPSILON)
  );
}

module.exports = {
  SLIDE_METRICS,
  inchToPx,
  pxToInch,
  ptToInch,
  inchToPt,
  clampToSlide,
  isInsideSlide,
  isInsideSafeArea
};
