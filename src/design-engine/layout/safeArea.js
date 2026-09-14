"use strict";

const { SLIDE_METRICS } = require("./slideMetrics");
const { createBox } = require("../utils/geometry");

/**
 * Safe Area & Layout Zone calculations for 10.0 x 5.625 in slides
 */

function getSlideSafeArea(customMargin = null) {
  const margin = customMargin || SLIDE_METRICS.safeMargin;
  const x = margin.left;
  const y = margin.top;
  const width = Number((SLIDE_METRICS.width - margin.left - margin.right).toFixed(3));
  const height = Number((SLIDE_METRICS.height - margin.top - margin.bottom).toFixed(3));

  return createBox(x, y, width, height);
}

/**
 * Splits the safe area into Header zone and Body zone
 */
function getHeaderBodyZones(headerHeight = 0.8, gap = 0.2) {
  const safe = getSlideSafeArea();
  const header = createBox(safe.x, safe.y, safe.width, headerHeight);
  const bodyY = Number((safe.y + headerHeight + gap).toFixed(3));
  const bodyHeight = Number((safe.height - headerHeight - gap).toFixed(3));
  const body = createBox(safe.x, bodyY, safe.width, Math.max(0.5, bodyHeight));

  return { header, body, safe };
}

/**
 * Splits a bounding box into N horizontal columns with gap
 */
function splitColumns(box, count = 2, gap = 0.35) {
  if (count <= 1) return [box];
  const totalGap = (count - 1) * gap;
  const colWidth = Number(((box.width - totalGap) / count).toFixed(3));

  const columns = [];
  for (let i = 0; i < count; i++) {
    const x = Number((box.x + i * (colWidth + gap)).toFixed(3));
    columns.push(createBox(x, box.y, colWidth, box.height));
  }
  return columns;
}

module.exports = {
  getSlideSafeArea,
  getHeaderBodyZones,
  splitColumns
};
