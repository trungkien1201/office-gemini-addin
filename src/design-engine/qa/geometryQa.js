"use strict";

const { SLIDE_METRICS, isInsideSlide } = require("../layout/slideMetrics");
const { boxesIntersect } = require("../utils/geometry");

function checkGeometry(slideModel) {
  const issues = [];
  const elements = slideModel.elements || [];

  for (const el of elements) {
    if (!el.box) {
      issues.push({ type: "MISSING_BOX", severity: "critical", elementId: el.id, message: `Element ${el.id} has no bounding box` });
      continue;
    }

    const { x, y, width, height } = el.box;

    if (x < 0 || y < 0) {
      issues.push({ type: "NEGATIVE_COORDINATES", severity: "critical", elementId: el.id, message: `Element ${el.id} has negative coordinates (${x}, ${y})` });
    }

    if (width <= 0 || height <= 0) {
      issues.push({ type: "ZERO_DIMENSIONS", severity: "critical", elementId: el.id, message: `Element ${el.id} has non-positive dimensions (${width}x${height})` });
    }

    if (x + width > SLIDE_METRICS.width + 0.01) {
      issues.push({
        type: "OUT_OF_BOUNDS_X",
        severity: "critical",
        elementId: el.id,
        message: `Element ${el.id} exceeds slide width: ${x + width} > ${SLIDE_METRICS.width}`
      });
    }

    if (y + height > SLIDE_METRICS.height + 0.01) {
      issues.push({
        type: "OUT_OF_BOUNDS_Y",
        severity: "critical",
        elementId: el.id,
        message: `Element ${el.id} exceeds slide height: ${y + height} > ${SLIDE_METRICS.height}`
      });
    }
  }

  // Check unintended overlaps between distinct interactive cards
  const cards = elements.filter(e => e.type === "shape" && e.shapeType === "roundRect" && e.box && e.box.width > 1.5 && e.box.height > 1.0);
  for (let i = 0; i < cards.length; i++) {
    for (let j = i + 1; j < cards.length; j++) {
      if (boxesIntersect(cards[i].box, cards[j].box, 0.05)) {
        issues.push({
          type: "UNINTENDED_CARD_OVERLAP",
          severity: "warning",
          elements: [cards[i].id, cards[j].id],
          message: `Cards ${cards[i].id} and ${cards[j].id} overlap unintendedly`
        });
      }
    }
  }

  return {
    passed: issues.filter(i => i.severity === "critical").length === 0,
    issues
  };
}

module.exports = {
  checkGeometry
};
