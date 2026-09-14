"use strict";

function checkDensity(slideModel, grade = 1) {
  const issues = [];
  const elements = slideModel.elements || [];

  // Count total words
  let totalWords = 0;
  let hasVisual = false;
  let totalVisualArea = 0;
  const slideArea = 10.0 * 5.625; // 56.25 sq in

  for (const el of elements) {
    if (el.type === "text" && el.content) {
      const words = String(el.content).trim().split(/\s+/).filter(Boolean);
      totalWords += words.length;
    }
    if (el.type === "image" || (el.type === "shape" && el.shapeType === "roundRect" && el.id.includes("img"))) {
      hasVisual = true;
      if (el.box) {
        totalVisualArea += el.box.width * el.box.height;
      }
    }
  }

  const isEarlyPrimary = Number(grade) <= 2 || String(grade).toLowerCase().includes("1") || String(grade).toLowerCase().includes("2");

  // Word limit check
  const maxWords = isEarlyPrimary ? 45 : 75;
  if (totalWords > maxWords) {
    issues.push({
      type: "TOO_MANY_WORDS",
      severity: "warning",
      wordCount: totalWords,
      maxAllowed: maxWords,
      message: `Slide has ${totalWords} words exceeding recommended limit of ${maxWords} for Grade ${grade}`
    });
  }

  // Visual presence check for primary school
  const visualRatio = totalVisualArea / slideArea;
  if (isEarlyPrimary && !hasVisual && !slideModel.id.includes("title")) {
    issues.push({
      type: "NO_VISUAL_ON_PRIMARY_SLIDE",
      severity: "warning",
      message: `Grade ${grade} slides should prioritize visual storytelling (pictures, icons, diagrams)`
    });
  }

  return {
    passed: true,
    totalWords,
    hasVisual,
    visualRatio: Number(visualRatio.toFixed(2)),
    issues
  };
}

module.exports = {
  checkDensity
};
