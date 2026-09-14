"use strict";

const { getContrastRatio, isWcagCompliant } = require("../utils/color");

function checkContrast(slideModel) {
  const issues = [];
  const elements = slideModel.elements || [];
  const bgColor = (slideModel.background && slideModel.background.color) || "FFFFFF";

  for (const el of elements) {
    if (el.type !== "text") continue;

    const textColor = (el.style && el.style.fontColor) || "0F172A";
    const fontSize = (el.style && el.style.fontSize) || 24;
    const isLarge = fontSize >= 18 || (fontSize >= 14 && el.style && el.style.bold);

    const ratio = getContrastRatio(textColor, bgColor);
    const minRequired = isLarge ? 3.0 : 4.5;

    if (ratio < minRequired) {
      issues.push({
        type: "LOW_CONTRAST",
        severity: "warning",
        elementId: el.id,
        ratio,
        required: minRequired,
        textColor,
        bgColor,
        message: `Contrast ratio ${ratio}:1 for element ${el.id} is below required ${minRequired}:1 against background`
      });
    }
  }

  return {
    passed: issues.filter(i => i.severity === "critical").length === 0,
    issues
  };
}

module.exports = {
  checkContrast
};
