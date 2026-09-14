"use strict";

const { textMeasurer } = require("./textMeasurer");
const { getTypographyProfile } = require("./typographyProfiles");

/**
 * Text Fit Algorithm (Section XIII)
 * Iteratively fits text into bounding box without dropping below classroom readability minimums.
 */
function fitText({
  text,
  maxWidth,
  maxHeight,
  profileRole = "body", // "title" | "keyword" | "body" | "caption"
  grade = 1,
  measurer = textMeasurer,
  bold = false,
  lineSpacing = 1.3
} = {}) {
  const cleanText = String(text || "").trim();
  if (!cleanText) {
    return {
      fits: true,
      fontSize: 24,
      lineCount: 0,
      estimatedHeight: 0,
      lines: [],
      overflowReason: null
    };
  }

  const profile = getTypographyProfile(grade);
  const roleConfig = profile[profileRole] || profile.body;

  let currentFontSize = roleConfig.default;
  const hardMinimum = roleConfig.hardMin || roleConfig.min;

  // Step 1: Iteratively check if current size fits
  while (currentFontSize >= hardMinimum) {
    const metrics = measurer.measure(cleanText, { fontSize: currentFontSize, bold, lineSpacing }, maxWidth);

    if (metrics.height <= maxHeight && metrics.width <= maxWidth + 0.05) {
      return {
        fits: true,
        fontSize: currentFontSize,
        lineCount: metrics.lineCount,
        estimatedHeight: metrics.height,
        lines: metrics.lines,
        overflowReason: null
      };
    }

    // Step down by 2pt until reaching hard minimum
    currentFontSize -= 2;
  }

  // Step 2: Failed to fit even at hard minimum
  const finalMetrics = measurer.measure(cleanText, { fontSize: hardMinimum, bold, lineSpacing }, maxWidth);

  return {
    fits: false,
    fontSize: hardMinimum,
    lineCount: finalMetrics.lineCount,
    estimatedHeight: finalMetrics.height,
    lines: finalMetrics.lines,
    overflowReason: finalMetrics.height > maxHeight ? "HEIGHT_OVERFLOW" : "WIDTH_OVERFLOW"
  };
}

module.exports = {
  fitText
};
