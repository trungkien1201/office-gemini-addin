"use strict";

const { getContrastRatio, isWcagCompliant, darken, lighten } = require("../utils/color");

/**
 * Validate contrast of all text tokens against background and surface tokens in a theme
 */
function validateThemeContrast(theme) {
  const issues = [];
  const colors = theme.colors;

  // Text on background
  const bgRatio = getContrastRatio(colors.textPrimary, colors.background);
  if (bgRatio < 4.5) {
    issues.push({
      token: "colors.textPrimary",
      against: "colors.background",
      ratio: bgRatio,
      required: 4.5,
      message: `textPrimary (${colors.textPrimary}) on background (${colors.background}) has contrast ${bgRatio}:1 (< 4.5:1)`
    });
  }

  // Secondary text on background (allow 3.0 for larger or muted elements, but flag if < 3.0)
  const bgSecRatio = getContrastRatio(colors.textSecondary, colors.background);
  if (bgSecRatio < 3.0) {
    issues.push({
      token: "colors.textSecondary",
      against: "colors.background",
      ratio: bgSecRatio,
      required: 3.0,
      message: `textSecondary (${colors.textSecondary}) on background (${colors.background}) has contrast ${bgSecRatio}:1 (< 3.0:1)`
    });
  }

  // Text on surface
  const surfRatio = getContrastRatio(colors.textPrimary, colors.surface);
  if (surfRatio < 4.5) {
    issues.push({
      token: "colors.textPrimary",
      against: "colors.surface",
      ratio: surfRatio,
      required: 4.5,
      message: `textPrimary (${colors.textPrimary}) on surface (${colors.surface}) has contrast ${surfRatio}:1 (< 4.5:1)`
    });
  }

  // Text on primary button/card
  const primaryRatio = getContrastRatio(colors.textOnPrimary, colors.primary);
  if (primaryRatio < 3.0) {
    issues.push({
      token: "colors.textOnPrimary",
      against: "colors.primary",
      ratio: primaryRatio,
      required: 3.0,
      message: `textOnPrimary (${colors.textOnPrimary}) on primary (${colors.primary}) has contrast ${primaryRatio}:1 (< 3.0:1)`
    });
  }

  return {
    valid: issues.length === 0,
    issues
  };
}

module.exports = {
  validateThemeContrast,
  getContrastRatio,
  isWcagCompliant,
  darken,
  lighten
};
