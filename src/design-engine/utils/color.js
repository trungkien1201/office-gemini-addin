"use strict";

/**
 * Color utilities and conversions for Design Engine
 */

function cleanHex(hex) {
  if (!hex || typeof hex !== "string") return "000000";
  let s = hex.trim().replace(/^#/, "");
  if (s.length === 3) {
    s = s.split("").map(c => c + c).join("");
  }
  if (s.length === 8) {
    s = s.slice(0, 6);
  }
  return s.padStart(6, "0").toUpperCase();
}

function hexToRgb(hex) {
  const clean = cleanHex(hex);
  const num = parseInt(clean, 16);
  return {
    r: (num >> 16) & 255,
    g: (num >> 8) & 255,
    b: num & 255
  };
}

function rgbToHex(r, g, b) {
  const clamp = v => Math.max(0, Math.min(255, Math.round(v)));
  return (
    ((1 << 24) + (clamp(r) << 16) + (clamp(g) << 8) + clamp(b))
      .toString(16)
      .slice(1)
      .toUpperCase()
  );
}

/**
 * WCAG 2.1 Relative Luminance
 * https://www.w3.org/TR/WCAG21/#dfn-relative-luminance
 */
function getRelativeLuminance(hex) {
  const { r, g, b } = hexToRgb(hex);
  const normalize = (v) => {
    const s = v / 255;
    return s <= 0.03928 ? s / 12.92 : Math.pow((s + 0.055) / 1.055, 2.4);
  };

  const R = normalize(r);
  const G = normalize(g);
  const B = normalize(b);

  return 0.2126 * R + 0.7152 * G + 0.0722 * B;
}

/**
 * WCAG 2.1 Contrast Ratio between two hex colors
 * Returns value in range [1, 21]
 */
function getContrastRatio(hex1, hex2) {
  const l1 = getRelativeLuminance(hex1);
  const l2 = getRelativeLuminance(hex2);
  const lighter = Math.max(l1, l2);
  const darker = Math.min(l1, l2);
  return Number(((lighter + 0.05) / (darker + 0.05)).toFixed(2));
}

/**
 * Check if contrast passes WCAG standards
 * @param {string} foreground
 * @param {string} background
 * @param {"normal"|"large"} level - large is >= 18pt regular or >= 14pt bold
 */
function isWcagCompliant(foreground, background, level = "normal") {
  const ratio = getContrastRatio(foreground, background);
  const threshold = level === "large" ? 3.0 : 4.5;
  return ratio >= threshold;
}

/**
 * Darken a hex color by a factor (0 to 1)
 */
function darken(hex, factor = 0.2) {
  const { r, g, b } = hexToRgb(hex);
  return rgbToHex(r * (1 - factor), g * (1 - factor), b * (1 - factor));
}

/**
 * Lighten a hex color by a factor (0 to 1)
 */
function lighten(hex, factor = 0.2) {
  const { r, g, b } = hexToRgb(hex);
  return rgbToHex(r + (255 - r) * factor, g + (255 - g) * factor, b + (255 - b) * factor);
}

module.exports = {
  cleanHex,
  hexToRgb,
  rgbToHex,
  getRelativeLuminance,
  getContrastRatio,
  isWcagCompliant,
  darken,
  lighten
};
