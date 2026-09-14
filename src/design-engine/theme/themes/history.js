"use strict";

const history = Object.freeze({
  id: "HISTORY",
  name: "Lịch sử & Xã hội",
  description: "Dành cho Lịch sử, Địa lý, Ngữ văn: Tông màu ấm gốm nung (Terracotta), đồng cổ và giấy mộc.",
  targetGrades: ["all"],
  colors: {
    background: "#FFFDF9",    // Parchment white
    surface: "#FEF7EE",      // Warm cream
    surfaceElevated: "#FEE2E2",
    primary: "#9A3412",      // Terracotta brick
    secondary: "#854D0E",    // Bronze olive
    accent: "#B45309",       // Warm gold
    success: "#15803D",
    warning: "#B45309",
    danger: "#991B1B",
    textPrimary: "#1C1917",  // Warm stone dark
    textSecondary: "#44403C",
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Palatino Linotype",
    bodyFont: "Segoe UI",
    keywordFont: "Palatino Linotype"
  },
  radius: {
    none: 0,
    small: 0.05,
    medium: 0.1,
    large: 0.18,
    full: 999
  },
  spacing: {
    xs: 0.1,
    sm: 0.2,
    md: 0.35,
    lg: 0.5,
    xl: 0.75
  },
  shadow: {
    card: { color: "000000", opacity: 0.06, blur: 0.08, offsetY: 0.03 }
  }
});

module.exports = history;
