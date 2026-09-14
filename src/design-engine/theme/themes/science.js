"use strict";

const science = Object.freeze({
  id: "SCIENCE",
  name: "Khoa học Tự nhiên",
  description: "Dành cho Toán, Lý, Hóa, Sinh, Tin: Bảng màu Teal, Cyan và Slate công nghệ cao.",
  targetGrades: ["all"],
  colors: {
    background: "#FFFFFF",
    surface: "#F0FDFA",      // Very light teal
    surfaceElevated: "#E0F2FE",
    primary: "#0F766E",      // Dark Teal
    secondary: "#0284C7",    // Ocean
    accent: "#D97706",       // Energy amber
    success: "#059669",
    warning: "#D97706",
    danger: "#E11D48",
    textPrimary: "#0F172A",
    textSecondary: "#334155",
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Segoe UI",
    bodyFont: "Segoe UI",
    keywordFont: "Consolas"
  },
  radius: {
    none: 0,
    small: 0.05,
    medium: 0.12,
    large: 0.2,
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
    card: { color: "000000", opacity: 0.07, blur: 0.08, offsetY: 0.03 }
  }
});

module.exports = science;
