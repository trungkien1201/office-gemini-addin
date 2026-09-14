"use strict";

const minimal = Object.freeze({
  id: "MINIMAL",
  name: "Tối giản & Rõ nét",
  description: "Phong cách tối giản, tương phản cao, tập trung tuyệt đối vào nội dung và hình ảnh.",
  targetGrades: ["all"],
  colors: {
    background: "#FFFFFF",
    surface: "#F8FAFC",
    surfaceElevated: "#F1F5F9",
    primary: "#0F172A",      // Dark Slate (15:1 contrast)
    secondary: "#475569",    // Medium Slate
    accent: "#2563EB",       // Electric Blue
    success: "#16A34A",
    warning: "#CA8A04",
    danger: "#DC2626",
    textPrimary: "#0F172A",
    textSecondary: "#475569",
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Segoe UI",
    bodyFont: "Segoe UI",
    keywordFont: "Segoe UI Semibold"
  },
  radius: {
    none: 0,
    small: 0.04,
    medium: 0.08,
    large: 0.14,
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
    card: { color: "000000", opacity: 0.04, blur: 0.06, offsetY: 0.02 }
  }
});

module.exports = minimal;
