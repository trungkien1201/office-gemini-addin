"use strict";

const primaryPastel = Object.freeze({
  id: "PRIMARY_PASTEL",
  name: "Tiểu học Dịu nhẹ (Pastel)",
  description: "Dành cho lớp 1-5: Bảng màu nhẹ nhàng, dịu mắt, phù hợp học đọc viết và tranh minh họa.",
  targetGrades: ["1", "2", "3", "4", "5"],
  colors: {
    background: "#FDFDFE",
    surface: "#F1F5F9",
    surfaceElevated: "#F0FDF4",
    primary: "#0369A1",      // Ocean Blue
    secondary: "#0F766E",    // Teal
    accent: "#C2410C",       // Warm orange
    success: "#047857",
    warning: "#B45309",
    danger: "#BE123C",
    textPrimary: "#0F172A",
    textSecondary: "#334155",
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Segoe UI",
    bodyFont: "Segoe UI",
    keywordFont: "Segoe UI"
  },
  radius: {
    none: 0,
    small: 0.1,
    medium: 0.2,
    large: 0.32,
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
    card: { color: "000000", opacity: 0.05, blur: 0.08, offsetY: 0.03 }
  }
});

module.exports = primaryPastel;
