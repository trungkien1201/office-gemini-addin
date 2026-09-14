"use strict";

const academicLight = Object.freeze({
  id: "ACADEMIC_LIGHT",
  name: "Học thuật Trang nhã",
  description: "Dành cho THPT và đại cương: Phong cách sách giáo khoa chuẩn mực, màu xanh sẫm (Navy) và đá cẩm thạch.",
  targetGrades: ["10", "11", "12", "THPT", "all"],
  colors: {
    background: "#FFFFFF",
    surface: "#F9FAFB",
    surfaceElevated: "#F3F4F6",
    primary: "#1E3A8A",      // Deep Navy
    secondary: "#3B82F6",    // Classic Blue
    accent: "#B45309",       // Amber
    success: "#047857",
    warning: "#B45309",
    danger: "#B91C1C",
    textPrimary: "#111827",
    textSecondary: "#4B5563",
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Calibri",
    bodyFont: "Calibri",
    keywordFont: "Calibri"
  },
  radius: {
    none: 0,
    small: 0.04,
    medium: 0.08,
    large: 0.16,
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
    card: { color: "000000", opacity: 0.06, blur: 0.08, offsetY: 0.02 }
  }
});

module.exports = academicLight;
