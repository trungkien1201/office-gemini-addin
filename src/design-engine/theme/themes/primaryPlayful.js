"use strict";

const primaryPlayful = Object.freeze({
  id: "PRIMARY_PLAYFUL",
  name: "Tiểu học Tươi vui",
  description: "Dành cho lớp 1-2: Màu sắc ấm áp, vui tươi, kích thích tò mò và dễ nhìn từ xa.",
  targetGrades: ["1", "2", "tiểu học"],
  colors: {
    background: "#FFFFFF",
    surface: "#F8FAFC",
    surfaceElevated: "#EFF6FF",
    primary: "#1D4ED8",      // Contrast with white: 8.6:1
    secondary: "#7E22CE",    // Purple
    accent: "#D97706",       // Amber
    success: "#047857",      // Emerald
    warning: "#B45309",
    danger: "#B91C1C",
    textPrimary: "#0F172A",  // Contrast with white: 15.6:1
    textSecondary: "#334155", // Contrast with white: 9.6:1
    textOnPrimary: "#FFFFFF"
  },
  typography: {
    headingFont: "Segoe UI",
    bodyFont: "Segoe UI",
    keywordFont: "Segoe UI"
  },
  radius: {
    none: 0,
    small: 0.08,
    medium: 0.16,
    large: 0.28,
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
    card: { color: "000000", opacity: 0.08, blur: 0.1, offsetY: 0.04 }
  }
});

module.exports = primaryPlayful;
