"use strict";

const secondaryModern = Object.freeze({
  id: "SECONDARY_MODERN",
  name: "THCS Hiện đại",
  description: "Dành cho lớp 6-9: Phong cách hiện đại, thanh lịch, cấu trúc rõ ràng với màu chàm (Indigo) và xanh đá (Slate).",
  targetGrades: ["6", "7", "8", "9", "THCS"],
  colors: {
    background: "#FFFFFF",
    surface: "#F8FAFC",
    surfaceElevated: "#EEF2FF",
    primary: "#4338CA",      // Indigo
    secondary: "#0284C7",    // Sky
    accent: "#EA580C",       // Deep Orange
    success: "#059669",
    warning: "#D97706",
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
    small: 0.06,
    medium: 0.12,
    large: 0.22,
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

module.exports = secondaryModern;
