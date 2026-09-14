"use strict";

/**
 * Grade-based Typography Profiles (Section XI)
 * Prevents text from shrinking into illegible micro-fonts in classroom presentation.
 */

const TYPOGRAPHY_PROFILES = Object.freeze({
  PRIMARY_EARLY: Object.freeze({
    id: "PRIMARY_EARLY",
    name: "Tiểu học Lớp 1-2",
    title: { min: 32, max: 40, default: 36 },
    keyword: { min: 40, max: 64, default: 52 },
    body: { min: 22, max: 28, default: 24, hardMin: 22 },
    caption: { min: 18, max: 20, default: 18, hardMin: 18 }
  }),
  PRIMARY_UPPER: Object.freeze({
    id: "PRIMARY_UPPER",
    name: "Tiểu học Lớp 3-5",
    title: { min: 32, max: 40, default: 36 },
    keyword: { min: 36, max: 48, default: 42 },
    body: { min: 20, max: 26, default: 22, hardMin: 20 },
    caption: { min: 16, max: 18, default: 18, hardMin: 16 }
  }),
  SECONDARY: Object.freeze({
    id: "SECONDARY",
    name: "THCS Lớp 6-9",
    title: { min: 30, max: 36, default: 34 },
    keyword: { min: 32, max: 44, default: 38 },
    body: { min: 18, max: 24, default: 20, hardMin: 18 },
    caption: { min: 16, max: 18, default: 16, hardMin: 14 }
  }),
  HIGH_SCHOOL: Object.freeze({
    id: "HIGH_SCHOOL",
    name: "THPT Lớp 10-12",
    title: { min: 28, max: 36, default: 32 },
    keyword: { min: 30, max: 40, default: 36 },
    body: { min: 16, max: 22, default: 18, hardMin: 16 },
    caption: { min: 14, max: 16, default: 14, hardMin: 12 }
  })
});

function getTypographyProfile(grade) {
  if (!grade) return TYPOGRAPHY_PROFILES.PRIMARY_EARLY;
  const g = String(grade).toLowerCase();

  if (/lớp\s*[1-2]|tiểu học/i.test(g) || g === "1" || g === "2") {
    return TYPOGRAPHY_PROFILES.PRIMARY_EARLY;
  }
  if (/lớp\s*[3-5]/i.test(g) || g === "3" || g === "4" || g === "5") {
    return TYPOGRAPHY_PROFILES.PRIMARY_UPPER;
  }
  if (/thcs|lớp\s*[6-9]/i.test(g) || ["6", "7", "8", "9"].includes(g)) {
    return TYPOGRAPHY_PROFILES.SECONDARY;
  }
  if (/thpt|lớp\s*(10|11|12)/i.test(g) || ["10", "11", "12"].includes(g)) {
    return TYPOGRAPHY_PROFILES.HIGH_SCHOOL;
  }

  return TYPOGRAPHY_PROFILES.PRIMARY_EARLY;
}

module.exports = {
  TYPOGRAPHY_PROFILES,
  getTypographyProfile
};
