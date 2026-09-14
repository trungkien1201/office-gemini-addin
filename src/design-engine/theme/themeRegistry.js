"use strict";

const { ThemeSchema } = require("../schema/themeSchema");
const { validateThemeContrast } = require("./contrast");

const primaryPlayful = require("./themes/primaryPlayful");
const primaryPastel = require("./themes/primaryPastel");
const secondaryModern = require("./themes/secondaryModern");
const academicLight = require("./themes/academicLight");
const science = require("./themes/science");
const history = require("./themes/history");
const minimal = require("./themes/minimal");

class ThemeRegistry {
  constructor() {
    this.themes = new Map();
    this.registerDefaultThemes();
  }

  registerDefaultThemes() {
    const defaultThemes = [
      primaryPlayful,
      primaryPastel,
      secondaryModern,
      academicLight,
      science,
      history,
      minimal
    ];

    for (const theme of defaultThemes) {
      this.register(theme);
    }
  }

  register(themeData) {
    const validated = ThemeSchema.parse(themeData);
    const contrastCheck = validateThemeContrast(validated);
    if (!contrastCheck.valid) {
      console.warn(`[ThemeRegistry] Theme "${validated.id}" has contrast warnings:`, contrastCheck.issues);
    }
    this.themes.set(validated.id.toUpperCase(), validated);
    return validated;
  }

  get(themeId) {
    if (!themeId) return this.themes.get("PRIMARY_PLAYFUL");
    const key = String(themeId).toUpperCase().replace(/[-\s]/g, "_");
    return this.themes.get(key) || this.themes.get("PRIMARY_PLAYFUL");
  }

  has(themeId) {
    if (!themeId) return false;
    const key = String(themeId).toUpperCase().replace(/[-\s]/g, "_");
    return this.themes.has(key);
  }

  list() {
    return Array.from(this.themes.values());
  }

  /**
   * Recommend appropriate theme based on subject, grade, and purpose
   */
  recommendTheme({ subject, grade, purpose } = {}) {
    const s = String(subject || "").toLowerCase();
    const g = String(grade || "").toLowerCase();

    // Subject heuristics
    if (/toán|lý|hóa|sinh|tin|khoa học|science/i.test(s)) {
      return this.get("SCIENCE");
    }
    if (/sử|địa|văn|lịch sử|địa lý|ngữ văn|history/i.test(s)) {
      return this.get("HISTORY");
    }

    // Grade heuristics
    if (/lớp\s*[1-2]|tiểu học/i.test(g) || g === "1" || g === "2") {
      return this.get("PRIMARY_PLAYFUL");
    }
    if (/lớp\s*[3-5]/i.test(g) || g === "3" || g === "4" || g === "5") {
      return this.get("PRIMARY_PASTEL");
    }
    if (/thcs|lớp\s*[6-9]/i.test(g) || ["6", "7", "8", "9"].includes(g)) {
      return this.get("SECONDARY_MODERN");
    }
    if (/thpt|lớp\s*(10|11|12)/i.test(g) || ["10", "11", "12"].includes(g)) {
      return this.get("ACADEMIC_LIGHT");
    }

    return this.get("PRIMARY_PLAYFUL");
  }
}

const defaultThemeRegistry = new ThemeRegistry();

module.exports = {
  ThemeRegistry,
  themeRegistry: defaultThemeRegistry
};
