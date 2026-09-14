"use strict";

const { themeRegistry } = require("./themeRegistry");
const { validateThemeContrast, isWcagCompliant, getContrastRatio } = require("./contrast");
const { cleanHex } = require("../utils/color");

class ThemeEngine {
  constructor(registry = themeRegistry) {
    this.registry = registry;
  }

  resolveTheme(themeIdOrData) {
    if (!themeIdOrData) {
      return this.registry.get("PRIMARY_PLAYFUL");
    }
    if (typeof themeIdOrData === "string") {
      return this.registry.get(themeIdOrData);
    }
    if (typeof themeIdOrData === "object" && themeIdOrData.id) {
      return this.registry.get(themeIdOrData.id);
    }
    return this.registry.get("PRIMARY_PLAYFUL");
  }

  getColor(theme, tokenPath, fallback = "0F172A") {
    const activeTheme = this.resolveTheme(theme);
    const parts = tokenPath.split(".");
    let current = activeTheme.colors;
    for (const part of parts) {
      if (current && typeof current === "object" && part in current) {
        current = current[part];
      } else {
        return cleanHex(fallback);
      }
    }
    return cleanHex(current || fallback);
  }

  getSpacing(theme, token = "md") {
    const activeTheme = this.resolveTheme(theme);
    return activeTheme.spacing[token] !== undefined ? activeTheme.spacing[token] : 0.35;
  }

  getRadius(theme, token = "medium") {
    const activeTheme = this.resolveTheme(theme);
    return activeTheme.radius[token] !== undefined ? activeTheme.radius[token] : 0.16;
  }

  getTypography(theme) {
    const activeTheme = this.resolveTheme(theme);
    return { ...activeTheme.typography };
  }

  validateContrast(theme) {
    const activeTheme = this.resolveTheme(theme);
    return validateThemeContrast(activeTheme);
  }
}

const defaultThemeEngine = new ThemeEngine();

module.exports = {
  ThemeEngine,
  themeEngine: defaultThemeEngine
};
