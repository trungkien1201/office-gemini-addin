"use strict";

const { assetCache } = require("./assetCache");
const { cleanHex } = require("../utils/color");

let iconUtils = null;
let lucideIcons = null;
let tablerIcons = null;
let phosphorIcons = null;

try {
  iconUtils = require("@iconify/utils");
} catch (_) {}

try {
  lucideIcons = require("@iconify-json/lucide/icons.json");
} catch (_) {}

try {
  tablerIcons = require("@iconify-json/tabler/icons.json");
} catch (_) {}

try {
  phosphorIcons = require("@iconify-json/ph/icons.json");
} catch (_) {}

/**
 * Educational Icon Set in clean Lucide / Feather vector style
 * Consistent 24x24 viewBox, stroke-width=2, round caps and joins as emergency fallback.
 */
const BUILTIN_ICONS = {
  "book-open": `<path d="M2 3h6a4 4 0 0 1 4 4v14a3 3 0 0 0-3-3H2z"></path><path d="M22 3h-6a4 4 0 0 0-4 4v14a3 3 0 0 1 3-3h7z"></path>`,
  "book": `<path d="M4 19.5A2.5 2.5 0 0 1 6.5 17H20"></path><path d="M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z"></path>`,
  "pencil": `<path d="M17 3a2.828 2.828 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"></path>`,
  "lightbulb": `<path d="M15 14c.2-1 .7-1.7 1.5-2.5 1-.9 1.5-2.2 1.5-3.5A6 6 0 0 0 6 8c0 1 .2 2.2 1.5 3.5.7.7 1.3 1.5 1.5 2.5"></path><path d="M9 18h6"></path><path d="M10 22h4"></path>`,
  "check-circle": `<path d="M22 11.08V12a10 10 0 1 1-5.93-9.14"></path><polyline points="22 4 12 14.01 9 11.01"></polyline>`,
  "help-circle": `<circle cx="12" cy="12" r="10"></circle><path d="M9.09 9a3 3 0 0 1 5.83 1c0 2-3 3-3 3"></path><line x1="12" y1="17" x2="12.01" y2="17"></line>`,
  "target": `<circle cx="12" cy="12" r="10"></circle><circle cx="12" cy="12" r="6"></circle><circle cx="12" cy="12" r="2"></circle>`,
  "award": `<circle cx="12" cy="8" r="7"></circle><polyline points="8.21 13.89 7 23 12 20 17 23 15.79 13.88"></polyline>`,
  "star": `<polygon points="12 2 15.09 8.26 22 9.27 17 14.14 18.18 21.02 12 17.77 5.82 21.02 7 14.14 2 9.27 8.91 8.26 12 2"></polygon>`,
  "clock": `<circle cx="12" cy="12" r="10"></circle><polyline points="12 6 12 12 16 14"></polyline>`,
  "arrow-right": `<line x1="5" y1="12" x2="19" y2="12"></line><polyline points="12 5 19 12 12 19"></polyline>`,
  "users": `<path d="M17 21v-2a4 4 0 0 0-4-4H5a4 4 0 0 0-4 4v2"></path><circle cx="9" cy="7" r="4"></circle><path d="M23 21v-2a4 4 0 0 0-3-3.87"></path><path d="M16 3.13a4 4 0 0 1 0 7.75"></path>`,
  "home": `<path d="M3 9l9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"></path><polyline points="9 22 9 12 15 12 15 22"></polyline>`,
  "sparkles": `<path d="m12 3-1.9 5.8a2 2 0 0 1-1.3 1.3L3 12l5.8 1.9a2 2 0 0 1 1.3 1.3L12 21l1.9-5.8a2 2 0 0 1 1.3-1.3L21 12l-5.8-1.9a2 2 0 0 1-1.3-1.3Z"></path>`,
  "message-square": `<path d="M21 15a2 2 0 0 1-2 2H7l-4 4V5a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2z"></path>`
};

const CONCEPT_ALIASES = {
  read: "book-open",
  reading: "book-open",
  sach: "book-open",
  doc: "book-open",
  write: "pencil",
  writing: "pencil",
  but: "pencil",
  viet: "pencil",
  learn: "book-open",
  study: "book-open",
  goal: "target",
  target: "target",
  muctieu: "target",
  "muc-tieu": "target",
  idea: "lightbulb",
  khampha: "lightbulb",
  sangtao: "lightbulb",
  discovery: "lightbulb",
  quiz: "help-circle",
  question: "help-circle",
  cauhoi: "help-circle",
  hoidap: "help-circle",
  check: "check-circle",
  dung: "check-circle",
  hoanthanh: "check-circle",
  success: "check-circle",
  star: "star",
  ngoisao: "star",
  award: "award",
  cup: "award",
  khenthuong: "award",
  trochoi: "award",
  game: "award",
  clock: "clock",
  thoigian: "clock",
  time: "clock",
  group: "users",
  nhom: "users",
  hocsinh: "users",
  users: "users",
  family: "users",
  home: "home",
  nha: "home",
  baitap: "home",
  homework: "home",
  next: "arrow-right",
  arrow: "arrow-right",
  tieptheo: "arrow-right",
  magic: "sparkles",
  sparkles: "sparkles",
  kheotay: "sparkles",
  compare: "git-compare",
  sosanh: "git-compare",
  letter: "type",
  chucai: "type",
  alphabet: "type",
  sound: "volume-2",
  amthanh: "volume-2",
  phatam: "volume-2"
};

class IconProvider {
  constructor(cache = assetCache, defaultFamily = "lucide") {
    this.cache = cache;
    this.defaultFamily = defaultFamily;
    this.icons = new Map(Object.entries(BUILTIN_ICONS));

    this.families = {
      lucide: lucideIcons,
      tabler: tablerIcons,
      phosphor: phosphorIcons,
      ph: phosphorIcons
    };
  }

  _resolveFamily(familyName) {
    const fam = String(familyName || this.defaultFamily).toLowerCase().trim();
    return this.families[fam] || this.families.lucide || null;
  }

  hasIcon(name, family = this.defaultFamily) {
    if (!name) return false;
    const clean = String(name).toLowerCase().trim().replace(/^(lucide:|tabler:|phosphor:|ph:)/, "");
    if (this.icons.has(clean)) return true;

    const set = this._resolveFamily(family);
    if (set && iconUtils) {
      const data = iconUtils.getIconData(set, clean);
      return !!data;
    }
    return false;
  }

  searchIcon({ concept, family = this.defaultFamily } = {}) {
    if (!concept) {
      return { name: "book-open", family: this.defaultFamily, id: `${this.defaultFamily}:book-open` };
    }

    const norm = String(concept).toLowerCase().trim().replace(/^(lucide:|tabler:|phosphor:|ph:)/, "");
    const famKey = String(family || this.defaultFamily).toLowerCase().trim();
    const set = this._resolveFamily(famKey);

    // 1. Direct concept alias lookup
    if (CONCEPT_ALIASES[norm]) {
      const candidate = CONCEPT_ALIASES[norm];
      if (set && iconUtils && iconUtils.getIconData(set, candidate)) {
        return { name: candidate, family: famKey, id: `${famKey}:${candidate}` };
      }
      if (this.icons.has(candidate)) {
        return { name: candidate, family: "builtin", id: `builtin:${candidate}` };
      }
    }

    // 2. Direct name match in family set
    if (set && iconUtils && iconUtils.getIconData(set, norm)) {
      return { name: norm, family: famKey, id: `${famKey}:${norm}` };
    }

    // 3. Built-in match
    if (this.icons.has(norm)) {
      return { name: norm, family: "builtin", id: `builtin:${norm}` };
    }

    // 4. Prefix search in set
    if (set && set.icons) {
      const match = Object.keys(set.icons).find((k) => k.includes(norm) || norm.includes(k));
      if (match) {
        return { name: match, family: famKey, id: `${famKey}:${match}` };
      }
    }

    return { name: "book-open", family: famKey, id: `${famKey}:book-open` };
  }

  getSvg(options = {}) {
    let iconName = options.icon || options.name || "book-open";
    let famKey = options.family || this.defaultFamily;

    if (typeof iconName === "object" && iconName !== null) {
      famKey = iconName.family || famKey;
      iconName = iconName.name || "book-open";
    }

    const rawStr = String(iconName).trim();
    if (rawStr.includes(":")) {
      const parts = rawStr.split(":");
      famKey = parts[0];
      iconName = parts[1];
    }

    const cleanName = String(iconName).toLowerCase().trim();
    const color = options.color || "#1D4ED8";
    const hexColor = `#${cleanHex(color)}`;
    const size = Number(options.size) || 48;
    const strokeWidth = options.strokeWidth || 2;

    const set = this._resolveFamily(famKey);
    if (set && iconUtils) {
      const iconData = iconUtils.getIconData(set, cleanName);
      if (iconData) {
        const renderData = iconUtils.iconToSVG(iconData, { width: size, height: size });
        const viewBox = renderData.attributes.viewBox || "0 0 24 24";
        let body = renderData.body;
        if (body.includes("currentColor")) {
          body = body.replace(/currentColor/g, hexColor);
        } else if (!body.includes("stroke=") && !body.includes("fill=")) {
          body = `<g stroke="${hexColor}" fill="none" stroke-width="${strokeWidth}">${body}</g>`;
        }
        return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="${viewBox}" fill="none">${body}</svg>`.trim();
      }
    }

    // Fallback to built-in map
    const paths = this.icons.get(cleanName) || this.icons.get("book-open");
    return `<svg xmlns="http://www.w3.org/2000/svg" width="${size}" height="${size}" viewBox="0 0 24 24" fill="none" stroke="${hexColor}" stroke-width="${strokeWidth}" stroke-linecap="round" stroke-linejoin="round">${paths}</svg>`.trim();
  }

  getIconSvg(name, options = {}) {
    return this.getSvg({ icon: name, ...options });
  }

  getIconAsset(name, options = {}) {
    let cleanName = typeof name === "string" ? name : (name?.name || "book-open");
    let famKey = options.family || (typeof name === "object" ? name.family : this.defaultFamily) || this.defaultFamily;

    if (typeof cleanName === "string" && cleanName.includes(":")) {
      const parts = cleanName.split(":");
      famKey = parts[0];
      cleanName = parts[1];
    }

    const color = options.color || "1D4ED8";
    const size = Number(options.size) || 96;

    const cacheKey = this.cache.computeKey({
      sourceHash: `icon_${famKey}_${cleanName}`,
      width: size,
      height: size,
      color: cleanHex(color)
    });

    const cached = this.cache.get(cacheKey);
    if (cached) {
      return {
        assetId: `icon-${famKey}-${cleanName}`,
        type: "icon",
        family: famKey,
        path: cached.path,
        svgContent: cached.svgContent,
        width: size,
        height: size,
        source: "iconify"
      };
    }

    const svg = this.getSvg({
      icon: cleanName,
      family: famKey,
      color,
      size,
      strokeWidth: options.strokeWidth || 2
    });

    const savedPath = this.cache.set(cacheKey, svg, "svg");

    return {
      assetId: `icon-${famKey}-${cleanName}`,
      type: "icon",
      family: famKey,
      path: savedPath,
      svgContent: svg,
      width: size,
      height: size,
      source: "iconify"
    };
  }
}

const defaultIconProvider = new IconProvider();

module.exports = {
  IconProvider,
  iconProvider: defaultIconProvider,
  BUILTIN_ICONS
};
