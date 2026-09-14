"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const os = require("os");

/**
 * Asset Cache for Processed Images and Icons
 */
class AssetCache {
  constructor(cacheDirOrOptions = null) {
    if (typeof cacheDirOrOptions === "object" && cacheDirOrOptions !== null) {
      this.cacheDir = cacheDirOrOptions.cacheDir || path.join(os.tmpdir(), "office_gemini_asset_cache");
    } else {
      this.cacheDir = cacheDirOrOptions || path.join(os.tmpdir(), "office_gemini_asset_cache");
    }
    this.memoryCache = new Map();
    this.ensureDir();
  }

  ensureDir() {
    if (!fs.existsSync(this.cacheDir)) {
      try {
        fs.mkdirSync(this.cacheDir, { recursive: true });
      } catch (_) {}
    }
  }

  computeKey({ sourceHash, width, height, cropStrategy = "cover", radius = 0, color = "" }) {
    const raw = `${sourceHash}_${width}_${height}_${cropStrategy}_${radius}_${color}`;
    return crypto.createHash("sha256").update(raw).digest("hex").slice(0, 32);
  }

  get(key) {
    if (this.memoryCache.has(key)) {
      return this.memoryCache.get(key);
    }
    const filePath = path.join(this.cacheDir, `${key}.png`);
    const svgPath = path.join(this.cacheDir, `${key}.svg`);
    const metaPath = path.join(this.cacheDir, `${key}.meta.json`);

    let metadata = null;
    if (fs.existsSync(metaPath)) {
      try {
        const metaJson = JSON.parse(fs.readFileSync(metaPath, "utf8"));
        metadata = metaJson.metadata || metaJson;
      } catch (_) {}
    } else {
      // Legacy cache without metadata
      metadata = {
        provenanceKnown: false,
        realAi: false,
        fallback: true,
        provider: "legacy_cache",
        mimeType: fs.existsSync(svgPath) ? "image/svg+xml" : "image/png"
      };
    }

    if (fs.existsSync(filePath)) {
      const data = fs.readFileSync(filePath);
      const entry = { path: filePath, buffer: data, mimeType: "image/png", metadata };
      this.memoryCache.set(key, entry);
      return entry;
    }
    if (fs.existsSync(svgPath)) {
      const data = fs.readFileSync(svgPath, "utf8");
      const entry = { path: svgPath, svgContent: data, mimeType: "image/svg+xml", metadata };
      this.memoryCache.set(key, entry);
      return entry;
    }

    return null;
  }

  set(key, bufferOrString, extOrMetadata = "png", metadata = null) {
    this.ensureDir();
    let ext = "png";
    let meta = metadata;
    if (typeof extOrMetadata === "object" && extOrMetadata !== null) {
      meta = extOrMetadata;
      ext = "png";
    } else if (typeof extOrMetadata === "string") {
      ext = extOrMetadata;
    }

    const filePath = path.join(this.cacheDir, `${key}.${ext}`);
    const isSvg = ext === "svg" || typeof bufferOrString === "string";

    if (isSvg) {
      fs.writeFileSync(filePath, bufferOrString, "utf8");
    } else {
      fs.writeFileSync(filePath, bufferOrString);
    }

    const resolvedMeta = meta ? {
      source: meta.source || "generated",
      provider: meta.provider || (isSvg ? "fallback_svg" : "generated"),
      model: meta.model || null,
      mimeType: meta.mimeType || (isSvg ? "image/svg+xml" : "image/png"),
      realAi: meta.realAi !== undefined ? meta.realAi : !Boolean(meta.fallback),
      fallback: Boolean(meta.fallback),
      width: meta.width || 800,
      height: meta.height || 600,
      aspectRatio: meta.aspectRatio || 1.333,
      promptHash: meta.promptHash || null,
      provenanceKnown: true
    } : {
      provenanceKnown: false,
      realAi: false,
      fallback: true,
      provider: "legacy_cache",
      mimeType: isSvg ? "image/svg+xml" : "image/png"
    };

    const metaRecord = {
      path: filePath,
      ext,
      createdAt: new Date().toISOString(),
      metadata: resolvedMeta
    };

    try {
      fs.writeFileSync(path.join(this.cacheDir, `${key}.meta.json`), JSON.stringify(metaRecord, null, 2), "utf8");
    } catch (_) {}

    const entry = isSvg
      ? { path: filePath, svgContent: String(bufferOrString), mimeType: "image/svg+xml", metadata: resolvedMeta }
      : { path: filePath, buffer: bufferOrString, mimeType: "image/png", metadata: resolvedMeta };

    this.memoryCache.set(key, entry);
    return filePath;
  }

  setMetadata(key, metadata) {
    this.ensureDir();
    const metaPath = path.join(this.cacheDir, `${key}.meta.json`);
    const metaRecord = {
      createdAt: new Date().toISOString(),
      metadata: { ...metadata, provenanceKnown: true }
    };
    try {
      fs.writeFileSync(metaPath, JSON.stringify(metaRecord, null, 2), "utf8");
    } catch (_) {}
    if (this.memoryCache.has(key)) {
      const existing = this.memoryCache.get(key);
      existing.metadata = metaRecord.metadata;
    }
  }

  clear() {
    this.memoryCache.clear();
    if (fs.existsSync(this.cacheDir)) {
      try {
        const files = fs.readdirSync(this.cacheDir);
        for (const file of files) {
          fs.unlinkSync(path.join(this.cacheDir, file));
        }
      } catch (_) {}
    }
  }
}

const defaultAssetCache = new AssetCache();

module.exports = {
  AssetCache,
  assetCache: defaultAssetCache
};
