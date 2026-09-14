"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const os = require("os");

/**
 * Asset Cache for Processed Images and Icons
 */
class AssetCache {
  constructor(cacheDir = null) {
    this.cacheDir = cacheDir || path.join(os.tmpdir(), "office_gemini_asset_cache");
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

    if (fs.existsSync(filePath)) {
      const data = fs.readFileSync(filePath);
      this.memoryCache.set(key, { path: filePath, buffer: data, mimeType: "image/png" });
      return this.memoryCache.get(key);
    }
    if (fs.existsSync(svgPath)) {
      const data = fs.readFileSync(svgPath, "utf8");
      this.memoryCache.set(key, { path: svgPath, svgContent: data, mimeType: "image/svg+xml" });
      return this.memoryCache.get(key);
    }

    return null;
  }

  set(key, bufferOrString, ext = "png") {
    this.ensureDir();
    const filePath = path.join(this.cacheDir, `${key}.${ext}`);
    const isSvg = ext === "svg" || typeof bufferOrString === "string";

    if (isSvg) {
      fs.writeFileSync(filePath, bufferOrString, "utf8");
      this.memoryCache.set(key, { path: filePath, svgContent: String(bufferOrString), mimeType: "image/svg+xml" });
    } else {
      fs.writeFileSync(filePath, bufferOrString);
      this.memoryCache.set(key, { path: filePath, buffer: bufferOrString, mimeType: "image/png" });
    }

    return filePath;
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
