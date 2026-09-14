"use strict";

const fs = require("fs");
const crypto = require("crypto");
const { assetCache } = require("./assetCache");

let sharp = null;
try {
  sharp = require("sharp");
} catch (_) {
  // Sharp is optional; fallback processor used if sharp is not compiled
}

class ImageProcessor {
  constructor(cache = assetCache) {
    this.cache = cache;
    this.hasSharp = Boolean(sharp);
  }

  isSharpAvailable() {
    return this.hasSharp;
  }

  computeHash(bufferOrPath) {
    const hash = crypto.createHash("sha256");
    if (Buffer.isBuffer(bufferOrPath)) {
      hash.update(bufferOrPath);
    } else if (typeof bufferOrPath === "string" && fs.existsSync(bufferOrPath)) {
      hash.update(fs.readFileSync(bufferOrPath));
    } else {
      hash.update(String(bufferOrPath));
    }
    return hash.digest("hex").slice(0, 16);
  }

  /**
   * Process an image (resize, crop with cover/contain, rounded corners)
   */
  async processImage({
    source, // Buffer or filepath
    input,  // Alias for source
    targetWidth = 800,
    targetHeight = 600,
    fit = "cover", // "cover" | "contain"
    radius = 0,
    focalPoint = null,
    shadow = null,
    background = "#FFFFFF"
  }) {
    const rawInput = source || input;
    if (!rawInput) {
      throw new Error("Invalid input: source or input must be provided to processImage");
    }

    const sourceHash = this.computeHash(rawInput);
    const cacheKey = this.cache.computeKey({
      sourceHash,
      width: targetWidth,
      height: targetHeight,
      cropStrategy: fit,
      radius,
      background: fit === "contain" ? background : undefined
    });

    const cached = this.cache.get(cacheKey);
    if (cached) {
      return {
        path: cached.path,
        width: targetWidth,
        height: targetHeight,
        aspectRatio: targetWidth / targetHeight,
        cached: true
      };
    }

    // 1. If Sharp is available, use high-performance libvips
    if (this.hasSharp) {
      try {
        const resizeOpts = {
          width: targetWidth,
          height: targetHeight,
          fit: fit === "contain" ? sharp.fit.contain : sharp.fit.cover
        };

        if (fit === "contain" && background) {
          resizeOpts.background = background;
        } else if (fit === "cover" && !focalPoint) {
          // Prioritize attention or entropy crop
          resizeOpts.position = sharp.strategy && sharp.strategy.attention ? sharp.strategy.attention : sharp.strategy.entropy;
        }

        let pipeline = sharp(rawInput).resize(resizeOpts);

        if (radius > 0) {
          const mask = Buffer.from(`
            <svg width="${targetWidth}" height="${targetHeight}">
              <rect x="0" y="0" width="${targetWidth}" height="${targetHeight}" rx="${radius}" ry="${radius}" fill="#fff"/>
            </svg>
          `);
          pipeline = pipeline.composite([{ input: mask, blend: "dest-in" }]);
        }

        const outBuffer = await pipeline.png().toBuffer();
        const savedPath = this.cache.set(cacheKey, outBuffer, "png");

        return {
          path: savedPath,
          width: targetWidth,
          height: targetHeight,
          aspectRatio: targetWidth / targetHeight,
          cached: false
        };
      } catch (err) {
        // Fall back if Sharp processing fails
        console.warn("[ImageProcessor] Sharp processing failed, falling back:", err.message);
      }
    }

    // 2. Fallback processor (No sharp native module or error):
    if (typeof rawInput === "string" && fs.existsSync(rawInput)) {
      const buf = fs.readFileSync(rawInput);
      const savedPath = this.cache.set(cacheKey, buf, "png");
      return {
        path: savedPath,
        width: targetWidth,
        height: targetHeight,
        aspectRatio: targetWidth / targetHeight,
        cached: false
      };
    }

    if (Buffer.isBuffer(rawInput)) {
      const savedPath = this.cache.set(cacheKey, rawInput, "png");
      return {
        path: savedPath,
        width: targetWidth,
        height: targetHeight,
        aspectRatio: targetWidth / targetHeight,
        cached: false
      };
    }

    throw new Error("Invalid input to ImageProcessor");
  }
}

const defaultImageProcessor = new ImageProcessor();

module.exports = {
  ImageProcessor,
  imageProcessor: defaultImageProcessor
};
