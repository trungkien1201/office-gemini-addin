"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const { assetCache } = require("./assetCache");

class BaseImageProvider {
  constructor(name = "base") {
    this.name = name;
  }
  async search(query, options = {}) {
    return [];
  }
  async generate(prompt, options = {}) {
    throw new Error(`generate() not supported by ${this.name}`);
  }
}

/**
 * Resolves images cropped or extracted directly from textbook pages
 */
class TextbookAssetProvider extends BaseImageProvider {
  constructor(storage = null, db = null) {
    super("textbook");
    this.storage = storage;
    this.db = db;
  }

  setStorage(storage) {
    this.storage = storage;
  }

  setDb(db) {
    this.db = db;
  }

  /**
   * Search textbook pages by project, source, pageNumber or semantic keyword
   */
  async findAssets({ projectId, sourceId, pageNumber, semanticQuery, bbox = null, assetType = "page" } = {}) {
    if (!this.storage || !projectId) return [];
    const results = [];

    // 1. Explicit page number
    let targetPage = pageNumber ? Number(pageNumber) : null;
    let targetBbox = bbox;

    // 2. Extract page number from query if present e.g. "Tranh SGK Trang 44: Cái nơ"
    if (!targetPage && semanticQuery) {
      const match = String(semanticQuery).match(/Trang\s*(\d+)/i);
      if (match) {
        targetPage = Number(match[1]);
      }
    }

    // 3. FTS full-text search if DB is available and no explicit page
    if (!targetPage && this.db && semanticQuery && typeof this.db.searchPagesFts === "function") {
      try {
        const cleanQuery = String(semanticQuery).replace(/\[.*?\]/g, "").replace(/[^\p{L}\p{N}\s]/gu, " ").trim();
        if (cleanQuery) {
          const ftsHits = this.db.searchPagesFts(projectId, cleanQuery);
          if (ftsHits && ftsHits.length > 0 && ftsHits[0].page_number) {
            targetPage = ftsHits[0].page_number;
            if (ftsHits[0].bbox) {
              targetBbox = ftsHits[0].bbox;
            }
          }
        }
      } catch (_) {}
    }

    if (targetPage) {
      const pageFile = this.storage.getPageImagePath(projectId, targetPage);
      if (fs.existsSync(pageFile)) {
        let finalPath = pageFile;
        let finalType = assetType || "page";
        let extractionMethod = "full_page";

        // If bbox is provided, perform region crop
        if (targetBbox && targetBbox.width > 0 && targetBbox.height > 0) {
          try {
            const sharp = require("sharp");
            const cropFilename = `crop_p${targetPage}_${Math.round(targetBbox.x)}_${Math.round(targetBbox.y)}_${Math.round(targetBbox.width)}_${Math.round(targetBbox.height)}.png`;
            const cropPath = typeof this.storage.getImagePath === "function"
              ? this.storage.getImagePath(projectId, cropFilename)
              : path.join(path.dirname(pageFile), cropFilename);

            if (!fs.existsSync(cropPath)) {
              await sharp(pageFile)
                .extract({
                  left: Math.max(0, Math.round(targetBbox.x)),
                  top: Math.max(0, Math.round(targetBbox.y)),
                  width: Math.round(targetBbox.width),
                  height: Math.round(targetBbox.height)
                })
                .toFile(cropPath);
            }
            finalPath = cropPath;
            finalType = "crop";
            extractionMethod = "bbox_crop";
          } catch (_) {
            finalPath = pageFile;
            finalType = "page";
            extractionMethod = "full_page_fallback";
          }
        }

        results.push({
          id: `sgk-p${targetPage}-${Date.now()}`,
          assetId: `sgk-page-${targetPage}`,
          projectId,
          sourceId: sourceId || "sgk-main",
          pageNumber: targetPage,
          type: finalType,
          path: finalPath,
          width: targetBbox ? targetBbox.width : 1280,
          height: targetBbox ? targetBbox.height : 720,
          aspectRatio: targetBbox ? Number((targetBbox.width / targetBbox.height).toFixed(3)) : 1.777,
          source: "textbook",
          semanticTags: semanticQuery ? [String(semanticQuery)] : [],
          bbox: targetBbox || undefined,
          extractionMethod,
          metadata: {
            pageNumber: targetPage,
            description: `Sách giáo khoa Trang ${targetPage}`,
            bbox: targetBbox || null,
            extractionMethod
          }
        });
      }
    }

    return results;
  }

  async search(query, options = {}) {
    return this.findAssets({
      projectId: options.projectId,
      sourceId: options.sourceId,
      pageNumber: options.pageNumber,
      semanticQuery: query
    });
  }
}

/**
 * Searches local bundled assets inside the repository or project
 */
class LocalAssetProvider extends BaseImageProvider {
  constructor(assetsDir = null) {
    super("asset_library");
    this.assetsDir = assetsDir || path.resolve(__dirname, "../../../assets");
  }

  async search(query, options = {}) {
    if (!fs.existsSync(this.assetsDir)) return [];
    const q = String(query || "").toLowerCase();
    const matches = [];

    try {
      const files = fs.readdirSync(this.assetsDir);
      for (const file of files) {
        const base = path.parse(file).name.toLowerCase();
        if (q && base.includes(q)) {
          const fullPath = path.join(this.assetsDir, file);
          matches.push({
            assetId: `local-${base}`,
            type: "image",
            path: fullPath,
            width: 800,
            height: 600,
            aspectRatio: 1.333,
            source: "asset_library"
          });
        }
      }
    } catch (_) {}

    return matches;
  }
}

/**
 * Image generation provider base interface (Section 8)
 */
class ImageGenerationProvider extends BaseImageProvider {
  constructor(name = "image_generation") {
    super(name);
  }

  async generate({ prompt, aspectRatio = "4:3", style = "friendly-flat-educational", grade = 1, subject = "Tiếng Việt" } = {}) {
    throw new Error("generate() must be implemented by subclass");
  }
}

/**
 * Educational image prompt builder (Section 8.1)
 */
function buildEducationalImagePrompt({ subject, grade = 1, visualQuery = "", theme = null, style = "friendly-flat-educational" } = {}) {
  const cleanSubject = String(visualQuery || subject || "học sinh").replace(/[^\p{L}\p{N}\s-]/gu, " ").trim();
  const isEarly = /1|2|tiểu học/i.test(String(grade));

  if (isEarly) {
    return `Simple friendly educational illustration of ${cleanSubject}, clean soft pastel background, large centered object, no text, no letters, no words, no watermark, child-friendly, Vietnamese primary-school learning material, clear silhouette, minimal unnecessary details, high contrast, vibrant colors`;
  }

  return `Clean educational vector illustration of ${cleanSubject}, clear focus, neutral background, professional textbook quality, no text, no watermark, well-defined silhouette, educational diagrammatic style`;
}

/**
 * Generates educational visuals using AI service with cache and SVG fallback (Section 8)
 */
class GeminiImageProvider extends ImageGenerationProvider {
  constructor(aiService = null, cache = assetCache, options = {}) {
    super("generated");
    this.aiService = aiService;
    this.cache = cache;
    this.model = options.model || "gemini-3.1-flash-image";
  }

  async generate(promptOrParams, options = {}) {
    let prompt = "";
    let aspectRatio = "4:3";
    let style = "friendly-flat-educational";
    let grade = 1;
    let subject = "Tiếng Việt";
    let rawSubject = "Minh họa";

    if (typeof promptOrParams === "object" && promptOrParams !== null) {
      rawSubject = promptOrParams.subject || promptOrParams.visualQuery || "Minh họa";
      prompt = promptOrParams.prompt || buildEducationalImagePrompt(promptOrParams);
      aspectRatio = promptOrParams.aspectRatio || "4:3";
      style = promptOrParams.style || style;
      grade = promptOrParams.grade || grade;
      subject = promptOrParams.subject || subject;
    } else {
      rawSubject = String(promptOrParams || "Minh họa");
      prompt = buildEducationalImagePrompt({
        subject: rawSubject,
        grade: options.grade || 1,
        theme: options.theme,
        style: options.style || style
      });
      aspectRatio = options.aspectRatio || "4:3";
    }

    // 8.2 Cache: hash(model + prompt + aspectRatio + style)
    const promptHash = crypto.createHash("sha256").update(String(prompt)).digest("hex").slice(0, 16);
    const cacheKey = this.cache.computeKey({
      sourceHash: `${this.model}_${promptHash}_${aspectRatio}_${style}`,
      width: 800,
      height: 600
    });

    const cached = this.cache.get(cacheKey);
    if (cached) {
      const meta = cached.metadata || {};
      const fallback = meta.fallback === true || meta.realAi === false || !meta.realAi;
      const realAi = meta.provenanceKnown === false ? false : Boolean(meta.realAi && !fallback);

      return {
        assetId: `gen-${cacheKey.slice(0, 8)}`,
        type: "illustration",
        path: cached.path,
        width: meta.width || 800,
        height: meta.height || 600,
        aspectRatio: meta.aspectRatio || (aspectRatio === "16:9" ? 1.777 : 1.333),
        source: "generated",
        cached: true,
        realAi,
        fallback,
        provider: meta.provider || (fallback ? "fallback_svg" : "gemini"),
        model: meta.model || this.model,
        mimeType: meta.mimeType || (fallback ? "image/svg+xml" : "image/png"),
        provenanceKnown: meta.provenanceKnown !== false
      };
    }

    // 8.3 Attempt real AI image generation via aiService if method is available
    if (this.aiService && typeof this.aiService.generateImage === "function") {
      try {
        const genRes = await this.aiService.generateImage({
          prompt,
          aspectRatio,
          model: this.model
        });
        if (genRes && (genRes.buffer || genRes.localPath)) {
          const isFallback = genRes.fallback === true || genRes.realAi === false || (typeof genRes.mimeType === "string" && genRes.mimeType.includes("svg"));
          const isRealAi = !isFallback && genRes.realAi !== false;
          const provider = genRes.provider || (isFallback ? "fallback_svg" : "gemini");
          const metadata = {
            source: "generated",
            provider,
            model: this.model,
            mimeType: genRes.mimeType || (isFallback ? "image/svg+xml" : "image/png"),
            realAi: isRealAi,
            fallback: isFallback,
            width: genRes.width || 800,
            height: genRes.height || 600,
            aspectRatio: aspectRatio === "16:9" ? 1.777 : 1.333,
            promptHash
          };

          let finalPath = genRes.localPath;
          if (genRes.buffer) {
            finalPath = this.cache.set(cacheKey, genRes.buffer, isFallback ? "svg" : "png", metadata);
          } else if (finalPath) {
            this.cache.setMetadata(cacheKey, metadata);
          }

          return {
            assetId: `gen-${cacheKey.slice(0, 8)}`,
            type: "illustration",
            path: finalPath,
            width: genRes.width || 800,
            height: genRes.height || 600,
            aspectRatio: aspectRatio === "16:9" ? 1.777 : 1.333,
            source: "generated",
            realAi: isRealAi,
            fallback: isFallback,
            provider,
            model: this.model,
            mimeType: metadata.mimeType,
            provenanceKnown: true
          };
        }
      } catch (_) {}
    }

    // Fallback: high quality vector SVG graphic (Section 8.3: Safe SVG placeholder is final fallback)
    const cleanSubject = String(rawSubject).slice(0, 60);
    const svg = `
<svg xmlns="http://www.w3.org/2000/svg" width="800" height="600" viewBox="0 0 800 600">
  <defs>
    <linearGradient id="bgGrad" x1="0%" y1="0%" x2="100%" y2="100%">
      <stop offset="0%" stop-color="#EFF6FF"/>
      <stop offset="100%" stop-color="#DBEAFE"/>
    </linearGradient>
  </defs>
  <rect width="800" height="600" rx="24" fill="url(#bgGrad)"/>
  <rect x="20" y="20" width="760" height="560" rx="16" fill="none" stroke="#3B82F6" stroke-width="2" stroke-dasharray="8 6"/>
  <circle cx="400" cy="270" r="100" fill="#2563EB" opacity="0.12"/>
  <text x="400" y="270" font-family="Segoe UI, sans-serif" font-size="64" text-anchor="middle" dominant-baseline="middle">🎨</text>
  <text x="400" y="400" font-family="Segoe UI, sans-serif" font-size="28" fill="#1E3A8A" font-weight="bold" text-anchor="middle">
    ${cleanSubject}
  </text>
  <text x="400" y="440" font-family="Segoe UI, sans-serif" font-size="18" fill="#64748B" text-anchor="middle">
    Hình ảnh trực quan hóa sư phạm
  </text>
</svg>`.trim();

    const metadata = {
      source: "generated",
      provider: "fallback_svg",
      model: this.model,
      mimeType: "image/svg+xml",
      realAi: false,
      fallback: true,
      width: 800,
      height: 600,
      aspectRatio: 1.333,
      promptHash
    };

    const savedPath = this.cache.set(cacheKey, svg, "svg", metadata);
    return {
      assetId: `gen-${cacheKey.slice(0, 8)}`,
      type: "illustration",
      path: savedPath,
      width: 800,
      height: 600,
      aspectRatio: 1.333,
      source: "generated",
      svgContent: svg,
      realAi: false,
      fallback: true,
      provider: "fallback_svg",
      model: this.model,
      mimeType: "image/svg+xml",
      provenanceKnown: true
    };
  }
}

module.exports = {
  BaseImageProvider,
  ImageGenerationProvider,
  buildEducationalImagePrompt,
  TextbookAssetProvider,
  LocalAssetProvider,
  GeminiImageProvider
};
