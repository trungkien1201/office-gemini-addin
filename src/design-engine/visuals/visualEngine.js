"use strict";

const { imageProcessor } = require("./imageProcessor");
const { iconProvider } = require("./iconProvider");
const { TextbookAssetProvider, LocalAssetProvider, GeminiImageProvider } = require("./imageProvider");
const { assetCache } = require("./assetCache");

class VisualEngine {
  constructor(options = {}) {
    this.cache = options.cache || assetCache;
    this.imageProcessor = options.imageProcessor || imageProcessor;
    this.iconProvider = options.iconProvider || iconProvider;
    this.logger = options.logger;

    this.textbookProvider = options.textbookProvider || new TextbookAssetProvider(options.storage, options.db);
    this.localProvider = options.localProvider || new LocalAssetProvider(options.assetsDir);
    this.imageProvider = options.imageProvider || options.geminiProvider || new GeminiImageProvider(options.aiService, this.cache);
    this.geminiProvider = this.imageProvider;
  }

  setStorage(storage) {
    this.textbookProvider.setStorage(storage);
  }

  setDb(db) {
    if (typeof this.textbookProvider.setDb === "function") {
      this.textbookProvider.setDb(db);
    }
  }

  /**
   * Resolve visual asset according to strict priority (Section XIV):
   * 1. Textbook exact image
   * 2. Local asset library
   * 3. Iconify vector icon
   * 4. AI image generator
   */
  async resolveVisual(visualIntent = {}, context = {}) {
    const { type, subject, sourcePriority, suggestedIcon } = visualIntent;
    const priority = Array.isArray(sourcePriority) && sourcePriority.length > 0
      ? sourcePriority
      : ["textbook", "asset_library", "iconify", "generated"];

    const projectId = context.projectId;
    const pageNumber = context.sourcePage;

    // 1. If type is specifically an icon or suggestedIcon is provided and priority favors iconify
    if (type === "icon" || suggestedIcon) {
      const iconName = suggestedIcon || subject || "book-open";
      const iconAsset = this.iconProvider.getIconAsset(iconName, {
        color: context.theme ? context.theme.colors.primary : "1D4ED8",
        size: 120
      });
      return {
        ...iconAsset,
        aspectRatio: 1.0,
        altText: subject || iconName
      };
    }

    // Step through source priority
    for (const source of priority) {
      if (source === "textbook") {
        const found = await this.textbookProvider.findAssets({
          projectId,
          sourceId: context.sourceId,
          pageNumber,
          semanticQuery: subject
        });
        if (found.length > 0) {
          return {
            ...found[0],
            type: "image"
          };
        }
      }

      if (source === "asset_library") {
        const found = await this.localProvider.search(subject);
        if (found.length > 0) {
          return found[0];
        }
      }

      if (source === "iconify" && (type === "icon" || this.iconProvider.hasIcon(subject))) {
        const iconAsset = this.iconProvider.getIconAsset(subject, {
          color: context.theme ? context.theme.colors.primary : "1D4ED8"
        });
        return {
          ...iconAsset,
          aspectRatio: 1.0,
          altText: subject
        };
      }

      if (source === "generated") {
        const generated = await this.imageProvider.generate(subject || "Hình minh họa bài học", {
          grade: context.grade,
          subject: context.subject,
          theme: context.theme
        });
        return {
          ...generated,
          altText: subject || "Hình minh họa"
        };
      }
    }

    // Fallback: generate high quality placeholder
    const fallback = await this.imageProvider.generate(subject || "Bài học", {
      grade: context.grade,
      subject: context.subject,
      theme: context.theme
    });
    return {
      ...fallback,
      altText: subject || "Bài học"
    };
  }

  /**
   * Prepares a resolved visual asset for a target box using Sharp,
   * avoiding aspect-ratio distortion and applying cover/contain/rounded-corners.
   */
  async prepareVisualAsset(asset, {
    targetWidth = 800,
    targetHeight = 600,
    fit = "cover",
    radius = 0,
    background = "#FFFFFF",
    focalPoint = null
  } = {}) {
    if (!asset || (!asset.path && !asset.imageUrl && !asset.buffer)) {
      return asset;
    }

    const input = asset.path || asset.buffer || asset.imageUrl;
    // If input is SVG vector, SVG handles scaling naturally without pixelation
    if (typeof input === "string" && input.endsWith(".svg")) {
      return {
        ...asset,
        targetWidth,
        targetHeight,
        fit
      };
    }

    try {
      const processed = await this.imageProcessor.processImage({
        source: input,
        targetWidth: Math.round(targetWidth),
        targetHeight: Math.round(targetHeight),
        fit,
        radius,
        background,
        focalPoint
      });

      return {
        ...asset,
        path: processed.path,
        width: processed.width,
        height: processed.height,
        aspectRatio: processed.aspectRatio,
        processed: true
      };
    } catch (err) {
      if (this.logger) {
        this.logger.warn("visualEngine.prepareVisualAsset.failed", { error: err.message, assetId: asset.assetId });
      }
      return asset;
    }
  }
}

function createVisualEngine(options = {}) {
  return new VisualEngine(options);
}

const defaultVisualEngine = new VisualEngine();

module.exports = {
  createVisualEngine,
  VisualEngine,
  visualEngine: defaultVisualEngine
};
