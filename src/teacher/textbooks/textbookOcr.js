"use strict";

let globalOcrProvider = null;

function setOcrProvider(provider) {
  globalOcrProvider = provider;
}

function getOcrProvider() {
  return globalOcrProvider;
}

/**
 * Heuristic to determine if a page needs OCR.
 * Checks:
 * - empty text or whitespace only
 * - character count below minUsableChars (default: 25)
 * - usable character ratio (Vietnamese / alphanumeric characters) below threshold
 */
function shouldUseOcr(pageResult, options = {}) {
  const minChars = options.minUsableChars || 25;
  const raw = (pageResult && (pageResult.normalizedText || pageResult.rawText || pageResult.textContent || "")) || "";
  const trimmed = raw.trim();

  if (!trimmed || trimmed.length === 0) return true;
  if (trimmed.length < minChars) return true;

  // Check character validity: count usable alphanumeric/vietnamese characters
  const usableChars = trimmed.match(/[\p{L}\p{N}]/gu) || [];
  const ratio = usableChars.length / trimmed.length;
  if (ratio < 0.5 && trimmed.length < 100) return true;

  return false;
}

/**
 * OCR fallback for a page image.
 * If an OCR provider is available, invokes it.
 * If no OCR provider is configured, returns fallback result without fabricating text.
 */
async function ocrPage(imagePath, options = {}) {
  const provider = options.ocrProvider || globalOcrProvider;
  if (provider && (typeof provider.recognize === "function" || typeof provider === "function")) {
    try {
      let result;
      if (typeof provider.recognize === "function") {
        result = await provider.recognize(imagePath, options);
      } else {
        result = await provider(imagePath, options);
      }
      return {
        text: (result && result.text) || "",
        method: "ocr",
        confidence: result && result.confidence,
        needsReview: Boolean(result && result.needsReview),
        warnings: (result && result.warnings) || []
      };
    } catch (err) {
      return {
        text: "",
        method: "ocr-failed",
        needsReview: true,
        warnings: [`OCR_FAILED: ${err.message}`]
      };
    }
  }

  return {
    text: "",
    method: "none",
    needsReview: true,
    warnings: ["OCR_UNAVAILABLE"]
  };
}

function hasOcrProvider(options = {}) {
  const provider = (options && options.ocrProvider) || globalOcrProvider;
  if (!provider) return false;
  if (typeof provider.isAvailable === "function") {
    return Boolean(provider.isAvailable());
  }
  return Boolean(typeof provider.recognize === "function" || typeof provider === "function");
}

module.exports = {
  shouldUseOcr,
  ocrPage,
  setOcrProvider,
  getOcrProvider,
  hasOcrProvider
};
