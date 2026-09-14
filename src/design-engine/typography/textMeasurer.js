"use strict";

const { ptToInch } = require("../layout/slideMetrics");

let canvasLib = null;
try {
  canvasLib = require("@napi-rs/canvas");
} catch (_) {}

function isCanvasAvailable() {
  return !!canvasLib && typeof canvasLib.createCanvas === "function";
}

// Average character width factors relative to font size (em units)
const BASE_EM_WIDTHS = {
  // Numbers & common symbols
  " ": 0.28, "0": 0.55, "1": 0.45, "2": 0.55, "3": 0.55, "4": 0.55,
  "5": 0.55, "6": 0.55, "7": 0.55, "8": 0.55, "9": 0.55,
  ".": 0.28, ",": 0.28, ":": 0.28, ";": 0.28, "-": 0.35, "+": 0.58,
  "=": 0.58, "(": 0.35, ")": 0.35, "?": 0.50, "!": 0.30, "\"": 0.40,

  // Lowercase standard
  "a": 0.52, "b": 0.55, "c": 0.48, "d": 0.55, "e": 0.52, "f": 0.30,
  "g": 0.55, "h": 0.55, "i": 0.24, "j": 0.24, "k": 0.50, "l": 0.24,
  "m": 0.82, "n": 0.55, "o": 0.55, "p": 0.55, "q": 0.55, "r": 0.35,
  "s": 0.45, "t": 0.32, "u": 0.55, "v": 0.48, "w": 0.72, "x": 0.48,
  "y": 0.48, "z": 0.45,

  // Uppercase standard
  "A": 0.68, "B": 0.65, "C": 0.68, "D": 0.72, "E": 0.62, "F": 0.58,
  "G": 0.74, "H": 0.72, "I": 0.28, "J": 0.45, "K": 0.65, "L": 0.54,
  "M": 0.88, "N": 0.72, "O": 0.75, "P": 0.62, "Q": 0.75, "R": 0.68,
  "S": 0.62, "T": 0.60, "U": 0.70, "V": 0.65, "W": 0.94, "X": 0.65,
  "Y": 0.65, "Z": 0.62,

  // Vietnamese specific characters
  "ă": 0.54, "â": 0.54, "đ": 0.58, "ê": 0.54, "ô": 0.56, "ơ": 0.56, "ư": 0.56,
  "Ă": 0.70, "Â": 0.70, "Đ": 0.74, "Ê": 0.64, "Ô": 0.77, "Ơ": 0.77, "Ư": 0.72
};

function getCharEmWidth(char) {
  if (BASE_EM_WIDTHS[char]) return BASE_EM_WIDTHS[char];
  const normalized = char.normalize("NFD")[0];
  if (BASE_EM_WIDTHS[normalized]) return BASE_EM_WIDTHS[normalized];
  if (char >= "A" && char <= "Z") return 0.70;
  return 0.52;
}

/**
 * Abstract Text Measurement Provider
 */
class TextMeasurementProvider {
  measure(options = {}) {
    throw new Error("measure must be implemented by subclass");
  }
}

/**
 * Heuristic fallback measurement provider (character width table)
 */
class HeuristicTextMeasurementProvider extends TextMeasurementProvider {
  measure({ text, fontSizePt = 24, bold = false, maxWidthInch = 9.0, lineHeight = 1.3, maxHeightInch = null }) {
    const clean = String(text || "").trim();
    if (!clean) {
      return { width: 0, height: 0, lineCount: 0, lines: [], maxLineWidth: 0, singleLineHeight: 0, fits: true };
    }

    const measureLineWidthPt = (lineStr) => {
      let totalEm = 0;
      for (let i = 0; i < lineStr.length; i++) {
        totalEm += getCharEmWidth(lineStr[i]);
      }
      return totalEm * fontSizePt * (bold ? 1.06 : 1.0);
    };

    const measureLineWidthInch = (lineStr) => ptToInch(measureLineWidthPt(lineStr));

    const rawParagraphs = clean.split("\n");
    const lines = [];

    for (const paragraph of rawParagraphs) {
      const words = paragraph.trim().split(/\s+/);
      if (words.length === 0 || (words.length === 1 && words[0] === "")) {
        lines.push("");
        continue;
      }

      let currentLine = words[0];
      for (let i = 1; i < words.length; i++) {
        const candidate = currentLine + " " + words[i];
        if (measureLineWidthInch(candidate) <= maxWidthInch) {
          currentLine = candidate;
        } else {
          lines.push(currentLine);
          currentLine = words[i];
        }
      }
      lines.push(currentLine);
    }

    let maxLineWidth = 0;
    for (const l of lines) {
      const w = measureLineWidthInch(l);
      if (w > maxLineWidth) maxLineWidth = w;
    }

    const singleLineHeightInches = ptToInch(fontSizePt * lineHeight);
    const totalHeightInches = Number((lines.length * singleLineHeightInches).toFixed(3));
    const finalWidth = Number(Math.min(maxWidthInch, maxLineWidth).toFixed(3));

    const fits = maxHeightInch !== null ? (totalHeightInches <= maxHeightInch && finalWidth <= maxWidthInch + 0.05) : true;

    return {
      width: finalWidth,
      height: totalHeightInches,
      lineCount: lines.length,
      lines,
      maxLineWidth: Number(maxLineWidth.toFixed(3)),
      singleLineHeight: Number(singleLineHeightInches.toFixed(3)),
      fits
    };
  }
}

/**
 * Real font measurement provider using Node canvas (@napi-rs/canvas)
 * Handles precise Vietnamese Unicode diacritics and typography.
 */
class CanvasTextMeasurementProvider extends TextMeasurementProvider {
  constructor(canvasFactory = canvasLib) {
    super();
    this.canvasFactory = canvasFactory || canvasLib;
    if (this.canvasFactory && typeof this.canvasFactory.createCanvas === "function") {
      this.canvas = this.canvasFactory.createCanvas(10, 10);
      this.ctx = this.canvas.getContext("2d");
    } else {
      this.ctx = null;
    }
  }

  measure({
    text,
    fontFamily = "Segoe UI",
    fontSizePt = 24,
    fontWeight = "normal",
    bold = false,
    maxWidthInch = 9.0,
    lineHeight = 1.3,
    maxHeightInch = null
  }) {
    if (!this.ctx) {
      return new HeuristicTextMeasurementProvider().measure({
        text,
        fontSizePt,
        bold: bold || fontWeight === "bold" || fontWeight >= 600,
        maxWidthInch,
        lineHeight,
        maxHeightInch
      });
    }

    const clean = String(text || "").trim();
    if (!clean) {
      return { width: 0, height: 0, lineCount: 0, lines: [], maxLineWidth: 0, singleLineHeight: 0, fits: true };
    }

    const isBold = bold || fontWeight === "bold" || fontWeight >= 600;
    const weightStr = isBold ? "bold" : "normal";
    // 1 pt = 96 / 72 px = 1.333 px
    const fontSizePx = fontSizePt * (96 / 72);
    this.ctx.font = `${weightStr} ${fontSizePx}px "${fontFamily}", Arial, sans-serif`;

    const maxWidthPx = maxWidthInch * 96;
    const rawParagraphs = clean.split("\n");
    const lines = [];

    for (const paragraph of rawParagraphs) {
      const words = paragraph.trim().split(/\s+/);
      if (words.length === 0 || (words.length === 1 && words[0] === "")) {
        lines.push("");
        continue;
      }

      let currentLine = words[0];
      for (let i = 1; i < words.length; i++) {
        const candidate = currentLine + " " + words[i];
        const candWidthPx = this.ctx.measureText(candidate).width;
        if (candWidthPx <= maxWidthPx) {
          currentLine = candidate;
        } else {
          lines.push(currentLine);
          currentLine = words[i];
        }
      }
      lines.push(currentLine);
    }

    let maxLineWidthPx = 0;
    for (const l of lines) {
      const wPx = this.ctx.measureText(l).width;
      if (wPx > maxLineWidthPx) maxLineWidthPx = wPx;
    }

    const maxLineWidthInch = maxLineWidthPx / 96;
    const singleLineHeightInches = ptToInch(fontSizePt * lineHeight);
    const totalHeightInches = Number((lines.length * singleLineHeightInches).toFixed(3));
    const finalWidth = Number(Math.min(maxWidthInch, maxLineWidthInch).toFixed(3));

    const fits = maxHeightInch !== null ? (totalHeightInches <= maxHeightInch && finalWidth <= maxWidthInch + 0.05) : true;

    return {
      width: finalWidth,
      height: totalHeightInches,
      lineCount: lines.length,
      lines,
      maxLineWidth: Number(maxLineWidthInch.toFixed(3)),
      singleLineHeight: Number(singleLineHeightInches.toFixed(3)),
      fits
    };
  }
}

const defaultHeuristicProvider = new HeuristicTextMeasurementProvider();
const defaultCanvasProvider = new CanvasTextMeasurementProvider();

/**
 * TextMeasurer facade supporting backward compatible .measure(text, style, maxWidth)
 * and new full specification .measureText(...)
 */
class TextMeasurer {
  constructor(options = {}) {
    this.defaultFontFace = options.defaultFontFace || "Segoe UI";
    this.lineHeightMultiplier = options.lineHeightMultiplier || 1.3;
    this.provider = options.provider || null;
  }

  _getProvider() {
    if (this.provider) return this.provider;
    const useReal = process.env.USE_REAL_TEXT_MEASUREMENT !== "false" && isCanvasAvailable();
    return useReal ? defaultCanvasProvider : defaultHeuristicProvider;
  }

  measureLineWidthPt(text, fontSize = 24, bold = false) {
    const provider = this._getProvider();
    if (provider instanceof CanvasTextMeasurementProvider && provider.ctx) {
      const fontSizePx = fontSize * (96 / 72);
      provider.ctx.font = `${bold ? "bold" : "normal"} ${fontSizePx}px "${this.defaultFontFace}", Arial`;
      const px = provider.ctx.measureText(text).width;
      return (px / 96) * 72;
    }
    let totalEm = 0;
    for (let i = 0; i < text.length; i++) {
      totalEm += getCharEmWidth(text[i]);
    }
    return totalEm * fontSize * (bold ? 1.06 : 1.0);
  }

  measureWidthInches(text, fontSize = 24, bold = false) {
    return ptToInch(this.measureLineWidthPt(text, fontSize, bold));
  }

  measure(text, style = {}, maxWidth = 9.0) {
    const fontSize = Number(style.fontSize) || 24;
    const bold = Boolean(style.bold);
    const lineSpacing = Number(style.lineSpacing) || this.lineHeightMultiplier;
    const fontFamily = style.fontFace || style.fontFamily || this.defaultFontFace;

    return this._getProvider().measure({
      text,
      fontFamily,
      fontSizePt: fontSize,
      bold,
      maxWidthInch: maxWidth,
      lineHeight: lineSpacing
    });
  }

  measureText(options = {}) {
    return this._getProvider().measure(options);
  }
}

const defaultTextMeasurer = new TextMeasurer();

module.exports = {
  TextMeasurementProvider,
  CanvasTextMeasurementProvider,
  HeuristicTextMeasurementProvider,
  TextMeasurer,
  textMeasurer: defaultTextMeasurer,
  isCanvasAvailable
};

