"use strict";

const fs = require("fs");
const path = require("path");

/**
 * Renders a PDF page to a PNG file using @napi-rs/canvas and pdfjs-dist.
 * Saves to imagePath and returns the file path.
 * If rendering fails, catches and returns null gracefully.
 */
async function renderPageToImage(page, imagePath, options = {}) {
  try {
    const { createCanvas } = require("@napi-rs/canvas");
    const scale = options.scale || 1.5;
    const viewport = page.getViewport({ scale });
    const canvas = createCanvas(Math.floor(viewport.width), Math.floor(viewport.height));
    const canvasContext = canvas.getContext("2d");

    await page.render({
      canvasContext,
      viewport
    }).promise;

    const buffer = canvas.toBuffer("image/png");
    fs.mkdirSync(path.dirname(imagePath), { recursive: true });
    fs.writeFileSync(imagePath, buffer);
    return imagePath;
  } catch (err) {
    console.warn(`[PageRenderer] Lỗi render trang ra ảnh: ${err.message}`);
    return null;
  }
}

module.exports = {
  renderPageToImage
};
