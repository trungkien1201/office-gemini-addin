"use strict";

const fs = require("fs");
const path = require("path");

/**
 * Renders a PDF page to a PNG file using @napi-rs/canvas and pdfjs-dist.
 * Saves to imagePath and returns the file path.
 * If rendering fails, catches and returns null gracefully.
 */
async function renderPageToImage(pageOrDoc, targetPathOrPageNum, maybePathOrOptions, maybeOptions) {
  try {
    const { createCanvas } = require("@napi-rs/canvas");
    let page;
    let imagePath;
    let options = {};

    if (pageOrDoc && typeof pageOrDoc.getPage === "function" && typeof targetPathOrPageNum === "number") {
      page = await pageOrDoc.getPage(targetPathOrPageNum);
      imagePath = maybePathOrOptions;
      options = maybeOptions || {};
    } else {
      page = pageOrDoc;
      imagePath = targetPathOrPageNum;
      options = maybePathOrOptions || {};
    }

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
    return {
      success: true,
      imagePath,
      width: canvas.width,
      height: canvas.height,
      toString() {
        return imagePath;
      }
    };
  } catch (err) {
    console.warn(`[PageRenderer] Lỗi render trang ra ảnh: ${err.message}`);
    return null;
  }
}

module.exports = {
  renderPageToImage
};
