"use strict";

const fs = require("fs");
const path = require("path");
const { getTeacherStorage } = require("./storage");
const { getTeacherDatabase } = require("./db");

const MAX_PDF_BYTES = 200 * 1024 * 1024; // 200 MB
const MAX_IMAGE_BYTES = 20 * 1024 * 1024; // 20 MB
const MAX_PAGES_HARD_LIMIT = 1000;
const MAX_SELECTED_PAGES = 50;

async function getPdfJs() {
  return await import("pdfjs-dist/legacy/build/pdf.mjs");
}

async function processSourceFile(projectId, originalFilename, buffer, fileType) {
  const storage = getTeacherStorage();
  const db = getTeacherDatabase();

  const ext = path.extname(originalFilename).toLowerCase();
  const isPdf = ext === ".pdf" || fileType === "application/pdf";
  const isImage = [".jpg", ".jpeg", ".png", ".webp"].includes(ext) || (fileType && fileType.startsWith("image/"));

  if (!isPdf && !isImage) {
    throw new Error("Chỉ hỗ trợ tệp PDF, JPG, PNG hoặc WebP.");
  }

  if (isPdf && buffer.length > MAX_PDF_BYTES) {
    throw new Error("Tệp PDF vượt quá dung lượng tối đa cho phép (200 MB).");
  }

  if (isImage && buffer.length > MAX_IMAGE_BYTES) {
    throw new Error("Tệp ảnh vượt quá dung lượng tối đa cho phép (20 MB).");
  }

  // Save original file to storage
  const savedFilename = `${Date.now()}_${originalFilename.replace(/[^a-zA-Z0-9._-]/g, "_")}`;
  const targetPath = storage.getSourcePath(projectId, savedFilename);
  fs.writeFileSync(targetPath, buffer);

  if (isImage) {
    const sourceId = db.addSource(projectId, originalFilename, "image", buffer.length, 1, targetPath);
    // For single image, store as 1 page
    const pageImagePath = storage.getPageImagePath(projectId, 1);
    fs.writeFileSync(pageImagePath, buffer);

    db.addSourcePage(
      sourceId, projectId, 1, "Trang 1",
      "[Ảnh tài liệu SGK do giáo viên tải lên]",
      pageImagePath, "image_uploaded", 0, 1
    );

    return {
      sourceId,
      filename: originalFilename,
      totalPages: 1,
      pages: db.getSourcePages(projectId)
    };
  }

  // PDF processing
  const pdfjs = await getPdfJs();
  let pdfDoc;
  try {
    const loadingTask = pdfjs.getDocument({
      data: new Uint8Array(buffer),
      useSystemFonts: true
    });
    pdfDoc = await loadingTask.promise;
  } catch (err) {
    throw new Error("Tệp PDF bị hỏng hoặc có mật khẩu bảo vệ không thể mở.");
  }

  const numPages = pdfDoc.numPages;
  if (numPages > MAX_PAGES_HARD_LIMIT) {
    throw new Error(`Tệp PDF có ${numPages} trang, vượt quá giới hạn tối đa ${MAX_PAGES_HARD_LIMIT} trang.`);
  }

  const sourceId = db.addSource(projectId, originalFilename, "pdf", buffer.length, numPages, targetPath);

  for (let pageNum = 1; pageNum <= numPages; pageNum++) {
    try {
      const page = await pdfDoc.getPage(pageNum);
      const textContent = await page.getTextContent();
      const rawText = textContent.items.map(it => it.str).join(" ").replace(/\s+/g, " ").trim();

      const isTextEmpty = !rawText || rawText.length < 25;
      const ocrStatus = isTextEmpty ? "needs_ocr" : "extracted";
      const needsReview = isTextEmpty ? 1 : 0;
      // Select first 50 pages by default
      const isSelected = pageNum <= MAX_SELECTED_PAGES ? 1 : 0;

      db.addSourcePage(
        sourceId, projectId, pageNum, `Trang ${pageNum}`,
        rawText, "", ocrStatus, needsReview, isSelected
      );
    } catch (pageErr) {
      db.addSourcePage(
        sourceId, projectId, pageNum, `Trang ${pageNum}`,
        `[Lỗi đọc trang: ${pageErr.message}]`, "", "error", 1, 0
      );
    }
  }

  return {
    sourceId,
    filename: originalFilename,
    totalPages: numPages,
    pages: db.getSourcePages(projectId)
  };
}

module.exports = {
  processSourceFile,
  MAX_PDF_BYTES,
  MAX_IMAGE_BYTES,
  MAX_PAGES_HARD_LIMIT,
  MAX_SELECTED_PAGES
};
