"use strict";

const fs = require("fs");
const { validateFileSignature, normalizeTextbookPageText } = require("../utils");

async function getPdfJs() {
  return await import("pdfjs-dist/legacy/build/pdf.mjs");
}

/**
 * Validates a PDF file on disk before indexing.
 * Throws specific, structured error codes:
 * - TEXTBOOK_FILE_NOT_FOUND
 * - PDF_CORRUPT
 * - PDF_PASSWORD_PROTECTED
 * - PDF_NO_PAGES
 */
async function validatePdf(pdfPath) {
  if (!pdfPath || !fs.existsSync(pdfPath)) {
    const err = new Error(`Tệp PDF không tồn tại: ${pdfPath}`);
    err.code = "TEXTBOOK_FILE_NOT_FOUND";
    throw err;
  }

  const stat = fs.statSync(pdfPath);
  if (stat.size < 4) {
    const err = new Error("Tệp PDF có dung lượng không hợp lệ hoặc bị rỗng.");
    err.code = "PDF_CORRUPT";
    throw err;
  }

  const headerBuffer = Buffer.alloc(Math.min(1024, stat.size));
  const fd = fs.openSync(pdfPath, "r");
  fs.readSync(fd, headerBuffer, 0, headerBuffer.length, 0);
  fs.closeSync(fd);

  if (!validateFileSignature(headerBuffer, "pdf")) {
    const err = new Error("Tệp không có chữ ký PDF hợp lệ (%PDF).");
    err.code = "PDF_CORRUPT";
    throw err;
  }

  const pdfjs = await getPdfJs();
  const fileBytes = fs.readFileSync(pdfPath);
  let pdfDoc;
  try {
    const loadingTask = pdfjs.getDocument({
      data: new Uint8Array(fileBytes.buffer, fileBytes.byteOffset, fileBytes.byteLength),
      useSystemFonts: true
    });
    pdfDoc = await loadingTask.promise;
  } catch (err) {
    if (err && err.name === "PasswordException") {
      const pErr = new Error("Tệp PDF có mật khẩu bảo vệ, không thể giải mã.");
      pErr.code = "PDF_PASSWORD_PROTECTED";
      throw pErr;
    }
    const cErr = new Error(`Tệp PDF bị hỏng hoặc lỗi định dạng: ${err.message}`);
    cErr.code = "PDF_CORRUPT";
    throw cErr;
  }

  const pageCount = pdfDoc.numPages;
  if (!pageCount || pageCount <= 0) {
    const npErr = new Error("Tệp PDF không có trang nào.");
    npErr.code = "PDF_NO_PAGES";
    throw npErr;
  }

  return { pdfDoc, pageCount };
}

/**
 * Extracts native text from a specific PDF page.
 * Preserves line structure (item.hasEOL) and page boundary, and applies safe normalization.
 */
async function extractPageText(pdfDoc, pageNumber) {
  try {
    const page = await pdfDoc.getPage(pageNumber);
    const textContent = await page.getTextContent();
    const rawItems = textContent.items || [];

    let rawText = "";
    for (let i = 0; i < rawItems.length; i++) {
      const it = rawItems[i];
      if (typeof it.str === "string") {
        rawText += it.str;
        if (it.hasEOL) {
          rawText += "\n";
        } else if (i < rawItems.length - 1) {
          rawText += " ";
        }
      }
    }

    const normalizedText = normalizeTextbookPageText(rawText);

    return {
      pageNumber,
      rawText,
      normalizedText,
      textLength: normalizedText.length,
      hasText: normalizedText.length > 0
    };
  } catch (err) {
    const extractErr = new Error(`Lỗi trích xuất văn bản trang ${pageNumber}: ${err.message}`);
    extractErr.code = "PDF_TEXT_EXTRACTION_FAILED";
    throw extractErr;
  }
}

/**
 * Safely destroys PDF document resources to prevent memory leaks.
 */
async function destroyPdfDoc(pdfDoc) {
  if (pdfDoc && typeof pdfDoc.destroy === "function") {
    try {
      await pdfDoc.destroy();
    } catch (_) {}
  }
}

module.exports = {
  validatePdf,
  extractPageText,
  destroyPdfDoc
};
