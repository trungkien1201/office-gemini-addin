"use strict";

const fs = require("fs");

const DEFAULT_QA_THRESHOLDS = {
  minCharsPerUsablePage: 15,
  maxEmptyPageRatioForWarning: 0.50
};

class TextbookIndexQA {
  /**
   * Validates indexed textbook data in the database.
   * Returns { isValid, fatalErrors: [], warnings: [] }
   */
  static validate(textbookId, expectedPageCount, db, options = {}) {
    const fatalErrors = [];
    const warnings = [];
    const minChars = options.minCharsPerUsablePage !== undefined
      ? options.minCharsPerUsablePage
      : DEFAULT_QA_THRESHOLDS.minCharsPerUsablePage;

    if (!expectedPageCount || expectedPageCount <= 0) {
      fatalErrors.push({ code: "ZERO_PAGES", message: "Số lượng trang SGK phải lớn hơn 0." });
    }

    const pages = db.getTextbookPages(textbookId);

    // 1. Page count mismatch
    if (pages.length !== expectedPageCount) {
      fatalErrors.push({
        code: "DB_PAGE_COUNT_MISMATCH",
        message: `Số lượng trang trong CSDL (${pages.length}) không khớp với số trang PDF thực tế (${expectedPageCount}).`
      });
    }

    // 2. Sequential & Unique page numbers
    const seenPages = new Set();
    let isSequential = true;
    for (let i = 0; i < pages.length; i++) {
      const pNum = pages[i].page_number;
      if (seenPages.has(pNum)) {
        fatalErrors.push({
          code: "DUPLICATE_PAGE_NUMBER",
          message: `Trùng lặp số trang ${pNum} trong CSDL.`
        });
      }
      seenPages.add(pNum);
      if (pNum !== i + 1) {
        isSequential = false;
      }
    }
    if (!isSequential && pages.length > 0) {
      fatalErrors.push({
        code: "NON_SEQUENTIAL_PAGES",
        message: "Số trang trong CSDL không liên tục từ 1 đến N."
      });
    }

    // 3. Inspect individual page warnings & text coverage
    let emptyCount = 0;
    let usableCount = 0;
    let nonEmptySearchableCount = 0;

    for (const page of pages) {
      const text = (page.searchable_text || page.text_content || "").trim();
      let meta = {};
      try {
        if (page.metadata_json) meta = JSON.parse(page.metadata_json);
      } catch (_) {}

      if (!text || text.length === 0) {
        emptyCount++;
        warnings.push({ code: "EMPTY_PAGE", pageNumber: page.page_number, message: `Trang ${page.page_number} không có văn bản.` });
      } else {
        nonEmptySearchableCount++;
        if (text.length >= minChars) {
          usableCount++;
        } else {
          warnings.push({
            code: "LOW_TEXT_QUALITY",
            pageNumber: page.page_number,
            message: `Trang ${page.page_number} có ít hơn ${minChars} ký tự usable.`
          });
        }
      }

      // Section XX: Image QA
      if (meta.imageRendered && page.image_path) {
        if (!fs.existsSync(page.image_path)) {
          warnings.push({ code: "IMAGE_FILE_MISSING", pageNumber: page.page_number, message: `Tệp ảnh trang ${page.page_number} không tồn tại trên đĩa.` });
        }
      }

      if (meta.warnings && Array.isArray(meta.warnings)) {
        for (const w of meta.warnings) {
          warnings.push({ code: w, pageNumber: page.page_number });
        }
      }
    }

    // Section III: Usable text check: If no pages have usable text (length >= minChars), fatal error!
    if (pages.length > 0 && usableCount === 0) {
      fatalErrors.push({
        code: "NO_USABLE_TEXT",
        message: `Không trích xuất được văn bản usable từ SGK (không trang nào đạt tối thiểu ${minChars} ký tự).`
      });

      const hasOcrUnavailable = pages.some(p => {
        let meta = {};
        try { meta = typeof p.metadata_json === "string" ? JSON.parse(p.metadata_json) : (p.metadata_json || {}); } catch (_) {}
        return (meta.warnings || []).includes("OCR_UNAVAILABLE");
      });
      if (hasOcrUnavailable) {
        fatalErrors.push({
          code: "SCANNED_PDF_OCR_UNAVAILABLE",
          message: "SGK này là PDF scan/ảnh và cần OCR để đọc chữ, nhưng dịch vụ OCR hiện chưa khả dụng."
        });
      }
    } else if (pages.length > 0 && (emptyCount / pages.length) > (options.maxEmptyPageRatio || DEFAULT_QA_THRESHOLDS.maxEmptyPageRatioForWarning)) {
      // Section IV: Quality threshold warning
      warnings.push({
        code: "LOW_TEXT_COVERAGE",
        message: `Tỷ lệ trang không có văn bản cao (${emptyCount}/${pages.length} trang rỗng).`
      });
    }

    // Section XIX: FTS row count consistency check
    if (db && typeof db.countTextbookFtsRows === "function") {
      const ftsCount = db.countTextbookFtsRows(textbookId);
      if (ftsCount !== nonEmptySearchableCount) {
        fatalErrors.push({
          code: "FTS_PAGE_MISMATCH",
          message: `Số dòng FTS (${ftsCount}) không khớp với số trang có văn bản (${nonEmptySearchableCount}).`
        });
      }
    }

    return {
      isValid: fatalErrors.length === 0,
      fatalErrors,
      warnings
    };
  }

  /**
   * Preliminary QA validation for in-memory staged pages before atomic DB commit.
   */
  static validateStagedPages(stagedPages, expectedPageCount, options = {}) {
    const fatalErrors = [];
    const warnings = [];
    const minChars = options.minCharsPerUsablePage !== undefined
      ? options.minCharsPerUsablePage
      : DEFAULT_QA_THRESHOLDS.minCharsPerUsablePage;

    if (!expectedPageCount || expectedPageCount <= 0) {
      fatalErrors.push({ code: "ZERO_PAGES", message: "Số lượng trang SGK phải lớn hơn 0." });
    }

    if (stagedPages.length !== expectedPageCount) {
      fatalErrors.push({
        code: "DB_PAGE_COUNT_MISMATCH",
        message: `Số lượng trang trích xuất (${stagedPages.length}) không khớp với tổng số trang (${expectedPageCount}).`
      });
    }

    let emptyCount = 0;
    let usableCount = 0;
    for (const p of stagedPages) {
      const text = (p.searchableText || p.textContent || "").trim();
      if (!text || text.length === 0) {
        emptyCount++;
        warnings.push({ code: "EMPTY_PAGE", pageNumber: p.pageNumber });
      } else {
        if (text.length >= minChars) {
          usableCount++;
        } else {
          warnings.push({ code: "LOW_TEXT_QUALITY", pageNumber: p.pageNumber });
        }
      }
    }

    if (stagedPages.length > 0 && usableCount === 0) {
      fatalErrors.push({
        code: "NO_USABLE_TEXT",
        message: `Không trích xuất được văn bản usable từ SGK (không trang nào đạt tối thiểu ${minChars} ký tự).`
      });

      const hasOcrUnavailable = stagedPages.some(p => {
        const meta = p.metadata || {};
        return (meta.warnings || []).includes("OCR_UNAVAILABLE");
      });
      if (hasOcrUnavailable) {
        fatalErrors.push({
          code: "SCANNED_PDF_OCR_UNAVAILABLE",
          message: "SGK này là PDF scan/ảnh và cần OCR để đọc chữ, nhưng dịch vụ OCR hiện chưa khả dụng."
        });
      }
    }

    return {
      isValid: fatalErrors.length === 0,
      fatalErrors,
      warnings
    };
  }
}

module.exports = {
  TextbookIndexQA,
  DEFAULT_QA_THRESHOLDS
};
