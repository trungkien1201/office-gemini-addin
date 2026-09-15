"use strict";

class TextbookIndexQA {
  /**
   * Validates indexed textbook data in the database.
   * Returns { isValid, fatalErrors: [], warnings: [] }
   */
  static validate(textbookId, expectedPageCount, db) {
    const fatalErrors = [];
    const warnings = [];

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

    // 3. Inspect individual page warnings
    let emptyCount = 0;
    for (const page of pages) {
      const text = (page.searchable_text || page.text_content || "").trim();
      let meta = {};
      try {
        if (page.metadata_json) meta = JSON.parse(page.metadata_json);
      } catch (_) {}

      if (!text || text.length === 0) {
        emptyCount++;
        warnings.push({ code: "EMPTY_PAGE", pageNumber: page.page_number, message: `Trang ${page.page_number} không có văn bản.` });
      } else if (text.length < 25) {
        warnings.push({ code: "LOW_TEXT_QUALITY", pageNumber: page.page_number, message: `Trang ${page.page_number} có ít hơn 25 ký tự.` });
      }

      if (meta.warnings && Array.isArray(meta.warnings)) {
        for (const w of meta.warnings) {
          warnings.push({ code: w, pageNumber: page.page_number });
        }
      }
    }

    if (pages.length > 0 && emptyCount === pages.length) {
      warnings.push({ code: "ALL_PAGES_EMPTY", message: "Toàn bộ các trang của SGK không có văn bản." });
    }

    return {
      isValid: fatalErrors.length === 0,
      fatalErrors,
      warnings
    };
  }
}

module.exports = {
  TextbookIndexQA
};
