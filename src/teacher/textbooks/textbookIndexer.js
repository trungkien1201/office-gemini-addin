"use strict";

const { TextbookIndexStatus } = require("./status");
const { validatePdf, extractPageText } = require("./textbookPdfExtractor");
const { shouldUseOcr, ocrPage } = require("./textbookOcr");
const { renderPageToImage } = require("./textbookPageRenderer");
const { TextbookIndexQA } = require("./textbookIndexQa");
const { getTeacherDatabase } = require("../db");
const { getTeacherStorage } = require("../storage");

// In-memory indexing locks: textbookId -> boolean
const activeIndexingLocks = new Set();

const INDEXER_VERSION = "1.0.0";

class TextbookIndexer {
  constructor(options = {}) {
    this.db = options.db || getTeacherDatabase();
    this.storage = options.storage || getTeacherStorage();
    this.batchSize = options.batchSize || 10;
  }

  isIndexing(textbookId) {
    return activeIndexingLocks.has(textbookId);
  }

  /**
   * Indexes a textbook from its uploaded PDF.
   * Idempotent: safely clears existing pages and FTS entries before rebuilding.
   */
  async indexTextbook(textbookId, options = {}) {
    if (!textbookId) {
      throw new Error("textbookId không được để trống.");
    }

    // 1. Kiểm tra khóa index (lock)
    if (activeIndexingLocks.has(textbookId)) {
      const err = new Error(`Sách giáo khoa '${textbookId}' đang trong quá trình index.`);
      err.code = "TEXTBOOK_ALREADY_INDEXING";
      throw err;
    }

    const tb = this.db.getTextbook(textbookId);
    if (!tb) {
      const err = new Error(`Không tìm thấy sách giáo khoa với mã '${textbookId}'.`);
      err.code = "TEXTBOOK_NOT_FOUND";
      throw err;
    }

    // Kiểm tra trạng thái và assert transition
    const currentStatus = tb.index_status || "uploaded";
    TextbookIndexStatus.assertTransition(currentStatus, "indexing");

    activeIndexingLocks.add(textbookId);
    const startedAt = new Date().toISOString();

    const progressCallback = typeof options.progressCallback === "function"
      ? options.progressCallback
      : () => {};

    try {
      progressCallback(5, "Đang mở và xác thực tệp PDF SGK...");

      // Cập nhật trạng thái indexing trong DB
      this.db.updateTextbook(textbookId, {
        index_status: "indexing",
        index_started_at: startedAt,
        index_error: null
      });

      // 2. Validate PDF
      const { pdfDoc, pageCount } = await validatePdf(tb.pdf_path);
      progressCallback(10, `Đã xác thực PDF (${pageCount} trang). Đang chuẩn bị cơ sở dữ liệu...`);

      // 3. Xóa dữ liệu index cũ (Idempotent reindex)
      this.db.clearTextbookPages(textbookId);

      let textPagesCount = 0;
      let ocrPagesCount = 0;
      let emptyPagesCount = 0;
      let imagePagesCount = 0;
      const allWarnings = [];

      // 4. Duyệt và xử lý từng trang
      for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
        // Kiểm tra hủy tác vụ nếu có signal
        if (options.isCancelled && options.isCancelled()) {
          throw new Error("Tác vụ index đã bị người dùng hủy.");
        }

        // Trích xuất native text
        const pageTextRes = await extractPageText(pdfDoc, pageNum);
        let finalSearchableText = pageTextRes.normalizedText;
        let extractionMethod = "pdf-text";
        let ocrUsed = false;
        let imageRendered = false;
        let pageImagePath = "";
        const pageWarnings = [];

        // Kiểm tra heuristic có cần OCR không
        const needsOcr = shouldUseOcr(pageTextRes, options);
        if (needsOcr) {
          // Render page image nếu cần OCR hoặc nếu options yêu cầu
          if (options.renderImages) {
            const pageObj = await pdfDoc.getPage(pageNum);
            const imgTarget = this.storage.getTextbookPageImagePath(textbookId, pageNum);
            const rendered = await renderPageToImage(pageObj, imgTarget);
            if (rendered) {
              pageImagePath = rendered;
              imageRendered = true;
              imagePagesCount++;
            } else {
              pageWarnings.push("PAGE_IMAGE_RENDER_FAILED");
            }
          }

          // Chạy OCR fallback
          const ocrRes = await ocrPage(pageImagePath, options);
          if (ocrRes && ocrRes.text && ocrRes.text.trim()) {
            finalSearchableText = ocrRes.text.trim();
            extractionMethod = "ocr";
            ocrUsed = true;
            ocrPagesCount++;
          } else {
            extractionMethod = pageTextRes.hasText ? "pdf-text" : "none";
            if (ocrRes && ocrRes.warnings) pageWarnings.push(...ocrRes.warnings);
          }
        }

        if (finalSearchableText.length > 0 && extractionMethod === "pdf-text") {
          textPagesCount++;
        } else if (!finalSearchableText || finalSearchableText.length === 0) {
          emptyPagesCount++;
          pageWarnings.push("EMPTY_PAGE");
        }

        if (pageWarnings.length > 0) {
          allWarnings.push(...pageWarnings.map(w => ({ pageNumber: pageNum, warning: w })));
        }

        const metadata = {
          extractionMethod,
          rawTextLength: (pageTextRes.rawText || "").length,
          searchableTextLength: finalSearchableText.length,
          ocrUsed,
          imageRendered,
          needsReview: needsOcr && extractionMethod === "none",
          warnings: pageWarnings
        };

        // Lưu vào DB và FTS5
        this.db.addTextbookPage({
          textbookId,
          pageNumber: pageNum,
          printedPageNumber: pageNum,
          rawText: finalSearchableText,
          imagePath: pageImagePath,
          metadata
        });

        // Báo cáo tiến độ (15% -> 85%)
        const pct = Math.round(15 + (pageNum / pageCount) * 70);
        if (pageNum % 5 === 0 || pageNum === pageCount) {
          progressCallback(pct, `Đang xử lý trang ${pageNum}/${pageCount}...`);
        }
      }

      progressCallback(90, "Đang kiểm tra chất lượng index (QA)...");

      // 5. Chạy QA
      const qaResult = TextbookIndexQA.validate(textbookId, pageCount, this.db);
      if (!qaResult.isValid) {
        const firstError = qaResult.fatalErrors[0];
        const fatalErr = new Error(`QA index thất bại: ${firstError.message}`);
        fatalErr.code = firstError.code || "INDEX_QA_FAILED";
        throw fatalErr;
      }

      progressCallback(98, "Đang hoàn tất trạng thái index...");
      const completedAt = new Date().toISOString();

      // 6. Cập nhật trạng thái thành 'indexed'
      this.db.updateTextbook(textbookId, {
        page_count: pageCount,
        index_status: "indexed",
        index_completed_at: completedAt,
        indexer_version: INDEXER_VERSION,
        index_error: null
      });

      progressCallback(100, `Hoàn thành index ${pageCount} trang SGK.`);

      return {
        textbookId,
        status: "indexed",
        pageCount,
        textPages: textPagesCount,
        ocrPages: ocrPagesCount,
        emptyPages: emptyPagesCount,
        imagePages: imagePagesCount,
        warnings: allWarnings,
        startedAt,
        completedAt,
        indexerVersion: INDEXER_VERSION
      };
    } catch (err) {
      const completedAt = new Date().toISOString();
      const errMsg = err.message || "Lỗi không xác định khi index SGK.";
      try {
        this.db.updateTextbook(textbookId, {
          index_status: "error",
          index_error: errMsg,
          index_completed_at: completedAt
        });
      } catch (_) {}
      throw err;
    } finally {
      activeIndexingLocks.delete(textbookId);
    }
  }
}

module.exports = {
  TextbookIndexer,
  INDEXER_VERSION,
  activeIndexingLocks
};
