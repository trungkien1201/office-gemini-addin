"use strict";

const fs = require("fs");
const path = require("path");
const os = require("os");
const { TextbookIndexStatus } = require("./status");
const { validatePdf, extractPageText, destroyPdfDoc } = require("./textbookPdfExtractor");
const { shouldUseOcr, ocrPage, hasOcrProvider } = require("./textbookOcr");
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
   * Staged & Transactional: extracts all pages in-memory first, validates preliminary QA,
   * then atomically replaces database records.
   * Preserves old index if reindexing fails or is cancelled.
   */
  async indexTextbook(textbookId, options = {}) {
    if (!textbookId) {
      throw new Error("textbookId không được để trống.");
    }

    // 1. Kiểm tra khóa index (active lock)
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

    const wasPreviouslyIndexed = (tb.index_status === "indexed");

    // Kiểm tra trạng thái và assert transition
    const currentStatus = tb.index_status || "uploaded";
    TextbookIndexStatus.assertTransition(currentStatus, "indexing");

    activeIndexingLocks.add(textbookId);
    const startedAt = new Date().toISOString();

    const progressCallback = typeof options.progressCallback === "function"
      ? options.progressCallback
      : () => {};

    let pdfDoc = null;
    const tempImagesToCleanup = [];

    try {
      progressCallback(5, "Đang mở và xác thực tệp PDF SGK...");

      // Cập nhật trạng thái indexing trong DB
      this.db.updateTextbook(textbookId, {
        index_status: "indexing",
        index_started_at: startedAt,
        index_error: null
      });

      // 2. Validate PDF
      const pdfValidation = await validatePdf(tb.pdf_path);
      pdfDoc = pdfValidation.pdfDoc;
      const pageCount = pdfValidation.pageCount;
      progressCallback(10, `Đã xác thực PDF (${pageCount} trang). Đang trích xuất nội dung...`);

      const stagedPages = [];
      let textPagesCount = 0;
      let ocrPagesCount = 0;
      let emptyPagesCount = 0;
      let imagePagesCount = 0;
      const allWarnings = [];

      // 3. Duyệt và trích xuất từng trang vào Staging (chưa ghi DB)
      for (let pageNum = 1; pageNum <= pageCount; pageNum++) {
        // Section XV: Kiểm tra hủy tác vụ
        if (options.isCancelled && options.isCancelled()) {
          const cancelErr = new Error("Tác vụ index đã bị người dùng hủy.");
          cancelErr.code = "INDEX_CANCELLED";
          throw cancelErr;
        }

        const pageWarnings = [];

        // Section V: Per-page extraction failure resilience
        let pageTextRes;
        try {
          pageTextRes = await extractPageText(pdfDoc, pageNum);
        } catch (extractErr) {
          pageWarnings.push("PDF_TEXT_EXTRACTION_FAILED");
          pageTextRes = {
            pageNumber: pageNum,
            rawText: "",
            normalizedText: "",
            textLength: 0,
            hasText: false
          };
        }

        const nativeText = pageTextRes.normalizedText || "";
        let finalSearchableText = nativeText;
        let extractionMethod = nativeText.length > 0 ? "pdf-text" : "none";
        let ocrUsed = false;
        let imageRendered = false;
        let pageImagePath = "";

        // Section I: Heuristic kiểm tra xem trang có cần OCR không
        const needsOcr = shouldUseOcr(pageTextRes, options);
        const ocrAvailable = hasOcrProvider(options);

        if (needsOcr) {
          if (ocrAvailable) {
            // Render image cho OCR
            let targetImgPath = "";
            let isTemp = false;

            if (options.renderImages) {
              targetImgPath = this.storage.getTextbookPageImagePath(textbookId, pageNum);
            } else {
              targetImgPath = path.join(os.tmpdir(), `ocr_temp_${textbookId}_${pageNum}_${Date.now()}_${Math.random().toString(36).slice(2, 6)}.png`);
              isTemp = true;
              tempImagesToCleanup.push(targetImgPath);
            }

            const pageObj = await pdfDoc.getPage(pageNum);
            const rendered = await renderPageToImage(pageObj, targetImgPath);

            if (rendered) {
              if (options.renderImages) {
                pageImagePath = rendered.imagePath || String(rendered);
                imageRendered = true;
                imagePagesCount++;
              }

              // Chạy OCR
              const ocrRes = await ocrPage(targetImgPath, options);
              if (ocrRes && ocrRes.text && ocrRes.text.trim()) {
                finalSearchableText = ocrRes.text.trim();
                extractionMethod = "ocr";
                ocrUsed = true;
                ocrPagesCount++;
              } else {
                extractionMethod = nativeText.length > 0 ? "pdf-text" : "none";
                if (ocrRes && ocrRes.warnings) pageWarnings.push(...ocrRes.warnings);
              }
            } else {
              pageWarnings.push("PAGE_IMAGE_RENDER_FAILED");
            }
          } else {
            // OCR không khả dụng -> không bịa đặt text, báo cảnh báo
            pageWarnings.push("OCR_UNAVAILABLE");
            extractionMethod = nativeText.length > 0 ? "pdf-text" : "none";
          }
        } else if (options.renderImages) {
          // Trang đủ native text nhưng người dùng muốn render ảnh toàn bộ SGK
          const pageObj = await pdfDoc.getPage(pageNum);
          const targetImgPath = this.storage.getTextbookPageImagePath(textbookId, pageNum);
          const rendered = await renderPageToImage(pageObj, targetImgPath);
          if (rendered) {
            pageImagePath = rendered.imagePath || String(rendered);
            imageRendered = true;
            imagePagesCount++;
          }
        }

        if (finalSearchableText.length > 0) {
          textPagesCount++;
        } else {
          emptyPagesCount++;
          pageWarnings.push("EMPTY_PAGE");
        }

        if (pageWarnings.length > 0) {
          allWarnings.push(...pageWarnings.map(w => ({ pageNumber: pageNum, warning: w })));
        }

        const metadata = {
          extractionMethod,
          nativeTextLength: nativeText.length,
          searchableTextLength: finalSearchableText.length,
          ocrUsed,
          imageRendered,
          needsReview: (needsOcr && extractionMethod !== "ocr") || pageWarnings.includes("PDF_TEXT_EXTRACTION_FAILED"),
          warnings: pageWarnings
        };

        // Section VI, VII, VIII: Thu thập vào Staging
        stagedPages.push({
          pageNumber: pageNum,
          printedPageNumber: null, // explicit null when not yet resolved
          textContent: nativeText,
          searchableText: finalSearchableText,
          imagePath: pageImagePath,
          metadata
        });

        // Báo cáo tiến độ (15% -> 85%)
        const pct = Math.round(15 + (pageNum / pageCount) * 70);
        if (pageNum % 5 === 0 || pageNum === pageCount) {
          progressCallback(pct, `Đang xử lý trang ${pageNum}/${pageCount}...`);
        }
      }

      progressCallback(88, "Đang kiểm tra chất lượng sơ bộ (Preliminary QA)...");

      // 4. Section III & IV: Preliminary QA trên Staging
      const prelimQa = TextbookIndexQA.validateStagedPages(stagedPages, pageCount, options);
      if (!prelimQa.isValid) {
        const firstErr = prelimQa.fatalErrors[0];
        const fatalErr = new Error(`QA sơ bộ thất bại: ${firstErr.message}`);
        fatalErr.code = firstErr.code || "INDEX_QA_FAILED";
        fatalErr.fatalErrors = prelimQa.fatalErrors;
        throw fatalErr;
      }

      progressCallback(92, "Đang ghi nhận dữ liệu vào CSDL (Atomic Transaction)...");

      // 5. Section X: Thay thế dữ liệu nguyên tử trong SQLite transaction
      this.db.replaceTextbookPagesAtomic(textbookId, stagedPages);

      progressCallback(96, "Đang kiểm tra tính toàn vẹn CSDL (Final QA)...");

      // 6. Section XIX & XX: Kiểm tra QA sau khi chèn DB & FTS
      const qaResult = TextbookIndexQA.validate(textbookId, pageCount, this.db, options);
      if (!qaResult.isValid) {
        const firstError = qaResult.fatalErrors[0];
        const fatalErr = new Error(`QA index thất bại: ${firstError.message}`);
        fatalErr.code = firstError.code || "INDEX_QA_FAILED";
        fatalErr.fatalErrors = qaResult.fatalErrors;
        throw fatalErr;
      }

      const completedAt = new Date().toISOString();

      // 7. Cập nhật trạng thái thành 'indexed'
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
      const isCancelled = (err && err.code === "INDEX_CANCELLED");
      const errMsg = err.message || "Lỗi không xác định khi index SGK.";

      try {
        const errorDetail = (err && err.code) ? `[${err.code}] ${errMsg}` : errMsg;
        if (wasPreviouslyIndexed) {
          // Section XI & XV: Nếu là reindex thất bại hoặc bị hủy, bảo tồn trạng thái indexed và ghi lỗi reindex
          const statusErrorMsg = isCancelled ? "INDEX_CANCELLED" : `REINDEX_FAILED: ${errorDetail}`;
          this.db.updateTextbook(textbookId, {
            index_status: "indexed",
            index_error: statusErrorMsg,
            index_completed_at: completedAt
          });
        } else {
          // Nếu là index lần đầu:
          const finalStatus = isCancelled ? "uploaded" : "error";
          this.db.updateTextbook(textbookId, {
            index_status: finalStatus,
            index_error: isCancelled ? "INDEX_CANCELLED" : errorDetail,
            index_completed_at: completedAt
          });
        }
      } catch (_) {}

      throw err;
    } finally {
      activeIndexingLocks.delete(textbookId);

      // Section I: Dọn dẹp tệp ảnh temp OCR
      for (const tempPath of tempImagesToCleanup) {
        try {
          if (fs.existsSync(tempPath)) {
            fs.unlinkSync(tempPath);
          }
        } catch (_) {}
      }

      // Section XXIII: Giải phóng tài nguyên PDF
      await destroyPdfDoc(pdfDoc);
    }
  }
}

module.exports = {
  TextbookIndexer,
  INDEXER_VERSION,
  activeIndexingLocks
};
