"use strict";

const { detectLessonCandidates } = require("./lessonCandidateDetector");
const { validateLessonCatalog } = require("./lessonCatalogQa");

/**
 * Builds or rebuilds lesson catalog for an indexed textbook.
 * Preserves confirmed lessons while updating drafts.
 */
function buildLessonCatalog(db, textbookId, options = {}) {
  const textbook = db.getTextbook(textbookId);
  if (!textbook) {
    const err = new Error(`Không tìm thấy SGK với ID ${textbookId}.`);
    err.code = "TEXTBOOK_NOT_FOUND";
    throw err;
  }

  if (textbook.index_status !== "indexed") {
    const err = new Error(`SGK '${textbook.title}' chưa hoàn tất lập chỉ mục (trạng thái hiện tại: ${textbook.index_status}).`);
    err.code = "TEXTBOOK_NOT_INDEXED";
    throw err;
  }

  const pages = db.getTextbookPages(textbookId);
  if (!pages || pages.length === 0) {
    const err = new Error(`Không có dữ liệu trang cho SGK '${textbook.title}'.`);
    err.code = "NO_PAGES_FOUND";
    throw err;
  }

  const pageCount = textbook.page_count || pages.length;
  const indexRevision = textbook.index_revision || 0;

  const candidates = detectLessonCandidates(pages, pageCount);
  const qa = validateLessonCatalog(candidates, pageCount);

  if (!qa.isValid && !options.allowEmpty) {
    const firstErr = (qa.fatalErrors && qa.fatalErrors[0]) || { message: "Catalog QA thất bại" };
    const err = new Error(`Xác thực catalog thất bại: ${firstErr.message}`);
    err.code = firstErr.code || "CATALOG_QA_FAILED";
    err.details = qa.fatalErrors;
    throw err;
  }

  // Preserve confirmed lessons
  const existingLessons = db.getCatalogLessons(textbookId);
  const confirmedLessons = existingLessons.filter(l => l.status === "confirmed");
  const currentConfirmedLessons = confirmedLessons.filter(c => {
    const rev = c.textbook_index_revision !== undefined ? Number(c.textbook_index_revision) : 0;
    return rev === indexRevision;
  });

  const rawDb = db.db;
  const inTransaction = Boolean(rawDb && typeof rawDb.exec === "function");

  if (inTransaction) {
    rawDb.exec("BEGIN IMMEDIATE;");
  }

  try {
    // Remove existing drafts
    db.deleteDraftCatalogLessons(textbookId);

    // Insert new candidates if not already covered by CURRENT revision confirmed lessons
    for (const cand of candidates) {
      const alreadyConfirmed = currentConfirmedLessons.some(c => 
        cand.lessonNumber != null && c.lesson_number != null
          ? c.lesson_number === cand.lessonNumber
          : c.normalized_title === cand.normalizedTitle
      );

      if (!alreadyConfirmed) {
        db.addCatalogLesson({
          textbookId,
          textbookIndexRevision: indexRevision,
          lessonNumber: cand.lessonNumber,
          title: cand.title,
          normalizedTitle: cand.normalizedTitle,
          periodLabel: null,
          unitTitle: cand.unitTitle,
          startPage: cand.startPage,
          endPage: cand.endPage,
          confidence: cand.confidence,
          detectionMethod: cand.detectionMethod,
          status: "draft",
          evidence: cand.evidence,
          metadata: {
            pageSpan: (cand.endPage - cand.startPage + 1),
            corroboratedByToc: Boolean(cand.corroboratedByToc)
          }
        });
      }
    }

    if (inTransaction) {
      rawDb.exec("COMMIT;");
    }
  } catch (err) {
    if (inTransaction) {
      try { rawDb.exec("ROLLBACK;"); } catch (_) {}
    }
    throw err;
  }

  const finalLessons = db.getCatalogLessons(textbookId);
  const currentUsableLessons = finalLessons.filter(l => Number(l.textbook_index_revision || 0) === indexRevision && l.status !== "rejected");
  const finalCatalogQa = validateLessonCatalog(currentUsableLessons, pageCount);

  return {
    success: true,
    catalogUsable: Boolean(finalCatalogQa && finalCatalogQa.isValid),
    textbookId,
    revision: indexRevision,
    totalLessons: finalLessons.length,
    qa: finalCatalogQa,
    detectionQa: qa,
    finalCatalogQa,
    lessons: finalLessons
  };
}

module.exports = {
  buildLessonCatalog
};
