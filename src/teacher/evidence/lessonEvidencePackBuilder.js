"use strict";

const {
  LessonEvidencePackV1Schema,
  computeCorpusHash
} = require("./evidenceSchema");
const {
  extractStructuredText
} = require("../understanding/pageUnderstandingService");
const {
  createFallbackPageUnderstanding
} = require("../understanding/pageUnderstandingSchema");

/**
 * Builds a validated LessonEvidencePackV1 from textbook pages and understandings.
 * Guarantees 100% backward compatibility: if textbook_page_understandings records
 * are not found, synthesizes a structured pack from existing textbook_pages text.
 * Refuses stale understandings from older textbook index revisions.
 * 
 * @param {object} db - TeacherDatabase instance.
 * @param {object} lessonInfo - Information about the lesson and page range.
 * @returns {object} Validated LessonEvidencePackV1 object.
 */
function buildLessonEvidencePack(db, lessonInfo = {}) {
  if (!db) {
    throw new Error("TeacherDatabase instance is required to build LessonEvidencePack.");
  }

  const textbookId = lessonInfo.textbookId || (lessonInfo.textbook && lessonInfo.textbook.id);
  if (!textbookId) {
    const error = new Error("textbookId là bắt buộc để xây dựng LessonEvidencePack.");
    error.code = "EVIDENCE_TEXTBOOK_ID_MISSING";
    throw error;
  }

  const catalogLessonId = lessonInfo.catalogLessonId || (lessonInfo.catalogLesson && lessonInfo.catalogLesson.id);
  if (!catalogLessonId) {
    const error = new Error("catalogLessonId là bắt buộc để xây dựng LessonEvidencePack.");
    error.code = "EVIDENCE_CATALOG_LESSON_ID_MISSING";
    throw error;
  }

  const subject = lessonInfo.canonicalSubject || lessonInfo.subject;
  if (!subject || !String(subject).trim()) {
    const error = new Error("Môn học (subject) là bắt buộc để xây dựng LessonEvidencePack.");
    error.code = "EVIDENCE_SUBJECT_MISSING";
    throw error;
  }

  const title = lessonInfo.title || (lessonInfo.catalogLesson && lessonInfo.catalogLesson.title);
  if (!title || !String(title).trim()) {
    const error = new Error("Tên bài học (title) là bắt buộc để xây dựng LessonEvidencePack.");
    error.code = "EVIDENCE_TITLE_MISSING";
    throw error;
  }

  let tb = null;
  if (typeof db.getTextbook === "function") {
    tb = db.getTextbook(textbookId);
  }

  const rawGrade = lessonInfo.grade !== undefined ? lessonInfo.grade : (tb ? tb.grade : undefined);
  const grade = Number(rawGrade);
  if (!Number.isInteger(grade) || grade < 1 || grade > 12) {
    const error = new Error(`Khối lớp không hợp lệ hoặc bị thiếu (${rawGrade}). Không thể tự ý gán lớp 1 cho bài học.`);
    error.code = "EVIDENCE_GRADE_MISSING";
    throw error;
  }

  const bookSeriesId = lessonInfo.bookSeriesId || (tb && tb.book_series_id) || "";
  const lessonPart = lessonInfo.lessonPart || null;

  const startPage = Number(lessonInfo.startPage || 1);
  const endPage = Number(lessonInfo.endPage || startPage);

  if (endPage < startPage) {
    throw new Error(`Khoảng trang không hợp lệ: startPage=${startPage} > endPage=${endPage}`);
  }

  const currentRevision = (tb && typeof tb.index_revision === "number") ? tb.index_revision : 0;

  // 1. Fetch understandings from DB (only current revision)
  let storedUnderstandings = [];
  if (typeof db.getPageUnderstandings === "function") {
    storedUnderstandings = db.getPageUnderstandings(textbookId, startPage, endPage, {
      revision: currentRevision
    });
  }

  const understandingByPage = new Map();
  const packWarnings = [];
  const stalePages = new Set();

  for (const row of storedUnderstandings) {
    const pNum = Number(row.page_number);
    const rowRev = Number(row.textbook_index_revision || 0);

    // Refuse stale understandings from older index revisions
    if (row.isStale || (currentRevision > 0 && rowRev !== currentRevision)) {
      stalePages.add(pNum);
      packWarnings.push(`UNDERSTANDING_STALE_PAGE_${pNum}`);
      continue;
    }

    understandingByPage.set(pNum, row.understanding || row);
  }

  // 2. Fetch raw textbook pages for fallback/synthesis
  let rawPages = [];
  if (typeof db.getTextbookPages === "function") {
    rawPages = db.getTextbookPages(textbookId, startPage, endPage);
  }
  const rawPageByNumber = new Map();
  for (const p of rawPages) {
    const pNum = Number(p.page_number !== undefined ? p.page_number : p.pageNumber);
    rawPageByNumber.set(pNum, p);
  }

  const pages = [];
  const verifiedExercises = [];
  const verifiedReadings = [];
  const verifiedVisuals = [];

  const allowLegacyTextGrounding = Boolean(lessonInfo.allowLegacyTextGrounding);
  const uSt = tb ? (tb.understanding_status || "pending") : "pending";

  for (let pNum = startPage; pNum <= endPage; pNum++) {
    let understanding = understandingByPage.get(pNum);
    const rawP = rawPageByNumber.get(pNum);
    const printedPage = rawP ? (rawP.printed_page_number !== undefined ? rawP.printed_page_number : rawP.printedPageNumber) : null;
    const pageText = rawP ? (rawP.searchable_text || rawP.text_content || rawP.raw_text || "") : "";
    const pageWarnings = [];

    if (!understanding || !understanding.contentBlocks) {
      // Requirement 6, 7, 8: Never silently fall back to text when understanding is required
      if (lessonInfo.requireUnderstandingReady && !allowLegacyTextGrounding) {
        if (stalePages.has(pNum) || packWarnings.includes(`UNDERSTANDING_STALE_PAGE_${pNum}`)) {
          const error = new Error(`Trang ${pNum} có dữ liệu hiểu SGK từ phiên bản cũ (stale rev). Cần phân tích lại SGK.`);
          error.code = "UNDERSTANDING_STALE";
          throw error;
        }
        const error = new Error(`Thiếu dữ liệu bóc tách hiểu SGK cho trang ${pNum} ở phiên bản ${currentRevision}. Không thể tạo gói ngữ liệu.`);
        error.code = "EVIDENCE_UNDERSTANDING_MISSING";
        throw error;
      }

      if (pageText.trim().length > 0) {
        understanding = extractStructuredText(pageText, pNum, {
          printedPageNumber: printedPage,
          textbookId,
          textbookIndexRevision: currentRevision,
          extractionMethod: (rawP && rawP.extraction_method) || "native"
        });
      } else {
        understanding = createFallbackPageUnderstanding(pNum, {
          printedPageNumber: printedPage,
          textbookId,
          textbookIndexRevision: currentRevision,
          text: ""
        });
      }
    }

    if (Array.isArray(understanding.warnings)) {
      for (const w of understanding.warnings) {
        if (!pageWarnings.includes(w)) pageWarnings.push(w);
        if (!packWarnings.includes(w)) packWarnings.push(w);
      }
    }

    // Collect page summary
    const headingsList = Array.isArray(understanding.headings)
      ? understanding.headings.map(h => typeof h === "string" ? h : h.text).filter(Boolean)
      : [];

    const blocksList = Array.isArray(understanding.contentBlocks) ? understanding.contentBlocks : [];
    const textSnippet = blocksList.map(b => b.text).join(" ").slice(0, 300);

    pages.push({
      pageNumber: pNum,
      printedPageNumber: printedPage,
      understandingVersion: understanding.schemaVersion || "v1",
      headings: headingsList,
      textSummary: textSnippet,
      warnings: pageWarnings
    });

    // Collate exercises
    if (Array.isArray(understanding.exercises)) {
      for (const ex of understanding.exercises) {
        if (!ex) continue;
        verifiedExercises.push({
          id: ex.id || `ex_p${pNum}_${verifiedExercises.length + 1}`,
          pageNumber: pNum,
          label: ex.label || "Bài tập",
          prompt: ex.prompt || "",
          subQuestions: Array.isArray(ex.subQuestions) ? ex.subQuestions : [],
          hasVisual: Boolean(ex.visualDependency),
          visualRefs: Array.isArray(ex.visualRefs) ? ex.visualRefs : []
        });
      }
    }

    // Collate readings / content blocks
    if (Array.isArray(understanding.contentBlocks)) {
      for (const blk of understanding.contentBlocks) {
        if (!blk || !blk.text) continue;
        verifiedReadings.push({
          id: blk.id || `read_p${pNum}_${verifiedReadings.length + 1}`,
          pageNumber: pNum,
          type: blk.type || "paragraph",
          text: blk.text
        });
      }
    }
    if (pageText && pageText.trim().length > 0) {
      const alreadyHasExactText = verifiedReadings.some(r => r.pageNumber === pNum && r.text.includes(pageText.trim()));
      if (!alreadyHasExactText) {
        verifiedReadings.push({
          id: `ocr_p${pNum}`,
          pageNumber: pNum,
          type: "paragraph",
          text: pageText.trim()
        });
      }
    }

    // Collate visuals
    if (Array.isArray(understanding.visualElements)) {
      for (const vis of understanding.visualElements) {
        if (!vis || !vis.description) continue;
        verifiedVisuals.push({
          id: vis.id || `vis_p${pNum}_${verifiedVisuals.length + 1}`,
          pageNumber: pNum,
          type: vis.type || "illustration",
          description: vis.description,
          pedagogicalRole: vis.pedagogicalRole || "supporting_context",
          labels: Array.isArray(vis.labels) ? vis.labels : [],
          bbox: vis.bbox || undefined,
          confidence: vis.confidence !== undefined ? vis.confidence : undefined
        });
      }
    }
  }

  // Check if any visual exercises are missing visual elements or if vision failed
  const visualIds = new Set(verifiedVisuals.map(v => v.id));
  const hasIncompleteVisualExercise = verifiedExercises.some(ex => {
    if (!ex.hasVisual) return false;
    if (!ex.visualRefs || ex.visualRefs.length === 0) return true;
    return ex.visualRefs.some(refId => !visualIds.has(refId));
  });

  const hasVisionFailureWarning = packWarnings.some(w =>
    ["VISION_IMAGE_UNAVAILABLE", "VISION_CALL_FAILED", "VISION_OUTPUT_INVALID", "VISUAL_REF_NOT_FOUND"].includes(w)
  );

  if (hasIncompleteVisualExercise || hasVisionFailureWarning) {
    if (!packWarnings.includes("EVIDENCE_VISUAL_INCOMPLETE")) {
      packWarnings.push("EVIDENCE_VISUAL_INCOMPLETE");
    }
  }

  const rawPack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: String(textbookId),
      catalogLessonId: String(catalogLessonId),
      subject,
      grade,
      bookSeriesId,
      title,
      lessonPart
    },
    pageRange: {
      startPage,
      endPage
    },
    pages,
    verifiedExercises,
    verifiedReadings,
    verifiedVisuals,
    warnings: packWarnings,
    corpusHash: "pending"
  };

  rawPack.corpusHash = computeCorpusHash(rawPack);

  return LessonEvidencePackV1Schema.parse(rawPack);
}

module.exports = {
  buildLessonEvidencePack
};
