"use strict";

const {
  LessonEvidencePackV1Schema,
  computeCorpusHash
} = require("./evidenceSchema");
const {
  extractStructuredText,
  createFallbackPageUnderstanding
} = require("../understanding/pageUnderstandingService");

/**
 * Builds a validated LessonEvidencePackV1 from textbook pages and understandings.
 * Guarantees 100% backward compatibility: if textbook_page_understandings records
 * are not found, synthesizes a structured pack from existing textbook_pages text.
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
  const catalogLessonId = lessonInfo.catalogLessonId || (lessonInfo.catalogLesson && lessonInfo.catalogLesson.id) || "catalog_unassigned";
  const subject = lessonInfo.canonicalSubject || lessonInfo.subject || "Chưa xác định";

  let tb = null;
  if (textbookId && typeof db.getTextbook === "function") {
    tb = db.getTextbook(textbookId);
  }

  let grade = Number(lessonInfo.grade);
  if (!Number.isInteger(grade) || grade < 1 || grade > 12) {
    grade = (tb && tb.grade) ? Number(tb.grade) : 1;
  }

  const bookSeriesId = lessonInfo.bookSeriesId || (tb && tb.book_series_id) || "";
  const title = lessonInfo.title || (lessonInfo.catalogLesson && lessonInfo.catalogLesson.title) || "Bài học";
  const lessonPart = lessonInfo.lessonPart || null;

  const startPage = Number(lessonInfo.startPage || 1);
  const endPage = Number(lessonInfo.endPage || startPage);

  if (endPage < startPage) {
    throw new Error(`Khoảng trang không hợp lệ: startPage=${startPage} > endPage=${endPage}`);
  }

  // 1. Fetch understandings from DB
  let storedUnderstandings = [];
  if (typeof db.getPageUnderstandings === "function") {
    storedUnderstandings = db.getPageUnderstandings(textbookId, startPage, endPage);
  }
  const understandingByPage = new Map();
  for (const row of storedUnderstandings) {
    const pNum = Number(row.page_number);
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

  for (let pNum = startPage; pNum <= endPage; pNum++) {
    let understanding = understandingByPage.get(pNum);
    const rawP = rawPageByNumber.get(pNum);
    const printedPage = rawP ? (rawP.printed_page_number !== undefined ? rawP.printed_page_number : rawP.printedPageNumber) : null;
    const pageText = rawP ? (rawP.searchable_text || rawP.text_content || rawP.raw_text || "") : "";

    if (!understanding || !understanding.contentBlocks) {
      if (pageText.trim().length > 0) {
        understanding = extractStructuredText(pageText, pNum, {
          printedPageNumber: printedPage,
          extractionMethod: (rawP && rawP.extraction_method) || "native"
        });
      } else {
        understanding = createFallbackPageUnderstanding(pNum, {
          printedPageNumber: printedPage,
          text: ""
        });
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
      textSummary: textSnippet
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
          hasVisual: Boolean(ex.visualDependency)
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
          labels: Array.isArray(vis.labels) ? vis.labels : []
        });
      }
    }
  }

  const rawPack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: String(textbookId || "unassigned"),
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
    corpusHash: "pending"
  };

  rawPack.corpusHash = computeCorpusHash(rawPack);

  return LessonEvidencePackV1Schema.parse(rawPack);
}

module.exports = {
  buildLessonEvidencePack
};
