"use strict";

/**
 * Normalizes text for evidence matching:
 * lowercase, collapses whitespace, removes soft hyphens and standardizes quotes.
 */
function normalizeForMatching(str) {
  if (!str || typeof str !== "string") return "";
  return str
    .toLowerCase()
    .replace(/[\u00AD\u200B\u200C\u200D\uFEFF]/g, "") // remove zero-width chars / soft hyphens
    .replace(/[“”"„]/g, "\"")
    .replace(/[‘’'`]/g, "'")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Validates that all source references in activities cite valid pages within [startPage, endPage]
 * and that their evidence text actually appears on the cited page.
 */
function validateSourceReferences(activities = [], sourcePagesMap = {}, { startPage = 1, endPage = 999 } = {}) {
  const invalidReferences = [];
  let totalReferences = 0;
  let validReferences = 0;

  if (!Array.isArray(activities)) {
    return {
      isValid: true,
      invalidReferences: [],
      totalReferences: 0,
      validReferences: 0
    };
  }

  // Pre-normalize all page texts
  const normalizedPages = new Map();
  if (sourcePagesMap) {
    for (const [pNum, text] of Object.entries(sourcePagesMap)) {
      normalizedPages.set(Number(pNum), normalizeForMatching(text));
    }
  }

  for (const act of activities) {
    const actId = act.id || "unnamed_activity";
    const refs = act.sourceReferences || [];
    if (!Array.isArray(refs)) continue;

    for (let rIdx = 0; rIdx < refs.length; rIdx++) {
      const ref = refs[rIdx];
      totalReferences++;

      const pPage = Number(ref.pdfPage);
      if (!Number.isInteger(pPage) || pPage < startPage || pPage > endPage) {
        invalidReferences.push({
          activityId: actId,
          refIndex: rIdx,
          pdfPage: ref.pdfPage,
          evidence: ref.evidence || "",
          reason: "PAGE_OUT_OF_RANGE",
          message: `Trang trích dẫn ${ref.pdfPage} nằm ngoài phạm vi bài học (trang ${startPage} - ${endPage}).`
        });
        continue;
      }

      const evidence = ref.evidence ? String(ref.evidence).trim() : "";
      if (!evidence || evidence.length < 2) {
        invalidReferences.push({
          activityId: actId,
          refIndex: rIdx,
          pdfPage: pPage,
          evidence,
          reason: "EMPTY_EVIDENCE",
          message: `Trích dẫn bằng chứng ở trang ${pPage} để trống hoặc quá ngắn.`
        });
        continue;
      }

      const pageText = normalizedPages.get(pPage) || "";
      if (!pageText) {
        invalidReferences.push({
          activityId: actId,
          refIndex: rIdx,
          pdfPage: pPage,
          evidence,
          reason: "PAGE_TEXT_EMPTY",
          message: `Trang ${pPage} không có nội dung văn bản trích xuất để kiểm chứng.`
        });
        continue;
      }

      const normEvidence = normalizeForMatching(evidence);
      // Check substring match
      if (!pageText.includes(normEvidence)) {
        // Fallback: Check if first 30 chars or last 30 chars match in case of minor AI truncation
        const headMatch = normEvidence.length > 30 && pageText.includes(normEvidence.slice(0, 30));
        const tailMatch = normEvidence.length > 30 && pageText.includes(normEvidence.slice(-30));
        if (!headMatch && !tailMatch) {
          invalidReferences.push({
            activityId: actId,
            refIndex: rIdx,
            pdfPage: pPage,
            evidence,
            reason: "EVIDENCE_NOT_FOUND_IN_PAGE",
            message: `Nội dung trích dẫn "${evidence.slice(0, 60)}${evidence.length > 60 ? "..." : ""}" không tìm thấy trong văn bản trang ${pPage} của SGK.`
          });
          continue;
        }
      }

      validReferences++;
    }
  }

  return {
    isValid: invalidReferences.length === 0,
    invalidReferences,
    totalReferences,
    validReferences
  };
}

module.exports = {
  normalizeForMatching,
  validateSourceReferences
};
