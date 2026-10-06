"use strict";

function extractSubQuestionText(sq) {
  if (!sq) return "";
  if (typeof sq === "string") {
    const trimmed = sq.trim();
    if (trimmed.startsWith("{") && trimmed.endsWith("}")) {
      try {
        const obj = JSON.parse(trimmed);
        const { id, ...rest } = obj;
        return Object.values(rest).filter(v => typeof v === "string").join(" ");
      } catch (_) {
        return sq;
      }
    }
    return sq;
  }
  if (typeof sq === "object") {
    const { id, ...rest } = sq;
    return Object.values(rest).filter(v => typeof v === "string").join(" ");
  }
  return String(sq);
}

/**
 * Normalizes text for evidence matching:
 * lowercase, collapses whitespace, removes soft hyphens and standardizes quotes.
 */
function normalizeForMatching(str) {
  if (!str || typeof str !== "string") return "";
  return str
    .toLowerCase()
    .replace(/\\xrightarrow\{[^}]*\}/g, " ")
    .replace(/\\[a-zA-Z]+/g, " ")
    .replace(/\|[\s:\-]+\|/g, " ")
    .replace(/[|*#`_~:–\\-]/g, " ")
    .replace(/[.,\/#!$%\^&\*;:{}=\-_`~()?"'“”‘’\[\]•–—−…+?]/g, " ")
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
function validateSourceReferences(activities = [], sourcePagesMap = {}, options = {}, evidencePack = null) {
  const opts = options || {};
  const pack = opts.evidencePack || evidencePack || null;
  const startPage = Number(opts.startPage !== undefined ? opts.startPage : 1);
  const endPage = Number(opts.endPage !== undefined ? opts.endPage : 999);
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
  if (pack && Array.isArray(pack.verifiedReadings)) {
    for (const r of pack.verifiedReadings) {
      const pNum = Number(r.pageNumber);
      const cur = normalizedPages.get(pNum) || "";
      const add = normalizeForMatching(r.text);
      normalizedPages.set(pNum, cur ? `${cur} ${add}` : add);
    }
  }
  if (pack && Array.isArray(pack.verifiedExercises)) {
    for (const e of pack.verifiedExercises) {
      const pNum = Number(e.pageNumber);
      const cur = normalizedPages.get(pNum) || "";
      const sqText = (e.subQuestions || []).map(extractSubQuestionText).join(" ");
      const add = normalizeForMatching(`${e.label || ""} ${e.prompt || ""} ${sqText}`);
      normalizedPages.set(pNum, cur ? `${cur} ${add}` : add);
    }
  }
  if (pack && Array.isArray(pack.pages)) {
    for (const p of pack.pages) {
      const pNum = Number(p.pageNumber);
      const cur = normalizedPages.get(pNum) || "";
      const add = (p.headings || []).map(h => normalizeForMatching(h)).join(" ");
      if (add) normalizedPages.set(pNum, cur ? `${cur} ${add}` : add);
    }
  }

  const verifiedExercises = (pack && Array.isArray(pack.verifiedExercises)) ? pack.verifiedExercises : [];
  const verifiedVisuals = (pack && Array.isArray(pack.verifiedVisuals)) ? pack.verifiedVisuals : [];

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
          evidenceId: ref.evidenceId || null,
          sourceType: ref.sourceType || "text",
          code: "PAGE_OUT_OF_RANGE",
          reason: "PAGE_OUT_OF_RANGE",
          message: `Trang trích dẫn ${ref.pdfPage} nằm ngoài phạm vi bài học (trang ${startPage} - ${endPage}).`
        });
        continue;
      }

      const sourceType = ref.sourceType || "text";
      const evidenceId = ref.evidenceId ? String(ref.evidenceId).trim() : null;

      if (sourceType === "exercise") {
        if (!evidenceId) {
          invalidReferences.push({
            activityId: actId,
            refIndex: rIdx,
            pdfPage: pPage,
            sourceType,
            code: "EMPTY_EVIDENCE_ID",
            reason: "EMPTY_EVIDENCE_ID",
            message: `Nguồn exercise ở trang ${pPage} thiếu evidenceId.`
          });
          continue;
        }

        if (pack) {
          const pageExercises = verifiedExercises.filter(e => e.pageNumber === pPage);
          let matchedEx = pageExercises.find(e => e.id === evidenceId || e.id.toLowerCase() === String(evidenceId).toLowerCase());
          if (!matchedEx) {
            const posMatch = String(evidenceId).match(/^(?:ex_p\d+_|ex_)?(\d+)$/i);
            if (posMatch) {
              const idx = parseInt(posMatch[1], 10) - 1;
              if (idx >= 0 && idx < pageExercises.length) matchedEx = pageExercises[idx];
            }
          }
          if (!matchedEx) {
            invalidReferences.push({
              activityId: actId,
              refIndex: rIdx,
              pdfPage: pPage,
              evidenceId,
              sourceType,
              code: "EXERCISE_EVIDENCE_NOT_FOUND",
              reason: "EXERCISE_EVIDENCE_NOT_FOUND",
              message: `Không tìm thấy bài tập với mã '${evidenceId}' trên trang ${pPage} trong LessonEvidencePack.`
            });
            continue;
          }
        }
        validReferences++;
      } else if (sourceType === "visual") {
        if (!evidenceId) {
          invalidReferences.push({
            activityId: actId,
            refIndex: rIdx,
            pdfPage: pPage,
            sourceType,
            code: "EMPTY_EVIDENCE_ID",
            reason: "EMPTY_EVIDENCE_ID",
            message: `Nguồn visual ở trang ${pPage} thiếu evidenceId.`
          });
          continue;
        }

        if (pack) {
          const pageVisuals = verifiedVisuals.filter(v => v.pageNumber === pPage);
          let matchedVis = pageVisuals.find(v => v.id === evidenceId || v.id.toLowerCase() === String(evidenceId).toLowerCase());
          if (!matchedVis) {
            const posMatch = String(evidenceId).match(/^(?:vis_p\d+_|vis_)?(\d+)$/i);
            if (posMatch) {
              const idx = parseInt(posMatch[1], 10) - 1;
              if (idx >= 0 && idx < pageVisuals.length) matchedVis = pageVisuals[idx];
            }
          }
          if (!matchedVis) {
            invalidReferences.push({
              activityId: actId,
              refIndex: rIdx,
              pdfPage: pPage,
              evidenceId,
              sourceType,
              code: "VISUAL_EVIDENCE_NOT_FOUND",
              reason: "VISUAL_EVIDENCE_NOT_FOUND",
              message: `Không tìm thấy yếu tố trực quan với mã '${evidenceId}' trên trang ${pPage} trong LessonEvidencePack.`
            });
            continue;
          }
        }
        validReferences++;
      } else {
        // sourceType === "text"
        const evidence = ref.evidence ? String(ref.evidence).trim() : "";
        if (!evidence || evidence.length < 2) {
          invalidReferences.push({
            activityId: actId,
            refIndex: rIdx,
            pdfPage: pPage,
            evidence,
            sourceType,
            code: "EMPTY_EVIDENCE",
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
            sourceType,
            code: "PAGE_TEXT_EMPTY",
            reason: "PAGE_TEXT_EMPTY",
            message: `Trang ${pPage} không có nội dung văn bản trích xuất để kiểm chứng.`
          });
          continue;
        }

        const normEvidence = normalizeForMatching(evidence);
        // Require exact normalized substring match, or in-order fragment match if quote uses ellipsis (...)
        let isMatched = pageText.includes(normEvidence);
        if (!isMatched && (evidence.includes("...") || evidence.includes("…"))) {
          const frags = evidence.split(/(?:\.\.\.|…)/).map(s => normalizeForMatching(s)).filter(s => s.length >= 3);
          if (frags.length > 0) {
            let lastIdx = 0;
            let allFound = true;
            for (const frag of frags) {
              const pos = pageText.indexOf(frag, lastIdx);
              if (pos === -1) { allFound = false; break; }
              lastIdx = pos + frag.length;
            }
            if (allFound) isMatched = true;
          }
        }
        if (!isMatched) {
          const stripped = normEvidence.replace(/^(?:bài\s+)?\d+\s*/i, "").trim();
          if (stripped && stripped.length >= 4 && pageText.includes(stripped)) {
            isMatched = true;
          }
        }
        if (!isMatched) {
          invalidReferences.push({
            activityId: actId,
            refIndex: rIdx,
            pdfPage: pPage,
            evidence,
            sourceType,
            code: "EVIDENCE_NOT_FOUND_IN_PAGE",
            reason: "EVIDENCE_NOT_FOUND_IN_PAGE",
            message: `Nội dung trích dẫn "${evidence.slice(0, 60)}${evidence.length > 60 ? "..." : ""}" không tìm thấy trong văn bản trang ${pPage} của SGK.`
          });
          continue;
        }

        validReferences++;
      }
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
