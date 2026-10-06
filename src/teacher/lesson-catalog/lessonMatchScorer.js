"use strict";

const { normalizeLessonTitle, extractLessonPartAndTitle } = require("../utils");

/**
 * Token Jaccard similarity between two strings
 */
function tokenJaccardSimilarity(str1, str2) {
  if (!str1 || !str2) return 0;
  const set1 = new Set(str1.split(/\s+/).filter(Boolean));
  const set2 = new Set(str2.split(/\s+/).filter(Boolean));
  if (set1.size === 0 || set2.size === 0) return 0;

  let intersection = 0;
  for (const word of set1) {
    if (set2.has(word)) intersection++;
  }
  const union = new Set([...set1, ...set2]).size;
  return union > 0 ? intersection / union : 0;
}

function stripDiacritics(str) {
  if (!str || typeof str !== "string") return "";
  return str.normalize("NFD").replace(/[\u0300-\u036f]/g, "").replace(/[đĐ]/g, "d").toLowerCase().trim();
}

/**
 * Extracts numeric lesson number from title string if present
 */
function extractLessonNumber(title) {
  if (!title || typeof title !== "string") return null;
  const m = title.match(/\b(?:bài|bai)\s+([0-9]+)\b/i);
  return m ? parseInt(m[1], 10) : null;
}

/**
 * Scores matching suitability between a query (schedule item) and a catalog lesson.
 * Returns { score, components: { numberMatch, textSimilarity, periodMatch, isConfirmed } }
 */
function scoreLessonMatch(query = {}, catalogLesson = {}) {
  const rawQueryTitle = query.lesson_title || query.lessonTitle || query.lessonName || query.lesson_name || query.title || "";
  const { title: cleanQueryTitle, lessonPart: extractedPart } = extractLessonPartAndTitle(rawQueryTitle);
  const queryPart = query.lessonPart || query.lesson_part || query.period_label || query.periodLabel || extractedPart;
  const normQuery = normalizeLessonTitle(cleanQueryTitle) || cleanQueryTitle.trim().toLowerCase();
  const rawCatTitle = catalogLesson.normalized_title || catalogLesson.title || "";
  const normCatalog = normalizeLessonTitle(rawCatTitle) || rawCatTitle.trim().toLowerCase();

  const queryLessonNum = query.lessonNumber !== undefined && query.lessonNumber !== null
    ? Number(query.lessonNumber)
    : (query.lesson_number !== undefined && query.lesson_number !== null ? Number(query.lesson_number) : extractLessonNumber(rawQueryTitle));

  const catalogLessonNum = catalogLesson.lesson_number !== null && catalogLesson.lesson_number !== undefined
    ? Number(catalogLesson.lesson_number)
    : extractLessonNumber(catalogLesson.title);

  // Conflicting lesson numbers -> severe penalty
  if (queryLessonNum !== null && catalogLessonNum !== null && queryLessonNum !== catalogLessonNum) {
    return {
      score: 0.1,
      components: {
        numberMatch: -1,
        textSimilarity: 0,
        periodMatch: 0,
        isConfirmed: catalogLesson.status === "confirmed"
      }
    };
  }

  // Text similarity with diacritic fallback
  const noAccentQuery = stripDiacritics(normQuery);
  const noAccentCatalog = stripDiacritics(normCatalog);

  const isExactMatch = Boolean(
    normQuery && normCatalog && (normQuery === normCatalog || (noAccentQuery && noAccentQuery === noAccentCatalog))
  );

  const jaccard = Math.max(
    tokenJaccardSimilarity(normQuery, normCatalog),
    tokenJaccardSimilarity(noAccentQuery, noAccentCatalog)
  );

  const isSubstringMatch = Boolean(
    normQuery && normCatalog && (
      normCatalog.includes(normQuery) || normQuery.includes(normCatalog) ||
      (noAccentQuery && noAccentCatalog && (noAccentCatalog.includes(noAccentQuery) || noAccentQuery.includes(noAccentCatalog)))
    )
  );

  let baseScore = 0;
  if (isExactMatch) {
    baseScore = 0.92;
  } else if (isSubstringMatch && jaccard >= 0.50) {
    baseScore = 0.78 + (jaccard * 0.10);
  } else if (isSubstringMatch) {
    baseScore = 0.76;
  } else if (jaccard >= 0.70) {
    baseScore = 0.75 + ((jaccard - 0.70) * 0.40);
  } else if (jaccard >= 0.40) {
    baseScore = 0.45 + ((jaccard - 0.40) * 0.90);
  } else {
    baseScore = jaccard * 0.90;
  }

  // Matching lesson number bonus
  let numberBonus = 0;
  const hasMatchingNumber = (queryLessonNum !== null && catalogLessonNum !== null && queryLessonNum === catalogLessonNum);
  if (hasMatchingNumber) {
    numberBonus = 0.05;
    if (jaccard > 0 && baseScore < 0.72) {
      baseScore = 0.72;
    }
  }

  // Confirmed status bonus
  const confirmedBonus = catalogLesson.status === "confirmed" ? 0.03 : 0.0;

  // Period / Part match
  let periodAdjustment = 0;
  const catalogPeriod = catalogLesson.period_label || catalogLesson.periodLabel;
  if (queryPart && catalogPeriod) {
    const qPartNorm = String(queryPart).toUpperCase().replace(/\s+/g, "");
    const cPartNorm = String(catalogPeriod).toUpperCase().replace(/\s+/g, "");
    const qNum = (qPartNorm.match(/\d+/) || [])[0];
    const cNums = cPartNorm.match(/\d+/g) || [];

    if (qPartNorm === cPartNorm) {
      periodAdjustment = 0.02;
    } else if (qNum && cNums.includes(qNum)) {
      // Query part number is contained in multi-period catalog lesson (e.g., T1 in Tiết 1, 2)
      periodAdjustment = 0.02;
    } else {
      periodAdjustment = -0.25;
    }
  }

  let totalScore = baseScore + numberBonus + confirmedBonus + periodAdjustment;
  totalScore = Math.max(0.0, Math.min(1.0, totalScore));

  return {
    score: Number(totalScore.toFixed(4)),
    components: {
      numberMatch: hasMatchingNumber ? 1 : (queryLessonNum !== null && catalogLessonNum !== null ? -1 : 0),
      textSimilarity: Number(baseScore.toFixed(4)),
      periodMatch: periodAdjustment,
      isConfirmed: catalogLesson.status === "confirmed"
    }
  };
}

module.exports = {
  tokenJaccardSimilarity,
  extractLessonNumber,
  scoreLessonMatch
};
