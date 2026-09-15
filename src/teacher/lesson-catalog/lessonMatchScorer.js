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
  const normQuery = normalizeLessonTitle(cleanQueryTitle);
  const normCatalog = catalogLesson.normalized_title || normalizeLessonTitle(catalogLesson.title || "");

  const queryLessonNum = query.lessonNumber !== undefined && query.lessonNumber !== null
    ? Number(query.lessonNumber)
    : (query.lesson_number !== undefined && query.lesson_number !== null ? Number(query.lesson_number) : extractLessonNumber(rawQueryTitle));

  const catalogLessonNum = catalogLesson.lesson_number !== null && catalogLesson.lesson_number !== undefined
    ? Number(catalogLesson.lesson_number)
    : extractLessonNumber(catalogLesson.title);

  let numberScore = 0;
  let hasNumberConstraint = false;

  if (queryLessonNum !== null && catalogLessonNum !== null) {
    hasNumberConstraint = true;
    if (queryLessonNum === catalogLessonNum) {
      numberScore = 0.55;
    } else {
      // Different lesson numbers -> severe mismatch
      return {
        score: 0.1,
        components: { numberMatch: -1, textSimilarity: 0, periodMatch: 0, isConfirmed: false }
      };
    }
  }

  // Text similarity with diacritic fallback
  const noAccentQuery = stripDiacritics(normQuery);
  const noAccentCatalog = stripDiacritics(normCatalog);

  const jaccard = Math.max(
    tokenJaccardSimilarity(normQuery, normCatalog),
    tokenJaccardSimilarity(noAccentQuery, noAccentCatalog)
  );

  let substringBonus = 0;
  if (normQuery && normCatalog) {
    if (normQuery === normCatalog || noAccentQuery === noAccentCatalog) {
      substringBonus = 0.45;
    } else if (
      normCatalog.includes(normQuery) || normQuery.includes(normCatalog) ||
      (noAccentQuery && noAccentCatalog && (noAccentCatalog.includes(noAccentQuery) || noAccentQuery.includes(noAccentCatalog)))
    ) {
      substringBonus = 0.35;
    }
  }

  const textScore = Math.max(jaccard * 0.45, substringBonus);

  // Period / Part match
  let periodScore = 0;
  const catalogPeriod = catalogLesson.period_label;
  if (queryPart && catalogPeriod) {
    if (queryPart.toUpperCase() === catalogPeriod.toUpperCase()) {
      periodScore = 0.05;
    } else {
      periodScore = -0.25;
    }
  }

  // Confirmed status bonus
  const confirmedBonus = catalogLesson.status === "confirmed" ? 0.03 : 0.0;

  let totalScore = (hasNumberConstraint ? numberScore : 0.20) + textScore + periodScore + confirmedBonus;
  totalScore = Math.max(0.0, Math.min(1.0, totalScore));

  return {
    score: Number(totalScore.toFixed(4)),
    components: {
      numberMatch: hasNumberConstraint ? (queryLessonNum === catalogLessonNum ? 1 : -1) : 0,
      textSimilarity: Number(textScore.toFixed(4)),
      periodMatch: periodScore,
      isConfirmed: catalogLesson.status === "confirmed"
    }
  };
}

module.exports = {
  tokenJaccardSimilarity,
  extractLessonNumber,
  scoreLessonMatch
};
