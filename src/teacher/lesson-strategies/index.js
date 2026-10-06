"use strict";

const { readingStrategy } = require("./readingStrategy");
const { spellingStrategy } = require("./spellingStrategy");
const { vocabularyGrammarStrategy } = require("./vocabularyGrammarStrategy");
const { writingStrategy } = require("./writingStrategy");
const { mathConceptStrategy } = require("./mathConceptStrategy");
const { mathPracticeStrategy } = require("./mathPracticeStrategy");
const { mathReinforcementStrategy } = require("./mathReinforcementStrategy");
const { scienceStrategy } = require("./scienceStrategy");
const { stemIntegrationStrategy } = require("./stemIntegrationStrategy");
const { activityHdTnStrategy } = require("./activityHdTnStrategy");
const { libraryStrategy } = require("./libraryStrategy");

/**
 * Resolves pedagogical strategy for a specific lesson item.
 */
function resolveLessonStrategy(item = {}) {
  const type = item.lessonType || "";
  const subject = item.canonicalSubject || item.subject || "";
  const tags = Array.isArray(item.tags) ? item.tags : [];
  const adjustments = item.parsedAdjustments || {};

  // 1. STEM Integration takes precedence
  if (type === "integrated_stem" || adjustments.type === "stem") {
    return stemIntegrationStrategy;
  }

  // 2. Specific Tiếng Việt sub-disciplines
  if (type === "spelling_listen_write" || /nghe[\s-]viết|chính\s*tả/i.test(item.normalizedLessonTitle || "")) {
    return spellingStrategy;
  }
  if (type === "vocabulary_grammar" || /từ\s*và\s*câu/i.test(item.normalizedLessonTitle || "")) {
    return vocabularyGrammarStrategy;
  }
  if (type === "writing" || /viết\s*đoạn|tập\s*làm\s*văn/i.test(item.normalizedLessonTitle || "")) {
    return writingStrategy;
  }
  if (type === "reading" || type === "reading_practice" || subject === "Tiếng Việt") {
    return readingStrategy;
  }

  // 3. Toán
  if (subject === "Toán") {
    if (type === "reinforcement" || tags.includes("TC") || /tăng\s*cường/i.test(item.originalSubject || "")) {
      return mathReinforcementStrategy;
    }
    if (type === "practice" || type === "review" || /luyện\s*tập/i.test(item.normalizedLessonTitle || "")) {
      return mathPracticeStrategy;
    }
    return mathConceptStrategy;
  }

  // 4. Tự nhiên và Xã hội / Khoa học
  if (subject === "TNXH" || subject === "Tự nhiên và Xã hội" || subject === "Khoa học") {
    return scienceStrategy;
  }

  // 5. Hoạt động trải nghiệm
  if (subject === "HĐTN" || subject === "Hoạt động trải nghiệm") {
    return activityHdTnStrategy;
  }

  // 6. Thư viện
  if (subject === "Thư viện") {
    return libraryStrategy;
  }

  // Fallback
  return mathConceptStrategy;
}

module.exports = {
  resolveLessonStrategy,
  readingStrategy,
  spellingStrategy,
  vocabularyGrammarStrategy,
  writingStrategy,
  mathConceptStrategy,
  mathPracticeStrategy,
  mathReinforcementStrategy,
  scienceStrategy,
  stemIntegrationStrategy,
  activityHdTnStrategy,
  libraryStrategy
};
