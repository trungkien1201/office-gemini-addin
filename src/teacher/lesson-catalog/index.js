"use strict";

const { parseLessonHeading, romanToInt, isFalsePositiveHeading } = require("./lessonHeadingParser");
const { detectTableOfContents, detectLessonCandidates } = require("./lessonCandidateDetector");
const { validateLessonCatalog } = require("./lessonCatalogQa");
const { buildLessonCatalog } = require("./lessonCatalogBuilder");
const { scoreLessonMatch, tokenJaccardSimilarity, extractLessonNumber } = require("./lessonMatchScorer");
const { resolveLesson, resolveScheduleLessons, isSpecialistSubject, resolveBookSeriesForSubject } = require("./lessonResolver");
const { findGroundedTextbooks, resolveTargetGrade, validateLessonGrounding } = require("./lessonGroundingValidator");

module.exports = {
  parseLessonHeading,
  romanToInt,
  isFalsePositiveHeading,
  detectTableOfContents,
  detectLessonCandidates,
  validateLessonCatalog,
  buildLessonCatalog,
  scoreLessonMatch,
  tokenJaccardSimilarity,
  extractLessonNumber,
  resolveLesson,
  resolveScheduleLessons,
  isSpecialistSubject,
  resolveBookSeriesForSubject,
  findGroundedTextbooks,
  resolveTargetGrade,
  validateLessonGrounding
};
