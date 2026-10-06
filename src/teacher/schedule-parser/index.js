"use strict";

const { SCHEDULE_PARSER_VERSION, parseTeachingSchedule, detectFileSignature } = require("./scheduleParser");
const { validateParsedSchedule } = require("./scheduleParserQa");
const { scoreScheduleTable } = require("./scheduleTableDetector");
const {
  normalizeScheduleRow,
  normalizeDayOfWeek,
  normalizeDate,
  normalizeScheduleDate,
  detectSpecialistMarker,
  detectGvbmSpecialist,
  calculateRowConfidence,
  setParseConfidence
} = require("./scheduleRowNormalizer");
const { parseDocxSchedule, extractScheduleHeadingMetadata, decodeXmlText } = require("./docxScheduleParser");
const { parsePdfSchedule } = require("./pdfScheduleParser");
const { parseDocxScheduleV2 } = require("./docxScheduleParserV2");
const { createScheduleItemV2, normalizeSubjectV2, extractLessonNumberAndPart, parseAdjustmentsV2 } = require("./scheduleItemV2");
const { resolveLessonType } = require("./lessonTypeResolver");
const { extractLessonPartAndTitle } = require("../utils");

module.exports = {
  SCHEDULE_PARSER_VERSION,
  parseTeachingSchedule,
  detectFileSignature,
  validateParsedSchedule,
  scoreScheduleTable,
  normalizeScheduleRow,
  normalizeDayOfWeek,
  normalizeDate,
  normalizeScheduleDate,
  detectSpecialistMarker,
  detectGvbmSpecialist,
  calculateRowConfidence,
  setParseConfidence,
  extractScheduleHeadingMetadata,
  extractLessonPartAndTitle,
  decodeXmlText,
  parseDocxSchedule,
  parseDocxScheduleV2,
  createScheduleItemV2,
  normalizeSubjectV2,
  extractLessonNumberAndPart,
  parseAdjustmentsV2,
  resolveLessonType,
  parsePdfSchedule
};

