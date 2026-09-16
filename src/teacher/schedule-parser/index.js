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
  parsePdfSchedule
};
