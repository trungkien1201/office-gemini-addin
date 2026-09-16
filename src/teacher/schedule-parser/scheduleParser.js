"use strict";

const fs = require("fs");
const { parseDocxSchedule } = require("./docxScheduleParser");
const { parsePdfSchedule } = require("./pdfScheduleParser");
const { validateParsedSchedule } = require("./scheduleParserQa");

const SCHEDULE_PARSER_VERSION = "schedule-parser-v1";

/**
 * Inspects magic bytes to detect file signature.
 */
function detectFileSignature(buf) {
  if (!buf || buf.length < 4) return "UNKNOWN";
  // DOCX ZIP signature: PK (0x50, 0x4B, 0x03, 0x04)
  if (buf[0] === 0x50 && buf[1] === 0x4B && buf[2] === 0x03 && buf[3] === 0x04) {
    return "DOCX";
  }
  // PDF signature: %PDF (0x25, 0x50, 0x44, 0x46)
  if (buf[0] === 0x25 && buf[1] === 0x50 && buf[2] === 0x44 && buf[3] === 0x46) {
    return "PDF";
  }
  return "UNKNOWN";
}

/**
 * Main API: parseTeachingSchedule(input, options)
 * input can be Buffer or file path string.
 */
async function parseTeachingSchedule(input, options = {}) {
  let buf = null;
  if (Buffer.isBuffer(input)) {
    buf = input;
  } else if (typeof input === "string") {
    if (!fs.existsSync(input)) {
      const error = new Error(`Không tìm thấy tệp thời khóa biểu: ${input}`);
      error.code = "SCHEDULE_FILE_NOT_FOUND";
      throw error;
    }
    buf = fs.readFileSync(input);
  } else {
    const error = new Error("Đầu vào không hợp lệ (cần đường dẫn tệp hoặc Buffer).");
    error.code = "INVALID_SCHEDULE_FILE";
    throw error;
  }

  const fileType = detectFileSignature(buf);
  if (fileType === "UNKNOWN") {
    const error = new Error("Định dạng tệp không được hỗ trợ hoặc chữ ký tệp không hợp lệ (yêu cầu DOCX hoặc PDF).");
    error.code = "INVALID_FILE_SIGNATURE";
    throw error;
  }

  let parseResult;
  if (fileType === "DOCX") {
    parseResult = await parseDocxSchedule(buf, options);
  } else if (fileType === "PDF") {
    parseResult = await parsePdfSchedule(buf, options);
  }

  const qa = validateParsedSchedule(parseResult);
  if (!qa.isValid) {
    const fatal = qa.fatalErrors[0];
    const error = new Error(fatal.message);
    error.code = fatal.code;
    error.qa = qa;
    throw error;
  }

  const sched = parseResult.schedule || {};
  return {
    success: true,
    parserVersion: SCHEDULE_PARSER_VERSION,
    schedule: sched,
    items: parseResult.items,
    diagnostics: parseResult.diagnostics,
    qa,
    summary: {
      weekNumber: sched.weekNumber !== undefined ? sched.weekNumber : null,
      startDate: sched.startDate || "",
      endDate: sched.endDate || "",
      totalItems: qa.stats.totalItems,
      specialistCount: qa.stats.specialistItems,
      homeroomCount: qa.stats.totalItems - qa.stats.specialistItems,
      reviewItems: qa.stats.reviewItems
    }
  };
}

module.exports = {
  SCHEDULE_PARSER_VERSION,
  detectFileSignature,
  parseTeachingSchedule
};
