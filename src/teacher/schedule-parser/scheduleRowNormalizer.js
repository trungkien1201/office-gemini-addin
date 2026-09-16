"use strict";

const { extractLessonPartAndTitle, normalizePeriodLabel } = require("../utils");

const DAY_MAP = {
  "hai": "Thứ Hai",
  "thứ 2": "Thứ Hai",
  "thứ hai": "Thứ Hai",
  "t2": "Thứ Hai",
  "2": "Thứ Hai",
  "ba": "Thứ Ba",
  "thứ 3": "Thứ Ba",
  "thứ ba": "Thứ Ba",
  "t3": "Thứ Ba",
  "3": "Thứ Ba",
  "tư": "Thứ Tư",
  "tu": "Thứ Tư",
  "thứ 4": "Thứ Tư",
  "thứ tư": "Thứ Tư",
  "t4": "Thứ Tư",
  "4": "Thứ Tư",
  "năm": "Thứ Năm",
  "nam": "Thứ Năm",
  "thứ 5": "Thứ Năm",
  "thứ năm": "Thứ Năm",
  "t5": "Thứ Năm",
  "5": "Thứ Năm",
  "sáu": "Thứ Sáu",
  "sau": "Thứ Sáu",
  "thứ 6": "Thứ Sáu",
  "thứ sáu": "Thứ Sáu",
  "t6": "Thứ Sáu",
  "6": "Thứ Sáu",
  "bảy": "Thứ Bảy",
  "bay": "Thứ Bảy",
  "thứ 7": "Thứ Bảy",
  "thứ bảy": "Thứ Bảy",
  "t7": "Thứ Bảy",
  "7": "Thứ Bảy",
  "chủ nhật": "Chủ Nhật",
  "chu nhat": "Chủ Nhật",
  "cn": "Chủ Nhật"
};

function normalizeDayOfWeek(val) {
  if (!val || typeof val !== "string") return "";
  const cleaned = val.toLowerCase().replace(/[\(\)\-\_]/g, " ").trim().replace(/\s+/g, " ");
  if (DAY_MAP[cleaned]) return DAY_MAP[cleaned];
  for (const [key, canonical] of Object.entries(DAY_MAP)) {
    if (cleaned === key || cleaned.startsWith(key + " ") || cleaned.startsWith(key + "(")) {
      return canonical;
    }
  }
  return "";
}

function pad2(n) {
  return String(n).padStart(2, "0");
}

function normalizeDate(val, headingYear = null) {
  if (!val || typeof val !== "string") return { date: "", yearKnown: false };
  const cleaned = val.trim();

  // Full date: 07/09/2026, 7-9-2026, 7/9/2026
  const fullMatch = cleaned.match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (fullMatch) {
    const day = parseInt(fullMatch[1], 10);
    const month = parseInt(fullMatch[2], 10);
    const year = parseInt(fullMatch[3], 10);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      return { date: `${year}-${pad2(month)}-${pad2(day)}`, yearKnown: true };
    }
  }

  // Partial date: 07/09 or 7-9
  const partMatch = cleaned.match(/(\d{1,2})[\/\-](\d{1,2})/);
  if (partMatch) {
    const day = parseInt(partMatch[1], 10);
    const month = parseInt(partMatch[2], 10);
    if (month >= 1 && month <= 12 && day >= 1 && day <= 31) {
      if (headingYear) {
        return { date: `${headingYear}-${pad2(month)}-${pad2(day)}`, yearKnown: true };
      }
      return { date: `${pad2(month)}-${pad2(day)}`, yearKnown: false };
    }
  }

  return { date: "", yearKnown: false };
}

function detectSpecialistMarker(text) {
  if (!text || typeof text !== "string") return false;
  return /\b(?:gvbm|giáo\s+viên\s+bộ\s+môn)(?:\s+dạy|\s+giảng)?\b/i.test(text) ||
    /\b(?:cô|thầy)\s+[a-zà-ỹA-ZÀ-Ỹ0-9\s]+\s+dạy\b/i.test(text) ||
    /\bgvbm\b/i.test(text);
}

function normalizeScheduleRow({
  rawDay = "",
  rawDate = "",
  rawPeriod = "",
  rawSubject = "",
  rawTitle = "",
  rawAdjustment = "",
  headingYear = null,
  isDayMerged = false,
  isDateMerged = false,
  tableIndex = 0,
  rowIndex = 0
} = {}) {
  const dayOfWeek = normalizeDayOfWeek(rawDay);
  const dateInfo = normalizeDate(rawDate, headingYear);
  const date = dateInfo.date;

  let periodNumber = null;
  const periodMatch = String(rawPeriod).match(/\b(\d+)\b/);
  if (periodMatch) {
    periodNumber = parseInt(periodMatch[1], 10);
  }

  const subject = String(rawSubject || "").trim();

  const isSpecialistInTitle = detectSpecialistMarker(rawTitle);
  const isSpecialistInAdj = detectSpecialistMarker(rawAdjustment);
  const isSpecialistInSubj = detectSpecialistMarker(rawSubject);
  const isSpecialist = Boolean(isSpecialistInTitle || isSpecialistInAdj || isSpecialistInSubj);

  let lessonTitle = "";
  let lessonPart = "";

  if (isSpecialist && (!rawTitle || isSpecialistInTitle)) {
    lessonTitle = rawTitle.trim() || "GVBM dạy";
  } else {
    const extracted = extractLessonPartAndTitle(rawTitle);
    lessonTitle = extracted.title.trim();
    lessonPart = extracted.lessonPart ? normalizePeriodLabel(extracted.lessonPart) : "";
  }

  const adjustment = String(rawAdjustment || "").trim();
  const teacherType = isSpecialist ? "specialist" : "homeroom";
  const shouldGenerate = !isSpecialist;

  let dateConf = 1.0;
  if (!date) dateConf = 0.0;
  else if (!dateInfo.yearKnown) dateConf = 0.75;
  else if (isDateMerged) dateConf = 0.90;

  let dayConf = 1.0;
  if (!dayOfWeek) dayConf = 0.0;
  else if (isDayMerged) dayConf = 0.90;

  const periodConf = periodNumber !== null && periodNumber > 0 ? 1.0 : 0.0;
  const subjectConf = subject ? 1.0 : 0.0;
  const titleConf = lessonTitle ? 1.0 : (isSpecialist ? 0.90 : 0.0);

  let totalConfidence = (dateConf * 0.2) + (dayConf * 0.2) + (periodConf * 0.25) + (subjectConf * 0.2) + (titleConf * 0.15);
  totalConfidence = Number(Math.max(0.0, Math.min(1.0, totalConfidence)).toFixed(2));

  const rawParts = [
    rawDay.trim(),
    rawDate.trim(),
    String(rawPeriod).trim(),
    subject,
    rawTitle.trim(),
    adjustment
  ].filter(Boolean);
  const rawText = rawParts.join(" | ");

  const parseNotes = JSON.stringify({
    confidence: {
      date: dateConf,
      day: dayConf,
      period: periodConf,
      subject: subjectConf,
      lessonTitle: titleConf
    },
    dateInfo: {
      yearKnown: dateInfo.yearKnown
    },
    isSpecialist,
    source: {
      tableIndex,
      rowIndex
    }
  });

  return {
    date,
    dayOfWeek,
    day_of_week: dayOfWeek,
    periodNumber,
    period_number: periodNumber,
    subject,
    lessonTitle,
    lesson_title: lessonTitle,
    lessonPart,
    lesson_part: lessonPart,
    adjustment,
    teacherType,
    teacher_type: teacherType,
    isSpecialist,
    is_specialist: isSpecialist,
    shouldGenerate,
    should_generate: shouldGenerate,
    parseConfidence: totalConfidence,
    parse_confidence: totalConfidence,
    rawText,
    raw_text: rawText,
    parseNotes,
    parse_notes: parseNotes,
    dateInfo
  };
}

function calculateRowConfidence(item = {}) {
  const dayConf = (item.dayOfWeek || item.day_of_week) ? 1.0 : 0.0;
  const dateConf = item.date ? 1.0 : 0.25;
  const period = item.periodNumber !== undefined ? item.periodNumber : item.period_number;
  const periodConf = period !== undefined && period !== null && period > 0 ? 1.0 : 0.0;
  const subjectConf = item.subject ? 1.0 : 0.0;
  const lessonTitle = item.lessonTitle !== undefined ? item.lessonTitle : item.lesson_title;
  const isSpecialist = Boolean(item.isSpecialist || item.is_specialist || item.teacherType === "specialist");
  const titleConf = lessonTitle ? 1.0 : (isSpecialist ? 0.90 : 0.0);

  let totalConfidence = (dateConf * 0.2) + (dayConf * 0.2) + (periodConf * 0.25) + (subjectConf * 0.2) + (titleConf * 0.15);
  return Number(Math.max(0.0, Math.min(1.0, totalConfidence)).toFixed(2));
}

function detectGvbmSpecialist(rawSubject = "", rawTitle = "", rawAdjustment = "") {
  const isSpecialistInTitle = detectSpecialistMarker(rawTitle);
  const isSpecialistInAdj = detectSpecialistMarker(rawAdjustment);
  const isSpecialistInSubj = detectSpecialistMarker(rawSubject);
  const isSpecialist = Boolean(isSpecialistInTitle || isSpecialistInAdj || isSpecialistInSubj);
  return {
    isSpecialist,
    shouldGenerate: !isSpecialist,
    teacherType: isSpecialist ? "specialist" : "homeroom",
    cleanTitle: rawTitle
  };
}

function normalizeScheduleDate(val, year) {
  return normalizeDate(val, year).date;
}

module.exports = {
  normalizeDayOfWeek,
  normalizeDate,
  normalizeScheduleDate,
  detectSpecialistMarker,
  detectGvbmSpecialist,
  calculateRowConfidence,
  normalizeScheduleRow
};
