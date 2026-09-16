"use strict";

/**
 * Validates parsed schedule output against Phase 5 QA contracts.
 * Returns { isValid, fatalErrors, warnings, stats }
 */
function validateParsedSchedule(resultOrItems = {}, optionalSchedule = {}) {
  const fatalErrors = [];
  const warnings = [];

  let schedule = {};
  let items = [];

  if (Array.isArray(resultOrItems)) {
    items = resultOrItems;
    schedule = optionalSchedule || {};
  } else {
    schedule = resultOrItems.schedule || {};
    items = resultOrItems.items || [];
  }

  // 1. FATAL: NO_SCHEDULE_ITEMS
  if (!items || items.length === 0) {
    fatalErrors.push({
      code: "NO_SCHEDULE_ITEMS",
      message: "Không tìm thấy tiết dạy nào trong bảng kế hoạch dạy học."
    });
    return {
      isValid: false,
      fatalErrors,
      errors: fatalErrors,
      warnings,
      stats: { totalItems: 0, specialistItems: 0, reviewItems: 0 }
    };
  }

  let specialistCount = 0;
  let reviewCount = 0;
  const seenItems = new Set();

  for (let i = 0; i < items.length; i++) {
    const item = items[i];
    const periodNumber = item.periodNumber !== undefined ? item.periodNumber : item.period_number;
    const subject = item.subject;
    const lessonTitle = item.lessonTitle !== undefined ? item.lessonTitle : item.lesson_title;
    const teacherType = item.teacherType || (item.is_specialist ? "specialist" : "homeroom");
    const date = item.date;
    const dayOfWeek = item.dayOfWeek !== undefined ? item.dayOfWeek : item.day_of_week;
    const parseConfidence = item.parseConfidence !== undefined ? item.parseConfidence : item.parse_confidence;

    // 2. FATAL: INVALID_PERIOD_NUMBER
    if (periodNumber === undefined || periodNumber === null || !Number.isInteger(periodNumber) || periodNumber <= 0) {
      fatalErrors.push({
        code: "INVALID_PERIOD_NUMBER",
        message: `Tiết học ở dòng ${i + 1} có số tiết không hợp lệ: ${periodNumber}`
      });
    }

    // 3. FATAL: EMPTY_SUBJECT
    if (!subject || !String(subject).trim()) {
      fatalErrors.push({
        code: "EMPTY_SUBJECT",
        message: `Tiết học ở dòng ${i + 1} có môn học để trống.`
      });
    }

    // Warnings
    if (teacherType === "specialist") {
      specialistCount++;
    } else {
      if (!lessonTitle || !String(lessonTitle).trim()) {
        warnings.push({
          code: "LESSON_TITLE_MISSING",
          message: `Tiết ${periodNumber} môn '${subject}' chưa có tên bài dạy.`
        });
      }
    }

    if (!date) {
      warnings.push({
        code: "DATE_MISSING",
        message: `Tiết ${periodNumber} môn '${subject}' chưa xác định được ngày học.`
      });
    } else if (item.dateInfo && !item.dateInfo.yearKnown) {
      warnings.push({
        code: "DATE_YEAR_UNKNOWN",
        message: `Tiết ${periodNumber} ngày '${date}' chưa xác định được năm học.`
      });
    }

    if (!dayOfWeek) {
      warnings.push({
        code: "DAY_MISSING",
        message: `Tiết ${periodNumber} môn '${subject}' chưa xác định được thứ trong tuần.`
      });
    }

    if (parseConfidence !== undefined && parseConfidence !== null && parseConfidence < 0.75) {
      reviewCount++;
      warnings.push({
        code: "LOW_PARSE_CONFIDENCE",
        message: `Tiết ${periodNumber} môn '${subject}' có độ tin cậy trích xuất thấp (${parseConfidence}).`
      });
    }

    // DATE_OUTSIDE_SCHEDULE_RANGE check
    const schedStart = schedule.startDate || schedule.start_date;
    const schedEnd = schedule.endDate || schedule.end_date;
    if (schedStart && schedEnd && date) {
      if (date < schedStart || date > schedEnd) {
        warnings.push({
          code: "DATE_OUTSIDE_SCHEDULE_RANGE",
          message: `Ngày ${date} nằm ngoài khoảng thời gian tuần (${schedStart} đến ${schedEnd}).`
        });
      }
    }

    // DUPLICATE_SCHEDULE_ITEM check
    const dedupKey = `${date}_${periodNumber}_${subject}_${lessonTitle}`.toLowerCase();
    if (seenItems.has(dedupKey)) {
      warnings.push({
        code: "DUPLICATE_SCHEDULE_ITEM",
        message: `Trùng lặp tiết dạy: ${dayOfWeek} tiết ${periodNumber} môn '${subject}' - '${lessonTitle}'.`
      });
    } else {
      seenItems.add(dedupKey);
    }
  }

  const isValid = (fatalErrors.length === 0);

  return {
    isValid,
    fatalErrors,
    errors: fatalErrors,
    warnings,
    stats: {
      totalItems: items.length,
      specialistItems: specialistCount,
      reviewItems: reviewCount
    }
  };
}

module.exports = {
  validateParsedSchedule
};
