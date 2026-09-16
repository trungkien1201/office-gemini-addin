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

  // Schedule level warnings (e.g. INVALID_SCHEDULE_DATE_RANGE)
  if (schedule.warnings && Array.isArray(schedule.warnings)) {
    for (const w of schedule.warnings) {
      const wObj = typeof w === "string" ? { code: w, message: w } : w;
      if (!warnings.some(existing => existing.code === wObj.code)) {
        warnings.push(wObj);
      }
    }
  }

  // Week number validation
  const rawWeek = schedule.weekNumber !== undefined ? schedule.weekNumber : schedule.week_number;
  if (rawWeek !== undefined && rawWeek !== null) {
    const wNum = Number(rawWeek);
    if (!Number.isInteger(wNum) || wNum < 1 || wNum > 60) {
      warnings.push({
        code: "INVALID_WEEK_NUMBER",
        message: `Số tuần không hợp lệ: ${rawWeek} (chỉ chấp nhận từ 1 đến 60).`
      });
    }
  } else {
    warnings.push({
      code: "WEEK_NUMBER_UNKNOWN",
      message: "Chưa xác định được số tuần trong kế hoạch dạy học."
    });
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
  const reviewRows = new Set();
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
        reviewRows.add(i);
        warnings.push({
          code: "LESSON_TITLE_MISSING",
          message: `Tiết ${periodNumber} môn '${subject}' chưa có tên bài dạy.`
        });
      }
    }

    const itemWarnings = item.warnings || (item.parseNotes && item.parseNotes.warnings) || [];

    if (itemWarnings.includes("INVALID_DATE")) {
      reviewRows.add(i);
      warnings.push({
        code: "INVALID_DATE",
        message: `Tiết ${periodNumber} môn '${subject}' có ngày lịch không hợp lệ.`
      });
    }

    if (itemWarnings.includes("DAY_DATE_MISMATCH")) {
      reviewRows.add(i);
      warnings.push({
        code: "DAY_DATE_MISMATCH",
        message: `Tiết ${periodNumber} môn '${subject}': Thứ (${dayOfWeek}) và Ngày (${date}) không khớp theo lịch thực tế.`
      });
    }

    if (!date) {
      reviewRows.add(i);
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
      reviewRows.add(i);
      warnings.push({
        code: "DAY_MISSING",
        message: `Tiết ${periodNumber} môn '${subject}' chưa xác định được thứ trong tuần.`
      });
    }

    if (parseConfidence !== undefined && parseConfidence !== null && parseConfidence < 0.75) {
      reviewRows.add(i);
      warnings.push({
        code: "LOW_PARSE_CONFIDENCE",
        message: `Tiết ${periodNumber} môn '${subject}' có độ tin cậy trích xuất thấp (${parseConfidence}).`
      });
    }

    // DATE_OUTSIDE_SCHEDULE_RANGE check (only compare full YYYY-MM-DD dates)
    const schedStart = schedule.startDate || schedule.start_date;
    const schedEnd = schedule.endDate || schedule.end_date;
    const isFullIsoDate = /^\d{4}-\d{2}-\d{2}$/;
    if (schedStart && schedEnd && date && isFullIsoDate.test(schedStart) && isFullIsoDate.test(schedEnd) && isFullIsoDate.test(date)) {
      if (date < schedStart || date > schedEnd) {
        reviewRows.add(i);
        warnings.push({
          code: "DATE_OUTSIDE_SCHEDULE_RANGE",
          message: `Ngày ${date} nằm ngoài khoảng thời gian tuần (${schedStart} đến ${schedEnd}).`
        });
      }
    }

    // DUPLICATE_SCHEDULE_ITEM check
    const dedupKey = `${date}_${periodNumber}_${subject}_${lessonTitle}`.toLowerCase();
    if (seenItems.has(dedupKey)) {
      reviewRows.add(i);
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
      reviewItems: reviewRows.size
    }
  };
}

module.exports = {
  validateParsedSchedule
};
