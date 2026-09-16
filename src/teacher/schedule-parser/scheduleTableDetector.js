"use strict";

const ACTIVITY_KEYWORDS = [
  "hoạt động của giáo viên",
  "hoạt động của học sinh",
  "hoạt động dạy học",
  "tiến trình dạy học",
  "mục tiêu",
  "khởi động",
  "khám phá",
  "luyện tập",
  "vận dụng",
  "đánh giá kết quả cuối tuần",
  "kế hoạch tuần tới"
];

/**
 * Evaluates whether a table is a teaching schedule table or an activity table.
 * Returns { score, isScheduleTable, headerRowIndex, columnMap }
 */
function scoreScheduleTable(tableRows = []) {
  if (!tableRows || tableRows.length === 0) {
    return { score: -100, isScheduleTable: false, headerRowIndex: -1, columnMap: null };
  }

  // First inspect all rows for activity table contamination
  let activityCount = 0;
  for (let r = 0; r < Math.min(10, tableRows.length); r++) {
    const rowText = (tableRows[r] || []).join(" ").toLowerCase();
    for (const kw of ACTIVITY_KEYWORDS) {
      if (rowText.includes(kw)) activityCount++;
    }
  }
  if (activityCount >= 2) {
    return { score: -100, isScheduleTable: false, headerRowIndex: -1, columnMap: null };
  }

  let bestScore = -1;
  let bestHeaderIdx = -1;
  let bestColumnMap = null;

  // Search the first 3 rows for the best schedule header row
  for (let r = 0; r < Math.min(3, tableRows.length); r++) {
    const row = tableRows[r] || [];
    let score = 0;
    const colMap = {
      dayCol: -1,
      dateCol: -1,
      combinedDayDate: false,
      periodCol: -1,
      subjectCol: -1,
      titleCol: -1,
      adjustmentCol: -1
    };

    row.forEach((cellText, idx) => {
      const t = String(cellText || "").toLowerCase().trim();

      // Day / Date
      if (/thứ\s*[\-\/]\s*ngày|thứ\-ngày/i.test(t)) {
        colMap.dayCol = idx;
        colMap.dateCol = idx;
        colMap.combinedDayDate = true;
        score += 4;
      } else if (/^thứ\b|^thứ\s*\/\s*ngày/i.test(t)) {
        colMap.dayCol = idx;
        score += 3;
      } else if (/^ngày\b|^ngày\s*tháng/i.test(t)) {
        colMap.dateCol = idx;
        score += 3;
      }

      // Period
      if (/^tiết\b|^tiết\s*học|^tiết\s*ppct|^buổi\s*\/\s*tiết/i.test(t)) {
        colMap.periodCol = idx;
        score += 3;
      }

      // Subject
      if (/^môn\b|^môn\s*học/i.test(t)) {
        colMap.subjectCol = idx;
        score += 3;
      }

      // Title
      if (/tên\s*bài|bài\s*học|tên\s*bài\s*dạy|nội\s*dung/i.test(t)) {
        colMap.titleCol = idx;
        score += 3;
      }

      // Adjustment
      if (/điều\s*chỉnh|nd\s*điều\s*chỉnh|ghi\s*chú/i.test(t)) {
        colMap.adjustmentCol = idx;
        score += 1;
      }
    });

    if (score > bestScore) {
      bestScore = score;
      bestHeaderIdx = r;
      bestColumnMap = colMap;
    }
  }

  const isScheduleTable = (bestScore >= 8 && bestColumnMap && (bestColumnMap.subjectCol >= 0 || bestColumnMap.titleCol >= 0));

  return {
    score: bestScore,
    isScheduleTable,
    headerRowIndex: bestHeaderIdx,
    columnMap: bestColumnMap
  };
}

module.exports = {
  scoreScheduleTable
};
