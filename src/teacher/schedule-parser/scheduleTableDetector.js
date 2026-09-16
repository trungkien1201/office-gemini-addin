"use strict";

const MAX_HEADER_SCAN_ROWS = 8;

/**
 * Detects explicit activity plan headers (strong rejection signals).
 */
function isExplicitActivityHeader(row = []) {
  const rowText = row.map(c => String(c || "").toLowerCase().trim()).join(" ");
  const hasGv = /hoạt\s*động\s*(?:của\s*)?gv|hoạt\s*động\s*(?:của\s*)?giáo\s*viên/i.test(rowText);
  const hasHs = /hoạt\s*động\s*(?:của\s*)?hs|hoạt\s*động\s*(?:của\s*)?học\s*sinh/i.test(rowText);
  if (hasGv && hasHs) return true;
  if (/tiến\s*trình\s*(?:dạy\s*học|tiết\s*dạy)/i.test(rowText)) return true;
  if (/nội\s*dung\s*hoạt\s*động/i.test(rowText) && (hasGv || hasHs)) return true;
  return false;
}

/**
 * Evaluates whether a table is a teaching schedule table or an activity table.
 * Returns { score, isScheduleTable, headerRowIndex, columnMap }
 */
function scoreScheduleTable(tableRows = [], options = {}) {
  if (!tableRows || tableRows.length === 0) {
    return { score: -100, isScheduleTable: false, headerRowIndex: -1, columnMap: null };
  }

  const maxScan = options.maxHeaderScanRows || MAX_HEADER_SCAN_ROWS;
  const scanLimit = Math.min(maxScan, tableRows.length);

  // 1. Check for explicit activity table headers (strong rejection)
  for (let r = 0; r < scanLimit; r++) {
    if (isExplicitActivityHeader(tableRows[r] || [])) {
      return { score: -100, isScheduleTable: false, headerRowIndex: -1, columnMap: null };
    }
  }

  let bestScore = -1;
  let bestHeaderIdx = -1;
  let bestColumnMap = null;

  // 2. Search up to MAX_HEADER_SCAN_ROWS for the best schedule header row
  for (let r = 0; r < scanLimit; r++) {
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
