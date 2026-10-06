"use strict";

const JSZip = require("jszip");
const { scoreScheduleTable } = require("./scheduleTableDetector");
const { decodeXmlText, extractScheduleHeadingMetadata } = require("./docxScheduleParser");
const { normalizeDayOfWeek, normalizeDate, isValidCalendarDate } = require("./scheduleRowNormalizer");
const { createScheduleItemV2 } = require("./scheduleItemV2");

const MAX_INPUT_BUFFER_SIZE = 50 * 1024 * 1024;
const MAX_DOCUMENT_XML_SIZE = 20 * 1024 * 1024;

function pad2(n) {
  return String(n).padStart(2, "0");
}

/**
 * Parses a weekly DOCX schedule using V2 specification.
 * Fully supports merged vertical cells (vMerge), multi-run cell texts,
 * 5-column layout, and produces rich ScheduleItemV2 objects.
 */
async function parseDocxScheduleV2(buffer, options = {}) {
  const profile = options.profile || null;

  if (!buffer || !Buffer.isBuffer(buffer)) {
    const error = new Error("Dữ liệu tệp không hợp lệ hoặc thiếu buffer.");
    error.code = "INVALID_BUFFER";
    throw error;
  }

  if (buffer.length > MAX_INPUT_BUFFER_SIZE) {
    const error = new Error("Tệp DOCX vượt quá kích thước an toàn tối đa (50MB).");
    error.code = "FILE_TOO_LARGE";
    throw error;
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(buffer);
  } catch (err) {
    const error = new Error("Tệp DOCX không hợp lệ hoặc bị hỏng: " + err.message);
    error.code = "DOCX_PARSE_FAILED";
    throw error;
  }

  // Security check: Zip Slip
  for (const filename of Object.keys(zip.files)) {
    if (filename.includes("..") || filename.startsWith("/") || filename.startsWith("\\")) {
      const error = new Error("Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
      error.code = "INVALID_SCHEDULE_FILE";
      throw error;
    }
  }

  const docXmlFile = zip.file("word/document.xml");
  if (!docXmlFile) {
    const error = new Error("Tệp DOCX thiếu word/document.xml.");
    error.code = "INVALID_SCHEDULE_FILE";
    throw error;
  }

  const xml = await docXmlFile.async("text");
  if (xml.length > MAX_DOCUMENT_XML_SIZE) {
    const error = new Error("Tệp document.xml trong DOCX vượt quá giới hạn an toàn (20MB).");
    error.code = "INVALID_SCHEDULE_FILE";
    throw error;
  }

  // 1. Extract heading metadata
  const scheduleMeta = {
    weekNumber: null,
    startDate: "",
    endDate: "",
    headingYear: null,
    warnings: []
  };

  const pMatches = [...xml.matchAll(/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g)];
  for (let i = 0; i < Math.min(30, pMatches.length); i++) {
    const pText = [...pMatches[i][1].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
      .map(m => decodeXmlText(m[1]))
      .join("")
      .trim();
    if (!pText) continue;

    // Week number: "KẾ HOẠCH DẠY HỌC TUẦN 1" or "Tuần 1"
    const wMatch = pText.match(/(?:kế\s*hoạch\s*dạy\s*học\s*)?tuần\s*(\d+)/i);
    if (wMatch && !scheduleMeta.weekNumber) {
      const num = parseInt(wMatch[1], 10);
      if (num >= 1 && num <= 60) {
        scheduleMeta.weekNumber = num;
      }
    }

    // Date range: "Từ ngày 7/9/2026 đến hết ngày 11/9/2026"
    const dMatch = pText.match(/(?:từ\s+ngày\s+)?(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)\s+đến\s+(?:hết\s+ngày\s+)?(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)/i);
    if (dMatch && !scheduleMeta.startDate) {
      const rawStart = dMatch[1];
      const rawEnd = dMatch[2];
      const yearMatch = pText.match(/\b(20\d{2})\b/);
      if (yearMatch) {
        scheduleMeta.headingYear = parseInt(yearMatch[1], 10);
      }

      const startParts = rawStart.match(/(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{4}))?/);
      const endParts = rawEnd.match(/(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{4}))?/);
      if (startParts && endParts) {
        const startD = parseInt(startParts[1], 10);
        const startM = parseInt(startParts[2], 10);
        const yStart = startParts[3] ? parseInt(startParts[3], 10) : scheduleMeta.headingYear;
        const endD = parseInt(endParts[1], 10);
        const endM = parseInt(endParts[2], 10);
        const yEnd = endParts[3] ? parseInt(endParts[3], 10) : scheduleMeta.headingYear;

        if (yStart && yEnd) {
          const validStart = isValidCalendarDate(yStart, startM, startD);
          const validEnd = isValidCalendarDate(yEnd, endM, endD);
          if (validStart && validEnd) {
            scheduleMeta.startDate = `${yStart}-${pad2(startM)}-${pad2(startD)}`;
            scheduleMeta.endDate = `${yEnd}-${pad2(endM)}-${pad2(endD)}`;
          } else {
            scheduleMeta.warnings.push({
              code: "INVALID_SCHEDULE_DATE_RANGE",
              message: "Khoảng thời gian trong tiêu đề không hợp lệ theo lịch."
            });
          }
        }
      }
    }
  }

  // 2. Locate and score schedule table
  const tblMatches = [...xml.matchAll(/<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/g)];
  if (tblMatches.length === 0) {
    const error = new Error("Không tìm thấy bảng biểu nào trong tệp DOCX.");
    error.code = "NO_SCHEDULE_TABLE";
    throw error;
  }

  let selectedTableIdx = -1;
  let selectedScore = -1;
  let selectedColumnMap = null;
  let selectedHeaderIdx = -1;
  let selectedRawRows = null;

  for (let tIdx = 0; tIdx < tblMatches.length; tIdx++) {
    const tblXml = tblMatches[tIdx][1];
    const rowMatches = [...tblXml.matchAll(/<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/g)];
    const rawGrid = rowMatches.map(r => {
      const cellMatches = [...r[1].matchAll(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g)];
      return cellMatches.map(c => {
        return [...c[1].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
          .map(m => decodeXmlText(m[1]))
          .join("")
          .trim();
      });
    });

    const scoreResult = scoreScheduleTable(rawGrid);
    if (scoreResult.isScheduleTable && scoreResult.score > selectedScore) {
      selectedScore = scoreResult.score;
      selectedTableIdx = tIdx;
      selectedColumnMap = scoreResult.columnMap;
      selectedHeaderIdx = scoreResult.headerRowIndex;
      selectedRawRows = rowMatches;
    }
  }

  if (selectedTableIdx < 0 || !selectedRawRows) {
    const error = new Error("Không nhận diện được bảng kế hoạch dạy học hợp lệ trong tệp.");
    error.code = "NO_SCHEDULE_TABLE";
    throw error;
  }

  // 3. Process schedule rows
  const items = [];
  const colMap = selectedColumnMap;
  const activeMergeState = [];

  for (let rIdx = selectedHeaderIdx + 1; rIdx < selectedRawRows.length; rIdx++) {
    const rowXml = selectedRawRows[rIdx][1];
    const cellMatches = [...rowXml.matchAll(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g)];
    if (cellMatches.length === 0) continue;

    const expandedCells = [];
    const rawCellTexts = [];

    for (const cMatch of cellMatches) {
      const cXml = cMatch[1];
      const text = [...cXml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)]
        .map(m => decodeXmlText(m[1]))
        .join("")
        .trim();
      rawCellTexts.push(text);

      const vMergeMatch = cXml.match(/<w:vMerge(?:\s+w:val="([^"]*)")?\s*\/>/);
      let vMergeType = null;
      if (vMergeMatch) {
        vMergeType = vMergeMatch[1] ? vMergeMatch[1] : "continue";
      }

      const gridSpanMatch = cXml.match(/<w:gridSpan\s+w:val="(\d+)"/);
      const span = gridSpanMatch ? parseInt(gridSpanMatch[1], 10) : 1;

      expandedCells.push({ text, vMergeType, span });
      for (let s = 1; s < span; s++) {
        expandedCells.push({ text: "", vMergeType: null, span: 0, isSpanned: true });
      }
    }

    // Skip empty or purely decorative rows
    const combinedRowText = expandedCells.map(c => c.text).join(" ").trim();
    if (!combinedRowText) continue;
    if (/^buổi\s*(?:sáng|chiều)/i.test(combinedRowText) && expandedCells.filter(c => c.text).length <= 2) {
      continue;
    }

    // Resolve vertical merges for Day and Date
    let rowDay = "";
    let rowDate = "";

    if (colMap.combinedDayDate && colMap.dayCol >= 0 && colMap.dayCol < expandedCells.length) {
      const cell = expandedCells[colMap.dayCol];
      if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
        const dayMatch = cell.text.match(/^([^\(\d]+)/);
        const dateMatch = cell.text.match(/\(?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\)?/);
        activeMergeState[colMap.dayCol] = {
          rawDay: dayMatch ? dayMatch[1].trim() : cell.text,
          rawDate: dateMatch ? dateMatch[1].trim() : ""
        };
        rowDay = activeMergeState[colMap.dayCol].rawDay;
        rowDate = activeMergeState[colMap.dayCol].rawDate;
      } else if (cell.vMergeType === "continue" || (!cell.text && activeMergeState[colMap.dayCol])) {
        rowDay = activeMergeState[colMap.dayCol].rawDay;
        rowDate = activeMergeState[colMap.dayCol].rawDate;
      }
    } else {
      if (colMap.dayCol >= 0 && colMap.dayCol < expandedCells.length) {
        const cell = expandedCells[colMap.dayCol];
        if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
          activeMergeState[colMap.dayCol] = cell.text;
          rowDay = cell.text;
        } else if (cell.vMergeType === "continue" || (!cell.text && activeMergeState[colMap.dayCol])) {
          rowDay = activeMergeState[colMap.dayCol];
        }
      }
      if (colMap.dateCol >= 0 && colMap.dateCol < expandedCells.length) {
        const cell = expandedCells[colMap.dateCol];
        if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
          activeMergeState[colMap.dateCol] = cell.text;
          rowDate = cell.text;
        } else if (cell.vMergeType === "continue" || (!cell.text && activeMergeState[colMap.dateCol])) {
          rowDate = activeMergeState[colMap.dateCol];
        }
      }
    }

    const rawPeriod = colMap.periodCol >= 0 && colMap.periodCol < expandedCells.length ? expandedCells[colMap.periodCol].text : "";
    const rawSubject = colMap.subjectCol >= 0 && colMap.subjectCol < expandedCells.length ? expandedCells[colMap.subjectCol].text : "";
    const rawTitle = colMap.titleCol >= 0 && colMap.titleCol < expandedCells.length ? expandedCells[colMap.titleCol].text : "";
    const rawAdjustment = colMap.adjustmentCol >= 0 && colMap.adjustmentCol < expandedCells.length ? expandedCells[colMap.adjustmentCol].text : "";

    // Skip rows where period, subject, and title are all empty
    if (!rawPeriod && !rawSubject && !rawTitle) continue;

    const dayOfWeek = normalizeDayOfWeek(rowDay);
    const dateInfo = normalizeDate(rowDate, scheduleMeta.headingYear);
    const teachingDate = dateInfo.date;

    let schedulePeriod = 1;
    const pMatch = String(rawPeriod).match(/\b(\d+)\b/);
    if (pMatch) {
      schedulePeriod = parseInt(pMatch[1], 10);
    }

    const itemV2 = createScheduleItemV2({
      rawCells: rawCellTexts,
      sourceTable: selectedTableIdx,
      sourceRow: rIdx,
      teachingDate,
      dayOfWeek,
      schedulePeriod,
      rawSubject,
      rawTitle,
      rawAdjustment,
      profile
    });

    items.push(itemV2);
  }

  // Summary diagnostics
  const specialistCount = items.filter(i => i.generationPolicy === "SKIP_SPECIALIST").length;
  const processableCount = items.length - specialistCount;
  const dailyDistribution = items.reduce((acc, it) => {
    acc[it.dayOfWeek] = (acc[it.dayOfWeek] || 0) + 1;
    return acc;
  }, {});

  return {
    schedule: scheduleMeta,
    items,
    diagnostics: {
      totalRows: items.length,
      specialistSkipped: specialistCount,
      processableCount,
      dailyDistribution
    }
  };
}

module.exports = {
  parseDocxScheduleV2
};
