"use strict";

const fs = require("fs");
const JSZip = require("jszip");
const { scoreScheduleTable } = require("./scheduleTableDetector");
const { normalizeScheduleRow } = require("./scheduleRowNormalizer");

const MAX_DECOMPRESSED_SIZE = 25 * 1024 * 1024; // 25MB safety limit

/**
 * Extracts schedule heading metadata from text paragraphs
 */
function extractScheduleHeadingMetadata(text) {
  const meta = {
    weekNumber: 1,
    startDate: "",
    endDate: "",
    headingYear: null
  };
  if (!text || typeof text !== "string") return meta;

  const wMatch = text.match(/(?:tuần|tuan)\s*([0-9]{1,2})/i);
  if (wMatch) {
    meta.weekNumber = parseInt(wMatch[1], 10);
  }

  const rangeMatch = text.match(/(?:từ|tu)\s*(?:ngày)?\s*([0-9]{1,2})[\/\-\.]([0-9]{1,2})(?:[\/\-\.]([0-9]{4}))?\s*(?:đến|den)\s*(?:ngày)?\s*([0-9]{1,2})[\/\-\.]([0-9]{1,2})(?:[\/\-\.]([0-9]{4}))?/i);
  if (rangeMatch) {
    const startD = rangeMatch[1].padStart(2, "0");
    const startM = rangeMatch[2].padStart(2, "0");
    const startY = rangeMatch[3] || rangeMatch[6] || "";
    const endD = rangeMatch[4].padStart(2, "0");
    const endM = rangeMatch[5].padStart(2, "0");
    const endY = rangeMatch[6] || startY || "";
    if (startY) {
      meta.startDate = `${startY}-${startM}-${startD}`;
      meta.headingYear = parseInt(startY, 10);
    } else {
      meta.startDate = `${startM}-${startD}`;
    }
    if (endY) {
      meta.endDate = `${endY}-${endM}-${endD}`;
    } else {
      meta.endDate = `${endM}-${endD}`;
    }
  }

  return meta;
}

/**
 * Parses OOXML docx buffer to extract teaching schedule and items.
 */
async function parseDocxSchedule(bufOrPath, options = {}) {
  let buf = bufOrPath;
  if (typeof bufOrPath === "string") {
    buf = fs.readFileSync(bufOrPath);
  }

  let zip;
  try {
    zip = await JSZip.loadAsync(buf);
  } catch (err) {
    const error = new Error("Tệp DOCX không hợp lệ hoặc bị hỏng: " + err.message);
    error.code = "DOCX_PARSE_FAILED";
    throw error;
  }

  // Security check: Zip Slip & size bomb
  let totalDecompressedSize = 0;
  for (const [filename, fileObj] of Object.entries(zip.files)) {
    if (filename.includes("..") || filename.startsWith("/") || filename.startsWith("\\")) {
      const error = new Error("Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
      error.code = "INVALID_SCHEDULE_FILE";
      throw error;
    }
    totalDecompressedSize += (fileObj._data ? fileObj._data.uncompressedSize || 0 : 0);
    if (totalDecompressedSize > MAX_DECOMPRESSED_SIZE) {
      const error = new Error("Tệp DOCX vượt quá giới hạn kích thước giải nén an toàn (25MB).");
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

  // 1. Extract headings before tables
  const scheduleMeta = {
    weekNumber: 1,
    startDate: "",
    endDate: "",
    headingYear: null
  };

  const pMatches = [...xml.matchAll(/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g)];
  for (let i = 0; i < Math.min(25, pMatches.length); i++) {
    const pText = [...pMatches[i][1].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => m[1]).join("").trim();
    if (!pText) continue;

    // Week number
    const wMatch = pText.match(/(?:kế\s*hoạch\s*dạy\s*học\s*)?tuần\s*(\d+)/i);
    if (wMatch) {
      scheduleMeta.weekNumber = parseInt(wMatch[1], 10);
    }

    // Date range: Từ ngày 7/9/2026 đến hết ngày 11/9/2026
    const dMatch = pText.match(/(?:từ\s+ngày\s+)?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\s+đến\s+(?:hết\s+ngày\s+)?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)/i);
    if (dMatch) {
      const rawStart = dMatch[1];
      const rawEnd = dMatch[2];
      const yearMatch = pText.match(/\b(20\d{2})\b/);
      if (yearMatch) {
        scheduleMeta.headingYear = parseInt(yearMatch[1], 10);
      }
      // Parse dates
      const startParts = rawStart.match(/(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{4}))?/);
      const endParts = rawEnd.match(/(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{4}))?/);
      if (startParts && endParts) {
        const yStart = startParts[3] ? parseInt(startParts[3], 10) : scheduleMeta.headingYear;
        const yEnd = endParts[3] ? parseInt(endParts[3], 10) : scheduleMeta.headingYear;
        if (yStart) {
          scheduleMeta.startDate = `${yStart}-${String(startParts[2]).padStart(2, "0")}-${String(startParts[1]).padStart(2, "0")}`;
        }
        if (yEnd) {
          scheduleMeta.endDate = `${yEnd}-${String(endParts[2]).padStart(2, "0")}-${String(endParts[1]).padStart(2, "0")}`;
        }
      }
    }
  }

  // 2. Parse all tables and score them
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
        return [...c[1].matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => m[1]).join("").trim();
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

  // 3. Process the selected schedule table with vMerge & gridSpan
  const items = [];
  const colMap = selectedColumnMap;
  const activeMergeState = [];

  for (let rIdx = selectedHeaderIdx + 1; rIdx < selectedRawRows.length; rIdx++) {
    const rowXml = selectedRawRows[rIdx][1];
    const cellMatches = [...rowXml.matchAll(/<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/g)];
    if (cellMatches.length === 0) continue;

    // Expand cells considering gridSpan
    const expandedCells = [];
    for (const cMatch of cellMatches) {
      const cXml = cMatch[1];
      const text = [...cXml.matchAll(/<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>/g)].map(m => m[1]).join("").trim();
      const vMergeMatch = cXml.match(/<w:vMerge(?:\s+w:val="([^"]*)")?\s*\/>/);
      let vMergeType = null;
      if (vMergeMatch) {
        vMergeType = vMergeMatch[1] ? vMergeMatch[1] : "continue";
      }

      const gridSpanMatch = cXml.match(/<w:gridSpan\s+w:val="(\d+)"/);
      const span = gridSpanMatch ? parseInt(gridSpanMatch[1], 10) : 1;

      expandedCells.push({ text, vMergeType, span, rawXml: cXml });
      for (let s = 1; s < span; s++) {
        expandedCells.push({ text: "", vMergeType: null, span: 0, isSpanned: true });
      }
    }

    // Skip subheader rows (e.g. "BUỔI SÁNG", "BUỔI CHIỀU", decorative separators)
    const combinedRowText = expandedCells.map(c => c.text).join(" ").trim();
    if (!combinedRowText) continue;
    if (/^buổi\s*(?:sáng|chiều)/i.test(combinedRowText) && expandedCells.filter(c => c.text).length <= 2) {
      continue;
    }

    // Update vertical merge state
    let rowDay = "";
    let rowDate = "";
    let isDayMerged = false;
    let isDateMerged = false;

    // Resolve Day and Date
    if (colMap.combinedDayDate && colMap.dayCol >= 0 && colMap.dayCol < expandedCells.length) {
      const cell = expandedCells[colMap.dayCol];
      if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
        // Extract day and date from combined string, e.g. "Hai(7/9/2026)" or "Thứ Hai (07/09/2026)"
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
        isDayMerged = true;
        isDateMerged = true;
      }
    } else {
      // Distinct Day column
      if (colMap.dayCol >= 0 && colMap.dayCol < expandedCells.length) {
        const cell = expandedCells[colMap.dayCol];
        if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
          activeMergeState[colMap.dayCol] = cell.text;
          rowDay = cell.text;
        } else if (cell.vMergeType === "continue" || (!cell.text && activeMergeState[colMap.dayCol])) {
          rowDay = activeMergeState[colMap.dayCol];
          isDayMerged = true;
        }
      }
      // Distinct Date column
      if (colMap.dateCol >= 0 && colMap.dateCol < expandedCells.length) {
        const cell = expandedCells[colMap.dateCol];
        if (cell.vMergeType === "restart" || (!cell.vMergeType && cell.text)) {
          activeMergeState[colMap.dateCol] = cell.text;
          rowDate = cell.text;
        } else if (cell.vMergeType === "continue" || (!cell.text && activeMergeState[colMap.dateCol])) {
          rowDate = activeMergeState[colMap.dateCol];
          isDateMerged = true;
        }
      }
    }

    const rawPeriod = colMap.periodCol >= 0 && colMap.periodCol < expandedCells.length ? expandedCells[colMap.periodCol].text : "";
    const rawSubject = colMap.subjectCol >= 0 && colMap.subjectCol < expandedCells.length ? expandedCells[colMap.subjectCol].text : "";
    const rawTitle = colMap.titleCol >= 0 && colMap.titleCol < expandedCells.length ? expandedCells[colMap.titleCol].text : "";
    const rawAdjustment = colMap.adjustmentCol >= 0 && colMap.adjustmentCol < expandedCells.length ? expandedCells[colMap.adjustmentCol].text : "";

    // Skip rows where period, subject, and title are all empty
    if (!rawPeriod && !rawSubject && !rawTitle) continue;

    const normalizedRow = normalizeScheduleRow({
      rawDay: rowDay,
      rawDate: rowDate,
      rawPeriod,
      rawSubject,
      rawTitle,
      rawAdjustment,
      headingYear: scheduleMeta.headingYear,
      isDayMerged,
      isDateMerged,
      tableIndex: selectedTableIdx,
      rowIndex: rIdx
    });

    items.push(normalizedRow);
  }

  return {
    schedule: scheduleMeta,
    items,
    diagnostics: {
      selectedTableIdx,
      totalTables: tblMatches.length,
      rowsCount: selectedRawRows.length,
      itemsExtracted: items.length
    }
  };
}

module.exports = {
  extractScheduleHeadingMetadata,
  parseDocxSchedule
};
