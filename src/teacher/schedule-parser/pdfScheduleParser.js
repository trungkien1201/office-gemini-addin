"use strict";

const fs = require("fs");
const { normalizeScheduleRow, setParseConfidence, isValidCalendarDate } = require("./scheduleRowNormalizer");

function pad2(n) {
  return String(n).padStart(2, "0");
}

async function getPdfJs() {
  return await import("pdfjs-dist/legacy/build/pdf.mjs");
}

/**
 * Baseline PDF schedule parser reusing pdfjs-dist.
 */
async function parsePdfSchedule(bufOrPath, options = {}) {
  let buf = bufOrPath;
  if (typeof bufOrPath === "string") {
    buf = fs.readFileSync(bufOrPath);
  }

  let doc = null;
  try {
    try {
      const pdfjsLib = await getPdfJs();
      const uint8Array = new Uint8Array(buf);
      doc = await pdfjsLib.getDocument({ data: uint8Array }).promise;
    } catch (err) {
      const error = new Error("Tệp PDF không hợp lệ hoặc bị hỏng: " + err.message);
      error.code = "PDF_PARSE_FAILED";
      throw error;
    }

    const numPages = doc.numPages;
    const allLines = [];
    let totalTextLength = 0;

    for (let p = 1; p <= numPages; p++) {
      const page = await doc.getPage(p);
      const content = await page.getTextContent();
      const items = content.items || [];

      // Group items by line Y coordinate
      const lineMap = new Map();
      for (const item of items) {
        const str = item.str || "";
        totalTextLength += str.length;
        const y = Math.round(item.transform[5]);
        if (!lineMap.has(y)) {
          lineMap.set(y, []);
        }
        lineMap.get(y).push(item);
      }

      // Sort lines by Y descending (top to bottom)
      const sortedY = [...lineMap.keys()].sort((a, b) => b - a);
      for (const y of sortedY) {
        const lineItems = lineMap.get(y).sort((a, b) => a.transform[4] - b.transform[4]);
        const lineText = lineItems.map(i => i.str).join(" ").trim();
        if (lineText) {
          allLines.push({ text: lineText, pageNumber: p });
        }
      }
    }

    // Section XXXIII: Scanned PDF without usable text -> SCHEDULE_OCR_REQUIRED
    if (totalTextLength < 50) {
      const error = new Error("Tệp PDF không có văn bản hoặc là bản quét, cần OCR để đọc thời khóa biểu.");
      error.code = "SCHEDULE_OCR_REQUIRED";
      throw error;
    }

    // 1. Extract metadata from lines
    const scheduleMeta = {
      weekNumber: null,
      startDate: "",
      endDate: "",
      headingYear: null,
      warnings: []
    };

    for (const line of allLines.slice(0, 20)) {
      const text = line.text;
      const wMatch = text.match(/(?:kế\s*hoạch\s*dạy\s*học\s*|ke\s*hoach\s*day\s*hoc\s*)?(?:tuần|tuan)\s*(\d+)/i);
      if (wMatch) {
        const num = parseInt(wMatch[1], 10);
        if (num >= 1 && num <= 60) {
          scheduleMeta.weekNumber = num;
        }
      }
      const dMatch = text.match(/(?:từ|tu)?\s*(?:ngày|ngay)?\s*(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)\s+(?:đến|den)\s+(?:hết\s+ngày\s+|het\s+ngay\s+)?(\d{1,2}[\/\-\.]\d{1,2}(?:[\/\-\.]\d{4})?)/i);
      if (dMatch) {
        const yearMatch = text.match(/\b(20\d{2})\b/);
        if (yearMatch) scheduleMeta.headingYear = parseInt(yearMatch[1], 10);
        const startParts = dMatch[1].match(/(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{4}))?/);
        const endParts = dMatch[2].match(/(\d{1,2})[\/\-\.](\d{1,2})(?:[\/\-\.](\d{4}))?/);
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
              scheduleMeta.startDate = "";
              scheduleMeta.endDate = "";
              scheduleMeta.warnings.push({
                code: "INVALID_SCHEDULE_DATE_RANGE",
                message: `Khoảng thời gian trong tiêu đề không hợp lệ theo lịch.`
              });
            }
          } else {
            scheduleMeta.startDate = "";
            scheduleMeta.endDate = "";
          }
        }
      }
    }

    // 2. Extract schedule rows from text lines
    const items = [];
    let currentDay = "";
    let currentDate = "";
    let inScheduleContext = false;

    for (let idx = 0; idx < allLines.length; idx++) {
      const line = allLines[idx];
      const text = line.text;
      const trimmed = text.trim();

      // Check if entering schedule context
      if (/(?:kế\s*hoạch\s*dạy\s*học|ke\s*hoach\s*day\s*hoc|thời\s*khóa\s*biểu|thoi\s*khoa\s*bieu|lịch\s*báo\s*giảng|lich\s*bao\s*giang|tuần\s*\d+|tuan\s*\d+)/i.test(trimmed)) {
        inScheduleContext = true;
      }

      // Stop scanning if entering detailed lesson plan section
      if (items.length > 0) {
        if (/^(?:kế\s*hoạch\s*bài\s*dạy|ke\s*hoach\s*bai\s*day|bài\s*soạn|bai\s*soan|bài\s*dạy\s*chi\s*tiết|bai\s*day\s*chi\s*tiet|giáo\s*án\s*chi\s*tiết|giao\s*an\s*chi\s*tiet)\b/i.test(trimmed) && !/(?:tuần|tuan)\s*\d+/i.test(trimmed)) {
          break;
        }
        if (/^(?:hoạt\s*động\s*của\s*giáo\s*viên|hoat\s*dong\s*cua\s*giao\s*vien|hoạt\s*động\s*dạy\s*học|hoat\s*dong\s*day\s*hoc|tiến\s*trình\s*dạy\s*học|tien\s*trinh\s*day\s*hoc)\b/i.test(trimmed)) {
          break;
        }
      }

      // Check day / date marker (supports accented and unaccented Vietnamese)
      const dayMatch = text.match(/^((?:(?:thứ|thu)\s+(?:hai|ba|tư|tu|năm|nam|sáu|sau|bảy|bay|[2-7])|(?:thứ|thu)\s*[2-7]|chủ\s*nhật|chu\s*nhat|cn|hai|ba|tư|tu|năm|nam|sáu|sau|bảy|bay))(?:\s*\(?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\)?)?/i);
      if (dayMatch) {
        inScheduleContext = true;
        currentDay = dayMatch[1].trim();
        if (dayMatch[2]) currentDate = dayMatch[2].trim();
      }

      // Preamble guard: Do not parse lines before schedule context is recognized
      if (!inScheduleContext) {
        continue;
      }

      // Pattern for tabular row: Tiết [1-9] - Subject - Title
      const rowMatch = text.match(/(?:(?:tiết|tiet)\s*)?(\d+)\s*[|\-–—:]\s*([^|\-–—:]+)\s*[|\-–—:]\s*(.+)/i);
      if (rowMatch) {
        const rawPeriod = rowMatch[1];
        const rawSubject = rowMatch[2].trim();
        const rawTitle = rowMatch[3].trim();

        const normalized = normalizeScheduleRow({
          rawDay: currentDay,
          rawDate: currentDate,
          rawPeriod,
          rawSubject,
          rawTitle,
          headingYear: scheduleMeta.headingYear,
          tableIndex: 0,
          rowIndex: idx
        });

        // Section XXXII: PDF confidence baseline is lower (0.70)
        setParseConfidence(normalized, Math.min(normalized.parseConfidence !== undefined ? normalized.parseConfidence : 1.0, 0.70));
        items.push(normalized);
      }
    }

    if (items.length === 0) {
      const error = new Error("Không thể bóc tách tiết dạy nào từ tệp PDF thời khóa biểu.");
      error.code = "NO_SCHEDULE_ITEMS";
      throw error;
    }

    return {
      schedule: scheduleMeta,
      items,
      diagnostics: {
        pdfPages: numPages,
        totalLines: allLines.length,
        itemsExtracted: items.length
      }
    };
  } finally {
    if (doc && typeof doc.destroy === "function") {
      try {
        await doc.destroy();
      } catch (_) {}
    }
  }
}

module.exports = {
  parsePdfSchedule
};
