"use strict";

const fs = require("fs");
const { normalizeScheduleRow } = require("./scheduleRowNormalizer");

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

  let doc;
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
    weekNumber: 1,
    startDate: "",
    endDate: "",
    headingYear: null
  };

  for (const line of allLines.slice(0, 20)) {
    const text = line.text;
    const wMatch = text.match(/(?:kế\s*hoạch\s*dạy\s*học\s*)?tuần\s*(\d+)/i);
    if (wMatch) {
      scheduleMeta.weekNumber = parseInt(wMatch[1], 10);
    }
    const dMatch = text.match(/(?:từ\s+ngày\s+)?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\s+đến\s+(?:hết\s+ngày\s+)?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)/i);
    if (dMatch) {
      const yearMatch = text.match(/\b(20\d{2})\b/);
      if (yearMatch) scheduleMeta.headingYear = parseInt(yearMatch[1], 10);
      const startParts = dMatch[1].match(/(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{4}))?/);
      const endParts = dMatch[2].match(/(\d{1,2})[\/\-](\d{1,2})(?:[\/\-](\d{4}))?/);
      if (startParts && endParts) {
        const yStart = startParts[3] ? parseInt(startParts[3], 10) : scheduleMeta.headingYear;
        const yEnd = endParts[3] ? parseInt(endParts[3], 10) : scheduleMeta.headingYear;
        if (yStart) scheduleMeta.startDate = `${yStart}-${String(startParts[2]).padStart(2, "0")}-${String(startParts[1]).padStart(2, "0")}`;
        if (yEnd) scheduleMeta.endDate = `${yEnd}-${String(endParts[2]).padStart(2, "0")}-${String(endParts[1]).padStart(2, "0")}`;
      }
    }
  }

  // 2. Extract schedule rows from text lines
  const items = [];
  let currentDay = "";
  let currentDate = "";

  for (let idx = 0; idx < allLines.length; idx++) {
    const line = allLines[idx];
    const text = line.text;

    // Check day / date marker
    const dayMatch = text.match(/^(thứ\s*[2-7]|thứ\s*[hai|ba|tư|năm|sáu|bảy]|chủ\s*nhật|hai|ba|tư|năm|sáu|bảy)(?:\s*\(?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\)?)?/i);
    if (dayMatch) {
      currentDay = dayMatch[1];
      if (dayMatch[2]) currentDate = dayMatch[2];
    }

    // Pattern for tabular row: Tiết [1-9] - Subject - Title
    const rowMatch = text.match(/(?:tiết\s*)?(\d+)\s*[|\-–—:]\s*([^|\-–—:]+)\s*[|\-–—:]\s*(.+)/i);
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
      normalized.parseConfidence = Math.min(normalized.parseConfidence, 0.70);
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
}

module.exports = {
  parsePdfSchedule
};
