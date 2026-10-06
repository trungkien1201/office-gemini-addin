"use strict";

const { normalizeLessonTitle } = require("../utils");

const ROMAN_MAP = {
  i: 1, v: 5, x: 10, l: 50, c: 100, d: 500, m: 1000
};

function romanToInt(roman) {
  if (!roman || typeof roman !== "string") return null;
  const str = roman.toLowerCase().trim();
  if (!/^[ivxlcdm]+$/.test(str)) return null;
  let result = 0;
  for (let i = 0; i < str.length; i++) {
    const cur = ROMAN_MAP[str[i]];
    const next = ROMAN_MAP[str[i + 1]];
    if (next && cur < next) {
      result += next - cur;
      i++;
    } else {
      result += cur;
    }
  }
  return result > 0 ? result : null;
}

const FALSE_POSITIVE_NARRATIVE = /^(?:ở|như|xem|trong|về|tại|theo|sau|khi|làm|giải|chữa|chép|đối với|đọc lại|học sinh|hãy làm|các em làm)\s+/i;
const SUBSECTION_PATTERN = /^(?:đọc|viết|nói và nghe|luyện từ và câu|vận dụng|góc sáng tạo|khám phá|thực hành|trò chơi|ghi nhớ|câu hỏi|bài tập|luyện tập|ôn tập và tự đánh giá)(?:\s*[:\-–—.]|\s*$)/i;
const BOOK_NOISE_PATTERN = /^(?:mục lục|lời nói đầu|bảng tra cứu|hướng dẫn sử dụng|nhà xuất bản|bộ giáo dục|kết nối tri thức|chân trời sáng tạo|cánh diều|sách giáo khoa|trang\s*\d+)\b/i;

function isFalsePositiveHeading(line) {
  if (!line || typeof line !== "string") return true;
  const trimmed = line.trim();
  if (!trimmed || trimmed.length < 3) return true;
  if (FALSE_POSITIVE_NARRATIVE.test(trimmed)) return true;
  if (BOOK_NOISE_PATTERN.test(trimmed)) return true;
  if (/^bài\s*\d+\s*,/i.test(trimmed)) return true;
  return false;
}

function parseLessonHeading(line, nextLine = "") {
  if (!line || typeof line !== "string") return null;
  const trimmed = line.trim();
  if (isFalsePositiveHeading(trimmed)) return null;

  let match = trimmed.match(/^(?:bài|bai)\s+([0-9]+|[ivxlcdm]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$/i);
  let headingType = "lesson";
  let rawNum = null;
  let rawTitle = "";

  if (match) {
    rawNum = match[1];
    rawTitle = match[2].trim();
  } else {
    const standaloneMatch = trimmed.match(/^(?:bài|bai)\s+([0-9]+|[ivxlcdm]+)[:\-–—.]?$/i);
    if (standaloneMatch) {
      rawNum = standaloneMatch[1];
      if (nextLine && typeof nextLine === "string") {
        const nextTrimmed = nextLine.trim();
        if (!isFalsePositiveHeading(nextTrimmed) && !SUBSECTION_PATTERN.test(nextTrimmed)) {
          rawTitle = nextTrimmed;
        }
      }
    } else {
      const topicMatch = trimmed.match(/^(?:chủ đề|chu de)\s+([0-9]+|[ivxlcdm]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$/i);
      if (topicMatch) {
        headingType = "unit";
        rawNum = topicMatch[1];
        rawTitle = topicMatch[2].trim();
      } else {
        const periodMatch = trimmed.match(/^(?:tiết|tiet)\s+([0-9]+)(?:\s*[:\-–—.]\s*|\s+)(.*)$/i);
        if (periodMatch) {
          headingType = "period";
          rawNum = periodMatch[1];
          rawTitle = periodMatch[2].trim();
        }
      }
    }
  }

  if (!rawNum) return null;

  let lessonNumber = parseInt(rawNum, 10);
  if (isNaN(lessonNumber)) {
    lessonNumber = romanToInt(rawNum);
  }

  let cleanTitle = rawTitle.replace(/^[\s:\-–—.*#`_~]+/, "").replace(/[\s:\-–—.*#`_~]+$/, "").trim();
  if (!cleanTitle && headingType === "lesson") {
    cleanTitle = `Bài ${lessonNumber || rawNum}`;
  }

  const normalizedTitle = normalizeLessonTitle(cleanTitle);

  return {
    isHeading: true,
    headingType,
    lessonNumber: isNaN(lessonNumber) ? null : lessonNumber,
    rawNumber: rawNum,
    title: cleanTitle,
    normalizedTitle,
    rawHeading: trimmed
  };
}

module.exports = {
  romanToInt,
  isFalsePositiveHeading,
  parseLessonHeading,
  SUBSECTION_PATTERN,
  BOOK_NOISE_PATTERN
};
