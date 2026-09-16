"use strict";

const { normalizeLessonTitle } = require("../utils");

/**
 * Validates detected lesson catalog integrity before saving or returning.
 */
function validateLessonCatalog(lessons = [], pageCount = 0) {
  const fatalErrors = [];
  const warnings = [];

  if (!lessons || lessons.length === 0) {
    fatalErrors.push({
      code: "NO_LESSONS_DETECTED",
      message: "Không phát hiện được bài học nào trong giáo trình."
    });
    return {
      isValid: false,
      fatalErrors,
      warnings,
      stats: { totalLessons: 0, pageCount }
    };
  }

  const seenNumbers = new Map();
  const seenTitles = new Map();

  for (let i = 0; i < lessons.length; i++) {
    const lesson = lessons[i];
    const rawTitle = lesson.title !== undefined ? String(lesson.title).trim() : "";
    const normTitle = lesson.normalizedTitle || lesson.normalized_title || (rawTitle ? (normalizeLessonTitle(rawTitle) || rawTitle.toLowerCase().trim()) : "");

    // 1. EMPTY_TITLE check
    if (!rawTitle) {
      fatalErrors.push({
        code: "EMPTY_TITLE",
        message: `Bài học ở chỉ mục ${i} không có tiêu đề hợp lệ.`
      });
    }

    const start = lesson.start_page !== undefined ? lesson.start_page : lesson.startPage;
    const end = lesson.end_page !== undefined ? lesson.end_page : lesson.endPage;

    // 2. INVALID_PAGE_RANGE checks (Requirement 16: must be integer > 0)
    if (typeof start !== "number" || isNaN(start) || !Number.isInteger(start) || start < 1) {
      fatalErrors.push({
        code: "INVALID_PAGE_RANGE",
        message: `Bài '${rawTitle || i}' có start_page không hợp lệ: ${start}`
      });
    }

    if (typeof end !== "number" || isNaN(end) || !Number.isInteger(end) || end < start) {
      fatalErrors.push({
        code: "INVALID_PAGE_RANGE",
        message: `Bài '${rawTitle || i}' có end_page (${end}) nhỏ hơn start_page (${start}) hoặc không phải số nguyên`
      });
    }

    // 3. PAGE_OUT_OF_BOUNDS checks
    if (pageCount > 0) {
      if (typeof start === "number" && start > pageCount) {
        fatalErrors.push({
          code: "PAGE_OUT_OF_BOUNDS",
          message: `Bài '${rawTitle || i}' có start_page (${start}) vượt quá tổng số trang (${pageCount})`
        });
      }
      if (typeof end === "number" && end > pageCount) {
        fatalErrors.push({
          code: "PAGE_OUT_OF_BOUNDS",
          message: `Bài '${rawTitle || i}' có end_page (${end}) vượt quá tổng số trang (${pageCount})`
        });
      }
    }

    // 4. INVALID_CONFIDENCE check
    const conf = lesson.confidence;
    if (conf !== undefined && conf !== null) {
      if (typeof conf !== "number" || isNaN(conf) || conf < 0 || conf > 1) {
        fatalErrors.push({
          code: "INVALID_CONFIDENCE",
          message: `Bài '${rawTitle || i}' có độ tin cậy không hợp lệ: ${conf}`
        });
      } else if (conf < 0.60) {
        warnings.push({
          code: "LOW_CONFIDENCE",
          message: `Bài '${rawTitle || i}' có độ tin cậy thấp: ${conf}`
        });
      }
    }

    // 5. Evidence check (Requirement 17: fatal INVALID_EVIDENCE_PAGE)
    let evidenceObj = lesson.evidence;
    if (!evidenceObj && lesson.evidence_json) {
      try { evidenceObj = JSON.parse(lesson.evidence_json); } catch (_) {}
    }
    if (!evidenceObj) {
      warnings.push({
        code: "NO_EVIDENCE",
        message: `Bài '${rawTitle || i}' không có thông tin bằng chứng phát hiện.`
      });
    } else if (evidenceObj && typeof evidenceObj === "object") {
      const evPage = evidenceObj.pageNumber !== undefined ? evidenceObj.pageNumber : evidenceObj.page_number;
      if (evPage !== undefined && evPage !== null) {
        if (!Number.isInteger(evPage) || evPage < 1 || (pageCount > 0 && evPage > pageCount)) {
          fatalErrors.push({
            code: "INVALID_EVIDENCE_PAGE",
            message: `Bằng chứng bài '${rawTitle || i}' chỉ tới trang (${evPage}) không hợp lệ (phải là số nguyên 1..${pageCount || "max"}).`
          });
        }
      }
    }

    // 6. Duplicate check
    const lNum = lesson.lesson_number !== undefined ? lesson.lesson_number : lesson.lessonNumber;
    if (lNum !== undefined && lNum !== null) {
      if (seenNumbers.has(lNum)) {
        warnings.push({
          code: "DUPLICATE_LESSON",
          message: `Số bài '${lNum}' xuất hiện nhiều lần ('${seenNumbers.get(lNum)}' và '${rawTitle}')`
        });
      } else {
        seenNumbers.set(lNum, rawTitle);
      }
    }
    if (normTitle) {
      if (seenTitles.has(normTitle)) {
        warnings.push({
          code: "DUPLICATE_LESSON",
          message: `Tiêu đề bài '${rawTitle}' bị trùng lặp với bài trước đó.`
        });
      } else {
        seenTitles.set(normTitle, rawTitle);
      }
    }

    // 7. Ordering & Overlapping check (Requirement 15: start <= prevEnd)
    if (i > 0) {
      const prev = lessons[i - 1];
      const prevStart = prev.start_page !== undefined ? prev.start_page : prev.startPage;
      const prevEnd = prev.end_page !== undefined ? prev.end_page : prev.endPage;

      if (typeof start === "number" && typeof prevStart === "number" && start < prevStart) {
        warnings.push({
          code: "OUT_OF_ORDER",
          message: `Bài '${rawTitle}' (trang ${start}) xuất hiện trước bài '${prev.title}' (trang ${prevStart})`
        });
      }

      if (typeof start === "number" && typeof prevEnd === "number" && start <= prevEnd) {
        warnings.push({
          code: "OVERLAPPING_LESSONS",
          message: `Bài '${rawTitle}' (bắt đầu trang ${start}) chồng lấn với bài trước '${prev.title}' (kết thúc trang ${prevEnd})`
        });
      }
    }
  }

  return {
    isValid: fatalErrors.length === 0,
    fatalErrors,
    warnings,
    stats: {
      totalLessons: lessons.length,
      pageCount
    }
  };
}

module.exports = {
  validateLessonCatalog
};
