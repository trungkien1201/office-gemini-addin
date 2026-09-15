"use strict";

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

  for (let i = 0; i < lessons.length; i++) {
    const lesson = lessons[i];
    const start = lesson.start_page !== undefined ? lesson.start_page : lesson.startPage;
    const end = lesson.end_page !== undefined ? lesson.end_page : lesson.endPage;

    if (typeof start !== "number" || start < 1) {
      fatalErrors.push({
        code: "INVALID_START_PAGE",
        message: `Bài '${lesson.title}' có start_page không hợp lệ: ${start}`
      });
    }

    if (pageCount > 0 && typeof end === "number" && end > pageCount) {
      fatalErrors.push({
        code: "PAGE_OUT_OF_BOUNDS",
        message: `Bài '${lesson.title}' có end_page (${end}) vượt quá tổng số trang (${pageCount})`
      });
    }

    if (typeof start === "number" && typeof end === "number" && end < start) {
      fatalErrors.push({
        code: "INVALID_PAGE_RANGE",
        message: `Bài '${lesson.title}' có end_page (${end}) nhỏ hơn start_page (${start})`
      });
    }

    if (i > 0) {
      const prev = lessons[i - 1];
      const prevStart = prev.start_page !== undefined ? prev.start_page : prev.startPage;
      if (typeof start === "number" && typeof prevStart === "number" && start < prevStart) {
        warnings.push({
          code: "OUT_OF_ORDER",
          message: `Bài '${lesson.title}' (trang ${start}) xuất hiện trước bài '${prev.title}' (trang ${prevStart})`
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
