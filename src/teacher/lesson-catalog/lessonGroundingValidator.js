"use strict";

const { normalizeSubjectName } = require("../utils");
const { validateLessonCatalog } = require("./lessonCatalogQa");

/**
 * Resolves book series ID for a subject based on profile configuration.
 * Priority:
 * 1. explicit context series if caller passed explicit override
 * 2. profile.subjectOverrides[canonicalSubject] (or normalized key match)
 * 3. profile.defaultBookSeriesId
 * 4. null (NO silent fallback)
 */
function resolveBookSeriesForSubject(profile, canonicalSubject, explicitSeriesId) {
  if (explicitSeriesId) return explicitSeriesId;
  if (!profile) return null;

  const overrides = profile.subjectOverrides || profile.subject_overrides;
  if (overrides && typeof overrides === "object") {
    if (canonicalSubject && overrides[canonicalSubject]) {
      return overrides[canonicalSubject];
    }
    const targetNorm = normalizeSubjectName(canonicalSubject || "").toLowerCase();
    for (const [key, seriesVal] of Object.entries(overrides)) {
      if (normalizeSubjectName(key).toLowerCase() === targetNorm) {
        return seriesVal;
      }
    }
  }

  const defaultSeries = profile.defaultBookSeriesId || profile.default_book_series_id || profile.book_series_id;
  return defaultSeries || null;
}

/**
 * Finds grounded indexed textbooks for given criteria with JS canonical subject matching.
 * Queries by bookSeriesId and grade (if specified), then performs JS-level canonical
 * subject matching so legacy textbook names (e.g. "TNXH", "T.Việt") match cleanly.
 */
function findGroundedTextbooks(db, { bookSeriesId, grade, canonicalSubject, requireIndexed = true } = {}) {
  if (!db) return [];
  const getBooks = (filter) => {
    if (typeof db.getTextbooks === "function") return db.getTextbooks(filter);
    if (typeof db.listTextbooks === "function") return db.listTextbooks(filter);
    return [];
  };

  const filter = {};
  if (bookSeriesId) filter.bookSeriesId = bookSeriesId;
  if (grade !== undefined && grade !== null && grade !== "") {
    filter.grade = Number(grade);
  }

  const allBooks = getBooks(filter);
  const targetCanonical = canonicalSubject ? normalizeSubjectName(canonicalSubject) : null;

  return allBooks.filter(b => {
    if (requireIndexed && b.index_status !== "indexed") return false;
    if (bookSeriesId && b.book_series_id !== bookSeriesId) return false;
    if (grade !== undefined && grade !== null && grade !== "" && Number(b.grade) !== Number(grade)) return false;
    if (targetCanonical) {
      const tbCanonical = normalizeSubjectName(b.subject);
      if (tbCanonical !== targetCanonical) return false;
    }
    return true;
  });
}

/**
 * Resolves the target grade for a schedule item and context.
 * Priority:
 * 1. explicit context grade
 * 2. schedule item grade
 * 3. schedule grade
 * 4. profile defaultGrade
 * 5. null
 * Validates integer 1..12.
 */
function resolveTargetGrade({ scheduleItem, schedule, profile, explicitGrade } = {}) {
  let raw = explicitGrade;
  if (raw === undefined || raw === null || raw === "") {
    raw = scheduleItem && (scheduleItem.grade !== undefined && scheduleItem.grade !== null ? scheduleItem.grade : undefined);
  }
  if (raw === undefined || raw === null || raw === "") {
    raw = schedule && (schedule.grade !== undefined && schedule.grade !== null ? schedule.grade : schedule.default_grade);
  }
  if (raw === undefined || raw === null || raw === "") {
    raw = profile && (profile.defaultGrade !== undefined && profile.defaultGrade !== null ? profile.defaultGrade : profile.default_grade);
  }

  if (raw === undefined || raw === null || raw === "") {
    return null;
  }

  let g = Number(raw);
  if ((isNaN(g) || !Number.isInteger(g) || g < 1 || g > 12) && typeof raw === "string") {
    const match = raw.match(/\d+/);
    if (match) {
      g = Number(match[0]);
    }
  }

  if (!Number.isInteger(g) || g < 1 || g > 12) {
    return null;
  }
  return g;
}

/**
 * Shared validator for lesson grounding invariants across Auto Match, Manual Match,
 * and Preserved Manual Match.
 */
function validateLessonGrounding(db, targetArg = {}) {
  const options = (typeof targetArg === "string")
    ? { lessonId: targetArg }
    : (targetArg && targetArg.textbook_id ? { lesson: targetArg, lessonId: targetArg.id } : (targetArg || {}));

  const {
    scheduleItem = {},
    lesson = null,
    lessonId = null,
    profile = null,
    explicitSeriesId = null,
    explicitGrade = null
  } = options;

  const targetProfile = profile !== undefined && profile !== null
    ? profile
    : ((db && typeof db.getTeachingProfile === "function") ? db.getTeachingProfile() : null) || {};

  // 1. Resolve lesson
  let targetLesson = (lesson && typeof lesson === "object") ? lesson : null;
  const targetId = lessonId || (lesson && typeof lesson === "object" ? lesson.id : (typeof lesson === "string" ? lesson : null));
  if (!targetLesson && targetId && db) {
    targetLesson = db.getCatalogLesson(targetId);
  }

  if (!targetLesson) {
    return {
      valid: false,
      code: "LESSON_NOT_FOUND",
      reason: "Không tìm thấy bài học trong catalog.",
      lesson: null,
      textbook: null,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: null
    };
  }

  if (targetLesson.status === "rejected") {
    return {
      valid: false,
      code: "LESSON_REJECTED",
      reason: "Không thể khớp bài học đã bị từ chối.",
      lesson: targetLesson,
      textbook: null,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: null
    };
  }

  // 2. Resolve textbook
  const tbId = targetLesson.textbook_id;
  const textbook = db ? db.getTextbook(tbId) : null;
  if (!textbook) {
    return {
      valid: false,
      code: "TEXTBOOK_NOT_FOUND",
      reason: "Không tìm thấy sách giáo khoa của bài học.",
      lesson: targetLesson,
      textbook: null,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: null
    };
  }

  if (textbook.index_status !== "indexed") {
    return {
      valid: false,
      code: "TEXTBOOK_NOT_INDEXED",
      reason: "Sách giáo khoa chưa hoàn tất lập chỉ mục.",
      lesson: targetLesson,
      textbook,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: textbook.index_revision || 0
    };
  }

  const tbRev = Number(textbook.index_revision || 0);
  const lRev = Number(targetLesson.textbook_index_revision || 0);
  if (lRev !== tbRev) {
    return {
      valid: false,
      code: "CATALOG_STALE",
      reason: "Bài học thuộc phiên bản chỉ mục cũ của sách giáo khoa.",
      lesson: targetLesson,
      textbook,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: tbRev
    };
  }

  // Check if current usable catalog has fatal QA errors
  if (db && typeof db.getCatalogLessons === "function") {
    const allLessons = db.getCatalogLessons(textbook.id);
    const usable = allLessons.filter(l => Number(l.textbook_index_revision || 0) === tbRev && l.status !== "rejected");
    if (usable.length > 0) {
      const catQa = validateLessonCatalog(usable, textbook.page_count || 100);
      if (!catQa.isValid) {
        return {
          valid: false,
          code: "CATALOG_QA_FAILED",
          reason: "Danh mục bài học của sách giáo khoa có lỗi kiểm định nghiêm trọng (QA fatal).",
          lesson: targetLesson,
          textbook,
          canonicalSubject: null,
          grade: null,
          bookSeriesId: null,
          currentRevision: tbRev
        };
      }
    }
  }

  // 3. Resolve target grade
  let schedule = null;
  if (scheduleItem && scheduleItem.schedule_id && db) {
    schedule = db.getSchedule(scheduleItem.schedule_id);
  }
  const targetGrade = resolveTargetGrade({
    scheduleItem,
    schedule,
    profile: targetProfile,
    explicitGrade
  });

  if (targetGrade === null) {
    return {
      valid: false,
      code: "GRADE_NOT_CONFIGURED",
      reason: "Khối lớp chưa được cấu hình hoặc không hợp lệ (1..12).",
      lesson: targetLesson,
      textbook,
      canonicalSubject: null,
      grade: null,
      bookSeriesId: null,
      currentRevision: tbRev
    };
  }

  if (Number(textbook.grade) !== targetGrade) {
    return {
      valid: false,
      code: "LESSON_GRADE_MISMATCH",
      reason: `Khối lớp của sách (${textbook.grade}) không khớp với khối lớp yêu cầu (${targetGrade}).`,
      lesson: targetLesson,
      textbook,
      canonicalSubject: null,
      grade: targetGrade,
      bookSeriesId: null,
      currentRevision: tbRev
    };
  }

  // 4. Canonical subject matching
  const canonicalScheduleSubj = normalizeSubjectName(scheduleItem ? scheduleItem.subject : "");
  const canonicalTbSubj = normalizeSubjectName(textbook.subject);

  if (canonicalScheduleSubj && canonicalTbSubj && canonicalScheduleSubj !== canonicalTbSubj) {
    return {
      valid: false,
      code: "LESSON_SUBJECT_MISMATCH",
      reason: `Môn học của sách (${textbook.subject}) không khớp với môn học của tiết (${scheduleItem.subject}).`,
      lesson: targetLesson,
      textbook,
      canonicalSubject: canonicalScheduleSubj,
      grade: targetGrade,
      bookSeriesId: null,
      currentRevision: tbRev
    };
  }

  // 5. Resolve target book series
  const canonicalSubject = canonicalScheduleSubj || canonicalTbSubj;
  const targetBookSeries = resolveBookSeriesForSubject(targetProfile, canonicalSubject, explicitSeriesId);

  if (!targetBookSeries) {
    return {
      valid: false,
      code: "BOOK_SERIES_NOT_CONFIGURED",
      reason: "Chưa cấu hình bộ sách cho môn học.",
      lesson: targetLesson,
      textbook,
      canonicalSubject,
      grade: targetGrade,
      bookSeriesId: null,
      currentRevision: tbRev
    };
  }

  if (textbook.book_series_id !== targetBookSeries) {
    return {
      valid: false,
      code: "LESSON_BOOK_SERIES_MISMATCH",
      reason: `Bộ sách của giáo trình (${textbook.book_series_id}) không khớp với bộ sách yêu cầu (${targetBookSeries}).`,
      lesson: targetLesson,
      textbook,
      canonicalSubject,
      grade: targetGrade,
      bookSeriesId: targetBookSeries,
      currentRevision: tbRev
    };
  }

  return {
    valid: true,
    code: null,
    reason: null,
    lesson: targetLesson,
    textbook,
    canonicalSubject,
    grade: targetGrade,
    bookSeriesId: targetBookSeries,
    currentRevision: tbRev
  };
}

module.exports = {
  resolveBookSeriesForSubject,
  findGroundedTextbooks,
  resolveTargetGrade,
  validateLessonGrounding
};
