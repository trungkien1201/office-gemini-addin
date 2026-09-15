"use strict";

const { normalizeSubjectName, extractLessonPartAndTitle } = require("../utils");
const { scoreLessonMatch } = require("./lessonMatchScorer");

const AUTO_MATCH_THRESHOLD = 0.90;
const REVIEW_THRESHOLD = 0.75;
const AMBIGUITY_MARGIN = 0.05;

const SPECIALIST_SUBJECTS = new Set([
  "tiếng anh",
  "âm nhạc",
  "mĩ thuật",
  "tin học",
  "giáo dục thể chất"
]);

/**
 * Checks if a subject is a specialist subject.
 */
function isSpecialistSubject(subject) {
  if (!subject || typeof subject !== "string") return false;
  const norm = normalizeSubjectName(subject).toLowerCase();
  return SPECIALIST_SUBJECTS.has(norm);
}

/**
 * Resolves a single schedule item against the indexed textbook library.
 */
function resolveLesson(db, scheduleItem = {}, context = {}) {
  const subject = scheduleItem.subject || "";
  const canonicalSubject = normalizeSubjectName(subject);
  const rawGrade = scheduleItem.grade || context.grade || (context.profile && (context.profile.defaultGrade || context.profile.default_grade));
  const grade = Number(rawGrade || 3);
  const seriesId = context.seriesId || (context.profile && (context.profile.defaultBookSeriesId || context.profile.default_book_series_id || context.profile.book_series_id)) || "ket-noi-tri-thuc";

  const getBooks = (filter) => {
    if (typeof db.getTextbooks === "function") return db.getTextbooks(filter);
    if (typeof db.listTextbooks === "function") return db.listTextbooks(filter);
    return [];
  };

  // Check specialist subject skip
  if (isSpecialistSubject(canonicalSubject)) {
    // Check if there is an indexed textbook specifically for this specialist subject
    const specialistBooks = getBooks({
      subject: canonicalSubject,
      grade,
      bookSeriesId: seriesId || undefined
    }).filter(b => b.index_status === "indexed");

    if (specialistBooks.length === 0) {
      return {
        matched: false,
        reason: "SPECIALIST_SUBJECT_SKIPPED",
        isSpecialist: true,
        matchMethod: "specialist_skip",
        requiresConfirmation: false,
        subject,
        canonicalSubject,
        candidates: []
      };
    }
  }

  // Find candidate textbooks strictly matching series, grade, canonicalSubject
  const textbooks = getBooks({
    subject: canonicalSubject,
    grade,
    bookSeriesId: seriesId || undefined
  }).filter(b => b.index_status === "indexed");

  if (textbooks.length === 0) {
    return {
      matched: false,
      reason: "NO_INDEXED_TEXTBOOK",
      isSpecialist: false,
      matchMethod: "none",
      requiresConfirmation: true,
      subject,
      canonicalSubject,
      candidates: []
    };
  }

  // Multi-volume preference based on week_number
  const weekNumber = Number(scheduleItem.week_number || scheduleItem.weekNumber || 0);
  if (textbooks.length > 1 && weekNumber > 0) {
    textbooks.sort((a, b) => {
      const aVol = String(a.volume || a.title || "").toLowerCase();
      const bVol = String(b.volume || b.title || "").toLowerCase();
      const aIsVol1 = aVol.includes("1") || aVol.includes("tập 1");
      const aIsVol2 = aVol.includes("2") || aVol.includes("tập 2");
      const bIsVol1 = bVol.includes("1") || bVol.includes("tập 1");
      const bIsVol2 = bVol.includes("2") || bVol.includes("tập 2");

      if (weekNumber <= 18) {
        if (aIsVol1 && !bIsVol1) return -1;
        if (!aIsVol1 && bIsVol1) return 1;
      } else {
        if (aIsVol2 && !bIsVol2) return -1;
        if (!aIsVol2 && bIsVol2) return 1;
      }
      return 0;
    });
  }

  // Gather all catalog lessons across candidate textbooks
  const scoredCandidates = [];
  const rawTitle = scheduleItem.lesson_title || scheduleItem.lesson_name || scheduleItem.lessonName || scheduleItem.title || "";
  const extracted = extractLessonPartAndTitle(rawTitle);
  const lessonPart = scheduleItem.lesson_part || scheduleItem.lessonPart || scheduleItem.period_label || scheduleItem.periodLabel || extracted.lessonPart || "";
  const lessonNum = scheduleItem.lesson_number || scheduleItem.lessonNumber;

  for (const tb of textbooks) {
    const lessons = db.getCatalogLessons(tb.id);
    const tbRev = tb.index_revision || 0;

    for (const l of lessons) {
      const isStale = (tbRev > 0 && l.textbook_index_revision !== undefined && l.textbook_index_revision !== tbRev);
      const { score, components } = scoreLessonMatch({
        lessonName: rawTitle,
        title: rawTitle,
        lesson_title: rawTitle,
        lessonPart,
        lesson_part: lessonPart,
        period_label: lessonPart,
        lessonNumber: lessonNum,
        lesson_number: lessonNum
      }, l);

      scoredCandidates.push({
        textbook: {
          id: tb.id,
          code: tb.code,
          title: tb.title,
          volume: tb.volume,
          indexRevision: tbRev
        },
        lesson: l,
        score,
        isStale,
        components
      });
    }
  }

  scoredCandidates.sort((a, b) => b.score - a.score);

  if (scoredCandidates.length === 0) {
    return {
      matched: false,
      reason: "NO_CATALOG_LESSONS",
      matchMethod: "none",
      requiresConfirmation: true,
      subject,
      canonicalSubject,
      candidates: []
    };
  }

  const top1 = scoredCandidates[0];
  const top2 = scoredCandidates[1] || null;

  // Stale catalog check
  if (top1.isStale) {
    return {
      matched: false,
      reason: "CATALOG_STALE",
      matchMethod: "stale_catalog",
      requiresConfirmation: true,
      textbook: top1.textbook,
      candidates: scoredCandidates.slice(0, 5)
    };
  }

  const isScoreHigh = top1.score >= AUTO_MATCH_THRESHOLD;
  const isAmbiguous = top2 && isScoreHigh && (top1.score - top2.score < AMBIGUITY_MARGIN);

  let matched = false;
  let requiresConfirmation = true;
  let matchMethod = "none";

  if (isScoreHigh && !isAmbiguous) {
    matched = true;
    requiresConfirmation = false;
    matchMethod = "auto";
  } else if (top1.score >= REVIEW_THRESHOLD) {
    matched = false;
    requiresConfirmation = true;
    matchMethod = isScoreHigh ? "ambiguous_high" : "fuzzy_review";
  }

  return {
    matched,
    lessonId: matched ? top1.lesson.id : null,
    lessonTitle: top1.lesson.title,
    confidence: top1.score,
    matchMethod,
    requiresConfirmation,
    textbook: top1.textbook,
    pages: {
      start: top1.lesson.start_page,
      end: top1.lesson.end_page,
      type: "pdf"
    },
    candidates: scoredCandidates.slice(0, 5).map(c => ({
      lessonId: c.lesson.id,
      title: c.lesson.title,
      textbookId: c.textbook.id,
      textbookTitle: c.textbook.title,
      startPage: c.lesson.start_page,
      endPage: c.lesson.end_page,
      score: c.score,
      status: c.lesson.status
    })),
    sourceReferences: [
      {
        textbookId: top1.textbook.id,
        textbookTitle: top1.textbook.title,
        pages: `PDF ${top1.lesson.start_page}–${top1.lesson.end_page}`
      }
    ]
  };
}

/**
 * Resolves lessons for all items in a teaching schedule.
 */
function resolveScheduleLessons(db, scheduleId, options = {}) {
  const items = db.getScheduleItems(scheduleId);
  const schedule = db.getSchedule(scheduleId);
  const profile = (typeof db.getTeachingProfile === "function" ? db.getTeachingProfile() : (typeof db.getActiveProfile === "function" ? db.getActiveProfile() : null));
  const seriesId = options.seriesId || (profile && (profile.defaultBookSeriesId || profile.default_book_series_id || profile.book_series_id)) || null;

  const context = {
    seriesId,
    profile,
    grade: options.grade || (schedule ? (schedule.grade || schedule.default_grade) : null) || (profile ? (profile.defaultGrade || profile.default_grade) : null) || 3
  };

  const results = [];
  let matchedCount = 0;
  let reviewCount = 0;
  let unmatchedCount = 0;
  let specialistSkippedCount = 0;

  for (const item of items) {
    const res = resolveLesson(db, item, context);
    results.push({ itemId: item.id, ...res });

    if (res.matched && !res.requiresConfirmation) {
      matchedCount++;
      db.updateScheduleItem(item.id, {
        matched_lesson_id: res.lessonId,
        match_method: res.matchMethod,
        match_candidates_json: JSON.stringify(res.candidates)
      });
    } else if (res.isSpecialist) {
      specialistSkippedCount++;
      db.updateScheduleItem(item.id, {
        matched_lesson_id: null,
        match_method: "specialist_skip",
        match_candidates_json: "[]"
      });
    } else {
      if (res.requiresConfirmation && res.confidence >= REVIEW_THRESHOLD) {
        reviewCount++;
      } else {
        unmatchedCount++;
      }
      db.updateScheduleItem(item.id, {
        matched_lesson_id: null,
        match_method: res.matchMethod,
        match_candidates_json: JSON.stringify(res.candidates || [])
      });
    }
  }

  return {
    total: items.length,
    matchedCount,
    reviewCount,
    unmatchedCount,
    specialistSkippedCount,
    results
  };
}

module.exports = {
  AUTO_MATCH_THRESHOLD,
  REVIEW_THRESHOLD,
  AMBIGUITY_MARGIN,
  isSpecialistSubject,
  resolveLesson,
  resolveScheduleLessons
};
