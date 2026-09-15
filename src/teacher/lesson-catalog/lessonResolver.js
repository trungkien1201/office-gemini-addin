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
 * Checks if a subject is known as a specialist subject (UX hint only).
 */
function isSpecialistSubject(subject) {
  if (!subject || typeof subject !== "string") return false;
  const norm = normalizeSubjectName(subject).toLowerCase();
  return SPECIALIST_SUBJECTS.has(norm);
}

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
 * Resolves a single schedule item against the indexed textbook library.
 */
function resolveLesson(db, scheduleItem = {}, context = {}) {
  const subject = scheduleItem.subject || "";
  const canonicalSubject = normalizeSubjectName(subject);

  // Requirement 3 & 4: Skip rule based on schedule item (NOT subject name)
  const teacherType = scheduleItem.teacher_type || scheduleItem.teacherType || "homeroom";
  const shouldGenerate = scheduleItem.should_generate !== undefined
    ? Boolean(scheduleItem.should_generate)
    : (scheduleItem.shouldGenerate !== undefined ? Boolean(scheduleItem.shouldGenerate) : true);

  if (teacherType === "specialist" || !shouldGenerate) {
    return {
      matched: false,
      isSkipped: true,
      reason: "SCHEDULE_ITEM_SKIPPED",
      requiresConfirmation: false,
      subject,
      canonicalSubject,
      candidates: []
    };
  }

  // Requirement 1 & 2: Book series resolution without hardcoded fallback
  const seriesId = resolveBookSeriesForSubject(context.profile, canonicalSubject, context.seriesId);
  if (!seriesId) {
    return {
      matched: false,
      reason: "BOOK_SERIES_NOT_CONFIGURED",
      requiresConfirmation: true,
      subject,
      canonicalSubject,
      candidates: []
    };
  }

  const rawGrade = scheduleItem.grade || context.grade || (context.profile && (context.profile.defaultGrade || context.profile.default_grade));
  const grade = Number(rawGrade || 3);

  const getBooks = (filter) => {
    if (typeof db.getTextbooks === "function") return db.getTextbooks(filter);
    if (typeof db.listTextbooks === "function") return db.listTextbooks(filter);
    return [];
  };

  // Find candidate textbooks strictly matching series, grade, canonicalSubject
  const textbooks = getBooks({
    subject: canonicalSubject,
    grade,
    bookSeriesId: seriesId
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

  // Gather catalog lessons across candidate textbooks, splitting current vs stale revision
  const currentRevisionCandidates = [];
  const staleCandidates = [];
  const rawTitle = scheduleItem.lesson_title || scheduleItem.lesson_name || scheduleItem.lessonName || scheduleItem.title || "";
  const extracted = extractLessonPartAndTitle(rawTitle);
  const lessonPart = scheduleItem.lesson_part || scheduleItem.lessonPart || scheduleItem.period_label || scheduleItem.periodLabel || extracted.lessonPart || "";
  const lessonNum = scheduleItem.lesson_number || scheduleItem.lessonNumber;

  for (const tb of textbooks) {
    const lessons = db.getCatalogLessons(tb.id);
    const tbRev = tb.index_revision || 0;

    for (const l of lessons) {
      // Requirement 23: Rejected catalog entries never resolve
      if (l.status === "rejected") continue;

      const lRev = l.textbook_index_revision !== undefined ? Number(l.textbook_index_revision) : 0;
      const isStale = (tbRev > 0 && lRev !== tbRev);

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

      const candidateObj = {
        textbook: {
          id: tb.id,
          code: tb.code,
          title: tb.title,
          volume: tb.volume,
          bookSeriesId: tb.book_series_id,
          indexRevision: tbRev
        },
        lesson: l,
        score,
        isStale,
        components
      };

      if (isStale) {
        staleCandidates.push(candidateObj);
      } else {
        currentRevisionCandidates.push(candidateObj);
      }
    }
  }

  // Requirement 15 & 24: If no current revision candidates exist but stale candidates do exist -> CATALOG_STALE
  if (currentRevisionCandidates.length === 0 && staleCandidates.length > 0) {
    staleCandidates.sort((a, b) => b.score - a.score);
    const topStale = staleCandidates[0];
    return {
      matched: false,
      reason: "CATALOG_STALE",
      matchMethod: "stale_catalog",
      requiresConfirmation: true,
      textbook: topStale.textbook,
      candidates: staleCandidates.slice(0, 5).map(c => ({
        lessonId: c.lesson.id,
        title: c.lesson.title,
        textbookId: c.textbook.id,
        textbookTitle: c.textbook.title,
        startPage: c.lesson.start_page,
        endPage: c.lesson.end_page,
        score: c.score,
        status: c.lesson.status,
        isStale: true
      }))
    };
  }

  if (currentRevisionCandidates.length === 0) {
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

  // Resolve ONLY on currentRevisionCandidates!
  currentRevisionCandidates.sort((a, b) => b.score - a.score);

  const top1 = currentRevisionCandidates[0];
  const top2 = currentRevisionCandidates[1] || null;

  const isScoreHigh = top1.score >= AUTO_MATCH_THRESHOLD;
  const isAmbiguous = Boolean(top2 && isScoreHigh && (top1.score - top2.score < AMBIGUITY_MARGIN));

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
    isAmbiguous,
    textbook: top1.textbook,
    pages: {
      start: top1.lesson.start_page,
      end: top1.lesson.end_page,
      type: "pdf"
    },
    candidates: currentRevisionCandidates.slice(0, 5).map(c => ({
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

  const context = {
    seriesId: options.seriesId || null,
    profile,
    grade: options.grade || (schedule ? (schedule.grade || schedule.default_grade) : null) || (profile ? (profile.defaultGrade || profile.default_grade) : null) || 3
  };

  const results = [];
  let matchedCount = 0;
  let reviewCount = 0;
  let unmatchedCount = 0;
  let skippedCount = 0;

  for (const item of items) {
    const teacherType = item.teacher_type || item.teacherType || "homeroom";
    const shouldGenerate = item.should_generate !== undefined
      ? Boolean(item.should_generate)
      : (item.shouldGenerate !== undefined ? Boolean(item.shouldGenerate) : true);

    // Requirement 3 & 5: Check skip upfront
    if (teacherType === "specialist" || !shouldGenerate) {
      skippedCount++;
      results.push({
        itemId: item.id,
        matched: false,
        isSkipped: true,
        reason: "SCHEDULE_ITEM_SKIPPED",
        requiresConfirmation: false,
        candidates: []
      });
      db.updateScheduleItem(item.id, {
        matched_lesson_id: null,
        match_method: "specialist_skip",
        match_confidence: 0,
        match_candidates_json: "[]"
      });
      continue;
    }

    // Requirement 28 & 29: Protect manual confirmed match across bulk resolve unless force: true
    if (!options.force && (item.match_method === "manual_confirmed" || item.matchMethod === "manual_confirmed") && item.matched_lesson_id) {
      const existingLesson = db.getCatalogLesson(item.matched_lesson_id);
      if (existingLesson) {
        matchedCount++;
        results.push({
          itemId: item.id,
          matched: true,
          lessonId: item.matched_lesson_id,
          lessonTitle: existingLesson.title,
          confidence: 1.0,
          matchMethod: "manual_confirmed",
          requiresConfirmation: false,
          isManualPreserved: true,
          pages: {
            start: existingLesson.start_page,
            end: existingLesson.end_page,
            type: "pdf"
          },
          candidates: []
        });
        continue;
      }
    }

    // Resolve eligible item
    const res = resolveLesson(db, item, context);
    results.push({ itemId: item.id, ...res });

    if (res.matched && !res.requiresConfirmation) {
      matchedCount++;
      db.updateScheduleItem(item.id, {
        matched_lesson_id: res.lessonId,
        match_confidence: res.confidence,
        match_method: res.matchMethod,
        match_candidates_json: JSON.stringify(res.candidates)
      });
    } else {
      if (res.requiresConfirmation && res.confidence >= REVIEW_THRESHOLD) {
        reviewCount++;
      } else {
        unmatchedCount++;
      }
      db.updateScheduleItem(item.id, {
        matched_lesson_id: null,
        match_confidence: res.confidence || 0,
        match_method: res.matchMethod,
        match_candidates_json: JSON.stringify(res.candidates || [])
      });
    }
  }

  const total = items.length;
  const skipped = skippedCount;
  const eligible = total - skipped;
  const autoMatched = matchedCount;
  const reviewRequired = reviewCount;
  const unresolved = unmatchedCount;

  return {
    total,
    eligible,
    autoMatched,
    reviewRequired,
    unresolved,
    skipped,
    matchedCount: autoMatched,
    reviewCount: reviewRequired,
    unmatchedCount: unresolved,
    specialistSkippedCount: skipped,
    results
  };
}

module.exports = {
  AUTO_MATCH_THRESHOLD,
  REVIEW_THRESHOLD,
  AMBIGUITY_MARGIN,
  isSpecialistSubject,
  resolveBookSeriesForSubject,
  resolveLesson,
  resolveScheduleLessons
};
