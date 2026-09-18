"use strict";

const { normalizeSubjectName, extractLessonPartAndTitle } = require("../utils");
const { validateLessonCatalog } = require("./lessonCatalogQa");
const { scoreLessonMatch } = require("./lessonMatchScorer");
const {
  resolveBookSeriesForSubject,
  findGroundedTextbooks,
  resolveTargetGrade,
  validateLessonGrounding
} = require("./lessonGroundingValidator");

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

  const grade = resolveTargetGrade({
    scheduleItem,
    schedule: context.schedule,
    profile: context.profile,
    explicitGrade: context.grade
  });

  if (grade === null) {
    return {
      matched: false,
      reason: "GRADE_NOT_CONFIGURED",
      requiresConfirmation: true,
      subject,
      canonicalSubject,
      candidates: []
    };
  }

  // Find candidate textbooks strictly matching series, grade, canonicalSubject (using JS canonical subject filter)
  const textbooks = findGroundedTextbooks(db, {
    bookSeriesId: seriesId,
    grade,
    canonicalSubject,
    requireIndexed: true
  });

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

  let totalCatalogLessonCount = 0;
  let currentRevisionLessonCount = 0;
  let staleRevisionLessonCount = 0;
  let rejectedLessonCount = 0;
  let qaFailedTextbookCount = 0;
  const fatalQaErrors = [];

  for (const tb of textbooks) {
    const lessons = db.getCatalogLessons(tb.id) || [];
    const tbRev = tb.index_revision || 0;
    totalCatalogLessonCount += lessons.length;

    const currentUsable = lessons.filter(l => Number(l.textbook_index_revision || 0) === tbRev && l.status !== "rejected");
    const staleList = lessons.filter(l => tbRev > 0 && Number(l.textbook_index_revision || 0) !== tbRev && l.status !== "rejected");
    const rejectedList = lessons.filter(l => l.status === "rejected");

    currentRevisionLessonCount += currentUsable.length;
    staleRevisionLessonCount += staleList.length;
    rejectedLessonCount += rejectedList.length;

    // Preflight 0.2: Do not auto-match lessons if current catalog fails fatal QA
    if (currentUsable.length > 0) {
      const catQa = validateLessonCatalog(currentUsable, tb.page_count || 100);
      if (!catQa.isValid) {
        qaFailedTextbookCount++;
        const qaErrs = catQa.fatalErrors || catQa.errors || [];
        if (qaErrs.length > 0) {
          fatalQaErrors.push(...qaErrs);
        }
        continue;
      }
    }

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
      subject,
      canonicalSubject,
      textbook: topStale.textbook,
      catalogDiagnostics: {
        totalCatalogLessons: totalCatalogLessonCount,
        currentRevisionLessons: currentRevisionLessonCount,
        staleRevisionLessons: staleRevisionLessonCount,
        rejectedLessons: rejectedLessonCount
      },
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
    const isQaFailure = qaFailedTextbookCount > 0 && currentRevisionLessonCount > 0;
    return {
      matched: false,
      reason: isQaFailure ? "CATALOG_QA_FAILED" : "NO_CATALOG_LESSONS",
      matchMethod: isQaFailure ? "qa_failed" : "none",
      requiresConfirmation: true,
      subject,
      canonicalSubject,
      qaErrors: isQaFailure ? fatalQaErrors.map(e => typeof e === "string" ? e : (e.code || e.message || "CATALOG_QA_ERROR")) : undefined,
      catalogDiagnostics: {
        totalCatalogLessons: totalCatalogLessonCount,
        currentRevisionLessons: currentRevisionLessonCount,
        staleRevisionLessons: staleRevisionLessonCount,
        rejectedLessons: rejectedLessonCount,
        qaFailedTextbooks: qaFailedTextbookCount
      },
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
  let reason = "BELOW_REVIEW_THRESHOLD";

  if (isScoreHigh && !isAmbiguous) {
    matched = true;
    requiresConfirmation = false;
    matchMethod = "auto";
    reason = "AUTO_MATCHED";
  } else if (isAmbiguous) {
    matched = false;
    requiresConfirmation = true;
    matchMethod = "ambiguous_high";
    reason = "AMBIGUOUS_MATCH";
  } else if (top1.score >= REVIEW_THRESHOLD) {
    matched = false;
    requiresConfirmation = true;
    matchMethod = "fuzzy_review";
    reason = "REVIEW_REQUIRED";
  } else {
    matched = false;
    requiresConfirmation = true;
    matchMethod = "none";
    reason = "BELOW_REVIEW_THRESHOLD";
  }

  return {
    matched,
    reason,
    subject,
    canonicalSubject,
    lessonId: matched ? top1.lesson.id : null,
    lessonTitle: top1.lesson.title,
    confidence: top1.score,
    matchMethod,
    requiresConfirmation,
    isAmbiguous,
    textbook: top1.textbook,
    topCandidate: {
      title: top1.lesson.title,
      score: top1.score,
      components: top1.components
    },
    ambiguousWith: (isAmbiguous && top2) ? {
      title: top2.lesson.title,
      score: top2.score
    } : null,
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

  let contextGrade = null;
  if (options.grade !== undefined && options.grade !== null && options.grade !== "") {
    let parsedOpt = Number(options.grade);
    if ((isNaN(parsedOpt) || !Number.isInteger(parsedOpt)) && typeof options.grade === "string") {
      const match = options.grade.match(/\d+/);
      if (match) parsedOpt = Number(match[0]);
    }
    if (Number.isInteger(parsedOpt) && parsedOpt >= 1 && parsedOpt <= 12) {
      contextGrade = parsedOpt;
    }
  }

  const context = {
    seriesId: options.seriesId || null,
    profile,
    schedule,
    grade: contextGrade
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

    // Requirement 7 & 28: Revalidate manual match with shared grounding validator before preserving
    if (!options.force && (item.match_method === "manual_confirmed" || item.matchMethod === "manual_confirmed") && item.matched_lesson_id) {
      const grounding = validateLessonGrounding(db, {
        scheduleItem: item,
        lessonId: item.matched_lesson_id,
        profile,
        explicitSeriesId: context.seriesId,
        explicitGrade: context.grade
      });

      if (grounding.valid) {
        matchedCount++;
        results.push({
          itemId: item.id,
          matched: true,
          reason: "MANUAL_CONFIRMED",
          lessonId: item.matched_lesson_id,
          lessonTitle: grounding.lesson.title,
          confidence: 1.0,
          matchMethod: "manual_confirmed",
          requiresConfirmation: false,
          isManualPreserved: true,
          pages: {
            start: grounding.lesson.start_page,
            end: grounding.lesson.end_page,
            type: "pdf"
          },
          grounding: {
            canonicalSubject: grounding.canonicalSubject,
            grade: grounding.grade,
            bookSeriesId: grounding.bookSeriesId,
            currentRevision: grounding.currentRevision
          },
          candidates: []
        });
        continue;
      } else {
        // Invalidated: clear manual match and set appropriate match_method
        const invalidatedMethod = grounding.code === "CATALOG_STALE" ? "manual_stale" : "manual_invalidated";
        db.updateScheduleItem(item.id, {
          matched_lesson_id: null,
          match_method: invalidatedMethod,
          match_confidence: 0,
          match_candidates_json: "[]"
        });
        // Fall through to resolveLesson below to find current candidates!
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

  const reasonCounts = {
    BOOK_SERIES_NOT_CONFIGURED: 0,
    GRADE_NOT_CONFIGURED: 0,
    NO_INDEXED_TEXTBOOK: 0,
    NO_CATALOG_LESSONS: 0,
    CATALOG_STALE: 0,
    CATALOG_QA_FAILED: 0,
    BELOW_REVIEW_THRESHOLD: 0,
    AMBIGUOUS_MATCH: 0,
    SCHEDULE_ITEM_SKIPPED: 0
  };

  for (const r of results) {
    const k = r.reason;
    if (k) {
      if (reasonCounts[k] !== undefined) {
        reasonCounts[k]++;
      } else {
        reasonCounts[k] = 1;
      }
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
    reasonCounts,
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
