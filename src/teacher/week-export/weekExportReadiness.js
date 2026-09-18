"use strict";

const fs = require("fs");
const JSZip = require("jszip");
const { checkGeneratedPlanFreshness } = require("../lesson-plan");
const { checkRenderedDocxFreshness } = require("../word-renderer/wordRenderFreshness");
const { isTemplateAnalysisStale } = require("../word-template/wordTemplateAnalyzer");
const { isPathInside } = require("../utils");
const { getTeacherStorage } = require("../storage");
const { ITEM_STATES, getVietnameseDayOrder } = require("./constants");
const { sha256 } = require("./weekExportManifest");

/**
 * Evaluates readiness of all schedule items in a teaching schedule for weekly Word export.
 * 
 * @param {string} scheduleId 
 * @param {object} db 
 * @param {object} [storage] 
 * @returns {Promise<{
 *   scheduleId: string,
 *   readyForExport: boolean,
 *   summary: {
 *     totalItems: number,
 *     eligibleItems: number,
 *     readyItems: number,
 *     skippedItems: number,
 *     blockedItems: number,
 *     warnings: string[]
 *   },
 *   items: Array<object>
 * }>}
 */
async function buildWeekExportReadiness(scheduleId, db, storage) {
  if (!scheduleId || !db) {
    const err = new Error("Thiếu tham số scheduleId hoặc database.");
    err.code = "INVALID_ARGUMENTS";
    throw err;
  }

  const effectiveStorage = storage || getTeacherStorage();
  const schedule = db.getSchedule ? db.getSchedule(scheduleId) : null;
  if (!schedule) {
    const err = new Error(`Không tìm thấy thời khóa biểu với id: ${scheduleId}`);
    err.code = "SCHEDULE_NOT_FOUND";
    throw err;
  }

  const rawItems = db.getScheduleItems ? db.getScheduleItems(scheduleId) : [];

  // Deterministic chronological ordering: date -> day_of_week -> period_number -> id
  const sortedItems = [...rawItems].sort((a, b) => {
    const dateA = a.date || "";
    const dateB = b.date || "";
    if (dateA !== dateB) return dateA.localeCompare(dateB);

    const orderA = getVietnameseDayOrder(a.day_of_week);
    const orderB = getVietnameseDayOrder(b.day_of_week);
    if (orderA !== orderB) return orderA - orderB;

    const periodA = Number(a.period_number) || 0;
    const periodB = Number(b.period_number) || 0;
    if (periodA !== periodB) return periodA - periodB;

    return String(a.id || "").localeCompare(String(b.id || ""));
  });

  const processedItems = [];
  let eligibleCount = 0;
  let readyCount = 0;
  let skippedCount = 0;
  let blockedCount = 0;
  const allWarnings = [];

  for (const item of sortedItems) {
    const isSpecialist = (item.should_generate === false || item.should_generate === 0 || item.teacher_type === "specialist");

    const baseResult = {
      scheduleItemId: item.id,
      dayOfWeek: item.day_of_week,
      date: item.date,
      periodNumber: item.period_number,
      subject: item.subject,
      lessonTitle: item.lesson_title,
      lessonPart: item.lesson_part,
      teacherType: item.teacher_type,
      status: ITEM_STATES.READY,
      blockers: [],
      warnings: [],
      lessonPlanStatus: "READY",
      wordStatus: "READY",
      generatedPlanId: null,
      docxArtifactPath: null,
      templateId: null
    };

    if (isSpecialist) {
      skippedCount++;
      baseResult.status = ITEM_STATES.SKIPPED_SPECIALIST;
      baseResult.lessonPlanStatus = "SKIPPED";
      baseResult.wordStatus = "SKIPPED";
      processedItems.push(baseResult);
      continue;
    }

    eligibleCount++;
    const glp = db.getGeneratedLessonPlanByScheduleItem(item.id);

    // 1. Lesson plan checks
    if (!glp) {
      baseResult.lessonPlanStatus = "MISSING";
      baseResult.wordStatus = "MISSING";
      if (!item.matched_lesson_id) {
        baseResult.status = ITEM_STATES.UNRESOLVED_LESSON;
        baseResult.blockers.push(ITEM_STATES.UNRESOLVED_LESSON);
      } else {
        baseResult.status = ITEM_STATES.PLAN_MISSING;
        baseResult.blockers.push(ITEM_STATES.PLAN_MISSING);
      }
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    baseResult.generatedPlanId = glp.id;
    baseResult.docxArtifactPath = glp.docx_artifact_path || null;

    // 1b. Check plan freshness against current curriculum & schedule
    const planFreshness = checkGeneratedPlanFreshness(db, glp.plan, item);
    if (planFreshness && planFreshness.isStale) {
      if (planFreshness.reason === "GRADE_NOT_CONFIGURED") {
        baseResult.lessonPlanStatus = "STALE";
        baseResult.status = ITEM_STATES.GRADE_NOT_CONFIGURED;
        baseResult.blockers.push(ITEM_STATES.GRADE_NOT_CONFIGURED);
      } else {
        baseResult.lessonPlanStatus = "STALE";
        baseResult.status = ITEM_STATES.PLAN_STALE;
        baseResult.blockers.push(ITEM_STATES.PLAN_STALE);
      }
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    // 1c. Strict QA status allowlist (Requirements 1 & 2)
    const rawQaStatus = glp.qa_status;
    const qaStatus = typeof rawQaStatus === "string" ? rawQaStatus.toLowerCase().trim() : null;

    if (qaStatus === "passed") {
      // Valid, proceed
    } else if (qaStatus === "review") {
      const isApproved = Boolean(glp.qa_review_approved_at || glp.approvedQaReview);
      if (!isApproved) {
        baseResult.lessonPlanStatus = "REVIEW";
        baseResult.status = ITEM_STATES.PLAN_QA_REVIEW_REQUIRED;
        baseResult.blockers.push(ITEM_STATES.PLAN_QA_REVIEW_REQUIRED);
        blockedCount++;
        processedItems.push(baseResult);
        continue;
      }
    } else {
      // Any other state (null, undefined, 'pending', 'failed', 'error', unknown) is invalid
      baseResult.lessonPlanStatus = "INVALID";
      baseResult.status = ITEM_STATES.PLAN_QA_INVALID;
      baseResult.blockers.push(ITEM_STATES.PLAN_QA_INVALID);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    if (glp.qaWarnings && Array.isArray(glp.qaWarnings)) {
      for (const w of glp.qaWarnings) {
        baseResult.warnings.push(w);
        if (!allWarnings.includes(w)) allWarnings.push(w);
      }
    }

    // 2. Template checks
    const profile = db.getTeachingProfile ? db.getTeachingProfile() : null;
    const rawGrade = (glp && glp.grade) || item.grade || (schedule && (schedule.grade || schedule.default_grade)) || (profile && (profile.defaultGrade || profile.default_grade));
    const targetGrade = (rawGrade !== undefined && rawGrade !== null && rawGrade !== "") ? Number(rawGrade) : null;

    if (!targetGrade || isNaN(targetGrade) || targetGrade < 1 || targetGrade > 12) {
      baseResult.status = ITEM_STATES.GRADE_NOT_CONFIGURED;
      baseResult.blockers.push(ITEM_STATES.GRADE_NOT_CONFIGURED);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    const template = db.getSubjectTemplateBySubject(item.subject, targetGrade);
    if (!template) {
      baseResult.status = ITEM_STATES.TEMPLATE_MISSING;
      baseResult.blockers.push(ITEM_STATES.TEMPLATE_MISSING);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    baseResult.templateId = template.id;

    if (!template.docx_path || !isPathInside(effectiveStorage.paths.templates, template.docx_path) || !fs.existsSync(template.docx_path)) {
      baseResult.status = ITEM_STATES.TEMPLATE_MISSING;
      baseResult.blockers.push(ITEM_STATES.TEMPLATE_MISSING);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    let tplBuf;
    try {
      tplBuf = fs.readFileSync(template.docx_path);
    } catch (_) {
      baseResult.status = ITEM_STATES.TEMPLATE_MISSING;
      baseResult.blockers.push(ITEM_STATES.TEMPLATE_MISSING);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    let analysis = template.analyzed;
    if (!analysis && template.analysis_json) {
      try {
        analysis = typeof template.analysis_json === "string" ? JSON.parse(template.analysis_json) : template.analysis_json;
      } catch (_) {}
    }

    const analysisStale = isTemplateAnalysisStale(analysis, tplBuf);
    if (analysisStale && analysisStale.isStale) {
      baseResult.status = ITEM_STATES.TEMPLATE_STALE;
      baseResult.blockers.push(ITEM_STATES.TEMPLATE_STALE);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    if (analysis && analysis.needsReview) {
      const hasConfirmation = Boolean((analysis && analysis.mappingConfirmation) || template.mappingConfirmation || template.mapping_confirmation);
      if (!hasConfirmation) {
        baseResult.status = ITEM_STATES.TEMPLATE_MAPPING_REVIEW_REQUIRED;
        baseResult.blockers.push(ITEM_STATES.TEMPLATE_MAPPING_REVIEW_REQUIRED);
        blockedCount++;
        processedItems.push(baseResult);
        continue;
      }
    }

    // 3. Word artifact checks
    if (!glp.docx_artifact_path) {
      baseResult.wordStatus = "MISSING";
      baseResult.status = ITEM_STATES.WORD_MISSING;
      baseResult.blockers.push(ITEM_STATES.WORD_MISSING);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    const freshness = await checkRenderedDocxFreshness(item.id, db, effectiveStorage);
    if (freshness.isStale) {
      baseResult.wordStatus = "STALE";
      if (freshness.reason === "RENDERED_FILE_MISSING" || freshness.reason === "RENDERED_FILE_OUTSIDE_STORAGE") {
        baseResult.status = ITEM_STATES.WORD_MISSING;
        baseResult.blockers.push(ITEM_STATES.WORD_MISSING);
      } else {
        baseResult.status = ITEM_STATES.WORD_STALE;
        baseResult.blockers.push(ITEM_STATES.WORD_STALE);
      }
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    // 3b. Validate physical docx OpenXML integrity
    try {
      const docxBuf = fs.readFileSync(glp.docx_artifact_path);
      const docxZip = await JSZip.loadAsync(docxBuf);
      if (!docxZip.file("[Content_Types].xml") || !docxZip.file("word/document.xml")) {
        baseResult.wordStatus = "STALE";
        baseResult.status = ITEM_STATES.WORD_STALE;
        baseResult.blockers.push(ITEM_STATES.WORD_STALE);
        blockedCount++;
        processedItems.push(baseResult);
        continue;
      }
    } catch (_) {
      baseResult.wordStatus = "STALE";
      baseResult.status = ITEM_STATES.WORD_STALE;
      baseResult.blockers.push(ITEM_STATES.WORD_STALE);
      blockedCount++;
      processedItems.push(baseResult);
      continue;
    }

    // All checks passed for this item
    baseResult.status = ITEM_STATES.READY;
    readyCount++;
    processedItems.push(baseResult);
  }

  const readyForExport = (blockedCount === 0 && readyCount > 0);

  const canonicalReadinessSnapshot = processedItems.map(it => ({
    scheduleItemId: it.scheduleItemId,
    status: it.status,
    blockers: [...(it.blockers || [])].sort()
  }));
  const readinessSnapshotHash = sha256(Buffer.from(JSON.stringify(canonicalReadinessSnapshot), "utf8"));

  return {
    scheduleId,
    readyForExport,
    readinessSnapshotHash,
    readinessSnapshot: canonicalReadinessSnapshot,
    summary: {
      totalItems: sortedItems.length,
      eligibleItems: eligibleCount,
      readyItems: readyCount,
      skippedItems: skippedCount,
      blockedItems: blockedCount,
      warnings: allWarnings
    },
    items: processedItems
  };
}

module.exports = {
  buildWeekExportReadiness
};
