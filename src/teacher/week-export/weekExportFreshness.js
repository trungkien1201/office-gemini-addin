"use strict";

const fs = require("fs");
const crypto = require("crypto");
const { isPathInside } = require("../utils");
const { getTeacherStorage } = require("../storage");
const { checkGeneratedPlanFreshness } = require("../lesson-plan");
const { checkRenderedDocxFreshness } = require("../word-renderer/wordRenderFreshness");
const { WEEK_WORD_EXPORT_VERSION, getVietnameseDayOrder } = require("./constants");
const { buildWeekExportReadiness } = require("./weekExportReadiness");

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

/**
 * Computes canonical deterministic SHA-256 hash of schedule items affecting export.
 * 
 * @param {object} schedule 
 * @param {Array<object>} items 
 * @returns {string}
 */
function computeScheduleSnapshotHash(schedule, items) {
  const sorted = [...(items || [])].sort((a, b) => {
    const dateA = a.date || "";
    const dateB = b.date || "";
    if (dateA !== dateB) return dateA.localeCompare(dateB);

    const dayA = getVietnameseDayOrder(a.day_of_week);
    const dayB = getVietnameseDayOrder(b.day_of_week);
    if (dayA !== dayB) return dayA - dayB;

    const periodA = Number(a.period_number) || 0;
    const periodB = Number(b.period_number) || 0;
    if (periodA !== periodB) return periodA - periodB;

    return String(a.id || "").localeCompare(String(b.id || ""));
  });

  const canonicalItems = sorted.map(item => ({
    id: String(item.id || ""),
    date: String(item.date || ""),
    day_of_week: String(item.day_of_week || ""),
    period_number: Number(item.period_number) || 0,
    subject: String(item.subject || ""),
    lesson_title: String(item.lesson_title || ""),
    lesson_part: String(item.lesson_part || ""),
    teacher_type: String(item.teacher_type || ""),
    should_generate: Boolean(item.should_generate !== false && item.should_generate !== 0),
    matched_lesson_id: String(item.matched_lesson_id || "")
  }));

  const weekNum = (schedule && schedule.week_number !== undefined && schedule.week_number !== null && schedule.week_number !== "")
    ? Number(schedule.week_number)
    : null;
  const gradeNum = (schedule && schedule.grade !== undefined && schedule.grade !== null && schedule.grade !== "")
    ? Number(schedule.grade)
    : null;

  const snapshot = {
    scheduleId: schedule ? String(schedule.id || "") : "",
    weekNumber: (weekNum !== null && !isNaN(weekNum)) ? weekNum : null,
    grade: (gradeNum !== null && !isNaN(gradeNum)) ? gradeNum : null,
    items: canonicalItems
  };

  return sha256(Buffer.from(JSON.stringify(snapshot), "utf8"));
}

/**
 * Validates freshness of an existing weekly export ZIP relative to current DB state,
 * schedule changes, lesson plans, rendered Word artifacts, and templates.
 * 
 * @param {string} scheduleId 
 * @param {object} db 
 * @param {object} [storage] 
 * @param {object} [options]
 * @param {boolean} [options.allowPartial=false]
 * @returns {Promise<{isStale: boolean, reason?: string, exportRecord?: object}>}
 */
async function checkWeekExportFreshness(scheduleId, db, storage, options = {}) {
  if (!scheduleId || !db) {
    return { isStale: true, reason: "INVALID_ARGUMENTS" };
  }

  let effectiveStorage = storage;
  let effectiveOptions = options;
  if (storage && typeof storage.paths !== "object" && (storage.allowPartial !== undefined || storage.requestedMode !== undefined)) {
    effectiveOptions = storage;
    effectiveStorage = getTeacherStorage();
  } else if (!effectiveStorage) {
    effectiveStorage = getTeacherStorage();
  }

  let requestedMode = null;
  if (effectiveOptions) {
    if (effectiveOptions.requestedMode !== undefined) {
      requestedMode = effectiveOptions.requestedMode;
    } else if (typeof effectiveOptions.allowPartial === "boolean") {
      requestedMode = effectiveOptions.allowPartial ? "partial" : "strict";
    }
  }

  const exportRecord = db.getScheduleExport ? db.getScheduleExport(scheduleId) : null;
  if (!exportRecord) {
    return { isStale: true, reason: "NO_EXPORT_RECORD" };
  }

  if (exportRecord.status !== "completed") {
    return { isStale: true, reason: "WEEK_EXPORT_INCOMPLETE", exportRecord };
  }

  // 1. Path containment check
  const zipPath = exportRecord.zip_artifact_path;
  if (!zipPath || !isPathInside(effectiveStorage.paths.weekExports, zipPath)) {
    return { isStale: true, reason: "WEEK_EXPORT_FILE_OUTSIDE_STORAGE", exportRecord };
  }

  // 2. Physical file existence check
  if (!fs.existsSync(zipPath)) {
    return { isStale: true, reason: "WEEK_EXPORT_FILE_MISSING", exportRecord };
  }

  // 3. ZIP package file hash check
  let zipBuf;
  try {
    zipBuf = fs.readFileSync(zipPath);
  } catch (_) {
    return { isStale: true, reason: "WEEK_EXPORT_FILE_UNREADABLE", exportRecord };
  }

  const currentZipHash = sha256(zipBuf);
  if (!exportRecord.zip_sha256) {
    return { isStale: true, reason: "EXPORT_METADATA_INCOMPLETE", exportRecord };
  }
  if (exportRecord.zip_sha256 !== currentZipHash) {
    return { isStale: true, reason: "WEEK_EXPORT_FILE_MODIFIED", exportRecord };
  }

  // 4. Manifest structure check
  const manifest = exportRecord.manifest;
  if (!manifest || typeof manifest !== "object" || !Array.isArray(manifest.items) || manifest.schemaVersion === undefined) {
    return { isStale: true, reason: "EXPORT_METADATA_INCOMPLETE", exportRecord };
  }

  if (manifest.exportVersion !== WEEK_WORD_EXPORT_VERSION) {
    return { isStale: true, reason: "WEEK_EXPORT_VERSION_CHANGED", exportRecord };
  }

  // 5. Strict request must reject partial cached export (Requirements 2, 3, 4)
  if (requestedMode === "strict" && manifest.isPartial === true) {
    return { isStale: true, reason: "EXPORT_MODE_CHANGED", exportRecord };
  }

  // 6. Schedule structure & item changes check
  const schedule = db.getSchedule ? db.getSchedule(scheduleId) : null;
  if (!schedule) {
    return { isStale: true, reason: "SCHEDULE_NOT_FOUND", exportRecord };
  }

  const currentItems = db.getScheduleItems ? db.getScheduleItems(scheduleId) : [];
  const currentSnapshotHash = computeScheduleSnapshotHash(schedule, currentItems);
  if (!exportRecord.schedule_snapshot_hash) {
    return { isStale: true, reason: "EXPORT_METADATA_INCOMPLETE", exportRecord };
  }
  if (exportRecord.schedule_snapshot_hash !== currentSnapshotHash) {
    return { isStale: true, reason: "WEEK_SCHEDULE_CHANGED", exportRecord };
  }

  const currentItemMap = new Map(currentItems.map(it => [it.id, it]));

  // 7. Deep check on each exported Word artifact & provenance
  for (const expItem of manifest.items) {
    // Provenance fields required (Requirement 9)
    if (
      !expItem.scheduleItemId ||
      !expItem.generatedPlanId ||
      !expItem.planHash ||
      !expItem.renderedWordHash ||
      !expItem.rendererVersion ||
      !expItem.templateId ||
      !expItem.templateFileHash ||
      !expItem.zipEntryName
    ) {
      return { isStale: true, reason: "EXPORT_METADATA_INCOMPLETE", exportRecord };
    }

    const sItem = currentItemMap.get(expItem.scheduleItemId);
    if (!sItem) {
      return { isStale: true, reason: "WEEK_SCHEDULE_CHANGED", exportRecord };
    }

    const glp = db.getGeneratedLessonPlanByScheduleItem(expItem.scheduleItemId);
    if (!glp) {
      return { isStale: true, reason: "PLAN_MISSING", exportRecord };
    }

    // Check plan QA status (Requirements 1 & 30)
    const rawQaStatus = glp.qa_status;
    const qaStatus = typeof rawQaStatus === "string" ? rawQaStatus.toLowerCase().trim() : null;
    if (qaStatus === "passed") {
      // valid
    } else if (qaStatus === "review" && (glp.qa_review_approved_at || glp.approvedQaReview)) {
      // valid
    } else {
      return { isStale: true, reason: "PLAN_QA_INVALID", exportRecord };
    }

    // Check plan hash
    const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
    const currentPlanHash = sha256(Buffer.from(planRaw, "utf8"));
    if (expItem.planHash !== currentPlanHash) {
      return { isStale: true, reason: "PLAN_CHANGED", exportRecord };
    }

    // Check plan freshness
    const planFreshness = checkGeneratedPlanFreshness(db, glp.plan, sItem);
    if (planFreshness && planFreshness.isStale) {
      return { isStale: true, reason: "PLAN_STALE", exportRecord };
    }

    // Check rendered Word file
    const docxPath = glp.docx_artifact_path;
    if (!docxPath || !isPathInside(effectiveStorage.paths.lessonPlans, docxPath) || !fs.existsSync(docxPath)) {
      return { isStale: true, reason: "WORD_MISSING", exportRecord };
    }

    let docxBuf;
    try {
      docxBuf = fs.readFileSync(docxPath);
    } catch (_) {
      return { isStale: true, reason: "WORD_ARTIFACT_CHANGED", exportRecord };
    }

    const currentDocxHash = sha256(docxBuf);
    if (expItem.renderedWordHash !== currentDocxHash) {
      return { isStale: true, reason: "WORD_ARTIFACT_CHANGED", exportRecord };
    }

    // Check Word freshness
    const wordFreshness = await checkRenderedDocxFreshness(expItem.scheduleItemId, db, effectiveStorage);
    if (wordFreshness && wordFreshness.isStale) {
      return { isStale: true, reason: "WORD_STALE", exportRecord };
    }
  }

  // 8. Readiness snapshot check (Requirements 5, 6, 7)
  const currentReadiness = await buildWeekExportReadiness(scheduleId, db, effectiveStorage);

  if (manifest.isPartial) {
    // If it was partial, readiness snapshot must match exactly
    if (!manifest.readinessSnapshotHash || manifest.readinessSnapshotHash !== currentReadiness.readinessSnapshotHash) {
      return { isStale: true, reason: "EXPORT_READINESS_CHANGED", exportRecord };
    }
  } else {
    // For full export: ensure no items are blocked and count of ready items matches exported items
    if (currentReadiness.summary.blockedItems > 0 || currentReadiness.summary.readyItems !== manifest.items.length) {
      return { isStale: true, reason: "EXPORT_READINESS_CHANGED", exportRecord };
    }
  }

  return {
    isStale: false,
    reason: null,
    exportRecord
  };
}

module.exports = {
  computeScheduleSnapshotHash,
  checkWeekExportFreshness
};
