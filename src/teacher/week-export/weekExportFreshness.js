"use strict";

const fs = require("fs");
const crypto = require("crypto");
const { isPathInside } = require("../utils");
const { getTeacherStorage } = require("../storage");
const { checkGeneratedPlanFreshness } = require("../lesson-plan");
const { checkRenderedDocxFreshness } = require("../word-renderer/wordRenderFreshness");
const { WEEK_WORD_EXPORT_VERSION } = require("./constants");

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

  const snapshot = {
    scheduleId: schedule ? String(schedule.id || "") : "",
    weekNumber: schedule ? (Number(schedule.week_number) || 1) : 1,
    grade: schedule ? (Number(schedule.grade) || 1) : 1,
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
 * @returns {Promise<{isStale: boolean, reason?: string, exportRecord?: object}>}
 */
async function checkWeekExportFreshness(scheduleId, db, storage) {
  if (!scheduleId || !db) {
    return { isStale: true, reason: "INVALID_ARGUMENTS" };
  }

  const effectiveStorage = storage || getTeacherStorage();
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
  if (exportRecord.zip_sha256 && exportRecord.zip_sha256 !== currentZipHash) {
    return { isStale: true, reason: "WEEK_EXPORT_FILE_MODIFIED", exportRecord };
  }

  // 4. Manifest structure check
  const manifest = exportRecord.manifest;
  if (!manifest || typeof manifest !== "object" || !Array.isArray(manifest.items)) {
    return { isStale: true, reason: "MANIFEST_INCOMPLETE", exportRecord };
  }

  if (manifest.exportVersion !== WEEK_WORD_EXPORT_VERSION) {
    return { isStale: true, reason: "WEEK_EXPORT_VERSION_CHANGED", exportRecord };
  }

  // 5. Schedule structure & item changes check
  const schedule = db.getSchedule ? db.getSchedule(scheduleId) : null;
  if (!schedule) {
    return { isStale: true, reason: "SCHEDULE_NOT_FOUND", exportRecord };
  }

  const currentItems = db.getScheduleItems ? db.getScheduleItems(scheduleId) : [];
  const currentSnapshotHash = computeScheduleSnapshotHash(schedule, currentItems);
  if (exportRecord.schedule_snapshot_hash && exportRecord.schedule_snapshot_hash !== currentSnapshotHash) {
    return { isStale: true, reason: "WEEK_SCHEDULE_CHANGED", exportRecord };
  }

  const currentItemMap = new Map(currentItems.map(it => [it.id, it]));

  // 6. Deep check on each exported Word artifact
  for (const expItem of manifest.items) {
    const sItem = currentItemMap.get(expItem.scheduleItemId);
    if (!sItem) {
      return { isStale: true, reason: "WEEK_SCHEDULE_CHANGED", exportRecord };
    }

    const glp = db.getGeneratedLessonPlanByScheduleItem(expItem.scheduleItemId);
    if (!glp) {
      return { isStale: true, reason: "PLAN_MISSING", exportRecord };
    }

    // Check plan hash
    const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
    const currentPlanHash = sha256(Buffer.from(planRaw, "utf8"));
    if (expItem.planHash && expItem.planHash !== currentPlanHash) {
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
    if (expItem.renderedWordHash && expItem.renderedWordHash !== currentDocxHash) {
      return { isStale: true, reason: "WORD_ARTIFACT_CHANGED", exportRecord };
    }

    // Check Word freshness
    const wordFreshness = await checkRenderedDocxFreshness(expItem.scheduleItemId, db, effectiveStorage);
    if (wordFreshness && wordFreshness.isStale) {
      return { isStale: true, reason: "WORD_STALE", exportRecord };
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
