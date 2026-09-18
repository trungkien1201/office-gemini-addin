"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const JSZip = require("jszip");

const { isPathInside } = require("../utils");
const { getTeacherStorage } = require("../storage");
const { renderGeneratedLessonPlanDocx } = require("../word-renderer/wordTemplateRenderer");
const { ITEM_STATES } = require("./constants");
const { buildWeekExportReadiness } = require("./weekExportReadiness");
const { generateZipEntryNames, buildWeekExportManifest, sha256 } = require("./weekExportManifest");
const { validateWeekExportZip } = require("./weekExportQa");
const { computeScheduleSnapshotHash, checkWeekExportFreshness } = require("./weekExportFreshness");

/**
 * Executes async tasks with bounded concurrency.
 */
async function runWithBoundedConcurrency(items, limit, workerFn, isCancelled = () => false) {
  const results = [];
  const executing = [];
  for (const item of items) {
    if (isCancelled()) {
      const err = new Error("Tác vụ đã bị hủy.");
      err.code = "JOB_CANCELLED";
      throw err;
    }
    const p = Promise.resolve().then(() => workerFn(item));
    results.push(p);
    if (limit <= items.length) {
      const e = p.then(() => executing.splice(executing.indexOf(e), 1));
      executing.push(e);
      if (executing.length >= limit) {
        await Promise.race(executing);
      }
    }
  }
  return Promise.all(results);
}

/**
 * Bulk renders Word documents for eligible schedule items where the DOCX is missing or stale.
 * Never calls AI. Strictly adheres to teacher approvals and template mapping confirmations.
 * 
 * @param {string} scheduleId 
 * @param {object} [options] 
 * @param {object} [options.db] 
 * @param {object} [options.storage] 
 * @param {function} [options.progressCb] 
 * @param {function} [options.isCancelled]
 * @returns {Promise<{totalEligible: number, renderedCount: number, skippedCount: number, errors: Array<object>}>}
 */
async function renderMissingScheduleDocx(scheduleId, options = {}) {
  const db = options.db;
  const effectiveStorage = options.storage || getTeacherStorage();
  const progressCb = typeof options.progressCb === "function" ? options.progressCb : (() => {});
  const isCancelled = typeof options.isCancelled === "function" ? options.isCancelled : (() => false);

  if (!scheduleId || !db) {
    const err = new Error("Thiếu tham số scheduleId hoặc database.");
    err.code = "INVALID_ARGUMENTS";
    throw err;
  }

  const readiness = await buildWeekExportReadiness(scheduleId, db, effectiveStorage);
  
  // Filter items eligible for bulk rendering:
  // Word is MISSING or STALE, and plan is current & valid (qa passed or persistently approved)
  const itemsToRender = [];
  for (const item of readiness.items) {
    if (item.status === ITEM_STATES.SKIPPED_SPECIALIST) continue;

    const needsWord = (item.status === ITEM_STATES.WORD_MISSING || item.status === ITEM_STATES.WORD_STALE);
    if (!needsWord) continue;

    const glp = db.getGeneratedLessonPlanByScheduleItem(item.scheduleItemId);
    if (!glp) continue;

    const qaStatus = (glp.qa_status || "").toLowerCase();
    if (qaStatus === "failed" || qaStatus === "error") continue;

    const isQaApproved = (qaStatus === "passed" || Boolean(glp.qa_review_approved_at || glp.approvedQaReview));
    if (!isQaApproved) continue;

    // Check template mapping confirmation if review was needed
    const template = item.templateId ? db.getSubjectTemplate(item.templateId) : null;
    let templateConfirmed = false;
    if (template) {
      let analysis = template.analyzed;
      if (!analysis && template.analysis_json) {
        try { analysis = JSON.parse(template.analysis_json); } catch (_) {}
      }
      if (analysis && analysis.needsReview) {
        templateConfirmed = Boolean((analysis && analysis.mappingConfirmation) || template.mappingConfirmation || template.mapping_confirmation);
        if (!templateConfirmed) continue; // Block rendering if mapping needs review and unconfirmed
      } else {
        templateConfirmed = true;
      }
    }

    itemsToRender.push({
      scheduleItemId: item.scheduleItemId,
      lessonTitle: item.lessonTitle,
      approvedQaReview: isQaApproved,
      approvedTemplateMapping: templateConfirmed
    });
  }

  const total = itemsToRender.length;
  if (total === 0) {
    progressCb(100, "Tất cả file Word hợp lệ, không cần tạo thêm.");
    return { totalEligible: readiness.summary.eligibleItems, renderedCount: 0, skippedCount: 0, errors: [] };
  }

  let completed = 0;
  const errors = [];

  const worker = async (target) => {
    if (isCancelled()) {
      const err = new Error("Tác vụ đã bị hủy.");
      err.code = "JOB_CANCELLED";
      throw err;
    }
    try {
      await renderGeneratedLessonPlanDocx(target.scheduleItemId, {
        db,
        storage: effectiveStorage,
        approvedQaReview: target.approvedQaReview,
        approvedTemplateMapping: target.approvedTemplateMapping
      });
      completed++;
      const percent = Math.min(95, Math.round((completed / total) * 90) + 5);
      progressCb(percent, `Tạo Word ${completed}/${total}: ${target.lessonTitle}`);
    } catch (err) {
      if (err.code === "JOB_CANCELLED" || isCancelled()) {
        throw err;
      }
      errors.push({ scheduleItemId: target.scheduleItemId, error: err.message, code: err.code || "RENDER_ERROR" });
    }
  };

  // Bounded concurrency pool of 2
  await runWithBoundedConcurrency(itemsToRender, 2, worker, isCancelled);
  progressCb(100, `Đã hoàn tất tạo ${completed}/${total} file Word.`);

  return {
    totalEligible: readiness.summary.eligibleItems,
    renderedCount: completed,
    skippedCount: total - completed,
    errors
  };
}

/**
 * Creates a complete weekly ZIP package of current, validated DOCX lesson plans.
 * 
 * @param {string} scheduleId 
 * @param {object} [options] 
 * @param {boolean} [options.allowPartial=false] 
 * @param {boolean} [options.regenerate=false] 
 * @param {object} [options.db] 
 * @param {object} [options.storage] 
 * @param {function} [options.progressCb] 
 * @returns {Promise<{success: boolean, cached: boolean, exportRecord: object, zipArtifactPath: string, manifest: object, zipSha256: string}>}
 */
async function exportWeekWordZip(scheduleId, options = {}) {
  const db = options.db;
  const effectiveStorage = options.storage || getTeacherStorage();
  const allowPartial = options.allowPartial === true;
  const regenerate = options.regenerate === true;
  const progressCb = typeof options.progressCb === "function" ? options.progressCb : (() => {});
  const isCancelled = typeof options.isCancelled === "function" ? options.isCancelled : (() => false);

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  if (!scheduleId || !db) {
    const err = new Error("Thiếu tham số scheduleId hoặc database.");
    err.code = "INVALID_ARGUMENTS";
    throw err;
  }

  const schedule = db.getSchedule ? db.getSchedule(scheduleId) : null;
  if (!schedule) {
    const err = new Error(`Không tìm thấy thời khóa biểu với id: ${scheduleId}`);
    err.code = "SCHEDULE_NOT_FOUND";
    throw err;
  }

  // 1. Check cache freshness unless explicit regenerate requested
  if (!regenerate) {
    const requestedMode = allowPartial ? "partial" : "strict";
    const freshness = await checkWeekExportFreshness(scheduleId, db, effectiveStorage, {
      requestedMode,
      allowPartial
    });
    if (!freshness.isStale && freshness.exportRecord) {
      progressCb(100, "Đã có bộ giáo án tuần hợp lệ (sử dụng bản lưu sẵn).");
      return {
        success: true,
        cached: true,
        exportRecord: freshness.exportRecord,
        zipArtifactPath: freshness.exportRecord.zip_artifact_path,
        manifest: freshness.exportRecord.manifest,
        zipSha256: freshness.exportRecord.zip_sha256
      };
    }
  }

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  progressCb(10, "Đang kiểm tra mức độ sẵn sàng của các tiết học trong tuần...");

  // 2. Evaluate readiness
  const readiness = await buildWeekExportReadiness(scheduleId, db, effectiveStorage);

  if (!allowPartial && readiness.summary.blockedItems > 0) {
    const err = new Error(`Thời khóa biểu chưa đủ điều kiện xuất toàn bộ (còn ${readiness.summary.blockedItems} tiết chưa sẵn sàng).`);
    err.code = "WEEK_EXPORT_BLOCKED";
    err.summary = readiness.summary;
    err.blockedItems = readiness.items.filter(it => it.status !== ITEM_STATES.READY && it.status !== ITEM_STATES.SKIPPED_SPECIALIST);
    throw err;
  }

  const readyItems = readiness.items.filter(it => it.status === ITEM_STATES.READY);
  const skippedItems = readiness.items.filter(it => it.status === ITEM_STATES.SKIPPED_SPECIALIST);
  const blockedItems = readiness.items.filter(it => it.status !== ITEM_STATES.READY && it.status !== ITEM_STATES.SKIPPED_SPECIALIST);

  if (readyItems.length === 0) {
    const err = new Error("Không có tiết dạy nào ở trạng thái sẵn sàng (READY) để xuất file.");
    err.code = "NO_READY_ITEMS";
    err.summary = readiness.summary;
    throw err;
  }

  progressCb(25, `Chuẩn bị đóng gói ${readyItems.length} giáo án...`);

  // 3. Generate deterministic entry names
  const entryNameMap = generateZipEntryNames(readyItems, schedule.week_number);

  // 4. Validate each physical DOCX before packaging (Requirement 20)
  const itemsToPackage = [];
  for (const item of readyItems) {
    if (isCancelled()) {
      const err = new Error("Tác vụ đã bị hủy.");
      err.code = "JOB_CANCELLED";
      throw err;
    }

    const docxPath = item.docxArtifactPath;
    if (!docxPath || !isPathInside(effectiveStorage.paths.lessonPlans, docxPath) || !fs.existsSync(docxPath)) {
      const err = new Error(`FINAL_DOCX_INVALID: Không tìm thấy file Word của tiết "${item.lessonTitle}".`);
      err.code = "FINAL_DOCX_INVALID";
      err.scheduleItemId = item.scheduleItemId;
      throw err;
    }

    let docxBuf;
    try {
      docxBuf = fs.readFileSync(docxPath);
    } catch (e) {
      const err = new Error(`FINAL_DOCX_INVALID: Không thể đọc file Word của tiết "${item.lessonTitle}": ${e.message}`);
      err.code = "FINAL_DOCX_INVALID";
      throw err;
    }

    // Inspect internal DOCX structure
    try {
      const docxZip = await JSZip.loadAsync(docxBuf);
      if (!docxZip.file("[Content_Types].xml") || !docxZip.file("word/document.xml")) {
        const err = new Error(`FINAL_DOCX_INVALID: File Word của tiết "${item.lessonTitle}" bị hỏng cấu trúc OpenXML.`);
        err.code = "FINAL_DOCX_INVALID";
        throw err;
      }
    } catch (e) {
      const err = new Error(`FINAL_DOCX_INVALID: File Word của tiết "${item.lessonTitle}" không phải file zip/docx hợp lệ: ${e.message}`);
      err.code = "FINAL_DOCX_INVALID";
      throw err;
    }

    const glp = db.getGeneratedLessonPlanByScheduleItem(item.scheduleItemId);
    const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
    const planHash = sha256(Buffer.from(planRaw, "utf8"));
    const renderedWordHash = sha256(docxBuf);

    const template = item.templateId ? db.getSubjectTemplate(item.templateId) : null;
    let templateFileHash = null;
    if (template && template.docx_path && fs.existsSync(template.docx_path)) {
      try { templateFileHash = sha256(fs.readFileSync(template.docx_path)); } catch (_) {}
    }

    const zipEntryName = entryNameMap.get(item.scheduleItemId);
    itemsToPackage.push({
      ...item,
      docxBuffer: docxBuf,
      zipEntryName,
      planHash,
      renderedWordHash,
      templateFileHash,
      rendererVersion: (glp.renderMetadata && glp.renderMetadata.rendererVersion) || "1.1.0"
    });
  }

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  progressCb(50, "Đang khởi tạo gói ZIP và nén các tệp giáo án...");

  // 5. Assemble ZIP package
  const zip = new JSZip();
  for (const pkgItem of itemsToPackage) {
    zip.file(pkgItem.zipEntryName, pkgItem.docxBuffer);
  }

  // 6. Build manifest
  const manifest = buildWeekExportManifest({
    schedule,
    exportedItems: itemsToPackage,
    skippedItems,
    blockedItems,
    isPartial: allowPartial,
    readinessSnapshotHash: readiness.readinessSnapshotHash,
    readinessSnapshot: readiness.readinessSnapshot
  });

  zip.file("MANIFEST.json", JSON.stringify(manifest, null, 2));

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  const zipBuffer = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 }
  });

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  progressCb(75, "Đang thẩm định tính an toàn và tính toàn vẹn của tệp ZIP...");

  // 7. Validate generated ZIP with QA engine (Requirement 39)
  const qa = await validateWeekExportZip(zipBuffer, manifest);
  if (!qa.passed) {
    const err = new Error(`WEEK_EXPORT_INVALID: Thẩm định gói ZIP thất bại: ${qa.errors.join("; ")}`);
    err.code = "WEEK_EXPORT_INVALID";
    err.qaErrors = qa.errors;
    throw err;
  }

  if (isCancelled()) {
    const err = new Error("Tác vụ đã bị hủy.");
    err.code = "JOB_CANCELLED";
    throw err;
  }

  progressCb(85, "Ghi tệp ZIP an toàn vào thư mục lưu trữ...");

  // 8. Atomic file write (Requirements 31, 32, 33)
  const zipSha256 = sha256(zipBuffer);
  const rawItems = db.getScheduleItems ? db.getScheduleItems(scheduleId) : [];
  const scheduleSnapshotHash = computeScheduleSnapshotHash(schedule, rawItems);

  const hasWeek = (schedule && schedule.week_number !== undefined && schedule.week_number !== null && schedule.week_number !== "");
  const weekSegment = hasWeek ? `Tuan_${String(schedule.week_number).padStart(2, "0")}` : "Tuan_Chua-xac-dinh";
  const tempId = crypto.randomUUID();
  const tempPath = path.join(effectiveStorage.paths.weekExports, `_tmp_week_export_${tempId}.zip`);

  fs.writeFileSync(tempPath, zipBuffer);
  try {
    const fd = fs.openSync(tempPath, "r+");
    fs.fsyncSync(fd);
    fs.closeSync(fd);
  } catch (_) {}

  const finalFileName = `Giao_an_${weekSegment}_${tempId.slice(0, 8)}.zip`;
  const finalPath = path.join(effectiveStorage.paths.weekExports, finalFileName);

  if (!isPathInside(effectiveStorage.paths.weekExports, finalPath)) {
    try { fs.unlinkSync(tempPath); } catch (_) {}
    const err = new Error("Đường dẫn tệp ZIP xuất ra nằm ngoài thư mục lưu trữ an toàn.");
    err.code = "WEEK_EXPORT_FILE_OUTSIDE_STORAGE";
    throw err;
  }

  fs.renameSync(tempPath, finalPath);

  // 9. Database transaction / record persistence
  // Remember previous export to clean it only after DB success
  const previousExport = db.getScheduleExport ? db.getScheduleExport(scheduleId) : null;
  const oldZipPath = previousExport && previousExport.zip_artifact_path;

  let savedExport;
  try {
    savedExport = db.saveScheduleExport({
      schedule_id: scheduleId,
      status: "completed",
      zip_artifact_path: finalPath,
      manifest,
      zip_sha256: zipSha256,
      schedule_snapshot_hash: scheduleSnapshotHash
    });
  } catch (dbErr) {
    // On DB failure, delete new ZIP and preserve previous valid ZIP
    try { fs.unlinkSync(finalPath); } catch (_) {}
    throw dbErr;
  }

  // 10. Clean up old export file now that new DB record is persisted
  // Critical safety: only delete if contained inside weekExports directory
  if (oldZipPath && oldZipPath !== finalPath && isPathInside(effectiveStorage.paths.weekExports, oldZipPath) && fs.existsSync(oldZipPath)) {
    try {
      fs.unlinkSync(oldZipPath);
    } catch (_) {}
  }

  progressCb(100, `Xuất giáo án tuần thành công (${itemsToPackage.length} giáo án).`);

  return {
    success: true,
    cached: false,
    exportRecord: savedExport,
    zipArtifactPath: finalPath,
    manifest,
    zipSha256
  };
}

module.exports = {
  renderMissingScheduleDocx,
  exportWeekWordZip
};
