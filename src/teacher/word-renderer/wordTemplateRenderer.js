"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const JSZip = require("jszip");
const { getTeacherDatabase } = require("../db");
const { getTeacherStorage } = require("../storage");
const { slugifyVietnamese, isPathInside } = require("../utils");
const { isTemplateAnalysisStale } = require("../word-template/wordTemplateAnalyzer");
const { WORD_TEMPLATE_ANALYZER_VERSION } = require("../word-template");
const { checkGeneratedPlanFreshness } = require("../lesson-plan");
const { editDocumentXml } = require("./ooxmlDocumentEditor");
const { validateRenderedDocx, sha256 } = require("./wordRenderQa");
const { checkRenderedDocxFreshness } = require("./wordRenderFreshness");
const { WORD_RENDERER_VERSION } = require("./constants");

/**
 * High-fidelity OOXML Lesson Plan Renderer.
 * Combines grounded LessonPlan JSON, Subject Word Template, and Template Analysis
 * into a completed Word document while preserving all original document properties byte-for-byte.
 * 
 * @param {string} scheduleItemId 
 * @param {object} [options] 
 * @param {boolean} [options.approvedQaReview=false] 
 * @param {boolean} [options.approvedTemplateMapping=false] 
 * @param {boolean} [options.includeSourceReferences=false] 
 * @param {boolean} [options.regenerate=false] 
 * @param {object} [options.db] 
 * @param {object} [options.storage] 
 * @returns {Promise<{success: boolean, cached?: boolean, docxArtifactPath: string, filename: string, renderMetadata: object, qa?: object}>}
 */
async function renderGeneratedLessonPlanDocx(scheduleItemId, options = {}) {
  if (!scheduleItemId) {
    const err = new Error("Thiếu scheduleItemId để xuất giáo án Word.");
    err.code = "INVALID_ARGUMENT";
    throw err;
  }

  const db = options.db || getTeacherDatabase();
  const storage = options.storage || getTeacherStorage();

  const scheduleItem = db.getScheduleItem(scheduleItemId);
  if (!scheduleItem) {
    const err = new Error(`Không tìm thấy tiết dạy với ID: ${scheduleItemId}`);
    err.code = "SCHEDULE_ITEM_NOT_FOUND";
    throw err;
  }

  const glp = db.getGeneratedLessonPlanByScheduleItem(scheduleItemId);
  if (!glp) {
    const err = new Error(`Chưa có giáo án được tạo cho tiết dạy: ${scheduleItemId}`);
    err.code = "LESSON_PLAN_NOT_FOUND";
    throw err;
  }

  const plan = glp.plan || (glp.plan_json ? JSON.parse(glp.plan_json) : {});

  // 1. Revalidate Grounded Plan Freshness BEFORE cache reuse or file creation (Requirement 1)
  const planFreshness = checkGeneratedPlanFreshness(db, plan, scheduleItem, options);
  if (planFreshness && planFreshness.isStale) {
    const err = new Error(`Giáo án không còn hợp lệ hoặc thông tin SGK đã thay đổi (${planFreshness.reason}).`);
    err.code = "PLAN_STALE";
    err.reason = planFreshness.reason;
    err.details = planFreshness;
    throw err;
  }

  // 2. Strict QA status allowlist (Requirements 5 & 6)
  const rawQaStatus = glp.qa_status;
  const qaStatus = typeof rawQaStatus === "string" ? rawQaStatus.toLowerCase() : rawQaStatus;

  if (qaStatus === "passed") {
    // Allowed to proceed
  } else if (qaStatus === "review") {
    if (!options.approvedQaReview) {
      const err = new Error("Giáo án có cảnh báo QA cần duyệt trước khi xuất Word.");
      err.code = "QA_REVIEW_REQUIRED";
      err.qaWarnings = glp.qaWarnings;
      throw err;
    }
  } else {
    const err = new Error(`LESSON_PLAN_QA_FAILED: Giáo án có trạng thái QA '${rawQaStatus}' không được phép xuất Word. Chỉ chấp nhận 'passed' hoặc 'review'.`);
    err.code = "LESSON_PLAN_QA_FAILED";
    err.qaStatus = rawQaStatus;
    throw err;
  }

  // 3. Resolve template
  const template = db.getSubjectTemplateBySubject(glp.subject, glp.grade);
  if (!template) {
    const err = new Error(`Không tìm thấy mẫu Word cho môn "${glp.subject}" khối ${glp.grade}. Vui lòng tải lên mẫu giáo án trước.`);
    err.code = "TEMPLATE_NOT_FOUND";
    throw err;
  }

  // 4. Strict grade matching
  if (template.grade && Number(template.grade) !== Number(glp.grade)) {
    const err = new Error(`Mẫu Word khối ${template.grade} không khớp với khối ${glp.grade} của tiết dạy.`);
    err.code = "TEMPLATE_GRADE_MISMATCH";
    throw err;
  }

  // 5. Template path containment check (Requirement 7)
  if (!template.docx_path || !isPathInside(storage.paths.templates, template.docx_path)) {
    const err = new Error("Đường dẫn tệp mẫu giáo án nằm ngoài thư mục lưu trữ an toàn.");
    err.code = "TEMPLATE_FILE_OUTSIDE_STORAGE";
    throw err;
  }

  if (!fs.existsSync(template.docx_path)) {
    const err = new Error(`Tệp mẫu Word không tồn tại trên đĩa: ${template.docx_path}`);
    err.code = "TEMPLATE_FILE_MISSING";
    throw err;
  }

  // 6. Template analysis & mapping confirmation gate (Requirements 5 & 6)
  let analysis = template.analyzed;
  if (!analysis && template.analysis_json) {
    try {
      analysis = typeof template.analysis_json === "string" ? JSON.parse(template.analysis_json) : template.analysis_json;
    } catch (_) {}
  }
  if (!analysis && template.analyzed_json) {
    try {
      analysis = typeof template.analyzed_json === "string" ? JSON.parse(template.analyzed_json) : template.analyzed_json;
    } catch (_) {}
  }

  if (!analysis || (analysis.fatalErrors && analysis.fatalErrors.length > 0)) {
    const err = new Error("Mẫu Word chưa được phân tích hoặc phân tích bị lỗi nghiêm trọng.");
    err.code = "TEMPLATE_ANALYSIS_INVALID";
    throw err;
  }

  const origBuf = fs.readFileSync(template.docx_path);
  const templateFileHash = sha256(origBuf);

  const analysisFreshness = isTemplateAnalysisStale(analysis, origBuf);
  if (analysisFreshness && analysisFreshness.isStale) {
    const err = new Error(`Phân tích mẫu Word đã cũ (${analysisFreshness.reason}). Vui lòng phân tích lại mẫu.`);
    err.code = "TEMPLATE_STALE";
    err.details = analysisFreshness;
    throw err;
  }

  if (analysis.needsReview === true) {
    const conf = analysis.mappingConfirmation;
    const isConfirmed = conf && conf.confirmed === true &&
      conf.templateFileHash === templateFileHash &&
      conf.analyzerVersion === (analysis.analyzerVersion || "1.1.0");
    if (!isConfirmed && !options.approvedTemplateMapping) {
      const err = new Error("Mẫu Word cần giáo viên xác nhận ánh xạ các mục trước khi xuất giáo án.");
      err.code = "TEMPLATE_MAPPING_REVIEW_REQUIRED";
      throw err;
    }
  }

  // 7. Non-destructive caching check (Requirement 2)
  if (!options.regenerate) {
    const freshness = await checkRenderedDocxFreshness(scheduleItemId, db, storage);
    if (!freshness.isStale && freshness.docxArtifactPath) {
      return {
        success: true,
        cached: true,
        docxArtifactPath: freshness.docxArtifactPath,
        filename: (freshness.renderMetadata && freshness.renderMetadata.filename) || path.basename(freshness.docxArtifactPath),
        renderMetadata: freshness.renderMetadata
      };
    }
  }

  // 8. Load package into JSZip
  let zip;
  try {
    zip = await JSZip.loadAsync(origBuf);
  } catch (err) {
    const e = new Error(`Tệp mẫu Word bị lỗi cấu trúc ZIP: ${err.message}`);
    e.code = "INVALID_DOCX_TEMPLATE";
    throw e;
  }

  const docXmlEntry = zip.file("word/document.xml");
  if (!docXmlEntry) {
    const e = new Error("Mẫu DOCX thiếu phần word/document.xml.");
    e.code = "DOCUMENT_XML_MISSING";
    throw e;
  }

  const origDocXml = await docXmlEntry.async("string");

  // 9. Edit document.xml (Requirements 8, 9, 10, 11, 12, 13, 14, 15, 16, 21, 22, 23)
  const includeSourceReferences = Boolean(options.includeSourceReferences); // Default false (Requirement 24)
  const editorWarnings = [];
  const updatedDocXml = editDocumentXml(origDocXml, {
    plan,
    scheduleItem,
    analysis,
    options: {
      includeSourceReferences,
      semester: options.semester,
      weekNumber: scheduleItem.week_number,
      periodNumber: scheduleItem.period_number,
      date: scheduleItem.date,
      warnings: editorWarnings
    }
  });

  // 10. Update word/document.xml in zip without touching other parts
  zip.file("word/document.xml", updatedDocXml);

  // 11. Generate rendered DOCX buffer
  const renderedBuf = await zip.generateAsync({
    type: "nodebuffer",
    compression: "DEFLATE",
    compressionOptions: { level: 6 }
  });

  // Verify template immutability (Requirement 40)
  const postRenderHash = sha256(fs.readFileSync(template.docx_path));
  if (postRenderHash !== templateFileHash) {
    const e = new Error("Mẫu Word gốc bị thay đổi trong quá trình xuất (vi phạm tính bất biến).");
    e.code = "TEMPLATE_TAMPERED";
    throw e;
  }

  // 12. Run QA validation on rendered buffer (Requirements 25, 26, 27, 28, 29, 30)
  const qaResult = await validateRenderedDocx(renderedBuf, origBuf, analysis, plan);
  if (editorWarnings.length > 0) {
    for (const w of editorWarnings) {
      if (!qaResult.warnings.includes(w)) {
        qaResult.warnings.push(w);
      }
    }
  }
  if (!qaResult.passed) {
    const err = new Error(`Render QA thất bại: ${qaResult.errors.join("; ")}`);
    err.code = "RENDER_QA_FAILED";
    err.qaErrors = qaResult.errors;
    err.qaWarnings = qaResult.warnings;
    throw err;
  }

  // 13. Atomic Rerender & File Containment (Requirements 37, 38, 39)
  const renderId = crypto.randomUUID().slice(0, 8);
  const cleanLesson = slugifyVietnamese(glp.lesson_title || "giao-an").slice(0, 30);
  const cleanSub = slugifyVietnamese(glp.subject || "mon").slice(0, 20);
  const filename = `GiaoAn_${cleanSub}_Lop${glp.grade}_${cleanLesson}_${scheduleItemId.slice(0, 8)}_${renderId}.docx`;

  const tempPath = path.join(storage.paths.temp, `${crypto.randomUUID()}.tmp`);
  fs.writeFileSync(tempPath, renderedBuf);
  try {
    const fd = fs.openSync(tempPath, "r+");
    fs.fsyncSync(fd);
    fs.closeSync(fd);
  } catch (_) {}

  const finalPath = path.join(storage.paths.lessonPlans, filename);
  if (!isPathInside(storage.paths.lessonPlans, finalPath)) {
    try { fs.unlinkSync(tempPath); } catch (_) {}
    const err = new Error("Đường dẫn file Word xuất ra nằm ngoài thư mục lưu trữ an toàn.");
    err.code = "RENDERED_FILE_OUTSIDE_STORAGE";
    throw err;
  }

  fs.renameSync(tempPath, finalPath);

  // 14. Record complete provenance metadata (Requirement 32)
  const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
  const planHash = sha256(Buffer.from(planRaw, "utf8"));
  const renderedAt = new Date().toISOString();

  const renderMetadata = {
    rendererVersion: WORD_RENDERER_VERSION,
    renderedAt,
    scheduleItemId,
    generatedPlanId: glp.id,
    generatedPlanUpdatedAt: glp.updated_at,
    templateId: template.id,
    templateName: template.name,
    templateFileHash,
    analyzerVersion: analysis.analyzerVersion || WORD_TEMPLATE_ANALYZER_VERSION,
    catalogLessonId: (plan.source && plan.source.catalogLessonId) || null,
    textbookId: (plan.source && plan.source.textbookId) || null,
    textbookIndexRevision: (plan.source && plan.source.revision !== undefined) ? plan.source.revision : null,
    planHash,
    qaStatus: qaResult.passed ? (qaResult.warnings.length > 0 ? "warning" : "passed") : "failed",
    qaWarnings: qaResult.warnings,
    activityCount: (plan.activities || []).length,
    includeSourceReferences,
    approvedQaReview: Boolean(options.approvedQaReview),
    filename
  };

  // 15. Transactional DB update
  const oldArtifactPath = glp.docx_artifact_path;
  try {
    db.updateGeneratedLessonPlanDocx(scheduleItemId, {
      docxArtifactPath: finalPath,
      renderMetadata
    });
  } catch (dbErr) {
    // If DB update fails, clean up new file so old artifact remains intact
    try { fs.unlinkSync(finalPath); } catch (_) {}
    throw dbErr;
  }

  // 16. Safely remove old artifact after successful commit
  if (oldArtifactPath && oldArtifactPath !== finalPath && fs.existsSync(oldArtifactPath)) {
    if (isPathInside(storage.paths.lessonPlans, oldArtifactPath)) {
      try { fs.unlinkSync(oldArtifactPath); } catch (_) {}
    }
  }

  return {
    success: true,
    cached: false,
    docxArtifactPath: finalPath,
    filename,
    renderMetadata,
    qa: qaResult
  };
}

module.exports = {
  WORD_RENDERER_VERSION,
  renderGeneratedLessonPlanDocx
};
