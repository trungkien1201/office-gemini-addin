"use strict";

const fs = require("fs");
const crypto = require("crypto");
const JSZip = require("jszip");
const { getTeacherDatabase } = require("../db");
const { getTeacherStorage } = require("../storage");
const { slugifyVietnamese } = require("../utils");
const { isTemplateAnalysisStale } = require("../word-template/wordTemplateAnalyzer");
const { editDocumentXml } = require("./ooxmlDocumentEditor");
const { validateRenderedDocx, sha256 } = require("./wordRenderQa");
const { checkRenderedDocxFreshness } = require("./wordRenderFreshness");

const WORD_RENDERER_VERSION = "1.0.0";

/**
 * High-fidelity OOXML Lesson Plan Renderer.
 * Combines grounded LessonPlan JSON, Subject Word Template, and Template Analysis
 * into a completed Word document while preserving all original document properties byte-for-byte.
 * 
 * @param {string} scheduleItemId 
 * @param {object} [options] 
 * @param {boolean} [options.approvedQaReview=false] 
 * @param {boolean} [options.includeSourceReferences=true] 
 * @param {boolean} [options.regenerate=false] 
 * @param {object} [options.db] 
 * @param {object} [options.storage] 
 * @returns {Promise<{success: boolean, cached?: boolean, docxArtifactPath: string, renderMetadata: object, qa?: object}>}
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

  // 1. Check QA gate
  if (glp.qa_status === "failed" && !options.approvedQaReview) {
    const err = new Error("Giáo án chưa vượt qua kiểm định chất lượng (QA failed). Cần xác nhận duyệt thủ công để xuất file.");
    err.code = "QA_REVIEW_REQUIRED";
    err.qaWarnings = glp.qaWarnings;
    throw err;
  }

  // 2. Resolve template
  const template = db.getSubjectTemplateBySubject(glp.subject, glp.grade);
  if (!template) {
    const err = new Error(`Không tìm thấy mẫu Word cho môn "${glp.subject}" khối ${glp.grade}. Vui lòng tải lên mẫu giáo án trước.`);
    err.code = "TEMPLATE_NOT_FOUND";
    throw err;
  }

  // 3. Strict grade matching
  if (template.grade && Number(template.grade) !== Number(glp.grade)) {
    const err = new Error(`Mẫu Word khối ${template.grade} không khớp với khối ${glp.grade} của tiết dạy.`);
    err.code = "TEMPLATE_GRADE_MISMATCH";
    throw err;
  }

  // 4. Physical template file check
  if (!template.docx_path || !fs.existsSync(template.docx_path)) {
    const err = new Error(`Tệp mẫu Word không tồn tại trên đĩa: ${template.docx_path}`);
    err.code = "TEMPLATE_FILE_MISSING";
    throw err;
  }

  // 5. Template analysis freshness check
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

  const origBuf = fs.readFileSync(template.docx_path);
  const templateFileHash = sha256(origBuf);

  const analysisFreshness = isTemplateAnalysisStale(analysis, origBuf);
  if (analysisFreshness && analysisFreshness.isStale) {
    const err = new Error(`Phân tích mẫu Word đã cũ (${analysisFreshness.reason}). Vui lòng phân tích lại mẫu.`);
    err.code = "TEMPLATE_STALE";
    err.details = analysisFreshness;
    throw err;
  }

  // 6. Non-destructive caching check
  if (!options.regenerate) {
    const freshness = await checkRenderedDocxFreshness(scheduleItemId, db, storage);
    if (!freshness.isStale && freshness.docxArtifactPath) {
      return {
        success: true,
        cached: true,
        docxArtifactPath: freshness.docxArtifactPath,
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

  // 9. Edit document.xml
  const plan = glp.plan || (glp.plan_json ? JSON.parse(glp.plan_json) : {});
  const updatedDocXml = editDocumentXml(origDocXml, {
    plan,
    scheduleItem,
    analysis,
    options: {
      includeSourceReferences: options.includeSourceReferences !== false,
      semester: options.semester,
      weekNumber: scheduleItem.week_number,
      periodNumber: scheduleItem.period_number,
      date: scheduleItem.date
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

  // 12. Run QA validation on rendered buffer
  const qaResult = await validateRenderedDocx(renderedBuf, origBuf, analysis, plan);
  if (!qaResult.passed) {
    const err = new Error(`Render QA thất bại: ${qaResult.errors.join("; ")}`);
    err.code = "RENDER_QA_FAILED";
    err.qaErrors = qaResult.errors;
    err.qaWarnings = qaResult.warnings;
    throw err;
  }

  // 13. Save rendered file to storage
  const cleanLesson = slugifyVietnamese(glp.lesson_title || "giao-an");
  const cleanSub = slugifyVietnamese(glp.subject || "mon");
  const filename = `GiaoAn_${cleanSub}_Lop${glp.grade}_${cleanLesson}_${scheduleItemId.slice(0, 8)}.docx`;
  const saved = storage.saveRenderedDocx(filename, renderedBuf);
  const docxArtifactPath = saved.absolutePath;

  // 14. Record provenance metadata
  const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
  const planHash = sha256(Buffer.from(planRaw, "utf8"));
  const renderedAt = new Date().toISOString();

  const renderMetadata = {
    renderedAt,
    rendererVersion: WORD_RENDERER_VERSION,
    templateId: template.id,
    templateName: template.name,
    templateFileHash,
    planHash,
    qaStatus: qaResult.passed ? (qaResult.warnings.length > 0 ? "warning" : "passed") : "failed",
    qaWarnings: qaResult.warnings,
    activityCount: (plan.activities || []).length,
    includeSourceReferences: options.includeSourceReferences !== false,
    approvedQaReview: Boolean(options.approvedQaReview),
    filename
  };

  db.updateGeneratedLessonPlanDocx(scheduleItemId, {
    docxArtifactPath,
    renderMetadata
  });

  return {
    success: true,
    cached: false,
    docxArtifactPath,
    renderMetadata,
    qa: qaResult
  };
}

module.exports = {
  WORD_RENDERER_VERSION,
  renderGeneratedLessonPlanDocx
};
