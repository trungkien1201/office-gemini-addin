"use strict";

const fs = require("fs");
const crypto = require("crypto");
const { isTemplateAnalysisStale } = require("../word-template/wordTemplateAnalyzer");
const { checkGeneratedPlanFreshness } = require("../lesson-plan");

const WORD_RENDERER_VERSION = "1.0.0";

function sha256(buf) {
  return crypto.createHash("sha256").update(buf).digest("hex");
}

/**
 * Checks whether an existing rendered DOCX artifact is fresh or stale
 * relative to the current lesson plan, subject template, and template analysis.
 * 
 * @param {string} scheduleItemId 
 * @param {object} db 
 * @param {object} [storage] 
 * @returns {Promise<{isStale: boolean, reason?: string, docxArtifactPath?: string, renderMetadata?: object, glp?: object, template?: object}>}
 */
async function checkRenderedDocxFreshness(scheduleItemId, db, storage) {
  if (!scheduleItemId || !db) {
    return { isStale: true, reason: "INVALID_ARGUMENTS" };
  }

  const glp = db.getGeneratedLessonPlanByScheduleItem(scheduleItemId);
  if (!glp) {
    return { isStale: true, reason: "LESSON_PLAN_NOT_FOUND" };
  }

  const docxPath = glp.docx_artifact_path;
  if (!docxPath || !fs.existsSync(docxPath)) {
    return { isStale: true, reason: "RENDERED_FILE_MISSING", glp };
  }

  const meta = glp.renderMetadata;
  if (!meta || typeof meta !== "object") {
    return { isStale: true, reason: "NO_RENDER_METADATA", glp };
  }

  // 1. Check renderer version (Requirement 31)
  if (meta.rendererVersion && meta.rendererVersion !== WORD_RENDERER_VERSION) {
    return {
      isStale: true,
      reason: "RENDERER_VERSION_CHANGED",
      recordedRendererVersion: meta.rendererVersion,
      currentRendererVersion: WORD_RENDERER_VERSION,
      glp
    };
  }

  // 2. Check generated plan ID / updated_at (Requirement 33)
  if (meta.generatedPlanId && meta.generatedPlanId !== glp.id) {
    return {
      isStale: true,
      reason: "PLAN_MODIFIED",
      glp
    };
  }
  if (meta.generatedPlanUpdatedAt && meta.generatedPlanUpdatedAt !== glp.updated_at) {
    return {
      isStale: true,
      reason: "PLAN_MODIFIED",
      glp
    };
  }

  // 3. Check plan grounding freshness using checkGeneratedPlanFreshness (Requirement 2)
  const scheduleItem = db.getScheduleItem ? db.getScheduleItem(scheduleItemId) : null;
  const planFreshness = checkGeneratedPlanFreshness(db, glp.plan, scheduleItem);
  if (planFreshness && planFreshness.isStale) {
    return {
      isStale: true,
      reason: "PLAN_STALE",
      details: planFreshness,
      glp
    };
  }

  // 4. Check plan hash integrity
  const planRaw = typeof glp.plan === "object" ? JSON.stringify(glp.plan) : (glp.plan_json || "{}");
  const currentPlanHash = sha256(Buffer.from(planRaw, "utf8"));
  if (meta.planHash && meta.planHash !== currentPlanHash) {
    return {
      isStale: true,
      reason: "PLAN_MODIFIED",
      glp,
      currentPlanHash,
      recordedPlanHash: meta.planHash
    };
  }

  // 5. Check template assignment
  const template = db.getSubjectTemplateBySubject(glp.subject, glp.grade);
  if (!template) {
    return { isStale: true, reason: "TEMPLATE_MISSING", glp };
  }

  if (meta.templateId && meta.templateId !== template.id) {
    return {
      isStale: true,
      reason: "TEMPLATE_CHANGED",
      glp,
      currentTemplateId: template.id,
      recordedTemplateId: meta.templateId
    };
  }

  // 3. Check physical template file and hash
  if (!template.docx_path || !fs.existsSync(template.docx_path)) {
    return { isStale: true, reason: "TEMPLATE_FILE_MISSING", glp, template };
  }

  let tplBuf;
  try {
    tplBuf = fs.readFileSync(template.docx_path);
  } catch (_) {
    return { isStale: true, reason: "TEMPLATE_FILE_UNREADABLE", glp, template };
  }

  const currentTplHash = sha256(tplBuf);
  if (meta.templateFileHash && meta.templateFileHash !== currentTplHash) {
    return {
      isStale: true,
      reason: "TEMPLATE_FILE_MODIFIED",
      glp,
      template,
      currentTplHash,
      recordedTplHash: meta.templateFileHash
    };
  }

  // 4. Check template analysis staleness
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

  const analysisStale = isTemplateAnalysisStale(analysis, tplBuf);
  if (analysisStale && analysisStale.isStale) {
    return {
      isStale: true,
      reason: "TEMPLATE_ANALYSIS_STALE",
      details: analysisStale,
      glp,
      template
    };
  }

  return {
    isStale: false,
    docxArtifactPath: docxPath,
    renderMetadata: meta,
    glp,
    template
  };
}

module.exports = {
  checkRenderedDocxFreshness,
  sha256
};
