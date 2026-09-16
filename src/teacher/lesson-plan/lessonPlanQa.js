"use strict";

const { LessonPlanV1Schema } = require("./lessonPlanSchema");
const { verifyDurationSum } = require("./durationPlanner");
const { validateSourceReferences } = require("./sourceReferenceValidator");

/**
 * Deterministically validates a lesson plan object against canonical lesson-plan-v1 QA contracts.
 * 
 * @param {object} plan - The candidate lesson plan object.
 * @param {object} context - Source context containing { sourcePagesMap, startPage, endPage }.
 * @returns {object} { isValid, fatalErrors, warnings, stats }
 */
function validateLessonPlan(plan, context = {}) {
  const fatalErrors = [];
  const warnings = [];

  if (!plan || typeof plan !== "object") {
    fatalErrors.push({
      code: "INVALID_SCHEMA",
      message: "Giáo án không phải là đối tượng JSON hợp lệ."
    });
    return {
      isValid: false,
      fatalErrors,
      warnings,
      stats: { totalDuration: 0, activityCount: 0, objectiveCount: 0, sourceReferenceCount: 0, aiSupplementedCount: 0 }
    };
  }

  // 1. Zod Schema Validation
  const parseResult = LessonPlanV1Schema.safeParse(plan);
  if (!parseResult.success) {
    const errorDetails = parseResult.error.issues.map(iss => `${iss.path.join(".")}: ${iss.message}`).join("; ");
    fatalErrors.push({
      code: "INVALID_SCHEMA",
      message: `Giáo án không tuân thủ cấu trúc chuẩn (lesson-plan-v1): ${errorDetails}`,
      details: parseResult.error.issues
    });
  }

  const identity = plan.identity || {};
  const totalDuration = Number(identity.totalDurationMinutes) || 35;
  const activities = Array.isArray(plan.activities) ? plan.activities : [];
  const requirements = plan.requirements || {};
  const competencies = Array.isArray(requirements.competencies) ? requirements.competencies : [];

  // 2. Fatal: NO_ACTIVITIES
  if (activities.length === 0) {
    fatalErrors.push({
      code: "NO_ACTIVITIES",
      message: "Giáo án không có hoạt động dạy học nào."
    });
  }

  // 3. Fatal: DURATION_MISMATCH
  const durationCheck = verifyDurationSum(activities, totalDuration);
  if (!durationCheck.isValid) {
    fatalErrors.push({
      code: "DURATION_MISMATCH",
      message: `Tổng thời lượng các hoạt động (${durationCheck.sum} phút) không khớp với thời lượng bài học (${totalDuration} phút). Chênh lệch: ${durationCheck.diff > 0 ? "+" : ""}${durationCheck.diff} phút.`,
      details: durationCheck
    });
  }

  // 4. Fatal: OBJECTIVE_UNCOVERED
  const definedObjIds = new Set(competencies.map(c => c.id).filter(Boolean));
  const coveredObjIds = new Set();
  for (const act of activities) {
    if (Array.isArray(act.objectiveIds)) {
      act.objectiveIds.forEach(id => coveredObjIds.add(id));
    }
  }

  const uncoveredObjs = [];
  for (const objId of definedObjIds) {
    if (!coveredObjIds.has(objId)) {
      uncoveredObjs.push(objId);
    }
  }

  if (uncoveredObjs.length > 0) {
    fatalErrors.push({
      code: "OBJECTIVE_UNCOVERED",
      message: `Mục tiêu yêu cầu cần đạt chưa được phân bổ vào hoạt động nào: ${uncoveredObjs.join(", ")}.`,
      details: { uncoveredObjectiveIds: uncoveredObjs }
    });
  }

  // 5. Fatal: ACTIVITY_MISSING_STUDENT_ACTION
  const missingStudentActionActs = [];
  for (let i = 0; i < activities.length; i++) {
    const act = activities[i];
    const sAction = act.studentActions ? String(act.studentActions).trim() : "";
    if (!sAction) {
      missingStudentActionActs.push(act.id || `Hoạt động ${i + 1}`);
    }
  }

  if (missingStudentActionActs.length > 0) {
    fatalErrors.push({
      code: "ACTIVITY_MISSING_STUDENT_ACTION",
      message: `Các hoạt động sau thiếu mô tả hoạt động của học sinh: ${missingStudentActionActs.join(", ")}.`,
      details: { activityIds: missingStudentActionActs }
    });
  }

  // 6. Fatal: INVALID_SOURCE_REFERENCE
  if (context && context.sourcePagesMap) {
    const refCheck = validateSourceReferences(activities, context.sourcePagesMap, {
      startPage: context.startPage || (plan.source && plan.source.startPage) || 1,
      endPage: context.endPage || (plan.source && plan.source.endPage) || 999
    });

    if (!refCheck.isValid) {
      const firstInvalid = refCheck.invalidReferences[0];
      fatalErrors.push({
        code: "INVALID_SOURCE_REFERENCE",
        message: `Trích dẫn nguồn SGK không hợp lệ: ${firstInvalid.message}`,
        details: refCheck.invalidReferences
      });
    }
  }

  // Quality Warnings
  // 1. NO_HOMEWORK
  const hw = plan.homework;
  const hasHomework = hw && ((typeof hw === "string" && hw.trim().length > 0) || (typeof hw === "object" && Object.keys(hw).length > 0));
  if (!hasHomework) {
    warnings.push({
      code: "NO_HOMEWORK",
      message: "Giáo án chưa có phần dặn dò/bài tập về nhà."
    });
  }

  // 2. WEAK_ASSESSMENT
  let assessedCount = 0;
  for (const act of activities) {
    if ((act.assessment && act.assessment.trim()) || (act.expectedProducts && act.expectedProducts.trim())) {
      assessedCount++;
    }
  }
  if (activities.length > 0 && assessedCount < Math.ceil(activities.length / 2)) {
    warnings.push({
      code: "WEAK_ASSESSMENT",
      message: "Ít hơn một nửa số hoạt động có tiêu chí đánh giá hoặc sản phẩm dự kiến."
    });
  }

  // 3. AI_SUPPLEMENT_HIGH_RATIO
  let aiSupplementedCount = 0;
  for (const act of activities) {
    if (act.isAiSupplemented) aiSupplementedCount++;
  }
  if (activities.length > 0 && (aiSupplementedCount / activities.length) > 0.5) {
    warnings.push({
      code: "AI_SUPPLEMENT_HIGH_RATIO",
      message: "Hơn 50% hoạt động dựa trên suy luận bổ sung của AI thay vì bám sát ngữ liệu SGK."
    });
  }

  // 4. FEW_QUESTIONS
  let questionActCount = 0;
  for (const act of activities) {
    if (Array.isArray(act.questions) && act.questions.length > 0) {
      questionActCount++;
    }
  }
  if (activities.length > 1 && questionActCount < 2) {
    warnings.push({
      code: "FEW_QUESTIONS",
      message: "Giáo án có ít câu hỏi gợi mở tương tác giữa giáo viên và học sinh."
    });
  }

  const isValid = fatalErrors.length === 0;

  return {
    isValid,
    fatalErrors,
    warnings,
    stats: {
      totalDuration: durationCheck.sum,
      activityCount: activities.length,
      objectiveCount: competencies.length,
      sourceReferenceCount: activities.reduce((acc, a) => acc + (Array.isArray(a.sourceReferences) ? a.sourceReferences.length : 0), 0),
      aiSupplementedCount
    }
  };
}

module.exports = {
  validateLessonPlan
};
