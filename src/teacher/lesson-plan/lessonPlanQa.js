"use strict";

const { LessonPlanV1Schema } = require("./lessonPlanSchema");
const { verifyDurationSum } = require("./durationPlanner");
const { validateSourceReferences } = require("./sourceReferenceValidator");
const { verifyDeterministicGrounding } = require("../evidence/groundingVerifier");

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

  const identity = (plan && typeof plan.identity === "object") ? plan.identity : {};
  const totalDuration = Number(identity.totalDurationMinutes) || 35;
  const activities = Array.isArray(plan.activities) ? plan.activities : [];
  const requirements = (plan && typeof plan.requirements === "object") ? plan.requirements : {};
  const competencies = Array.isArray(requirements.competencies) ? requirements.competencies : [];

  // 1.1 Grounding Invariants Validation
  if (context && typeof context === "object") {
    // Identity grounding check
    const expSubject = context.canonicalSubject;
    const expGrade = context.grade !== undefined ? Number(context.grade) : undefined;
    const expSeries = context.bookSeriesId;

    if (
      (expSubject && identity.subject !== expSubject) ||
      (expGrade !== undefined && Number(identity.grade) !== expGrade) ||
      (expSeries && identity.bookSeriesId !== expSeries)
    ) {
      fatalErrors.push({
        code: "IDENTITY_GROUNDING_MISMATCH",
        message: `Thông tin bài học không khớp với ngữ cảnh phân công: expected subject='${expSubject || ""}', grade=${expGrade}, bookSeriesId='${expSeries || ""}', but received subject='${identity.subject || ""}', grade=${identity.grade}, bookSeriesId='${identity.bookSeriesId || ""}'.`,
        details: { expected: { subject: expSubject, grade: expGrade, bookSeriesId: expSeries }, actual: identity }
      });
    }

    // Source grounding check
    const source = (plan && typeof plan.source === "object") ? plan.source : {};
    const expTbId = context.textbook ? context.textbook.id : undefined;
    const expCatId = context.catalogLesson ? context.catalogLesson.id : undefined;
    const expStart = context.startPage !== undefined ? Number(context.startPage) : undefined;
    const expEnd = context.endPage !== undefined ? Number(context.endPage) : undefined;
    const expRev = context.currentRevision !== undefined ? Number(context.currentRevision) : undefined;

    if (
      (expTbId && source.textbookId !== expTbId) ||
      (expCatId && source.catalogLessonId !== expCatId) ||
      (expStart !== undefined && Number(source.startPage) !== expStart) ||
      (expEnd !== undefined && Number(source.endPage) !== expEnd) ||
      (expRev !== undefined && Number(source.revision) !== expRev)
    ) {
      fatalErrors.push({
        code: "SOURCE_GROUNDING_MISMATCH",
        message: `Thông tin nguồn SGK không khớp với cấu hình đối chiếu bài học: expected textbookId='${expTbId || ""}', catalogLessonId='${expCatId || ""}', pages [${expStart}, ${expEnd}], rev ${expRev}; but received textbookId='${source.textbookId || ""}', catalogLessonId='${source.catalogLessonId || ""}', pages [${source.startPage}, ${source.endPage}], rev ${source.revision}.`,
        details: { expected: { textbookId: expTbId, catalogLessonId: expCatId, startPage: expStart, endPage: expEnd, revision: expRev }, actual: source }
      });
    }
  }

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
  const definedObjIds = new Set(competencies.map(c => c && c.id).filter(Boolean));
  const coveredObjIds = new Set();
  for (const act of activities) {
    if (act && Array.isArray(act.objectiveIds)) {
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
    if (!act || typeof act !== "object") continue;
    const sAction = typeof act.studentActions === "string" ? act.studentActions.trim() : "";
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

  // 6. Fatal: Strict Citation Checks (UNGROUNDED_ACTIVITY and NO_GROUNDED_ACTIVITY)
  let groundedCoreCount = 0;
  for (let i = 0; i < activities.length; i++) {
    const act = activities[i];
    if (!act || typeof act !== "object") continue;
    const isAi = act.isAiSupplemented === true;
    const refs = Array.isArray(act.sourceReferences) ? act.sourceReferences : [];

    if (!isAi) {
      if (refs.length === 0) {
        fatalErrors.push({
          code: "UNGROUNDED_ACTIVITY",
          message: `Hoạt động '${act.name || act.id || i + 1}' không có trích dẫn từ SGK nhưng không được đánh dấu là do AI bổ sung (isAiSupplemented: false).`,
          details: { activityId: act.id, activityIndex: i }
        });
      } else {
        groundedCoreCount++;
      }
    }
  }

  if (activities.length > 0 && groundedCoreCount === 0) {
    fatalErrors.push({
      code: "NO_GROUNDED_ACTIVITY",
      message: "Giáo án không có hoạt động cốt lõi nào dựa trên ngữ liệu Sách giáo khoa.",
      details: { activityCount: activities.length, groundedCoreCount: 0 }
    });
  }

  // 7. Fatal: INVALID_SOURCE_REFERENCE
  if (context && context.sourcePagesMap) {
    const refCheck = validateSourceReferences(activities, context.sourcePagesMap, {
      startPage: context.startPage || (plan.source && plan.source.startPage) || 1,
      endPage: context.endPage || (plan.source && plan.source.endPage) || 999,
      evidencePack: context.evidencePack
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

  // 8. Evidence Pack Grounding Check
  if (context && context.evidencePack) {
    const groundCheck = verifyDeterministicGrounding(plan, context.evidencePack);
    if (!groundCheck.isValid) {
      for (const err of groundCheck.fatalErrors) {
        if (!fatalErrors.some(e => e.code === err.code)) {
          fatalErrors.push(err);
        }
      }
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
    if (!act || typeof act !== "object") continue;
    const hasAssess = typeof act.assessment === "string" && act.assessment.trim().length > 0;
    const hasProd = typeof act.expectedProducts === "string" && act.expectedProducts.trim().length > 0;
    if (hasAssess || hasProd) {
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
    if (act && act.isAiSupplemented) aiSupplementedCount++;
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
    if (act && Array.isArray(act.questions) && act.questions.length > 0) {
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
  const qaStatus = isValid ? (warnings.length === 0 ? "passed" : "review") : "failed";

  return {
    isValid,
    qaStatus,
    qa_status: qaStatus,
    fatalErrors,
    warnings,
    stats: {
      totalDuration: durationCheck.sum,
      activityCount: activities.length,
      objectiveCount: competencies.length,
      sourceReferenceCount: activities.reduce((acc, a) => acc + (a && Array.isArray(a.sourceReferences) ? a.sourceReferences.length : 0), 0),
      aiSupplementedCount,
      groundedCoreCount
    }
  };
}

module.exports = {
  validateLessonPlan
};
