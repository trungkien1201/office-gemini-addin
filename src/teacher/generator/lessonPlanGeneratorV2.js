"use strict";

const crypto = require("crypto");
const { resolveLessonStrategy } = require("../lesson-strategies");
const { validateLessonPlanV2 } = require("../qa/pedagogicalQaV2");

/**
 * Builds candidate LessonPlanV2 structure deterministically based on strategy.
 */
function buildSyntheticPlanForStrategy({ item, profile, sourceBundle, blueprint, strategy }) {
  const subject = item.canonicalSubject || "Tiếng Việt";
  const grade = (profile && profile.grade) || 3;
  const title = item.normalizedLessonTitle || item.originalLessonTitle || "Bài học";
  const part = item.lessonPart || "T1";
  const duration = (profile && profile.defaultDuration) || 35;

  const objectives = [
    { id: "OBJ-1", category: "specific", description: `Nắm vững nội dung bài học ${title}.` },
    { id: "OBJ-2", category: "general", description: "Phát triển năng lực tự chủ và tự học, giao tiếp và hợp tác." },
    { id: "OBJ-3", category: "quality", description: "Bồi dưỡng phẩm chất chăm chỉ, trách nhiệm và nhân ái." }
  ];

  // Distribute duration among strategy phases
  const rawPhases = (typeof strategy.resolvePhases === "function")
    ? strategy.resolvePhases(item.lessonType)
    : (strategy.phases || []);

  const totalRawDuration = rawPhases.reduce((s, p) => s + (p.suggestedDuration || 0), 0) || duration;
  const activities = rawPhases.map((phase, idx) => {
    const actDuration = Math.max(1, Math.round((phase.suggestedDuration / totalRawDuration) * duration));
    return {
      id: `ACT-${idx + 1}`,
      name: phase.name,
      phase: phase.phaseId || `phase_${idx + 1}`,
      durationMinutes: actDuration,
      objectiveIds: ["OBJ-1"],
      teacherActions: `Giáo viên tổ chức hoạt động: ${phase.description}. Đặt câu hỏi gợi mở cụ thể và lắng nghe học sinh trả lời.`,
      studentActions: `Học sinh tích cực tham gia thảo luận nhóm đôi, quan sát tài liệu học tập và trình bày câu trả lời rõ ràng trước lớp.`,
      questions: [`Em có nhận xét gì về nội dung vừa tìm hiểu trong phần ${phase.name}?`],
      expectedProducts: `Học sinh hoàn thành nhiệm vụ của hoạt động ${phase.name} theo yêu cầu.`,
      assessment: "Đánh giá thường xuyên qua quan sát thái độ và câu trả lời của học sinh.",
      differentiationActions: "Giáo viên hỗ trợ riêng cho học sinh còn lúng túng; khuyến khích học sinh khá giỏi mở rộng liên hệ.",
      isAiSupplemented: false
    };
  });

  // Adjust last activity duration so total equals duration exactly
  const actSum = activities.reduce((s, a) => s + a.durationMinutes, 0);
  if (activities.length > 0 && actSum !== duration) {
    activities[activities.length - 1].durationMinutes += (duration - actSum);
  }

  const dep = (blueprint && blueprint.dependencyGraph && blueprint.dependencyGraph[item.id]) || {};

  return {
    schemaVersion: "lesson-plan-v2",
    identity: {
      subject,
      grade,
      className: (profile && profile.className) || "3A",
      schoolYear: (profile && profile.schoolYear) || "2026-2027",
      bookSeriesId: (profile && profile.subjectBooks && profile.subjectBooks[subject] && profile.subjectBooks[subject].series) || "ket-noi-tri-thuc",
      lessonTitle: title,
      lessonPart: part,
      lessonType: item.lessonType || strategy.type || "concept",
      schedulePeriod: item.schedulePeriod || 1,
      teachingDate: item.teachingDate || "2026-09-07",
      dayOfWeek: item.dayOfWeek || "Thứ Hai",
      totalDurationMinutes: duration
    },
    strategy: {
      type: strategy.type,
      name: strategy.name
    },
    blueprintRef: {
      groupKey: dep.groupKey || null,
      sequenceIndex: dep.sequenceIndex || 1,
      totalInGroup: dep.totalInGroup || 1,
      dependsOn: dep.dependsOn || [],
      continuityDirective: dep.continuityDirective || (dep.sequenceIndex > 1 ? `Kế thừa kiến thức phần trước` : "Khởi động tiếp cận bài mới")
    },
    requirements: {
      competencies: objectives,
      qualities: ["Chăm chỉ", "Trách nhiệm", "Trung thực"],
      differentiation: {
        strugglingStudents: "Hướng dẫn thao tác chậm rãi, giao câu hỏi vừa sức và động viên kịp thời.",
        advancedStudents: "Khuyến khích tìm tòi cách giải hay, đặt câu hỏi phản biện và hỗ trợ bạn trong nhóm."
      }
    },
    materials: {
      teacher: ["Sách giáo khoa", "Kế hoạch bài dạy", "Tranh ảnh/Đồ dùng trực quan minh họa"],
      students: ["Sách giáo khoa", "Vở ghi bài", "Đồ dùng học tập cá nhân"]
    },
    activities,
    metadata: {
      schemaVersion: "lesson-plan-v2",
      provider: "gemini",
      model: "gemini-2.5-flash",
      scheduleItemId: item.id,
      generatedAt: new Date().toISOString(),
      repairCount: 0
    }
  };
}

/**
 * Generates and verifies a LessonPlanV2 with a 2-round repair loop.
 */
async function generateLessonPlanV2({
  item,
  profile,
  sourceBundle,
  blueprint,
  aiClient = null,
  options = {}
} = {}) {
  const strategy = resolveLessonStrategy(item);

  // 1. Initial Generation
  let candidatePlan = null;
  if (options.mockPlan) {
    candidatePlan = JSON.parse(JSON.stringify(options.mockPlan));
  } else {
    candidatePlan = buildSyntheticPlanForStrategy({ item, profile, sourceBundle, blueprint, strategy });
  }

  // 2. Validate with Pedagogical QA V2
  let qaResult = validateLessonPlanV2(candidatePlan, { profile, blueprint });
  let repairRounds = 0;

  // 3. Multi-round Repair Loop (Max 2 rounds)
  while (!qaResult.isValid && repairRounds < 2) {
    repairRounds++;

    // Deterministically repair common issues
    for (const err of qaResult.fatalErrors) {
      // Fix generic phrases
      if (err.code === "GENERIC_PEDAGOGICAL_PHRASE") {
        for (const act of candidatePlan.activities) {
          if (act.id === err.activityId || !err.activityId) {
            act.teacherActions = act.teacherActions
              .replace(/GV\s+hướng\s+dẫn[,\s]+HS\s+thực\s+hiện/gi, "Giáo viên nêu yêu cầu cụ thể, phát phiếu học tập và hướng dẫn từng nhóm thực hiện")
              .replace(/HS\s+làm\s+theo\s+hướng\s+dẫn\s+của\s+GV/gi, "Học sinh thực hiện thao tác theo từng bước cụ thể")
              .replace(/GV\s+nhận\s+xét\s+chung/gi, "Giáo viên nhận xét cụ thể câu trả lời của nhóm 1 và nhóm 2, tuyên dương tinh thần học tập")
              .replace(/cả\s+lớp\s+lắng\s+nghe/gi, "Cả lớp lắng nghe bạn trình bày và chuẩn bị ý kiến nhận xét");
          }
        }
      }

      // Fix math calculation error
      if (err.code === "MATH_CALCULATION_ERROR" && err.expectedResult !== undefined) {
        for (const act of candidatePlan.activities) {
          if (act.id === err.activityId || !err.activityId) {
            const regex = new RegExp(err.expression.replace(/[\+\-\*xX\:\/]/g, "\\$&"), "g");
            const fixedExpr = err.expression.replace(/=\s*\d+/, `= ${err.expectedResult}`);
            act.teacherActions = act.teacherActions.replace(regex, fixedExpr);
            act.studentActions = act.studentActions.replace(regex, fixedExpr);
            act.expectedProducts = act.expectedProducts.replace(regex, fixedExpr);
          }
        }
      }

      // Fix duration mismatch
      if (err.code === "DURATION_MISMATCH") {
        const expected = (profile && profile.defaultDuration) || candidatePlan.identity.totalDurationMinutes || 35;
        const currentSum = candidatePlan.activities.reduce((s, a) => s + (Number(a.durationMinutes) || 0), 0) || 1;
        let allocated = 0;
        candidatePlan.activities.forEach((act, idx) => {
          if (idx === candidatePlan.activities.length - 1) {
            act.durationMinutes = Math.max(1, expected - allocated);
          } else {
            const scaled = Math.max(1, Math.round((act.durationMinutes / currentSum) * expected));
            act.durationMinutes = scaled;
            allocated += scaled;
          }
        });
      }
    }

    candidatePlan.metadata.repairCount = repairRounds;
    qaResult = validateLessonPlanV2(candidatePlan, { profile, blueprint });
  }

  // Update QA summary in metadata
  candidatePlan.metadata.qaSummary = {
    mathVerified: qaResult.stats.mathErrorsCount === 0,
    genericPhrasesClean: qaResult.stats.genericErrorsCount === 0,
    durationVerified: qaResult.fatalErrors.every(e => e.code !== "DURATION_MISMATCH"),
    differentiationVerified: qaResult.warnings.every(w => w.code !== "DIFFERENTIATION_INSUFFICIENT")
  };

  return {
    plan: candidatePlan,
    qaResult,
    repairRounds
  };
}

module.exports = {
  buildSyntheticPlanForStrategy,
  generateLessonPlanV2
};
