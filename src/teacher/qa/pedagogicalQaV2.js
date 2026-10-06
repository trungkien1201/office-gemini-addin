"use strict";

const { LessonPlanV2Schema } = require("../lesson-plan/lessonPlanV2Schema");

const BLACKLISTED_GENERIC_PATTERNS = [
  { pattern: /GV\s+hướng\s+dẫn[,\s]+HS\s+thực\s+hiện/i, phrase: "GV hướng dẫn, HS thực hiện" },
  { pattern: /HS\s+làm\s+theo\s+hướng\s+dẫn\s+của\s+GV/i, phrase: "HS làm theo hướng dẫn của GV" },
  { pattern: /HS\s+làm\s+theo\s+yêu\s+cầu\s+của\s+GV/i, phrase: "HS làm theo yêu cầu của GV" },
  { pattern: /GV\s+nhận\s+xét\s+chung/i, phrase: "GV nhận xét chung" },
  { pattern: /GV\s+gọi\s+một\s+số\s+HS\s+trả\s+lời/i, phrase: "GV gọi một số HS trả lời" },
  { pattern: /cả\s+lớp\s+lắng\s+nghe(?!\s+bạn)/i, phrase: "Cả lớp lắng nghe" }
];

/**
 * Checks for forbidden generic filler phrases in teacher and student actions.
 */
function checkGenericPedagogicalPhrases(activities = []) {
  const errors = [];
  for (const act of activities) {
    const textsToCheck = [
      act.teacherActions || "",
      act.studentActions || "",
      act.expectedProducts || ""
    ];

    for (const text of textsToCheck) {
      for (const item of BLACKLISTED_GENERIC_PATTERNS) {
        if (item.pattern.test(text)) {
          errors.push({
            code: "GENERIC_PEDAGOGICAL_PHRASE",
            activityId: act.id,
            phrase: item.phrase,
            message: `Hoạt động "${act.name}" chứa khẩu lệnh chung chung cấm dùng: "${item.phrase}". Phải cụ thể hóa hành động thực tế.`
          });
        }
      }
    }
  }
  return errors;
}

/**
 * Deterministically checks arithmetic calculations in text for accuracy.
 */
function verifyMathCalculationsInPlan(activities = []) {
  const errors = [];
  const mathRegex = /(\b\d+)\s*([\+\-\*xX\:\/])\s*(\d+)\s*=\s*(\d+\b)/g;

  for (const act of activities) {
    const corpus = `${act.teacherActions || ""} ${act.studentActions || ""} ${act.expectedProducts || ""}`;
    let match;
    while ((match = mathRegex.exec(corpus)) !== null) {
      const a = parseInt(match[1], 10);
      const op = match[2];
      const b = parseInt(match[3], 10);
      const c = parseInt(match[4], 10);

      let expected = null;
      if (op === "+") expected = a + b;
      else if (op === "-") expected = a - b;
      else if (op === "*" || op.toLowerCase() === "x") expected = a * b;
      else if (op === ":" || op === "/") {
        if (b !== 0) expected = Math.floor(a / b);
      }

      if (expected !== null && expected !== c) {
        errors.push({
          code: "MATH_CALCULATION_ERROR",
          activityId: act.id,
          expression: `${a} ${op} ${b} = ${c}`,
          expectedResult: expected,
          message: `Phát hiện phép tính toán học sai: "${a} ${op} ${b} = ${c}". Kết quả đúng phải là ${expected}.`
        });
      }
    }
  }
  return errors;
}

/**
 * Verifies total activity duration matches expected duration exactly.
 */
function verifyDuration(activities = [], expectedDuration = 35) {
  const total = activities.reduce((sum, a) => sum + (Number(a.durationMinutes) || 0), 0);
  if (total !== expectedDuration) {
    return {
      isValid: false,
      total,
      expected: expectedDuration,
      error: {
        code: "DURATION_MISMATCH",
        message: `Tổng thời lượng các hoạt động (${total} phút) không khớp với quy định (${expectedDuration} phút).`
      }
    };
  }
  return { isValid: true, total, expected: expectedDuration, error: null };
}

/**
 * Verifies differentiation requirements and coverage.
 */
function verifyDifferentiation(plan = {}) {
  const diff = (plan.requirements && plan.requirements.differentiation) || {};
  const hasStruggling = diff.strugglingStudents && String(diff.strugglingStudents).trim().length > 5;
  const hasAdvanced = diff.advancedStudents && String(diff.advancedStudents).trim().length > 5;

  if (!hasStruggling || !hasAdvanced) {
    return [{
      code: "DIFFERENTIATION_INSUFFICIENT",
      message: "Kế hoạch bài dạy chưa có chỉ dẫn phân hóa đầy đủ cho học sinh cần hỗ trợ và học sinh khá giỏi."
    }];
  }
  return [];
}

/**
 * Comprehensive Pedagogical QA for Lesson Plan V2.
 */
function validateLessonPlanV2(plan, { profile = null, blueprint = null } = {}) {
  const fatalErrors = [];
  const warnings = [];

  // 1. Schema Validation
  const schemaRes = LessonPlanV2Schema.safeParse(plan);
  if (!schemaRes.success) {
    const errorDetails = schemaRes.error.issues.map(iss => `${iss.path.join(".")}: ${iss.message}`).join("; ");
    fatalErrors.push({
      code: "INVALID_SCHEMA_V2",
      message: `Giáo án không tuân thủ cấu trúc chuẩn V2: ${errorDetails}`,
      details: schemaRes.error.issues
    });
  }

  const activities = (plan && Array.isArray(plan.activities)) ? plan.activities : [];
  const identity = (plan && plan.identity) || {};
  const expectedDuration = (profile && profile.defaultDuration) || identity.totalDurationMinutes || 35;

  // 2. Generic Phrases Check
  const genericErrors = checkGenericPedagogicalPhrases(activities);
  fatalErrors.push(...genericErrors);

  // 3. Math Calculations Check
  const mathErrors = verifyMathCalculationsInPlan(activities);
  fatalErrors.push(...mathErrors);

  // 4. Duration Check
  const durCheck = verifyDuration(activities, expectedDuration);
  if (!durCheck.isValid) {
    fatalErrors.push(durCheck.error);
  }

  // 5. Differentiation Check
  const diffErrors = verifyDifferentiation(plan);
  if (diffErrors.length > 0) {
    warnings.push(...diffErrors);
  }

  // 6. Objectives Linkage Check
  const declaredObjs = (plan && plan.requirements && Array.isArray(plan.requirements.competencies))
    ? plan.requirements.competencies.map(c => c.id)
    : [];
  const referencedObjs = new Set();
  activities.forEach(a => {
    (a.objectiveIds || []).forEach(oid => referencedObjs.add(oid));
  });

  declaredObjs.forEach(oid => {
    if (!referencedObjs.has(oid)) {
      warnings.push({
        code: "UNCOVERED_OBJECTIVE",
        message: `Mục tiêu ${oid} chưa được hoạt động nào giải quyết.`
      });
    }
  });

  return {
    isValid: fatalErrors.length === 0,
    fatalErrors,
    warnings,
    stats: {
      activityCount: activities.length,
      totalDuration: durCheck.total,
      genericErrorsCount: genericErrors.length,
      mathErrorsCount: mathErrors.length
    }
  };
}

module.exports = {
  validateLessonPlanV2,
  checkGenericPedagogicalPhrases,
  verifyMathCalculationsInPlan,
  verifyDuration,
  verifyDifferentiation,
  BLACKLISTED_GENERIC_PATTERNS
};
