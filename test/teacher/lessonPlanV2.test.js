"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const {
  resolveLessonStrategy,
  readingStrategy,
  spellingStrategy,
  vocabularyGrammarStrategy,
  writingStrategy,
  mathConceptStrategy,
  mathPracticeStrategy,
  mathReinforcementStrategy,
  scienceStrategy,
  stemIntegrationStrategy,
  activityHdTnStrategy,
  libraryStrategy
} = require("../../src/teacher/lesson-strategies");

const {
  LessonPlanV2Schema
} = require("../../src/teacher/lesson-plan/lessonPlanV2Schema");

const {
  validateLessonPlanV2,
  checkGenericPedagogicalPhrases,
  verifyMathCalculationsInPlan,
  verifyDuration
} = require("../../src/teacher/qa/pedagogicalQaV2");

const {
  buildSyntheticPlanForStrategy,
  generateLessonPlanV2
} = require("../../src/teacher/generator/lessonPlanGeneratorV2");

test("Phase C - 1: Pedagogical strategy resolution for various disciplines", () => {
  // Reading
  const sReading = resolveLessonStrategy({ canonicalSubject: "Tiếng Việt", lessonType: "reading", normalizedLessonTitle: "Bài 1: Ngày gặp lại (T1)" });
  assert.equal(sReading.type, "reading");

  // Spelling (Nghe-viết: Em yêu mùa hè)
  const sSpelling = resolveLessonStrategy({ canonicalSubject: "Tiếng Việt", lessonType: "spelling_listen_write", normalizedLessonTitle: "Bài 1: Ngày gặp lại (T3) Nghe-viết: Em yêu mùa hè" });
  assert.equal(sSpelling.type, "spelling_listen_write");

  // Vocabulary & Grammar
  const sVocab = resolveLessonStrategy({ canonicalSubject: "Tiếng Việt", lessonType: "vocabulary_grammar", normalizedLessonTitle: "Luyện từ và câu: Từ ngữ chỉ sự vật" });
  assert.equal(sVocab.type, "vocabulary_grammar");

  // Writing
  const sWriting = resolveLessonStrategy({ canonicalSubject: "Tiếng Việt", lessonType: "writing", normalizedLessonTitle: "Luyện viết đoạn: Kể về một việc tốt" });
  assert.equal(sWriting.type, "writing");

  // Math Concept
  const sMathConcept = resolveLessonStrategy({ canonicalSubject: "Toán", lessonType: "concept", normalizedLessonTitle: "Bài 1: Ôn tập các số đến 1000" });
  assert.equal(sMathConcept.type, "concept");

  // Math Practice
  const sMathPractice = resolveLessonStrategy({ canonicalSubject: "Toán", lessonType: "practice", normalizedLessonTitle: "Luyện tập" });
  assert.equal(sMathPractice.type, "practice");

  // Math Reinforcement
  const sMathReinf = resolveLessonStrategy({ canonicalSubject: "Toán", lessonType: "reinforcement", originalSubject: "Toán (TC)" });
  assert.equal(sMathReinf.type, "reinforcement");

  // Science / TNXH
  const sScience = resolveLessonStrategy({ canonicalSubject: "TNXH", lessonType: "discovery", normalizedLessonTitle: "Bài 1: Họ hàng nội, ngoại" });
  assert.equal(sScience.type, "discovery");

  // STEM Integration
  const sStem = resolveLessonStrategy({ canonicalSubject: "TNXH", lessonType: "integrated_stem", parsedAdjustments: { type: "stem" } });
  assert.equal(sStem.type, "integrated_stem");

  // HĐTN
  const sHdTn = resolveLessonStrategy({ canonicalSubject: "HĐTN", lessonType: "flag_ceremony" });
  assert.equal(sHdTn.type, "thematic_activity");

  // Library
  const sLib = resolveLessonStrategy({ canonicalSubject: "Thư viện", lessonType: "library_activity" });
  assert.equal(sLib.type, "library_activity");
});

test("Phase C - 2: Pedagogical QA strictly rejects generic phrases", () => {
  const badActivities = [
    {
      id: "ACT-1",
      name: "Khởi động",
      teacherActions: "GV hướng dẫn, HS thực hiện nhiệm vụ khởi động.",
      studentActions: "HS làm theo hướng dẫn của GV.",
      expectedProducts: ""
    },
    {
      id: "ACT-2",
      name: "Khám phá",
      teacherActions: "GV nhận xét chung câu trả lời của các nhóm.",
      studentActions: "Cả lớp lắng nghe và trật tự.",
      expectedProducts: ""
    }
  ];

  const errors = checkGenericPedagogicalPhrases(badActivities);
  assert.ok(errors.length >= 4, "Should catch multiple generic phrases");
  assert.ok(errors.some(e => e.phrase === "GV hướng dẫn, HS thực hiện"));
  assert.ok(errors.some(e => e.phrase === "HS làm theo hướng dẫn của GV"));
  assert.ok(errors.some(e => e.phrase === "GV nhận xét chung"));
  assert.ok(errors.some(e => e.phrase === "Cả lớp lắng nghe"));
});

test("Phase C - 3: Math QA verifies arithmetic equations and catches calculation bugs", () => {
  const correctActs = [
    {
      id: "ACT-1",
      teacherActions: "Giáo viên hướng dẫn: 120 + 350 = 470, viết 470 vào nháp.",
      studentActions: "Học sinh tính: 5 x 6 = 30.",
      expectedProducts: "Kết quả: 24 : 4 = 6."
    }
  ];
  const noErrors = verifyMathCalculationsInPlan(correctActs);
  assert.equal(noErrors.length, 0, "Correct math should have 0 errors");

  const wrongActs = [
    {
      id: "ACT-1",
      teacherActions: "Giáo viên giải thích: 25 + 35 = 70 cho cả lớp.",
      studentActions: "Học sinh tính nhẩm: 4 x 7 = 26.",
      expectedProducts: ""
    }
  ];
  const mathErrors = verifyMathCalculationsInPlan(wrongActs);
  assert.equal(mathErrors.length, 2, "Should detect exactly 2 incorrect arithmetic calculations");
  assert.equal(mathErrors[0].expectedResult, 60);
  assert.equal(mathErrors[1].expectedResult, 28);
});

test("Phase C - 4: Pedagogical QA verifies activity duration sum", () => {
  const validActs = [
    { id: "A1", durationMinutes: 5 },
    { id: "A2", durationMinutes: 15 },
    { id: "A3", durationMinutes: 10 },
    { id: "A4", durationMinutes: 5 }
  ];
  const res1 = verifyDuration(validActs, 35);
  assert.equal(res1.isValid, true);
  assert.equal(res1.total, 35);

  const invalidActs = [
    { id: "A1", durationMinutes: 5 },
    { id: "A2", durationMinutes: 15 }
  ];
  const res2 = verifyDuration(invalidActs, 35);
  assert.equal(res2.isValid, false);
  assert.equal(res2.total, 20);
  assert.equal(res2.error.code, "DURATION_MISMATCH");
});

test("Phase C - 5: Synthetic lesson generator creates complete LessonPlanV2 conforming to schema", () => {
  const item = {
    id: "item-spelling",
    canonicalSubject: "Tiếng Việt",
    normalizedLessonTitle: "Bài 1: Ngày gặp lại (T3) Nghe-viết: Em yêu mùa hè",
    lessonPart: "T3",
    lessonType: "spelling_listen_write",
    schedulePeriod: 1,
    teachingDate: "2026-09-08",
    dayOfWeek: "Thứ Ba"
  };

  const profile = {
    grade: 3,
    className: "3A",
    defaultDuration: 35,
    subjectBooks: { "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" } }
  };

  const plan = buildSyntheticPlanForStrategy({
    item,
    profile,
    sourceBundle: {},
    blueprint: {},
    strategy: spellingStrategy
  });

  const parsed = LessonPlanV2Schema.safeParse(plan);
  assert.equal(parsed.success, true, "Generated plan must validate cleanly against LessonPlanV2Schema");
  assert.equal(plan.identity.lessonTitle, "Bài 1: Ngày gặp lại (T3) Nghe-viết: Em yêu mùa hè");
  assert.equal(plan.strategy.type, "spelling_listen_write");

  // Pedagogical QA on generated plan
  const qaRes = validateLessonPlanV2(plan, { profile });
  assert.equal(qaRes.isValid, true, "Generated plan must pass Pedagogical QA V2");
  assert.equal(qaRes.fatalErrors.length, 0);
});

test("Phase C - 6: Generator repair loop automatically repairs generic phrases and math bugs", async () => {
  const item = {
    id: "item-math",
    canonicalSubject: "Toán",
    normalizedLessonTitle: "Bài 1: Ôn tập các số đến 1000",
    lessonPart: "T1",
    lessonType: "concept"
  };

  const profile = { grade: 3, className: "3A", defaultDuration: 35 };

  // Craft a plan with intentional violations: generic phrase + arithmetic error + duration mismatch
  const flawedPlan = buildSyntheticPlanForStrategy({
    item,
    profile,
    sourceBundle: {},
    blueprint: {},
    strategy: mathConceptStrategy
  });

  flawedPlan.activities[0].teacherActions = "GV hướng dẫn, HS thực hiện tính 25 + 35 = 70 vào vở.";
  flawedPlan.activities[0].durationMinutes = 10; // Breaks duration

  const initialQa = validateLessonPlanV2(flawedPlan, { profile });
  assert.equal(initialQa.isValid, false, "Initial plan must be invalid");
  assert.ok(initialQa.fatalErrors.some(e => e.code === "GENERIC_PEDAGOGICAL_PHRASE"));
  assert.ok(initialQa.fatalErrors.some(e => e.code === "MATH_CALCULATION_ERROR"));
  assert.ok(initialQa.fatalErrors.some(e => e.code === "DURATION_MISMATCH"));

  // Run through generateLessonPlanV2 with repair loop
  const repairRes = await generateLessonPlanV2({
    item,
    profile,
    options: { mockPlan: flawedPlan }
  });

  assert.equal(repairRes.qaResult.isValid, true, "Plan must be valid after repair loop");
  assert.ok(repairRes.repairRounds >= 1, "Must have executed at least 1 repair round");
  assert.equal(repairRes.plan.metadata.repairCount, repairRes.repairRounds);

  // Check arithmetic was corrected
  assert.ok(repairRes.plan.activities[0].teacherActions.includes("25 + 35 = 60"), "Arithmetic must be fixed to 60");
  // Check generic phrase was replaced
  assert.ok(!repairRes.plan.activities[0].teacherActions.includes("GV hướng dẫn, HS thực hiện"));
  // Check duration was adjusted back to 35
  const durCheck = verifyDuration(repairRes.plan.activities, 35);
  assert.equal(durCheck.isValid, true);
});
