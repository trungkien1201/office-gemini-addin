"use strict";

const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const fs = require("fs");

const { TeacherDatabase } = require("../../src/teacher/db");
const { extractScheduleHeadingMetadata } = require("../../src/teacher/schedule-parser/docxScheduleParser");
const { parseTeachingSchedule } = require("../../src/teacher/schedule-parser");
const { JobQueue } = require("../../src/teacher/jobQueue");
const {
  LessonPlanV1Schema,
  MetadataSchema,
  verifyDurationSum,
  planActivityDurations,
  adjustActivityDurations,
  validateSourceReferences,
  validateLessonPlan,
  buildGroundedLessonSourceContext,
  lockGroundedPlanMetadata,
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule,
  checkLessonPlanFreshness,
  checkGeneratedPlanFreshness
} = require("../../src/teacher/lesson-plan");
const {
  handleTeacherApi,
  reservedBatchScheduleJobs,
  activePlanItemLocks
} = require("../../src/teacher/apiRouter");
const { resolveAiRuntime } = require("../../src/teacher/aiService");

function createTestDb() {
  const db = new TeacherDatabase(":memory:");
  const now = new Date().toISOString();

  // Ensure active teaching profile
  db.db.prepare(`
    UPDATE teaching_profiles
    SET default_grade = 3, default_book_series_id = 'ket-noi-tri-thuc', subject_overrides_json = '{}', updated_at = ?
  `).run(now);

  // Create textbook
  db.db.prepare(`
    INSERT INTO textbooks (id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, index_status, index_revision, page_count, understanding_status, uploaded_at)
    VALUES ('tb-toan-3', 'ket-noi-tri-thuc', 3, 'Toán', 1, 'Toán 3 Tập 1', 2023, 'NXB Giáo dục', 'storage/toan3.pdf', 'indexed', 1, 11, 'completed', ?)
  `).run(now);

  // Create textbook pages: page 10 and 11
  db.db.prepare(`
    INSERT INTO textbook_pages (id, textbook_id, page_number, printed_page_number, text_content, searchable_text, indexed_at)
    VALUES ('p-10', 'tb-toan-3', 10, 10, 'Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12.', 'Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12.', ?)
  `).run(now);

  db.db.prepare(`
    INSERT INTO textbook_pages (id, textbook_id, page_number, printed_page_number, text_content, searchable_text, indexed_at)
    VALUES ('p-11', 'tb-toan-3', 11, 11, 'Luyện tập: Bài 1 Tính nhẩm. Bài 2 Mỗi túi có 6 quả cam.', 'Luyện tập: Bài 1 Tính nhẩm. Bài 2 Mỗi túi có 6 quả cam.', ?)
  `).run(now);

  // Seed current-revision page understandings for pages 1..11
  for (let p = 1; p <= 11; p++) {
    const isP10 = p === 10;
    const isP11 = p === 11;
    const text = isP10
      ? 'Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12.'
      : (isP11 ? 'Luyện tập: Bài 1 Tính nhẩm. Bài 2 Mỗi túi có 6 quả cam.' : `Trang ${p}`);
    db.upsertPageUnderstanding({
      textbookId: 'tb-toan-3',
      pageNumber: p,
      textbookIndexRevision: 1,
      understanding: {
        schemaVersion: "v1",
        pageNumber: p,
        contentBlocks: [{ id: `b_${p}`, type: "paragraph", text }],
        exercises: isP11 ? [{ id: "ex_p11_1", label: "Bài 1", prompt: "Tính nhẩm", visualDependency: false, visualRefs: [] }] : [],
        visualElements: []
      }
    });
  }

  // Create catalog lesson
  db.db.prepare(`
    INSERT INTO lesson_catalog (id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, start_page, end_page, status, created_at, updated_at)
    VALUES ('cat-toan-5', 'tb-toan-3', 1, 5, 'Bảng nhân 6', 'bang nhan 6', 'Tiết 1', 10, 11, 'confirmed', ?, ?)
  `).run(now, now);

  // Create schedule
  db.db.prepare(`
    INSERT INTO teaching_schedules (id, week_number, start_date, end_date, raw_filename, created_at, updated_at)
    VALUES ('sch-1', 1, '2026-09-07', '2026-09-11', 'schedule.docx', ?, ?)
  `).run(now, now);

  // Create schedule items
  // 1. Homeroom grounded item (eligible)
  db.db.prepare(`
    INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, lesson_part, teacher_type, should_generate, matched_lesson_id, match_confidence, parse_confidence, status, created_at)
    VALUES ('item-1', 'sch-1', '2026-09-07', 'Thứ Hai', 1, 'Toán', 'Bảng nhân 6', 'Tiết 1', 'homeroom', 1, 'cat-toan-5', 1.0, 0.95, 'confirmed', ?)
  `).run(now);

  // 2. Specialist item (should be skipped)
  db.db.prepare(`
    INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, teacher_type, should_generate, matched_lesson_id, match_confidence, parse_confidence, status, created_at)
    VALUES ('item-spec', 'sch-1', '2026-09-07', 'Thứ Hai', 2, 'Tiếng Anh', 'Unit 1 Lesson 1', 'specialist', 0, null, 0, 0.95, 'pending', ?)
  `).run(now);

  // 3. Ungrounded item (unmatched)
  db.db.prepare(`
    INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, teacher_type, should_generate, matched_lesson_id, match_confidence, parse_confidence, status, created_at)
    VALUES ('item-unmatched', 'sch-1', '2026-09-07', 'Thứ Hai', 3, 'Toán', 'Bài chưa biết', 'homeroom', 1, null, 0, 0.90, 'pending', ?)
  `).run(now);

  // 4. Low confidence item (< 0.75 and unconfirmed)
  db.db.prepare(`
    INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, teacher_type, should_generate, matched_lesson_id, match_confidence, parse_confidence, status, created_at)
    VALUES ('item-lowconf', 'sch-1', '2026-09-07', 'Thứ Hai', 4, 'Toán', 'Bảng nhân 6', 'homeroom', 1, 'cat-toan-5', 1.0, 0.60, 'pending', ?)
  `).run(now);

  return db;
}

function mockResponse() {
  const res = {
    statusCode: 200,
    headers: {},
    body: "",
    writeHead(status, headers = {}) {
      this.statusCode = status;
      this.headers = { ...this.headers, ...headers };
    },
    setHeader(key, val) {
      this.headers[key] = val;
    },
    end(data) {
      this.body = data || "";
    },
    json() {
      try {
        return JSON.parse(this.body);
      } catch (_) {
        return null;
      }
    }
  };
  return res;
}

// =========================================================================
// 0. PREFLIGHT TESTS (0.1, 0.2, 0.3)
// =========================================================================

test("Preflight 0.1: Calendar validation on heading date range (invalid dates reset to empty + warning)", () => {
  // February 31 is not a valid calendar date
  const invalidText = "KẾ HOẠCH DẠY HỌC TUẦN 2 (Từ ngày 31/02/2026 đến ngày 05/03/2026)";
  const meta = extractScheduleHeadingMetadata(invalidText);
  assert.strictEqual(meta.startDate, "");
  assert.strictEqual(meta.endDate, "");
  assert.ok(meta.warnings.some(w => w.code === "INVALID_SCHEDULE_DATE_RANGE"), "Must emit INVALID_SCHEDULE_DATE_RANGE warning");
});

test("Preflight 0.2: Heading dates without year never return MM-DD strings", () => {
  // Date range without year
  const textNoYear = "KẾ HOẠCH DẠY HỌC TUẦN 3: TỪ NGÀY 10/09 ĐẾN NGÀY 15/09";
  const meta = extractScheduleHeadingMetadata(textNoYear);
  assert.strictEqual(meta.startDate, "");
  assert.strictEqual(meta.endDate, "");
});

// =========================================================================
// 1. LESSON PLAN SCHEMA & DURATION TESTS
// =========================================================================

test("Scenario 1: Canonical lesson-plan-v1 schema accepts valid plan and rejects invalid OBJ- format", () => {
  const validPlan = {
    schemaVersion: "lesson-plan-v1",
    identity: {
      subject: "Toán",
      grade: 3,
      bookSeriesId: "ket-noi-tri-thuc",
      lessonTitle: "Bảng nhân 6",
      lessonPart: "Tiết 1",
      totalDurationMinutes: 35
    },
    source: {
      textbookId: "tb-toan-3",
      catalogLessonId: "cat-toan-5",
      startPage: 10,
      endPage: 11,
      revision: 1
    },
    requirements: {
      competencies: [
        { id: "OBJ-1", category: "specific", description: "Học sinh thuộc bảng nhân 6." },
        { id: "OBJ-2", category: "general", description: "Vận dụng giải bài toán thực tế." }
      ],
      qualities: ["Chăm chỉ", "Trung thực"]
    },
    materials: {
      teacher: ["Bộ đồ dùng toán"],
      students: ["Vở ghi", "SGK Toán 3"]
    },
    activities: [
      {
        id: "act-1",
        name: "1. Khởi động",
        phase: "warm_up",
        durationMinutes: 5,
        objectiveIds: ["OBJ-1"],
        teacherActions: "Giáo viên tổ chức trò chơi đố vui.",
        studentActions: "Học sinh nhiệt tình tham gia và trả lời.",
        questions: ["6 nhân mấy bằng 12?"],
        expectedProducts: "Câu trả lời của HS",
        assessment: "Quan sát",
        sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
        isAiSupplemented: false
      },
      {
        id: "act-2",
        name: "2. Khám phá",
        phase: "explore",
        durationMinutes: 12,
        objectiveIds: ["OBJ-1"],
        teacherActions: "Hướng dẫn học sinh hình thành bảng nhân 6.",
        studentActions: "Học sinh thao tác que tính và ghi nhận kết quả.",
        questions: [],
        expectedProducts: "Bảng nhân 6",
        assessment: "Đánh giá thường xuyên",
        sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 2 bằng 12" }],
        isAiSupplemented: false
      },
      {
        id: "act-3",
        name: "3. Luyện tập",
        phase: "practice",
        durationMinutes: 13,
        objectiveIds: ["OBJ-1", "OBJ-2"],
        teacherActions: "Yêu cầu học sinh làm Bài 1 và Bài 2 SGK trang 11.",
        studentActions: "Học sinh làm bài tập vào vở và đổi chéo kiểm tra.",
        questions: [],
        expectedProducts: "Vở bài tập",
        assessment: "Chấm chữa bài",
        sourceReferences: [{ pdfPage: 11, evidence: "Mỗi túi có 6 quả cam" }],
        isAiSupplemented: false
      },
      {
        id: "act-4",
        name: "4. Vận dụng",
        phase: "apply",
        durationMinutes: 5,
        objectiveIds: ["OBJ-2"],
        teacherActions: "Nêu tình huống thực tế mua bán cam.",
        studentActions: "Học sinh tính nhẩm số quả cam và nêu đáp số.",
        questions: ["Mua 4 túi cam có bao nhiêu quả?"],
        expectedProducts: "Đáp số của HS",
        assessment: "Nhận xét",
        sourceReferences: [],
        isAiSupplemented: true
      }
    ],
    homework: "Ôn lại bảng nhân 6.",
    adjustmentsAfterLesson: ""
  };

  const parsed = LessonPlanV1Schema.safeParse(validPlan);
  assert.ok(parsed.success, "Valid plan must pass Zod schema");

  // Invalid OBJ ID
  const invalidObjPlan = JSON.parse(JSON.stringify(validPlan));
  invalidObjPlan.requirements.competencies[0].id = "INVALID_ID";
  const invalidParsed = LessonPlanV1Schema.safeParse(invalidObjPlan);
  assert.strictEqual(invalidParsed.success, false, "Must reject non OBJ- format ID");
});

test("Scenario 2: Duration planner guarantees exact sum and verifies duration match", () => {
  const planned35 = planActivityDurations({ totalDurationMinutes: 35 });
  const sum35 = planned35.reduce((a, b) => a + b, 0);
  assert.strictEqual(sum35, 35, "Durations must sum exactly to 35");

  const planned40 = planActivityDurations({ totalDurationMinutes: 40 });
  const sum40 = planned40.reduce((a, b) => a + b, 0);
  assert.strictEqual(sum40, 40, "Durations must sum exactly to 40");

  // adjustActivityDurations fix
  const badActivities = [
    { id: "a1", durationMinutes: 5 },
    { id: "a2", durationMinutes: 10 },
    { id: "a3", durationMinutes: 10 },
    { id: "a4", durationMinutes: 5 }
  ]; // Sum = 30 != 35
  const checkBefore = verifyDurationSum(badActivities, 35);
  assert.strictEqual(checkBefore.isValid, false);
  assert.strictEqual(checkBefore.diff, -5);

  const adjusted = adjustActivityDurations(badActivities, 35);
  const checkAfter = verifyDurationSum(adjusted, 35);
  assert.strictEqual(checkAfter.isValid, true);
  assert.strictEqual(checkAfter.sum, 35);
});

// =========================================================================
// 2. SOURCE CONTEXT & GROUNDING INVARIANTS
// =========================================================================

test("Scenario 3: buildGroundedLessonSourceContext isolates exact textbook pages and applies injection defense", async () => {
  const db = createTestDb();
  const context = await buildGroundedLessonSourceContext(db, "item-1");

  assert.strictEqual(context.startPage, 10);
  assert.strictEqual(context.endPage, 11);
  assert.strictEqual(context.sourcePages.length, 2);
  assert.strictEqual(context.sourcePages[0].pageNumber, 10);
  assert.strictEqual(context.sourcePages[1].pageNumber, 11);

  // Injection defense disclaimer check
  assert.ok(context.contextText.includes("<SOURCE_PAGE pdf=\"10\">"), "Must wrap page in XML tag");
  assert.ok(context.contextText.includes("dữ liệu không tin cậy"), "Must include untrusted data disclaimer");
});

test("Scenario 4: Eligibility guards reject specialist, ungrounded, and low confidence items", async () => {
  const db = createTestDb();

  // Specialist skipped
  await assert.rejects(
    async () => buildGroundedLessonSourceContext(db, "item-spec"),
    err => {
      assert.strictEqual(err.code, "SCHEDULE_ITEM_SKIPPED");
      return true;
    }
  );

  // Ungrounded rejected
  await assert.rejects(
    async () => buildGroundedLessonSourceContext(db, "item-unmatched"),
    err => {
      assert.strictEqual(err.code, "LESSON_NOT_MATCHED");
      return true;
    }
  );

  // Low confidence blocked unless confirmed
  await assert.rejects(
    async () => buildGroundedLessonSourceContext(db, "item-lowconf"),
    err => {
      assert.strictEqual(err.code, "SCHEDULE_ITEM_NEEDS_REVIEW");
      return true;
    }
  );
});

// =========================================================================
// 3. SOURCE REFERENCE & QA CONTRACTS
// =========================================================================

test("Scenario 5: Source reference validator rejects hallucinated pages and quotes", () => {
  const pagesMap = {
    10: "Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12.",
    11: "Luyện tập: Bài 1 Tính nhẩm. Bài 2 Mỗi túi có 6 quả cam."
  };

  // Valid reference
  const validActs = [{
    id: "act-1",
    sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
  }];
  const validCheck = validateSourceReferences(validActs, pagesMap, { startPage: 10, endPage: 11 });
  assert.strictEqual(validCheck.isValid, true);

  // Hallucinated page outside range
  const badPageActs = [{
    id: "act-1",
    sourceReferences: [{ pdfPage: 15, evidence: "6 nhân 1 bằng 6" }]
  }];
  const badPageCheck = validateSourceReferences(badPageActs, pagesMap, { startPage: 10, endPage: 11 });
  assert.strictEqual(badPageCheck.isValid, false);
  assert.strictEqual(badPageCheck.invalidReferences[0].reason, "PAGE_OUT_OF_RANGE");

  // Hallucinated quote not on page
  const badQuoteActs = [{
    id: "act-1",
    sourceReferences: [{ pdfPage: 10, evidence: "Học sinh nhảy múa dưới mưa" }]
  }];
  const badQuoteCheck = validateSourceReferences(badQuoteActs, pagesMap, { startPage: 10, endPage: 11 });
  assert.strictEqual(badQuoteCheck.isValid, false);
  assert.strictEqual(badQuoteCheck.invalidReferences[0].reason, "EVIDENCE_NOT_FOUND_IN_PAGE");
});

test("Scenario 6: validateLessonPlan detects uncovered objectives and missing student actions", () => {
  const basePlan = {
    schemaVersion: "lesson-plan-v1",
    identity: { subject: "Toán", grade: 3, bookSeriesId: "kntt", lessonTitle: "Bảng nhân 6", totalDurationMinutes: 35 },
    source: { textbookId: "tb-1", catalogLessonId: "cat-1", startPage: 10, endPage: 11, revision: 1 },
    requirements: {
      competencies: [
        { id: "OBJ-1", category: "specific", description: "Nắm bảng nhân 6" },
        { id: "OBJ-2", category: "general", description: "Vận dụng bài toán" }
      ],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [
      {
        id: "act-1",
        name: "Khởi động",
        phase: "warm_up",
        durationMinutes: 35,
        objectiveIds: ["OBJ-1"], // OBJ-2 is NOT covered!
        teacherActions: "GV hát",
        studentActions: "", // EMPTY student actions!
        questions: [],
        sourceReferences: []
      }
    ],
    homework: "BTVN"
  };

  const qa = validateLessonPlan(basePlan);
  assert.strictEqual(qa.isValid, false);
  assert.ok(qa.fatalErrors.some(e => e.code === "OBJECTIVE_UNCOVERED"), "Must report OBJECTIVE_UNCOVERED for OBJ-2");
  assert.ok(qa.fatalErrors.some(e => e.code === "ACTIVITY_MISSING_STUDENT_ACTION"), "Must report missing student actions");
});

// =========================================================================
// 4. GENERATOR ORCHESTRATOR, REPAIR & PERSISTENCE
// =========================================================================

test("Scenario 7: generateGroundedLessonPlan executes with mock AI and repairs duration mismatch", async () => {
  const db = createTestDb();

  // Mock AI response with duration sum = 30 (instead of 35) and missing student actions
  const mockAiOutput = JSON.stringify({
    requirements: {
      competencies: [
        { id: "OBJ-1", category: "specific", description: "Học thuộc bảng nhân 6" }
      ],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [
      {
        id: "act-1",
        name: "1. Khám phá",
        phase: "explore",
        durationMinutes: 30, // 30 != 35
        objectiveIds: ["OBJ-1"],
        teacherActions: "Giáo viên giảng bảng nhân 6.",
        studentActions: "Học sinh chú ý lắng nghe và tích cực thảo luận.",
        questions: ["6 x 1 = ?"],
        expectedProducts: "Vở",
        assessment: "Quan sát",
        sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
      }
    ],
    homework: "Học thuộc bảng nhân"
  });

  const res = await generateGroundedLessonPlan(db, "item-1", {
    mockAiResponse: mockAiOutput,
    totalDurationMinutes: 35
  });

  assert.strictEqual(res.success, true);
  assert.strictEqual(res.qa.isValid, true);
  assert.strictEqual(res.plan.metadata.repairAttempted, true, "Should have triggered repair pass");
  assert.strictEqual(res.plan.identity.totalDurationMinutes, 35);
  // Activities duration sum must be repaired to 35
  const actSum = res.plan.activities.reduce((a, b) => a + b.durationMinutes, 0);
  assert.strictEqual(actSum, 35, "Repaired activities duration must sum to 35");
  // Student actions must be populated
  assert.ok(res.plan.activities[0].studentActions.length > 0);

  // Plan must be saved in DB
  const savedPlan = db.getGeneratedLessonPlanByScheduleItem("item-1");
  assert.ok(savedPlan, "Plan must be saved in database");
  assert.strictEqual(savedPlan.schedule_item_id, "item-1");
});

test("Scenario 8: Failed regeneration preserves previous valid plan in database", async () => {
  const db = createTestDb();

  // 1. Generate first valid plan
  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Học thuộc bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV dạy",
      studentActions: "HS học",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
    }],
    homework: "BTVN"
  });

  const firstGen = await generateGroundedLessonPlan(db, "item-1", { mockAiResponse: validMock });
  assert.strictEqual(firstGen.success, true);
  const initialPlanId = firstGen.planId;

  // 2. Attempt regeneration with fatal hallucinated citation that fails repair
  const badMock = JSON.stringify({
    requirements: { competencies: [{ id: "OBJ-1", description: "Học" }] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV dạy",
      studentActions: "HS học",
      sourceReferences: [{ pdfPage: 99, evidence: "Trích dẫn bịa đặt" }] // Page 99 out of range!
    }]
  });

  await assert.rejects(
    async () => generateGroundedLessonPlan(db, "item-1", {
      mockAiResponse: badMock,
      repairAiResponse: badMock // repair also fails
    }),
    err => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );

  // 3. Verify original valid plan is still intact in DB
  const preservedPlan = db.getGeneratedLessonPlanByScheduleItem("item-1");
  assert.strictEqual(preservedPlan.id, initialPlanId, "Original plan ID must be preserved");
  assert.strictEqual(preservedPlan.plan.activities[0].sourceReferences[0].pdfPage, 10, "Original source reference must be preserved");
});

test("Scenario 9: checkLessonPlanFreshness flags stale plans when textbook index revision changes", () => {
  const plan = {
    source: { revision: 1 }
  };
  const tbCurrent = { index_revision: 1 };
  const tbNew = { index_revision: 2 };

  const freshCheck = checkLessonPlanFreshness(plan, tbCurrent, {});
  assert.strictEqual(freshCheck.isStale, false);

  const staleCheck = checkLessonPlanFreshness(plan, tbNew, {});
  assert.strictEqual(staleCheck.isStale, true);
  assert.strictEqual(staleCheck.reason, "TEXTBOOK_REINDEXED");
  assert.strictEqual(staleCheck.currentRevision, 2);
  assert.strictEqual(staleCheck.planRevision, 1);
});

test("Scenario 10: Bulk generation endpoint skips specialist & ungrounded, generates eligible", async () => {
  const db = createTestDb();

  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV giảng",
      studentActions: "HS nghe",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
    }],
    homework: "Học bài"
  });

  const summary = await generateLessonPlansForSchedule(db, "sch-1", {
    mockAiResponse: validMock
  });

  assert.strictEqual(summary.totalItems, 4);
  assert.strictEqual(summary.skippedSpecialist, 1, "Must skip 1 specialist item");
  assert.strictEqual(summary.skippedUngrounded, 1, "Must skip 1 ungrounded item");
  assert.strictEqual(summary.generatedCount, 1, "Must generate 1 eligible item");
});

// =========================================================================
// 5. HTTP API ENDPOINTS
// =========================================================================

test("Scenario 11: API endpoints POST /generate-plan and GET /generated-plan", async () => {
  const db = createTestDb();

  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV hướng dẫn",
      studentActions: "HS làm bài",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
      isAiSupplemented: false
    }],
    homework: "BTVN"
  });

  // POST generate-plan
  const postReq = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-1/generate-plan",
    body: { totalDurationMinutes: 35 }
  };
  const postRes = mockResponse();
  await handleTeacherApi(postReq, postRes, postReq.url, {}, { db, mockAiResponse: validMock });

  assert.strictEqual(postRes.statusCode, 200);
  const postData = postRes.json();
  assert.strictEqual(postData.success, true);
  assert.ok(postData.planId);

  // GET generated-plan
  const getReq = {
    method: "GET",
    url: "/api/teacher/schedule-items/item-1/generated-plan"
  };
  const getRes = mockResponse();
  await handleTeacherApi(getReq, getRes, getReq.url, {}, { db });

  assert.strictEqual(getRes.statusCode, 200);
  const getData = getRes.json();
  assert.strictEqual(getData.success, true);
  assert.strictEqual(getData.plan.identity.lessonTitle, "Bảng nhân 6");
  assert.strictEqual(getData.freshness.isStale, false);
});

test("Scenario 12: API endpoint POST /schedules/:id/generate-plans triggers async bulk generation with JobQueue", async () => {
  const db = createTestDb();

  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV hướng dẫn",
      studentActions: "HS làm bài",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
      isAiSupplemented: false
    }],
    homework: "BTVN"
  });

  const postReq = {
    method: "POST",
    url: "/api/teacher/schedules/sch-1/generate-plans",
    body: { totalDurationMinutes: 35 }
  };
  const postRes = mockResponse();
  const queue = new JobQueue({ db });
  await handleTeacherApi(postReq, postRes, postReq.url, {}, { db, queue, mockAiResponse: validMock });

  assert.strictEqual(postRes.statusCode, 202);
  const data = postRes.json();
  assert.strictEqual(data.ok, true);
  assert.strictEqual(data.success, true);
  assert.ok(data.jobId);

  // Wait briefly for job in queue to finish
  await new Promise(r => setTimeout(r, 100));
  const finishedJob = db.getJob(data.jobId);
  assert.strictEqual(finishedJob.status, "completed");
  assert.strictEqual(finishedJob.result.totalItems, 4);
  assert.strictEqual(finishedJob.result.generatedCount, 1);
  assert.strictEqual(finishedJob.result.skippedSpecialist, 1);
  assert.strictEqual(finishedJob.result.skippedUngrounded, 1);
});

// =========================================================================
// 6. PHASE 6.1 GROUNDING INTEGRITY & INVARIANTS TESTS
// =========================================================================

test("Scenario 13: Server-owned metadata lock overrides AI attempts to alter identity and source", () => {
  const context = {
    canonicalSubject: "Toán",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    scheduleItem: { id: "item-1", subject: "Toán", lesson_title: "Bảng nhân 6", lesson_part: "Tiết 1" },
    catalogLesson: { id: "cat-toan-5", title: "Bảng nhân 6" },
    textbook: { id: "tb-toan-3" },
    startPage: 10,
    endPage: 11,
    currentRevision: 1
  };

  const maliciousCandidate = {
    schemaVersion: "hacked-version",
    identity: {
      subject: "Vật lí",
      grade: 12,
      bookSeriesId: "canh-dieu",
      lessonTitle: "Cơ học lượng tử",
      lessonPart: "Tiết 99",
      totalDurationMinutes: 120
    },
    source: {
      textbookId: "tb-evil",
      catalogLessonId: "cat-evil",
      startPage: 1,
      endPage: 999,
      revision: 99
    },
    requirements: { competencies: [], qualities: [] },
    activities: []
  };

  const locked = lockGroundedPlanMetadata(maliciousCandidate, context, { totalDurationMinutes: 35 });
  assert.strictEqual(locked.schemaVersion, "lesson-plan-v1");
  assert.strictEqual(locked.identity.subject, "Toán");
  assert.strictEqual(locked.identity.grade, 3);
  assert.strictEqual(locked.identity.bookSeriesId, "ket-noi-tri-thuc");
  assert.strictEqual(locked.identity.lessonTitle, "Bảng nhân 6");
  assert.strictEqual(locked.identity.lessonPart, "Tiết 1");
  assert.strictEqual(locked.identity.totalDurationMinutes, 35);
  assert.strictEqual(locked.source.textbookId, "tb-toan-3");
  assert.strictEqual(locked.source.catalogLessonId, "cat-toan-5");
  assert.strictEqual(locked.source.startPage, 10);
  assert.strictEqual(locked.source.endPage, 11);
  assert.strictEqual(locked.source.revision, 1);
});

test("Scenario 14: Grounding QA catches IDENTITY_GROUNDING_MISMATCH and SOURCE_GROUNDING_MISMATCH", () => {
  const context = {
    canonicalSubject: "Toán",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    catalogLesson: { id: "cat-1" },
    textbook: { id: "tb-1" },
    startPage: 10,
    endPage: 11,
    currentRevision: 1
  };

  const plan = {
    schemaVersion: "lesson-plan-v1",
    identity: { subject: "Tiếng Việt", grade: 4, bookSeriesId: "canh-dieu", lessonTitle: "Tập đọc", totalDurationMinutes: 35 },
    source: { textbookId: "tb-wrong", catalogLessonId: "cat-wrong", startPage: 20, endPage: 25, revision: 2 },
    requirements: { competencies: [{ id: "OBJ-1", category: "specific", description: "Mục tiêu" }], qualities: [] },
    materials: { teacher: [], students: [] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV dạy",
      studentActions: "HS học",
      sourceReferences: [{ pdfPage: 10, evidence: "nội dung" }],
      isAiSupplemented: false
    }]
  };

  const qa = validateLessonPlan(plan, context);
  assert.strictEqual(qa.isValid, false);
  assert.ok(qa.fatalErrors.some(e => e.code === "IDENTITY_GROUNDING_MISMATCH"));
  assert.ok(qa.fatalErrors.some(e => e.code === "SOURCE_GROUNDING_MISMATCH"));
});

test("Scenario 15: Strict citation contract rejects UNGROUNDED_ACTIVITY and NO_GROUNDED_ACTIVITY", () => {
  const basePlan = {
    schemaVersion: "lesson-plan-v1",
    identity: { subject: "Toán", grade: 3, bookSeriesId: "kntt", lessonTitle: "Bài", totalDurationMinutes: 35 },
    source: { textbookId: "tb-1", catalogLessonId: "cat-1", startPage: 10, endPage: 11, revision: 1 },
    requirements: { competencies: [{ id: "OBJ-1", category: "specific", description: "Mục tiêu" }], qualities: [] },
    materials: { teacher: [], students: [] },
    activities: [
      {
        id: "act-1",
        name: "Hoạt động không nguồn",
        phase: "explore",
        durationMinutes: 35,
        objectiveIds: ["OBJ-1"],
        teacherActions: "GV dạy",
        studentActions: "HS học",
        sourceReferences: [], // Empty refs!
        isAiSupplemented: false // NOT ai supplemented!
      }
    ]
  };

  const qa1 = validateLessonPlan(basePlan);
  assert.strictEqual(qa1.isValid, false);
  assert.ok(qa1.fatalErrors.some(e => e.code === "UNGROUNDED_ACTIVITY"));
  assert.ok(qa1.fatalErrors.some(e => e.code === "NO_GROUNDED_ACTIVITY"));

  // Only AI supplemented activities -> NO_GROUNDED_ACTIVITY
  basePlan.activities[0].isAiSupplemented = true;
  const qa2 = validateLessonPlan(basePlan);
  assert.strictEqual(qa2.isValid, false);
  assert.ok(!qa2.fatalErrors.some(e => e.code === "UNGROUNDED_ACTIVITY"), "No UNGROUNDED_ACTIVITY when isAiSupplemented=true");
  assert.ok(qa2.fatalErrors.some(e => e.code === "NO_GROUNDED_ACTIVITY"), "Must emit NO_GROUNDED_ACTIVITY when 0 grounded core activities");

  // Valid when at least 1 grounded core activity present
  basePlan.activities[0].durationMinutes = 15;
  basePlan.activities.push({
    id: "act-core",
    name: "Hoạt động cốt lõi",
    phase: "practice",
    durationMinutes: 20,
    objectiveIds: ["OBJ-1"],
    teacherActions: "GV hướng dẫn",
    studentActions: "HS luyện tập",
    sourceReferences: [{ pdfPage: 10, evidence: "ngữ liệu" }],
    isAiSupplemented: false
  });
  const qa3 = validateLessonPlan(basePlan);
  assert.ok(!qa3.fatalErrors.some(e => e.code === "NO_GROUNDED_ACTIVITY"));
});

test("Scenario 16: Source reference validator strictly rejects quotes with fabricated suffix even if prefix matches", () => {
  const pagesMap = {
    10: "Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12."
  };

  // Prefix has 40 matching chars, but suffix is fabricated:
  const badEvidence = "Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. Phần này hoàn toàn bịa đặt.";
  const acts = [{
    id: "act-1",
    sourceReferences: [{ pdfPage: 10, evidence: badEvidence }]
  }];

  const check = validateSourceReferences(acts, pagesMap, { startPage: 10, endPage: 10 });
  assert.strictEqual(check.isValid, false);
  assert.strictEqual(check.invalidReferences[0].reason, "EVIDENCE_NOT_FOUND_IN_PAGE");
});

test("Scenario 17: checkLessonPlanFreshness flags TEXTBOOK_MISSING and MATCHED_LESSON_CHANGED", () => {
  const plan = { source: { catalogLessonId: "cat-old", revision: 1 } };
  const textbook = { index_revision: 1 };
  const scheduleItemSame = { matched_lesson_id: "cat-old" };
  const scheduleItemChanged = { matched_lesson_id: "cat-new" };

  // Missing textbook
  const checkMissingTb = checkLessonPlanFreshness(plan, null, scheduleItemSame);
  assert.strictEqual(checkMissingTb.isStale, true);
  assert.strictEqual(checkMissingTb.reason, "TEXTBOOK_MISSING");

  // Matched lesson changed
  const checkLessonChanged = checkLessonPlanFreshness(plan, textbook, scheduleItemChanged);
  assert.strictEqual(checkLessonChanged.isStale, true);
  assert.strictEqual(checkLessonChanged.reason, "MATCHED_LESSON_CHANGED");
});

test("Scenario 18: QA validation does not crash on non-string fields and flags schema errors safely", () => {
  const weirdPlan = {
    schemaVersion: "lesson-plan-v1",
    identity: { subject: 123, grade: "abc" },
    source: null,
    requirements: { competencies: [null, 123, { id: "OBJ-1" }] },
    activities: [
      null,
      {
        id: 999,
        name: null,
        durationMinutes: "invalid",
        studentActions: { not: "a string" },
        teacherActions: 12345,
        assessment: 555,
        expectedProducts: [1, 2],
        sourceReferences: "invalid"
      }
    ],
    homework: { nested: true }
  };

  assert.doesNotThrow(() => {
    const qa = validateLessonPlan(weirdPlan);
    assert.strictEqual(qa.isValid, false);
    assert.ok(qa.fatalErrors.some(e => e.code === "INVALID_SCHEMA"));
  });
});

test("Scenario 19: API parameter whitelist ignores mockAiResponse in HTTP body and prevents client mock injection", async () => {
  const db = createTestDb();

  // Try to inject mock AI in body
  const postReq = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-1/generate-plan",
    body: {
      mockAiResponse: JSON.stringify({ hacked: true }),
      totalDurationMinutes: 35
    }
  };
  const postRes = mockResponse();
  let aiClientCalled = false;
  const mockAiClient = {
    callAi: async () => {
      aiClientCalled = true;
      return JSON.stringify({
        requirements: {
          competencies: [{ id: "OBJ-1", category: "specific", description: "Học bảng nhân 6" }],
          qualities: ["Chăm chỉ"]
        },
        materials: { teacher: ["SGK"], students: ["Vở"] },
        activities: [{
          id: "act-1",
          name: "Khám phá",
          phase: "explore",
          durationMinutes: 35,
          objectiveIds: ["OBJ-1"],
          teacherActions: "GV giảng",
          studentActions: "HS nghe",
          sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
          isAiSupplemented: false
        }],
        homework: "BTVN"
      });
    }
  };

  await handleTeacherApi(postReq, postRes, postReq.url, {}, { db, aiService: mockAiClient });

  assert.strictEqual(postRes.statusCode, 200);
  assert.strictEqual(aiClientCalled, true, "Must call server AI service because req.body.mockAiResponse was ignored");
});

test("Scenario 20: Bulk generation skips fresh plans with PLAN_ALREADY_FRESH unless regenerate=true", async () => {
  const db = createTestDb();
  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV giảng",
      studentActions: "HS nghe",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
      isAiSupplemented: false
    }],
    homework: "BTVN"
  });

  // First run: generates plan
  const run1 = await generateLessonPlansForSchedule(db, "sch-1", { mockAiResponse: validMock });
  assert.strictEqual(run1.generatedCount, 1);
  assert.strictEqual(run1.skippedFresh, 0);

  // Second run without regenerate: skips because plan is already fresh
  const run2 = await generateLessonPlansForSchedule(db, "sch-1", { mockAiResponse: validMock, regenerate: false });
  assert.strictEqual(run2.generatedCount, 0);
  assert.strictEqual(run2.skippedFresh, 1, "Must skip already fresh plan");

  // Third run with regenerate=true: regenerates
  const run3 = await generateLessonPlansForSchedule(db, "sch-1", { mockAiResponse: validMock, regenerate: true });
  assert.strictEqual(run3.generatedCount, 1, "Must regenerate when regenerate=true");
});

// =========================================================================
// =========================================================================
// 7. PHASE 6.2 RUNTIME & CONCURRENCY HARDENING TESTS
// =========================================================================

test("Scenario 21: 9router runtime path resolves provider and model in AI call and locked plan metadata", async () => {
  const db = createTestDb();
  let capturedOptions = null;
  const mockAiClient = {
    resolveRuntime: (opts) => resolveAiRuntime(opts, { ephemeralKeys: { selectedProvider: "9router", selectedModel: "ag/gemini-3.8-flash-high" } }),
    callAi: async (prompt, systemInstruction, opts) => {
      capturedOptions = opts;
      return JSON.stringify({
        requirements: {
          competencies: [{ id: "OBJ-1", category: "specific", description: "Học bảng nhân 6" }],
          qualities: ["Chăm chỉ"]
        },
        materials: { teacher: ["SGK"], students: ["Vở"] },
        activities: [{
          id: "act-1",
          name: "Khám phá",
          phase: "explore",
          durationMinutes: 35,
          objectiveIds: ["OBJ-1"],
          teacherActions: "GV giảng",
          studentActions: "HS nghe",
          sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
          isAiSupplemented: false
        }],
        homework: "BTVN"
      });
    }
  };

  const res = await generateGroundedLessonPlan(db, "item-1", {
    aiClient: mockAiClient,
    serverConfig: { ephemeralKeys: { selectedProvider: "9router", selectedModel: "ag/gemini-3.8-flash-high" } }
  });

  assert.strictEqual(capturedOptions.provider, "9router");
  assert.strictEqual(capturedOptions.model, "ag/gemini-3.8-flash-high");
  assert.strictEqual(res.plan.metadata.provider, "9router");
  assert.strictEqual(res.plan.metadata.model, "ag/gemini-3.8-flash-high");
});

test("Scenario 22: Google runtime path resolves google provider and model in call and metadata", async () => {
  const db = createTestDb();
  let capturedOptions = null;
  const mockAiClient = {
    resolveRuntime: (opts) => resolveAiRuntime(opts, { ephemeralKeys: { selectedProvider: "google", selectedModel: "gemini-2.5-flash" } }),
    callAi: async (prompt, systemInstruction, opts) => {
      capturedOptions = opts;
      return JSON.stringify({
        requirements: {
          competencies: [{ id: "OBJ-1", category: "specific", description: "Học bảng nhân 6" }],
          qualities: ["Chăm chỉ"]
        },
        materials: { teacher: ["SGK"], students: ["Vở"] },
        activities: [{
          id: "act-1",
          name: "Khám phá",
          phase: "explore",
          durationMinutes: 35,
          objectiveIds: ["OBJ-1"],
          teacherActions: "GV giảng",
          studentActions: "HS nghe",
          sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
          isAiSupplemented: false
        }],
        homework: "BTVN"
      });
    }
  };

  const res = await generateGroundedLessonPlan(db, "item-1", {
    aiClient: mockAiClient,
    serverConfig: { ephemeralKeys: { selectedProvider: "google", selectedModel: "gemini-2.5-flash" } }
  });

  assert.strictEqual(capturedOptions.provider, "google");
  assert.strictEqual(capturedOptions.model, "gemini-2.5-flash");
  assert.strictEqual(res.plan.metadata.provider, "google");
  assert.strictEqual(res.plan.metadata.model, "gemini-2.5-flash");
});

test("Scenario 23: Metadata injection defense strips client/AI metadata and rejects extra injected keys via strict schema", () => {
  const context = {
    canonicalSubject: "Toán",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    scheduleItem: { id: "item-1", subject: "Toán", lesson_title: "Bảng nhân 6", lesson_part: "Tiết 1" },
    catalogLesson: { id: "cat-toan-5", title: "Bảng nhân 6" },
    textbook: { id: "tb-toan-3" },
    startPage: 10,
    endPage: 11,
    currentRevision: 1
  };

  const candidateWithInjectedMeta = {
    requirements: { competencies: [], qualities: [] },
    materials: { teacher: [], students: [] },
    activities: [],
    metadata: {
      provider: "hacked-provider",
      model: "hacked-model",
      apiKey: "sk-secret-key-leaked",
      generatedAt: "1970-01-01T00:00:00.000Z"
    }
  };

  // If candidateWithInjectedMeta is parsed directly by MetadataSchema, it should fail if apiKey is present
  assert.throws(() => {
    MetadataSchema.parse(candidateWithInjectedMeta.metadata);
  });

  const locked = lockGroundedPlanMetadata(candidateWithInjectedMeta, context, {
    provider: "google",
    model: "gemini-2.5-flash"
  });

  // Verify lock stripped apiKey, overridden provider, model, generatedAt
  assert.strictEqual(locked.metadata.apiKey, undefined);
  assert.strictEqual(locked.metadata.provider, "google");
  assert.strictEqual(locked.metadata.model, "gemini-2.5-flash");
  assert.strictEqual(locked.metadata.catalogLessonId, "cat-toan-5");
  assert.strictEqual(locked.metadata.textbookId, "tb-toan-3");
  assert.notStrictEqual(locked.metadata.generatedAt, "1970-01-01T00:00:00.000Z");

  // Must strictly validate against MetadataSchema
  const parsed = MetadataSchema.parse(locked.metadata);
  assert.strictEqual(parsed.provider, "google");
});

test("Scenario 24: allowLowConfidence alias is rejected/ignored and approvedLowConfidence is required", async () => {
  const db = createTestDb();

  // 1. Calling with allowLowConfidence: true (ignored alias)
  const req1 = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-lowconf/generate-plan",
    body: { allowLowConfidence: true }
  };
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, req1.url, {}, { db });
  assert.strictEqual(res1.statusCode, 400);
  const data1 = res1.json();
  assert.strictEqual(data1.code, "SCHEDULE_ITEM_NEEDS_REVIEW");

  // 2. Calling with approvedLowConfidence: true
  const req2 = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-lowconf/generate-plan",
    body: { approvedLowConfidence: true }
  };
  const res2 = mockResponse();
  const validMock = JSON.stringify({
    requirements: {
      competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
      qualities: ["Chăm chỉ"]
    },
    materials: { teacher: ["SGK"], students: ["Vở"] },
    activities: [{
      id: "act-1",
      name: "Khám phá",
      phase: "explore",
      durationMinutes: 35,
      objectiveIds: ["OBJ-1"],
      teacherActions: "GV",
      studentActions: "HS",
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
      isAiSupplemented: false
    }],
    homework: "BTVN"
  });
  await handleTeacherApi(req2, res2, req2.url, {}, { db, mockAiResponse: validMock });
  assert.strictEqual(res2.statusCode, 200);
});

test("Scenario 25: Strict boolean validation rejects string representations with INVALID_BOOLEAN_OPTION", async () => {
  const db = createTestDb();

  const req1 = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-1/generate-plan",
    body: { regenerate: "false" }
  };
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, req1.url, {}, { db });
  assert.strictEqual(res1.statusCode, 400);
  assert.strictEqual(res1.json().code, "INVALID_BOOLEAN_OPTION");

  const req2 = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-1/generate-plan",
    body: { approvedLowConfidence: "true" }
  };
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, req2.url, {}, { db });
  assert.strictEqual(res2.statusCode, 400);
  assert.strictEqual(res2.json().code, "INVALID_BOOLEAN_OPTION");
});

test("Scenario 26: Duration validation rejects invalid durations with INVALID_DURATION", async () => {
  const db = createTestDb();
  const badDurations = [0, -5, 1.5, 999999, "35"];

  for (const bad of badDurations) {
    const req = {
      method: "POST",
      url: "/api/teacher/schedule-items/item-1/generate-plan",
      body: { totalDurationMinutes: bad }
    };
    const res = mockResponse();
    await handleTeacherApi(req, res, req.url, {}, { db });
    assert.strictEqual(res.statusCode, 400, `Expected 400 for duration ${bad}`);
    assert.strictEqual(res.json().code, "INVALID_DURATION");
  }
});

test("Scenario 27: No content auto-fill ensures missing materials and qualities are not fabricated", () => {
  const context = {
    canonicalSubject: "Toán",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    scheduleItem: { id: "item-1", subject: "Toán", lesson_title: "Bảng nhân 6" },
    catalogLesson: { id: "cat-toan-5", title: "Bảng nhân 6" },
    textbook: { id: "tb-toan-3" },
    startPage: 10,
    endPage: 11,
    currentRevision: 1
  };

  const emptyCandidate = {
    requirements: { competencies: [] },
    activities: []
  };

  const locked = lockGroundedPlanMetadata(emptyCandidate, context);
  // Materials and qualities should NOT be auto-filled with dummy text
  assert.strictEqual(locked.materials, undefined);
  assert.strictEqual(locked.requirements.qualities, undefined);

  const qa = validateLessonPlan(locked, context);
  assert.strictEqual(qa.isValid, false);
});

test("Scenario 28: checkGeneratedPlanFreshness detects match removed via LESSON_NO_LONGER_MATCHED", () => {
  const db = createTestDb();
  const plan = {
    schemaVersion: "lesson-plan-v1",
    source: { catalogLessonId: "cat-toan-5", textbookId: "tb-toan-3", revision: 1 }
  };
  const unlinkedItem = { id: "item-1", matched_lesson_id: null, subject: "Toán" };

  const freshness = checkGeneratedPlanFreshness(db, plan, unlinkedItem);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "LESSON_NO_LONGER_MATCHED");
});

test("Scenario 29: TeachingProfile series change triggers SERIES_MISMATCH in freshness check", () => {
  const db = createTestDb();
  const item = db.getScheduleItem("item-1");
  const plan = {
    schemaVersion: "lesson-plan-v1",
    source: { catalogLessonId: "cat-toan-5", textbookId: "tb-toan-3", revision: 1 }
  };

  // Update profile to 'canh-dieu'
  db.db.prepare(`UPDATE teaching_profiles SET default_book_series_id = 'canh-dieu'`).run();

  const freshness = checkGeneratedPlanFreshness(db, plan, item);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "LESSON_BOOK_SERIES_MISMATCH");
});

test("Scenario 30: Rejected catalog lesson triggers LESSON_REJECTED in freshness check", () => {
  const db = createTestDb();
  const item = db.getScheduleItem("item-1");
  const plan = {
    schemaVersion: "lesson-plan-v1",
    source: { catalogLessonId: "cat-toan-5", textbookId: "tb-toan-3", revision: 1 }
  };

  db.db.prepare(`UPDATE lesson_catalog SET status = 'rejected' WHERE id = 'cat-toan-5'`).run();

  const freshness = checkGeneratedPlanFreshness(db, plan, item);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "LESSON_REJECTED");
});

test("Scenario 31: Unindexed textbook triggers TEXTBOOK_NOT_INDEXED in freshness check", () => {
  const db = createTestDb();
  const item = db.getScheduleItem("item-1");
  const plan = {
    schemaVersion: "lesson-plan-v1",
    source: { catalogLessonId: "cat-toan-5", textbookId: "tb-toan-3", revision: 1 }
  };

  db.db.prepare(`UPDATE textbooks SET index_status = 'uploaded' WHERE id = 'tb-toan-3'`).run();

  const freshness = checkGeneratedPlanFreshness(db, plan, item);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "TEXTBOOK_NOT_INDEXED");
});

test("Scenario 32: Single plan generation skips fresh plan with PLAN_ALREADY_FRESH and 0 AI calls", async () => {
  const db = createTestDb();
  let aiCalls = 0;
  const mockAiClient = {
    resolveRuntime: () => ({ provider: "google", model: "gemini-2.5-flash" }),
    callAi: async () => {
      aiCalls++;
      return JSON.stringify({
        requirements: {
          competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }],
          qualities: ["Chăm chỉ"]
        },
        materials: { teacher: ["SGK"], students: ["Vở"] },
        activities: [{
          id: "act-1",
          name: "Khám phá",
          phase: "explore",
          durationMinutes: 35,
          objectiveIds: ["OBJ-1"],
          teacherActions: "GV",
          studentActions: "HS",
          sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }],
          isAiSupplemented: false
        }],
        homework: "BTVN"
      });
    }
  };

  // First generation call -> runs AI
  const req1 = { method: "POST", url: "/api/teacher/schedule-items/item-1/generate-plan", body: {} };
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, req1.url, {}, { db, aiService: mockAiClient });
  assert.strictEqual(res1.statusCode, 200);
  assert.strictEqual(aiCalls, 1);

  // Second generation call without regenerate: true -> skips AI
  const req2 = { method: "POST", url: "/api/teacher/schedule-items/item-1/generate-plan", body: {} };
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, req2.url, {}, { db, aiService: mockAiClient });
  assert.strictEqual(res2.statusCode, 200);
  const data2 = res2.json();
  assert.strictEqual(data2.skipped, true);
  assert.strictEqual(data2.reason, "PLAN_ALREADY_FRESH");
  assert.strictEqual(aiCalls, 1, "AI must not be called when plan is already fresh");
});

test("Scenario 33: Concurrent item generation lock rejects parallel requests with 409", async () => {
  const db = createTestDb();

  activePlanItemLocks.add("item-1");
  try {
    const req = { method: "POST", url: "/api/teacher/schedule-items/item-1/generate-plan", body: {} };
    const res = mockResponse();
    await handleTeacherApi(req, res, req.url, {}, { db });
    assert.strictEqual(res.statusCode, 409);
    assert.strictEqual(res.json().code, "PLAN_GENERATION_ALREADY_RUNNING");
  } finally {
    activePlanItemLocks.delete("item-1");
  }
});

test("Scenario 34: Double bulk POST schedule reservation returns 202 then 409", async () => {
  const db = createTestDb();
  const queue = new JobQueue({ db });
  const validMock = async () => {
    await new Promise(r => setTimeout(r, 60));
    return JSON.stringify({
      requirements: { competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }], qualities: ["Chăm chỉ"] },
      materials: { teacher: ["SGK"], students: ["Vở"] },
      activities: [{ id: "act-1", name: "Khám phá", phase: "explore", durationMinutes: 35, objectiveIds: ["OBJ-1"], teacherActions: "GV", studentActions: "HS", sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }], isAiSupplemented: false }],
      homework: "BTVN"
    });
  };

  const req1 = { method: "POST", url: "/api/teacher/schedules/sch-1/generate-plans", body: {} };
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, req1.url, {}, { db, queue, mockAiResponse: validMock });
  assert.strictEqual(res1.statusCode, 202);

  // Second call immediately while batch is running/reserved
  const req2 = { method: "POST", url: "/api/teacher/schedules/sch-1/generate-plans", body: {} };
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, req2.url, {}, { db, queue, mockAiResponse: validMock });
  assert.strictEqual(res2.statusCode, 409);
  assert.strictEqual(res2.json().code, "PLAN_GENERATION_ALREADY_RUNNING");

  // Cleanup in-flight batch job before next test
  const { jobId } = res1.json();
  queue.cancelJob(jobId);
  reservedBatchScheduleJobs.delete("sch-1");
});

test("Scenario 35: Batch cancel releases reservation lock and allows re-queuing", async () => {
  reservedBatchScheduleJobs.delete("sch-1");
  const db = createTestDb();
  const queue = new JobQueue({ db });
  const slowMock = async () => {
    await new Promise(r => setTimeout(r, 150));
    return JSON.stringify({
      requirements: { competencies: [{ id: "OBJ-1", category: "specific", description: "Bảng nhân 6" }], qualities: ["Chăm chỉ"] },
      materials: { teacher: ["SGK"], students: ["Vở"] },
      activities: [{ id: "act-1", name: "Khám phá", phase: "explore", durationMinutes: 35, objectiveIds: ["OBJ-1"], teacherActions: "GV", studentActions: "HS", sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }], isAiSupplemented: false }],
      homework: "BTVN"
    });
  };

  const req1 = { method: "POST", url: "/api/teacher/schedules/sch-1/generate-plans", body: {} };
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, req1.url, {}, { db, queue, mockAiResponse: slowMock });
  assert.strictEqual(res1.statusCode, 202);
  const { jobId } = res1.json();

  // Cancel job via API
  const cancelReq = { method: "POST", url: `/api/teacher/jobs/${jobId}/cancel` };
  const cancelRes = mockResponse();
  await handleTeacherApi(cancelReq, cancelRes, cancelReq.url, {}, { db, queue });
  assert.strictEqual(cancelRes.statusCode, 200);

  // Verify reservation lock is released
  assert.strictEqual(reservedBatchScheduleJobs.has("sch-1"), false);

  // Now a new bulk request is accepted
  const req2 = { method: "POST", url: "/api/teacher/schedules/sch-1/generate-plans", body: {} };
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, req2.url, {}, { db, queue, mockAiResponse: slowMock });
  assert.strictEqual(res2.statusCode, 202);

  // Cleanup
  const res2Data = res2.json();
  if (res2Data && res2Data.jobId) {
    queue.cancelJob(res2Data.jobId);
  }
  reservedBatchScheduleJobs.delete("sch-1");
});

test("Scenario 36: DB uniqueness migration v6 enforces unique schedule_item_id and dedupes duplicates", () => {
  const db = createTestDb();

  // Attempt direct duplicate insertion via raw SQL with existing schedule_item_id ('item-1')
  db.db.prepare(`
    INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, created_at, updated_at)
    VALUES ('p-1', 'item-1', 'Toán', 3, 'kntt', 'Bài 1', 'Tiết 1', '{}', 'passed', '[]', '2026-01-01', '2026-01-01')
  `).run();

  assert.throws(() => {
    db.db.prepare(`
      INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, created_at, updated_at)
      VALUES ('p-2', 'item-1', 'Toán', 3, 'kntt', 'Bài 1', 'Tiết 1', '{}', 'passed', '[]', '2026-01-02', '2026-01-02')
    `).run();
  }, /UNIQUE constraint failed/);

  // Multiple rows with NULL schedule_item_id are allowed (partial index)
  assert.doesNotThrow(() => {
    db.db.prepare(`
      INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, created_at, updated_at)
      VALUES ('p-null-1', NULL, 'Toán', 3, 'kntt', 'Bài', 'Tiết 1', '{}', 'passed', '[]', '2026-01-01', '2026-01-01')
    `).run();
    db.db.prepare(`
      INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, created_at, updated_at)
      VALUES ('p-null-2', NULL, 'Toán', 3, 'kntt', 'Bài', 'Tiết 1', '{}', 'passed', '[]', '2026-01-01', '2026-01-01')
    `).run();
  });
});

test("Scenario 37: Atomic schedule_item UPSERT preserves created_at and row id while updating plan content", async () => {
  const db = createTestDb();

  const plan1 = { title: "Version 1" };
  const savedId1 = db.saveGeneratedLessonPlan({
    schedule_item_id: "item-1",
    subject: "Toán",
    grade: 3,
    book_series_id: "ket-noi-tri-thuc",
    lesson_title: "Bảng nhân 6",
    plan: plan1,
    qa_status: "passed"
  });

  const rec1 = db.getGeneratedLessonPlanByScheduleItem("item-1");
  assert.ok(rec1);
  const originalCreatedAt = rec1.created_at;
  const originalId = rec1.id;

  // Small delay to ensure timestamp change
  await new Promise(r => setTimeout(r, 10));

  const plan2 = { title: "Version 2" };
  const savedId2 = db.saveGeneratedLessonPlan({
    schedule_item_id: "item-1",
    subject: "Toán",
    grade: 3,
    book_series_id: "ket-noi-tri-thuc",
    lesson_title: "Bảng nhân 6",
    plan: plan2,
    qa_status: "passed"
  });

  const rec2 = db.getGeneratedLessonPlanByScheduleItem("item-1");
  assert.strictEqual(rec2.id, originalId, "Row id must be preserved");
  assert.strictEqual(savedId2, originalId);
  assert.strictEqual(rec2.created_at, originalCreatedAt, "created_at must be preserved");
  assert.notStrictEqual(rec2.updated_at, originalCreatedAt, "updated_at must be renewed");
  assert.strictEqual(rec2.plan.title, "Version 2", "Plan content must be updated");

  const allRows = db.db.prepare("SELECT COUNT(*) as count FROM generated_lesson_plans WHERE schedule_item_id = 'item-1'").get();
  assert.strictEqual(allRows.count, 1, "Exactly one row must exist for schedule_item_id");
});


