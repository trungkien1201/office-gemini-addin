"use strict";

const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const fs = require("fs");

const { TeacherDatabase } = require("../../src/teacher/db");
const { extractScheduleHeadingMetadata } = require("../../src/teacher/schedule-parser/docxScheduleParser");
const { parseTeachingSchedule } = require("../../src/teacher/schedule-parser");
const {
  LessonPlanV1Schema,
  verifyDurationSum,
  planActivityDurations,
  adjustActivityDurations,
  validateSourceReferences,
  validateLessonPlan,
  buildGroundedLessonSourceContext,
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule,
  checkLessonPlanFreshness
} = require("../../src/teacher/lesson-plan");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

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
    INSERT INTO textbooks (id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, index_status, index_revision, page_count, uploaded_at)
    VALUES ('tb-toan-3', 'ket-noi-tri-thuc', 3, 'Toán', 1, 'Toán 3 Tập 1', 2023, 'NXB Giáo dục', 'storage/toan3.pdf', 'indexed', 1, 80, ?)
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
        isAiSupplemented: false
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
        studentActions: "", // Missing student actions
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
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
    }],
    homework: "BTVN"
  });

  // POST generate-plan
  const postReq = {
    method: "POST",
    url: "/api/teacher/schedule-items/item-1/generate-plan",
    body: { mockAiResponse: validMock, totalDurationMinutes: 35 }
  };
  const postRes = mockResponse();
  await handleTeacherApi(postReq, postRes, postReq.url, {}, { db });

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

test("Scenario 12: API endpoint POST /schedules/:id/generate-plans triggers bulk generation", async () => {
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
      sourceReferences: [{ pdfPage: 10, evidence: "6 nhân 1 bằng 6" }]
    }],
    homework: "BTVN"
  });

  const postReq = {
    method: "POST",
    url: "/api/teacher/schedules/sch-1/generate-plans",
    body: { mockAiResponse: validMock, totalDurationMinutes: 35 }
  };
  const postRes = mockResponse();
  await handleTeacherApi(postReq, postRes, postReq.url, {}, { db });

  assert.strictEqual(postRes.statusCode, 200);
  const data = postRes.json();
  assert.strictEqual(data.success, true);
  assert.strictEqual(data.totalItems, 4);
  assert.strictEqual(data.generatedCount, 1);
  assert.strictEqual(data.skippedSpecialist, 1);
  assert.strictEqual(data.skippedUngrounded, 1);
});
