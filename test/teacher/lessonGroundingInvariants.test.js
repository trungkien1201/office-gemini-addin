"use strict";

const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const os = require("os");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const {
  validateLessonCatalog,
  detectLessonCandidates,
  detectTableOfContents,
  buildLessonCatalog,
  resolveLesson,
  resolveScheduleLessons,
  validateLessonGrounding,
  findGroundedTextbooks,
  resolveTargetGrade,
  resolveBookSeriesForSubject
} = require("../../src/teacher/lesson-catalog");

function mockRequest(method, body = null, url = "/api/teacher") {
  return {
    method,
    url,
    body,
    headers: { host: "localhost" }
  };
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
      } catch (e) {
        return null;
      }
    }
  };
  return res;
}

// 1. MISSING GRADE -> NO SILENT 3
test("Phase 4.2 - Invariant 1: Missing grade rejects with GRADE_NOT_CONFIGURED (no silent grade 3)", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv1_" + Date.now()));

  // Profile has defaultGrade = null
  db.updateTeachingProfile({ defaultGrade: null, defaultBookSeriesId: "ket-noi-tri-thuc" });
  const profile = db.getTeachingProfile();
  assert.strictEqual(profile.defaultGrade, null);

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 1, lesson_title: "Bài 1: Phép cộng" });

  // Resolver without grade
  const res = resolveLesson(db, { subject: "Toán", lesson_title: "Bài 1: Phép cộng" }, { profile });
  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "GRADE_NOT_CONFIGURED");
  assert.strictEqual(res.requiresConfirmation, true);

  // Textbook at Grade 3
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 KNTT",
    indexStatus: "indexed"
  });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1: Phép cộng", status: "confirmed", startPage: 5, endPage: 8 });

  // Manual match API without grade
  const req = mockRequest("POST", { lessonId: l1 }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const resApi = mockResponse();
  await handleTeacherApi(req, resApi, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(resApi.statusCode, 400);
  assert.strictEqual(resApi.json().code, "GRADE_NOT_CONFIGURED");
});

// 2. MANUAL MATCH MISSING SERIES REJECTED
test("Phase 4.2 - Invariant 2: Manual match requires book series (BOOK_SERIES_NOT_CONFIGURED)", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv2_" + Date.now()));

  // Profile with NO defaultBookSeriesId
  db.updateTeachingProfile({ defaultGrade: 3, defaultBookSeriesId: null, subjectOverrides: {} });
  const profile = db.getTeachingProfile();

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 KNTT",
    indexStatus: "indexed"
  });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1", status: "confirmed", startPage: 5, endPage: 8 });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 1, lesson_title: "Bài 1" });

  const req = mockRequest("POST", { lessonId: l1 }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const resApi = mockResponse();
  await handleTeacherApi(req, resApi, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(resApi.statusCode, 400);
  assert.strictEqual(resApi.json().code, "BOOK_SERIES_NOT_CONFIGURED");
});

// 3. STALE MANUAL MATCH NOT PRESERVED AFTER REINDEX
test("Phase 4.2 - Invariant 3: Stale manual match after textbook reindex is invalidated and re-resolved", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  db.updateTextbook(tb.id, { indexRevision: 1 });

  // Lesson A at revision 1
  const lA_rev1 = db.addCatalogLesson({
    textbookId: tb.id,
    textbookIndexRevision: 1,
    lessonNumber: 1,
    title: "Bài 1: Phép cộng",
    status: "confirmed",
    startPage: 5,
    endPage: 8
  });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, {
    subject: "Toán",
    period_number: 1,
    lesson_title: "Bài 1: Phép cộng",
    matched_lesson_id: lA_rev1,
    match_method: "manual_confirmed",
    match_confidence: 1.0
  });

  // Reindex to revision 2 with fresh candidate A at revision 2
  db.updateTextbook(tb.id, { indexRevision: 2 });
  const lA_rev2 = db.addCatalogLesson({
    textbookId: tb.id,
    textbookIndexRevision: 2,
    lessonNumber: 1,
    title: "Bài 1: Phép cộng",
    status: "confirmed",
    startPage: 6,
    endPage: 9
  });

  // Bulk resolve
  const bulk = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  const itemAfter = db.getScheduleItem(it);

  // Stale lA_rev1 must NOT be preserved; fresh lA_rev2 must be resolved
  assert.notStrictEqual(itemAfter.matched_lesson_id, lA_rev1, "Old rev1 manual match must not be preserved");
  assert.strictEqual(itemAfter.matched_lesson_id, lA_rev2, "Must resolve to fresh rev2 lesson");
});

// 4. REJECTED MANUAL NOT PRESERVED
test("Phase 4.2 - Invariant 4: Rejected manual match is invalidated on bulk resolve", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  const l1 = db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Phép cộng",
    status: "confirmed",
    startPage: 5,
    endPage: 8
  });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, {
    subject: "Toán",
    period_number: 1,
    lesson_title: "Bài 1: Phép cộng",
    matched_lesson_id: l1,
    match_method: "manual_confirmed",
    match_confidence: 1.0
  });

  // Admin marks lesson as rejected
  db.updateCatalogLesson(l1, { status: "rejected" });

  const bulk = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  const itemAfter = db.getScheduleItem(it);
  assert.notStrictEqual(itemAfter.matched_lesson_id, l1, "Rejected lesson must not be preserved");
});

// 5. CHANGED SUBJECT OVERRIDE INVALIDATES OLD MANUAL MATCH
test("Phase 4.2 - Invariant 5: Changed subject override invalidates incompatible manual match", () => {
  const db = new TeacherDatabase(":memory:");

  // Textbook KNTT and Canh Dieu
  const tbKntt = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 KNTT",
    indexStatus: "indexed"
  });
  const lKntt = db.addCatalogLesson({ textbookId: tbKntt.id, lessonNumber: 1, title: "Bài 1: Phép cộng", status: "confirmed", startPage: 5, endPage: 8 });

  const tbCd = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 Cánh Diều",
    indexStatus: "indexed"
  });
  const lCd = db.addCatalogLesson({ textbookId: tbCd.id, lessonNumber: 1, title: "Bài 1: Phép cộng", status: "confirmed", startPage: 6, endPage: 9 });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, {
    subject: "Toán",
    period_number: 1,
    lesson_title: "Bài 1: Phép cộng",
    matched_lesson_id: lKntt,
    match_method: "manual_confirmed",
    match_confidence: 1.0
  });

  // Profile previously KNTT, now changed override to Canh Dieu
  db.updateTeachingProfile({
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc",
    subjectOverrides: { "Toán": "canh-dieu" }
  });

  const bulk = resolveScheduleLessons(db, sch.id, { grade: 3 });
  const itemAfter = db.getScheduleItem(it);

  assert.strictEqual(itemAfter.matched_lesson_id, lCd, "Must invalidate KNTT and resolve to Canh Dieu");
});

// 6 & 7. LEGACY TEXTBOOK SUBJECT ALIASES (TNXH & T.Việt)
test("Phase 4.2 - Invariant 6 & 7: Legacy subject aliases (TNXH and T.Việt) resolve cleanly", () => {
  const db = new TeacherDatabase(":memory:");

  // Textbook 1 with legacy subject = "TNXH"
  const tbTnxh = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "TNXH",
    title: "Tự nhiên và Xã hội 3",
    indexStatus: "indexed"
  });
  const lTnxh = db.addCatalogLesson({ textbookId: tbTnxh.id, lessonNumber: 1, title: "Bài 1: Họ hàng nội ngoại", status: "confirmed", startPage: 6, endPage: 10 });

  // Textbook 2 with legacy subject = "T.Việt"
  const tbTv = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "T.Việt",
    title: "Tiếng Việt 3",
    indexStatus: "indexed"
  });
  const lTv = db.addCatalogLesson({ textbookId: tbTv.id, lessonNumber: 1, title: "Bài 1: Ngày gặp lại", status: "confirmed", startPage: 5, endPage: 8 });

  // Schedule with canonical subject "Tự nhiên & Xã hội"
  const resTnxh = resolveLesson(db, {
    subject: "Tự nhiên & Xã hội",
    lesson_title: "Bài 1: Họ hàng nội ngoại"
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  assert.strictEqual(resTnxh.matched, true);
  assert.strictEqual(resTnxh.lessonId, lTnxh);

  // Schedule with canonical subject "Tiếng Việt"
  const resTv = resolveLesson(db, {
    subject: "Tiếng Việt",
    lesson_title: "Bài 1: Ngày gặp lại"
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  assert.strictEqual(resTv.matched, true);
  assert.strictEqual(resTv.lessonId, lTv);
});

// 8. EXACT INCLUSIVE OVERLAP DETECTED
test("Phase 4.2 - Invariant 8: Inclusive page overlaps (start <= prevEnd) detected as warnings", () => {
  const lessons = [
    { title: "Bài 1", startPage: 3, endPage: 5, confidence: 0.9 },
    { title: "Bài 2", startPage: 5, endPage: 8, confidence: 0.9 } // Overlaps at page 5
  ];

  const qa = validateLessonCatalog(lessons, 10);
  const overlapWarning = qa.warnings.find(w => w.code === "OVERLAPPING_LESSONS");
  assert.ok(overlapWarning, "Page 5 shared boundary must produce OVERLAPPING_LESSONS warning");
});

// 9. DECIMAL PAGES REJECTED
test("Phase 4.2 - Invariant 9: Decimal pages rejected as fatal INVALID_PAGE_RANGE", () => {
  const lessons = [
    { title: "Bài 1", startPage: 3.5, endPage: 7.2, confidence: 0.9 }
  ];

  const qa = validateLessonCatalog(lessons, 10);
  assert.strictEqual(qa.isValid, false);
  assert.ok(qa.fatalErrors.some(e => e.code === "INVALID_PAGE_RANGE"));
});

// 10. BAD EVIDENCE PAGE FATAL
test("Phase 4.2 - Invariant 10: Out-of-bounds or non-integer evidence page rejected with INVALID_EVIDENCE_PAGE", () => {
  const lessons = [
    {
      title: "Bài 1",
      startPage: 1,
      endPage: 5,
      confidence: 0.9,
      evidence: { pageNumber: 99, headingLine: "Bài 1" }
    }
  ];

  const qa = validateLessonCatalog(lessons, 10);
  assert.strictEqual(qa.isValid, false);
  assert.ok(qa.fatalErrors.some(e => e.code === "INVALID_EVIDENCE_PAGE"));
});

// 11. TOC SAME-NUMBER WRONG-TITLE NOT 0.95
test("Phase 4.2 - Invariant 11: TOC corroboration requires title match; number-only does not get 0.95", () => {
  const pages = [
    { pageNumber: 1, searchable_text: "MỤC LỤC\nBài 3: Phép cộng ..... 20" },
    { pageNumber: 15, searchable_text: "BÀI 3: BÀI TẬP MỞ RỘNG" },
    { pageNumber: 20, searchable_text: "BÀI 3: PHÉP CỘNG" }
  ];

  const candidates = detectLessonCandidates(pages, 30);
  // Page 20 actual title 'Phép cộng' must win
  assert.strictEqual(candidates.length, 1);
  assert.strictEqual(candidates[0].startPage, 20);
  assert.strictEqual(candidates[0].normalizedTitle, "phép cộng");
  assert.strictEqual(candidates[0].confidence, 0.95);
  assert.strictEqual(candidates[0].corroboratedByToc, true);
});

// 12. FINAL MERGED CATALOG QA REPRESENTED IN BUILDER RETURN
test("Phase 4.2 - Invariant 12: Builder returns finalCatalogQa on usable catalog", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    pageCount: 10,
    indexStatus: "indexed"
  });

  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, textContent: "MỤC LỤC\nBài 1: Số tự nhiên ..... 3" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, textContent: "BÀI 1: SỐ TỰ NHIÊN" });

  const result = buildLessonCatalog(db, tb.id);
  assert.ok(result.finalCatalogQa, "Result must contain finalCatalogQa");
  assert.ok(result.detectionQa, "Result must contain detectionQa");
  assert.strictEqual(result.finalCatalogQa.isValid, true);
});

// 13. BLANK PATCH TITLE REJECTED
test("Phase 4.2 - Invariant 13: Blank/whitespace PATCH title rejected with INVALID_LESSON_TITLE", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv13_" + Date.now()));

  const tb = db.createTextbook({ bookSeriesId: "ket-noi-tri-thuc", grade: 3, subject: "Toán", title: "Toán 3", indexStatus: "indexed" });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1", status: "confirmed", startPage: 1, endPage: 5 });

  const req = mockRequest("PATCH", { title: "   " }, `/api/teacher/catalog/${l1}`);
  const resApi = mockResponse();
  await handleTeacherApi(req, resApi, `/api/teacher/catalog/${l1}`, {}, { db, storage });
  assert.strictEqual(resApi.statusCode, 400);
  assert.strictEqual(resApi.json().code, "INVALID_LESSON_TITLE");
});

// 14. SNAKE_CASE DETECTION_METHOD VALIDATED
test("Phase 4.2 - Invariant 14: snake_case detection_method validated and invalid rejected", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv14_" + Date.now()));

  const tb = db.createTextbook({ bookSeriesId: "ket-noi-tri-thuc", grade: 3, subject: "Toán", title: "Toán 3", indexStatus: "indexed" });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1", status: "confirmed", startPage: 1, endPage: 5 });

  const req = mockRequest("PATCH", { detection_method: "invalid_method" }, `/api/teacher/catalog/${l1}`);
  const resApi = mockResponse();
  await handleTeacherApi(req, resApi, `/api/teacher/catalog/${l1}`, {}, { db, storage });
  assert.strictEqual(resApi.statusCode, 400);
  assert.strictEqual(resApi.json().code, "INVALID_DETECTION_METHOD");
});

// 15. INVALID LESSON NUMBER REJECTED
test("Phase 4.2 - Invariant 15: Invalid lesson number rejected with INVALID_LESSON_NUMBER", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv15_" + Date.now()));

  const tb = db.createTextbook({ bookSeriesId: "ket-noi-tri-thuc", grade: 3, subject: "Toán", title: "Toán 3", indexStatus: "indexed" });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1", status: "confirmed", startPage: 1, endPage: 5 });

  const req = mockRequest("PATCH", { lessonNumber: -1 }, `/api/teacher/catalog/${l1}`);
  const resApi = mockResponse();
  await handleTeacherApi(req, resApi, `/api/teacher/catalog/${l1}`, {}, { db, storage });
  assert.strictEqual(resApi.statusCode, 400);
  assert.strictEqual(resApi.json().code, "INVALID_LESSON_NUMBER");

  const reqDecimal = mockRequest("PATCH", { lesson_number: 1.5 }, `/api/teacher/catalog/${l1}`);
  const resDecimal = mockResponse();
  await handleTeacherApi(reqDecimal, resDecimal, `/api/teacher/catalog/${l1}`, {}, { db, storage });
  assert.strictEqual(resDecimal.statusCode, 400);
  assert.strictEqual(resDecimal.json().code, "INVALID_LESSON_NUMBER");
});

// 16. SKIPPED ITEM MANUAL MATCH REJECTED
test("Phase 4.2 - Invariant 16: Manual match on skipped item rejected with SCHEDULE_ITEM_SKIPPED", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_inv16_" + Date.now()));

  const tb = db.createTextbook({ bookSeriesId: "ket-noi-tri-thuc", grade: 3, subject: "Toán", title: "Toán 3", indexStatus: "indexed" });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, title: "Bài 1", status: "confirmed", startPage: 1, endPage: 5 });

  const sch = db.createSchedule({ weekNumber: 1 });
  const itSpecialist = db.addScheduleItem(sch.id, { subject: "Tiếng Anh", period_number: 1, lesson_title: "Unit 1", teacher_type: "specialist" });
  const itNoGen = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 2, lesson_title: "Tiết ngoại khóa", should_generate: 0 });

  // 1. Specialist item
  const req1 = mockRequest("POST", { lessonId: l1 }, `/api/teacher/schedule-items/${itSpecialist}/lesson-match`);
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, `/api/teacher/schedule-items/${itSpecialist}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res1.statusCode, 400);
  assert.strictEqual(res1.json().code, "SCHEDULE_ITEM_SKIPPED");

  // 2. should_generate = 0 item
  const req2 = mockRequest("POST", { lessonId: l1 }, `/api/teacher/schedule-items/${itNoGen}/lesson-match`);
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, `/api/teacher/schedule-items/${itNoGen}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res2.statusCode, 400);
  assert.strictEqual(res2.json().code, "SCHEDULE_ITEM_SKIPPED");
});

// 17. VALID MANUAL MATCH REMAINS PRESERVED
test("Phase 4.2 - Invariant 17: Valid manual match in current revision remains preserved across bulk resolve", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({ bookSeriesId: "ket-noi-tri-thuc", grade: 3, subject: "Toán", title: "Toán 3", indexStatus: "indexed" });
  const l1 = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 1, title: "Bài 1", status: "confirmed", startPage: 1, endPage: 5 });
  const l2 = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 2, title: "Bài 2", status: "confirmed", startPage: 6, endPage: 10 });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, {
    subject: "Toán",
    period_number: 1,
    lesson_title: "Bài 2",
    matched_lesson_id: l1, // Intentionally manually matched to Lesson 1
    match_method: "manual_confirmed",
    match_confidence: 1.0
  });

  const bulk = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  const itemAfter = db.getScheduleItem(it);
  assert.strictEqual(itemAfter.matched_lesson_id, l1, "Valid manual match must be preserved");
  assert.strictEqual(itemAfter.match_method, "manual_confirmed");
});

// 18. ALIAS + OVERRIDE TOGETHER
test("Phase 4.2 - Invariant 18: Alias and subject override work together", () => {
  const db = new TeacherDatabase(":memory:");

  const tbCd = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "TNXH",
    title: "Tự nhiên và Xã hội 3 Cánh Diều",
    indexStatus: "indexed"
  });
  const lCd = db.addCatalogLesson({ textbookId: tbCd.id, lessonNumber: 1, title: "Bài 1", status: "confirmed", startPage: 5, endPage: 9 });

  const profile = {
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc",
    subjectOverrides: {
      "TNXH": "canh-dieu"
    }
  };

  const res = resolveLesson(db, {
    subject: "Tự nhiên và Xã hội",
    lesson_title: "Bài 1"
  }, { profile });

  assert.strictEqual(res.matched, true);
  assert.strictEqual(res.lessonId, lCd);
  assert.strictEqual(res.textbook.bookSeriesId, "canh-dieu");
});

// 19. PREFLIGHT 0.1: TOC NUMBER CONFLICT NEVER CORROBORATES
test("Phase 5 Preflight 0.1: Different lesson numbers between TOC and heading never corroborate even with identical title", () => {
  const { detectLessonCandidates } = require("../../src/teacher/lesson-catalog/lessonCandidateDetector");
  
  const pages = [
    {
      pageNumber: 10,
      textContent: "BÀI 4: ÔN TẬP\nNội dung bài học ôn tập lại kiến thức cũ..."
    }
  ];

  const tocEntries = [
    {
      lessonNumber: 3,
      title: "Bài 3: Ôn tập",
      normalizedTitle: "ôn tập",
      pageNumber: 8
    }
  ];

  const candidates = detectLessonCandidates(pages, tocEntries);
  assert.strictEqual(candidates.length, 1);
  assert.strictEqual(candidates[0].lessonNumber, 4);
  assert.strictEqual(candidates[0].corroboratedByToc, false, "Conflicting numbers must never corroborate");
  assert.strictEqual(candidates[0].confidence, 0.85);
  assert.strictEqual(candidates[0].detectionMethod, "heading");
});

// 20. PREFLIGHT 0.2: FATAL CATALOG QA BLOCKS RESOLUTION AND VALIDATION
test("Phase 5 Preflight 0.2: Fatal catalog QA blocks auto-matching and marks catalogUsable false", () => {
  const db = new TeacherDatabase(":memory:");

  // Textbook with pageCount = 20
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed",
    pageCount: 20
  });

  // Add lessons with fatal out of bounds page range (pageCount is 20)
  const l1 = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 1, title: "Bài 1: Phép cộng", status: "confirmed", startPage: 5, endPage: 8 });
  const l2 = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 2, title: "Bài 2: Phép trừ", status: "confirmed", startPage: 25, endPage: 30 });

  // 1. Grounding validation fails with CATALOG_QA_FAILED
  const val = validateLessonGrounding(db, l1);
  assert.strictEqual(val.valid, false);
  assert.strictEqual(val.code, "CATALOG_QA_FAILED");

  // 2. Auto-match via resolveLesson skips this fatal textbook
  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Phép cộng"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });
  assert.strictEqual(res.matched, false, "Resolver must not auto-match from textbook with fatal catalog QA");
  assert.strictEqual(res.reason, "CATALOG_QA_FAILED");
});

test("Phase 5.1 Fixture A: Grade 3, Kết nối tri thức, Toán exact catalog title -> auto match", () => {
  const db = new TeacherDatabase(":memory:");
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 Tập 1",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập các số đến 1000",
    startPage: 6,
    endPage: 9,
    status: "confirmed"
  });

  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập các số đến 1000"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, true);
  assert.strictEqual(res.reason, "AUTO_MATCHED");
  assert.ok(res.confidence >= 0.90);
  assert.strictEqual(res.matchMethod, "auto");
  assert.strictEqual(res.lessonTitle, "Bài 1: Ôn tập các số đến 1000");
});

test("Phase 5.1 Fixture B: Tiếng Việt with T1 suffix -> auto match", () => {
  const db = new TeacherDatabase(":memory:");
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3 Tập 1",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ngày gặp lại",
    periodLabel: "Tiết 1, 2",
    startPage: 10,
    endPage: 12,
    status: "confirmed"
  });

  const res = resolveLesson(db, {
    subject: "Tiếng Việt",
    lesson_title: "Bài 1: Ngày gặp lại - T1",
    lesson_part: "T1"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, true);
  assert.ok(res.confidence >= 0.90);
  assert.strictEqual(res.matchMethod, "auto");
});

test("Phase 5.1 Fixture C: subject normalization aliases find correct textbook", () => {
  const db = new TeacherDatabase(":memory:");
  const tbTnxh = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tự nhiên và Xã hội",
    title: "Tự nhiên và Xã hội 3",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({
    textbookId: tbTnxh.id,
    lessonNumber: 1,
    title: "Bài 1: Họ hàng và những ngày kỉ niệm của gia đình",
    startPage: 6,
    endPage: 10,
    status: "confirmed"
  });

  // Schedule query uses alias "TNXH"
  const res = resolveLesson(db, {
    subject: "TNXH",
    lesson_title: "Bài 1: Họ hàng và những ngày kỉ niệm của gia đình"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, true);
  assert.strictEqual(res.textbook.id, tbTnxh.id);
  assert.strictEqual(res.canonicalSubject, "Tự nhiên và Xã hội");
});

test("Phase 5.1 Fixture D: uploaded but not indexed textbook returns NO_INDEXED_TEXTBOOK", () => {
  const db = new TeacherDatabase(":memory:");
  db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "uploaded" // NOT indexed
  });

  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập các số đến 1000"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "NO_INDEXED_TEXTBOOK");
});

test("Phase 5.1 Fixture E: indexed textbook with empty catalog returns NO_CATALOG_LESSONS", () => {
  const db = new TeacherDatabase(":memory:");
  db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });

  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập các số đến 1000"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "NO_CATALOG_LESSONS");
  assert.ok(res.catalogDiagnostics);
  assert.strictEqual(res.catalogDiagnostics.totalCatalogLessons, 0);
});

test("Phase 5.1 Fixture F: stale catalog revision returns CATALOG_STALE", () => {
  const db = new TeacherDatabase(":memory:");
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  // Simulate reindex by incrementing revision to 2
  db.updateTextbook(tb.id, { index_revision: 2 });
  // Add lesson with index_revision 1
  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập",
    textbookIndexRevision: 1,
    startPage: 5,
    endPage: 8,
    status: "confirmed"
  });

  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "CATALOG_STALE");
});

test("Phase 5.1 Fixture G: catalog fatal QA returns explicit CATALOG_QA_FAILED diagnostic", () => {
  const db = new TeacherDatabase(":memory:");
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed",
    pageCount: 20
  });
  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Phép cộng",
    startPage: 30, // Out of bounds > 20
    endPage: 35,
    status: "confirmed"
  });

  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Phép cộng"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "CATALOG_QA_FAILED");
  assert.ok(Array.isArray(res.qaErrors));
  assert.ok(res.qaErrors.length > 0);
});

test("Phase 5.1 Fixture H: missing book series returns BOOK_SERIES_NOT_CONFIGURED", () => {
  const db = new TeacherDatabase(":memory:");
  const res = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập"
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: null, subjectOverrides: {} }
  });

  assert.strictEqual(res.matched, false);
  assert.strictEqual(res.reason, "BOOK_SERIES_NOT_CONFIGURED");
});

test("Phase 5.1 Fixture I: missing grade returns GRADE_NOT_CONFIGURED; string 'Lớp 3' resolves to numeric 3", () => {
  const db = new TeacherDatabase(":memory:");
  // Case I1: Missing grade completely
  const resMissing = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập"
  }, {
    profile: { defaultGrade: null, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });
  assert.strictEqual(resMissing.matched, false);
  assert.strictEqual(resMissing.reason, "GRADE_NOT_CONFIGURED");

  // Case I2: String "Lớp 3" parses to numeric 3 and finds textbook
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập các số đến 1000",
    startPage: 5,
    endPage: 8,
    status: "confirmed"
  });

  const resStringGrade = resolveLesson(db, {
    subject: "Toán",
    lesson_title: "Bài 1: Ôn tập các số đến 1000"
  }, {
    grade: "Lớp 3",
    profile: { defaultBookSeriesId: "ket-noi-tri-thuc" }
  });
  assert.strictEqual(resStringGrade.matched, true);
  assert.strictEqual(resStringGrade.reason, "AUTO_MATCHED");
});

test("Phase 5.1 Fixture J: specialist lesson is skipped, not unmatched", () => {
  const db = new TeacherDatabase(":memory:");
  const resSpecialist = resolveLesson(db, {
    subject: "Tiếng Anh",
    lesson_title: "GVBM dạy",
    teacher_type: "specialist",
    should_generate: false
  }, {
    profile: { defaultGrade: 3, defaultBookSeriesId: "ket-noi-tri-thuc" }
  });

  assert.strictEqual(resSpecialist.matched, false);
  assert.strictEqual(resSpecialist.isSkipped, true);
  assert.strictEqual(resSpecialist.reason, "SCHEDULE_ITEM_SKIPPED");
});

test("Phase 5.1: resolveScheduleLessons calculates accurate reasonCounts and denominator", () => {
  const db = new TeacherDatabase(":memory:");
  db.updateTeachingProfile({
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc"
  });

  const tbToan = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({
    textbookId: tbToan.id,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập",
    startPage: 5,
    endPage: 8,
    status: "confirmed"
  });

  // Create a schedule with 4 items:
  // 1 auto match (Toan)
  // 1 specialist skip (Tieng Anh)
  // 1 non-indexed (Tieng Viet)
  // 1 below review threshold (Toan with completely unrelated title)
  const sch = db.createSchedule({ weekNumber: 1 });
  db.saveParsedScheduleItems(sch.id, {
    items: [
      { day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Bài 1: Ôn tập", should_generate: true },
      { day_of_week: "Thứ Hai", period_number: 2, subject: "Tiếng Anh", lesson_title: "GVBM", teacher_type: "specialist", should_generate: false },
      { day_of_week: "Thứ Hai", period_number: 3, subject: "Tiếng Việt", lesson_title: "Bài 1: Ngày gặp lại", should_generate: true },
      { day_of_week: "Thứ Hai", period_number: 4, subject: "Toán", lesson_title: "Chủ đề hoàn toàn không liên quan gì xyz", should_generate: true }
    ]
  });

  const res = resolveScheduleLessons(db, sch.id);
  assert.strictEqual(res.total, 4);
  assert.strictEqual(res.skipped, 1);
  assert.strictEqual(res.eligible, 3);
  assert.strictEqual(res.matchedCount, 1);
  assert.strictEqual(res.reviewCount, 0);
  assert.strictEqual(res.unmatchedCount, 2);
  assert.strictEqual(res.specialistSkippedCount, 1);

  assert.ok(res.reasonCounts);
  assert.strictEqual(res.reasonCounts.SCHEDULE_ITEM_SKIPPED, 1);
  assert.strictEqual(res.reasonCounts.NO_INDEXED_TEXTBOOK, 1); // Tieng Viet not indexed
  assert.strictEqual(res.reasonCounts.BELOW_REVIEW_THRESHOLD, 1); // Unrelated title
});


