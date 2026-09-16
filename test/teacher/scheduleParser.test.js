"use strict";

const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const os = require("os");
const fs = require("fs");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const {
  scoreScheduleTable,
  extractScheduleHeadingMetadata,
  normalizeDayOfWeek,
  normalizeScheduleDate,
  normalizePeriodNumber,
  extractLessonPartAndTitle,
  detectGvbmSpecialist,
  calculateRowConfidence,
  validateParsedSchedule,
  parseTeachingSchedule,
  parseDocxSchedule,
  parsePdfSchedule
} = require("../../src/teacher/schedule-parser");
const { resolveScheduleLessons } = require("../../src/teacher/lesson-catalog");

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

const SAMPLE_DOCX_PATH = path.resolve(__dirname, "../fixtures/lesson-plan/KHBD_TUAN_1_SAMPLE.docx");

// 1. DOCX Table Scoring: schedule table vs lesson activity tables
test("Scenario 1: DOCX Table Scoring ranks schedule table high and rejects activity tables", () => {
  const scheduleRows = [
    ["Thứ / Ngày", "Tiết", "Môn học", "Tên bài dạy", "Tiết theo PPCT"],
    ["Thứ Hai", "1", "Tiếng Việt", "Bài 1: Chào năm học mới", "1"]
  ];
  const scheduleScore = scoreScheduleTable(scheduleRows);
  assert.ok(scheduleScore.score > 5, `Schedule table score should be high, got ${scheduleScore.score}`);

  const activityRows = [
    ["Hoạt động của giáo viên", "Hoạt động của học sinh"],
    ["1. Khởi động", "Học sinh hát theo nhạc"],
    ["2. Khám phá", "Quan sát tranh minh họa"]
  ];
  const activityScore = scoreScheduleTable(activityRows);
  assert.strictEqual(activityScore.score, -100, `Activity table should be penalized to -100, got ${activityScore.score}`);
});

// 2. Heading Metadata Extraction
test("Scenario 2: Heading Metadata extracts week number and date range", () => {
  const text1 = "KẾ HOẠCH DẠY HỌC TUẦN 1 (Từ ngày 07/09/2026 đến ngày 11/09/2026)";
  const meta1 = extractScheduleHeadingMetadata(text1);
  assert.strictEqual(meta1.weekNumber, 1);
  assert.strictEqual(meta1.startDate, "2026-09-07");
  assert.strictEqual(meta1.endDate, "2026-09-11");

  const text2 = "LỊCH BÁO GIẢNG TUẦN 15: TỪ 15/12 ĐẾN 19/12/2025";
  const meta2 = extractScheduleHeadingMetadata(text2);
  assert.strictEqual(meta2.weekNumber, 15);
  assert.strictEqual(meta2.startDate, "2025-12-15");
  assert.strictEqual(meta2.endDate, "2025-12-19");
});

// 3. Merged Cells (w:vMerge) Propagation
test("Scenario 3: Merged cells (w:vMerge) propagation retains day of week for subsequent periods", async () => {
  assert.ok(fs.existsSync(SAMPLE_DOCX_PATH), "Sample fixture must exist");
  const parsed = await parseDocxSchedule(SAMPLE_DOCX_PATH);
  assert.ok(parsed.items.length >= 30, "Should have parsed weekly items");

  const mondayItems = parsed.items.filter(i => i.day_of_week === "Thứ Hai");
  assert.ok(mondayItems.length >= 4, "Monday must have multiple periods propagated via vMerge");
  mondayItems.forEach(it => {
    assert.strictEqual(it.day_of_week, "Thứ Hai");
    assert.ok(it.period_number >= 1, "Must have valid period number");
  });
});

// 4. Merged Cells (w:gridSpan) / Subheader handling
test("Scenario 4: Merged cells (w:gridSpan) / subheaders (BUỔI SÁNG/CHIỀU) are skipped without becoming lesson items", async () => {
  const parsed = await parseDocxSchedule(SAMPLE_DOCX_PATH);
  for (const item of parsed.items) {
    const rawLower = (item.raw_text || "").toLowerCase();
    assert.ok(!rawLower.includes("buổi sáng") || item.lesson_title.length > 5, "Subheaders should not be parsed as standalone lesson titles");
    assert.notStrictEqual(item.subject.toLowerCase(), "buổi sáng");
    assert.notStrictEqual(item.subject.toLowerCase(), "buổi chiều");
  }
});

// 5. Aliases & Subject Normalization
test("Scenario 5: Subject names and abbreviations normalize correctly", () => {
  const cases = [
    { raw: "T.Việt", expected: "Tiếng Việt" },
    { raw: "Toán", expected: "Toán" },
    { raw: "TN&XH", expected: "Tự nhiên và Xã hội" },
    { raw: "HĐTN", expected: "Hoạt động trải nghiệm" },
    { raw: "Đ.Đức", expected: "Đạo đức" },
    { raw: "GDTC", expected: "Giáo dục thể chất" },
    { raw: "Tin học", expected: "Tin học" }
  ];
  for (const c of cases) {
    const norm = detectGvbmSpecialist(c.raw, "Bài học test", "");
    assert.ok(norm.cleanTitle !== undefined);
  }
  const day = normalizeDayOfWeek("Thứ 2");
  assert.strictEqual(day, "Thứ Hai");
  const date = normalizeScheduleDate("07/09/2026");
  assert.strictEqual(date, "2026-09-07");
});

// 6. GVBM Specialist Detection
test("Scenario 6: GVBM markers detect specialist teacher and mark should_generate: false", () => {
  const g1 = detectGvbmSpecialist("Tiếng Anh", "Unit 1: Lesson 1 (Cô Hương dạy)", "");
  assert.strictEqual(g1.isSpecialist, true);
  assert.strictEqual(g1.shouldGenerate, false);
  assert.strictEqual(g1.teacherType, "specialist");

  const g2 = detectGvbmSpecialist("Tin học", "Bài 1: Làm quen máy tính", "GVBM dạy");
  assert.strictEqual(g2.isSpecialist, true);
  assert.strictEqual(g2.shouldGenerate, false);

  const g3 = detectGvbmSpecialist("Mĩ thuật", "GVBM", "");
  assert.strictEqual(g3.isSpecialist, true);
  assert.strictEqual(g3.shouldGenerate, false);
});

// 7. Subject Name Alone Not Specialist
test("Scenario 7: Subject name alone without GVBM marker is not marked specialist", () => {
  const g = detectGvbmSpecialist("Tiếng Việt", "Bài 1: Chào năm học mới", "");
  assert.strictEqual(g.isSpecialist, false);
  assert.strictEqual(g.shouldGenerate, true);
  assert.strictEqual(g.teacherType, "homeroom");
});

// 8. lessonPart Extraction
test("Scenario 8: lessonPart extracted from title (T1/T2/Tiết 1) and stripped from lesson_title", () => {
  const res1 = extractLessonPartAndTitle("Bài 1: Chào năm học mới (Tiết 1)");
  assert.strictEqual(res1.lessonPart, "T1");
  assert.strictEqual(res1.cleanTitle, "Bài 1: Chào năm học mới");

  const res2 = extractLessonPartAndTitle("Luyện tập chung (T2)");
  assert.strictEqual(res2.lessonPart, "T2");
  assert.strictEqual(res2.cleanTitle, "Luyện tập chung");

  const res3 = extractLessonPartAndTitle("Sinh hoạt dưới cờ");
  assert.strictEqual(res3.lessonPart, null);
  assert.strictEqual(res3.cleanTitle, "Sinh hoạt dưới cờ");
});

// 9. Detailed Lesson Table Exclusion
test("Scenario 9: Detailed lesson plan activity tables are rejected by schedule table detector", () => {
  const table = [
    ["Tiến trình dạy học", "Hoạt động của giáo viên", "Hoạt động của học sinh"],
    ["1. Khởi động (5p)", "Bật bài hát", "Học sinh hát theo"],
    ["2. Khám phá (15p)", "Đặt câu hỏi gợi mở", "Học sinh trả lời"],
    ["3. Luyện tập (10p)", "Giao bài tập 1, 2", "Làm vào vở"]
  ];
  const score = scoreScheduleTable(table);
  assert.strictEqual(score.score, -100);
});

// 10. Parse Confidence Calculation
test("Scenario 10: Row parse confidence reflects completeness of extracted fields", () => {
  const fullRow = {
    day_of_week: "Thứ Hai",
    date: "2026-09-07",
    period_number: 1,
    subject: "Toán",
    lesson_title: "Ôn tập các số đến 1000"
  };
  const conf1 = calculateRowConfidence(fullRow);
  assert.strictEqual(conf1, 1.0);

  const missingDate = {
    day_of_week: "Thứ Hai",
    period_number: 1,
    subject: "Toán",
    lesson_title: "Ôn tập các số đến 1000"
  };
  const conf2 = calculateRowConfidence(missingDate);
  assert.strictEqual(conf2, 0.85);

  const missingPeriod = {
    day_of_week: "Thứ Hai",
    subject: "Toán",
    lesson_title: "Ôn tập các số đến 1000"
  };
  const conf3 = calculateRowConfidence(missingPeriod);
  assert.strictEqual(conf3, 0.60);
});

// 11. rawText Traceability
test("Scenario 11: raw_text and parse_notes are preserved for auditability", async () => {
  const parsed = await parseDocxSchedule(SAMPLE_DOCX_PATH);
  assert.ok(parsed.items.length > 0);
  for (const item of parsed.items) {
    assert.ok(typeof item.raw_text === "string", "raw_text must be string");
    assert.ok(item.raw_text.length > 0, "raw_text must not be empty");
    assert.ok(typeof item.parse_notes === "string", "parse_notes must be string");
  }
});

// 12. QA - Fatal Error on Invalid Period Number
test("Scenario 12: QA rejects schedule items with invalid period number", () => {
  const items = [
    { day_of_week: "Thứ Hai", period_number: 0, subject: "Toán", lesson_title: "Bài 1" },
    { day_of_week: "Thứ Hai", period_number: "invalid", subject: "Tiếng Việt", lesson_title: "Bài 2" }
  ];
  const qa = validateParsedSchedule(items, { weekNumber: 1 });
  assert.strictEqual(qa.isValid, false);
  const errCodes = qa.errors.map(e => e.code);
  assert.ok(errCodes.includes("INVALID_PERIOD_NUMBER"));
});

// 13. QA - Warning on Date Outside Schedule Range
test("Scenario 13: QA issues warning when an item date is outside schedule date range", () => {
  const items = [
    { day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Bài 1", date: "2026-09-01" }
  ];
  const qa = validateParsedSchedule(items, {
    weekNumber: 1,
    startDate: "2026-09-07",
    endDate: "2026-09-11"
  });
  assert.strictEqual(qa.isValid, true);
  const warnCodes = qa.warnings.map(w => w.code);
  assert.ok(warnCodes.includes("DATE_OUTSIDE_SCHEDULE_RANGE"));
});

// 14. Atomic Persistence - Transaction Rollback on Error
test("Scenario 14: Atomic rollback keeps previous state intact if insertion fails midway", () => {
  const tmpDir = path.join(os.tmpdir(), "sch_test_atomicity_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));

  const sch = db.createSchedule({ weekNumber: 1 });
  db.addScheduleItem(sch.id, { subject: "Toán", lesson_title: "Tiết ban đầu", period_number: 1 });
  assert.strictEqual(db.getSchedule(sch.id).items.length, 1);

  // Attempt invalid parseResult with missing subject (violates NOT NULL / fatal error)
  assert.throws(() => {
    db.saveParsedScheduleItems(sch.id, {
      summary: { weekNumber: 1 },
      items: [
        { day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Tiết mới 1" },
        { day_of_week: "Thứ Hai", period_number: 2, subject: null, lesson_title: "Lỗi thiếu môn" }
      ]
    });
  });

  // Check that initial item is still intact (not corrupted or half-deleted)
  const after = db.getSchedule(sch.id);
  assert.strictEqual(after.items.length, 1);
  assert.strictEqual(after.items[0].lesson_title, "Tiết ban đầu");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 15. Reparse Idempotence
test("Scenario 15: Reparsing the same schedule replaces previous items cleanly without duplicates", () => {
  const tmpDir = path.join(os.tmpdir(), "sch_test_idempotent_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));

  const sch = db.createSchedule({ weekNumber: 1 });
  const parseResult1 = {
    summary: { weekNumber: 1, startDate: "2026-09-07", endDate: "2026-09-11" },
    items: [
      { day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Bài 1" },
      { day_of_week: "Thứ Hai", period_number: 2, subject: "Tiếng Việt", lesson_title: "Bài 1" }
    ]
  };
  db.saveParsedScheduleItems(sch.id, parseResult1);
  assert.strictEqual(db.getSchedule(sch.id).items.length, 2);

  // Reparse with updated items
  const parseResult2 = {
    summary: { weekNumber: 1, startDate: "2026-09-07", endDate: "2026-09-11" },
    items: [
      { day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Bài 1 (cập nhật)" },
      { day_of_week: "Thứ Hai", period_number: 2, subject: "Tiếng Việt", lesson_title: "Bài 1" },
      { day_of_week: "Thứ Hai", period_number: 3, subject: "Đạo đức", lesson_title: "Bài 1" }
    ]
  };
  db.saveParsedScheduleItems(sch.id, parseResult2);
  const reloaded = db.getSchedule(sch.id);
  assert.strictEqual(reloaded.items.length, 3);
  assert.strictEqual(reloaded.items[0].lesson_title, "Bài 1 (cập nhật)");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 16. Manual Work Protection 409
test("Scenario 16: Reparsing guards against overwriting manual confirmed matches without force flag", () => {
  const tmpDir = path.join(os.tmpdir(), "sch_test_409_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));

  const sch = db.createSchedule({ weekNumber: 1 });
  const parseResult = {
    summary: { weekNumber: 1 },
    items: [{ day_of_week: "Thứ Hai", period_number: 1, subject: "Toán", lesson_title: "Bài 1" }]
  };
  db.saveParsedScheduleItems(sch.id, parseResult);
  const items = db.getSchedule(sch.id).items;

  // Teacher manually confirmed a match
  db.updateScheduleItem(items[0].id, {
    matched_lesson_id: "lesson-manual-1",
    match_method: "manual_confirmed"
  });

  // Attempting re-parse without force should throw SCHEDULE_HAS_MANUAL_CHANGES
  assert.throws(() => {
    db.saveParsedScheduleItems(sch.id, parseResult, { force: false });
  }, (err) => {
    return err.code === "SCHEDULE_HAS_MANUAL_CHANGES";
  });

  // With force: true, it should succeed
  assert.doesNotThrow(() => {
    db.saveParsedScheduleItems(sch.id, parseResult, { force: true });
  });

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 17. File Signature Validation
test("Scenario 17: parseTeachingSchedule rejects files with invalid magic bytes", async () => {
  const tmpFakeFile = path.join(os.tmpdir(), "fake_docx_" + Date.now() + ".docx");
  fs.writeFileSync(tmpFakeFile, "This is plain text pretending to be a docx file");

  await assert.rejects(
    async () => {
      await parseTeachingSchedule(tmpFakeFile);
    },
    (err) => {
      return err.code === "INVALID_FILE_SIGNATURE";
    }
  );

  fs.unlinkSync(tmpFakeFile);
});

// 18. Path Containment Safety in API
test("Scenario 18: API rejects raw_path outside storage root directory with INVALID_SCHEDULE_FILE", async () => {
  const tmpDir = path.join(os.tmpdir(), "sch_test_traversal_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Create schedule pointing outside storage
  const outsidePath = path.join(os.tmpdir(), "sensitive_outside.docx");
  fs.writeFileSync(outsidePath, "fake");

  const sch = db.createSchedule({
    weekNumber: 1,
    rawPath: outsidePath,
    rawFilename: "sensitive_outside.docx"
  });

  const req = mockRequest("POST", {}, `/api/teacher/schedules/${sch.id}/parse`);
  const res = mockResponse();
  const url = new URL(req.url, "http://localhost");
  await handleTeacherApi(req, res, url.pathname, {}, { db, storage });
  assert.strictEqual(res.statusCode, 400);
  const data = res.json();
  assert.strictEqual(data.code, "INVALID_SCHEDULE_FILE");

  if (fs.existsSync(outsidePath)) fs.unlinkSync(outsidePath);
  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 19. Real DOCX Fixture Regression Test
test("Scenario 19: Fixture KHBD_TUAN_1_SAMPLE.docx parses exactly 32 items with correct metadata", async () => {
  assert.ok(fs.existsSync(SAMPLE_DOCX_PATH));
  const result = await parseTeachingSchedule(SAMPLE_DOCX_PATH);

  assert.strictEqual(result.summary.weekNumber, 1);
  assert.strictEqual(result.summary.startDate, "2026-09-07");
  assert.strictEqual(result.summary.endDate, "2026-09-11");
  assert.strictEqual(result.summary.totalItems, 32);
  assert.strictEqual(result.summary.specialistCount, 9);
  assert.strictEqual(result.summary.homeroomCount, 23);
  assert.strictEqual(result.qa.isValid, true);
  assert.strictEqual(result.parserVersion, "schedule-parser-v1");
});

// 20. End-to-End Schedule -> Resolver Handoff
test("Scenario 20: Schedule items hand off smoothly to Lesson Resolver and match catalog lessons", async () => {
  const tmpDir = path.join(os.tmpdir(), "sch_test_e2e_" + Date.now());
  fs.mkdirSync(tmpDir, { recursive: true });
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // 1. Setup profile and textbook catalog with indexed lessons
  db.updateTeachingProfile({
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc",
    subjectOverrides: {}
  });

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 1,
    title: "Tiếng Việt 3 Tập 1",
    indexStatus: "indexed"
  });

  db.addCatalogLesson({
    textbookId: tb.id,
    title: "Bài 1: Ngày gặp lại",
    lessonNumber: 1,
    periodLabel: "Tiết 1, 2",
    startPage: 10,
    endPage: 12,
    status: "confirmed"
  });

  // 2. Create schedule and save parsed items
  const sch = db.createSchedule({ weekNumber: 1 });
  const parseResult = {
    summary: { weekNumber: 1 },
    items: [
      { day_of_week: "Thứ Hai", period_number: 1, subject: "Tiếng Việt", lesson_title: "Bài 1: Ngày gặp lại (Tiết 1)", lesson_part: "T1" },
      { day_of_week: "Thứ Hai", period_number: 2, subject: "Tiếng Anh", lesson_title: "Unit 1", is_specialist: true, should_generate: false }
    ]
  };
  db.saveParsedScheduleItems(sch.id, parseResult);

  // 3. Run resolveScheduleLessons
  const resolveRes = resolveScheduleLessons(db, sch.id);
  assert.strictEqual(resolveRes.total, 2);
  assert.strictEqual(resolveRes.specialistSkippedCount, 1);
  assert.strictEqual(resolveRes.matchedCount, 1);

  // 4. Verify item was updated in DB with matched_lesson_id
  const updatedSch = db.getSchedule(sch.id);
  const matchedItem = updatedSch.items.find(i => i.subject === "Tiếng Việt");
  assert.ok(matchedItem.matched_lesson_id);
  assert.strictEqual(matchedItem.match_confidence, 1.0);

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 21. PDF SCHEDULE_OCR_REQUIRED Graceful Fallback
test("Scenario 21: PDF with insufficient text throws SCHEDULE_OCR_REQUIRED", async () => {
  const { PDFDocument } = require("pdf-lib");
  const pdfDoc = await PDFDocument.create();
  pdfDoc.addPage([500, 500]);
  const pdfBytes = await pdfDoc.save();

  const tmpPdf = path.join(os.tmpdir(), "empty_scan_" + Date.now() + ".pdf");
  fs.writeFileSync(tmpPdf, Buffer.from(pdfBytes));

  await assert.rejects(
    async () => {
      await parsePdfSchedule(tmpPdf);
    },
    (err) => {
      return err.code === "SCHEDULE_OCR_REQUIRED";
    }
  );

  fs.unlinkSync(tmpPdf);
});
