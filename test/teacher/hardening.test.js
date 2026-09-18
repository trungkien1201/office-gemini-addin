"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const os = require("os");
const fs = require("fs");
const { DatabaseSync } = require("node:sqlite");

const { TeacherDatabase, DB_SCHEMA_VERSION } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const {
  normalizePeriodLabel,
  normalizeLessonTitle,
  templateAppliesToGrade,
  slugifyVietnamese,
  sanitizeUploadFilename,
  validateFileSignature,
  getTextbookStatusPresentation,
  escapeHtml,
  escapeAttribute,
  isValidSlug,
  normalizeSubjectName,
  getTemplateGradeSpecificity,
  getTemplateResolutionType
} = require("../../src/teacher/utils");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

// Mock HTTP helper with Dependency Injection for 100% isolated tests
function mockApiCall(method, urlPath, body = null, dependencies = {}) {
  return new Promise((resolve) => {
    const req = {
      method,
      url: urlPath,
      body: body || {}
    };
    let statusCode = 200;
    let headers = {};
    let responseBody = "";

    const res = {
      writeHead(code, hdrs) {
        statusCode = code;
        headers = hdrs || {};
      },
      end(data) {
        responseBody = data;
        let parsed = null;
        try {
          parsed = JSON.parse(responseBody);
        } catch (_) {
          parsed = responseBody;
        }
        resolve({ status: statusCode, headers, body: parsed });
      }
    };

    handleTeacherApi(req, res, urlPath, {}, dependencies);
  });
}

// 1. Status Presentation: uploaded !== indexed
test("Phase 2.1 - Status Presentation: uploaded !== indexed và không default unknown thành success", () => {
  const uploaded = getTextbookStatusPresentation("uploaded");
  const indexed = getTextbookStatusPresentation("indexed");
  const pending = getTextbookStatusPresentation("pending");
  const error = getTextbookStatusPresentation("error");
  const unknown = getTextbookStatusPresentation("unknown_state");

  assert.notEqual(uploaded.label, indexed.label);
  assert.equal(uploaded.label, "📥 Đã tải, chưa index");
  assert.equal(uploaded.isIndexed, false);

  assert.equal(indexed.label, "✅ Đã index");
  assert.equal(indexed.isIndexed, true);

  assert.equal(pending.label, "⏳ Chờ xử lý");
  assert.equal(pending.isIndexed, false);

  assert.equal(error.label, "❌ Lỗi");
  assert.equal(error.isIndexed, false);

  assert.equal(unknown.label, "⚠ Không xác định");
  assert.equal(unknown.isIndexed, false);
});

// 2. Period Normalization
test("Phase 2.1 - Period Normalization: chuẩn hóa T1, (T1), Tiết 1, Tiết1, T 1 thành T1", () => {
  assert.equal(normalizePeriodLabel("T1"), "T1");
  assert.equal(normalizePeriodLabel("(T1)"), "T1");
  assert.equal(normalizePeriodLabel("Tiết 1"), "T1");
  assert.equal(normalizePeriodLabel("Tiết1"), "T1");
  assert.equal(normalizePeriodLabel("T 1"), "T1");
  assert.equal(normalizePeriodLabel("T2"), "T2");
  assert.equal(normalizePeriodLabel("Tiết 2"), "T2");
  assert.equal(normalizePeriodLabel("Tiết 10"), "T10");
  assert.equal(normalizePeriodLabel(""), "");
  assert.equal(normalizePeriodLabel("Toán"), "");
});

// 3. Lesson Title Normalization
test("Phase 2.1 - Lesson Title Normalization: Unicode NFC, bỏ Bài 1:, chuẩn hóa khoảng trắng", () => {
  const norm1 = normalizeLessonTitle("Bài 01: Ngày gặp lại");
  const norm2 = normalizeLessonTitle("Bài 1 - Ngày gặp lại");
  const norm3 = normalizeLessonTitle("Ngày gặp lại");

  assert.equal(norm1, "ngày gặp lại");
  assert.equal(norm2, "ngày gặp lại");
  assert.equal(norm3, "ngày gặp lại");

  assert.equal(normalizeLessonTitle("Ôn tập các số đến 1000"), "ôn tập các số đến 1000");
});

// 4. Template Grade Scope Matching
test("Phase 2.1 - Template Grade Scope: lớp 3 chọn đúng template lớp 3, không nhầm lớp 1", () => {
  assert.equal(templateAppliesToGrade("3", 3), true);
  assert.equal(templateAppliesToGrade("3", 1), false);
  assert.equal(templateAppliesToGrade("1-5", 3), true);
  assert.equal(templateAppliesToGrade("Tiểu học", 3), true);
  assert.equal(templateAppliesToGrade("Tiểu học", 7), false);
  assert.equal(templateAppliesToGrade("all", 3), true);
  assert.equal(templateAppliesToGrade("", 3), true);
});

// 5. Slugify Vietnamese
test("Phase 2.1 - Slugify Vietnamese: deterministic, sạch ký tự", () => {
  assert.equal(slugifyVietnamese("Tiếng Việt"), "tieng-viet");
  assert.equal(slugifyVietnamese("Tự nhiên và Xã hội"), "tu-nhien-va-xa-hoi");
  assert.equal(slugifyVietnamese("Đạo đức"), "dao-duc");
  assert.equal(slugifyVietnamese("Hoạt động trải nghiệm"), "hoat-dong-trai-nghiem");
});

// 6. Safe Upload Filename & Path Traversal Prevention
test("Phase 2.1 - Path Traversal Prevention: ../../x.pdf không thoát khỏi storage", () => {
  const tmpRoot = path.join(os.tmpdir(), "test_path_traversal_" + Date.now());
  const storage = new TeacherStorage(tmpRoot);

  const safeFilename = sanitizeUploadFilename("../../evil.pdf", [".pdf"]);
  assert.equal(safeFilename, "evil.pdf");
  assert.ok(!safeFilename.includes(".."));

  const targetPath = storage.getTextbookPath("canh-dieu", 3, "Toán", "../../hack.pdf");
  assert.ok(targetPath.startsWith(path.resolve(storage.paths.textbooks)));
  assert.ok(!targetPath.includes(".."));

  assert.throws(() => {
    sanitizeUploadFilename("virus.exe", [".pdf"]);
  }, /Định dạng tệp không được phép/);

  fs.rmSync(tmpRoot, { recursive: true, force: true });
});

// 7. File Signature Validation
test("Phase 2.1 - Signature Validation: nhận diện đúng PDF và DOCX", () => {
  const pdfHeader = Buffer.from("%PDF-1.4 sample content");
  const docxHeader = Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x00, 0x00]);
  const fakeHeader = Buffer.from("NOT_A_PDF_OR_DOCX");

  assert.equal(validateFileSignature(pdfHeader, "pdf"), true);
  assert.equal(validateFileSignature(docxHeader, "pdf"), false);
  assert.equal(validateFileSignature(docxHeader, "docx"), true);
  assert.equal(validateFileSignature(fakeHeader, "pdf"), false);
  assert.equal(validateFileSignature(fakeHeader, "docx"), false);
});

// 8. XSS Escaping
test("Phase 2.1 - XSS Prevention: escape HTML body và attribute an toàn", () => {
  const attack1 = '"><img src=x onerror=alert(1)>';
  const attack2 = 'Bài "A" <test> & thử';

  const escapedHtml1 = escapeHtml(attack1);
  const escapedAttr1 = escapeAttribute(attack1);

  assert.ok(!escapedHtml1.includes("<img"));
  assert.ok(!escapedAttr1.includes('"'));
  assert.ok(!escapedAttr1.includes("<img"));

  const escapedHtml2 = escapeHtml(attack2);
  const escapedAttr2 = escapeAttribute(attack2);
  assert.ok(escapedHtml2.includes("&lt;test&gt;"));
  assert.ok(escapedHtml2.includes("&amp;"));
  assert.ok(escapedAttr2.includes("&quot;A&quot;"));
});

// 9. Database Migrations & Columns
test("Phase 2.1 - Database Migration: PRAGMA user_version = 3 và các cột metadata tồn tại", () => {
  const db = new TeacherDatabase(":memory:");
  const ver = db.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(ver, DB_SCHEMA_VERSION);
  assert.ok(ver >= 3);

  const schCols = db.getTableColumns("teaching_schedules");
  assert.ok(schCols.includes("raw_path"));
  assert.ok(schCols.includes("file_hash"));
  assert.ok(schCols.includes("parse_status"));
  assert.ok(schCols.includes("parse_error"));
  assert.ok(schCols.includes("parser_version"));

  const itemCols = db.getTableColumns("teaching_schedule_items");
  assert.ok(itemCols.includes("parse_confidence"));
  assert.ok(itemCols.includes("raw_text"));
  assert.ok(itemCols.includes("parse_notes"));
});

// 10. Foreign Key ON & Cascade Deletion
test("Phase 2.1 - Foreign Key ON & Cascade Delete: xóa textbook và schedule không để orphan rows", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3"
  });

  db.addTextbookPage({
    textbookId: tb.id,
    pageNumber: 1,
    rawText: "Bài mở đầu",
    cleanedText: "Bài mở đầu"
  });

  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập",
    periodLabel: "T1",
    startPage: 1,
    endPage: 2
  });

  assert.equal(db.getTextbookPages(tb.id).length, 1);
  assert.equal(db.getCatalogLessons(tb.id).length, 1);

  db.deleteTextbook(tb.id);

  assert.equal(db.getTextbookPages(tb.id).length, 0);
  assert.equal(db.getCatalogLessons(tb.id).length, 0);

  const sch = db.createSchedule({
    weekNumber: 1,
    startDate: "2026-09-07",
    endDate: "2026-09-11"
  });

  db.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 1,
    subject: "Toán",
    lessonTitle: "Bài 1"
  });

  assert.equal(db.getSchedule(sch.id).items.length, 1);

  db.deleteSchedule(sch.id);
  const orphanItems = db.db.prepare("SELECT * FROM teaching_schedule_items WHERE schedule_id = ?").all(sch.id);
  assert.equal(orphanItems.length, 0);
});

// 11. updateScheduleItem Validation
test("Phase 2.1 - updateScheduleItem: cập nhật đầy đủ các trường và chặn giá trị không hợp lệ", () => {
  const db = new TeacherDatabase(":memory:");
  const sch = db.createSchedule({ weekNumber: 1 });
  const itemId = db.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 1,
    subject: "Toán",
    lessonTitle: "Bài 1",
    teacherType: "homeroom"
  });

  db.updateScheduleItem(itemId, {
    lesson_title: "Bài 1: Ôn tập các số đến 1000",
    lesson_part: "T1",
    should_generate: 0,
    match_confidence: 0.85,
    parse_confidence: 0.95,
    raw_text: "Tiết 1: Toán - Bài 1",
    parse_notes: "Đã khớp với SGK KNTT Lớp 3"
  });

  const updated = db.getSchedule(sch.id).items[0];
  assert.equal(updated.lesson_title, "Bài 1: Ôn tập các số đến 1000");
  assert.equal(updated.lesson_part, "T1");
  assert.equal(updated.should_generate, 0);
  assert.equal(updated.match_confidence, 0.85);
  assert.equal(updated.parse_confidence, 0.95);
  assert.equal(updated.raw_text, "Tiết 1: Toán - Bài 1");
  assert.equal(updated.parse_notes, "Đã khớp với SGK KNTT Lớp 3");

  assert.throws(() => {
    db.updateScheduleItem(itemId, { match_confidence: 1.5 });
  }, /match_confidence phải.*từ 0.*đến 1/);

  assert.throws(() => {
    db.updateScheduleItem(itemId, { parse_confidence: -0.1 });
  }, /parse_confidence phải.*từ 0.*đến 1/);

  assert.throws(() => {
    db.updateScheduleItem(itemId, { teacher_type: "principal" });
  }, /teacher_type phải là 'homeroom' hoặc 'specialist'/);
});

// 12. findCatalogLessons với periodLabel filter
test("Phase 2.1 - findCatalogLessons: lọc chính xác T1 và T2 của cùng bài học", () => {
  const db = new TeacherDatabase(":memory:");
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3"
  });

  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ngày gặp lại",
    periodLabel: "T1",
    startPage: 8,
    endPage: 9
  });

  db.addCatalogLesson({
    textbookId: tb.id,
    lessonNumber: 1,
    title: "Bài 1: Ngày gặp lại",
    periodLabel: "T2",
    startPage: 10,
    endPage: 11
  });

  const resultsT2 = db.findCatalogLessons({
    subject: "Tiếng Việt",
    grade: 3,
    normalizedTitle: "ngày gặp lại",
    periodLabel: "Tiết 2"
  });

  assert.equal(resultsT2.length, 1);
  assert.equal(resultsT2[0].period_label, "T2");
  assert.equal(resultsT2[0].start_page, 10);

  const resultsAll = db.findCatalogLessons({
    subject: "Tiếng Việt",
    grade: 3,
    normalizedTitle: "ngày gặp lại"
  });
  assert.equal(resultsAll.length, 2);
});

// 13. Subject Template Resolution Grade-Aware
test("Phase 2.1 - getSubjectTemplateBySubject: ưu tiên đúng khối lớp trước khi fallback", () => {
  const db = new TeacherDatabase(":memory:");

  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "1",
    name: "Mẫu Tiếng Việt Lớp 1"
  });

  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "3",
    name: "Mẫu Tiếng Việt Lớp 3"
  });

  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "all",
    name: "Mẫu Tiếng Việt Chung"
  });

  const tpl3 = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
  assert.equal(tpl3.name, "Mẫu Tiếng Việt Lớp 3");

  const tpl1 = db.getSubjectTemplateBySubject("Tiếng Việt", 1);
  assert.equal(tpl1.name, "Mẫu Tiếng Việt Lớp 1");

  const tpl4 = db.getSubjectTemplateBySubject("Tiếng Việt", 4);
  assert.equal(tpl4.name, "Mẫu Tiếng Việt Chung");
});

// 14. API Contracts with Isolated Temporary Storage and DB
test("Phase 2.1 - API Contracts: validation, persistence editionYear = 2026", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_api_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  // 1. GET /book-series
  const resSeries = await mockApiCall("GET", "/api/teacher/book-series", null, deps);
  assert.equal(resSeries.status, 200);
  assert.ok(resSeries.body.series.length >= 3);

  // 2. POST /book-series tạo bộ mới
  const testSlug = "cung-kham-pha";
  const resNewSeries = await mockApiCall("POST", "/api/teacher/book-series", {
    name: "Cùng Khám Phá",
    slug: testSlug,
    publisher: "NXB Hà Nội"
  }, deps);
  assert.equal(resNewSeries.status, 201);
  assert.equal(resNewSeries.body.series.slug, testSlug);

  // 3. POST /profile
  const resProfile = await mockApiCall("POST", "/api/teacher/profile", {
    defaultGrade: 4,
    defaultBookSeriesId: testSlug
  }, deps);
  assert.equal(resProfile.status, 200);
  assert.equal(resProfile.body.profile.defaultGrade, 4);
  assert.equal(resProfile.body.profile.defaultBookSeriesId, testSlug);

  // 4. POST /textbooks với editionYear 2026
  const resTb = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: testSlug,
    grade: 4,
    subject: "Lịch sử và Địa lí",
    editionYear: 2026,
    title: "Lịch sử và Địa lí 4"
  }, deps);
  assert.equal(resTb.status, 201);
  assert.equal(resTb.body.textbook.edition_year, 2026);
  assert.equal(resTb.body.textbook.index_status, "pending");

  // 5. POST /textbooks với invalid PDF buffer
  const resBadPdf = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: testSlug,
    grade: 4,
    subject: "Khoa học",
    filename: "test.pdf",
    base64: Buffer.from("NOT_A_REAL_PDF").toString("base64")
  }, deps);
  assert.equal(resBadPdf.status, 400);
  assert.equal(resBadPdf.body.code, "INVALID_FILE_SIGNATURE");

  // 6. POST /schedules với source metadata
  const resSch = await mockApiCall("POST", "/api/teacher/schedules", {
    weekNumber: 3,
    startDate: "2026-09-21",
    endDate: "2026-09-25",
    filename: "Tuan_3.docx",
    base64: Buffer.from([0x50, 0x4b, 0x03, 0x04, 0x00, 0x00]).toString("base64"),
    items: [
      { dayOfWeek: "Hai", periodNumber: 1, subject: "Toán", lessonTitle: "Bài 5: Phép cộng", teacherType: "homeroom" }
    ]
  }, deps);
  assert.equal(resSch.status, 201);
  assert.equal(resSch.body.schedule.week_number, 3);
  assert.equal(resSch.body.schedule.parse_status, "ready");
  assert.ok(resSch.body.schedule.file_hash);

  // 7. PATCH /schedules/:id/items/:itemId
  const schId = resSch.body.schedule.id;
  const itId = resSch.body.schedule.items[0].id;

  const resPatch = await mockApiCall("PATCH", `/api/teacher/schedules/${schId}/items/${itId}`, {
    lesson_title: "Bài 5: Phép cộng có nhớ",
    period_number: 2,
    match_confidence: 0.9,
    parse_confidence: 0.95
  }, deps);
  assert.equal(resPatch.status, 200);
  assert.equal(resPatch.body.item.lesson_title, "Bài 5: Phép cộng có nhớ");
  assert.equal(resPatch.body.item.period_number, 2);
  assert.equal(resPatch.body.item.match_confidence, 0.9);
  assert.equal(resPatch.body.item.parse_confidence, 0.95);

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 15. Phase 2.2: Legacy Database Migration (Rebuild Tables & Cascade Delete Retrofit)
test("Phase 2.2 - Legacy Database Migration: retrofit ON DELETE CASCADE cho database cũ", () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_legacy_db_"));
  const dbFile = path.join(tmpDir, "legacy.db");

  const rawDb = new DatabaseSync(dbFile);
  rawDb.exec("PRAGMA foreign_keys = OFF;");
  rawDb.exec(`
    CREATE TABLE book_series (
      id TEXT PRIMARY KEY,
      name TEXT NOT NULL,
      slug TEXT NOT NULL UNIQUE,
      publisher TEXT DEFAULT '',
      active INTEGER DEFAULT 1,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP,
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE textbooks (
      id TEXT PRIMARY KEY,
      book_series_id TEXT NOT NULL,
      grade INTEGER NOT NULL,
      subject TEXT NOT NULL,
      volume INTEGER,
      title TEXT NOT NULL,
      edition_year INTEGER,
      publisher TEXT,
      pdf_path TEXT,
      file_hash TEXT,
      page_count INTEGER DEFAULT 0,
      index_status TEXT DEFAULT 'pending',
      uploaded_at TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP,
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE textbook_pages (
      id TEXT PRIMARY KEY,
      textbook_id TEXT NOT NULL REFERENCES textbooks(id),
      page_number INTEGER NOT NULL,
      printed_page_number INTEGER,
      text_content TEXT,
      image_path TEXT,
      searchable_text TEXT,
      metadata_json TEXT,
      indexed_at TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE lesson_catalog (
      id TEXT PRIMARY KEY,
      textbook_id TEXT NOT NULL REFERENCES textbooks(id),
      lesson_number INTEGER,
      title TEXT NOT NULL,
      normalized_title TEXT NOT NULL,
      period_label TEXT,
      start_page INTEGER NOT NULL,
      end_page INTEGER NOT NULL,
      keywords TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE teaching_schedules (
      id TEXT PRIMARY KEY,
      week_number INTEGER NOT NULL,
      start_date TEXT,
      end_date TEXT,
      raw_filename TEXT,
      raw_path TEXT,
      file_hash TEXT,
      parse_status TEXT DEFAULT 'pending',
      parse_error TEXT,
      parser_version TEXT DEFAULT 'v1',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP,
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE teaching_schedule_items (
      id TEXT PRIMARY KEY,
      schedule_id TEXT NOT NULL REFERENCES teaching_schedules(id),
      date TEXT,
      day_of_week TEXT,
      period_number INTEGER NOT NULL,
      subject TEXT NOT NULL,
      lesson_title TEXT,
      lesson_part TEXT,
      adjustment TEXT,
      teacher_type TEXT DEFAULT 'homeroom',
      should_generate INTEGER DEFAULT 1,
      matched_lesson_id TEXT,
      match_confidence REAL DEFAULT 1.0,
      parse_confidence REAL DEFAULT 1.0,
      raw_text TEXT,
      parse_notes TEXT,
      status TEXT DEFAULT 'pending',
      created_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE teaching_profiles (
      id TEXT PRIMARY KEY,
      default_grade INTEGER DEFAULT 3,
      default_book_series_id TEXT DEFAULT 'ket-noi-tri-thuc',
      subject_overrides_json TEXT DEFAULT '{}',
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE subject_templates (
      id TEXT PRIMARY KEY,
      subject TEXT NOT NULL,
      grade_scope TEXT DEFAULT 'all',
      name TEXT NOT NULL,
      docx_path TEXT NOT NULL,
      is_default INTEGER DEFAULT 1,
      analyzed_json TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP,
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    CREATE TABLE generated_lesson_plans (
      id TEXT PRIMARY KEY,
      schedule_item_id TEXT NOT NULL REFERENCES teaching_schedule_items(id),
      subject TEXT NOT NULL,
      grade INTEGER NOT NULL,
      book_series_id TEXT,
      lesson_title TEXT NOT NULL,
      lesson_part TEXT,
      plan_json TEXT NOT NULL,
      qa_status TEXT DEFAULT 'pending',
      qa_warnings_json TEXT,
      docx_artifact_path TEXT,
      created_at TEXT DEFAULT CURRENT_TIMESTAMP,
      updated_at TEXT DEFAULT CURRENT_TIMESTAMP
    );
    PRAGMA user_version = 2;
  `);

  rawDb.exec(`
    INSERT INTO book_series (id, name, slug) VALUES ('kntt', 'Kết nối tri thức', 'kntt');
    INSERT INTO textbooks (id, book_series_id, grade, subject, title, pdf_path) VALUES ('tb-1', 'kntt', 3, 'Toán', 'Toán 3', 'fake.pdf');
    INSERT INTO textbook_pages (id, textbook_id, page_number, text_content) VALUES ('p-1', 'tb-1', 1, 'Trang 1');
    INSERT INTO lesson_catalog (id, textbook_id, lesson_number, title, normalized_title, start_page, end_page) VALUES ('c-1', 'tb-1', 1, 'Bài 1', 'bai 1', 1, 2);
    INSERT INTO teaching_schedules (id, week_number) VALUES ('sch-1', 1);
    INSERT INTO teaching_schedule_items (id, schedule_id, period_number, subject, lesson_title) VALUES ('it-1', 'sch-1', 1, 'Toán', 'Bài 1');
    INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, lesson_title, plan_json) VALUES ('plan-1', 'it-1', 'Toán', 3, 'Bài 1', '{"title":"Bài 1"}');
  `);
  rawDb.close();

  const upgradedDb = new TeacherDatabase(dbFile);
  const version = upgradedDb.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(version, DB_SCHEMA_VERSION);

  // FK check sạch
  const violations = upgradedDb.db.prepare("PRAGMA foreign_key_check;").all();
  assert.equal(violations.length, 0);

  assert.equal(upgradedDb.getTextbook("tb-1").title, "Toán 3");
  assert.equal(upgradedDb.getTextbookPages("tb-1").length, 1);
  assert.equal(upgradedDb.getCatalogLessons("tb-1").length, 1);
  assert.equal(upgradedDb.getSchedule("sch-1").items.length, 1);
  assert.ok(upgradedDb.getGeneratedLessonPlan("plan-1"));

  // Xóa textbook -> cascade xóa trang và catalog
  upgradedDb.deleteTextbook("tb-1");
  assert.equal(upgradedDb.getTextbookPages("tb-1").length, 0);
  assert.equal(upgradedDb.getCatalogLessons("tb-1").length, 0);

  // Xóa schedule -> cascade xóa items và generated_lesson_plans
  upgradedDb.deleteSchedule("sch-1");
  const remainingItems = upgradedDb.db.prepare("SELECT * FROM teaching_schedule_items WHERE schedule_id = ?").all("sch-1");
  assert.equal(remainingItems.length, 0);
  assert.equal(upgradedDb.getGeneratedLessonPlan("plan-1"), null);

  upgradedDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 16. Phase 2.2: Atomic Migration Rollback on Failure
test("Phase 2.2 - Atomic Migration Rollback on Failure: rollback an toàn khi migration lỗi", () => {
  const dbInstance = new TeacherDatabase(":memory:");
  const initialVersion = dbInstance.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(initialVersion, DB_SCHEMA_VERSION);

  assert.throws(() => {
    dbInstance.executeAtomicMigration(initialVersion + 1, () => {
      dbInstance.db.exec("CREATE TABLE rollback_test (id TEXT PRIMARY KEY);");
      throw new Error("Lỗi giả lập để kiểm tra transaction rollback");
    });
  }, /Lỗi giả lập để kiểm tra transaction rollback/);

  const finalVersion = dbInstance.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(finalVersion, initialVersion);

  const tableExists = dbInstance.db.prepare("SELECT name FROM sqlite_master WHERE type='table' AND name='rollback_test'").get();
  assert.equal(tableExists, undefined);

  dbInstance.close();
});

// 17. Phase 2.2: Standardized Error Codes in API Router
test("Phase 2.2 - API Error Codes: mã lỗi chuẩn hóa cho toàn bộ router", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_errors_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  // 1. INVALID_SLUG
  const resSlug = await mockApiCall("POST", "/api/teacher/book-series", {
    name: "Sách mới",
    slug: "Khong-hop-le_123!"
  }, deps);
  assert.equal(resSlug.status, 400);
  assert.equal(resSlug.body.code, "INVALID_SLUG");

  // 2. INVALID_BOOK_SERIES (Profile)
  const resSeries = await mockApiCall("POST", "/api/teacher/profile", {
    defaultBookSeriesId: "bo-sach-ma-khong-ton-tai"
  }, deps);
  assert.equal(resSeries.status, 400);
  assert.equal(resSeries.body.code, "INVALID_BOOK_SERIES");

  // 3. INVALID_BOOK_SERIES (Profile subjectOverrides)
  const resOverride = await mockApiCall("POST", "/api/teacher/profile", {
    subjectOverrides: { "Tiếng Anh": "bo-sach-khong-ton-tai" }
  }, deps);
  assert.equal(resOverride.status, 400);
  assert.equal(resOverride.body.code, "INVALID_BOOK_SERIES");

  // 4. INVALID_GRADE
  const resGrade = await mockApiCall("POST", "/api/teacher/profile", {
    defaultGrade: 15
  }, deps);
  assert.equal(resGrade.status, 400);
  assert.equal(resGrade.body.code, "INVALID_GRADE");

  // 5. INVALID_EDITION_YEAR (< 2018)
  const resYearLow = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    editionYear: 2015
  }, deps);
  assert.equal(resYearLow.status, 400);
  assert.equal(resYearLow.body.code, "INVALID_EDITION_YEAR");

  // 6. INVALID_EDITION_YEAR (> 2030)
  const resYearHigh = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    editionYear: 2035
  }, deps);
  assert.equal(resYearHigh.status, 400);
  assert.equal(resYearHigh.body.code, "INVALID_EDITION_YEAR");

  // 7. INVALID_FILE_TYPE (.exe)
  const resBadExt = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    filename: "virus.exe",
    base64: Buffer.from("%PDF-1.4").toString("base64")
  }, deps);
  assert.equal(resBadExt.status, 400);
  assert.equal(resBadExt.body.code, "INVALID_FILE_TYPE");

  // 8. INVALID_FILE_SIGNATURE
  const resBadSig = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    filename: "textbook.pdf",
    base64: Buffer.from("FAKE_FILE_DATA").toString("base64")
  }, deps);
  assert.equal(resBadSig.status, 400);
  assert.equal(resBadSig.body.code, "INVALID_FILE_SIGNATURE");

  // 9. INVALID_SCHEDULE_ITEM (week <= 0)
  const resBadWeek = await mockApiCall("POST", "/api/teacher/schedules", {
    weekNumber: -2
  }, deps);
  assert.equal(resBadWeek.status, 400);
  assert.equal(resBadWeek.body.code, "INVALID_SCHEDULE_ITEM");

  // 10. NOT_FOUND
  const resNotFound = await mockApiCall("GET", "/api/teacher/schedules/non-existent-id", null, deps);
  assert.equal(resNotFound.status, 404);
  assert.equal(resNotFound.body.code, "NOT_FOUND");

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 18. Phase 2.2 / Phase 2.3: Schedule Availability Endpoint
test("Phase 2.2 - Schedule Availability: tra cứu chính xác SGK và Mẫu cho từng tiết dạy", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_avail_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 - Tập 1",
    indexStatus: "indexed",
    understandingStatus: "completed"
  });

  tmpDb.saveSubjectTemplate({
    subject: "Toán",
    gradeScope: "3",
    name: "Mẫu giáo án Toán Lớp 3"
  });

  const sch = tmpDb.createSchedule({ weekNumber: 1 });
  tmpDb.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 1,
    subject: "Toán",
    lessonTitle: "Bài 1: Ôn tập các số đến 1000",
    teacherType: "homeroom"
  });
  tmpDb.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 2,
    subject: "Tiếng Việt",
    lessonTitle: "Bài 1: Ngày gặp lại",
    teacherType: "homeroom"
  });
  tmpDb.addScheduleItem(sch.id, {
    dayOfWeek: "Ba",
    periodNumber: 1,
    subject: "Tiếng Anh",
    lessonTitle: "GVBM dạy",
    teacherType: "specialist"
  });

  const res = await mockApiCall("GET", `/api/teacher/schedules/${sch.id}/availability`, null, deps);
  assert.equal(res.status, 200);
  assert.equal(res.body.totalItems, 3);
  assert.equal(res.body.specialistCount, 1);
  assert.equal(res.body.readyForGenerationCount, 1);
  assert.equal(res.body.blockedCount, 1);

  const items = res.body.items;
  // Tiết 1: Toán
  assert.equal(items[0].subject, "Toán");
  assert.equal(items[0].hasTextbook, true);
  assert.equal(items[0].textbook.exists, true);
  assert.equal(items[0].textbook.ready, true);
  assert.equal(items[0].hasTemplate, true);
  assert.equal(items[0].isReadyForGeneration, true);
  assert.equal(items[0].isSpecialist, false);
  assert.equal(items[0].isSkipped, false);

  // Tiết 2: Tiếng Việt
  assert.equal(items[1].subject, "Tiếng Việt");
  assert.equal(items[1].hasTextbook, false);
  assert.equal(items[1].textbook.exists, false);
  assert.equal(items[1].textbook.ready, false);
  assert.equal(items[1].isReadyForGeneration, false);

  // Tiết 3: Tiếng Anh (GVBM)
  assert.equal(items[2].subject, "Tiếng Anh");
  assert.equal(items[2].isSpecialist, true);
  assert.equal(items[2].isSkipped, true);
  assert.equal(items[2].isReadyForGeneration, false);

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 19. Phase 2.2: Subject Normalization & Template Specificity Ranking
test("Phase 2.2 - Subject Normalization & Specificity: chuẩn hóa tên môn và thứ bậc ưu tiên mẫu", () => {
  // 1. Chuẩn hóa tên môn
  assert.equal(normalizeSubjectName("Tiếng Việt( TC)"), "Tiếng Việt");
  assert.equal(normalizeSubjectName("Toán (TC-AI)"), "Toán");
  assert.equal(normalizeSubjectName("TNXH"), "Tự nhiên và Xã hội");
  assert.equal(normalizeSubjectName("HĐTN"), "Hoạt động trải nghiệm");
  assert.equal(normalizeSubjectName("GDTC*"), "Giáo dục thể chất");

  // 2. Thang điểm specificity của Template
  assert.equal(getTemplateGradeSpecificity("3", 3), 4);
  assert.equal(getTemplateGradeSpecificity("1-3", 3), 3);
  assert.equal(getTemplateGradeSpecificity("Tiểu học", 3), 2);
  assert.equal(getTemplateGradeSpecificity("all", 3), 1);
  assert.equal(getTemplateGradeSpecificity("", 3), 1);
  assert.equal(getTemplateGradeSpecificity("1", 3), 0);

  // 3. Kiểm tra DB tự động ưu tiên specificity 4 hơn specificity 3, 2, 1
  const db = new TeacherDatabase(":memory:");

  db.saveSubjectTemplate({ subject: "Toán", gradeScope: "all", name: "Toán Toàn Cấp" });
  db.saveSubjectTemplate({ subject: "Toán", gradeScope: "Tiểu học", name: "Toán Tiểu Học" });
  db.saveSubjectTemplate({ subject: "Toán", gradeScope: "1-3", name: "Toán Khối 1-3" });
  db.saveSubjectTemplate({ subject: "Toán", gradeScope: "3", name: "Toán Chuẩn Lớp 3" });

  const chosen = db.getSubjectTemplateBySubject("Toán", 3);
  assert.equal(chosen.name, "Toán Chuẩn Lớp 3");

  db.close();
});

// 20. Phase 2.3: Textbook Availability Statuses & Candidate Ranking (Cases A-G + GVBM)
test("Phase 2.3 - Textbook Availability: đầy đủ các trạng thái pending, uploaded, indexing, indexed, error và ranking candidates", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_avail_p23_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  // Setup template cho Toán, Tiếng Việt
  tmpDb.saveSubjectTemplate({ subject: "Toán", gradeScope: "3", name: "Mẫu Toán 3" });
  tmpDb.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "3", name: "Mẫu TV 3" });

  // Sách Pending
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Mĩ thuật",
    title: "Mĩ thuật 3",
    indexStatus: "pending"
  });

  // Sách Uploaded
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Đạo đức",
    title: "Đạo đức 3",
    indexStatus: "uploaded"
  });

  // Sách Indexing
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Khoa học",
    title: "Khoa học 3",
    indexStatus: "indexing"
  });

  // Sách Error
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Lịch sử",
    title: "Lịch sử 3",
    indexStatus: "error"
  });

  // Sách Indexed (Toán)
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 - Tập 1",
    indexStatus: "indexed",
    understandingStatus: "completed"
  });

  // Hai candidate cho Tiếng Việt: 1 uploaded và 1 indexed (candidate ranking)
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3 Bản Tải Lên",
    indexStatus: "uploaded"
  });
  tmpDb.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3 Bản Đã Index",
    indexStatus: "indexed",
    understandingStatus: "completed"
  });

  const sch = tmpDb.createSchedule({ weekNumber: 2 });
  // Item A: Không có SGK (Âm nhạc)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Hai", periodNumber: 1, subject: "Âm nhạc", lessonTitle: "Bài Hát 1" });
  // Item B: Pending (Mĩ thuật)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Hai", periodNumber: 2, subject: "Mĩ thuật", lessonTitle: "Vẽ Tranh" });
  // Item C: Uploaded (Đạo đức)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Hai", periodNumber: 3, subject: "Đạo đức", lessonTitle: "Kính Trọng Thầy Cô" });
  // Item D: Indexing (Khoa học)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Ba", periodNumber: 1, subject: "Khoa học", lessonTitle: "Sự Biến Đổi Vật Chất" });
  // Item E: Error (Lịch sử)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Ba", periodNumber: 2, subject: "Lịch sử", lessonTitle: "Lịch Sử Địa Phương" });
  // Item F: Indexed + Template (Toán)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Tư", periodNumber: 1, subject: "Toán", lessonTitle: "Bài 1: Phép Cộng" });
  // Item G: Multiple candidates (Tiếng Việt)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Năm", periodNumber: 1, subject: "Tiếng Việt", lessonTitle: "Tập Đọc 1" });
  // Item H: GVBM (Tin học)
  tmpDb.addScheduleItem(sch.id, { dayOfWeek: "Sáu", periodNumber: 1, subject: "Tin học", lessonTitle: "GVBM dạy", teacherType: "specialist" });

  const res = await mockApiCall("GET", `/api/teacher/schedules/${sch.id}/availability`, null, deps);
  assert.equal(res.status, 200);
  assert.equal(res.body.totalItems, 8);
  assert.equal(res.body.specialistCount, 1);
  assert.equal(res.body.readyForGenerationCount, 2); // Chỉ có Toán (F) và Tiếng Việt (G)
  assert.equal(res.body.blockedCount, 5); // A, B, C, D, E

  const items = res.body.items;
  // Item A: Không có SGK
  assert.equal(items[0].textbook.exists, false);
  assert.equal(items[0].textbook.ready, false);
  assert.equal(items[0].textbook.status, "not_found");
  assert.equal(items[0].textbook.reason, "TEXTBOOK_NOT_FOUND");
  assert.equal(items[0].isReadyForGeneration, false);

  // Item B: Pending
  assert.equal(items[1].textbook.exists, true);
  assert.equal(items[1].textbook.ready, false);
  assert.equal(items[1].textbook.status, "pending");
  assert.equal(items[1].textbook.reason, "TEXTBOOK_PENDING");
  assert.equal(items[1].isReadyForGeneration, false);

  // Item C: Uploaded
  assert.equal(items[2].textbook.exists, true);
  assert.equal(items[2].textbook.ready, false);
  assert.equal(items[2].textbook.status, "uploaded");
  assert.equal(items[2].textbook.reason, "TEXTBOOK_NOT_INDEXED");
  assert.equal(items[2].isReadyForGeneration, false);

  // Item D: Indexing
  assert.equal(items[3].textbook.exists, true);
  assert.equal(items[3].textbook.ready, false);
  assert.equal(items[3].textbook.status, "indexing");
  assert.equal(items[3].textbook.reason, "TEXTBOOK_INDEXING");
  assert.equal(items[3].isReadyForGeneration, false);

  // Item E: Error
  assert.equal(items[4].textbook.exists, true);
  assert.equal(items[4].textbook.ready, false);
  assert.equal(items[4].textbook.status, "error");
  assert.equal(items[4].textbook.reason, "TEXTBOOK_INDEX_ERROR");
  assert.equal(items[4].isReadyForGeneration, false);

  // Item F: Indexed + Template
  assert.equal(items[5].textbook.exists, true);
  assert.equal(items[5].textbook.ready, true);
  assert.equal(items[5].textbook.status, "indexed");
  assert.equal(items[5].textbook.reason, null);
  assert.equal(items[5].template.available, true);
  assert.equal(items[5].isReadyForGeneration, true);

  // Item G: Multiple candidates -> ranker chọn indexed dù uploaded được chèn trước
  assert.equal(items[6].textbook.exists, true);
  assert.equal(items[6].textbook.ready, true);
  assert.equal(items[6].textbook.status, "indexed");
  assert.equal(items[6].textbook.title, "Tiếng Việt 3 Bản Đã Index");
  assert.equal(items[6].isReadyForGeneration, true);

  // Item H: GVBM
  assert.equal(items[7].isSpecialist, true);
  assert.equal(items[7].isSkipped, true);
  assert.equal(items[7].isReadyForGeneration, false);

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 21. Phase 2.3: Template Resolution Types
test("Phase 2.3 - Template Resolution Types: exact-grade, range, education-level, all, general, none", () => {
  assert.equal(getTemplateResolutionType(4, { grade_scope: "3" }), "exact-grade");
  assert.equal(getTemplateResolutionType(3, { grade_scope: "1-3" }), "range");
  assert.equal(getTemplateResolutionType(2, { grade_scope: "Tiểu học" }), "education-level");
  assert.equal(getTemplateResolutionType(1, { grade_scope: "all" }), "all");
  assert.equal(getTemplateResolutionType(1, { grade_scope: "" }), "all");
  assert.equal(getTemplateResolutionType(0, { subject: "Mẫu chung" }), "general");
  assert.equal(getTemplateResolutionType(0, null), "none");
});

// 22. Phase 2.3: Atomic Migration Rollback on Foreign Key Violation
test("Phase 2.3 - Atomic Migration Rollback on Foreign Key Violation", () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_fk_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));

  const verBefore = tmpDb.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(verBefore, DB_SCHEMA_VERSION);

  let threw = false;
  try {
    tmpDb.executeAtomicMigration(verBefore + 1, () => {
      // Chèn bản ghi mồ côi vào textbook_pages (tham chiếu tới textbook_id không tồn tại)
      tmpDb.db.prepare(`
        INSERT INTO textbook_pages (id, textbook_id, page_number)
        VALUES ('orphan-page-1', 'non-existent-textbook-id', 1)
      `).run();
    });
  } catch (err) {
    threw = true;
    assert.match(err.message, /Vi phạm foreign key/);
  }
  assert.equal(threw, true, "executeAtomicMigration phải ném lỗi khi có vi phạm FK");

  const verAfter = tmpDb.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(verAfter, verBefore, "user_version phải giữ nguyên sau khi rollback");

  const orphan = tmpDb.db.prepare("SELECT * FROM textbook_pages WHERE id = 'orphan-page-1'").get();
  assert.equal(orphan, undefined, "Bản ghi mồ côi phải bị rollback hoàn toàn");

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 23. Phase 2.3: Cascade Delete generated_lesson_plans khi xóa teaching_schedules
test("Phase 2.3 - Cascade Delete generated_lesson_plans khi xóa teaching_schedules", () => {
  const db = new TeacherDatabase(":memory:");

  const sch = db.createSchedule({ weekNumber: 10 });
  const itemId = db.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 1,
    subject: "Toán",
    lessonTitle: "Bài 10"
  });

  const planId = db.saveGeneratedLessonPlan({
    scheduleItemId: itemId,
    subject: "Toán",
    grade: 3,
    lessonTitle: "Bài 10",
    plan: { title: "Bài 10" }
  });

  assert.ok(db.getSchedule(sch.id));
  assert.equal(db.getScheduleItems(sch.id).length, 1);
  assert.ok(db.getGeneratedLessonPlan(planId));

  db.deleteSchedule(sch.id);

  assert.equal(db.getSchedule(sch.id), null);
  assert.equal(db.getScheduleItems(sch.id).length, 0);
  assert.equal(db.getGeneratedLessonPlan(planId), null);

  db.close();
});

// 24. Phase 2.3: Canonical Subject Matching & Profile Overrides
test("Phase 2.3 - Canonical Subject Matching & Profile Overrides", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_canonical_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  // 1. Kiểm tra saveSubjectTemplate tự động canonicalize subject
  const savedTpl = tmpDb.saveSubjectTemplate({
    subject: "Tiếng Việt(TC)",
    gradeScope: "3",
    name: "Mẫu TV Tăng Cường"
  });
  assert.equal(savedTpl.subject, "Tiếng Việt");
  const retrieved = tmpDb.getSubjectTemplate(savedTpl.id);
  assert.equal(retrieved.subject, "Tiếng Việt");

  // 2. Kiểm tra updateTeachingProfile tự canonicalize keys trong subjectOverrides
  const profRes = await mockApiCall("POST", "/api/teacher/profile", {
    defaultGrade: 3,
    subjectOverrides: {
      "TNXH": "canh-dieu",
      "T.Việt-TC": "chan-troi-sang-tao"
    }
  }, deps);
  assert.equal(profRes.status, 200);
  assert.equal(profRes.body.profile.subjectOverrides["Tự nhiên và Xã hội"], "canh-dieu");
  assert.equal(profRes.body.profile.subjectOverrides["Tiếng Việt"], "chan-troi-sang-tao");

  // 3. Tạo SGK với tên chuẩn và lịch dạy với tên viết tắt/biến thể
  tmpDb.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "Tự nhiên và Xã hội",
    title: "TNXH 3 Cánh Diều",
    indexStatus: "indexed",
    understandingStatus: "completed"
  });
  tmpDb.saveSubjectTemplate({
    subject: "Tự nhiên và Xã hội",
    gradeScope: "3",
    name: "Mẫu TNXH 3"
  });

  const sch = tmpDb.createSchedule({ weekNumber: 5 });
  tmpDb.addScheduleItem(sch.id, {
    dayOfWeek: "Hai",
    periodNumber: 1,
    subject: "TNXH",
    lessonTitle: "Bài 1: Gia đình em"
  });

  const availRes = await mockApiCall("GET", `/api/teacher/schedules/${sch.id}/availability`, null, deps);
  assert.equal(availRes.status, 200);
  const it = availRes.body.items[0];
  assert.equal(it.subject, "Tự nhiên và Xã hội");
  assert.equal(it.rawSubject, "TNXH");
  assert.equal(it.textbook.exists, true);
  assert.equal(it.textbook.ready, true);
  assert.equal(it.textbook.bookSeriesId, "canh-dieu");
  assert.equal(it.template.available, true);
  assert.equal(it.isReadyForGeneration, true);

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 25. Phase 2.3: Strict Integer Validation Across All Endpoints
test("Phase 2.3 - Strict Integer Validation Across All Endpoints", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_intval_test_"));
  const tmpDb = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const tmpStorage = new TeacherStorage(path.join(tmpDir, "storage"));
  const deps = { db: tmpDb, storage: tmpStorage };

  // POST /schedules: weekNumber số thực
  const r1 = await mockApiCall("POST", "/api/teacher/schedules", { weekNumber: 1.5 }, deps);
  assert.equal(r1.status, 400);
  assert.equal(r1.body.code, "INVALID_SCHEDULE_ITEM");

  // POST /schedules/:id/items: period_number số thực
  const sch = tmpDb.createSchedule({ weekNumber: 1 });
  const r2 = await mockApiCall("POST", `/api/teacher/schedules/${sch.id}/items`, {
    period_number: 1.5,
    subject: "Toán",
    lesson_title: "Bài 1"
  }, deps);
  assert.equal(r2.status, 400);
  assert.equal(r2.body.code, "INVALID_SCHEDULE_ITEM");

  // POST /textbooks: grade số thực
  const r3 = await mockApiCall("POST", "/api/teacher/textbooks", {
    grade: 3.5,
    subject: "Toán",
    bookSeriesId: "ket-noi-tri-thuc",
    title: "Toán 3"
  }, deps);
  assert.equal(r3.status, 400);
  assert.equal(r3.body.code, "INVALID_GRADE");

  // POST /textbooks: volume số thực
  const r4 = await mockApiCall("POST", "/api/teacher/textbooks", {
    grade: 3,
    volume: 1.5,
    subject: "Toán",
    bookSeriesId: "ket-noi-tri-thuc",
    title: "Toán 3"
  }, deps);
  assert.equal(r4.status, 400);
  assert.equal(r4.body.code, "INVALID_VOLUME");

  // POST /profile: defaultGrade số thực
  const r5 = await mockApiCall("POST", "/api/teacher/profile", {
    defaultGrade: 3.5
  }, deps);
  assert.equal(r5.status, 400);
  assert.equal(r5.body.code, "INVALID_GRADE");

  tmpDb.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 26. Preflight 0.1: Template Wrong-Grade Fallback Prevention (Cases A, B, C, D)
test("Preflight 0.1 - Template Wrong-Grade Fallback Prevention (Cases A, B, C, D)", () => {
  // Case A: Tiếng Việt grade_scope=1, query grade=3 -> null (khi không có general phù hợp)
  {
    const db = new TeacherDatabase(":memory:");
    db.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "1", name: "Mẫu TV Lớp 1" });
    const res = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
    assert.equal(res, null, "Không được fallback lấy mẫu lớp 1 cho truy vấn lớp 3");
    db.close();
  }

  // Case B: Tiếng Việt grade_scope=1, General grade_scope=all, query grade=3 -> general
  {
    const db = new TeacherDatabase(":memory:");
    db.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "1", name: "Mẫu TV Lớp 1" });
    db.saveSubjectTemplate({ subject: "chung", gradeScope: "all", name: "Mẫu Chung Toàn Cấp" });
    const res = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
    assert.ok(res, "Phải fallback sang mẫu chung phù hợp khối lớp");
    assert.equal(res.name, "Mẫu Chung Toàn Cấp");
    db.close();
  }

  // Case C: Tiếng Việt grade_scope=1, General grade_scope=1, query grade=3 -> null
  {
    const db = new TeacherDatabase(":memory:");
    db.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "1", name: "Mẫu TV Lớp 1" });
    db.saveSubjectTemplate({ subject: "chung", gradeScope: "1", name: "Mẫu Chung Lớp 1" });
    const res = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
    assert.equal(res, null, "Mẫu chung grade_scope=1 không được áp dụng cho lớp 3");
    db.close();
  }

  // Case D: Tiếng Việt grade_scope=3, query grade=3 -> exact template
  {
    const db = new TeacherDatabase(":memory:");
    db.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "1", name: "Mẫu TV Lớp 1" });
    db.saveSubjectTemplate({ subject: "Tiếng Việt", gradeScope: "3", name: "Mẫu TV Chuẩn Lớp 3" });
    db.saveSubjectTemplate({ subject: "chung", gradeScope: "all", name: "Mẫu Chung Toàn Cấp" });
    const res = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
    assert.ok(res);
    assert.equal(res.name, "Mẫu TV Chuẩn Lớp 3");
    db.close();
  }
});
