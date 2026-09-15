"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const os = require("os");
const fs = require("fs");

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
  escapeAttribute
} = require("../../src/teacher/utils");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

// Mock HTTP helper for API router testing
function mockApiCall(method, urlPath, body = null) {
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

    handleTeacherApi(req, res, urlPath, {});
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

  // Không đổi nguyên mẫu nếu không có tiền tố bài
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

  // File name chứa path traversal
  const safeFilename = sanitizeUploadFilename("../../evil.pdf", [".pdf"]);
  assert.equal(safeFilename, "evil.pdf");
  assert.ok(!safeFilename.includes(".."));

  const targetPath = storage.getTextbookPath("canh-dieu", 3, "Toán", "../../hack.pdf");
  assert.ok(targetPath.startsWith(path.resolve(storage.paths.textbooks)));
  assert.ok(!targetPath.includes(".."));

  // Đuôi không hợp lệ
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
test("Phase 2.1 - Database Migration: PRAGMA user_version = 2 và các cột metadata tồn tại", () => {
  const db = new TeacherDatabase(":memory:");
  const ver = db.db.prepare("PRAGMA user_version").get().user_version;
  assert.equal(ver, DB_SCHEMA_VERSION);
  assert.equal(ver, 2);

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

  // 1. Tạo textbook và trang + catalog
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 Tập 1",
    editionYear: 2026
  });

  db.addTextbookPage(tb.id, 1, 1, "Trang 1 bài học", "");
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

  // Xóa textbook -> cascade
  db.deleteTextbook(tb.id);
  assert.equal(db.getTextbook(tb.id), undefined);
  assert.equal(db.getTextbookPages(tb.id).length, 0, "Pages phải tự động xóa qua cascade");
  assert.equal(db.getCatalogLessons(tb.id).length, 0, "Catalog phải tự động xóa qua cascade");

  // 2. Tạo schedule và items
  const sch = db.createSchedule({ weekNumber: 2 });
  const itId = db.addScheduleItem(sch.id, {
    subject: "Tiếng Việt",
    lessonTitle: "Bài 2: Về thăm quê",
    periodNumber: 1
  });
  assert.equal(db.getScheduleItems(sch.id).length, 1);

  // Xóa schedule -> cascade
  db.deleteSchedule(sch.id);
  assert.equal(db.getSchedule(sch.id), null);
  assert.equal(db.getScheduleItems(sch.id).length, 0, "Schedule items phải tự động xóa qua cascade");
});

// 11. updateScheduleItem Full Fields & Validations
test("Phase 2.1 - updateScheduleItem: cập nhật đầy đủ các trường và chặn giá trị không hợp lệ", () => {
  const db = new TeacherDatabase(":memory:");
  const sch = db.createSchedule({ weekNumber: 1 });
  const itemId = db.addScheduleItem(sch.id, {
    subject: "Toán",
    lessonTitle: "Bài 1",
    periodNumber: 1,
    teacherType: "homeroom"
  });

  // Cập nhật hợp lệ
  const updated = db.updateScheduleItem(itemId, {
    subject: "Toán Nâng Cao",
    lesson_title: "Bài 1: Ôn tập các số đến 1000",
    lesson_part: "T2",
    period_number: 3,
    teacher_type: "specialist",
    should_generate: false,
    match_confidence: 0.95,
    parse_confidence: 0.98,
    raw_text: "Tiết 3: Toán: Bài 1 (T2)",
    parse_notes: "Đọc thành công từ bảng",
    status: "completed"
  });

  assert.equal(updated.subject, "Toán Nâng Cao");
  assert.equal(updated.lesson_title, "Bài 1: Ôn tập các số đến 1000");
  assert.equal(updated.lesson_part, "T2");
  assert.equal(updated.period_number, 3);
  assert.equal(updated.teacher_type, "specialist");
  assert.equal(updated.should_generate, 0);
  assert.equal(updated.match_confidence, 0.95);
  assert.equal(updated.parse_confidence, 0.98);
  assert.equal(updated.raw_text, "Tiết 3: Toán: Bài 1 (T2)");
  assert.equal(updated.status, "completed");

  // Validate: period_number <= 0 -> throw
  assert.throws(() => {
    db.updateScheduleItem(itemId, { period_number: 0 });
  }, /Số tiết phải là số nguyên dương/);

  // Validate: confidence > 1 -> throw
  assert.throws(() => {
    db.updateScheduleItem(itemId, { match_confidence: 1.5 });
  }, /match_confidence phải nằm trong khoảng từ 0 đến 1/);

  assert.throws(() => {
    db.updateScheduleItem(itemId, { parse_confidence: -0.1 });
  }, /parse_confidence phải nằm trong khoảng từ 0 đến 1/);

  // Validate: invalid teacher_type -> throw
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

  // Query T2 -> trả về đúng T2
  const resultsT2 = db.findCatalogLessons({
    subject: "Tiếng Việt",
    grade: 3,
    normalizedTitle: "ngày gặp lại",
    periodLabel: "Tiết 2"
  });

  assert.equal(resultsT2.length, 1);
  assert.equal(resultsT2[0].period_label, "T2");
  assert.equal(resultsT2[0].start_page, 10);

  // Query không truyền periodLabel -> trả về cả 2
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

  // Mẫu lớp 1
  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "1",
    name: "Mẫu Tiếng Việt Lớp 1"
  });

  // Mẫu lớp 3
  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "3",
    name: "Mẫu Tiếng Việt Lớp 3"
  });

  // Mẫu chung tiểu học
  db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    gradeScope: "all",
    name: "Mẫu Tiếng Việt Chung"
  });

  // Truy vấn lớp 3 -> phải ra mẫu lớp 3
  const tpl3 = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
  assert.equal(tpl3.name, "Mẫu Tiếng Việt Lớp 3");

  // Truy vấn lớp 1 -> phải ra mẫu lớp 1
  const tpl1 = db.getSubjectTemplateBySubject("Tiếng Việt", 1);
  assert.equal(tpl1.name, "Mẫu Tiếng Việt Lớp 1");

  // Truy vấn lớp 4 -> không có mẫu riêng lớp 4, fallback sang mẫu chung (all)
  const tpl4 = db.getSubjectTemplateBySubject("Tiếng Việt", 4);
  assert.equal(tpl4.name, "Mẫu Tiếng Việt Chung");
});

// 14. API Contract: book-series, profile, textbooks editionYear, schedules
test("Phase 2.1 - API Contracts: validation, persistence editionYear = 2026", async () => {
  // 1. GET /book-series
  const resSeries = await mockApiCall("GET", "/api/teacher/book-series");
  assert.equal(resSeries.status, 200);
  assert.ok(resSeries.body.series.length >= 3);

  // 2. POST /book-series tạo bộ thứ 4
  const testSlug = "cung-kham-pha-" + Date.now();
  const resNewSeries = await mockApiCall("POST", "/api/teacher/book-series", {
    name: "Cùng Khám Phá",
    slug: testSlug,
    publisher: "NXB Hà Nội"
  });
  assert.equal(resNewSeries.status, 201);
  assert.equal(resNewSeries.body.series.slug, testSlug);

  // 3. POST /profile
  const resProfile = await mockApiCall("POST", "/api/teacher/profile", {
    defaultGrade: 4,
    defaultBookSeriesId: testSlug
  });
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
  });
  assert.equal(resTb.status, 201);
  assert.equal(resTb.body.textbook.edition_year, 2026);
  assert.equal(resTb.body.textbook.index_status, "pending");

  // 5. POST /textbooks với invalid PDF buffer
  const resBadPdf = await mockApiCall("POST", "/api/teacher/textbooks", {
    bookSeriesId: "cung-kham-pha",
    grade: 4,
    subject: "Khoa học",
    filename: "test.pdf",
    base64: Buffer.from("NOT_A_REAL_PDF").toString("base64")
  });
  assert.equal(resBadPdf.status, 400);
  assert.ok(resBadPdf.body.error.includes("PDF"));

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
  });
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
  });
  assert.equal(resPatch.status, 200);
  assert.equal(resPatch.body.item.lesson_title, "Bài 5: Phép cộng có nhớ");
  assert.equal(resPatch.body.item.period_number, 2);
  assert.equal(resPatch.body.item.match_confidence, 0.9);
  assert.equal(resPatch.body.item.parse_confidence, 0.95);
});
