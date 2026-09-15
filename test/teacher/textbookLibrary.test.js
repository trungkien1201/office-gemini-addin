"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const os = require("os");
const fs = require("fs");
const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");

test("Phase 1 Data Foundation - BookSeries Seed và CRUD", () => {
  const db = new TeacherDatabase(":memory:");

  // 1. Kiểm tra 3 bộ sách seed sẵn
  const series = db.listBookSeries();
  assert.equal(series.length, 3, "Phải có đúng 3 bộ sách mặc định");
  const slugs = series.map(s => s.slug);
  assert.ok(slugs.includes("ket-noi-tri-thuc"));
  assert.ok(slugs.includes("canh-dieu"));
  assert.ok(slugs.includes("chan-troi-sang-tao"));

  // 2. Tạo thêm bộ sách mới (Database không hard-code chỉ 3 bộ)
  const custom = db.createBookSeries({
    name: "Cùng khám phá",
    slug: "cung-kham-pha",
    publisher: "NXB Giáo dục"
  });
  assert.equal(custom.name, "Cùng khám phá");

  // 3. Truy vấn bộ sách vừa tạo
  const found = db.getBookSeries("cung-kham-pha");
  assert.equal(found.id, custom.id);

  // 4. Cập nhật và xóa
  db.updateBookSeries(custom.id, { publisher: "NXB ĐHQG" });
  assert.equal(db.getBookSeries(custom.id).publisher, "NXB ĐHQG");
  db.deleteBookSeries(custom.id);
  assert.equal(db.getBookSeries(custom.id), undefined);
});

test("Phase 1 Data Foundation - Textbook và TextbookPage FTS5", () => {
  const db = new TeacherDatabase(":memory:");

  // 1. Tạo SGK Tiếng Việt 3 Tập 1 và Toán 3 (không tập)
  const tv3 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 1,
    title: "Tiếng Việt 3 - Tập 1",
    editionYear: 2023,
    pageCount: 140
  });
  assert.equal(tv3.grade, 3);
  assert.equal(tv3.volume, 1);

  const toan3 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    volume: null,
    title: "Toán 3",
    editionYear: 2023,
    pageCount: 120
  });
  assert.equal(toan3.volume, null);

  // 2. Lọc danh sách SGK
  const list = db.listTextbooks({ grade: 3, subject: "Tiếng Việt" });
  assert.equal(list.length, 1);
  assert.equal(list[0].id, tv3.id);

  // 3. Thêm trang và kiểm tra FTS5
  db.addTextbookPage(tv3.id, 8, 8, "Bài 1: Ngày gặp lại. Mùa hè đã qua, năm học mới bắt đầu. Gặp lại bạn bè thật vui.", "");
  db.addTextbookPage(tv3.id, 9, 9, "Câu hỏi đọc hiểu: 1. Các bạn nhỏ cảm thấy thế nào trong ngày đầu gặp lại?", "");

  const pages = db.getTextbookPages(tv3.id, 8, 9);
  assert.equal(pages.length, 2);

  const searchResults = db.searchTextbookPagesFts(tv3.id, "bạn bè");
  assert.ok(searchResults.length >= 1);
  assert.equal(searchResults[0].page_number, 8);
});

test("Phase 1 Data Foundation - LessonCatalog và Tra cứu bài học", () => {
  const db = new TeacherDatabase(":memory:");

  const toan3 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3"
  });

  // Thêm bài học vào mục lục
  db.addCatalogLesson({
    textbookId: toan3.id,
    lessonNumber: 1,
    title: "Ôn tập các số đến 1000",
    normalizedTitle: "on tap cac so den 1000",
    periodLabel: "T1",
    startPage: 6,
    endPage: 8,
    keywords: "số, 1000, tia số"
  });

  const lessons = db.getCatalogLessons(toan3.id);
  assert.equal(lessons.length, 1);
  assert.equal(lessons[0].start_page, 6);
  assert.equal(lessons[0].end_page, 8);

  // Tra cứu theo môn/bài/lớp
  const found = db.findCatalogLessons({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    normalizedTitle: "on tap"
  });
  assert.equal(found.length, 1);
  assert.equal(found[0].period_label, "T1");
});

test("Phase 1 Data Foundation - TeachingProfile (Hồ sơ mặc định)", () => {
  const db = new TeacherDatabase(":memory:");

  // Mặc định ban đầu
  const initial = db.getTeachingProfile();
  assert.equal(initial.defaultGrade, 3);
  assert.equal(initial.defaultBookSeriesId, "ket-noi-tri-thuc");

  // Cập nhật cấu hình môn đặc thù
  db.updateTeachingProfile({
    defaultGrade: 4,
    defaultBookSeriesId: "canh-dieu",
    subjectOverrides: {
      "TiengViet": "canh-dieu",
      "Toan": "ket-noi-tri-thuc"
    }
  });

  const updated = db.getTeachingProfile();
  assert.equal(updated.defaultGrade, 4);
  assert.equal(updated.defaultBookSeriesId, "canh-dieu");
  assert.equal(updated.subjectOverrides["Toan"], "ket-noi-tri-thuc");
});

test("Phase 1 Data Foundation - SubjectTemplate và ReferenceLessonPlan", () => {
  const db = new TeacherDatabase(":memory:");

  // Mẫu Word theo môn
  const tpl = db.saveSubjectTemplate({
    subject: "Tiếng Việt",
    name: "Mẫu giáo án Tiếng Việt 2 cột",
    docxPath: "output/templates/Mau_TV.docx",
    analyzed: {
      hasTwoColumnActivityTable: true,
      teacherColumn: 0,
      studentColumn: 1
    }
  });
  assert.equal(tpl.subject, "Tiếng Việt");
  assert.equal(tpl.analyzed.hasTwoColumnActivityTable, true);

  const foundTpl = db.getSubjectTemplateBySubject("Tiếng Việt");
  assert.equal(foundTpl.id, tpl.id);

  // Giáo án tham chiếu
  const refPlanId = db.saveReferenceLessonPlan({
    subject: "Tiếng Việt",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    docxPath: "output/references/Ref_TV3.docx",
    parsedContent: { title: "Ngày gặp lại", activitiesCount: 4 },
    teachingStyleProfile: { detailedQuestions: true, groupDiscussion: true }
  });
  assert.ok(refPlanId);

  const refs = db.getReferenceLessonPlans("Tiếng Việt", 3);
  assert.equal(refs.length, 1);
  assert.equal(refs[0].teachingStyleProfile.groupDiscussion, true);
});

test("Phase 1 Data Foundation - TeachingSchedule và Items (Quy tắc GVBM)", () => {
  const db = new TeacherDatabase(":memory:");

  // 1. Tạo lịch dạy tuần 1
  const schedule = db.createSchedule({
    weekNumber: 1,
    startDate: "2026-09-07",
    endDate: "2026-09-11",
    rawFilename: "KHBD TUẦN 1.docx"
  });
  assert.equal(schedule.week_number, 1);

  // 2. Thêm tiết Tiếng Việt (chủ nhiệm dạy -> shouldGenerate = 1)
  const item1 = db.addScheduleItem(schedule.id, {
    date: "2026-09-07",
    dayOfWeek: "Hai",
    periodNumber: 2,
    subject: "Tiếng Việt",
    lessonTitle: "Bài 1: Ngày gặp lại (T1)",
    lessonPart: "T1",
    teacherType: "homeroom",
    shouldGenerate: true
  });

  // 3. Thêm tiết Tiếng Anh (GVBM dạy -> shouldGenerate = 0)
  const item2 = db.addScheduleItem(schedule.id, {
    date: "2026-09-08",
    dayOfWeek: "Ba",
    periodNumber: 1,
    subject: "Tiếng Anh",
    lessonTitle: "GVBM dạy",
    teacherType: "specialist",
    shouldGenerate: false
  });

  // Kiểm tra danh sách items
  const fullSchedule = db.getSchedule(schedule.id);
  assert.equal(fullSchedule.items.length, 2);
  assert.equal(fullSchedule.items[0].should_generate, 1);
  assert.equal(fullSchedule.items[1].should_generate, 0);
  assert.equal(fullSchedule.items[1].teacher_type, "specialist");

  // 4. Lưu GeneratedLessonPlan
  const planId = db.saveGeneratedLessonPlan({
    scheduleItemId: item1,
    subject: "Tiếng Việt",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    lessonTitle: "Bài 1: Ngày gặp lại (T1)",
    lessonPart: "T1",
    plan: { topic: "Ngày gặp lại", activities: [] },
    qaStatus: "pass"
  });
  assert.ok(planId);

  const plan = db.getGeneratedLessonPlan(planId);
  assert.equal(plan.subject, "Tiếng Việt");
  assert.equal(plan.qa_status, "pass");
});

test("Phase 1 Data Foundation - Storage directories cho SGK và Schedule", () => {
  const tmpRoot = path.join(os.tmpdir(), "test_phase1_storage_" + Date.now());
  const storage = new TeacherStorage(tmpRoot);

  const tbPath = storage.getTextbookPath("ket-noi-tri-thuc", 3, "Toán", "Toan3.pdf");
  assert.ok(tbPath.includes("ket-noi-tri-thuc"));
  assert.ok(tbPath.includes("grade-3"));
  assert.ok(fs.existsSync(path.dirname(tbPath)));

  const schPath = storage.getSchedulePath("Tuan_1.docx");
  assert.ok(schPath.includes("schedules"));
  assert.ok(fs.existsSync(path.dirname(schPath)));

  fs.rmSync(tmpRoot, { recursive: true, force: true });
});
