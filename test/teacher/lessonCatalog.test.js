"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const os = require("os");
const fs = require("fs");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const {
  parseLessonHeading,
  romanToInt,
  isFalsePositiveHeading,
  detectTableOfContents,
  detectLessonCandidates,
  validateLessonCatalog,
  buildLessonCatalog,
  scoreLessonMatch,
  tokenJaccardSimilarity,
  resolveLesson,
  resolveScheduleLessons,
  isSpecialistSubject
} = require("../../src/teacher/lesson-catalog");

// Helpers for API testing
function mockRequest(method, body = null, url = "/") {
  return {
    method,
    body,
    url,
    headers: { host: "localhost" }
  };
}

function mockResponse() {
  return {
    statusCode: 200,
    headers: {},
    body: null,
    writeHead(status, headers = {}) {
      this.statusCode = status;
      this.headers = headers;
    },
    end(data) {
      this.body = data;
    },
    json() {
      return JSON.parse(this.body);
    }
  };
}

// 1. HEADING PARSER & FALSE-POSITIVES
test("Phase 4 - Heading Parser: bóc tách số bài, tiêu đề và loại bỏ narrative false positives", () => {
  // Chuẩn: Bài X: Tiêu đề
  const h1 = parseLessonHeading("BÀI 1: NGÀY GẶP LẠI");
  assert.ok(h1);
  assert.strictEqual(h1.lessonNumber, 1);
  assert.strictEqual(h1.title, "NGÀY GẶP LẠI");
  assert.strictEqual(h1.headingType, "lesson");

  // Số La Mã
  const hRoman = parseLessonHeading("Bài IV. Ôn tập giữa học kì I");
  assert.ok(hRoman);
  assert.strictEqual(hRoman.lessonNumber, 4);
  assert.strictEqual(hRoman.title, "Ôn tập giữa học kì I");

  // Heading nhiều dòng (BÀI 5 trên dòng 1, tiêu đề dòng 2)
  const hMulti = parseLessonHeading("Bài 5", "Gió heo may");
  assert.ok(hMulti);
  assert.strictEqual(hMulti.lessonNumber, 5);
  assert.strictEqual(hMulti.title, "Gió heo may");

  // Chủ đề
  const hUnit = parseLessonHeading("CHỦ ĐỀ 2: MÁY TÍNH VÀ EM");
  assert.ok(hUnit);
  assert.strictEqual(hUnit.headingType, "unit");
  assert.strictEqual(hUnit.lessonNumber, 2);

  // False positives trong thân bài narrative
  assert.strictEqual(parseLessonHeading("Ở Bài 1 chúng ta đã làm quen với bảng cộng."), null);
  assert.strictEqual(parseLessonHeading("Như đã học ở Bài 2, các em hãy làm bài tập sau."), null);
  assert.strictEqual(parseLessonHeading("Xem Bài 3 trang 15 để biết thêm chi tiết."), null);
  assert.strictEqual(parseLessonHeading("Trong Bài 4, tác giả đã miêu tả cảnh đẹp."), null);
  assert.strictEqual(parseLessonHeading("Bài 1, sau khi đọc xong đoạn trích, em thấy thế nào?"), null);

  // Sub-sections không phải bài học mới
  assert.strictEqual(parseLessonHeading("Đọc: Cậu bé thông minh"), null);
  assert.strictEqual(parseLessonHeading("Viết: Ôn chữ hoa A, Ă, Â"), null);
  assert.strictEqual(parseLessonHeading("Luyện từ và câu: Từ ngữ chỉ sự vật"), null);
  assert.strictEqual(parseLessonHeading("Góc sáng tạo: Em làm bưu thiếp"), null);

  // Header/footer book noise
  assert.strictEqual(parseLessonHeading("KẾT NỐI TRI THỨC VỚI CUỘC SỐNG"), null);
  assert.strictEqual(parseLessonHeading("NHÀ XUẤT BẢN GIÁO DỤC VIỆT NAM"), null);
});

// 2. TOC CORROBORATION & BOUNDARY DEDUCTION
test("Phase 4 - Candidate Detector: corroboration Mục lục, deduplication và tính boundaries", () => {
  const syntheticPages = [
    {
      page_number: 1,
      text_content: "MỤC LỤC\nBài 1: Ngày gặp lại ......... 3\nBài 2: Hoa cỏ sân trường ...... 6"
    },
    {
      page_number: 2,
      text_content: "LỜI NÓI ĐẦU\nChào mừng các em học sinh lớp 3 đến với sách giáo khoa..."
    },
    {
      page_number: 3,
      text_content: "CHỦ ĐỀ 1: NHỮNG BÚP MĂNG NON\nBÀI 1: NGÀY GẶP LẠI\nSau kì nghỉ hè đầy ắp niềm vui..."
    },
    {
      page_number: 4,
      text_content: "Đọc: Ngày gặp lại (tiếp theo)\nNội dung đoạn 2..."
    },
    {
      page_number: 5,
      text_content: "Luyện từ và câu: Từ chỉ sự vật\nBài tập 1. Tìm các từ..."
    },
    {
      page_number: 6,
      text_content: "BÀI 2: HOA CỎ SÂN TRƯỜNG\nSân trường em có rất nhiều loài hoa..."
    },
    {
      page_number: 7,
      text_content: "Viết: Nghe viết bài Hoa cỏ sân trường..."
    },
    {
      page_number: 8,
      text_content: "Vận dụng: Vẽ một bức tranh về sân trường em..."
    }
  ];

  const candidates = detectLessonCandidates(syntheticPages, 8);

  // Phải phát hiện đúng 2 bài học
  assert.strictEqual(candidates.length, 2);

  const b1 = candidates[0];
  assert.strictEqual(b1.lessonNumber, 1);
  assert.strictEqual(b1.title, "NGÀY GẶP LẠI");
  assert.strictEqual(b1.unitTitle, "NHỮNG BÚP MĂNG NON");
  assert.strictEqual(b1.startPage, 3);
  assert.strictEqual(b1.endPage, 5); // Kết thúc ngay trước bài 2 (trang 6 - 1 = 5)
  assert.strictEqual(b1.corroboratedByToc, true);
  assert.ok(b1.confidence >= 0.90);

  const b2 = candidates[1];
  assert.strictEqual(b2.lessonNumber, 2);
  assert.strictEqual(b2.title, "HOA CỎ SÂN TRƯỜNG");
  assert.strictEqual(b2.startPage, 6);
  assert.strictEqual(b2.endPage, 8); // Bài cuối cùng kết thúc ở tổng số trang (8)
  assert.strictEqual(b2.corroboratedByToc, true);
  assert.ok(b2.confidence >= 0.90);
});

// 3. CATALOG INTEGRITY QA
test("Phase 4 - Catalog QA: kiểm tra toàn vẹn start_page, end_page và pageCount", () => {
  // Hợp lệ
  const validQa = validateLessonCatalog([
    { title: "Bài 1", startPage: 1, endPage: 5 },
    { title: "Bài 2", startPage: 6, endPage: 10 }
  ], 10);
  assert.strictEqual(validQa.isValid, true);
  assert.strictEqual(validQa.fatalErrors.length, 0);

  // Lỗi: endPage < startPage
  const invalidQa1 = validateLessonCatalog([
    { title: "Bài 1", startPage: 5, endPage: 3 }
  ], 10);
  assert.strictEqual(invalidQa1.isValid, false);
  assert.strictEqual(invalidQa1.fatalErrors[0].code, "INVALID_PAGE_RANGE");

  // Lỗi: endPage > pageCount
  const invalidQa2 = validateLessonCatalog([
    { title: "Bài 1", startPage: 1, endPage: 15 }
  ], 10);
  assert.strictEqual(invalidQa2.isValid, false);
  assert.strictEqual(invalidQa2.fatalErrors[0].code, "PAGE_OUT_OF_BOUNDS");

  // Lỗi: rỗng
  const invalidQa3 = validateLessonCatalog([], 10);
  assert.strictEqual(invalidQa3.isValid, false);
  assert.strictEqual(invalidQa3.fatalErrors[0].code, "NO_LESSONS_DETECTED");
});

// 4. BUILDER & CONFIRMED PRESERVATION
test("Phase 4 - Catalog Builder: bảo tồn confirmed lessons khi rebuild và quản lý draft", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 1,
    title: "Tiếng Việt 3 - Tập 1",
    pageCount: 10,
    indexStatus: "indexed"
  });
  const textbookId = tb.id;

  // Tạo các trang
  db.addTextbookPage({ textbookId, pageNumber: 1, textContent: "MỤC LỤC\nBài 1: Ngày gặp lại ....... 3\nBài 2: Đi học ........ 6" });
  db.addTextbookPage({ textbookId, pageNumber: 2, textContent: "Giới thiệu" });
  db.addTextbookPage({ textbookId, pageNumber: 3, textContent: "BÀI 1: NGÀY GẶP LẠI" });
  db.addTextbookPage({ textbookId, pageNumber: 4, textContent: "Nội dung bài 1" });
  db.addTextbookPage({ textbookId, pageNumber: 5, textContent: "Luyện tập bài 1" });
  db.addTextbookPage({ textbookId, pageNumber: 6, textContent: "BÀI 2: ĐI HỌC" });
  db.addTextbookPage({ textbookId, pageNumber: 7, textContent: "Nội dung bài 2" });
  db.addTextbookPage({ textbookId, pageNumber: 8, textContent: "Luyện tập bài 2" });
  db.addTextbookPage({ textbookId, pageNumber: 9, textContent: "BÀI 3: MÙA THU" });
  db.addTextbookPage({ textbookId, pageNumber: 10, textContent: "Tổng kết" });

  // Lần 1: Build tự động
  const res1 = buildLessonCatalog(db, textbookId);
  assert.strictEqual(res1.success, true);
  assert.strictEqual(res1.totalLessons, 3);

  const lessons1 = db.getCatalogLessons(textbookId);
  assert.strictEqual(lessons1.length, 3);
  assert.ok(lessons1.every(l => l.status === "draft"));

  // Giáo viên sửa và xác nhận Bài 1 (status = 'confirmed', đổi trang sang 3-4)
  const b1 = lessons1[0];
  db.updateCatalogLesson(b1.id, {
    title: "Bài 1: Ngày gặp lại (Đã duyệt)",
    start_page: 3,
    end_page: 4,
    status: "confirmed"
  });

  // Lần 2: Rebuild catalog
  const res2 = buildLessonCatalog(db, textbookId);
  assert.strictEqual(res2.success, true);

  const lessons2 = db.getCatalogLessons(textbookId);
  const confirmedB1 = lessons2.find(l => l.id === b1.id);
  assert.ok(confirmedB1, "Confirmed lesson phải được bảo tồn");
  assert.strictEqual(confirmedB1.status, "confirmed");
  assert.strictEqual(confirmedB1.title, "Bài 1: Ngày gặp lại (Đã duyệt)");
  assert.strictEqual(confirmedB1.end_page, 4);

  // Các bài draft khác vẫn được cập nhật bình thường
  const draftLessons = lessons2.filter(l => l.status === "draft");
  assert.ok(draftLessons.length > 0);
});

// 5. MATCH SCORER & AMBIGUITY MARGIN
test("Phase 4 - Match Scorer: tính điểm tương đồng, xử lý tiết T1/T2 độc lập và khoảng an toàn mơ hồ", () => {
  const catalogLesson = {
    id: "cat-1",
    lesson_number: 1,
    title: "Ngày gặp lại",
    normalized_title: "ngay gap lai",
    period_label: null, // SGK không chia tiết T1/T2
    status: "confirmed"
  };

  // Ca 1: Tiết dạy có T2 -> vẫn khớp chính xác bài vì catalog period_label là null
  const matchT2 = scoreLessonMatch({
    lessonName: "Bài 1: Ngày gặp lại (T2)",
    lessonNumber: 1
  }, catalogLesson);
  assert.ok(matchT2.score >= 0.90, "Khớp bài >= 0.90 dù schedule có T2");

  // Ca 2: Sai lệch số bài học -> bị phạt điểm nặng
  const mismatchNum = scoreLessonMatch({
    lessonName: "Bài 2: Ngày gặp lại",
    lessonNumber: 2
  }, catalogLesson);
  assert.ok(mismatchNum.score <= 0.20, "Khác số bài học phải bị phạt điểm");

  // Ca 3: Hai bài quá gần điểm nhau (< 0.05) -> kiểm tra phát hiện mơ hồ
  const candA = { lesson_number: 10, title: "Luyện tập chung trang 40", normalized_title: "luyen tap chung trang 40", period_label: null, status: "draft" };
  const candB = { lesson_number: 11, title: "Luyện tập chung trang 42", normalized_title: "luyen tap chung trang 42", period_label: null, status: "draft" };

  const sA = scoreLessonMatch({ lessonName: "Luyện tập chung" }, candA).score;
  const sB = scoreLessonMatch({ lessonName: "Luyện tập chung" }, candB).score;
  assert.ok(Math.abs(sA - sB) < 0.05, "Hai bài cùng tên có độ chênh điểm < 0.05");
});

// 6. LESSON RESOLVER - STRICT SERIES, GRADE & CANONICAL SUBJECT
test("Phase 4 - Lesson Resolver: cô lập bộ sách, khối lớp và chuẩn hóa môn", () => {
  const db = new TeacherDatabase(":memory:");

  // SGK 1: Toán 3 Kết nối tri thức
  const tbKntt = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    volume: 1,
    title: "Toán 3 - Tập 1 (KNTT)",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbKntt, lessonNumber: 1, title: "Ôn tập các số đến 1000", startPage: 5, endPage: 8, status: "confirmed" });

  // SGK 2: Toán 3 Cánh Diều
  const tbCd = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "Toán",
    volume: 1,
    title: "Toán 3 - Tập 1 (Cánh Diều)",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbCd, lessonNumber: 1, title: "Ôn tập các số đến 1000 (CD)", startPage: 4, endPage: 7, status: "confirmed" });

  // Hồ sơ giáo viên chọn Kết nối tri thức
  const resKntt = resolveLesson(db, {
    subject: "Toán (TC-AI)", // Chuẩn hóa thành 'Toán'
    grade: 3,
    lesson_name: "Bài 1: Ôn tập các số đến 1000",
    lesson_number: 1
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resKntt.matched, true);
  assert.strictEqual(resKntt.requiresConfirmation, false);
  assert.strictEqual(resKntt.textbook.id, tbKntt.id, "Phải khớp đúng SGK Kết nối tri thức, không được xuyên sang Cánh Diều");
  assert.strictEqual(resKntt.pages.start, 5);
  assert.strictEqual(resKntt.pages.end, 8);
  assert.strictEqual(resKntt.pages.type, "pdf");

  // Ca sai khác khối lớp: Lớp 4 tìm Toán 3 -> không tìm thấy SGK
  const resWrongGrade = resolveLesson(db, {
    subject: "Toán",
    grade: 4,
    lesson_name: "Bài 1: Ôn tập các số đến 1000"
  }, { seriesId: "ket-noi-tri-thuc", grade: 4 });

  assert.strictEqual(resWrongGrade.matched, false);
  assert.strictEqual(resWrongGrade.reason, "NO_INDEXED_TEXTBOOK");
});

// 7. SPECIALIST SUBJECT SKIP
test("Phase 4 - Lesson Resolver: tự động bỏ qua môn GVBM (Tiếng Anh, Âm nhạc, Mĩ thuật...)", () => {
  const db = new TeacherDatabase(":memory:");

  const resEng = resolveLesson(db, {
    subject: "Tiếng Anh",
    grade: 3,
    teacher_type: "specialist",
    lesson_name: "Unit 1: Hello"
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resEng.matched, false);
  assert.strictEqual(resEng.isSkipped, true);
  assert.strictEqual(resEng.reason, "SCHEDULE_ITEM_SKIPPED");
  assert.strictEqual(resEng.requiresConfirmation, false);
});

// 8. MULTI-VOLUME PREFERENCE
test("Phase 4 - Lesson Resolver: ưu tiên Tập 1 hay Tập 2 theo tuần dạy học", () => {
  const db = new TeacherDatabase(":memory:");

  const tbVol1 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 1,
    title: "Tiếng Việt 3 - Tập 1",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbVol1, lessonNumber: 1, title: "Ngày gặp lại", startPage: 6, endPage: 8 });

  const tbVol2 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 2,
    title: "Tiếng Việt 3 - Tập 2",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbVol2, lessonNumber: 1, title: "Ngày gặp lại phần 2", startPage: 5, endPage: 7 });

  // Tuần 3 (<= 18) -> ưu tiên Tập 1
  const resWeek3 = resolveLesson(db, {
    subject: "Tiếng Việt",
    grade: 3,
    lesson_name: "Bài 1: Ngày gặp lại",
    week_number: 3
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resWeek3.matched, true);
  assert.strictEqual(resWeek3.textbook.id, tbVol1.id);

  // Tuần 22 (> 18) -> ưu tiên Tập 2
  const resWeek22 = resolveLesson(db, {
    subject: "Tiếng Việt",
    grade: 3,
    lesson_name: "Bài 1: Ngày gặp lại phần 2",
    week_number: 22
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resWeek22.matched, true);
  assert.strictEqual(resWeek22.textbook.id, tbVol2.id);
});

// 9. STALE CATALOG DETECTION ON SGK RE-INDEX
test("Phase 4 - Stale Catalog: phát hiện catalog cũ khi SGK tăng index_revision", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed",
    indexRevision: 1
  });
  const tbId = tb.id;

  // Thêm catalog ở revision 1
  db.addCatalogLesson({
    textbookId: tbId,
    textbookIndexRevision: 1,
    lessonNumber: 1,
    title: "Bài 1: Ôn tập",
    startPage: 5,
    endPage: 8
  });

  // Re-index SGK làm tăng revision lên 2
  db.updateTextbook(tbId, { index_revision: 2 });

  const resStale = resolveLesson(db, {
    subject: "Toán",
    grade: 3,
    lesson_name: "Bài 1: Ôn tập"
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resStale.matched, false);
  assert.strictEqual(resStale.reason, "CATALOG_STALE");
  assert.strictEqual(resStale.requiresConfirmation, true);
});

// 10. BULK SCHEDULE RESOLUTION & FULL API CONTRACTS
test("Phase 4 - Bulk Resolution & API Contracts: đầy đủ các endpoint catalog và resolver", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "storage_catalog_test_" + Date.now()));

  // 1. Tạo SGK indexed
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 Kết nối",
    pageCount: 20,
    indexStatus: "indexed",
    indexRevision: 1
  });
  const tbId = tb.id;

  // Thêm các trang cho SGK
  db.addTextbookPage({ textbookId: tbId, pageNumber: 1, textContent: "MỤC LỤC\nBài 1: Ôn tập ........ 3\nBài 2: Phép cộng ..... 7" });
  db.addTextbookPage({ textbookId: tbId, pageNumber: 2, textContent: "Lời giới thiệu" });
  db.addTextbookPage({ textbookId: tbId, pageNumber: 3, textContent: "BÀI 1: ÔN TẬP CÁC SỐ" });
  db.addTextbookPage({ textbookId: tbId, pageNumber: 4, textContent: "Nội dung bài 1" });
  db.addTextbookPage({ textbookId: tbId, pageNumber: 7, textContent: "BÀI 2: PHÉP CỘNG CÓ NHỚ" });
  db.addTextbookPage({ textbookId: tbId, pageNumber: 8, textContent: "Nội dung bài 2" });

  // 2. API: POST /api/teacher/textbooks/:id/catalog/build
  const reqBuild = mockRequest("POST", {}, `/api/teacher/textbooks/${tbId}/catalog/build`);
  const resBuild = mockResponse();
  await handleTeacherApi(reqBuild, resBuild, `/api/teacher/textbooks/${tbId}/catalog/build`, {}, { db, storage });
  assert.strictEqual(resBuild.statusCode, 200);
  const buildData = resBuild.json();
  assert.strictEqual(buildData.success, true);
  assert.strictEqual(buildData.totalLessons, 2);

  // 3. API: GET /api/teacher/textbooks/:id/catalog
  const reqGetCat = mockRequest("GET", null, `/api/teacher/textbooks/${tbId}/catalog`);
  const resGetCat = mockResponse();
  await handleTeacherApi(reqGetCat, resGetCat, `/api/teacher/textbooks/${tbId}/catalog`, {}, { db, storage });
  assert.strictEqual(resGetCat.statusCode, 200);
  const catData = resGetCat.json();
  assert.strictEqual(catData.total, 2);

  // 4. API: POST /api/teacher/textbooks/:id/catalog (thêm thủ công)
  const reqAdd = mockRequest("POST", {
    title: "Bài 3: Phép trừ",
    lessonNumber: 3,
    startPage: 11,
    endPage: 15,
    unitTitle: "Chủ đề 1"
  }, `/api/teacher/textbooks/${tbId}/catalog`);
  const resAdd = mockResponse();
  await handleTeacherApi(reqAdd, resAdd, `/api/teacher/textbooks/${tbId}/catalog`, {}, { db, storage });
  assert.strictEqual(resAdd.statusCode, 201);
  const newLessonId = resAdd.json().lesson.id;

  // 5. API: PATCH /api/teacher/catalog/:lessonId (xác nhận)
  const reqPatch = mockRequest("PATCH", { status: "confirmed", title: "Bài 3: Phép trừ có nhớ" }, `/api/teacher/catalog/${newLessonId}`);
  const resPatch = mockResponse();
  await handleTeacherApi(reqPatch, resPatch, `/api/teacher/catalog/${newLessonId}`, {}, { db, storage });
  assert.strictEqual(resPatch.statusCode, 200);
  assert.strictEqual(resPatch.json().lesson.status, "confirmed");

  // 6. Tạo Schedule tuần gồm 4 mục: 1 exact, 1 ambiguous/fuzzy, 1 specialist, 1 unmatched
  const sch = db.createSchedule({ weekNumber: 1, startDate: "2026-09-07", endDate: "2026-09-11" });
  const it1 = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 1, lesson_title: "Bài 1: Ôn tập các số (T1)", teacher_type: "homeroom" });
  const it2 = db.addScheduleItem(sch.id, { subject: "Tiếng Anh", period_number: 2, lesson_title: "Unit 1: Hello", teacher_type: "specialist" });
  const it3 = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 3, lesson_title: "Bài toán thực tế kỳ lạ", teacher_type: "homeroom" });

  // 7. API: POST /api/teacher/schedules/:id/resolve-lessons (bulk resolve)
  const reqResolve = mockRequest("POST", { seriesId: "ket-noi-tri-thuc" }, `/api/teacher/schedules/${sch.id}/resolve-lessons`);
  const resResolve = mockResponse();
  await handleTeacherApi(reqResolve, resResolve, `/api/teacher/schedules/${sch.id}/resolve-lessons`, {}, { db, storage });
  assert.strictEqual(resResolve.statusCode, 200);
  const bulkRes = resResolve.json();
  assert.strictEqual(bulkRes.success, true);
  assert.strictEqual(bulkRes.summary.total, 3);
  assert.strictEqual(bulkRes.summary.eligible, 2);
  assert.strictEqual(bulkRes.summary.matchedCount, 1);
  assert.strictEqual(bulkRes.summary.specialistSkippedCount, 1);
  assert.strictEqual(bulkRes.summary.unmatchedCount, 1);
  assert.ok(bulkRes.summary.reasonCounts);
  assert.strictEqual(bulkRes.summary.reasonCounts.SCHEDULE_ITEM_SKIPPED, 1);
  assert.strictEqual(bulkRes.summary.reasonCounts.BELOW_REVIEW_THRESHOLD, 1);

  // 8. API: POST /api/teacher/schedule-items/:id/lesson-match (khớp thủ công)
  const reqManualMatch = mockRequest("POST", { lessonId: newLessonId }, `/api/teacher/schedule-items/${it3}/lesson-match`);
  const resManualMatch = mockResponse();
  await handleTeacherApi(reqManualMatch, resManualMatch, `/api/teacher/schedule-items/${it3}/lesson-match`, {}, { db, storage });
  assert.strictEqual(resManualMatch.statusCode, 200);
  assert.strictEqual(resManualMatch.json().item.matched_lesson_id, newLessonId);
  assert.strictEqual(resManualMatch.json().item.match_method, "manual_confirmed");

  // 9. API: DELETE /api/teacher/catalog/:lessonId
  const reqDel = mockRequest("DELETE", null, `/api/teacher/catalog/${newLessonId}`);
  const resDel = mockResponse();
  await handleTeacherApi(reqDel, resDel, `/api/teacher/catalog/${newLessonId}`, {}, { db, storage });
  assert.strictEqual(resDel.statusCode, 200);
});
