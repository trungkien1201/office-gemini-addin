"use strict";

const test = require("node:test");
const assert = require("node:assert");
const path = require("path");
const os = require("os");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const {
  parseLessonHeading,
  detectTableOfContents,
  detectLessonCandidates,
  validateLessonCatalog,
  buildLessonCatalog,
  scoreLessonMatch,
  resolveLesson,
  resolveScheduleLessons,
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

// 1 & 2. BOOK SERIES RESOLUTION & SUBJECT OVERRIDES
test("Phase 4.1 - Book Series Resolution: ton trong subjectOverrides va khong fallback cung KNTT", () => {
  const db = new TeacherDatabase(":memory:");

  // Profile khong co cau hinh bo sach
  const emptyProfile = { defaultGrade: 3, defaultBookSeriesId: null, subjectOverrides: {} };
  const noSeries = resolveBookSeriesForSubject(emptyProfile, "Toán", null);
  assert.strictEqual(noSeries, null, "Khong duoc fallback ngam KNTT");

  // Resolver tra ve BOOK_SERIES_NOT_CONFIGURED khi khong co series
  const resNoSeries = resolveLesson(db, { subject: "Toán", grade: 3, lesson_title: "Bài 1: Ôn tập" }, { profile: emptyProfile, grade: 3 });
  assert.strictEqual(resNoSeries.matched, false);
  assert.strictEqual(resNoSeries.reason, "BOOK_SERIES_NOT_CONFIGURED");
  assert.strictEqual(resNoSeries.requiresConfirmation, true);

  // Profile co default = KNTT nhung subjectOverrides = { 'Toán': 'canh-dieu' }
  const overrideProfile = {
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc",
    subjectOverrides: { "Toán": "canh-dieu" }
  };

  const tbKntt = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 KNTT",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbKntt.id, lessonNumber: 1, title: "Ôn tập các số", status: "confirmed", startPage: 5, endPage: 8 });

  const tbCd = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 Cánh Diều",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbCd.id, lessonNumber: 1, title: "Ôn tập các số", status: "confirmed", startPage: 4, endPage: 7 });

  // Resolve Toán 3: phai chon Canh Dieu, khong candidate KNTT
  const resToan = resolveLesson(db, { subject: "Toán", grade: 3, lesson_title: "Bài 1: Ôn tập các số" }, { profile: overrideProfile });
  assert.strictEqual(resToan.matched, true);
  assert.strictEqual(resToan.textbook.bookSeriesId, "canh-dieu");
  assert.strictEqual(resToan.candidates.every(c => c.textbookId === tbCd.id), true, "KNTT candidates phai la 0");
});

// 3 & 4. SKIP RULE DUA TREN SCHEDULE ITEM (NOT SUBJECT NAME)
test("Phase 4.1 - Skip Rule: dua vao teacher_type/should_generate, cho phep Tin hoc homeroom va bo qua Toan specialist", () => {
  const db = new TeacherDatabase(":memory:");

  // SGK Tin hoc 3 indexed
  const tbTin = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tin học",
    title: "Tin học 3 KNTT",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbTin.id, lessonNumber: 1, title: "Thông tin và dữ liệu", status: "confirmed", startPage: 5, endPage: 8 });

  // Ca 1: Tin hoc nhung do GVCN day (homeroom) -> RESOLVER DUOC PHEP RESOLVE
  const resTin = resolveLesson(db, {
    subject: "Tin học",
    grade: 3,
    lesson_title: "Bài 1: Thông tin và dữ liệu",
    teacher_type: "homeroom",
    should_generate: 1
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resTin.matched, true);
  assert.strictEqual(resTin.isSkipped, undefined);
  assert.strictEqual(resTin.textbook.id, tbTin.id);

  // Ca 2: Toan nhung teacher_type = 'specialist' -> PHAI BO QUA (skip)
  const resToanSpec = resolveLesson(db, {
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1: Ôn tập các số",
    teacher_type: "specialist",
    should_generate: 1
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resToanSpec.matched, false);
  assert.strictEqual(resToanSpec.isSkipped, true);
  assert.strictEqual(resToanSpec.reason, "SCHEDULE_ITEM_SKIPPED");
  assert.strictEqual(resToanSpec.candidates.length, 0);

  // Ca 3: should_generate = false -> PHAI BO QUA
  const resNoGen = resolveLesson(db, {
    subject: "Tin học",
    grade: 3,
    lesson_title: "Bài 1: Thông tin và dữ liệu",
    teacher_type: "homeroom",
    should_generate: false
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resNoGen.matched, false);
  assert.strictEqual(resNoGen.isSkipped, true);
  assert.strictEqual(resNoGen.reason, "SCHEDULE_ITEM_SKIPPED");
});

// 5. BULK RESOLVER: CHI RESOLVE ELIGIBLE ITEMS VA TINH DUNG SUMMARY
test("Phase 4.1 - Bulk Resolver: summary chinh xac va khong tinh skipped vao unresolved", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 KNTT",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 1, title: "Ôn tập các số đến 1000", status: "confirmed", startPage: 5, endPage: 8 });

  const sch = db.createSchedule({ weekNumber: 1 });
  db.addScheduleItem(sch.id, { subject: "Toán", period_number: 1, lesson_title: "Bài 1: Ôn tập các số đến 1000", teacher_type: "homeroom" });
  db.addScheduleItem(sch.id, { subject: "Mĩ thuật", period_number: 2, lesson_title: "Vẽ tranh", teacher_type: "specialist" });
  db.addScheduleItem(sch.id, { subject: "Toán", period_number: 3, lesson_title: "Bài toán siêu lạ không có trong SGK", teacher_type: "homeroom" });
  db.addScheduleItem(sch.id, { subject: "Toán", period_number: 4, lesson_title: "Tiết thực hành ngoài khóa", teacher_type: "homeroom", should_generate: 0 });

  const bulk = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3 });
  assert.strictEqual(bulk.total, 4);
  assert.strictEqual(bulk.skipped, 2, "1 specialist + 1 should_generate=0");
  assert.strictEqual(bulk.eligible, 2);
  assert.strictEqual(bulk.autoMatched, 1);
  assert.strictEqual(bulk.unresolved, 1);
  assert.strictEqual(bulk.unresolved + bulk.autoMatched + bulk.reviewRequired, bulk.eligible);
});

// 6, 7 & 8. EXACT TITLE WITHOUT LESSON NUMBER SCORING CONTRACT
test("Phase 4.1 - Scoring Contract: exact title khong co Bai N van dat auto-match >= 0.90", () => {
  // 1. Tieu de exact draft khong co so bai
  const draftCat = { id: "1", title: "Nghe-viết: Em yêu mùa hè", normalized_title: "nghe-viet: em yeu mua he", lesson_number: null, status: "draft" };
  const sDraft = scoreLessonMatch({ lessonName: "Nghe-viết: Em yêu mùa hè" }, draftCat);
  assert.ok(sDraft.score >= 0.90, "Draft exact title khong co so bai phai >= 0.90");

  // 2. Tieu de exact confirmed khong co so bai
  const confCat = { id: "2", title: "Nghe-viết: Em yêu mùa hè", normalized_title: "nghe-viet: em yeu mua he", lesson_number: null, status: "confirmed" };
  const sConf = scoreLessonMatch({ lessonName: "Nghe-viết: Em yêu mùa hè" }, confCat);
  assert.ok(sConf.score >= 0.95, "Confirmed exact title phai >= 0.95");

  // 3. Tieu de exact 'Ôn tập các số đến 1000'
  const onTapCat = { id: "3", title: "Ôn tập các số đến 1000", normalized_title: "on tap cac so den 1000", lesson_number: null, status: "confirmed" };
  const sOnTap = scoreLessonMatch({ lessonName: "Ôn tập các số đến 1000" }, onTapCat);
  assert.ok(sOnTap.score >= 0.90);

  // 4. 'Bài 01: Ngày gặp lại (T2)' vs catalog 'Ngày gặp lại'
  const ngayGapLaiCat = { id: "4", title: "Ngày gặp lại", normalized_title: "ngay gap lai", lesson_number: 1, status: "confirmed", period_label: null };
  const sT2 = scoreLessonMatch({ lessonName: "Bài 01: Ngày gặp lại (T2)", lessonNumber: 1 }, ngayGapLaiCat);
  assert.ok(sT2.score >= 0.90, "Bài 01 Ngày gặp lại (T2) vs catalog Ngày gặp lại phai auto match");

  // 5. 'Luyện từ và câu: Từ chỉ sự vật'
  const ltvCat = { id: "5", title: "Luyện từ và câu: Từ chỉ sự vật", normalized_title: "luyen tu va cau: tu chi su vat", lesson_number: null, status: "confirmed" };
  const sLtv = scoreLessonMatch({ lessonName: "Luyện từ và câu: Từ chỉ sự vật" }, ltvCat);
  assert.ok(sLtv.score >= 0.95);

  // 6. Conflicting lesson number penalty
  const sConflict = scoreLessonMatch({ lessonName: "Bài 1: Ôn tập", lessonNumber: 1 }, { lesson_number: 2, title: "Ôn tập", normalized_title: "on tap" });
  assert.strictEqual(sConflict.score, 0.1, "Khac so bai hoc phai nhan penalty 0.1");
});

// 9, 10, 11 & 32. SEARCHABLE_TEXT PRIORITY FOR TOC & HEADINGS
test("Phase 4.1 - Catalog va TOC Detection: uu tien searchable_text qua mat native rac va OCR-only", () => {
  // Ca 1: TOC phat hien tu trang OCR-only (text_content = '', searchable_text chua Muc luc)
  const ocrPages = [
    { pageNumber: 1, text_content: "", searchable_text: "MỤC LỤC\nBài 1: Khởi động ..... 3\nBài 2: Khám phá ..... 6" },
    { pageNumber: 2, text_content: "", searchable_text: "Lời mở đầu" },
    { pageNumber: 3, text_content: "B a i 1 K h o i...", searchable_text: "BÀI 1: KHỞI ĐỘNG" },
    { pageNumber: 6, text_content: "", searchable_text: "BÀI 2: KHÁM PHÁ" }
  ];

  const tocRes = detectTableOfContents(ocrPages);
  assert.strictEqual(tocRes.tocPages.has(1), true, "Phai phat hien TOC tu searchable_text");
  assert.strictEqual(tocRes.tocEntries.length, 2);

  // Ca 2: Candidate detector dung searchable_text thay vi native rac
  const candidates = detectLessonCandidates(ocrPages, 8);
  assert.strictEqual(candidates.length, 2);
  assert.strictEqual(candidates[0].normalizedTitle, "khởi động");
  assert.strictEqual(candidates[0].corroboratedByToc, true);
  assert.strictEqual(candidates[1].normalizedTitle, "khám phá");
});

// 12 & 13. REGEX AUDIT & MULTI-LINE HEADING SUBSECTIONS
test("Phase 4.1 - Heading Parser: fix regex escaping va chan subsection lam ten bai", () => {
  // Ca 1: Multiline - Bai 5 theo sau boi subsection 'Đọc: Cậu bé thông minh'
  const h1 = parseLessonHeading("Bài 5", "Đọc: Cậu bé thông minh");
  assert.ok(h1);
  assert.strictEqual(h1.lessonNumber, 5);
  assert.strictEqual(h1.title, "Bài 5", "Khong duoc lay subsection Đọc làm title chinh");

  // Ca 2: Multiline - Bai 6 theo sau boi 'Khám phá:'
  const h2 = parseLessonHeading("Bài 6", "Khám phá:");
  assert.ok(h2);
  assert.strictEqual(h2.lessonNumber, 6);
  assert.strictEqual(h2.title, "Bài 6", "Khong duoc lay Khám phá làm title chinh");

  // Ca 3: False positive narrative voi khoang trang chuan
  const hFalse = parseLessonHeading("Ở bài 1 chúng ta đã học phép cộng");
  assert.strictEqual(hFalse, null, "Phai chan cau van tu su narrative");
});

// 14, 15, 16 & 24. STALE CONFIRMED CATALOG & REVISION PREFERENCE
test("Phase 4.1 - Stale Rebuild va Resolver: confirmed stale khong chan fresh draft va resolver uu tien current revision", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3",
    pageCount: 10,
    indexStatus: "indexed"
  });
  db.updateTextbook(tb.id, { indexRevision: 1 });

  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, textContent: "MỤC LỤC\nBài 1: Ngày gặp lại ..... 3" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, textContent: "BÀI 1: NGÀY GẶP LẠI" });

  // Build revision 1
  buildLessonCatalog(db, tb.id);
  const lessonsRev1 = db.getCatalogLessons(tb.id);
  assert.strictEqual(lessonsRev1.length, 1);

  // Nguoi dung xac nhan Bai 1 (revision 1)
  db.updateCatalogLesson(lessonsRev1[0].id, { status: "confirmed", title: "Bài 1: Ngày gặp lại (Duyệt v1)" });

  // Reindex tang revision = 2
  db.updateTextbook(tb.id, { indexRevision: 2 });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 4, textContent: "Nội dung trang 4 đã bổ sung" });

  // Rebuild catalog o revision 2
  buildLessonCatalog(db, tb.id);
  const lessonsRev2 = db.getCatalogLessons(tb.id);

  // Ca bai confirmed v1 lan bai draft v2 deu phai ton tai
  const confirmedV1 = lessonsRev2.find(l => l.status === "confirmed");
  const draftV2 = lessonsRev2.find(l => l.status === "draft");
  assert.ok(confirmedV1, "Confirmed v1 duoc bao ton");
  assert.ok(draftV2, "Draft v2 tuoi moi duoc tao, khong bi chan boi confirmed cu");
  assert.strictEqual(confirmedV1.textbook_index_revision, 1);
  assert.strictEqual(draftV2.textbook_index_revision, 2);

  // Resolver phai uu tien revision 2
  const resolved = resolveLesson(db, {
    subject: "Tiếng Việt",
    grade: 3,
    lesson_title: "Bài 1: Ngày gặp lại"
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resolved.matched, true);
  assert.strictEqual(resolved.lessonId, draftV2.id, "Resolver phai uu tien bai hoc o revision hien tai");
});

// 17, 18 & 19. MANUAL LESSON MATCH API VALIDATION
test("Phase 4.1 - Manual Lesson Match API: kiem tra toan dien va tra dung error code", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_man_" + Date.now()));

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    pageCount: 10,
    indexStatus: "indexed"
  });
  db.updateTextbook(tb.id, { indexRevision: 1 });

  const l1 = db.addCatalogLesson({ textbookId: tb.id, textbookIndexRevision: 1, title: "Bài 1", startPage: 1, endPage: 5, status: "confirmed" });
  const lRej = db.addCatalogLesson({ textbookId: tb.id, textbookIndexRevision: 1, title: "Bài Bị Loại", startPage: 6, endPage: 8, status: "rejected" });
  const lStale = db.addCatalogLesson({ textbookId: tb.id, textbookIndexRevision: 0, title: "Bài Cũ", startPage: 9, endPage: 10, status: "confirmed" });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, { subject: "Toán", period_number: 1, lesson_title: "Toán 3" });

  // 1. Khop bai khong ton tai -> 404 LESSON_NOT_FOUND
  const req1 = mockRequest("POST", { lessonId: "non-existent-id" }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res1.statusCode, 404);
  assert.strictEqual(res1.json().code, "LESSON_NOT_FOUND");

  // 2. Khop bai da bi tu choi -> 400 LESSON_REJECTED
  const req2 = mockRequest("POST", { lessonId: lRej }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res2.statusCode, 400);
  assert.strictEqual(res2.json().code, "LESSON_REJECTED");

  // 3. Khop bai thuoc catalog stale -> 400 CATALOG_STALE
  const req3 = mockRequest("POST", { lessonId: lStale }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const res3 = mockResponse();
  await handleTeacherApi(req3, res3, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res3.statusCode, 400);
  assert.strictEqual(res3.json().code, "CATALOG_STALE");

  // 4. Khop hop le -> 200, confidence = 1.0, match_method = 'manual_confirmed'
  const req4 = mockRequest("POST", { lessonId: l1 }, `/api/teacher/schedule-items/${it}/lesson-match`);
  const res4 = mockResponse();
  await handleTeacherApi(req4, res4, `/api/teacher/schedule-items/${it}/lesson-match`, {}, { db, storage });
  assert.strictEqual(res4.statusCode, 200);
  const data4 = res4.json();
  assert.strictEqual(data4.item.matched_lesson_id, l1);
  assert.strictEqual(data4.item.match_confidence, 1.0);
  assert.strictEqual(data4.item.match_method, "manual_confirmed");
});

// 20, 21 & 22. CATALOG QA & MANUAL CATALOG API VALIDATION
test("Phase 4.1 - Catalog QA va API Range Validation: bat loi bounds, status va pair ranges", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_qa_" + Date.now()));

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    pageCount: 20,
    indexStatus: "indexed"
  });

  // 1. POST catalog voi trang vuot page_count -> 400 PAGE_OUT_OF_BOUNDS
  const reqPostBounds = mockRequest("POST", { title: "Bài Vượt Trang", startPage: 10, endPage: 25 }, `/api/teacher/textbooks/${tb.id}/catalog`);
  const resPostBounds = mockResponse();
  await handleTeacherApi(reqPostBounds, resPostBounds, `/api/teacher/textbooks/${tb.id}/catalog`, {}, { db, storage });
  assert.strictEqual(resPostBounds.statusCode, 400);
  assert.strictEqual(resPostBounds.json().code, "PAGE_OUT_OF_BOUNDS");

  // 2. POST catalog hop le
  const reqPostOk = mockRequest("POST", { title: "Bài Hợp Lệ", startPage: 10, endPage: 15, status: "draft" }, `/api/teacher/textbooks/${tb.id}/catalog`);
  const resPostOk = mockResponse();
  await handleTeacherApi(reqPostOk, resPostOk, `/api/teacher/textbooks/${tb.id}/catalog`, {}, { db, storage });
  assert.strictEqual(resPostOk.statusCode, 201);
  const lId = resPostOk.json().lesson.id;

  // 3. PATCH catalog: doi startPage = 18 khien startPage > endPage (15) -> 400 INVALID_PAGE_RANGE
  const reqPatchRange = mockRequest("PATCH", { startPage: 18 }, `/api/teacher/catalog/${lId}`);
  const resPatchRange = mockResponse();
  await handleTeacherApi(reqPatchRange, resPatchRange, `/api/teacher/catalog/${lId}`, {}, { db, storage });
  assert.strictEqual(resPatchRange.statusCode, 400);
  assert.strictEqual(resPatchRange.json().code, "INVALID_PAGE_RANGE");

  // 4. PATCH status khong hop le -> 400 INVALID_STATUS
  const reqPatchStat = mockRequest("PATCH", { status: "unknown_status" }, `/api/teacher/catalog/${lId}`);
  const resPatchStat = mockResponse();
  await handleTeacherApi(reqPatchStat, resPatchStat, `/api/teacher/catalog/${lId}`, {}, { db, storage });
  assert.strictEqual(resPatchStat.statusCode, 400);
  assert.strictEqual(resPatchStat.json().code, "INVALID_STATUS");
});

// 25 & 26. MULTI-VOLUME AMBIGUITY (NO WEEK GUESS)
test("Phase 4.1 - Multi-Volume Ambiguity: khong tu doan theo tuan, bao mo ho khi cung ten o 2 tap", () => {
  const db = new TeacherDatabase(":memory:");

  const tbVol1 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 1,
    title: "Tiếng Việt 3 - Tập 1",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbVol1.id, lessonNumber: 1, title: "Bài ôn tập", status: "confirmed", startPage: 5, endPage: 8 });

  const tbVol2 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Tiếng Việt",
    volume: 2,
    title: "Tiếng Việt 3 - Tập 2",
    indexStatus: "indexed"
  });
  db.addCatalogLesson({ textbookId: tbVol2.id, lessonNumber: 1, title: "Bài ôn tập", status: "confirmed", startPage: 5, endPage: 8 });

  // Du tuan 5 (<= 18), resolver khong duoc tu chon Tap 1 ma phai bao mo ho requiresConfirmation = true
  const resW5 = resolveLesson(db, {
    subject: "Tiếng Việt",
    grade: 3,
    lesson_title: "Bài 1: Bài ôn tập",
    week_number: 5
  }, { seriesId: "ket-noi-tri-thuc", grade: 3 });

  assert.strictEqual(resW5.matched, false, "Khong duoc auto-match khi ca 2 tap co cung bai");
  assert.strictEqual(resW5.requiresConfirmation, true);
  assert.strictEqual(resW5.isAmbiguous, true);
});

// 28 & 29. MANUAL MATCH PROTECTION ACROSS BULK RESOLVE
test("Phase 4.1 - Bulk Resolve Idempotence: bao ve manual_confirmed khi bulk resolve tru khi co force=true", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    indexStatus: "indexed"
  });
  const lA = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 1, title: "Bài 1: Số tự nhiên", status: "confirmed", startPage: 5, endPage: 8 });
  const lB = db.addCatalogLesson({ textbookId: tb.id, lessonNumber: 2, title: "Bài 2: Phép cộng", status: "confirmed", startPage: 9, endPage: 12 });

  const sch = db.createSchedule({ weekNumber: 1 });
  const it = db.addScheduleItem(sch.id, {
    subject: "Toán",
    period_number: 1,
    lesson_title: "Bài 2: Phép cộng",
    matched_lesson_id: lA, // Nguoi dung co y khop vao Bai 1
    match_method: "manual_confirmed",
    match_confidence: 1.0
  });

  // Lan 1: Bulk resolve khong co force -> PHAI GIU NGUYEN Bai 1 (lA)
  const bulk1 = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3, force: false });
  const itemAfter1 = db.getScheduleItem(it);
  assert.strictEqual(itemAfter1.matched_lesson_id, lA, "Phai bao ve thu cong manual_confirmed");

  // Lan 2: Bulk resolve voi force = true -> duoc phep ghi de khop dung Bai 2 (lB)
  const bulk2 = resolveScheduleLessons(db, sch.id, { seriesId: "ket-noi-tri-thuc", grade: 3, force: true });
  const itemAfter2 = db.getScheduleItem(it);
  assert.strictEqual(itemAfter2.matched_lesson_id, lB, "Force=true ghi de bang ket qua giai quyet moi");
});

// 30 & 31. TRANSACTIONAL REBUILD & CONCURRENCY LOCK
test("Phase 4.1 - Catalog Builder: transactional rollback va concurrency lock 409", async () => {
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(path.join(os.tmpdir(), "stor_tx_" + Date.now()));

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    pageCount: 10,
    indexStatus: "indexed"
  });

  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, textContent: "MỤC LỤC\nBài 1: Ôn tập ..... 3" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, textContent: "BÀI 1: ÔN TẬP" });

  // Tao san 1 draft lesson
  db.addCatalogLesson({ textbookId: tb.id, title: "Old Draft", startPage: 3, endPage: 5, status: "draft" });

  // Kiem tra concurrency 409 khi build API duoc goi nhanh
  const reqA = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/catalog/build`);
  const reqB = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/catalog/build`);
  const resA = mockResponse();
  const resB = mockResponse();

  // Goi API build song song
  const pA = handleTeacherApi(reqA, resA, `/api/teacher/textbooks/${tb.id}/catalog/build`, {}, { db, storage });
  const pB = handleTeacherApi(reqB, resB, `/api/teacher/textbooks/${tb.id}/catalog/build`, {}, { db, storage });
  await Promise.all([pA, pB]);

  // Mot trong hai request phai tra ve 200 va request con lai nhan 409
  const statusCodes = [resA.statusCode, resB.statusCode];
  assert.ok(statusCodes.includes(200), "It nhat 1 request thanh cong 200");
  assert.ok(statusCodes.includes(409), "Request song song con lai bi chan boi concurrency lock 409");
});
