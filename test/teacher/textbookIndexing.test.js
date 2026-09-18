"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const path = require("path");
const os = require("os");
const fs = require("fs");
const { PDFDocument, StandardFonts, rgb } = require("pdf-lib");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { JobQueue } = require("../../src/teacher/jobQueue");
const { handleTeacherApi, reservedIndexJobs } = require("../../src/teacher/apiRouter");
const { isPathInside } = require("../../src/teacher/utils");
const { MIN_OCR_CONFIDENCE_FOR_AUTO_ACCEPT } = require("../../src/teacher/textbooks/textbookIndexer");
const {
  TextbookIndexStatus,
  TextbookIndexer,
  TextbookIndexQA,
  validatePdf,
  shouldUseOcr,
  ocrPage,
  setOcrProvider
} = require("../../src/teacher/textbooks");

// Helper: Sinh tệp PDF synthetic hợp lệ với số trang và nội dung tùy biến
async function createSyntheticPdf(pagesContent) {
  const pdfDoc = await PDFDocument.create();
  const font = await pdfDoc.embedFont(StandardFonts.Helvetica);

  for (const text of pagesContent) {
    const page = pdfDoc.addPage([595.28, 841.89]);
    if (text && text.trim()) {
      page.drawText(text, {
        x: 50,
        y: 750,
        size: 12,
        font,
        color: rgb(0, 0, 0)
      });
    }
  }

  const pdfBytes = await pdfDoc.save();
  return Buffer.from(pdfBytes);
}

// Helper: Mock HTTP req/res cho API test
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
    body: "",
    writeHead(status, headers = {}) {
      this.statusCode = status;
      this.headers = Object.assign(this.headers, headers);
    },
    end(data) {
      if (data) this.body = typeof data === "string" ? data : data.toString("utf8");
    },
    json() {
      return this.body ? JSON.parse(this.body) : null;
    }
  };
}

// 1. TextbookIndexStatus State Machine
test("Phase 3 - TextbookIndexStatus: State machine transitions và chặn nhảy cóc uploaded -> indexed", () => {
  // Trạng thái hợp lệ
  assert.equal(TextbookIndexStatus.canTransition("pending", "uploaded"), true);
  assert.equal(TextbookIndexStatus.canTransition("uploaded", "indexing"), true);
  assert.equal(TextbookIndexStatus.canTransition("indexing", "indexed"), true);
  assert.equal(TextbookIndexStatus.canTransition("indexing", "error"), true);
  assert.equal(TextbookIndexStatus.canTransition("error", "indexing"), true);
  assert.equal(TextbookIndexStatus.canTransition("indexed", "indexing"), true); // Re-index

  // Trạng thái không hợp lệ: Tuyệt đối không nhảy cóc uploaded -> indexed
  assert.equal(TextbookIndexStatus.canTransition("uploaded", "indexed"), false);
  assert.equal(TextbookIndexStatus.canTransition("pending", "indexed"), false);
  assert.equal(TextbookIndexStatus.canTransition("error", "indexed"), false);

  assert.throws(() => {
    TextbookIndexStatus.assertTransition("uploaded", "indexed");
  }, (err) => {
    assert.equal(err.code, "INVALID_STATUS_TRANSITION");
    return true;
  });
});

// 2. PDF Validator & Corrupt/Empty Protection
test("Phase 3 - PDF Validator: Kiểm tra chữ ký %PDF, bắt lỗi tệp rác và tệp không tồn tại", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_pdf_test_"));

  // 1. Tệp không tồn tại
  await assert.rejects(async () => {
    await validatePdf(path.join(tmpDir, "non_existent.pdf"));
  }, (err) => {
    assert.ok(["TEXTBOOK_FILE_NOT_FOUND", "PDF_NOT_FOUND"].includes(err.code));
    return true;
  });

  // 2. Tệp rác (không có %PDF)
  const corruptPath = path.join(tmpDir, "corrupt.pdf");
  fs.writeFileSync(corruptPath, Buffer.from("THIS IS NOT A VALID PDF FILE AT ALL"));
  await assert.rejects(async () => {
    await validatePdf(corruptPath);
  }, (err) => {
    assert.equal(err.code, "PDF_CORRUPT");
    return true;
  });

  // 3. Tệp PDF synthetic hợp lệ 3 trang
  const validPdfBuf = await createSyntheticPdf([
    "Trang 1: Bai hoc mo dau toan hoc",
    "Trang 2: Phep tinh cong va phep tru",
    "Trang 3: Hinh hoc truc quan"
  ]);
  const validPath = path.join(tmpDir, "valid.pdf");
  fs.writeFileSync(validPath, validPdfBuf);

  const { pdfDoc, pageCount } = await validatePdf(validPath);
  assert.equal(pageCount, 3);
  assert.ok(pdfDoc);

  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 3. OCR Heuristics & Provider fallback
test("Phase 3 - OCR Heuristics: Nhận diện trang thiếu text và fallback graceful khi không có provider", async () => {
  // Trang giàu văn bản (> 80 ký tự) -> không cần OCR
  const richPage = {
    pageNumber: 1,
    hasText: true,
    textLength: 150,
    normalizedText: "Day la mot trang sach giao khoa chua rat nhieu noi dung bai giang, cac hoat dong hoc tap va cau hoi huong dan hoc sinh."
  };
  assert.equal(shouldUseOcr(richPage), false);

  // Trang không có chữ -> cần OCR
  const emptyPage = {
    pageNumber: 2,
    hasText: false,
    textLength: 0,
    normalizedText: ""
  };
  assert.equal(shouldUseOcr(emptyPage), true);

  // Khi chưa cấu hình OCR provider -> trả về cảnh báo OCR_UNAVAILABLE mà không throw fatal crash
  setOcrProvider(null);
  const fallbackRes = await ocrPage("some/fake/image.png");
  assert.equal(fallbackRes.text, "");
  assert.ok(fallbackRes.warnings.includes("OCR_UNAVAILABLE"));

  // Khi cấu hình custom OCR provider
  try {
    setOcrProvider(async () => {
      return { text: "Chu van ban duoc nhan dang boi OCR Provider", confidence: 0.95 };
    });
    const ocrSuccess = await ocrPage("some/fake/image.png");
    assert.equal(ocrSuccess.text, "Chu van ban duoc nhan dang boi OCR Provider");
    assert.equal(ocrSuccess.confidence, 0.95);
  } finally {
    setOcrProvider(null);
  }
});

// 4. TextbookIndexer Pipeline & FTS5 Verification
test("Phase 3 - TextbookIndexer: Xử lý PDF SGK đa trang, trích xuất text và lập chỉ mục FTS5", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_indexer_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Tạo PDF SGK 4 trang (trang 3 rỗng để kiểm tra warning EMPTY_PAGE)
  const pdfBuffer = await createSyntheticPdf([
    "Bai 1: Lam quen voi toan hoc lop 3. So hoc co ban va chu so.",
    "Bai 2: Cac phep tinh cong tru trong pham vi mot tram.",
    "", // Trang 3 rỗng
    "Bai 3: Luyen tap chung va bai tap thuc hanh hinh hoc."
  ]);
  const pdfPath = path.join(tmpDir, "sgk_toan_3.pdf");
  fs.writeFileSync(pdfPath, pdfBuffer);

  // Tạo bản ghi textbook
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3 - Tập 1",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });
  assert.equal(tb.index_status, "uploaded");

  const indexer = new TextbookIndexer({ db, storage });
  const indexResult = await indexer.indexTextbook(tb.id);

  // 1. Kiểm tra kết quả trả về
  assert.equal(indexResult.status, "indexed");
  assert.equal(indexResult.pageCount, 4);
  assert.equal(indexResult.textPages, 3);
  assert.equal(indexResult.emptyPages, 1);
  assert.ok(indexResult.warnings.some(w => w.pageNumber === 3 && w.warning === "EMPTY_PAGE"));

  // 2. Kiểm tra cập nhật bảng textbooks trong database
  const updatedTb = db.getTextbook(tb.id);
  assert.equal(updatedTb.index_status, "indexed");
  assert.equal(updatedTb.page_count, 4);
  assert.equal(updatedTb.indexer_version, "1.0.0");
  assert.equal(updatedTb.index_error, null);
  assert.ok(updatedTb.index_started_at);
  assert.ok(updatedTb.index_completed_at);

  // 3. Kiểm tra bảng textbook_pages
  const pages = db.getTextbookPages(tb.id);
  assert.equal(pages.length, 4);
  assert.equal(pages[0].page_number, 1);
  assert.ok((pages[0].text_content || pages[0].raw_text).includes("Lam quen voi toan hoc"));
  assert.equal(pages[1].page_number, 2);
  assert.ok((pages[1].text_content || pages[1].raw_text).includes("Cac phep tinh cong tru"));
  assert.equal(pages[2].page_number, 3);
  assert.equal((pages[2].text_content || pages[2].raw_text || "").trim(), "");
  assert.equal(pages[3].page_number, 4);
  assert.ok((pages[3].text_content || pages[3].raw_text).includes("Luyen tap chung"));

  // 4. Kiểm tra FTS5 Full-Text Search
  const searchToan = db.searchTextbookPagesFts(tb.id, "toan hoc");
  assert.equal(searchToan.length, 1);
  assert.equal(searchToan[0].page_number, 1);

  const searchCongTru = db.searchTextbookPagesFts(tb.id, "cong tru");
  assert.equal(searchCongTru.length, 1);
  assert.equal(searchCongTru[0].page_number, 2);

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 5. Idempotent Re-indexing & Concurrency Lock
test("Phase 3 - Idempotent Re-index & Concurrency Lock", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_reindex_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  const pdfBuffer = await createSyntheticPdf([
    "Trang 1: Tieng Viet 3 bai doc mo dau.",
    "Trang 2: Bai tap lam van va ke chuyen."
  ]);
  const pdfPath = path.join(tmpDir, "tv3.pdf");
  fs.writeFileSync(pdfPath, pdfBuffer);

  const tb = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 3,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 3",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });

  // Index lần 1
  await indexer.indexTextbook(tb.id);
  assert.equal(db.getTextbookPages(tb.id).length, 2);

  // Index lại (Re-index) lần 2: Đảm bảo xóa sạch dữ liệu cũ và nạp lại mà không lỗi PK hay nhân đôi
  const reindexRes = await indexer.indexTextbook(tb.id);
  assert.equal(reindexRes.status, "indexed");
  assert.equal(reindexRes.pageCount, 2);

  const pagesAfterReindex = db.getTextbookPages(tb.id);
  assert.equal(pagesAfterReindex.length, 2, "Re-index không được để lại bản ghi rác hoặc nhân đôi");
  assert.equal(pagesAfterReindex[0].page_number, 1);
  assert.equal(pagesAfterReindex[1].page_number, 2);

  // Kiểm tra concurrency lock
  let lockThrew = false;
  try {
    const p1 = indexer.indexTextbook(tb.id);
    const p2 = indexer.indexTextbook(tb.id);
    await Promise.all([p1, p2]);
  } catch (err) {
    lockThrew = true;
    assert.equal(err.code, "TEXTBOOK_ALREADY_INDEXING");
  }
  assert.equal(lockThrew, true, "Phải ném lỗi TEXTBOOK_ALREADY_INDEXING khi chạy song song");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 6. TextbookIndexQA Integrity Checks
test("Phase 3 - TextbookIndexQA: Phát hiện lỗ hổng số trang (sequence gap) và validate dữ liệu", () => {
  const db = new TeacherDatabase(":memory:");

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 4,
    subject: "Khoa học",
    title: "Khoa học 4",
    indexStatus: "uploaded"
  });

  // Chèn trang 1 và trang 3 (bỏ qua trang 2 -> sequence gap)
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, rawText: "Trang 1" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, rawText: "Trang 3" });

  const qaResult = TextbookIndexQA.validate(tb.id, 3, db);
  assert.equal(qaResult.isValid, false);
  assert.ok(qaResult.fatalErrors.some(e => e.code === "DB_PAGE_COUNT_MISMATCH" || e.code === "NON_SEQUENTIAL_PAGES"));

  // Sửa lại cho đủ trang 1, 2, 3
  db.clearTextbookPages(tb.id);
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, rawText: "Trang 1 hop le voi day du noi dung chuan" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 2, rawText: "Trang 2 hop le voi day du noi dung chuan" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, rawText: "Trang 3 hop le voi day du noi dung chuan" });

  const validQA = TextbookIndexQA.validate(tb.id, 3, db);
  assert.equal(validQA.isValid, true);
  assert.equal(validQA.fatalErrors.length, 0);

  db.close();
});

// 7. API Router: Endpoints /index, /pages, /pages/:pageNumber, /status
test("Phase 3 - API Contracts: POST /index, GET /pages, GET /pages/:num và GET /status", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_api_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  const queue = new JobQueue({ db });

  const pdfBuf = await createSyntheticPdf([
    "Chuong 1: Dai so tuyen tinh co ban.",
    "Chuong 2: Giai tich va phep tinh vi phan.",
    "Chuong 3: Xac suat va thong ke ung dung."
  ]);
  const pdfPath = path.join(tmpDir, "toan10.pdf");
  fs.writeFileSync(pdfPath, pdfBuf);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 10,
    subject: "Toán",
    title: "Toán 10",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  // 1. Chạy POST /api/teacher/textbooks/:id/index
  const indexReq = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/index`);
  const indexRes = mockResponse();
  await handleTeacherApi(indexReq, indexRes, `/api/teacher/textbooks/${tb.id}/index`, {}, { db, storage, queue });

  assert.equal(indexRes.statusCode, 202);
  const indexData = indexRes.json();
  assert.equal(indexData.ok, true);
  assert.equal(indexData.textbookId, tb.id);
  assert.equal(indexData.status, "indexing");
  assert.ok(indexData.jobId);

  // Đợi job trong background hoàn thành
  let completed = false;
  for (let i = 0; i < 40; i++) {
    await new Promise(r => setTimeout(r, 100));
    const jobRow = db.getJob(indexData.jobId);
    if (jobRow && jobRow.status === "completed") {
      completed = true;
      break;
    }
  }
  assert.equal(completed, true, "Job queue phải hoàn thành index SGK thành công");

  // 2. Chạy GET /api/teacher/textbooks/:id/status
  const statReq = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/status`);
  const statRes = mockResponse();
  await handleTeacherApi(statReq, statRes, `/api/teacher/textbooks/${tb.id}/status`, {}, { db, storage, queue });

  assert.equal(statRes.statusCode, 200);
  const statData = statRes.json();
  assert.equal(statData.indexStatus, "indexed");
  assert.equal(statData.pageCount, 3);
  assert.equal(statData.isIndexing, false);

  // 3. Chạy GET /api/teacher/textbooks/:id/pages (Phân trang)
  const pagesReq = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/pages?page=1&pageSize=2`);
  const pagesRes = mockResponse();
  await handleTeacherApi(pagesReq, pagesRes, `/api/teacher/textbooks/${tb.id}/pages`, {}, { db, storage, queue });

  assert.equal(pagesRes.statusCode, 200);
  const pagesData = pagesRes.json();
  assert.equal(pagesData.total, 3);
  assert.equal(pagesData.totalPages, 2);
  assert.equal(pagesData.pages.length, 2);

  // 4. Chạy GET /api/teacher/textbooks/:id/pages?q=Dai+so (FTS)
  const ftsReq = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/pages?q=Dai+so`);
  const ftsRes = mockResponse();
  await handleTeacherApi(ftsReq, ftsRes, `/api/teacher/textbooks/${tb.id}/pages`, {}, { db, storage, queue });

  assert.equal(ftsRes.statusCode, 200);
  const ftsData = ftsRes.json();
  assert.equal(ftsData.results.length, 1);
  assert.equal(ftsData.results[0].page_number, 1);

  // 5. Chạy GET /api/teacher/textbooks/:id/pages/:pageNumber
  const p1Req = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/pages/2`);
  const p1Res = mockResponse();
  await handleTeacherApi(p1Req, p1Res, `/api/teacher/textbooks/${tb.id}/pages/2`, {}, { db, storage, queue });

  assert.equal(p1Res.statusCode, 200);
  const p1Data = p1Res.json();
  assert.equal(p1Data.page.page_number, 2);
  assert.ok((p1Data.page.text_content || p1Data.page.raw_text).includes("Giai tich"));

  // 6. Validation: Số trang không hợp lệ
  const invalidPReq = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/pages/-5`);
  const invalidPRes = mockResponse();
  await handleTeacherApi(invalidPReq, invalidPRes, `/api/teacher/textbooks/${tb.id}/pages/-5`, {}, { db, storage, queue });
  assert.equal(invalidPRes.statusCode, 400);

  // 7. Validation: Trang không tồn tại (vượt quá page count)
  const notFoundPReq = mockRequest("GET", null, `/api/teacher/textbooks/${tb.id}/pages/99`);
  const notFoundPRes = mockResponse();
  await handleTeacherApi(notFoundPReq, notFoundPRes, `/api/teacher/textbooks/${tb.id}/pages/99`, {}, { db, storage, queue });
  assert.equal(notFoundPRes.statusCode, 404);

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 8. Schedule Availability Integration: Trước index vs Sau index
test("Phase 3 - Schedule Availability: Trước index ready: false (TEXTBOOK_NOT_INDEXED) -> Sau index ready: true", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_sch_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Cấu hình profile
  db.updateTeachingProfile({
    defaultGrade: 3,
    defaultBookSeriesId: "ket-noi-tri-thuc"
  });

  // Tạo mẫu giáo án Toán 3
  db.saveSubjectTemplate({
    subject: "Toán",
    gradeScope: "Lớp 3",
    name: "Mẫu Toán 3",
    isDefault: 1
  });

  // Tạo tệp PDF Toán 3
  const pdfBuf = await createSyntheticPdf([
    "Toan 3 bai 1: On tap cac so den 1000 trong pham vi toan hoc tieu hoc.",
    "Toan 3 bai 2: Cong tru co nho trong pham vi 1000 nang cao."
  ]);
  const pdfPath = path.join(tmpDir, "toan3.pdf");
  fs.writeFileSync(pdfPath, pdfBuf);

  // Tạo SGK Toán 3 với trạng thái ban đầu là uploaded
  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 3,
    subject: "Toán",
    title: "Toán 3",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  // Tạo Schedule có tiết dạy Toán 3
  const sch = db.createSchedule({ weekNumber: 1 });
  db.addScheduleItem(sch.id, {
    subject: "Toán",
    grade: 3,
    periodNumber: 1,
    lessonTitle: "Bài 1: Ôn tập các số đến 1000"
  });

  // 1. Kiểm tra availability TRƯỚC KHI INDEX: ready phải bằng false
  const availBeforeReq = mockRequest("GET", null, `/api/teacher/schedules/${sch.id}/availability`);
  const availBeforeRes = mockResponse();
  await handleTeacherApi(availBeforeReq, availBeforeRes, `/api/teacher/schedules/${sch.id}/availability`, {}, { db, storage });

  assert.equal(availBeforeRes.statusCode, 200);
  const dataBefore = availBeforeRes.json();
  assert.equal(dataBefore.readyForGenerationCount, 0);
  assert.equal(dataBefore.items[0].isReadyForGeneration, false);
  assert.equal(dataBefore.items[0].textbook.ready, false);
  assert.equal(dataBefore.items[0].textbook.status, "uploaded");
  assert.equal(dataBefore.items[0].textbook.reason, "TEXTBOOK_NOT_INDEXED");

  // 2. Chạy indexing cho SGK Toán 3
  const indexer = new TextbookIndexer({ db, storage });
  await indexer.indexTextbook(tb.id);

  // Kiểm tra availability sau khi index nhưng chưa hiểu: ready phải bằng false
  const availPendingReq = mockRequest("GET", null, `/api/teacher/schedules/${sch.id}/availability`);
  const availPendingRes = mockResponse();
  await handleTeacherApi(availPendingReq, availPendingRes, `/api/teacher/schedules/${sch.id}/availability`, {}, { db, storage });
  assert.equal(availPendingRes.statusCode, 200);
  assert.equal(availPendingRes.json().items[0].textbook.ready, false);
  assert.equal(availPendingRes.json().items[0].textbook.reason, "TEXTBOOK_UNDERSTANDING_PENDING");

  // Hoàn tất hiểu SGK
  db.updateTextbookUnderstandingStatus(tb.id, "completed");
  for (let p = 1; p <= 2; p++) {
    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: p,
      textbookIndexRevision: 1,
      understanding: {
        schemaVersion: "v1",
        pageNumber: p,
        headings: [{ text: `Trang ${p}`, level: 1, sectionType: "lesson_title" }],
        contentBlocks: [{ id: `b_${p}`, type: "paragraph", text: `Nội dung trang ${p}` }],
        exercises: [],
        visualElements: []
      }
    });
  }

  // 3. Kiểm tra availability SAU KHI INDEX + HIỂU SGK: ready phải bằng true!
  const availAfterReq = mockRequest("GET", null, `/api/teacher/schedules/${sch.id}/availability`);
  const availAfterRes = mockResponse();
  await handleTeacherApi(availAfterReq, availAfterRes, `/api/teacher/schedules/${sch.id}/availability`, {}, { db, storage });

  assert.equal(availAfterRes.statusCode, 200);
  const dataAfter = availAfterRes.json();
  assert.equal(dataAfter.readyForGenerationCount, 1);
  assert.equal(dataAfter.items[0].isReadyForGeneration, true);
  assert.equal(dataAfter.items[0].textbook.ready, true);
  assert.equal(dataAfter.items[0].textbook.status, "indexed");
  assert.equal(dataAfter.items[0].textbook.reason, null);

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});


// ============================================================
// PHASE 3.1 HARDENING TESTS
// ============================================================

// 9. All empty pages fatal: NO_USABLE_TEXT
test("Phase 3.1 - All empty pages fatal: PDF không có chữ dẫn đến lỗi FATAL và không cập nhật indexed", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_empty_fatal_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Tạo PDF 3 trang hoàn toàn rỗng
  const pdfBuffer = await createSyntheticPdf(["", "", ""]);
  const pdfPath = path.join(tmpDir, "empty.pdf");
  fs.writeFileSync(pdfPath, pdfBuffer);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 5,
    subject: "Toán",
    title: "Toán 5 Rỗng",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });
  await assert.rejects(async () => {
    await indexer.indexTextbook(tb.id);
  }, (err) => {
    assert.ok(["NO_USABLE_TEXT", "INDEX_QA_FAILED"].includes(err.code));
    assert.ok(err.fatalErrors.some(e => e.code === "NO_USABLE_TEXT"));
    return true;
  });

  const updatedTb = db.getTextbook(tb.id);
  assert.equal(updatedTb.index_status, "error");
  assert.ok(updatedTb.index_error.includes("NO_USABLE_TEXT"));

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 10. OCR Image Handoff: Nhận file ảnh thật và tự động dọn temp image khi renderImages=false
test("Phase 3.1 - OCR Image Handoff: Nhận file ảnh thật và tự động dọn temp image khi renderImages=false", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_ocr_handoff_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Trang 1: có chữ, Trang 2: rỗng (cần OCR)
  const pdfBuffer = await createSyntheticPdf([
    "Trang 1: Bai tap co nhieu chu toan hoc.",
    ""
  ]);
  const pdfPath = path.join(tmpDir, "ocr_test.pdf");
  fs.writeFileSync(pdfPath, pdfBuffer);

  const tb = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 2,
    subject: "Toán",
    title: "Toán 2 OCR",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  let receivedImagePath = null;
  let fileExistedDuringOcr = false;
  const mockOcr = {
    recognize: async (imagePath) => {
      receivedImagePath = imagePath;
      fileExistedDuringOcr = fs.existsSync(imagePath);
      return {
        text: "Chu van ban nhan dien tu anh OCR qua file thuc te",
        confidence: 0.92
      };
    }
  };

  const indexer = new TextbookIndexer({ db, storage });
  // Case A: renderImages = false (phải tạo temp image, chuyển cho OCR, và xóa sau khi xong)
  const result = await indexer.indexTextbook(tb.id, {
    renderImages: false,
    ocrProvider: mockOcr
  });

  assert.equal(result.status, "indexed");
  assert.ok(receivedImagePath, "OCR provider phải nhận được đường dẫn ảnh");
  assert.equal(fileExistedDuringOcr, true, "File ảnh phải tồn tại thật sự trên ổ đĩa khi OCR chạy");
  assert.equal(fs.existsSync(receivedImagePath), false, "Temp image phải được tự động xóa sau khi OCR xong");

  // Kiểm tra DB lưu đúng kết quả OCR cho trang 2
  const page2 = db.getTextbookPageByNumber(tb.id, 2);
  assert.equal(page2.extraction_method, "ocr");
  assert.ok((page2.searchable_text || page2.text_content).includes("nhan dien tu anh OCR"));

  // Case B: renderImages = true (ảnh được lưu vĩnh viễn trong storage)
  const resultWithImages = await indexer.indexTextbook(tb.id, {
    renderImages: true,
    ocrProvider: mockOcr
  });
  assert.equal(resultWithImages.status, "indexed");
  const storedImagePath = storage.getTextbookPageImagePath(tb.id, 2);
  assert.equal(fs.existsSync(storedImagePath), true, "Khi renderImages=true, ảnh trang phải được lưu trong storage");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 11. Non-destructive Reindexing: Giữ nguyên index cũ và FTS cũ khi re-index thất bại
test("Phase 3.1 - Non-destructive Reindexing: Giữ nguyên index cũ và FTS cũ khi re-index thất bại", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_nondestruct_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // Bước 1: Index thành công lần đầu
  const goodPdfBuffer = await createSyntheticPdf([
    "Noi dung goc trang 1 lich su dia ly",
    "Noi dung goc trang 2 van hoa dia phuong"
  ]);
  const pdfPath = path.join(tmpDir, "lsdl4.pdf");
  fs.writeFileSync(pdfPath, goodPdfBuffer);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 4,
    subject: "Lịch sử và Địa lí",
    title: "Lịch sử và Địa lí 4",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });
  await indexer.indexTextbook(tb.id);

  assert.equal(db.getTextbook(tb.id).index_status, "indexed");
  assert.equal(db.getTextbookPages(tb.id).length, 2);
  assert.equal(db.searchTextbookPagesFts(tb.id, "lich su").length, 1);

  // Bước 2: Thay file PDF bằng file hỏng / toàn trang rỗng để reindex thất bại
  const emptyPdfBuffer = await createSyntheticPdf(["", ""]);
  fs.writeFileSync(pdfPath, emptyPdfBuffer);

  await assert.rejects(async () => {
    await indexer.indexTextbook(tb.id);
  });

  // Kiểm tra: Trạng thái sách vẫn là 'indexed', các trang cũ và FTS cũ vẫn nguyên vẹn 100%!
  const tbAfterFail = db.getTextbook(tb.id);
  assert.equal(tbAfterFail.index_status, "indexed", "Re-index thất bại không được làm mất trạng thái indexed");
  assert.ok(tbAfterFail.index_error.includes("REINDEX_FAILED"));
  
  const pagesAfterFail = db.getTextbookPages(tb.id);
  assert.equal(pagesAfterFail.length, 2, "2 trang ban đầu phải được bảo toàn");
  assert.ok((pagesAfterFail[0].text_content || pagesAfterFail[0].raw_text).includes("Noi dung goc trang 1"));

  const ftsAfterFail = db.searchTextbookPagesFts(tb.id, "lich su");
  assert.equal(ftsAfterFail.length, 1, "FTS5 cũ phải được bảo toàn nguyên vẹn");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 12. Separation of text_content and searchable_text, printed_page_number=null
test("Phase 3.1 - Separation of text_content and searchable_text, printed_page_number=null", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_fields_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 1,
    subject: "Âm nhạc",
    title: "Âm nhạc 1",
    indexStatus: "uploaded"
  });

  // Chèn trang thủ công với printed_page_number = null
  db.addTextbookPage({
    textbookId: tb.id,
    pageNumber: 1,
    printedPageNumber: null,
    textContent: "Not nhac Do Re Mi",
    searchableText: "Not nhac Do Re Mi Fa Sol La Si Do Am Nhac Lop 1",
    extractionMethod: "pdfjs"
  });

  const page = db.getTextbookPageByNumber(tb.id, 1);
  assert.equal(page.printed_page_number, null, "printed_page_number phải là null không bị ép thành 1");
  assert.equal(page.text_content, "Not nhac Do Re Mi");
  assert.equal(page.searchable_text, "Not nhac Do Re Mi Fa Sol La Si Do Am Nhac Lop 1");
  assert.equal(page.raw_text, "Not nhac Do Re Mi", "raw_text tương thích ngược phải khớp text_content");

  // FTS5 tìm được từ searchableText mở rộng
  const ftsRes = db.searchTextbookPagesFts(tb.id, "Fa Sol");
  assert.equal(ftsRes.length, 1);

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 13. Actual PNG rendering with @napi-rs/canvas
test("Phase 3.1 - Actual PNG rendering with @napi-rs/canvas", async () => {
  const { renderPageToImage } = require("../../src/teacher/textbooks");
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_render_"));
  const pdfBuffer = await createSyntheticPdf(["Trang render hinh anh test canvas"]);
  const pdfPath = path.join(tmpDir, "canvas_test.pdf");
  fs.writeFileSync(pdfPath, pdfBuffer);

  const { pdfDoc } = await validatePdf(pdfPath);
  const outputPath = path.join(tmpDir, "page_1.png");

  const renderResult = await renderPageToImage(pdfDoc, 1, outputPath, { scale: 1.0 });
  assert.equal(renderResult.success, true);
  assert.equal(fs.existsSync(outputPath), true);

  const fileBytes = fs.readFileSync(outputPath);
  assert.ok(fileBytes.length > 100);
  // Kiểm tra PNG signature: 89 50 4E 47 0D 0A 1A 0A
  assert.equal(fileBytes[0], 0x89);
  assert.equal(fileBytes[1], 0x50); // P
  assert.equal(fileBytes[2], 0x4E); // N
  assert.equal(fileBytes[3], 0x47); // G

  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 14. FTS snippet XSS prevention
test("Phase 3.1 - FTS Snippet XSS Prevention", () => {
  const { formatSafeSearchSnippet } = require("../../src/teacher/utils");
  
  // Test script injection trong snippet
  const maliciousSnippet = 'Ket qua bai hoc [[H]]Toan 3[[/H]] va doan code <script>alert("XSS")</script> <img src=x onerror=alert(1)>';
  const safeOutput = formatSafeSearchSnippet(maliciousSnippet);

  assert.ok(!safeOutput.includes("<script>"), "Không được chứa thẻ script chưa escape");
  assert.ok(!safeOutput.includes("<img"), "Không được chứa thẻ img chưa escape");
  assert.ok(safeOutput.includes("&lt;script&gt;"));
  assert.ok(safeOutput.includes("&lt;img src=x onerror=alert(1)&gt;"));
  assert.ok(safeOutput.includes("<mark>Toan 3</mark>"), "Tag highlight [[H]] phải được đổi thành <mark>");
});

// 15. Double POST /index rejection & Stale indexing recovery
test("Phase 3.1 - Double POST 409 rejection & Stale indexing auto-recovery", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_concurrency_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  const queue = new JobQueue({ db });

  const pdfBuf = await createSyntheticPdf(["Noi dung test concurrency"]);
  const pdfPath = path.join(tmpDir, "conc.pdf");
  fs.writeFileSync(pdfPath, pdfBuf);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 6,
    subject: "Tin học",
    title: "Tin học 6",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  // 1. Double POST song song: 1 cái phải nhận 202, cái kia nhận 409 TEXTBOOK_ALREADY_INDEXING
  const req1 = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/index`);
  const res1 = mockResponse();
  const req2 = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/index`);
  const res2 = mockResponse();

  // Gọi đồng thời cả 2 request
  await Promise.all([
    handleTeacherApi(req1, res1, `/api/teacher/textbooks/${tb.id}/index`, {}, { db, storage, queue }),
    handleTeacherApi(req2, res2, `/api/teacher/textbooks/${tb.id}/index`, {}, { db, storage, queue })
  ]);

  const codes = [res1.statusCode, res2.statusCode].sort();
  assert.equal(codes[0], 202, "Một request phải được chấp nhận (202)");
  assert.equal(codes[1], 409, "Request còn lại phải bị từ chối 409 TEXTBOOK_ALREADY_INDEXING");

  // Đợi job chạy xong
  await new Promise(r => setTimeout(r, 600));

  // 2. Test Stale indexing recovery
  // Giả lập server crash: DB lưu index_status = 'indexing' nhưng không có lock hay reservation nào
  db.updateTextbookIndexStatus(tb.id, "indexing");
  assert.equal(db.getTextbook(tb.id).index_status, "indexing");

  const staleReq = mockRequest("POST", {}, `/api/teacher/textbooks/${tb.id}/index`);
  const staleRes = mockResponse();
  await handleTeacherApi(staleReq, staleRes, `/api/teacher/textbooks/${tb.id}/index`, {}, { db, storage, queue });
  assert.equal(staleRes.statusCode, 202, "Stale indexing phải tự phục hồi và chấp nhận job mới (202)");

  // Đợi job nền hoàn tất trước khi đóng CSDL để tránh unhandled rejection
  for (let i = 0; i < 40; i++) {
    await new Promise(r => setTimeout(r, 50));
    const stat = db.getTextbook(tb.id);
    if (stat && stat.index_status === "indexed") break;
  }

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 16. Safe physical file cleanup on delete
test("Phase 3.1 - Safe physical file cleanup on deleteTextbook", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_cleanup_"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"), { storage });

  // Lưu file trong storage
  const pdfBuffer = await createSyntheticPdf(["Trang 1 sach"]);
  const saved = storage.saveTextbookFile("test_del.pdf", pdfBuffer);
  assert.equal(fs.existsSync(saved.absolutePath), true);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 1,
    subject: "Toán",
    title: "Toán 1 Xóa",
    pdfPath: saved.absolutePath,
    indexStatus: "uploaded"
  });

  // Tạo thư mục ảnh giả lập trong storage
  const pageDir = storage.getTextbookPagesDir(tb.id);
  fs.writeFileSync(path.join(pageDir, "page_1.png"), Buffer.from("fake png"));
  assert.equal(fs.existsSync(pageDir), true);

  // Xóa textbook qua db.deleteTextbook
  db.deleteTextbook(tb.id);

  assert.equal(db.getTextbook(tb.id), null);
  assert.equal(fs.existsSync(saved.absolutePath), false, "File PDF trong storage phải bị xóa");
  assert.equal(fs.existsSync(pageDir), false, "Thư mục ảnh trang phải bị xóa");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// ============================================================
// PHASE 3.2 REGRESSION TESTS
// ============================================================

// 17. Queued Reservation Leak & Cancel
test("Phase 3.2 - Queued reservation leak: cancel queued job releases reservation and allows retry 202", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_leak_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  // maxCpuJobs = 1: job 1 blocks the queue
  const queue = new JobQueue({ db, maxCpuJobs: 1 });

  const pdfBuf1 = await createSyntheticPdf(["Noi dung sach so 1 de chiem slot CPU dai han."]);
  const pdfPath1 = path.join(tmpDir, "book1.pdf");
  fs.writeFileSync(pdfPath1, pdfBuf1);
  const tb1 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 1,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 1",
    pdfPath: pdfPath1,
    indexStatus: "uploaded"
  });

  const pdfBuf2 = await createSyntheticPdf(["Noi dung sach so 2 dang cho trong hang doi de test cancel."]);
  const pdfPath2 = path.join(tmpDir, "book2.pdf");
  fs.writeFileSync(pdfPath2, pdfBuf2);
  const tb2 = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 2,
    subject: "Tiếng Việt",
    title: "Tiếng Việt 2",
    pdfPath: pdfPath2,
    indexStatus: "uploaded"
  });

  // Tạo mock indexer có job 1 block lâu
  let unblockJob1;
  const job1Blocker = new Promise(resolve => { unblockJob1 = resolve; });
  const mockIndexer = {
    async indexTextbook(id) {
      if (id === tb1.id) {
        await job1Blocker;
        return { status: "indexed" };
      }
      return { status: "indexed" };
    }
  };

  // Khởi chạy job 1 (chiếm slot CPU)
  const req1 = mockRequest("POST", {}, `/api/teacher/textbooks/${tb1.id}/index`);
  const res1 = mockResponse();
  await handleTeacherApi(req1, res1, `/api/teacher/textbooks/${tb1.id}/index`, {}, { db, storage, queue, indexer: mockIndexer });
  assert.equal(res1.statusCode, 202);

  // Khởi chạy job 2 (bị nghẽn trong hàng đợi)
  const req2 = mockRequest("POST", {}, `/api/teacher/textbooks/${tb2.id}/index`);
  const res2 = mockResponse();
  await handleTeacherApi(req2, res2, `/api/teacher/textbooks/${tb2.id}/index`, {}, { db, storage, queue, indexer: mockIndexer });
  assert.equal(res2.statusCode, 202);
  const job2Id = res2.json().jobId;

  // tb2 phải nằm trong reservedIndexJobs khi đang chờ
  assert.equal(reservedIndexJobs.has(tb2.id), true, "tb2 phải được đặt chỗ khi đang xếp hàng");

  // Hủy job 2 khi VẪN ĐANG TRONG HÀNG ĐỢI (taskFn chưa bao giờ chạy)
  const cancelReq = mockRequest("POST", {}, `/api/teacher/jobs/${job2Id}/cancel`);
  const cancelRes = mockResponse();
  await handleTeacherApi(cancelReq, cancelRes, `/api/teacher/jobs/${job2Id}/cancel`, {}, { db, storage, queue });
  assert.equal(cancelRes.statusCode, 200);

  // Chờ ngắn để promise resolve
  await new Promise(r => setTimeout(r, 50));

  // Kiểm tra: reservedIndexJobs KHÔNG được rò rỉ!
  assert.equal(reservedIndexJobs.has(tb2.id), false, "Cancel queued job phải lập tức giải phóng reservedIndexJobs");

  // Retry POST /index cho tb2 phải thành công 202 (không bị 409)
  const retryReq = mockRequest("POST", {}, `/api/teacher/textbooks/${tb2.id}/index`);
  const retryRes = mockResponse();
  await handleTeacherApi(retryReq, retryRes, `/api/teacher/textbooks/${tb2.id}/index`, {}, { db, storage, queue, indexer: mockIndexer });
  assert.equal(retryRes.statusCode, 202, "Retry lập chỉ mục sau khi hủy queue phải trả về 202 không bị khóa 409");

  // Giải phóng job 1 và dọn dẹp
  unblockJob1();
  const j1Id = res1.json().jobId;
  const j2RetryId = retryRes.json().jobId;
  for (let i = 0; i < 40; i++) {
    await new Promise(r => setTimeout(r, 50));
    const j1 = db.getJob(j1Id);
    const j2 = db.getJob(j2RetryId);
    if (j1 && (j1.status === "completed" || j1.status === "failed") &&
        j2 && (j2.status === "completed" || j2.status === "failed")) {
      break;
    }
  }
  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 18. Final DB QA failure rollback inside transaction
test("Phase 3.2 - Final QA failure transaction rollback: giữ nguyên old DB pages và OLD_STABLE_MARKER FTS", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_qa_rollback_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // 1. Index ban đầu ổn định có OLD_STABLE_MARKER
  const initialPdf = await createSyntheticPdf([
    "OLD_STABLE_MARKER: Bai hoc so 1 cu rat on dinh va chuan muc.",
    "OLD_STABLE_MARKER: Bai hoc so 2 tiep tuc duy tri noi dung cu."
  ]);
  const pdfPath = path.join(tmpDir, "stable.pdf");
  fs.writeFileSync(pdfPath, initialPdf);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 5,
    subject: "Lịch sử",
    title: "Lịch sử 5",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });
  const firstIndexRes = await indexer.indexTextbook(tb.id);
  assert.equal(firstIndexRes.status, "indexed");

  // Xác minh DB và FTS có OLD_STABLE_MARKER
  const oldPages = db.getTextbookPages(tb.id);
  assert.equal(oldPages.length, 2);
  assert.ok(oldPages[0].searchable_text.includes("OLD_STABLE_MARKER"));

  const ftsMatchBefore = db.searchTextbookPagesFts(tb.id, "OLD_STABLE_MARKER");
  assert.equal(ftsMatchBefore.length, 2, "FTS phải chứa 2 trang có OLD_STABLE_MARKER");

  // 2. Mock validateBeforeCommit để cố tình thất bại QA cuối trong transaction
  const newPdf = await createSyntheticPdf([
    "NEW_UNSTABLE_DATA: Trang moi 1 voi du ky tu hop le de qua preliminary QA.",
    "NEW_UNSTABLE_DATA: Trang moi 2 voi du ky tu hop le de qua preliminary QA."
  ]);
  fs.writeFileSync(pdfPath, newPdf);

  const origValidate = TextbookIndexQA.validate;
  TextbookIndexQA.validate = () => {
    return {
      isValid: false,
      fatalErrors: [{ code: "SIMULATED_FINAL_QA_FAIL", message: "Mô phỏng lỗi QA trong transaction trước commit" }],
      warnings: []
    };
  };

  try {
    await assert.rejects(async () => {
      await indexer.indexTextbook(tb.id);
    }, (err) => {
      assert.ok(err.code === "SIMULATED_FINAL_QA_FAIL" || err.message.includes("Final QA thất bại") || err.code === "INDEX_QA_FAILED");
      return true;
    });
  } finally {
    TextbookIndexQA.validate = origValidate;
  }

  // 3. Kiểm tra DB sau khi rollback: old pages và old FTS KHÔNG bị thay đổi!
  const pagesAfterRollback = db.getTextbookPages(tb.id);
  assert.equal(pagesAfterRollback.length, 2, "Số trang sau rollback phải giữ nguyên 2 trang cũ");
  assert.ok(pagesAfterRollback[0].searchable_text.includes("OLD_STABLE_MARKER"), "Dữ liệu trang cũ phải được bảo tồn");
  assert.equal(pagesAfterRollback[0].searchable_text.includes("NEW_UNSTABLE_DATA"), false, "Dữ liệu mới không được lọt vào DB");

  const ftsAfterRollback = db.searchTextbookPagesFts(tb.id, "OLD_STABLE_MARKER");
  assert.equal(ftsAfterRollback.length, 2, "FTS cũ với OLD_STABLE_MARKER phải được giữ nguyên vẹn");

  const ftsNewQuery = db.searchTextbookPagesFts(tb.id, "NEW_UNSTABLE_DATA");
  assert.equal(ftsNewQuery.length, 0, "FTS không được chứa NEW_UNSTABLE_DATA");

  // Trạng thái textbook vẫn là indexed với index_error ghi nhận reindex thất bại
  const tbAfter = db.getTextbook(tb.id);
  assert.equal(tbAfter.index_status, "indexed");
  assert.ok(tbAfter.index_error.includes("REINDEX_FAILED"));

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 19. Non-destructive page image reindexing
test("Phase 3.2 - Non-destructive image reindexing: bảo tồn ảnh cũ khi fail và dọn ảnh cũ khi renderImages=false", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_img_atomicity_"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"), { storage });

  const pdfBuf = await createSyntheticPdf([
    "Trang 1: Sach Khoa hoc tu nhien lop 6 voi day du thong tin tieu chuan.",
    "Trang 2: Bai hoc ve te bao sinh hoc thuc vat va dong vat pho bien."
  ]);
  const pdfPath = path.join(tmpDir, "khtn6.pdf");
  fs.writeFileSync(pdfPath, pdfBuf);

  const tb = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 6,
    subject: "Khoa học tự nhiên",
    title: "KHTN 6",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });

  // Bước 1: Index lần đầu với renderImages = true
  await indexer.indexTextbook(tb.id, { renderImages: true });
  const finalPagesDir = storage.getTextbookPagesDir(tb.id, false);
  const oldImg1Path = path.join(finalPagesDir, "page_1.png");
  assert.equal(fs.existsSync(oldImg1Path), true, "Ảnh trang 1 phải tồn tại");

  // Ghi đè chữ ký đặc biệt vào file ảnh cũ để theo dõi
  fs.writeFileSync(oldImg1Path, Buffer.from("SPECIAL_OLD_IMAGE_SIGNATURE_12345"));

  // Bước 2: Thử re-index nhưng làm cho QA fail -> xác minh ảnh cũ KHÔNG bị ghi đè hay mất
  const origValidate = TextbookIndexQA.validate;
  TextbookIndexQA.validate = () => {
    return {
      isValid: false,
      fatalErrors: [{ code: "FAIL_QA_ON_PURPOSE", message: "Lỗi cố tình để test rollback ảnh" }],
      warnings: []
    };
  };

  try {
    await assert.rejects(async () => {
      await indexer.indexTextbook(tb.id, { renderImages: true });
    });
  } finally {
    TextbookIndexQA.validate = origValidate;
  }

  // File ảnh cũ vẫn phải giữ nguyên chữ ký
  assert.equal(fs.existsSync(oldImg1Path), true, "File ảnh cũ vẫn phải tồn tại sau rollback");
  const preservedContent = fs.readFileSync(oldImg1Path).toString();
  assert.equal(preservedContent, "SPECIAL_OLD_IMAGE_SIGNATURE_12345", "Nội dung ảnh cũ phải được bảo tồn chính xác");

  // Bước 3: Re-index với renderImages = false thành công -> ảnh cũ trong finalDir phải được dọn dẹp
  await indexer.indexTextbook(tb.id, { renderImages: false });
  assert.equal(fs.existsSync(finalPagesDir), false, "Khi re-index renderImages=false thành công, thư mục ảnh cũ phải bị dọn dẹp");

  // Kiểm tra DB trang có image_path rỗng
  const pagesAfterNoImg = db.getTextbookPages(tb.id);
  assert.equal(pagesAfterNoImg[0].image_path, "");

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 20. Usable text threshold & tiny garbage text
test("Phase 3.2 - QA Usable text threshold: tiny garbage text ('1', '2', '3') -> FATAL NO_USABLE_TEXT", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_garbage_test_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // PDF chứa rác tí hon "1", "2", "3" (đều < 15 ký tự)
  const garbagePdf = await createSyntheticPdf(["1", "2", "3"]);
  const pdfPath = path.join(tmpDir, "garbage.pdf");
  fs.writeFileSync(pdfPath, garbagePdf);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 1,
    subject: "Âm nhạc",
    title: "Âm nhạc 1 Rác",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  const indexer = new TextbookIndexer({ db, storage });

  await assert.rejects(async () => {
    await indexer.indexTextbook(tb.id);
  }, (err) => {
    assert.equal(err.code, "NO_USABLE_TEXT");
    return true;
  });

  const tbAfter = db.getTextbook(tb.id);
  assert.equal(tbAfter.index_status, "error", "Trạng thái không được thành indexed khi toàn chữ rác");
  assert.ok(tbAfter.index_error.includes("NO_USABLE_TEXT"));

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 21. OCR provenance & confidence threshold
test("Phase 3.2 - OCR provenance & confidence threshold (0.70): ghi nhận metadata và warning LOW_OCR_CONFIDENCE", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "tb_ocr_conf_"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));

  // PDF trang rỗng để ép OCR
  const emptyPdf = await createSyntheticPdf([""]);
  const pdfPath = path.join(tmpDir, "ocr_test.pdf");
  fs.writeFileSync(pdfPath, emptyPdf);

  const tb = db.createTextbook({
    bookSeriesId: "ket-noi-tri-thuc",
    grade: 2,
    subject: "Mỹ thuật",
    title: "Mỹ thuật 2 OCR",
    pdfPath: pdfPath,
    indexStatus: "uploaded"
  });

  // Mock OCR provider trả về văn bản với confidence 0.55 (< 0.70)
  const mockLowConfOcr = {
    async recognize() {
      return {
        text: "Trang my thuat 2 duoc nhan dang boi OCR kem do tin cay thap.",
        confidence: 0.55
      };
    }
  };

  const indexer = new TextbookIndexer({ db, storage });
  const indexRes = await indexer.indexTextbook(tb.id, { ocrProvider: mockLowConfOcr });

  assert.equal(indexRes.status, "indexed");
  const pages = db.getTextbookPages(tb.id);
  assert.equal(pages.length, 1);

  const meta = JSON.parse(pages[0].metadata_json);
  assert.equal(meta.ocrUsed, true);
  assert.equal(meta.ocrConfidence, 0.55);
  assert.equal(meta.ocrNeedsReview, true);
  assert.equal(meta.needsReview, true);
  assert.ok(meta.warnings.includes("LOW_OCR_CONFIDENCE"));

  db.close();
  fs.rmSync(tmpDir, { recursive: true, force: true });
});

// 22. Safe path containment against path prefix attack
test("Phase 3.2 - Safe path containment: isPathInside ngăn chặn prefix attack và deleteTextbook chỉ xóa trong root", () => {
  const tmpBase = fs.mkdtempSync(path.join(os.tmpdir(), "safe_path_"));
  const realStorageDir = path.join(tmpBase, "storage");
  const evilSiblingDir = path.join(tmpBase, "storage-evil");
  fs.mkdirSync(realStorageDir, { recursive: true });
  fs.mkdirSync(evilSiblingDir, { recursive: true });

  const insideFile = path.join(realStorageDir, "legit.pdf");
  const outsideFile = path.join(evilSiblingDir, "evil.pdf");
  fs.writeFileSync(insideFile, "legit");
  fs.writeFileSync(outsideFile, "evil");

  // 1. isPathInside test
  assert.equal(isPathInside(realStorageDir, insideFile), true);
  assert.equal(isPathInside(realStorageDir, outsideFile), false, "storage-evil không được coi là inside storage");
  assert.equal(isPathInside(realStorageDir, path.join(realStorageDir, "..", "storage-evil", "evil.pdf")), false);

  // 2. deleteTextbook test: không xóa file ngoài storage root
  const storage = new TeacherStorage(realStorageDir);
  const db = new TeacherDatabase(path.join(realStorageDir, "test.db"), { storage });

  const tb = db.createTextbook({
    bookSeriesId: "canh-dieu",
    grade: 7,
    subject: "Tin học",
    title: "Tin học 7",
    pdfPath: outsideFile, // Tệp nằm ở storage-evil!
    indexStatus: "uploaded"
  });

  db.deleteTextbook(tb.id);

  // evil.pdf KHÔNG được bị xóa!
  assert.equal(fs.existsSync(outsideFile), true, "File nằm ngoài storage root tuyệt đối không bị xóa");

  db.close();
  fs.rmSync(tmpBase, { recursive: true, force: true });
});
