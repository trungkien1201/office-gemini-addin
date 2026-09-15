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
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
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
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 1, rawText: "Trang 1 hop le" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 2, rawText: "Trang 2 hop le" });
  db.addTextbookPage({ textbookId: tb.id, pageNumber: 3, rawText: "Trang 3 hop le" });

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
  const pdfBuf = await createSyntheticPdf(["Toan 3 bai 1", "Toan 3 bai 2"]);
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

  // 3. Kiểm tra availability SAU KHI INDEX: ready phải bằng true!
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
