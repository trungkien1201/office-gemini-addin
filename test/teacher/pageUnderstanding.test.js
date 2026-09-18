"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");
const crypto = require("crypto");
const { PDFDocument, StandardFonts, rgb } = require("pdf-lib");
const { TeacherDatabase } = require("../../src/teacher/db");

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
const {
  PageUnderstandingV1Schema,
  validatePageUnderstanding,
  createFallbackPageUnderstanding
} = require("../../src/teacher/understanding/pageUnderstandingSchema");
const {
  LessonEvidencePackV1Schema,
  validateLessonEvidencePack,
  computeCorpusHash
} = require("../../src/teacher/evidence/evidenceSchema");
const { evaluateVisualRouting } = require("../../src/teacher/understanding/visualRouter");
const { generatePageUnderstanding } = require("../../src/teacher/understanding/pageUnderstandingService");
const { buildLessonEvidencePack } = require("../../src/teacher/evidence/lessonEvidencePackBuilder");
const { verifyDeterministicGrounding, verifyLlmGrounding } = require("../../src/teacher/evidence/groundingVerifier");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const { TeacherStorage } = require("../../src/teacher/storage");
const { JobQueue } = require("../../src/teacher/jobQueue");
const { TextbookIndexer } = require("../../src/teacher/textbooks/textbookIndexer");
const { GeminiVisionOcrProvider, getProductionTextbookOcrProvider } = require("../../src/teacher/textbooks/providers/geminiVisionOcrProvider");
const { buildGroundedLessonSourceContext } = require("../../src/teacher/lesson-plan/lessonPlanContextBuilder");
const { validateSourceReferences } = require("../../src/teacher/lesson-plan/sourceReferenceValidator");
const { validateLessonPlan } = require("../../src/teacher/lesson-plan/lessonPlanQa");
const { LessonPlanV1Schema } = require("../../src/teacher/lesson-plan/lessonPlanSchema");
const { generateLessonPlan } = require("../../src/teacher/lesson-plan/lessonPlanGenerator");
const { hasOcrProvider } = require("../../src/teacher/textbooks/textbookOcr");
const { getTextbookStatusPresentation } = require("../../teacher/teacher");

function createTempDb() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher-understanding-test-"));
  const storage = new TeacherStorage(tmpDir);
  const dbPath = path.join(tmpDir, "test.sqlite");
  const db = new TeacherDatabase(dbPath, { storage });
  return { db, storage, tmpDir, dbPath };
}

test("PageUnderstandingV1Schema validates structured page understanding with visualRefs and provenance", () => {
  const valid = {
    schemaVersion: "v1",
    pageNumber: 12,
    printedPageNumber: 10,
    textbookId: "tb_test_1",
    textbookIndexRevision: 2,
    extractionMethod: "vision",
    hasVisualTriggers: true,
    visualRoutingReason: "exercise_illustrations",
    nativeTextAvailable: true,
    ocrUsed: false,
    visionUsed: true,
    model: "ag/gemini-3.8-flash-high",
    needsReview: false,
    warnings: [],
    headings: [
      { text: "Bài 1: Làm quen với máy tính", level: 1, sectionType: "lesson_title" }
    ],
    contentBlocks: [
      { id: "b1", type: "paragraph", text: "Máy tính gồm có bốn bộ phận chính." }
    ],
    exercises: [
      {
        id: "ex1",
        label: "Bài 1",
        prompt: "Quan sát tranh và nối tên bộ phận máy tính tương ứng.",
        subQuestions: ["Màn hình", "Thân máy"],
        visualDependency: true,
        visualRefs: ["vis1"]
      }
    ],
    visualElements: [
      {
        id: "vis1",
        type: "illustration",
        description: "Hình vẽ máy tính để bàn với 4 bộ phận chú thích",
        labels: ["Màn hình", "Bàn phím", "Chuột", "Thân máy"],
        pedagogicalRole: "exercise_target",
        bbox: { x: 50, y: 100, width: 400, height: 300 },
        confidence: 0.95
      }
    ]
  };

  const res = validatePageUnderstanding(valid);
  assert.equal(res.success, true);
  assert.equal(res.data.pageNumber, 12);
  assert.equal(res.data.exercises[0].visualDependency, true);
  assert.deepEqual(res.data.exercises[0].visualRefs, ["vis1"]);
  assert.equal(res.data.visualElements[0].bbox.width, 400);
});

test("PageUnderstandingV1Schema rejects invalid page number or missing required blocks", () => {
  const invalid = {
    schemaVersion: "v1",
    pageNumber: -1,
    extractionMethod: "unknown_method"
  };

  const res = validatePageUnderstanding(invalid);
  assert.equal(res.success, false);
  assert.ok(res.errors.length > 0);
});

test("createFallbackPageUnderstanding produces valid PageUnderstandingV1 from text", () => {
  const fallback = createFallbackPageUnderstanding(5, {
    text: "Nội dung bài học khởi động.",
    printedPageNumber: 3
  });

  assert.equal(fallback.schemaVersion, "v1");
  assert.equal(fallback.pageNumber, 5);
  assert.equal(fallback.printedPageNumber, 3);
  assert.equal(fallback.contentBlocks.length, 1);
  assert.equal(fallback.contentBlocks[0].text, "Nội dung bài học khởi động.");
  assert.equal(validatePageUnderstanding(fallback).success, true);
});

test("LessonEvidencePackV1Schema validates structured evidence pack", () => {
  const pack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: "tb_tin_3",
      catalogLessonId: "lesson_1",
      subject: "Tin học",
      grade: 3,
      bookSeriesId: "ket-noi-tri-thuc",
      title: "Bài 1: Thông tin và quyết định",
      lessonPart: "Tiết 1"
    },
    pageRange: { startPage: 5, endPage: 7 },
    pages: [
      {
        pageNumber: 5,
        printedPageNumber: 3,
        understandingVersion: "v1",
        headings: ["Khởi động"],
        textSummary: "Giới thiệu thông tin giác quan"
      }
    ],
    verifiedExercises: [
      {
        id: "ex_1",
        pageNumber: 6,
        label: "Bài 1",
        prompt: "Dựa vào hình ảnh, hãy cho biết đèn tín hiệu màu đỏ có ý nghĩa gì.",
        subQuestions: [],
        hasVisual: true,
        visualRefs: ["vis_1"]
      }
    ],
    verifiedReadings: [
      {
        id: "read_1",
        pageNumber: 5,
        type: "paragraph",
        text: "Mỗi ngày chúng ta tiếp nhận rất nhiều thông tin."
      }
    ],
    verifiedVisuals: [
      {
        id: "vis_1",
        pageNumber: 6,
        type: "illustration",
        description: "Đèn giao thông ngã tư",
        pedagogicalRole: "exercise_target",
        labels: ["Đỏ", "Vàng", "Xanh"]
      }
    ],
    corpusHash: "temp_hash"
  };

  const hash = computeCorpusHash(pack);
  pack.corpusHash = hash;

  const res = validateLessonEvidencePack(pack);
  assert.equal(res.success, true);
  assert.equal(res.data.corpusHash, hash);
});

test("LessonEvidencePackV1Schema rejects when endPage < startPage", () => {
  const invalid = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: "tb_1",
      catalogLessonId: "l_1",
      subject: "Toán",
      grade: 3,
      title: "Bài 1"
    },
    pageRange: { startPage: 10, endPage: 5 },
    corpusHash: "abc"
  };

  const res = validateLessonEvidencePack(invalid);
  assert.equal(res.success, false);
});

test("Database migration v10: persists, queries, and tracks textbook_index_revision", () => {
  const { db, tmpDir } = createTempDb();

  try {
    const verRow = db.db.prepare("PRAGMA user_version").get();
    assert.equal(verRow.user_version, 10);

    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3 - Kết nối",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });
    assert.equal(tb.understanding_status, "pending");

    const understandingData = {
      textbookId: tb.id,
      pageNumber: 10,
      textbookIndexRevision: 0,
      understandingVersion: "v1",
      hasVisualElements: true,
      visualRoutingReason: "contains_exercise_diagram",
      model: "ag/gemini-3.8-flash-high",
      understanding: {
        schemaVersion: "v1",
        pageNumber: 10,
        extractionMethod: "vision",
        headings: [{ text: "Khám phá", level: 1, sectionType: "activity_heading" }],
        contentBlocks: [{ id: "b1", type: "paragraph", text: "Nội dung khám phá kiến thức" }],
        exercises: [{ id: "ex1", label: "Bài 1", prompt: "Quan sát tranh", subQuestions: [], visualDependency: true, visualRefs: ["v1"] }],
        visualElements: [{ id: "v1", type: "diagram", description: "Sơ đồ máy tính", pedagogicalRole: "exercise_target", labels: [] }]
      }
    };

    const saved = db.upsertPageUnderstanding(understandingData);
    assert.equal(saved.textbook_id, tb.id);
    assert.equal(saved.page_number, 10);
    assert.equal(saved.textbook_index_revision, 0);
    assert.equal(saved.has_visual_elements, true);

    const fetched = db.getPageUnderstanding(tb.id, 10);
    assert.ok(fetched);
    assert.equal(fetched.understanding.pageNumber, 10);
    assert.equal(fetched.isStale, false);

    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: 11,
      textbookIndexRevision: 0,
      understanding: { schemaVersion: "v1", pageNumber: 11 }
    });
    const range = db.getPageUnderstandings(tb.id, 10, 11);
    assert.equal(range.length, 2);

    const updatedTb = db.updateTextbookUnderstandingStatus(tb.id, "completed");
    assert.equal(updatedTb.understanding_status, "completed");

    db.deletePageUnderstandings(tb.id);
    const afterDelete = db.getPageUnderstandings(tb.id);
    assert.equal(afterDelete.length, 0);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 1 & 2: Scanned PDF + Production OCR provider and Scanned PDF without OCR
test("Regression 1 & 2: Production OCR provider mock wiring and SCANNED_PDF_OCR_UNAVAILABLE error", async () => {
  const ocrProvider = new GeminiVisionOcrProvider();
  const mockRes = await ocrProvider.recognize("dummy.png", {
    mockAiResponse: {
      text: "Văn bản bài học đọc từ ảnh scan",
      confidence: 0.94,
      needsReview: false
    }
  });

  assert.equal(mockRes.text, "Văn bản bài học đọc từ ảnh scan");
  assert.equal(mockRes.confidence, 0.94);

  // Scanned PDF without usable text and without OCR provider
  const { db, tmpDir } = createTempDb();
  try {
    const scanPdfPath = path.join(tmpDir, "scan.pdf");
    const scanBytes = await createSyntheticPdf(["", ""]);
    fs.writeFileSync(scanPdfPath, scanBytes);

    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tiếng Việt",
      title: "Tiếng Việt 3 Scan",
      index_status: "uploaded",
      pdf_path: scanPdfPath
    });

    const indexer = new TextbookIndexer({ db });
    await assert.rejects(
      async () => {
        await indexer.indexTextbook(tb.id, {
          ocrProvider: null
        });
      },
      (err) => {
        assert.ok(err.code === "SCANNED_PDF_OCR_UNAVAILABLE" || err.code === "NO_USABLE_TEXT" || err.message.includes("PDF scan"));
        return true;
      }
    );
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 3: Image-only page -> Vision routed
test("Regression 3: image-only page routes to Vision in fast mode", () => {
  const res = evaluateVisualRouting("", {
    hasImages: true,
    mode: "fast"
  });

  assert.equal(res.useVision, true);
  assert.ok(res.triggers.includes("image_only_page"));
  assert.notEqual(res.reason, "no_visual_triggers");
});

// Regression 4: Visual exercise links visualRefs
test("Regression 4: generatePageUnderstanding preserves visualRefs linking exercises to images", async () => {
  const mockVision = JSON.stringify({
    schemaVersion: "v1",
    pageNumber: 20,
    headings: [{ text: "Bài 2: Làm quen với tranh vẽ", level: 1, sectionType: "lesson_title" }],
    contentBlocks: [{ id: "b1", type: "paragraph", text: "Nội dung bài học" }],
    exercises: [
      {
        id: "ex_2",
        label: "Bài 2",
        prompt: "Quan sát các hình dưới đây và đọc tên đồ vật:",
        subQuestions: [],
        visualDependency: true,
        visualRefs: ["vis_kính", "vis_cây", "vis_kìm", "vis_kéo"]
      }
    ],
    visualElements: [
      { id: "vis_kính", type: "illustration", description: "Chiếc kính đeo mắt", pedagogicalRole: "exercise_target", labels: ["Kính"] },
      { id: "vis_cây", type: "illustration", description: "Cái cây xanh", pedagogicalRole: "exercise_target", labels: ["Cây"] },
      { id: "vis_kìm", type: "illustration", description: "Cái kìm cơ khí", pedagogicalRole: "exercise_target", labels: ["Kìm"] },
      { id: "vis_kéo", type: "illustration", description: "Cái kéo cắt giấy", pedagogicalRole: "exercise_target", labels: ["Kéo"] }
    ]
  });

  const res = await generatePageUnderstanding({
    pageNumber: 20,
    rawText: "Bài 2. Quan sát tranh và đọc tên: kính, cây, kìm, kéo",
    mockAiResponse: mockVision
  });

  assert.equal(res.schemaVersion, "v1");
  assert.equal(res.exercises[0].visualRefs.length, 4);
  assert.ok(res.exercises[0].visualRefs.includes("vis_kính"));
});

// Regression 5: No-page-text fallback does not TypeError
test("Regression 5: buildLessonEvidencePack does not throw TypeError on page with empty text", () => {
  const { db, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Mĩ thuật",
      title: "Mĩ thuật 3",
      pdf_path: path.join(tmpDir, "mt3.pdf")
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: ""
    });

    const pack = buildLessonEvidencePack(db, {
      textbookId: tb.id,
      catalogLessonId: "lesson_mt1",
      subject: "Mĩ thuật",
      grade: 3,
      title: "Bài 1: Sắc màu em yêu",
      startPage: 1,
      endPage: 1
    });

    assert.equal(pack.schemaVersion, "evidence-v1");
    assert.equal(pack.pages[0].pageNumber, 1);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 6: Evidence pack missing grade -> EVIDENCE_GRADE_MISSING
test("Regression 6: buildLessonEvidencePack throws EVIDENCE_GRADE_MISSING when grade is missing", () => {
  const { db, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Âm nhạc",
      title: "Âm nhạc",
      pdf_path: path.join(tmpDir, "an.pdf")
    });

    // Set grade = 0 in database row so neither textbook nor lessonInfo has a valid grade
    db.db.prepare("UPDATE textbooks SET grade = 0 WHERE id = ?").run(tb.id);

    assert.throws(
      () => {
        buildLessonEvidencePack(db, {
          textbookId: tb.id,
          catalogLessonId: "lesson_1",
          subject: "Âm nhạc",
          title: "Bài 1",
          startPage: 1,
          endPage: 1
        });
      },
      (err) => {
        assert.equal(err.code, "EVIDENCE_GRADE_MISSING");
        return true;
      }
    );
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 7: Evidence pack build failure is not silently ignored
test("Regression 7: buildGroundedLessonSourceContext throws EVIDENCE_PACK_BUILD_FAILED when pack build fails", async () => {
  const { db, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Toán",
      title: "Toán 3",
      index_status: "indexed",
      pdf_path: path.join(tmpDir, "t3.pdf")
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: "Bài 1: Ôn tập các số đến 1000"
    });

    const lessonId = db.addCatalogLesson({
      textbook_id: tb.id,
      textbook_index_revision: 0,
      lesson_number: 1,
      title: "Bài 1",
      start_page: 1,
      end_page: 1
    });

    const sch = db.createSchedule({ week_number: 1 });
    const itemId = db.addScheduleItem(sch.id, {
      subject: "Toán",
      grade: 3,
      lesson_title: "Bài 1",
      matched_lesson_id: lessonId,
      status: "confirmed"
    });

    // When allowLegacyTextGrounding is false, failure throws EVIDENCE_PACK_BUILD_FAILED
    // Simulate error during pack build
    const originalGetUnderstandings = db.getPageUnderstandings;
    db.getPageUnderstandings = () => {
      throw new Error("Simulated disk error during understanding read");
    };

    await assert.rejects(
      async () => {
        await buildGroundedLessonSourceContext(db, itemId, { allowLegacyTextGrounding: false });
      },
      (err) => {
        assert.equal(err.code, "EVIDENCE_PACK_BUILD_FAILED");
        assert.ok(err.diagnostic.includes("Simulated disk error"));
        return true;
      }
    );

    // When allowLegacyTextGrounding is true, failure falls back to evidencePack: null
    const fallbackCtx = await buildGroundedLessonSourceContext(db, itemId, { allowLegacyTextGrounding: true });
    assert.equal(fallbackCtx.evidencePack, null);
    assert.ok(fallbackCtx.sourcePages.length > 0);

    db.getPageUnderstandings = originalGetUnderstandings;
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 8 & 9: Reindex textbook -> previous understanding stale, cannot enter evidence pack
test("Regression 8 & 9: Reindex textbook invalidates understandings and prevents stale records in evidence pack", () => {
  const { db, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });

    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: 1,
      textbookIndexRevision: 0,
      understanding: {
        schemaVersion: "v1",
        pageNumber: 1,
        contentBlocks: [{ id: "b1", type: "paragraph", text: "Văn bản cũ rev 0" }]
      }
    });

    // Simulate textbook reindex: bump index_revision to 1
    db.updateTextbook(tb.id, { index_revision: 1 });

    const staleFetch = db.getPageUnderstanding(tb.id, 1, { includeStale: true });
    assert.ok(staleFetch);
    assert.equal(staleFetch.isStale, true);
    assert.equal(staleFetch.staleReason, "UNDERSTANDING_STALE");

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: "Văn bản mới ở trang 1 sau khi reindex."
    });

    const pack = buildLessonEvidencePack(db, {
      textbookId: tb.id,
      catalogLessonId: "l1",
      subject: "Tin học",
      grade: 3,
      title: "Bài 1",
      startPage: 1,
      endPage: 1
    });

    // Stale understanding rev 0 must NOT be in the pack; fresh text must be used instead
    assert.ok(pack.verifiedReadings.some(r => r.text.includes("Văn bản mới")));
    assert.ok(!pack.verifiedReadings.some(r => r.text.includes("Văn bản cũ")));
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 10: Malformed grounding-verifier response -> REVIEW/failure, never ACCEPT
test("Regression 10: verifyLlmGrounding fails closed on malformed AI response", async () => {
  const pack = {
    lessonIdentity: { title: "Bài 1", grade: 3, subject: "Toán" },
    pageRange: { startPage: 1, endPage: 2 },
    verifiedExercises: [],
    verifiedReadings: [],
    verifiedVisuals: []
  };

  const plan = { activities: [] };

  // 1. Malformed JSON
  const badRes1 = await verifyLlmGrounding(plan, pack, { mockAiResponse: "NOT_VALID_JSON" });
  assert.equal(badRes1.isGrounded, false);
  assert.equal(badRes1.verificationFailed, true);
  assert.equal(badRes1.recommendation, "REVIEW");
  assert.equal(badRes1.code, "GROUNDING_VERIFIER_INVALID_RESPONSE");

  // 2. Missing required schema fields
  const badRes2 = await verifyLlmGrounding(plan, pack, { mockAiResponse: JSON.stringify({ wrongField: 123 }) });
  assert.equal(badRes2.isGrounded, false);
  assert.equal(badRes2.verificationFailed, true);
  assert.equal(badRes2.recommendation, "REVIEW");
});

// Regression 11, 12, 13, 14: Asynchronous /understand with 202, 409 lock, cancellation, partial/completed
test("Regression 11-14: Asynchronous /understand API lifecycle", async () => {
  const { db, storage, tmpDir } = createTempDb();
  const queue = new JobQueue({ db });

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });

    db.updateTextbook(tb.id, { page_count: 5 });

    for (let p = 1; p <= 5; p++) {
      db.addTextbookPage({
        textbookId: tb.id,
        pageNumber: p,
        textContent: `Nội dung bài học trang ${p}.`
      });
    }

    // 1. POST /understand returns 202
    let postStatus = 0;
    let postData = null;
    const req = {
      method: "POST",
      body: { startPage: 1, endPage: 2, mode: "fast" } // partial: 2 of 5
    };
    const res = {
      writeHead(s) { postStatus = s; },
      end(d) { postData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(postStatus, 202);
    assert.equal(postData.ok, true);
    assert.ok(postData.jobId);

    // 2. Duplicate call while running returns 409
    let dupStatus = 0;
    let dupData = null;
    const dupRes = {
      writeHead(s) { dupStatus = s; },
      end(d) { dupData = JSON.parse(d); }
    };
    await handleTeacherApi(req, dupRes, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(dupStatus, 409);
    assert.equal(dupData.code, "TEXTBOOK_UNDERSTANDING_ALREADY_RUNNING");

    // Wait for the background job to finish
    await queue.waitForJob(postData.jobId);

    // 3. Partial understand range leaves status = "partial", not "completed"
    const partialTb = db.getTextbook(tb.id);
    assert.equal(partialTb.understanding_status, "partial");

    // 4. Now run full range (1 to 5)
    let fullStatus = 0;
    let fullData = null;
    const fullReq = { method: "POST", body: { startPage: 1, endPage: 5, mode: "fast" } };
    const fullRes = {
      writeHead(s) { fullStatus = s; },
      end(d) { fullData = JSON.parse(d); }
    };
    await handleTeacherApi(fullReq, fullRes, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(fullStatus, 202);
    await queue.waitForJob(fullData.jobId);

    // Completed because all 5 pages are understood
    const completeTb = db.getTextbook(tb.id);
    assert.equal(completeTb.understanding_status, "completed");
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

// Regression 15: Visual sourceReference validates by evidenceId
test("Regression 15: verifyDeterministicGrounding validates visual references by evidenceId", () => {
  const pack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: "tb1",
      catalogLessonId: "l1",
      subject: "Tin học",
      grade: 3,
      title: "Bài 1: Làm quen với máy tính"
    },
    pageRange: { startPage: 10, endPage: 11 },
    pages: [],
    verifiedExercises: [],
    verifiedReadings: [],
    verifiedVisuals: [
      { id: "vis_p10_1", pageNumber: 10, type: "illustration", description: "Hình vẽ máy tính để bàn" }
    ],
    corpusHash: "hash_vis"
  };

  const validPlan = {
    activities: [
      {
        id: "act-1",
        name: "Quan sát tranh",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 10, sourceType: "visual", evidenceId: "vis_p10_1", evidence: "Hình vẽ máy tính" }
        ]
      }
    ]
  };

  const vRes = verifyDeterministicGrounding(validPlan, pack);
  assert.equal(vRes.isValid, true);

  const invalidPlan = {
    activities: [
      {
        id: "act-1",
        name: "Quan sát tranh",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 10, sourceType: "visual", evidenceId: "vis_non_existent", evidence: "Tranh không tồn tại" }
        ]
      }
    ]
  };

  const invRes = verifyDeterministicGrounding(invalidPlan, pack);
  assert.equal(invRes.isValid, false);
  assert.ok(invRes.fatalErrors.some(e => e.code === "VISUAL_EVIDENCE_NOT_FOUND"));
});

test("API: GET /schedule-items/:id/evidence-pack returns compiled evidence pack", async () => {
  const { db, storage, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 5,
      textContent: "Bài 1. Quan sát tranh màn hình máy tính."
    });

    const lessonId = db.addCatalogLesson({
      textbook_id: tb.id,
      lesson_number: 1,
      title: "Bài 1: Làm quen với máy tính",
      start_page: 5,
      end_page: 5
    });

    const schId = crypto.randomUUID();
    db.createSchedule({ id: schId });
    const itemId = crypto.randomUUID();
    db.addScheduleItem(schId, {
      id: itemId,
      subject: "Tin học",
      grade: 3,
      lesson_title: "Bài 1: Làm quen với máy tính",
      matched_lesson_id: lessonId
    });

    let resStatus = 0;
    let resData = null;
    const req = { method: "GET" };
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/evidence-pack`, {}, { db, storage });
    assert.equal(resStatus, 200);
    assert.equal(resData.success, true);
    assert.ok(resData.evidencePack);
    assert.equal(resData.evidencePack.schemaVersion, "evidence-v1");
    assert.equal(resData.evidencePack.pageRange.startPage, 5);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Full pipeline visual source references validate through LessonPlanV1 and deterministic grounding", () => {
  const pack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: "tb-1",
      catalogLessonId: "cat-1",
      subject: "Tiếng Việt",
      grade: 1,
      bookSeriesId: "ket-noi-tri-thuc",
      title: "Bài 2: c, k"
    },
    pageRange: { startPage: 10, endPage: 10 },
    pages: [{ pageNumber: 10, headings: ["Bài 2: c, k"], textSummary: "Tìm tiếng chứa c, k", warnings: [] }],
    verifiedExercises: [
      { id: "ex_p10_1", pageNumber: 10, label: "Bài 2", prompt: "Tìm và viết tên sự vật bắt đầu bằng c hoặc k", subQuestions: [], hasVisual: true, visualRefs: ["vis_p10_1"] }
    ],
    verifiedReadings: [
      { id: "read_p10_1", pageNumber: 10, type: "paragraph", text: "Tìm và viết tên sự vật bắt đầu bằng c hoặc k trong các hình dưới đây." }
    ],
    verifiedVisuals: [
      { id: "vis_p10_1", pageNumber: 10, type: "illustration", description: "Con cá bơi dưới nước", pedagogicalRole: "exercise_target", labels: ["cá"] }
    ],
    corpusHash: "hash_tv1"
  };

  const candidatePlan = {
    schemaVersion: "lesson-plan-v1",
    identity: {
      subject: "Tiếng Việt",
      grade: 1,
      bookSeriesId: "ket-noi-tri-thuc",
      lessonTitle: "Bài 2: c, k",
      lessonPart: null,
      totalDurationMinutes: 35
    },
    source: {
      textbookId: "tb-1",
      catalogLessonId: "cat-1",
      startPage: 10,
      endPage: 10,
      revision: 0
    },
    requirements: {
      competencies: [
        { id: "OBJ-1", category: "specific", description: "Nhận biết âm c và âm k qua tranh." },
        { id: "OBJ-2", category: "specific", description: "Tìm đúng tên sự vật bắt đầu bằng c, k." }
      ],
      qualities: ["Chăm chỉ học tập."]
    },
    materials: {
      teacher: ["SGK Tiếng Việt 1", "Tranh minh họa"],
      students: ["SGK, vở bài tập"]
    },
    activities: [
      {
        id: "act-1",
        name: "Khám phá và quan sát tranh",
        phase: "Khởi động / Khám phá",
        durationMinutes: 15,
        objectiveIds: ["OBJ-1"],
        teacherActions: "Giáo viên hướng dẫn học sinh quan sát con cá trong tranh.",
        studentActions: "Học sinh quan sát tranh con cá và nêu tên sự vật bắt đầu bằng chữ c.",
        questions: ["Trong tranh vẽ con gì?", "Từ con cá bắt đầu bằng âm gì?"],
        expectedProducts: "Học sinh chỉ vào tranh và nói từ con cá.",
        assessment: "Đánh giá khả năng quan sát và phát âm.",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 10, sourceType: "visual", evidenceId: "vis_p10_1", note: "Hình vẽ con cá làm ngữ liệu cho bài 2" },
          { pdfPage: 10, sourceType: "exercise", evidenceId: "ex_p10_1", note: "Yêu cầu bài 2" }
        ]
      },
      {
        id: "act-2",
        name: "Luyện tập viết chữ",
        phase: "Luyện tập",
        durationMinutes: 15,
        objectiveIds: ["OBJ-2"],
        teacherActions: "Giáo viên hướng dẫn viết.",
        studentActions: "Học sinh viết vào vở.",
        questions: [],
        expectedProducts: "Vở viết chữ c, k sạch đẹp.",
        assessment: "",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 10, sourceType: "text", evidence: "Tìm và viết tên sự vật bắt đầu bằng c hoặc k" }
        ]
      },
      {
        id: "act-3",
        name: "Vận dụng và củng cố",
        phase: "Vận dụng",
        durationMinutes: 5,
        objectiveIds: ["OBJ-1"],
        teacherActions: "Giáo viên tổng kết bài học.",
        studentActions: "Học sinh lắng nghe và ghi nhớ.",
        questions: [],
        expectedProducts: "",
        assessment: "",
        isAiSupplemented: true,
        sourceReferences: []
      }
    ]
  };

  // 1. Zod parse validates without stripping sourceType or evidenceId
  const parsed = LessonPlanV1Schema.parse(candidatePlan);
  assert.equal(parsed.activities[0].sourceReferences[0].sourceType, "visual");
  assert.equal(parsed.activities[0].sourceReferences[0].evidenceId, "vis_p10_1");
  assert.equal(parsed.activities[0].sourceReferences[1].sourceType, "exercise");
  assert.equal(parsed.activities[0].sourceReferences[1].evidenceId, "ex_p10_1");

  // 2. Source reference validator passes
  const vRefRes = validateSourceReferences(parsed.activities, {}, {
    startPage: 10,
    endPage: 10,
    evidencePack: pack
  });
  assert.equal(vRefRes.isValid, true);
  assert.equal(vRefRes.invalidReferences.length, 0);

  // 3. Deterministic grounding succeeds
  const dRes = verifyDeterministicGrounding(parsed, pack);
  assert.equal(dRes.isValid, true);
  assert.equal(dRes.fatalErrors.length, 0);

  // 4. Invalid reference (pointing to wrong visual ID) fails
  const invalidActivities = [
    {
      id: "act-invalid",
      sourceReferences: [
        { pdfPage: 10, sourceType: "visual", evidenceId: "vis_unknown", note: "Tranh không có" }
      ]
    }
  ];
  const invalidVRefRes = validateSourceReferences(invalidActivities, {}, {
    startPage: 10,
    endPage: 10,
    evidencePack: pack
  });
  assert.equal(invalidVRefRes.isValid, false);
  assert.ok(invalidVRefRes.invalidReferences.some(e => e.code === "VISUAL_EVIDENCE_NOT_FOUND"));
});

test("PageUnderstanding: Dangling visualRefs trigger needsReview: true and VISUAL_REF_NOT_FOUND", async () => {
  const mockAi = JSON.stringify({
    headings: [{ text: "Bài 1", level: 1, sectionType: "lesson_title" }],
    contentBlocks: [{ id: "b1", type: "paragraph", text: "Nội dung bài học" }],
    exercises: [
      {
        id: "ex_1",
        label: "Bài 1",
        prompt: "Quan sát hình dưới đây",
        subQuestions: [],
        visualDependency: true,
        visualRefs: ["vis_ghost_999"]
      }
    ],
    visualElements: [
      {
        id: "vis_real_1",
        type: "illustration",
        description: "Hình vẽ quả táo",
        labels: ["Táo"],
        pedagogicalRole: "exercise_target"
      }
    ]
  });

  const res = await generatePageUnderstanding({
    pageNumber: 1,
    rawText: "Bài 1 Quan sát hình dưới đây",
    mockAiResponse: mockAi,
    routing: { useVision: true, reason: "visual_observation" }
  });

  assert.equal(res.needsReview, true);
  assert.ok(res.warnings.includes("VISUAL_REF_NOT_FOUND"));
});

test("PageUnderstanding: Vision failure modes fail safely with needsReview: true", async () => {
  // Mode 1: No image source available
  const noImageRes = await generatePageUnderstanding({
    pageNumber: 1,
    rawText: "Bài 1 Quan sát hình",
    routing: { useVision: true, reason: "visual_observation" }
  });
  assert.equal(noImageRes.needsReview, true);
  assert.ok(noImageRes.warnings.includes("VISION_IMAGE_UNAVAILABLE"));

  // Mode 2: AI call throws
  const failingAiClient = {
    resolveRuntime: () => ({ provider: "9router", model: "ag/gemini-3.8-flash-high" }),
    callAi: async () => { throw new Error("Connection timed out to vision model"); }
  };
  const callFailedRes = await generatePageUnderstanding({
    pageNumber: 1,
    rawText: "Bài 1 Quan sát hình",
    routing: { useVision: true, reason: "visual_observation" },
    pageImageBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    aiClient: failingAiClient
  });
  assert.equal(callFailedRes.needsReview, true);
  assert.ok(callFailedRes.warnings.includes("VISION_CALL_FAILED"));

  // Mode 3: Malformed AI output
  const invalidOutputClient = {
    resolveRuntime: () => ({ provider: "9router", model: "ag/gemini-3.8-flash-high" }),
    callAi: async () => "Xin chào, tôi là AI và tôi không trả về JSON."
  };
  const outputInvalidRes = await generatePageUnderstanding({
    pageNumber: 1,
    rawText: "Bài 1 Quan sát hình",
    routing: { useVision: true, reason: "visual_observation" },
    pageImageBase64: "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
    aiClient: invalidOutputClient
  });
  assert.equal(outputInvalidRes.needsReview, true);
  assert.ok(outputInvalidRes.warnings.includes("VISION_OUTPUT_INVALID"));
});

test("Quality-aware understanding completion status sets review when failures occur", async () => {
  const { db, storage, tmpDir } = createTempDb();
  const queue = new JobQueue({ db });

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 2,
      subject: "Toán",
      title: "Toán 2",
      pdf_path: path.join(tmpDir, "toan2.pdf"),
      page_count: 2
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: "Bài 1 quan sát hình vẽ"
    });
    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 2,
      textContent: "Bài 2 quan sát tranh"
    });

    // Run understand with mock producing invalid output on page 2
    const req = {
      method: "POST",
      body: {
        mockAiResponse: (prompt) => {
          if (prompt.includes("trang sách giáo khoa số 2")) {
            return "MALFORMED_OUTPUT";
          }
          return JSON.stringify({
            headings: [{ text: "Bài 1", level: 1, sectionType: "lesson_title" }],
            contentBlocks: [{ id: "b1", type: "paragraph", text: "Nội dung" }],
            exercises: [],
            visualElements: []
          });
        }
      }
    };

    let resStatus = 0;
    let resData = null;
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(resStatus, 202);

    // Wait for understand job to finish
    await queue.waitForJob(resData.jobId, 5000);

    const updatedTb = db.getTextbook(tb.id);
    // Quality-aware: because page 2 has VISION_OUTPUT_INVALID / needsReview, status becomes review
    assert.equal(updatedTb.understanding_status, "review");
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Understanding cancel lock race: 409 during flight, 202 after settled", async () => {
  const { db, storage, tmpDir } = createTempDb();
  const queue = new JobQueue({ db });

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "tin3.pdf"),
      page_count: 1
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: "Trang 1"
    });

    let resolveSlowAi = null;
    const slowAiPromise = new Promise((resolve) => { resolveSlowAi = resolve; });

    const req1 = {
      method: "POST",
      body: {
        mockAiResponse: () => slowAiPromise
      }
    };

    let resStatus1 = 0;
    let resData1 = null;
    const res1 = {
      writeHead(s) { resStatus1 = s; },
      end(d) { resData1 = JSON.parse(d); }
    };

    await handleTeacherApi(req1, res1, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(resStatus1, 202);

    // Cancel the job while in flight
    queue.cancelJob(resData1.jobId);

    // Immediate second POST while slow AI is still in flight -> must receive 409
    let resStatus2 = 0;
    let resData2 = null;
    const res2 = {
      writeHead(s) { resStatus2 = s; },
      end(d) { resData2 = JSON.parse(d); }
    };
    await handleTeacherApi({ method: "POST", body: {} }, res2, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(resStatus2, 409);
    assert.equal(resData2.code, "TEXTBOOK_UNDERSTANDING_ALREADY_RUNNING");

    // Let the in-flight job settle
    resolveSlowAi("{\"headings\":[],\"contentBlocks\":[],\"exercises\":[],\"visualElements\":[]}");
    await queue.waitForJob(resData1.jobId, 5000);

    // Once settled, lock is released -> subsequent POST succeeds with 202
    let resStatus3 = 0;
    let resData3 = null;
    const res3 = {
      writeHead(s) { resStatus3 = s; },
      end(d) { resData3 = JSON.parse(d); }
    };
    await handleTeacherApi({ method: "POST", body: { mockAiResponse: "{}" } }, res3, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(resStatus3, 202);
    await queue.waitForJob(resData3.jobId, 5000);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("OCR confidence returns null and hasOcrProvider calls isAvailable()", async () => {
  const provider = new GeminiVisionOcrProvider({
    isAvailable: () => true
  });
  assert.equal(provider.isAvailable(), true);
  assert.equal(hasOcrProvider({ ocrProvider: provider }), true);

  const unavailableProvider = new GeminiVisionOcrProvider({
    isAvailable: () => false
  });
  assert.equal(unavailableProvider.isAvailable(), false);
  assert.equal(hasOcrProvider({ ocrProvider: unavailableProvider }), false);

  // Recognition returns confidence: null without fabrication
  const ocrResult = await provider.recognize("dummy.png", {
    mockAiResponse: "Chữ nhận diện được"
  });
  assert.equal(ocrResult.text, "Chữ nhận diện được");
  assert.equal(ocrResult.confidence, null);
});

test("UI Status Presentation and availability badge reflect understanding status", async () => {
  assert.equal(getTextbookStatusPresentation("indexed", "understanding").label, "🖼 Đang hiểu hình ảnh");
  assert.equal(getTextbookStatusPresentation("indexed", "review").label, "⚠️ Cần kiểm tra");
  assert.equal(getTextbookStatusPresentation("indexed", "completed").label, "🧠 Đã hiểu SGK");
  assert.equal(getTextbookStatusPresentation("indexed", "partial").label, "🧩 Hiểu một phần");

  const { db, storage, tmpDir } = createTempDb();
  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });
    db.updateTextbookIndexStatus(tb.id, "indexed");
    db.updateTextbookUnderstandingStatus(tb.id, "review");

    const schId = crypto.randomUUID();
    db.createSchedule({ id: schId });
    db.addScheduleItem(schId, {
      subject: "Tin học",
      grade: 3,
      lesson_title: "Bài 1"
    });

    let resStatus = 0;
    let resData = null;
    const req = { method: "GET" };
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/schedules/${schId}/availability`, {}, { db, storage });
    assert.equal(resStatus, 200);
    assert.equal(resData.items[0].textbook.understandingStatus, "review");
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Visual routing does not force Vision for sparse page when images are not present", () => {
  const result = evaluateVisualRouting("Lời nói đầu của sách giáo khoa.", {
    hasImages: false,
    imageAvailable: true,
    pageNumber: 2
  });
  assert.equal(result.useVision, false);
});

test("Real elementary visual exercise: Bài 2 Tìm và viết tên sự vật bắt đầu bằng c hoặc k", async () => {
  const mockAiUnderstanding = JSON.stringify({
    headings: [
      { text: "Bài 2: c, k", level: 1, sectionType: "lesson_title" }
    ],
    contentBlocks: [
      { id: "b1", type: "paragraph", text: "Bài 2. Tìm và viết tên sự vật bắt đầu bằng c hoặc k trong các hình dưới đây:" }
    ],
    exercises: [
      {
        id: "ex_p15_2",
        label: "Bài 2",
        prompt: "Tìm và viết tên sự vật bắt đầu bằng c hoặc k trong các hình dưới đây",
        subQuestions: ["Hình 1", "Hình 2", "Hình 3"],
        visualDependency: true,
        visualRefs: ["vis_ca", "vis_keo", "vis_kinh"]
      }
    ],
    visualElements: [
      { id: "vis_ca", type: "illustration", description: "Con cá bơi", pedagogicalRole: "exercise_target", labels: ["cá"] },
      { id: "vis_keo", type: "illustration", description: "Cái kéo", pedagogicalRole: "exercise_target", labels: ["kéo"] },
      { id: "vis_kinh", type: "illustration", description: "Cái kính mắt", pedagogicalRole: "exercise_target", labels: ["kính"] }
    ]
  });

  const understanding = await generatePageUnderstanding({
    pageNumber: 15,
    rawText: "Bài 2. Tìm và viết tên sự vật bắt đầu bằng c hoặc k trong các hình dưới đây:",
    mockAiResponse: mockAiUnderstanding,
    routing: { useVision: true, reason: "visual_observation" }
  });

  assert.equal(understanding.exercises[0].visualRefs.length, 3);
  assert.equal(understanding.visualElements.length, 3);
  assert.equal(understanding.needsReview, false);
  assert.equal(understanding.provider, "9router");
});

// ============================================================
// FINAL READINESS & VISION ROUTING REGRESSION TESTS
// ============================================================

test("Requirement 11: Routing integration test through API /understand (Cases A, B, C)", async () => {
  const { db, storage, tmpDir } = createTempDb();
  const queue = new JobQueue({ db });

  try {
    const pdfPath = path.join(tmpDir, "sample.pdf");
    fs.writeFileSync(pdfPath, "mock pdf bytes");

    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 2,
      subject: "Tiếng Việt",
      title: "Tiếng Việt 2",
      pdf_path: pdfPath,
      page_count: 3,
      index_status: "indexed",
      understanding_status: "pending"
    });

    // Case A: Page 1 empty raw text, render source available -> image_only_candidate -> useVision: true
    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 1,
      textContent: ""
    });

    // Case B: Page 2 sparse plain text, no visual keywords -> useVision: false
    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 2,
      textContent: "Lời nói đầu của sách giáo khoa."
    });

    // Case C: Page 3 visual instruction text -> useVision: true
    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 3,
      textContent: "Tìm và viết tên sự vật bắt đầu bằng c hoặc k trong các hình dưới đây."
    });

    const progressMessages = [];
    const origEmit = queue.emit.bind(queue);
    queue.emit = function (event, data) {
      if (data && data.message) {
        progressMessages.push(data.message);
      }
      return origEmit(event, data);
    };

    const req = {
      method: "POST",
      body: {
        mockAiResponse: (prompt) => {
          return JSON.stringify({
            schemaVersion: "v1",
            headings: [{ text: "Bài học", level: 1, sectionType: "lesson_title" }],
            contentBlocks: [{ id: "b1", type: "paragraph", text: "Nội dung" }],
            exercises: [],
            visualElements: []
          });
        }
      }
    };

    let resStatus = 0;
    let resData = null;
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage, queue });
    assert.equal(resStatus, 202);

    await queue.waitForJob(resData.jobId, 5000);

    const u1 = db.getPageUnderstanding(tb.id, 1);
    const u2 = db.getPageUnderstanding(tb.id, 2);
    const u3 = db.getPageUnderstanding(tb.id, 3);

    // Case A: visionUsed = true, reason contains image_only_candidate
    assert.ok(u1);
    assert.equal(u1.understanding.visionUsed, true);
    assert.ok(u1.understanding.visualRoutingReason.includes("image_only_candidate"));

    // Case B: visionUsed = false, reason contains no_visual_triggers
    assert.ok(u2);
    assert.equal(u2.understanding.visionUsed, false);
    assert.equal(u2.understanding.visualRoutingReason, "no_visual_triggers");

    // Case C: visionUsed = true, reason contains visual_observation
    assert.ok(u3);
    assert.equal(u3.understanding.visionUsed, true);
    assert.ok(u3.understanding.visualRoutingReason.includes("visual_observation"));

    // Verify progress routing decision matched stored PageUnderstanding.visionUsed
    const p1Prog = progressMessages.find(m => m.toLowerCase().includes("trang 1"));
    const p2Prog = progressMessages.find(m => m.toLowerCase().includes("trang 2"));
    const p3Prog = progressMessages.find(m => m.toLowerCase().includes("trang 3"));

    assert.ok(p1Prog && p1Prog.includes("cần Vision"), "Progress for page 1 indicates Vision required");
    assert.ok(p2Prog && !p2Prog.includes("cần Vision"), "Progress for page 2 does not request Vision");
    assert.ok(p3Prog && p3Prog.includes("cần Vision"), "Progress for page 3 indicates Vision required");
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Requirement 12: Readiness regression test (pending -> false, completed -> true)", async () => {
  const { db, storage, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Toán",
      title: "Toán 3 - Tập 1",
      index_status: "indexed",
      understanding_status: "pending"
    });

    db.saveSubjectTemplate({
      subject: "Toán",
      gradeScope: "3",
      name: "Mẫu giáo án Toán 3"
    });

    const sch = db.createSchedule({ weekNumber: 1 });
    db.addScheduleItem(sch.id, {
      dayOfWeek: "Hai",
      periodNumber: 1,
      subject: "Toán",
      lessonTitle: "Bài 1: Ôn tập các số đến 1000",
      teacherType: "homeroom"
    });

    // 1. Availability when understanding_status is 'pending': NOT READY
    let resStatus = 0;
    let resData = null;
    const req = { method: "GET" };
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/schedules/${sch.id}/availability`, {}, { db, storage });
    assert.equal(resStatus, 200);
    assert.equal(resData.items[0].textbook.ready, false);
    assert.equal(resData.items[0].isReadyForGeneration, false);
    assert.equal(resData.items[0].textbook.reason, "TEXTBOOK_UNDERSTANDING_PENDING");
    assert.equal(resData.readyForGenerationCount, 0);
    assert.equal(resData.blockedCount, 1);

    // 2. Set understanding_status to 'completed': READY
    db.updateTextbookUnderstandingStatus(tb.id, "completed");

    let resStatus2 = 0;
    let resData2 = null;
    const res2 = {
      writeHead(s) { resStatus2 = s; },
      end(d) { resData2 = JSON.parse(d); }
    };

    await handleTeacherApi(req, res2, `/api/teacher/schedules/${sch.id}/availability`, {}, { db, storage });
    assert.equal(resStatus2, 200);
    assert.equal(resData2.items[0].textbook.ready, true);
    assert.equal(resData2.items[0].isReadyForGeneration, true);
    assert.equal(resData2.items[0].textbook.reason, null);
    assert.equal(resData2.readyForGenerationCount, 1);
    assert.equal(resData2.blockedCount, 0);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Requirement 13: Direct generation regression (pending blocks without AI call, completed proceeds)", async () => {
  const { db, storage, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Toán",
      title: "Toán 3 - Tập 1",
      index_status: "indexed",
      understanding_status: "pending"
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 10,
      textContent: "Bài 5: Bảng nhân 6"
    });

    const lessonId = db.addCatalogLesson({
      textbook_id: tb.id,
      lesson_number: 5,
      title: "Bảng nhân 6",
      start_page: 10,
      end_page: 10,
      status: "confirmed"
    });

    const sch = db.createSchedule({ weekNumber: 1 });
    const itemId = db.addScheduleItem(sch.id, {
      subject: "Toán",
      grade: 3,
      lesson_title: "Bảng nhân 6",
      matched_lesson_id: lessonId,
      status: "confirmed",
      teacher_type: "homeroom"
    });

    let aiCallCount = 0;
    const mockPlanAiResponse = () => {
      aiCallCount++;
      return JSON.stringify({
        requirements: {
          competencies: [
            { id: "OBJ-1", category: "specific", description: "Học thuộc bảng nhân 6" }
          ],
          qualities: ["Chăm chỉ"]
        },
        materials: { teacher: ["Bảng phụ"], students: ["SGK"] },
        activities: [
          {
            id: "act-1",
            phase: "warmup",
            name: "Khởi động",
            durationMinutes: 35,
            objectiveIds: ["OBJ-1"],
            teacherActions: "GV tổ chức trò chơi",
            studentActions: "HS hát và đếm theo nhịp",
            questions: ["6 x 1 = ?"],
            expectedProducts: "Kết quả đúng",
            assessment: "Quan sát",
            sourceReferences: [{ pdfPage: 10, sourceType: "text", evidence: "Bảng nhân 6" }],
            isAiSupplemented: false
          }
        ],
        homework: "Ôn tập bảng nhân 6"
      });
    };

    // 1. Direct POST /schedule-items/:id/generate-plan when understanding is pending
    const req = {
      method: "POST",
      body: { regenerate: true }
    };
    let resStatus = 0;
    let resData = null;
    const res = {
      writeHead(s) { resStatus = s; },
      end(d) { resData = JSON.parse(d); }
    };

    await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/generate-plan`, {}, {
      db,
      storage,
      mockAiResponse: mockPlanAiResponse,
      repairAiResponse: mockPlanAiResponse
    });

    assert.equal(resStatus, 400);
    assert.equal(resData.code, "TEXTBOOK_UNDERSTANDING_PENDING");
    assert.equal(aiCallCount, 0, "No AI call made when understanding is pending");

    // 2. Set understanding_status to completed -> direct POST succeeds
    db.updateTextbookUnderstandingStatus(tb.id, "completed");

    let resStatus2 = 0;
    let resData2 = null;
    const res2 = {
      writeHead(s) { resStatus2 = s; },
      end(d) { resData2 = JSON.parse(d); }
    };

    await handleTeacherApi(req, res2, `/api/teacher/schedule-items/${itemId}/generate-plan`, {}, {
      db,
      storage,
      mockAiResponse: mockPlanAiResponse,
      repairAiResponse: mockPlanAiResponse
    });

    assert.equal(resStatus2, 200);
    assert.equal(resData2.success, true);
    assert.ok(resData2.plan);
    assert.equal(aiCallCount, 1, "AI call executed after completed understanding");
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("Requirement 14: Review regression (unapproved blocks, approved proceeds unless visual incomplete)", async () => {
  const { db, storage, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Toán",
      title: "Toán 3 - Review Test",
      index_status: "indexed",
      understanding_status: "review"
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 20,
      textContent: "Bài 1 Quan sát hình và tính"
    });

    const lessonId = db.addCatalogLesson({
      textbook_id: tb.id,
      lesson_number: 1,
      title: "Hình học trực quan",
      start_page: 20,
      end_page: 20,
      status: "confirmed"
    });

    const sch = db.createSchedule({ weekNumber: 1 });
    const itemId = db.addScheduleItem(sch.id, {
      subject: "Toán",
      grade: 3,
      lesson_title: "Hình học trực quan",
      matched_lesson_id: lessonId,
      status: "confirmed",
      teacher_type: "homeroom"
    });

    // Understanding page 20 with missing visual elements (causing EVIDENCE_VISUAL_INCOMPLETE)
    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: 20,
      textbookIndexRevision: tb.index_revision || 0,
      understanding: {
        schemaVersion: "v1",
        pageNumber: 20,
        headings: [{ text: "Hình học trực quan", level: 1, sectionType: "lesson_title" }],
        contentBlocks: [{ id: "b1", type: "paragraph", text: "Quan sát hình" }],
        exercises: [
          {
            id: "ex_p20_1",
            label: "Bài 1",
            prompt: "Quan sát hình vẽ",
            visualDependency: true,
            visualRefs: ["vis_missing_1"]
          }
        ],
        visualElements: [] // vis_missing_1 is missing!
      }
    });

    const mockPlanAiResponse = () => JSON.stringify({
      requirements: {
        competencies: [
          { id: "OBJ-1", category: "specific", description: "Nhận biết hình" }
        ],
        qualities: ["Chăm chỉ"]
      },
      materials: { teacher: ["SGK"], students: ["Vở"] },
      activities: [
        {
          id: "act-1",
          phase: "practice",
          name: "Luyện tập",
          durationMinutes: 35,
          objectiveIds: ["OBJ-1"],
          teacherActions: "GV hướng dẫn quan sát",
          studentActions: "HS làm bài 1",
          questions: ["Hình nào đúng?"],
          expectedProducts: "Bài làm",
          assessment: "Đánh giá",
          sourceReferences: [{ pdfPage: 20, sourceType: "text", evidence: "Quan sát hình" }],
          isAiSupplemented: false
        }
      ],
      homework: "Làm bài tập"
    });

    // 1. Without approvedVisualReview: blocks with TEXTBOOK_UNDERSTANDING_REVIEW
    let resStatus1 = 0;
    let resData1 = null;
    const req1 = { method: "POST", body: { regenerate: true } };
    const res1 = {
      writeHead(s) { resStatus1 = s; },
      end(d) { resData1 = JSON.parse(d); }
    };

    await handleTeacherApi(req1, res1, `/api/teacher/schedule-items/${itemId}/generate-plan`, {}, {
      db,
      storage,
      mockAiResponse: mockPlanAiResponse,
      repairAiResponse: mockPlanAiResponse
    });

    assert.equal(resStatus1, 400);
    assert.equal(resData1.code, "TEXTBOOK_UNDERSTANDING_REVIEW");

    // 2. With approvedVisualReview: true, but visual evidence incomplete -> STILL BLOCKS with EVIDENCE_VISUAL_INCOMPLETE
    let resStatus2 = 0;
    let resData2 = null;
    const req2 = { method: "POST", body: { regenerate: true, approvedVisualReview: true } };
    const res2 = {
      writeHead(s) { resStatus2 = s; },
      end(d) { resData2 = JSON.parse(d); }
    };

    await handleTeacherApi(req2, res2, `/api/teacher/schedule-items/${itemId}/generate-plan`, {}, {
      db,
      storage,
      mockAiResponse: mockPlanAiResponse,
      repairAiResponse: mockPlanAiResponse
    });

    assert.equal(resStatus2, 400);
    assert.equal(resData2.code, "EVIDENCE_VISUAL_INCOMPLETE");

    // 3. Resolve visual elements so evidence pack is complete
    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: 20,
      textbookIndexRevision: tb.index_revision || 0,
      understanding: {
        schemaVersion: "v1",
        pageNumber: 20,
        headings: [{ text: "Hình học trực quan", level: 1, sectionType: "lesson_title" }],
        contentBlocks: [{ id: "b1", type: "paragraph", text: "Quan sát hình" }],
        exercises: [
          {
            id: "ex_p20_1",
            label: "Bài 1",
            prompt: "Quan sát hình vẽ",
            visualDependency: true,
            visualRefs: ["vis_complete_1"]
          }
        ],
        visualElements: [
          { id: "vis_complete_1", type: "illustration", description: "Hình tam giác", pedagogicalRole: "exercise_target" }
        ]
      }
    });

    // Now with approvedVisualReview: true, generation succeeds
    let resStatus3 = 0;
    let resData3 = null;
    const res3 = {
      writeHead(s) { resStatus3 = s; },
      end(d) { resData3 = JSON.parse(d); }
    };

    await handleTeacherApi(req2, res3, `/api/teacher/schedule-items/${itemId}/generate-plan`, {}, {
      db,
      storage,
      mockAiResponse: mockPlanAiResponse,
      repairAiResponse: mockPlanAiResponse
    });

    assert.equal(resStatus3, 200);
    assert.equal(resData3.success, true);
    assert.ok(resData3.plan);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});
