"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");
const { TeacherDatabase } = require("../../src/teacher/db");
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

function createTempDb() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher-understanding-test-"));
  const storage = new TeacherStorage(tmpDir);
  const dbPath = path.join(tmpDir, "test.sqlite");
  const db = new TeacherDatabase(dbPath, { storage });
  return { db, storage, tmpDir, dbPath };
}

test("PageUnderstandingV1Schema validates structured page understanding", () => {
  const valid = {
    schemaVersion: "v1",
    pageNumber: 12,
    printedPageNumber: 10,
    extractionMethod: "vision",
    hasVisualTriggers: true,
    visualRoutingReason: "exercise_illustrations",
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
        visualDependency: true
      }
    ],
    visualElements: [
      {
        id: "vis1",
        type: "illustration",
        description: "Hình vẽ máy tính để bàn với 4 bộ phận chú thích",
        labels: ["Màn hình", "Bàn phím", "Chuột", "Thân máy"],
        pedagogicalRole: "exercise_target"
      }
    ]
  };

  const res = validatePageUnderstanding(valid);
  assert.equal(res.success, true);
  assert.equal(res.data.pageNumber, 12);
  assert.equal(res.data.exercises[0].visualDependency, true);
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
        hasVisual: true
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

test("Database migration v9: persists and queries textbook_page_understandings", () => {
  const { db, tmpDir } = createTempDb();

  try {
    // 1. Verify schema version is 9
    const verRow = db.db.prepare("PRAGMA user_version").get();
    assert.equal(verRow.user_version, 9);

    // 2. Create textbook
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3 - Kết nối",
      pdf_path: path.join(tmpDir, "tin3.pdf")
    });
    assert.equal(tb.understanding_status, "pending");

    // 3. Upsert page understanding
    const understandingData = {
      textbookId: tb.id,
      pageNumber: 10,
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
        exercises: [{ id: "ex1", label: "Bài 1", prompt: "Quan sát tranh", subQuestions: [], visualDependency: true }],
        visualElements: [{ id: "v1", type: "diagram", description: "Sơ đồ máy tính", pedagogicalRole: "exercise_target", labels: [] }]
      }
    };

    const saved = db.upsertPageUnderstanding(understandingData);
    assert.equal(saved.textbook_id, tb.id);
    assert.equal(saved.page_number, 10);
    assert.equal(saved.has_visual_elements, true);
    assert.equal(saved.visual_routing_reason, "contains_exercise_diagram");
    assert.equal(saved.understanding.headings[0].text, "Khám phá");

    // 4. Query single page
    const fetched = db.getPageUnderstanding(tb.id, 10);
    assert.ok(fetched);
    assert.equal(fetched.understanding.pageNumber, 10);

    // 5. Query page range
    db.upsertPageUnderstanding({
      textbookId: tb.id,
      pageNumber: 11,
      understanding: { schemaVersion: "v1", pageNumber: 11 }
    });
    const range = db.getPageUnderstandings(tb.id, 10, 11);
    assert.equal(range.length, 2);
    assert.equal(range[0].page_number, 10);
    assert.equal(range[1].page_number, 11);

    // 6. Update status
    const updatedTb = db.updateTextbookUnderstandingStatus(tb.id, "completed");
    assert.equal(updatedTb.understanding_status, "completed");

    // 7. Cascade delete
    db.deleteTextbook(tb.id);
    const afterDelete = db.getPageUnderstandings(tb.id);
    assert.equal(afterDelete.length, 0);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("evaluateVisualRouting detects observation and interaction triggers", () => {
  const t1 = evaluateVisualRouting("Quan sát tranh và trả lời các câu hỏi sau đây.");
  assert.equal(t1.useVision, true);
  assert.ok(t1.triggers.includes("visual_observation"));

  const t2 = evaluateVisualRouting("Hãy nối mỗi ý ở cột A với cột B tương ứng.");
  assert.equal(t2.useVision, true);
  assert.ok(t2.triggers.includes("interactive_action"));

  const t3 = evaluateVisualRouting("Dựa vào tia số, hãy tìm số thích hợp.");
  assert.equal(t3.useVision, true);
  assert.ok(t3.triggers.includes("mathematical_visual"));
});

test("evaluateVisualRouting detects sparse exercise layout", () => {
  const res = evaluateVisualRouting("Bài 1. a) Tính nhẩm");
  assert.equal(res.useVision, true);
  assert.ok(res.triggers.includes("sparse_exercise_layout"));
});

test("evaluateVisualRouting bypasses dense text without triggers and honors mode overrides", () => {
  const denseText = "Lịch sử Việt Nam trải qua hàng ngàn năm dựng nước và giữ nước. ".repeat(15);
  const denseRes = evaluateVisualRouting(denseText);
  assert.equal(denseRes.useVision, false);
  assert.equal(denseRes.reason, "dense_text_bypass");

  const textOnlyRes = evaluateVisualRouting("Quan sát tranh", { mode: "text_only" });
  assert.equal(textOnlyRes.useVision, false);
  assert.equal(textOnlyRes.reason, "mode_text_only");

  const hiFiRes = evaluateVisualRouting("Văn bản bình thường", { mode: "high_fidelity" });
  assert.equal(hiFiRes.useVision, true);
  assert.equal(hiFiRes.reason, "mode_high_fidelity");
});

test("generatePageUnderstanding produces validated understanding with mocked vision AI", async () => {
  const mockVision = JSON.stringify({
    schemaVersion: "v1",
    pageNumber: 15,
    headings: [{ text: "Khám phá", level: 1, sectionType: "activity_heading" }],
    contentBlocks: [{ id: "b1", type: "paragraph", text: "Thông tin trong máy tính được lưu trữ dưới dạng tệp." }],
    exercises: [{ id: "ex1", label: "Bài 1", prompt: "Quan sát tranh thư mục", subQuestions: [], visualDependency: true }],
    visualElements: [{ id: "v1", type: "illustration", description: "Cây thư mục ổ đĩa C", pedagogicalRole: "exercise_target", labels: [] }]
  });

  const res = await generatePageUnderstanding({
    pageNumber: 15,
    rawText: "Quan sát tranh và cho biết thư mục nào nằm trong ổ C.",
    mockAiResponse: mockVision
  });

  assert.equal(res.schemaVersion, "v1");
  assert.equal(res.pageNumber, 15);
  assert.equal(res.extractionMethod, "vision");
  assert.equal(res.exercises.length, 1);
  assert.equal(res.exercises[0].visualDependency, true);
  assert.equal(res.visualElements.length, 1);
});

test("buildLessonEvidencePack collates pages and synthesizes backward-compatible evidence pack", () => {
  const { db, tmpDir } = createTempDb();

  try {
    const tb = db.createTextbook({
      book_series_id: "ket-noi-tri-thuc",
      grade: 3,
      subject: "Tin học",
      title: "Tin học 3",
      pdf_path: path.join(tmpDir, "dummy.pdf")
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 10,
      textContent: "Bài 1. Quan sát tranh và trả lời câu hỏi sau đây.",
      searchableText: "Bài 1. Quan sát tranh và trả lời câu hỏi sau đây."
    });

    db.addTextbookPage({
      textbookId: tb.id,
      pageNumber: 11,
      textContent: "Máy tính gồm có bốn bộ phận chính. Ghi nhớ điều này.",
      searchableText: "Máy tính gồm có bốn bộ phận chính. Ghi nhớ điều này."
    });

    const pack = buildLessonEvidencePack(db, {
      textbookId: tb.id,
      subject: "Tin học",
      grade: 3,
      title: "Bài 1: Làm quen với máy tính",
      startPage: 10,
      endPage: 11
    });

    assert.equal(pack.schemaVersion, "evidence-v1");
    assert.equal(pack.pageRange.startPage, 10);
    assert.equal(pack.pageRange.endPage, 11);
    assert.equal(pack.pages.length, 2);
    assert.ok(pack.corpusHash);
    assert.ok(pack.verifiedExercises.length > 0 || pack.verifiedReadings.length > 0);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
});

test("verifyDeterministicGrounding validates grounded plan and rejects hallucinations", () => {
  const pack = {
    schemaVersion: "evidence-v1",
    lessonIdentity: {
      textbookId: "tb1",
      catalogLessonId: "l1",
      subject: "Tin học",
      grade: 3,
      title: "Bài 1"
    },
    pageRange: { startPage: 10, endPage: 11 },
    pages: [],
    verifiedExercises: [
      { id: "e1", pageNumber: 10, label: "Bài 1", prompt: "Quan sát tranh bàn phím", subQuestions: [], hasVisual: true }
    ],
    verifiedReadings: [
      { id: "r1", pageNumber: 11, type: "paragraph", text: "Thân máy chứa bộ xử lý trung tâm." }
    ],
    verifiedVisuals: [],
    corpusHash: "hash123"
  };

  const validPlan = {
    activities: [
      {
        id: "act-1",
        name: "Khám phá",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 11, evidence: "Thân máy chứa bộ xử lý trung tâm." }
        ]
      }
    ]
  };

  const vRes = verifyDeterministicGrounding(validPlan, pack);
  assert.equal(vRes.isValid, true);

  const fakePlan = {
    activities: [
      {
        id: "act-1",
        name: "Khám phá",
        isAiSupplemented: false,
        sourceReferences: [
          { pdfPage: 11, evidence: "Nội dung hoàn toàn bịa đặt không có trong sách." }
        ]
      }
    ]
  };

  const fRes = verifyDeterministicGrounding(fakePlan, pack);
  assert.equal(fRes.isValid, false);
  assert.ok(fRes.fatalErrors.some(e => e.code === "EVIDENCE_NOT_FOUND_IN_PAGE"));
});

test("verifyLlmGrounding detects hallucinations and reports recommendations", async () => {
  const pack = {
    lessonIdentity: { title: "Bài 1", grade: 3, subject: "Tin học" },
    pageRange: { startPage: 10, endPage: 11 },
    verifiedExercises: [],
    verifiedReadings: [],
    verifiedVisuals: []
  };

  const plan = { activities: [] };

  const mockResponse = JSON.stringify({
    isGrounded: false,
    confidence: 0.95,
    hallucinations: [
      { activityId: "act-2", claim: "Bài tập 5", reason: "SGK chỉ có 3 bài tập" }
    ],
    recommendation: "REJECT"
  });

  const res = await verifyLlmGrounding(plan, pack, { mockAiResponse: mockResponse });
  assert.equal(res.isGrounded, false);
  assert.equal(res.recommendation, "REJECT");
  assert.equal(res.hallucinations[0].activityId, "act-2");
});

test("API: GET and POST /textbooks/:id/understandings and /understand", async () => {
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
      pageNumber: 1,
      textContent: "Khởi động. Bài 1: Thông tin quanh ta."
    });

    // 1. POST /understand
    let postStatus = 0;
    let postData = null;
    const postReq = {
      method: "POST",
      body: { startPage: 1, endPage: 1, mode: "fast" }
    };
    const postRes = {
      writeHead(s) { postStatus = s; },
      end(d) { postData = JSON.parse(d); }
    };

    await handleTeacherApi(postReq, postRes, `/api/teacher/textbooks/${tb.id}/understand`, {}, { db, storage });
    assert.equal(postStatus, 200);
    assert.equal(postData.success, true);
    assert.equal(postData.count, 1);

    // 2. GET /understandings
    let getStatus = 0;
    let getData = null;
    const getReq = { method: "GET" };
    const getRes = {
      writeHead(s) { getStatus = s; },
      end(d) { getData = JSON.parse(d); }
    };

    await handleTeacherApi(getReq, getRes, `/api/teacher/textbooks/${tb.id}/understandings`, {}, { db, storage });
    assert.equal(getStatus, 200);
    assert.equal(getData.success, true);
    assert.equal(getData.understandings.length, 1);
    assert.equal(getData.understandings[0].page_number, 1);
  } finally {
    try { db.db.close(); } catch (_) {}
    fs.rmSync(tmpDir, { recursive: true, force: true });
  }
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



