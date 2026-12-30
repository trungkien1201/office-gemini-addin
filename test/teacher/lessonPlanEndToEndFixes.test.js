"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");
const fs = require("fs");
const path = require("path");
const os = require("os");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const {
  createTeachingProfileV2,
  migrateTeachingProfileV1ToV2,
  validateTeachingProfileV2
} = require("../../src/teacher/profile/teachingProfileV2");
const { runPreflightReadiness } = require("../../src/teacher/week-orchestrator/preflight");
const { WeekRunOrchestrator, runEvents } = require("../../src/teacher/week-orchestrator/weekRunOrchestrator");
const {
  generateLessonPlanV2,
  buildSyntheticPlanForStrategy
} = require("../../src/teacher/generator/lessonPlanGeneratorV2");
const { renderWeekRunItemDocxBuffer } = require("../../src/teacher/week-export/weekExporterV2");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

const FIXTURE_PATH = path.join(__dirname, "../fixtures/lesson-plan/KE_HOACH_DAY_HOC_TUAN_1.docx");

function createTestHarness() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "lesson-plan-fixes-test-"));
  const dbPath = path.join(tmpDir, "test.db");
  const storage = new TeacherStorage(tmpDir);
  const db = new TeacherDatabase(dbPath, storage);
  return {
    tmpDir,
    db,
    storage,
    cleanup: () => {
      try {
        if (db && db.db && typeof db.db.close === "function") {
          db.db.close();
        }
        fs.rmSync(tmpDir, { recursive: true, force: true });
      } catch (_) {}
    }
  };
}

test("1. Profile Migration V1 -> V2 correctly resolves grade and maps subject books", () => {
  const v1ProfileWithGrade = {
    grade: 3,
    schoolName: "Tiểu học Lê Văn Tám",
    className: "3A",
    teacherName: "Cô Thu Trang",
    defaultBookSeriesId: "ket-noi-tri-thuc",
    subjectOverrides: {
      "Toán": "canh-dieu"
    }
  };

  const v2 = migrateTeachingProfileV1ToV2(v1ProfileWithGrade);
  assert.equal(v2.grade, 3);
  assert.equal(v2.className, "3A");
  assert.equal(v2.teacher, "Cô Thu Trang");
  assert.equal(v2.teacherName, "Cô Thu Trang");
  assert.ok(v2.subjectBooks["Tiếng Việt"]);
  assert.equal(v2.subjectBooks["Tiếng Việt"].series, "ket-noi-tri-thuc");
  assert.equal(v2.subjectBooks["Toán"].series, "canh-dieu");

  // Fallback default_grade or defaultGrade
  const v1WithDefaultGrade = {
    default_grade: 4,
    className: "4B",
    default_book_series_id: "chan-troi-sang-tao"
  };
  const v2Fallback = migrateTeachingProfileV1ToV2(v1WithDefaultGrade);
  assert.equal(v2Fallback.grade, 4);
  assert.equal(v2Fallback.subjectBooks["Tiếng Việt"].series, "chan-troi-sang-tao");
});

test("2. Database week_run_items orders chronologically Mon-Sun and preserves metadata_json", () => {
  const harness = createTestHarness();
  try {
    const run = harness.db.createWeekRun({
      weekNumber: 1,
      schoolYear: "2026-2027",
      grade: 3,
      className: "3A",
      teacherName: "Nguyễn Văn A"
    });

    // Insert items in mixed order
    harness.db.createWeekRunItem({
      runId: run.id,
      dayOfWeek: "Thứ Sáu",
      schedulePeriod: 1,
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 5: Luyện tập",
      lessonPart: "T1",
      lessonNumber: 5,
      tags: ["luyen_tap", "viet_doan"],
      parsedAdjustments: { type: "practice" },
      sourcePolicy: "AUTO"
    });

    harness.db.createWeekRunItem({
      runId: run.id,
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 2,
      canonicalSubject: "Toán",
      normalizedLessonTitle: "Bài 1: Ôn tập (tiếp)",
      lessonPart: "T2",
      lessonNumber: 1
    });

    harness.db.createWeekRunItem({
      runId: run.id,
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 1,
      canonicalSubject: "Tiếng Việt",
      normalizedLessonTitle: "Bài 1: Ngày gặp lại",
      lessonPart: "T1",
      lessonNumber: 1,
      tags: ["doc_hieu"],
      generationPolicy: "GENERATE"
    });

    const items = harness.db.getWeekRunItems(run.id);
    assert.equal(items.length, 3);
    // Order should be: Thứ Hai Tiết 1, Thứ Hai Tiết 2, Thứ Sáu Tiết 1
    assert.equal(items[0].day_of_week, "Thứ Hai");
    assert.equal(items[0].schedule_period, 1);
    assert.equal(items[0].canonical_subject, "Tiếng Việt");
    assert.deepEqual(items[0].tags, ["doc_hieu"]);
    assert.equal(items[0].generationPolicy, "GENERATE");
    assert.equal(items[0].generation_policy, "GENERATE");

    assert.equal(items[1].day_of_week, "Thứ Hai");
    assert.equal(items[1].schedule_period, 2);
    assert.equal(items[1].canonical_subject, "Toán");

    assert.equal(items[2].day_of_week, "Thứ Sáu");
    assert.equal(items[2].schedule_period, 1);
    assert.deepEqual(items[2].tags, ["luyen_tap", "viet_doan"]);
    assert.deepEqual(items[2].parsedAdjustments, { type: "practice" });
  } finally {
    harness.cleanup();
  }
});

test("3. db.getTextbookByGradeSubjectSeries and Preflight Readiness", () => {
  const harness = createTestHarness();
  try {
    // ket-noi-tri-thuc is already seeded in SQLite
    const seriesList = harness.db.listBookSeries();
    const series = seriesList.find(s => s.slug === "ket-noi-tri-thuc") || seriesList[0];
    assert.ok(series, "Seeded book series ket-noi-tri-thuc must exist");

    const tb = harness.db.createTextbook({
      book_series_id: series.id,
      subject: "Tiếng Việt",
      grade: 3,
      volume: 1,
      title: "Tiếng Việt 3 - Tập 1 (Kết nối tri thức)",
      pdf_path: "mock/path/tv3.pdf",
      total_pages: 120
    });
    harness.db.updateTextbookIndexStatus(tb.id, "indexed");

    // Lookup textbook by series name
    const foundByName = harness.db.getTextbookByGradeSubjectSeries(3, "Tiếng Việt", series.name);
    assert.ok(foundByName, "Must find textbook by series name");
    assert.equal(foundByName.id, tb.id);

    // Lookup textbook by series ID
    const foundById = harness.db.getTextbookByGradeSubjectSeries(3, "Tiếng Việt", series.id);
    assert.ok(foundById, "Must find textbook by series id");
    assert.equal(foundById.id, tb.id);

    // Preflight readiness with indexed book
    const profile = createTeachingProfileV2({
      grade: 3,
      className: "3A",
      subjectBooks: {
        "Tiếng Việt": { series: series.name },
        "Toán": { series: series.name }
      }
    });

    const items = [
      { id: "i1", canonicalSubject: "Tiếng Việt", normalizedLessonTitle: "Bài 1", generationPolicy: "GENERATE" }
    ];

    const readiness = runPreflightReadiness({ profile, items, db: harness.db });
    assert.equal(readiness.ready, true);
    assert.equal(readiness.blockingIssues.length, 0);
  } finally {
    harness.cleanup();
  }
});

test("4. generateLessonPlanV2 parses and normalizes AI output with source grounding", async () => {
  const item = {
    id: "item-reading-t1",
    canonicalSubject: "Tiếng Việt",
    normalizedLessonTitle: "Bài 1: Ngày gặp lại",
    lessonPart: "T1",
    schedulePeriod: 1,
    dayOfWeek: "Thứ Hai",
    teachingDate: "2026-09-07"
  };

  const profile = {
    grade: 3,
    className: "3A",
    teacherName: "Cô Trang",
    defaultDuration: 35,
    subjectBooks: { "Tiếng Việt": { series: "Kết nối tri thức" } }
  };

  const mockAiOutput = JSON.stringify({
    identity: {
      lessonTitle: "Bài 1: Ngày gặp lại",
      subject: "Tiếng Việt",
      grade: 3,
      durationMinutes: 35
    },
    objectives: {
      knowledge: ["Đọc đúng và diễn cảm bài thơ Ngày gặp lại", "Hiểu nội dung bài thơ"],
      competencies: ["Tự chủ và tự học", "Giao tiếp và hợp tác"],
      qualities: ["Yêu quý bạn bè", "Chăm chỉ học tập"]
    },
    materials: {
      teacher: ["Sách giáo khoa Tiếng Việt 3", "Tranh minh họa bài 1"],
      students: ["Sách giáo khoa Tiếng Việt 3", "Vở bài tập"]
    },
    activities: [
      {
        id: "ACT-1",
        name: "1. Khởi động",
        durationMinutes: 5,
        teacherActions: "Giáo viên tổ chức trò chơi 'Bức tranh mùa hè' và dẫn dắt vào bài mới.",
        studentActions: "Học sinh tham gia trò chơi theo nhóm đôi và chia sẻ cảm xúc.",
        expectedProducts: "Học sinh hào hứng bước vào tiết học.",
        sourceReferences: [{ pageNumber: 8, quote: "Tranh mùa hè" }]
      },
      {
        id: "ACT-2",
        name: "2. Khám phá và Luyện đọc",
        durationMinutes: 15,
        teacherActions: "Giáo viên đọc mẫu bài đọc Ngày gặp lại, hướng dẫn ngắt nghỉ câu thơ.",
        studentActions: "Học sinh luyện đọc từng khổ thơ theo nhóm 4, đọc nối tiếp trước lớp.",
        expectedProducts: "Học sinh đọc đúng từ ngữ khó: ríu rít, bỡ ngỡ, rộn rã.",
        sourceReferences: [{ pageNumber: 8, quote: "Ngày gặp lại" }]
      },
      {
        id: "ACT-3",
        name: "3. Luyện tập - Trả lời câu hỏi",
        durationMinutes: 10,
        teacherActions: "Giáo viên nêu câu hỏi 1 và 2 trong SGK trang 9 về tâm trạng của bạn nhỏ.",
        studentActions: "Học sinh thảo luận nhóm đôi và trả lời câu hỏi 1 và 2.",
        expectedProducts: "Câu trả lời đúng ý về niềm vui khi gặp lại thầy cô bạn bè.",
        sourceReferences: [{ pageNumber: 9, quote: "Câu hỏi 1, 2" }]
      },
      {
        id: "ACT-4",
        name: "4. Vận dụng",
        durationMinutes: 5,
        teacherActions: "Giáo viên dặn dò học sinh đọc lại bài thơ cho người thân nghe.",
        studentActions: "Học sinh ghi nhớ nhiệm vụ dặn dò vào sổ tay.",
        expectedProducts: "Học sinh ghi nhớ và thực hiện ở nhà.",
        sourceReferences: []
      }
    ],
    sourceCitations: [
      { pageNumber: 8, quote: "Ngày gặp lại", comment: "Khổ 1 bài thơ" }
    ]
  });

  const res = await generateLessonPlanV2({
    item,
    profile,
    sourceBundle: { candidatePages: [{ pageNumber: 8, text: "Ngày gặp lại" }] },
    options: { mockAiResponse: mockAiOutput }
  });

  assert.ok(res.plan);
  assert.equal(res.qaResult.isValid, true);
  assert.equal(res.plan.identity.lessonTitle, "Bài 1: Ngày gặp lại");
  assert.equal(res.plan.activities.length, 4);
  assert.equal(res.plan.activities[0].durationMinutes, 5);
  assert.equal(res.plan.activities[1].durationMinutes, 15);
  assert.equal(res.plan.activities[2].durationMinutes, 10);
  assert.equal(res.plan.activities[3].durationMinutes, 5);
});

test("5. WeekRunOrchestrator runs full week sequentially with skipDiskExport: true (0 disk writes)", async () => {
  const harness = createTestHarness();
  try {
    const orchestrator = new WeekRunOrchestrator({ db: harness.db, storage: harness.storage });
    const buffer = fs.readFileSync(FIXTURE_PATH);

    const profile = createTeachingProfileV2({
      grade: 3,
      className: "3A",
      teacherName: "Cô Nguyễn Thu Trang",
      subjectBooks: {
        "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" },
        "Toán": { series: "Kết nối tri thức với cuộc sống" }
      }
    });

    const { run } = await orchestrator.createRun({
      fileBuffer: buffer,
      filename: "KE_HOACH_DAY_HOC_TUAN_1.docx",
      profile,
      options: { skipDiskExport: true }
    });

    assert.equal(run.status, "queued");

    const eventsCaptured = [];
    const eventHandler = (evt) => {
      if (evt.type === "item:generating") {
        eventsCaptured.push({ type: "generating", itemId: evt.itemId });
      } else if (evt.type === "item:generated") {
        eventsCaptured.push({ type: "generated", itemId: evt.itemId, hasBase64: Boolean(evt.docxBase64Url) });
      }
    };

    runEvents.on(`run:${run.id}`, eventHandler);

    let completedRun;
    try {
      completedRun = await orchestrator.startRun(run.id, {
        fileBuffer: buffer,
        profile,
        options: { skipDiskExport: true }
      });
    } finally {
      runEvents.off(`run:${run.id}`, eventHandler);
    }

    assert.equal(completedRun.stage, "completed");
    assert.equal(completedRun.status, "completed");
    assert.equal(completedRun.progress.total, 32);
    assert.equal(completedRun.progress.skippedSpecialist, 9);
    assert.equal(completedRun.progress.processable, 23);
    assert.equal(completedRun.progress.generated, 23);
    assert.equal(completedRun.progress.ready, 23);

    // Verify skipDiskExport: true produced NO zip artifact on disk
    assert.ok(!completedRun.diagnostics || !completedRun.diagnostics.export);

    // Verify events were fired with docxBase64Url
    assert.ok(eventsCaptured.some(e => e.type === "generating"));
    assert.ok(eventsCaptured.some(e => e.type === "generated" && e.hasBase64));

    // Verify in-memory docx rendering directly from DB
    const items = harness.db.getWeekRunItems(run.id);
    const generatedItems = items.filter(i => Boolean(i.generated_plan_id));
    assert.equal(generatedItems.length, 23);

    const firstItem = generatedItems[0];
    const docxRes = await renderWeekRunItemDocxBuffer({
      item: firstItem,
      run: completedRun,
      profile,
      db: harness.db,
      storage: harness.storage
    });

    assert.ok(docxRes.buffer && Buffer.isBuffer(docxRes.buffer));
    // Verify standard DOCX zip header PK\x03\x04
    assert.equal(docxRes.buffer[0], 0x50); // P
    assert.equal(docxRes.buffer[1], 0x4B); // K
    assert.equal(docxRes.buffer[2], 0x03);
    assert.equal(docxRes.buffer[3], 0x04);
  } finally {
    harness.cleanup();
  }
});

test("6. HTTP API Endpoints for In-Memory Word Base64 and Plan Inspection", async () => {
  const harness = createTestHarness();
  try {
    const orchestrator = new WeekRunOrchestrator({ db: harness.db, storage: harness.storage });
    const buffer = fs.readFileSync(FIXTURE_PATH);

    const profile = createTeachingProfileV2({
      grade: 3,
      className: "3A",
      teacherName: "Cô Thu Trang",
      subjectBooks: {
        "Tiếng Việt": { series: "Kết nối tri thức với cuộc sống" },
        "Toán": { series: "Kết nối tri thức với cuộc sống" }
      }
    });

    const { run } = await orchestrator.createRun({
      fileBuffer: buffer,
      filename: "KE_HOACH_DAY_HOC_TUAN_1.docx",
      profile,
      options: { skipDiskExport: true }
    });

    await orchestrator.startRun(run.id, {
      fileBuffer: buffer,
      profile,
      options: { skipDiskExport: true }
    });

    const items = harness.db.getWeekRunItems(run.id);
    const item = items.find(i => Boolean(i.generated_plan_id));
    assert.ok(item, "Must have generated item with generated_plan_id");

    // Helper to simulate request to handleTeacherApi
    async function mockApiCall(method, urlPath, body = null) {
      return new Promise((resolve) => {
        const req = {
          method,
          url: urlPath,
          headers: { "content-type": "application/json" },
          body
        };
        let statusCode = 200;
        let responseData = "";
        const res = {
          writeHead: (status, headers) => { statusCode = status; },
          end: (data) => {
            responseData = data;
            try {
              resolve({ status: statusCode, json: JSON.parse(responseData) });
            } catch (_) {
              resolve({ status: statusCode, raw: responseData });
            }
          }
        };
        handleTeacherApi(req, res, urlPath, {}, {
          db: harness.db,
          storage: harness.storage,
          orchestrator
        });
      });
    }

    // 1. GET docx-base64
    const docxUrl = `/api/teacher/v2/week-runs/${run.id}/items/${item.id}/docx-base64`;
    const docxRes = await mockApiCall("GET", docxUrl);
    assert.equal(docxRes.status, 200);
    assert.equal(docxRes.json.success, true);
    assert.ok(docxRes.json.base64);
    assert.ok(docxRes.json.base64.length > 500);

    // 2. GET plan inspection
    const planUrl = `/api/teacher/v2/week-runs/${run.id}/items/${item.id}/plan`;
    const planRes = await mockApiCall("GET", planUrl);
    assert.equal(planRes.status, 200);
    assert.equal(planRes.json.success, true);
    assert.ok(planRes.json.plan);
    assert.equal(planRes.json.qaStatus, "passed");

    // 3. POST load-samples
    const samplesUrl = `/api/teacher/subject-templates/load-samples`;
    const samplesRes = await mockApiCall("POST", samplesUrl);
    assert.equal(samplesRes.status, 200);
    assert.equal(samplesRes.json.success, true);
    assert.ok(typeof samplesRes.json.loadedCount === "number");
    assert.ok(Array.isArray(samplesRes.json.templates));
  } finally {
    harness.cleanup();
  }
});

test("7. Taskpane & Teacher UI Office 2019 contract and Word Host messaging", () => {
  const root = path.join(__dirname, "../..");
  const taskpaneJs = fs.readFileSync(path.join(root, "taskpane.js"), "utf8");
  const teacherJs = fs.readFileSync(path.join(root, "teacher/teacher.js"), "utf8");

  // Strict ES5 compatibility for Office 2019
  assert.doesNotMatch(taskpaneJs, /\?\./, "taskpane.js must not contain optional chaining ?.");
  assert.doesNotMatch(taskpaneJs, /\?\?/, "taskpane.js must not contain nullish coalescing ??");
  assert.doesNotMatch(taskpaneJs, /\bfetch\s*\(/, "taskpane.js must not use fetch()");
  assert.doesNotMatch(taskpaneJs, /\.(?:finally|includes)\s*\(/, "taskpane.js must not use .finally or .includes");

  assert.doesNotMatch(teacherJs, /\?\./, "teacher.js must not contain optional chaining ?.");
  assert.doesNotMatch(teacherJs, /\?\?/, "teacher.js must not contain nullish coalescing ??");

  // check-word-host handshake
  assert.match(taskpaneJs, /event\.data\.type === "check-word-host"/);
  assert.match(taskpaneJs, /type: "word-host-status"/);
  assert.match(taskpaneJs, /isWord: isWordHost/);

  // insertLocation End and addPageBreak support
  assert.match(taskpaneJs, /insertLoc === "End"/);
  assert.match(taskpaneJs, /event\.data\.addPageBreak/);
  assert.match(taskpaneJs, /body\.insertBreak\(breakType, endLoc\)/);

  // Sequential execution and Word direct UI elements in teacher.js
  assert.match(teacherJs, /detectWordHost/);
  assert.match(teacherJs, /wordInsertChain/);
  assert.match(teacherJs, /v2-word-host-badge/);

  // iframe safety: insertDocxBase64ToWord MUST check window.parent before Word.run to avoid executeRichApiRequestAsync error in child iframe
  const iframePostIdx = teacherJs.indexOf("window.parent.postMessage({\n          type: \"insert-docx-to-word\"");
  const directWordRunIdx = teacherJs.indexOf("Word.run(function (context) {\n        var body = context.document.body;");
  assert.ok(iframePostIdx !== -1, "Must contain postMessage to parent");
  assert.ok(directWordRunIdx !== -1, "Must contain direct Word.run fallback");
  assert.ok(iframePostIdx < directWordRunIdx, "Iframe postMessage must come BEFORE direct Word.run fallback in insertDocxBase64ToWord");
});

test("8. Word Template Bracket Placeholder & Contextual Replacement ([...], [Tên bài/chủ đề], (T[...]))", () => {
  const { replacePlaceholdersInParagraph, replaceContextualPlaceholdersInParagraph } = require("../../src/teacher/word-renderer/ooxmlTextWriter");

  // Case 1: Tiết [...]: TIẾNG VIỆT-TC and LUYỆN ĐỌC: [Tên bài/chủ đề]
  const p1Xml = `<w:p><w:r><w:t>Tiết [...]:                                           TIẾNG VIỆT-TC</w:t></w:r></w:p>`;
  const p2Xml = `<w:p><w:r><w:t>LUYỆN ĐỌC: [Tên bài/chủ đề]</w:t></w:r></w:p>`;
  const p3Xml = `<w:p><w:r><w:t>BÀI [...]: [Tên bài dạy] (T[...])</w:t></w:r></w:p>`;

  const scheduleItem = {
    period_number: 6,
    lesson_title: "Ngày gặp lại",
    lesson_number: 1,
    lesson_part: "T1",
    subject: "Tiếng Việt"
  };
  const placeholders = {
    ten_bai: "Ngày gặp lại",
    tiet: "6",
    phan_bai: "T1"
  };

  // Check p1: Tiết [...] -> TIẾT 6:
  let res1 = replacePlaceholdersInParagraph(p1Xml, placeholders);
  res1 = replaceContextualPlaceholdersInParagraph(res1, scheduleItem, placeholders);
  assert.match(res1, /TIẾT 6:/);
  assert.doesNotMatch(res1, /\[\.\.\.\]/);

  // Check p2: [Tên bài/chủ đề] -> Ngày gặp lại
  let res2 = replacePlaceholdersInParagraph(p2Xml, placeholders);
  res2 = replaceContextualPlaceholdersInParagraph(res2, scheduleItem, placeholders);
  assert.match(res2, /LUYỆN ĐỌC: Ngày gặp lại/);
  assert.doesNotMatch(res2, /\[Tên bài\/chủ đề\]/);

  // Check p3: BÀI [...] -> BÀI 1, [Tên bài dạy] -> Ngày gặp lại, (T[...]) -> (T1)
  let res3 = replacePlaceholdersInParagraph(p3Xml, placeholders);
  res3 = replaceContextualPlaceholdersInParagraph(res3, scheduleItem, placeholders);
  assert.match(res3, /BÀI 1: Ngày gặp lại \(T1\)/);
  assert.doesNotMatch(res3, /\[\.\.\.\]/);
  assert.doesNotMatch(res3, /\[Tên bài dạy\]/);
});

test("9. 4 Core Fixes: Accurate template resolution for 8 subjects, in-place requirements and materials filling, and in-place activity table filling", () => {
  const { normalizeSubjectName, isReinforcementSubject } = require("../../src/teacher/utils");
  const { getTeacherDatabase } = require("../../src/teacher/db");
  const { editDocumentXml } = require("../../src/teacher/word-renderer/ooxmlDocumentEditor");
  const { renderActivityTableInDocumentXml } = require("../../src/teacher/word-renderer/ooxmlTableRenderer");

  // Part 1: Subject normalization and reinforcement detection
  assert.strictEqual(normalizeSubjectName("tự nhiên xã hội"), "Tự nhiên và Xã hội");
  assert.strictEqual(normalizeSubjectName("Tự nhiên & Xã hội"), "Tự nhiên và Xã hội");
  assert.strictEqual(normalizeSubjectName("TNXH"), "Tự nhiên và Xã hội");
  assert.strictEqual(normalizeSubjectName("tăng cường toán"), "Toán");
  assert.strictEqual(normalizeSubjectName("Tiếng Việt (TC)"), "Tiếng Việt");

  assert.strictEqual(isReinforcementSubject("Tiếng Việt (TC)"), true);
  assert.strictEqual(isReinforcementSubject("T.Việt-TC"), true);
  assert.strictEqual(isReinforcementSubject("Toán (TC-AI)"), true);
  assert.strictEqual(isReinforcementSubject("tăng cường toán"), true);
  assert.strictEqual(isReinforcementSubject("Tiếng Việt"), false);
  assert.strictEqual(isReinforcementSubject("Toán"), false);
  assert.strictEqual(isReinforcementSubject("GDTC"), false);

  // Part 2: Database subject template resolution
  const db = getTeacherDatabase();
  const tplTvCore = db.getSubjectTemplateBySubject("Tiếng Việt", 3);
  if (tplTvCore) {
    assert.match(tplTvCore.name, /tiếng việt/i);
    assert.doesNotMatch(tplTvCore.name, /tăng cường/i, "Core Tiếng Việt must NOT select Tiếng Việt Tăng Cường");
  }

  const tplTvTc = db.getSubjectTemplateBySubject("Tiếng Việt (TC)", 3);
  if (tplTvTc) {
    assert.match(tplTvTc.name, /tăng cường/i, "Tiếng Việt TC must select Tiếng Việt Tăng Cường");
  }

  const tplToanCore = db.getSubjectTemplateBySubject("Toán", 3);
  if (tplToanCore) {
    assert.match(tplToanCore.name, /mẫu giáo án toán/i);
    assert.doesNotMatch(tplToanCore.name, /tăng cường/i, "Core Toán must NOT select Toán Tăng Cường");
  }

  const tplToanTc = db.getSubjectTemplateBySubject("Toán (TC-AI)", 3);
  if (tplToanTc) {
    assert.match(tplToanTc.name, /tăng cường toán/i, "Toán (TC-AI) must select Toán Tăng Cường");
  }

  const tplTnxh = db.getSubjectTemplateBySubject("Tự nhiên & Xã hội", 3);
  if (tplTnxh) {
    assert.match(tplTnxh.name, /tự nhiên xã hội/i, "TNXH must successfully match Mẫu giáo án tự nhiên xã hội");
  }

  // Part 3: In-place Section I and Section II replacement
  const sampleDocXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT:</w:t></w:r></w:p>
    <w:p><w:r><w:t>- [Yêu cầu cần đạt của bài học]</w:t></w:r></w:p>
    <w:p><w:r><w:t>- [Yêu cầu cần đạt của bài học]</w:t></w:r></w:p>
    <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>- [Đồ dùng, thiết bị và học liệu của bài]</w:t></w:r></w:p>
    <w:p><w:r><w:t>- [Đồ dùng, thiết bị và học liệu của bài]</w:t></w:r></w:p>
  </w:body>
</w:document>
  `.trim();

  const mockPlan = {
    identity: { lessonTitle: "Bài 1: Ngày gặp lại", subject: "Tiếng Việt", grade: 3 },
    requirements: {
      competencies: [
        { category: "specific", name: "Đọc đúng và diễn cảm toàn bài" },
        { category: "general", name: "Tự chủ và tự học trong giờ học" }
      ],
      qualities: ["Yêu thích môn Tiếng Việt"]
    },
    materials: {
      teacher: ["SGK Tiếng Việt 3", "Bài giảng trình chiếu"],
      students: ["SGK", "Vở bài tập"]
    },
    activities: []
  };

  const mockAnalysis = {
    mappings: {
      requirementsSection: { startParagraphIndex: 0, endParagraphIndex: 2 },
      materialsSection: { startParagraphIndex: 3, endParagraphIndex: 5 }
    }
  };

  const updatedXml = editDocumentXml(sampleDocXml, {
    plan: mockPlan,
    scheduleItem: { lesson_title: "Ngày gặp lại" },
    analysis: mockAnalysis
  });

  assert.match(updatedXml, /Đọc đúng và diễn cảm toàn bài/);
  assert.match(updatedXml, /SGK Tiếng Việt 3/);
  assert.doesNotMatch(updatedXml, /\[Yêu cầu cần đạt của bài học\]/);
  assert.doesNotMatch(updatedXml, /\[Đồ dùng, thiết bị và học liệu của bài\]/);
  assert.doesNotMatch(updatedXml, /1\. Về năng lực:/, "Must preserve template structure and NOT insert 1. Về năng lực: when fillable bullets exist");

  // Part 4: In-place Activity Table filling
  const sampleTableXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>1. Khởi động (3-5 phút)</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc>
          <w:p><w:r><w:t>- [Nội dung GV thực hiện]</w:t></w:r></w:p>
          <w:p><w:r><w:t>+ Câu 1: [Nội dung câu hỏi]</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:p><w:r><w:t>- [HS thực hiện/trả lời]</w:t></w:r></w:p>
          <w:p><w:r><w:t>+ Trả lời: [Đáp án dự kiến]</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>
  `.trim();

  const mockActivities = [
    {
      name: "Khởi động",
      teacherActions: "GV cho học sinh hát bài Chào năm học mới",
      studentActions: "HS hào hứng vỗ tay và hát",
      questions: ["Bài hát gợi nhắc điều gì?"],
      expectedProducts: "Học sinh nhớ lại ngày đầu tiên đi học."
    }
  ];

  const tableResultXml = renderActivityTableInDocumentXml(sampleTableXml, { tableIndex: 0 }, mockActivities);
  assert.match(tableResultXml, /GV cho học sinh hát bài Chào năm học mới/);
  assert.match(tableResultXml, /HS hào hứng vỗ tay và hát/);
  assert.match(tableResultXml, /Bài hát gợi nhắc điều gì\?/);
  assert.match(tableResultXml, /Học sinh nhớ lại ngày đầu tiên đi học\./);
  assert.match(tableResultXml, /1\. Khởi động/, "Must preserve phase header row in table");
  assert.doesNotMatch(tableResultXml, /1\. Khởi động \(3-5 phút\)/, "Must strip duration minutes from table");
  assert.doesNotMatch(tableResultXml, /\[Nội dung GV thực hiện\]/);
  assert.doesNotMatch(tableResultXml, /\[HS thực hiện\/trả lời\]/);
  assert.doesNotMatch(tableResultXml, /\[Nội dung câu hỏi\]/);
  assert.doesNotMatch(tableResultXml, /\[Đáp án dự kiến\]/);
});

test("10. 4 Formatting Requirements: Day header, centered subject headings, 2-line 108-dot adjustments, and universal 14pt font size", async () => {
  const { editDocumentXml } = require("../../src/teacher/word-renderer/ooxmlDocumentEditor");
  const { createSpecialistHeaderDocxBuffer } = require("../../src/teacher/week-export/weekExporterV2");
  const JSZip = require("jszip");

  // 1. Universal 14pt font size & Centered subject headings
  const sampleDocXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:r><w:t>Tiết [...].                                      TIẾNG VIỆT</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>CHỦ ĐIỂM: [Tên chủ điểm/chủ đề]</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>BÀI [...]: [Tên bài dạy] (T[...])</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>I. YÊU CẦU CẦN ĐẠT:</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY:</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>..............................................................................................................................</w:t></w:r>
    </w:p>
    <w:p>
      <w:r><w:t>............................................................................................................................</w:t></w:r>
    </w:p>
  </w:body>
</w:document>
  `.trim();

  const editedXml = editDocumentXml(sampleDocXml, {
    plan: {
      identity: { lessonTitle: "Ngày gặp lại", grade: 3, subject: "Tiếng Việt" },
      requirements: { competencies: [{ name: "Yêu nước", category: "specific" }] }
    },
    scheduleItem: { period_number: 2, lesson_title: "Ngày gặp lại", lesson_part: "1" },
    analysis: {
      mappings: {
        adjustmentsSection: { startParagraphIndex: 4, endParagraphIndex: 6 }
      }
    }
  });

  // Verify universal 14pt: every run must have w:sz w:val="28"
  const allRuns = editedXml.match(/<w:r(?:\s[^>]*)?>[\s\S]*?<\/w:r>/g) || [];
  assert.ok(allRuns.length > 0, "Document must have runs");
  for (const r of allRuns) {
    assert.ok(r.includes('<w:sz w:val="28"/>'), `Run must have 14pt (sz=28): ${r}`);
    assert.ok(r.includes('<w:szCs w:val="28"/>'), `Run must have 14pt (szCs=28): ${r}`);
  }

  // Verify centered subject heading with center tab stop
  assert.ok(editedXml.includes('<w:tab w:val="center" w:pos="4700"/>'), "Period heading must include center tab stop");
  assert.ok(editedXml.includes('<w:tab/>'), "Period heading must jump to center tab");

  // Verify Section IV adjustments has 95 dots (fits 1 line at 14pt without wrapping)
  const dotCount = (editedXml.match(/\.{20,}/g) || []).map(d => d.length);
  assert.strictEqual(dotCount.length, 2, "Must have exactly 2 dotted lines");
  assert.strictEqual(dotCount[0], 95, "Dotted line must be 95 dots long");
  assert.strictEqual(dotCount[1], 95, "Dotted line must be 95 dots long");

  // Verify specialist header has center tab stop, centered subject, and 14pt font
  const specialistBuf = await createSpecialistHeaderDocxBuffer({
    item: {
      original_subject: "Thư viện",
      canonical_subject: "Thư viện",
      schedule_period: 3
    },
    profile: {
      specialistTeachers: { "Thư viện": "ĐC Hằng" }
    }
  });

  const zip = await JSZip.loadAsync(specialistBuf);
  const specialistXml = await zip.file("word/document.xml").async("string");
  assert.ok(specialistXml.includes("TIẾT 3:"), "Must include period");
  assert.ok(specialistXml.includes("THƯ VIỆN"), "Must include subject name");
  assert.ok(specialistXml.includes("ĐC Hằng soạn giảng"), "Must include teacher name");
  assert.ok(specialistXml.includes('<w:tab w:val="center" w:pos="4700"/>'), "Specialist header must include center tab");
  assert.ok(specialistXml.includes('<w:tab/>'), "Specialist header must jump to center tab");
});

test("11. Text normalization: normalizeMathOperatorSpacing & normalizeLessonContentText fix math/whitespace while preserving dates, ranges, labels, decimals, IDs, phone prefixes, and 95-dot lines", () => {
  const {
    normalizeMathOperatorSpacing,
    normalizeLessonContentText
  } = require("../../src/teacher/utils");

  assert.strictEqual(normalizeMathOperatorSpacing("4 +2 = 6"), "4 + 2 = 6");
  assert.strictEqual(normalizeMathOperatorSpacing("8+2=10"), "8 + 2 = 10");
  assert.strictEqual(normalizeMathOperatorSpacing("10-4=6"), "10 - 4 = 6");

  const preservedTokens = [
    "2026-11-23",
    "1-2",
    "25-30",
    "Bài 1: 504",
    "3,5",
    "OBJ-1",
    "+84",
    ".".repeat(95)
  ];
  for (const token of preservedTokens) {
    assert.strictEqual(
      normalizeMathOperatorSpacing(token),
      token,
      `normalizeMathOperatorSpacing must preserve "${token}"`
    );
  }

  assert.strictEqual(
    normalizeLessonContentText("  Bài giải:\n  4 +2 = 6  "),
    "Bài giải:\n4 + 2 = 6"
  );
  assert.strictEqual(
    normalizeLessonContentText("  Tính   nhẩm:\r\n\r\n  8+2=10   và   10-4=6  "),
    "Tính nhẩm:\n8 + 2 = 10 và 10 - 4 = 6"
  );

  const preservedMultiLine = [
    "  Ngày 2026-11-23   (tiết 1-2,   25-30 phút)  ",
    "  Bài 1: 504,   số 3,5,   mã OBJ-1,   SĐT +84  ",
    `  ${".".repeat(95)}  `
  ].join("\n");
  assert.strictEqual(
    normalizeLessonContentText(preservedMultiLine),
    [
      "Ngày 2026-11-23 (tiết 1-2, 25-30 phút)",
      "Bài 1: 504, số 3,5, mã OBJ-1, SĐT +84",
      ".".repeat(95)
    ].join("\n")
  );
});

test("12. OOXML & DOCX formatting fixes: no both/distribute alignment, no soft breaks (preserve page breaks), normalized spaces/math, and multi-line paragraph splitting", async () => {
  const { editDocumentXml } = require("../../src/teacher/word-renderer/ooxmlDocumentEditor");
  const { renderActivityTableInDocumentXml } = require("../../src/teacher/word-renderer/ooxmlTableRenderer");
  const { createBuiltinLessonPlanDocxV2 } = require("../../src/teacher/week-export/weekExporterV2");
  const JSZip = require("jszip");

  function extractParagraphText(pXml) {
    const texts = [];
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi;
    let m;
    while ((m = tRegex.exec(pXml)) !== null) {
      texts.push(m[1]);
    }
    return texts.join("");
  }

  function assertFormattingClean(xml, label) {
    assert.doesNotMatch(
      xml,
      /w:val=["'](?:both|distribute)["']/i,
      `${label}: must contain 0 paragraphs with both/distribute alignment`
    );
    assert.match(xml, /<w:jc\s+w:val=["']left["']\s*\/?>/i, `${label}: must normalize alignment to left`);

    const tblMatch = xml.match(/<w:tbl(?:\s[^>]*)?>[\s\S]*?<\/w:tbl>/i);
    assert.ok(tblMatch, `${label}: must contain table`);
    assert.match(tblMatch[0], /<w:jc\s+w:val=["']left["']\s*\/?>/i, `${label}: table cells must use left alignment`);

    const paragraphs = xml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gi) || [];
    assert.ok(paragraphs.length > 0, `${label}: must contain paragraphs`);

    const titlePara = paragraphs.find(p => extractParagraphText(p).includes("KẾ HOẠCH BÀI DẠY"));
    assert.ok(titlePara, `${label}: must contain title paragraph`);
    assert.match(titlePara, /<w:jc\s+w:val=["']center["']\s*\/?>/i, `${label}: title must preserve center alignment`);

    const datePara = paragraphs.find(p => extractParagraphText(p).includes("Ngày 23 tháng 11 năm 2026"));
    assert.ok(datePara, `${label}: must contain date paragraph`);
    assert.match(datePara, /<w:jc\s+w:val=["']right["']\s*\/?>/i, `${label}: date must preserve right alignment`);

    const sigPara = paragraphs.find(p => /Giáo viên\s*(?::|soạn)/i.test(extractParagraphText(p)));
    assert.ok(sigPara, `${label}: must contain signature paragraph`);
    assert.match(sigPara, /<w:jc\s+w:val=["']right["']\s*\/?>/i, `${label}: signature must preserve right alignment`);

    const brTags = xml.match(/<w:br\b[^>]*>/gi) || [];
    assert.ok(brTags.length >= 1, `${label}: must keep page break`);
    for (const br of brTags) {
      assert.match(br, /\bw:type=["']page["']/i, `${label}: only page breaks allowed, found soft break: ${br}`);
    }

    for (const p of paragraphs) {
      if (/<w:tab(?:\s|\/|>)/i.test(p)) continue;
      const pText = extractParagraphText(p);
      if (!pText) continue;
      assert.doesNotMatch(pText, /^\s/, `${label}: paragraph must not start with whitespace: "${pText}"`);
      assert.doesNotMatch(
        pText,
        /[ \t\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]{2,}/,
        `${label}: paragraph must not contain repeated spaces: "${pText}"`
      );
    }

    assert.ok(xml.includes("4 + 2 = 6"), `${label}: must contain normalized "4 + 2 = 6"`);
    assert.ok(xml.includes("8 + 2 = 10"), `${label}: must contain normalized "8 + 2 = 10"`);
  }

  // Case A: Template with detailed placeholders + both/distribute + soft/page breaks + center title + right date/signature
  const placeholderTemplateXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve">  Bước 1:   Tính   8+2=10</w:t><w:br/><w:t xml:space="preserve">  Bước 2:   4 +2 = 6</w:t><w:br w:type="textWrapping"/><w:t xml:space="preserve">  Bước 3:   Kiểm   tra</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="distribute"/></w:pPr><w:r><w:t xml:space="preserve">  Ghi   chú   phân   bổ</w:t></w:r></w:p>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT:</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>- [Yêu cầu cần đạt của bài học]</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve">  Hoạt động   của   giáo viên</w:t><w:br/><w:t xml:space="preserve">  (Chi tiết)</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="distribute"/></w:pPr><w:r><w:t xml:space="preserve">  Hoạt động   của   học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>1. Khởi động</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t></w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc>
          <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>- [Nội dung GV thực hiện]</w:t></w:r></w:p>
          <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>- [Nội dung GV thực hiện]</w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>- [HS thực hiện/trả lời]</w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Ngày 23 tháng 11 năm 2026</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Giáo viên: Nguyễn Văn A</w:t></w:r></w:p>
  </w:body>
</w:document>
  `.trim();

  const editedPlaceholderXml = editDocumentXml(placeholderTemplateXml, {
    plan: {
      identity: { lessonTitle: "Phép cộng", subject: "Toán", grade: 1 },
      requirements: { competencies: [{ category: "specific", name: "  Biết   tính   4 +2 = 6" }] },
      activities: [
        {
          name: "Khởi động",
          teacherActions: "\n  Bài giải:\n  4 +2 = 6",
          studentActions: "  HS   trả lời   8+2=10"
        }
      ]
    },
    scheduleItem: { lesson_title: "Phép cộng", subject: "Toán" },
    analysis: {
      mappings: {
        requirementsSection: { startParagraphIndex: 4, endParagraphIndex: 5 },
        activityTable: { tableIndex: 0 }
      }
    }
  });

  assertFormattingClean(editedPlaceholderXml, "Detailed placeholder template");
  assert.doesNotMatch(editedPlaceholderXml, /\[Nội dung GV thực hiện\]/);
  assert.doesNotMatch(editedPlaceholderXml, /\[HS thực hiện\/trả lời\]/);
  assert.match(editedPlaceholderXml, /Bước 1: Tính 8 \+ 2 = 10/);
  assert.match(editedPlaceholderXml, /Bước 2: 4 \+ 2 = 6/);

  // Case B: Normal prototype-row activity table with "\n  Bài giải:\n  4 +2 = 6"
  const normalTableTemplateXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve">  Ôn   tập   8+2=10</w:t><w:br/><w:t xml:space="preserve">  Kiểm   tra   10-4=6</w:t></w:r></w:p>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve">  Hoạt động   GV</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="distribute"/></w:pPr><w:r><w:t xml:space="preserve">  Hoạt động   HS</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t>Mẫu GV</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="distribute"/></w:pPr><w:r><w:t>Mẫu HS</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Người duyệt</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Giáo viên soạn</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:t>Ngày 23 tháng 11 năm 2026</w:t></w:r></w:p>
  </w:body>
</w:document>
  `.trim();

  const normalTableMapping = {
    tableIndex: 0,
    prototypeRowIndex: 1,
    activityStartRow: 1,
    activityEndRow: 1,
    teacherColumn: 0,
    studentColumn: 1
  };
  const normalActivities = [
    {
      name: "Luyện tập",
      teacherActions: "\n  Bài giải:\n  4 +2 = 6",
      studentActions: "  HS   trả lời   8+2=10"
    }
  ];

  // Direct renderActivityTableInDocumentXml check on generated activity row
  const directTableXml = renderActivityTableInDocumentXml(normalTableTemplateXml, normalTableMapping, normalActivities);
  const directRows = directTableXml.match(/<w:tr(?:\s[^>]*)?>[\s\S]*?<\/w:tr>/gi) || [];
  assert.strictEqual(directRows.length, 3, "Must preserve header, generated activity row, and trailing signature row");
  assert.doesNotMatch(directRows[1], /w:val=["'](?:both|distribute)["']/i, "Generated activity row must not use both/distribute");
  assert.doesNotMatch(directRows[1], /<w:br\b/i, "Generated activity row must split newlines into <w:p> instead of <w:br/>");
  const generatedParas = directRows[1].match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gi) || [];
  assert.ok(generatedParas.some(p => extractParagraphText(p) === "Bài giải:"));
  assert.ok(generatedParas.some(p => extractParagraphText(p) === "4 + 2 = 6"));
  assert.ok(generatedParas.some(p => extractParagraphText(p) === "HS trả lời 8 + 2 = 10"));

  // Full editDocumentXml check on normal table template
  const editedNormalXml = editDocumentXml(normalTableTemplateXml, {
    plan: {
      identity: { lessonTitle: "Luyện tập", subject: "Toán", grade: 1 },
      activities: normalActivities
    },
    scheduleItem: { lesson_title: "Luyện tập", subject: "Toán" },
    analysis: {
      mappings: {
        activityTable: normalTableMapping
      }
    }
  });

  assertFormattingClean(editedNormalXml, "Normal activity table template");
  assert.match(editedNormalXml, /10 - 4 = 6/);

  // Case C: createBuiltinLessonPlanDocxV2 multi-line splitting & normalization
  const builtinBuf = await createBuiltinLessonPlanDocxV2(
    {
      identity: { lessonTitle: "Phép cộng", subject: "Toán", grade: 1 },
      requirements: {
        competencies: [{ category: "specific", name: "  Biết cộng:\n  4 +2 = 6" }]
      },
      materials: {
        teacher: ["  Bảng phụ:\n  8+2=10"]
      },
      activities: [
        {
          activityNumber: 1,
          name: "Thực hành",
          teacherActions: "  Bài giải:\n  4 +2 = 6\n  8+2=10",
          studentActions: "  HS làm:\n  10-4=6",
          expectedProducts: "  Kết quả:\n  4 +2 = 6",
          questions: ["  Hỏi:\n  4 +2 = 6?"]
        }
      ]
    },
    { canonical_subject: "Toán", lesson_title: "Phép cộng" },
    { grade: 1 }
  );

  const builtinZip = await JSZip.loadAsync(builtinBuf);
  const builtinDocXml = await builtinZip.file("word/document.xml").async("string");
  assert.doesNotMatch(builtinDocXml, /<w:br\b/i, "Builtin DOCX must not contain <w:br/> tags");
  assert.doesNotMatch(builtinDocXml, /w:val=["'](?:both|distribute)["']/i, "Builtin DOCX must not contain both/distribute alignment");

  const builtinTMatches = builtinDocXml.match(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi) || [];
  assert.ok(builtinTMatches.length > 0, "Builtin DOCX must contain <w:t> elements");
  for (const tTag of builtinTMatches) {
    assert.doesNotMatch(tTag, /[\r\n]/, `Builtin DOCX <w:t> must not contain newlines: ${tTag}`);
  }

  const builtinParas = builtinDocXml.match(/<w:p(?:\s[^>]*)?>[\s\S]*?<\/w:p>/gi) || [];
  const builtinParaTexts = builtinParas.map(extractParagraphText);
  assert.ok(builtinParaTexts.includes("Bài giải:"), "Builtin DOCX must split 'Bài giải:' into its own <w:p>");
  assert.ok(builtinParaTexts.includes("4 + 2 = 6"), "Builtin DOCX must split normalized '4 + 2 = 6' into its own <w:p>");
  assert.ok(builtinParaTexts.includes("8 + 2 = 10"), "Builtin DOCX must split normalized '8 + 2 = 10' into its own <w:p>");
  assert.ok(builtinParaTexts.includes("10 - 4 = 6"), "Builtin DOCX must split normalized '10 - 4 = 6' into its own <w:p>");
});

test("13. QA edge cases: parenthesized math normalization with dates preserved, self-closing <w:p/> and <w:r/> before soft breaks in table rendering, and <w:drawing><w:txbxContent> preservation with 14pt runs", () => {
  const {
    normalizeMathOperatorSpacing,
    normalizeLessonContentText
  } = require("../../src/teacher/utils");
  const { renderActivityTableInDocumentXml } = require("../../src/teacher/word-renderer/ooxmlTableRenderer");
  const { editDocumentXml } = require("../../src/teacher/word-renderer/ooxmlDocumentEditor");
  const { extractOpenParagraphsSafely } = require("../../src/teacher/word-renderer/ooxmlTextWriter");

  function extractParagraphText(pXml) {
    const texts = [];
    const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gi;
    let m;
    while ((m = tRegex.exec(pXml)) !== null) {
      texts.push(m[1]);
    }
    return texts.join("");
  }

  function assertBalancedXmlTags(xml, tagNames, label) {
    for (const tagName of tagNames) {
      const escaped = tagName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const regex = new RegExp(
        `<(\\/?)(${escaped})(?=[/>\\s])((?:\\s(?:[^>"'/]|"[^"]*"|'[^']*'|\\/(?!>))*)?)(\\/?)>`,
        "gi"
      );
      let openCount = 0;
      let closeCount = 0;
      let depth = 0;
      let m;
      while ((m = regex.exec(xml)) !== null) {
        const isClosing = m[1] === "/";
        const isSelfClosing = !isClosing && m[4] === "/";
        if (isSelfClosing) continue;
        if (!isClosing) {
          openCount++;
          depth++;
        } else {
          closeCount++;
          depth--;
          assert.ok(depth >= 0, `${label}: unexpected closing </${tagName}>`);
        }
      }
      assert.strictEqual(openCount, closeCount, `${label}: <${tagName}> open/close mismatch (${openCount} vs ${closeCount})`);
      assert.strictEqual(depth, 0, `${label}: <${tagName}> unclosed elements remaining (${depth})`);
    }
  }

  function extractAllOpenElementsBalanced(xml, tagName) {
    const escaped = tagName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    const regex = new RegExp(
      `<(\\/?)(${escaped})(?=[/>\\s])((?:\\s(?:[^>"'/]|"[^"]*"|'[^']*'|\\/(?!>))*)?)(\\/?)>`,
      "gi"
    );
    const stack = [];
    const elements = [];
    let m;
    while ((m = regex.exec(xml)) !== null) {
      const isClosing = m[1] === "/";
      const isSelfClosing = !isClosing && m[4] === "/";
      if (isSelfClosing) continue;
      if (!isClosing) {
        stack.push({
          startIndex: m.index,
          openTagEnd: regex.lastIndex,
          openTag: m[0],
          attrs: m[3] || ""
        });
      } else {
        assert.ok(stack.length > 0, `Unexpected closing </${tagName}> at ${m.index}`);
        const openInfo = stack.pop();
        const endIndex = regex.lastIndex;
        elements.push({
          startIndex: openInfo.startIndex,
          endIndex,
          openTag: openInfo.openTag,
          attrs: openInfo.attrs,
          closeTag: m[0],
          innerXml: xml.slice(openInfo.openTagEnd, m.index),
          fullMatch: xml.slice(openInfo.startIndex, endIndex)
        });
      }
    }
    assert.strictEqual(stack.length, 0, `Unclosed <${tagName}> elements remaining (${stack.length})`);
    return elements.sort((a, b) => a.startIndex - b.startIndex);
  }

  function findDirectChildElements(innerXml, targetTagName) {
    const targetLower = targetTagName.toLowerCase();
    const tagRegex = /<(\/?)([a-zA-Z0-9:_-]+)(?=[/>\s])((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)(\/?)>/g;
    const children = [];
    let depth = 0;
    let activeOpen = null;
    let m;
    while ((m = tagRegex.exec(innerXml)) !== null) {
      const isClosing = m[1] === "/";
      const tagLower = m[2].toLowerCase();
      const isSelfClosing = !isClosing && m[4] === "/";

      if (isSelfClosing) {
        if (depth === 0 && tagLower === targetLower) {
          children.push({
            isSelfClosing: true,
            openTag: m[0],
            attrs: m[3] || "",
            innerXml: "",
            fullMatch: m[0]
          });
        }
        continue;
      }

      if (!isClosing) {
        if (depth === 0 && tagLower === targetLower) {
          activeOpen = {
            startIndex: m.index,
            openTagEnd: tagRegex.lastIndex,
            openTag: m[0],
            attrs: m[3] || ""
          };
        }
        depth++;
      } else {
        depth--;
        assert.ok(depth >= 0, `Unexpected closing </${m[2]}> inside parent innerXml`);
        if (depth === 0 && activeOpen) {
          assert.strictEqual(tagLower, targetLower, `Mismatched closing </${m[2]}> for <${targetTagName}>`);
          children.push({
            isSelfClosing: false,
            openTag: activeOpen.openTag,
            attrs: activeOpen.attrs,
            innerXml: innerXml.slice(activeOpen.openTagEnd, m.index),
            fullMatch: innerXml.slice(activeOpen.startIndex, tagRegex.lastIndex)
          });
          activeOpen = null;
        }
      }
    }
    assert.strictEqual(depth, 0, "Unclosed child elements inside innerXml");
    return children;
  }

  function assertNoOrphanRPr(xml, label) {
    const tagRegex = /<(\/?)([a-zA-Z0-9:_-]+)(?=[/>\s])((?:\s(?:[^>"'/]|"[^"]*"|'[^']*'|\/(?!>))*)?)(\/?)>/g;
    const stack = [];
    let m;
    while ((m = tagRegex.exec(xml)) !== null) {
      const isClosing = m[1] === "/";
      const tagLower = m[2].toLowerCase();
      const isSelfClosing = !isClosing && m[4] === "/";

      if (tagLower === "w:rpr" && !isClosing) {
        const parentTag = stack.length > 0 ? stack[stack.length - 1] : null;
        assert.strictEqual(
          parentTag,
          "w:r",
          `${label}: <w:rPr> must only appear directly inside <w:r>, found inside <${parentTag || "root"}>`
        );
      }

      if (isSelfClosing) continue;
      if (!isClosing) {
        stack.push(tagLower);
      } else {
        assert.ok(stack.length > 0, `${label}: unexpected closing </${m[2]}>`);
        const popped = stack.pop();
        assert.strictEqual(popped, tagLower, `${label}: mismatched closing </${m[2]}> for <${popped}>`);
      }
    }
    assert.strictEqual(stack.length, 0, `${label}: unclosed XML tags remaining: ${stack.join(",")}`);

    const openParagraphs = extractAllOpenElementsBalanced(xml, "w:p");
    for (const p of openParagraphs) {
      assert.strictEqual(
        findDirectChildElements(p.innerXml, "w:rPr").length,
        0,
        `${label}: <w:p> must not contain direct <w:rPr>: ${p.fullMatch}`
      );
    }
  }

  function assertAllOpenRunsHaveDirect14ptRPr(xml, label) {
    const openRuns = extractAllOpenElementsBalanced(xml, "w:r");
    assert.ok(openRuns.length >= 2, `${label}: document must contain open <w:r> runs`);
    for (const r of openRuns) {
      const directRPrs = findDirectChildElements(r.innerXml, "w:rPr");
      assert.strictEqual(
        directRPrs.length,
        1,
        `${label}: open <w:r> must have exactly 1 direct <w:rPr>: ${r.fullMatch}`
      );
      const rPr = directRPrs[0];
      assert.strictEqual(
        rPr.isSelfClosing,
        false,
        `${label}: direct <w:rPr> must be expanded (not self-closing): ${r.fullMatch}`
      );
      const directSz = findDirectChildElements(rPr.innerXml, "w:sz");
      const directSzCs = findDirectChildElements(rPr.innerXml, "w:szCs");
      assert.ok(
        directSz.some(el => el.fullMatch === '<w:sz w:val="28"/>'),
        `${label}: open <w:r> must have <w:sz w:val="28"/> directly inside <w:rPr>: ${r.fullMatch}`
      );
      assert.ok(
        directSzCs.some(el => el.fullMatch === '<w:szCs w:val="28"/>'),
        `${label}: open <w:r> must have <w:szCs w:val="28"/> directly inside <w:rPr>: ${r.fullMatch}`
      );
    }
    return openRuns;
  }

  // 13A. Parenthesized math before '=' and full date preservation
  assert.strictEqual(normalizeMathOperatorSpacing("(4+2)×(5-3)=12"), "(4 + 2) × (5 - 3) = 12");
  assert.strictEqual(normalizeLessonContentText("  (4+2)×(5-3)=12  "), "(4 + 2) × (5 - 3) = 12");
  assert.strictEqual(normalizeMathOperatorSpacing("2026-11-23 = hôm nay"), "2026-11-23 = hôm nay");
  assert.strictEqual(normalizeMathOperatorSpacing("23-11-2026 = hôm nay"), "23-11-2026 = hôm nay");
  assert.strictEqual(normalizeLessonContentText("  2026-11-23 = hôm nay  "), "2026-11-23 = hôm nay");
  assert.strictEqual(normalizeLessonContentText("  23-11-2026 = hôm nay  "), "23-11-2026 = hôm nay");

  // 13B. Self-closing <w:p w:rsidR="001"/> and <w:r w:rsidR="002"/> before soft-break runs in table cells
  const tableWithSelfClosingXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc>
          <w:p w:rsidR="001"/>
          <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r w:rsidR="002"/><w:r><w:t xml:space="preserve">  [Nội dung GV thực hiện]  </w:t></w:r></w:p>
        </w:tc>
        <w:tc>
          <w:p w:rsidR="003"/>
          <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r w:rsidR="004"/><w:r><w:t xml:space="preserve">  [HS thực hiện/trả lời]  </w:t><w:br/><w:t xml:space="preserve">  8+2=10  </w:t></w:r></w:p>
        </w:tc>
      </w:tr>
    </w:tbl>
  </w:body>
</w:document>
  `.trim();

  const renderedTableXml = renderActivityTableInDocumentXml(
    tableWithSelfClosingXml,
    { tableIndex: 0 },
    [
      {
        name: "Luyện tập",
        teacherActions: "  Bài giải:  \n  4 +2 = 6  ",
        studentActions: "  HS   làm   bài  "
      }
    ]
  );

  assertBalancedXmlTags(renderedTableXml, ["w:p", "w:r"], "Table with self-closing tags");
  assert.ok(renderedTableXml.includes('<w:p w:rsidR="001"/>'), 'Must preserve self-closing <w:p w:rsidR="001"/>');
  assert.ok(renderedTableXml.includes('<w:r w:rsidR="002"/>'), 'Must preserve self-closing <w:r w:rsidR="002"/>');
  assert.doesNotMatch(renderedTableXml, /<w:br\b/i, "Rendered table must have 0 <w:br/>");
  assert.doesNotMatch(renderedTableXml, /w:val=["']both["']/i, 'Rendered table must have 0 w:val="both"');

  const tableParaTexts = extractOpenParagraphsSafely(renderedTableXml).map(p => extractParagraphText(p.rawXml));
  assert.ok(tableParaTexts.includes("Bài giải:"), "Must split 'Bài giải:' cleanly");
  assert.ok(tableParaTexts.includes("4 + 2 = 6"), "Must split '4 + 2 = 6' cleanly");
  assert.ok(tableParaTexts.includes("8 + 2 = 10"), "Must split '8 + 2 = 10' cleanly");
  for (const lineText of tableParaTexts) {
    if (!lineText) continue;
    assert.doesNotMatch(lineText, /^\s|\s$/, `Split table line must not have leading/trailing whitespace: "${lineText}"`);
  }

  // 13C. Paragraph with <w:drawing><w:txbxContent><w:p>...</w:p></w:txbxContent></w:drawing> + <w:r> containing <w:br/> and 4 +2 = 6
  const drawingTemplateXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p>
      <w:pPr><w:jc w:val="both"/></w:pPr>
      <w:r>
        <w:drawing>
          <w:txbxContent>
            <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>Hộp văn bản gốc</w:t></w:r></w:p>
          </w:txbxContent>
        </w:drawing>
      </w:r>
      <w:r><w:br/><w:t xml:space="preserve">  4 +2 = 6  </w:t></w:r>
    </w:p>
  </w:body>
</w:document>
  `.trim();

  const editedDrawingXml = editDocumentXml(drawingTemplateXml, {
    plan: {
      identity: { lessonTitle: "Phép cộng", subject: "Toán", grade: 1 },
      activities: []
    },
    scheduleItem: { lesson_title: "Phép cộng", subject: "Toán" },
    analysis: { mappings: {} }
  });

  assert.doesNotMatch(editedDrawingXml, /<w:br\b/i, "Drawing document must have 0 <w:br/>");
  assert.match(
    editedDrawingXml,
    /<w:drawing>[\s\S]*?<w:txbxContent>[\s\S]*?<w:p>[\s\S]*?Hộp văn bản gốc[\s\S]*?<\/w:p>[\s\S]*?<\/w:txbxContent>[\s\S]*?<\/w:drawing>/,
    "Must preserve content inside <w:drawing><w:txbxContent><w:p>...</w:p></w:txbxContent></w:drawing>"
  );
  assert.ok(editedDrawingXml.includes("4 + 2 = 6"), "Must contain normalized '4 + 2 = 6'");
  assertBalancedXmlTags(editedDrawingXml, ["w:p", "w:r", "w:rPr"], "Drawing + txbxContent document");
  assertNoOrphanRPr(editedDrawingXml, "Drawing + txbxContent document");

  const drawingParas = extractOpenParagraphsSafely(editedDrawingXml).map(p => extractParagraphText(p.rawXml));
  assert.ok(drawingParas.includes("4 + 2 = 6"), "Split trailing run after drawing must produce clean '4 + 2 = 6' paragraph");

  const drawingRuns = assertAllOpenRunsHaveDirect14ptRPr(editedDrawingXml, "Drawing + txbxContent document");
  assert.strictEqual(drawingRuns.length, 3, "Drawing + txbxContent document must have 3 open <w:r> runs (outer drawing, inner txbxContent, trailing math)");
  assert.ok(
    drawingRuns.some(r => extractParagraphText(r.innerXml) === "Hộp văn bản gốc" && !r.innerXml.includes("<w:drawing")),
    "Nested <w:r> inside <w:txbxContent> containing 'Hộp văn bản gốc' must individually pass 14pt <w:rPr> check"
  );
  assert.ok(
    drawingRuns.some(r => extractParagraphText(r.innerXml) === "4 + 2 = 6"),
    "Trailing <w:r> containing '4 + 2 = 6' must individually pass 14pt <w:rPr> check"
  );
  const szVals = [...editedDrawingXml.matchAll(/<w:sz(?:Cs)?\s+[^>]*w:val="([^"]*)"/gi)].map(m => m[1]);
  assert.ok(szVals.length > 0 && szVals.every(v => v === "28"), `All font sizes must be 14pt (28), got: ${szVals.join(",")}`);

  // 13D. Mixed tree with self-closing <w:p/>, <w:r/>, <w:rPr w:foo="1"/>, empty <w:r></w:r>, sz-without-szCs/rFonts run, and <w:drawing><w:txbxContent> + soft-break run
  const mixedRunTreeXml = `
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p w:rsidR="001"/>
    <w:p><w:r w:rsidR="002"/><w:r><w:rPr w:foo="1"/><w:t>Hi</w:t></w:r><w:r></w:r></w:p>
    <w:p><w:r><w:rPr><w:b/><w:sz w:val="24"/></w:rPr><w:t>Cỡ 12</w:t></w:r></w:p>
    <w:p><w:drawing><w:txbxContent><w:p><w:r><w:t>Hộp văn bản gốc</w:t></w:r></w:p></w:txbxContent></w:drawing><w:r><w:t>Ngoài</w:t><w:br/><w:t>  4 +2 = 6  </w:t></w:r></w:p>
  </w:body>
</w:document>
  `.trim();

  const editedMixedXml = editDocumentXml(mixedRunTreeXml, {
    plan: {
      identity: { lessonTitle: "Phép cộng", subject: "Toán", grade: 1 },
      activities: []
    },
    scheduleItem: { lesson_title: "Phép cộng", subject: "Toán" },
    analysis: { mappings: {} }
  });

  assertBalancedXmlTags(editedMixedXml, ["w:p", "w:r", "w:rPr"], "Mixed run tree");
  assert.ok(editedMixedXml.includes('<w:p w:rsidR="001"/>'), 'Mixed tree must preserve self-closing <w:p w:rsidR="001"/>');
  assert.ok(editedMixedXml.includes('<w:r w:rsidR="002"/>'), 'Mixed tree must preserve self-closing <w:r w:rsidR="002"/>');
  assert.doesNotMatch(editedMixedXml, /<w:br\b/i, "Mixed tree must have 0 <w:br/>");
  assertNoOrphanRPr(editedMixedXml, "Mixed tree");

  const mixedRuns = assertAllOpenRunsHaveDirect14ptRPr(editedMixedXml, "Mixed tree");
  assert.strictEqual(mixedRuns.length, 6, "Mixed tree must have exactly 6 open <w:r> runs (excluding self-closing <w:r w:rsidR=\"002\"/>)");

  const hiRun = mixedRuns.find(r => extractParagraphText(r.innerXml) === "Hi");
  assert.ok(hiRun, "Mixed tree must keep run containing 'Hi'");
  const hiRPr = findDirectChildElements(hiRun.innerXml, "w:rPr")[0];
  assert.match(hiRPr.openTag, /\bw:foo="1"/, "Expanded <w:rPr w:foo=\"1\"/> must preserve w:foo=\"1\" attribute");

  const co12Run = mixedRuns.find(r => extractParagraphText(r.innerXml) === "Cỡ 12");
  assert.ok(co12Run, "Mixed tree must keep run containing 'Cỡ 12'");
  const co12RPr = findDirectChildElements(co12Run.innerXml, "w:rPr")[0];
  assert.ok(co12RPr, "Run 'Cỡ 12' must have direct <w:rPr>");
  assert.strictEqual(
    findDirectChildElements(co12RPr.innerXml, "w:b").length,
    1,
    "Run 'Cỡ 12' must preserve <w:b/> inside <w:rPr>"
  );
  assert.ok(
    co12RPr.innerXml.includes("<w:rFonts"),
    "Run 'Cỡ 12' <w:rPr> must backfill <w:rFonts"
  );
  assert.strictEqual(
    findDirectChildElements(co12RPr.innerXml, "w:rFonts").length,
    1,
    "Run 'Cỡ 12' <w:rPr> must have exactly 1 direct <w:rFonts>"
  );
  assert.ok(
    co12RPr.innerXml.includes('<w:sz w:val="28"/>'),
    "Run 'Cỡ 12' <w:rPr> must normalize <w:sz w:val=\"24\"/> to <w:sz w:val=\"28\"/>"
  );
  assert.strictEqual(
    findDirectChildElements(co12RPr.innerXml, "w:sz").length,
    1,
    "Run 'Cỡ 12' <w:rPr> must have exactly 1 direct <w:sz>"
  );
  assert.ok(
    co12RPr.innerXml.includes('<w:szCs w:val="28"/>'),
    "Run 'Cỡ 12' <w:rPr> must backfill <w:szCs w:val=\"28\"/>"
  );
  assert.strictEqual(
    findDirectChildElements(co12RPr.innerXml, "w:szCs").length,
    1,
    "Run 'Cỡ 12' <w:rPr> must have exactly 1 direct <w:szCs>"
  );

  const emptyOpenRun = mixedRuns.find(
    r => findDirectChildElements(r.innerXml, "w:t").length === 0 && !r.innerXml.includes("<w:drawing")
  );
  assert.ok(emptyOpenRun, "Mixed tree must keep empty open <w:r></w:r> with 14pt <w:rPr>");

  const txbxRun = mixedRuns.find(
    r => extractParagraphText(r.innerXml) === "Hộp văn bản gốc" && !r.innerXml.includes("<w:drawing")
  );
  assert.ok(txbxRun, "Mixed tree must keep nested run containing 'Hộp văn bản gốc' inside <w:txbxContent>");

  const outsideRun = mixedRuns.find(r => extractParagraphText(r.innerXml) === "Ngoài");
  assert.ok(outsideRun, "Mixed tree must keep run containing 'Ngoài'");

  const mathRun = mixedRuns.find(r => extractParagraphText(r.innerXml) === "4 + 2 = 6");
  assert.ok(mathRun, "Mixed tree must normalize and split run containing '4 + 2 = 6'");

  const mixedParas = extractOpenParagraphsSafely(editedMixedXml).map(p => extractParagraphText(p.rawXml));
  assert.ok(mixedParas.includes("4 + 2 = 6"), "Mixed tree must split '4 + 2 = 6' into its own paragraph");
  const mixedSzVals = [...editedMixedXml.matchAll(/<w:sz(?:Cs)?\s+[^>]*w:val="([^"]*)"/gi)].map(m => m[1]);
  assert.ok(mixedSzVals.length > 0 && mixedSzVals.every(v => v === "28"), `Mixed tree font sizes must all be 14pt (28), got: ${mixedSzVals.join(",")}`);
});
