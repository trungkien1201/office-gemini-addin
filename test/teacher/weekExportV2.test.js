"use strict";

const test = require("node:test");
const assert = require("node:assert");
const fs = require("fs");
const path = require("path");
const os = require("os");
const JSZip = require("jszip");

const {
  WEEK_EXPORT_V2_VERSION,
  createBuiltinLessonPlanDocxV2,
  renderWeekRunItemDocx,
  buildWeekSummaryDocx,
  buildInspectionReportHtml,
  packageWeekRunZip
} = require("../../src/teacher/week-export/weekExporterV2");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { WeekRunOrchestrator } = require("../../src/teacher/week-orchestrator/weekRunOrchestrator");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

function createTestContext() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher-v2-export-test-"));
  const storage = new TeacherStorage(path.join(tmpDir, "storage"));
  const db = new TeacherDatabase(path.join(tmpDir, "test.db"));
  return {
    tmpDir,
    storage,
    db,
    cleanup() {
      try {
        db.close();
      } catch (_) {}
      try {
        fs.rmSync(tmpDir, { recursive: true, force: true });
      } catch (_) {}
    }
  };
}

function createSampleLessonPlanV2() {
  return {
    identity: {
      subject: "Tiếng Việt",
      grade: 3,
      lessonTitle: "Ngày gặp lại",
      lessonPart: "T1",
      totalDurationMinutes: 35,
      bookSeriesId: "ket-noi-tri-thuc"
    },
    requirements: {
      competencies: [
        { category: "specific", description: "Đọc đúng và trôi chảy bài đọc Ngày gặp lại." },
        { category: "general", description: "Tự chủ và tự học trong giải quyết nhiệm vụ." }
      ],
      qualities: ["Yêu quý trường lớp, bạn bè và thầy cô giáo."]
    },
    materials: {
      teacher: ["Sách giáo khoa Tiếng Việt 3 tập 1", "Tranh minh họa bài đọc"],
      students: ["Sách giáo khoa, vở ghi chép"]
    },
    activities: [
      {
        activityNumber: 1,
        name: "Khởi động",
        phase: "warmup",
        durationMinutes: 5,
        teacherActions: "GV cho HS nghe bài hát Niềm vui của em và trả lời câu hỏi.",
        studentActions: "HS hào hứng hát và trao đổi cảm xúc về ngày tựu trường.",
        assessment: "Quan sát thái độ hào hứng của học sinh.",
        expectedProducts: "Câu trả lời đúng trọng tâm về cảm xúc ngày gặp lại.",
        differentiation: "Khích lệ học sinh nhút nhát phát biểu.",
        sourceReferences: []
      },
      {
        activityNumber: 2,
        name: "Luyện đọc đúng",
        phase: "practice",
        durationMinutes: 15,
        teacherActions: "GV đọc mẫu toàn bài, hướng dẫn ngắt nghỉ câu dài và luyện từ khó.",
        studentActions: "HS lắng nghe, luyện đọc nối tiếp câu và đọc đoạn theo nhóm.",
        assessment: "Đánh giá khả năng đọc chuẩn xác từ khó.",
        expectedProducts: "Đọc trôi chảy các từ ngữ khó và ngắt nghỉ đúng dấu câu.",
        differentiation: "Hỗ trợ học sinh đọc chậm luyện phát âm từ khó.",
        sourceReferences: []
      },
      {
        activityNumber: 3,
        name: "Tìm hiểu bài và luyện đọc lại",
        phase: "application",
        durationMinutes: 15,
        teacherActions: "GV đặt câu hỏi tìm hiểu nội dung bài học và tổ chức thi đọc diễn cảm.",
        studentActions: "HS thảo luận nhóm trả lời câu hỏi và thi đọc diễn cảm trước lớp.",
        assessment: "Đánh giá mức độ hiểu nội dung và ngữ điệu đọc.",
        expectedProducts: "Hiểu được tình cảm gắn bó của bạn bè trong ngày gặp lại.",
        differentiation: "Phân công bạn đọc tốt kèm bạn đọc còn lúng túng.",
        sourceReferences: []
      }
    ],
    adjustmentsAfterLesson: "Cần chú ý hỗ trợ thêm nhóm học sinh đọc chậm ở đoạn 2.",
    blueprintRef: {
      groupKey: "tv_ngay_gap_lai",
      continuityDirective: "Tiết 1 tập trung đọc chuẩn xác, làm tiền đề cho tiết 2 tìm hiểu sâu."
    }
  };
}

test("V2 Word: createBuiltinLessonPlanDocxV2 generates valid OpenXML buffer", async () => {
  const plan = createSampleLessonPlanV2();
  const scheduleItem = {
    lesson_title: "Ngày gặp lại",
    canonical_subject: "Tiếng Việt",
    lesson_part: "T1",
    schedule_period: 2,
    teaching_date: "2026-09-07"
  };
  const profile = { grade: 3, teacher: "Cô Thu Trang" };

  const buf = await createBuiltinLessonPlanDocxV2(plan, scheduleItem, profile);
  assert.ok(Buffer.isBuffer(buf), "Buffer must be returned");
  assert.ok(buf.length > 1000, "Buffer size must be realistic for DOCX");

  // Validate internal ZIP structure
  const zip = await JSZip.loadAsync(buf);
  assert.ok(zip.file("[Content_Types].xml"), "Must contain [Content_Types].xml");
  assert.ok(zip.file("word/document.xml"), "Must contain word/document.xml");

  const docXml = await zip.file("word/document.xml").async("string");
  assert.ok(docXml.includes("KẾ HOẠCH BÀI DẠY"), "Document must contain title");
  assert.ok(docXml.includes("Ngày gặp lại"), "Document must contain lesson title");
  assert.ok(docXml.includes("Luyện đọc đúng"), "Document must contain activity title");
  assert.ok(docXml.includes("YÊU CẦU CẦN ĐẠT"), "Document must contain section I");
});

test("V2 Word: renderWeekRunItemDocx renders single item and updates DB", async () => {
  const ctx = createTestContext();
  try {
    const run = ctx.db.createWeekRun({
      id: "run-export-test-1",
      weekNumber: 1,
      startDate: "2026-09-07",
      endDate: "2026-09-11"
    });

    const item = ctx.db.createWeekRunItem({
      runId: run.id,
      scheduleItemId: "item-01",
      teachingDate: "2026-09-07",
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 2,
      canonicalSubject: "Tiếng Việt",
      originalSubject: "Tiếng Việt",
      lessonTitle: "Ngày gặp lại",
      lessonPart: "T1",
      lessonType: "reading",
      status: "qa_passed"
    });

    const plan = createSampleLessonPlanV2();
    const planId = "plan-export-test-1";
    ctx.db.saveGeneratedLessonPlan({
      id: planId,
      scheduleItemId: null,
      plan,
      qaStatus: "passed",
      qaWarnings: []
    });

    ctx.db.updateWeekRunItem(item.id, {
      generatedPlanId: planId
    });

    const refreshedItem = ctx.db.getWeekRunItem(item.id);
    const renderRes = await renderWeekRunItemDocx({
      item: refreshedItem,
      run,
      profile: { grade: 3, teacher: "Cô Thu Trang" },
      db: ctx.db,
      storage: ctx.storage
    });

    assert.ok(renderRes.docxArtifactPath, "Must produce docx path");
    assert.ok(fs.existsSync(renderRes.docxArtifactPath), "File must exist on disk");

    const updatedItem = ctx.db.getWeekRunItem(item.id);
    assert.strictEqual(updatedItem.status, "rendered", "Status must be rendered");
    assert.ok(updatedItem.docx_artifact_id, "Must set docx_artifact_id");
  } finally {
    ctx.cleanup();
  }
});

test("V2 Export: buildWeekSummaryDocx generates summary table", async () => {
  const run = { week_number: 1 };
  const items = [
    {
      day_of_week: "Thứ Hai",
      schedule_period: 1,
      canonical_subject: "HĐTN",
      lesson_title: "Chào cờ",
      lesson_part: "-",
      status: "rendered"
    },
    {
      day_of_week: "Thứ Hai",
      schedule_period: 2,
      canonical_subject: "Tiếng Anh",
      lesson_title: "GVBM dạy",
      lesson_part: "-",
      status: "skipped_specialist",
      blocked_reason: "GVBM dạy"
    }
  ];
  const profile = { school: "Tiểu học Dịch Vọng A", teacher: "Thu Trang", grade: 3, className: "3A1" };

  const buf = await buildWeekSummaryDocx({ run, items, profile });
  assert.ok(Buffer.isBuffer(buf));

  const zip = await JSZip.loadAsync(buf);
  const docXml = await zip.file("word/document.xml").async("string");
  assert.ok(docXml.includes("BẢNG TỔNG HỢP KẾ HOẠCH DẠY HỌC TUẦN 1"));
  assert.ok(docXml.includes("Chào cờ"));
  assert.ok(docXml.includes("Bỏ qua (GVBM)"));
});

test("V2 Export: buildInspectionReportHtml generates HTML report", () => {
  const run = { week_number: 1 };
  const items = [
    {
      day_of_week: "Thứ Hai",
      schedule_period: 1,
      canonical_subject: "Tiếng Việt",
      lesson_title: "Ngày gặp lại",
      status: "rendered"
    },
    {
      day_of_week: "Thứ Hai",
      schedule_period: 2,
      canonical_subject: "Tin học",
      lesson_title: "GVBM dạy",
      status: "skipped_specialist"
    }
  ];
  const profile = { school: "Tiểu học Thực Nghiệm", teacher: "Cô Mai", grade: 3, className: "3C" };

  const html = buildInspectionReportHtml({ run, items, profile });
  assert.ok(typeof html === "string");
  assert.ok(html.includes("BÁO CÁO KIỂM TRA CHẤT LƯỢNG GIÁO ÁN TUẦN 1"));
  assert.ok(html.includes("Đã tạo giáo án"));
  assert.ok(html.includes("Bỏ qua (GVBM)"));
  assert.ok(html.includes("Ngày gặp lại"));
});

test("V2 Export: packageWeekRunZip packages complete weekly ZIP with manifest", async () => {
  const ctx = createTestContext();
  try {
    const run = ctx.db.createWeekRun({
      id: "run-pkg-test-1",
      weekNumber: 1,
      startDate: "2026-09-07",
      endDate: "2026-09-11"
    });

    // Item 1: Rendered plan
    const item1 = ctx.db.createWeekRunItem({
      runId: run.id,
      scheduleItemId: "item-pkg-1",
      teachingDate: "2026-09-07",
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 2,
      canonicalSubject: "Tiếng Việt",
      originalSubject: "Tiếng Việt",
      lessonTitle: "Ngày gặp lại",
      lessonPart: "T1",
      lessonType: "reading",
      status: "qa_passed"
    });

    const plan1 = createSampleLessonPlanV2();
    const planId1 = "plan-pkg-1";
    ctx.db.saveGeneratedLessonPlan({
      id: planId1,
      scheduleItemId: null,
      plan: plan1,
      qaStatus: "passed",
      qaWarnings: []
    });
    ctx.db.updateWeekRunItem(item1.id, { generatedPlanId: planId1 });

    // Item 2: Skipped specialist
    const item2 = ctx.db.createWeekRunItem({
      runId: run.id,
      scheduleItemId: "item-pkg-2",
      teachingDate: "2026-09-07",
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 3,
      canonicalSubject: "Tiếng Anh",
      originalSubject: "Tiếng Anh",
      lessonTitle: "GVBM dạy",
      status: "skipped_specialist",
      blockedReason: "GVBM dạy"
    });

    const pkg = await packageWeekRunZip({
      runId: run.id,
      db: ctx.db,
      storage: ctx.storage,
      options: { allowPartial: false }
    });

    assert.strictEqual(pkg.success, true);
    assert.ok(fs.existsSync(pkg.zipArtifactPath), "ZIP file must exist on disk");
    assert.strictEqual(pkg.isPartial, false, "Must be complete export");
    assert.strictEqual(pkg.readyCount, 1);
    assert.strictEqual(pkg.skippedCount, 1);
    assert.strictEqual(pkg.blockedCount, 0);

    // Verify ZIP internal contents
    const zipBuf = fs.readFileSync(pkg.zipArtifactPath);
    const zip = await JSZip.loadAsync(zipBuf);

    assert.ok(zip.file("manifest.json"), "Must contain manifest.json in root");
    const manifestJson = JSON.parse(await zip.file("manifest.json").async("string"));
    assert.strictEqual(manifestJson.scope, "complete");
    assert.strictEqual(manifestJson.stats.total, 2);
    assert.strictEqual(manifestJson.stats.ready, 1);
    assert.strictEqual(manifestJson.stats.skippedSpecialist, 1);

    // Verify entries in folder
    const filesInZip = Object.keys(zip.files);
    assert.ok(filesInZip.some(f => f.includes("Tong_hop_tuan_01.docx")), "Must contain Tong_hop_tuan_01.docx");
    assert.ok(filesInZip.some(f => f.includes("Bao_cao_kiem_tra.html")), "Must contain Bao_cao_kiem_tra.html");
    assert.ok(filesInZip.some(f => f.endsWith(".docx") && f.includes("ThuHai")), "Must contain individual plan in ThuHai folder");
  } finally {
    ctx.cleanup();
  }
});

test("V2 API: POST /export and GET /export/download endpoints work correctly", async () => {
  const ctx = createTestContext();
  try {
    const run = ctx.db.createWeekRun({
      id: "run-api-export-1",
      weekNumber: 1,
      startDate: "2026-09-07",
      endDate: "2026-09-11"
    });

    const item1 = ctx.db.createWeekRunItem({
      runId: run.id,
      scheduleItemId: "item-api-1",
      teachingDate: "2026-09-07",
      dayOfWeek: "Thứ Hai",
      schedulePeriod: 2,
      canonicalSubject: "Tiếng Việt",
      originalSubject: "Tiếng Việt",
      lessonTitle: "Ngày gặp lại",
      lessonPart: "T1",
      lessonType: "reading",
      status: "qa_passed"
    });

    const plan1 = createSampleLessonPlanV2();
    const planId1 = "plan-api-1";
    ctx.db.saveGeneratedLessonPlan({
      id: planId1,
      scheduleItemId: null,
      plan: plan1,
      qaStatus: "passed",
      qaWarnings: []
    });
    ctx.db.updateWeekRunItem(item1.id, { generatedPlanId: planId1 });

    // 1. POST /api/teacher/v2/week-runs/:runId/export
    let postStatusCode = 0;
    let postResponseData = null;
    const postReq = {
      method: "POST",
      body: { allowPartial: true }
    };
    const postRes = {
      writeHead(status, headers) {
        postStatusCode = status;
      },
      end(data) {
        postResponseData = JSON.parse(data);
      }
    };

    await handleTeacherApi(postReq, postRes, `/api/teacher/v2/week-runs/${run.id}/export`, {}, {
      db: ctx.db,
      storage: ctx.storage
    });

    assert.strictEqual(postStatusCode, 200);
    assert.strictEqual(postResponseData.success, true);
    assert.ok(postResponseData.export.zipArtifactPath);

    // 2. GET /api/teacher/v2/week-runs/:runId/export/download
    const EventEmitter = require("events");
    const getReq = {
      method: "GET"
    };
    const getRes = new EventEmitter();
    getRes.statusCode = 200;
    getRes.headers = {};
    getRes.chunks = [];
    getRes.writeHead = function(status, headers = {}) {
      this.statusCode = status;
      this.headers = { ...this.headers, ...headers };
      return this;
    };
    getRes.setHeader = function(k, v) {
      this.headers[k] = v;
      return this;
    };
    getRes.write = function(chunk) {
      if (chunk) this.chunks.push(chunk);
      return true;
    };
    getRes.end = function(chunk) {
      if (chunk) this.chunks.push(chunk);
      this.emit("finish");
      this.emit("close");
      return this;
    };

    await new Promise((resolve, reject) => {
      getRes.on("finish", resolve);
      getRes.on("close", resolve);
      handleTeacherApi(getReq, getRes, `/api/teacher/v2/week-runs/${run.id}/export/download`, {}, {
        db: ctx.db,
        storage: ctx.storage
      }).catch(reject);
    });

    assert.strictEqual(getRes.statusCode, 200);
    assert.strictEqual(getRes.headers["Content-Type"], "application/zip");
    assert.ok(getRes.headers["Content-Disposition"].includes("attachment; filename="));
    assert.ok(getRes.chunks.length > 0, "Must have streamed zip chunks");
  } finally {

    ctx.cleanup();
  }
});
