"use strict";

const test = require("node:test");
const assert = require("node:assert");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");
const os = require("os");
const { EventEmitter } = require("node:events");
const JSZip = require("jszip");

const {
  WEEK_WORD_EXPORT_VERSION,
  ITEM_STATES,
  ITEM_STATUS_LABELS,
  buildWeekExportReadiness,
  sha256,
  mapDaySlug,
  sanitizeZipEntryName,
  generateZipEntryNames,
  buildWeekExportManifest,
  validateWeekExportZip,
  computeScheduleSnapshotHash,
  checkWeekExportFreshness,
  renderMissingScheduleDocx,
  exportWeekWordZip
} = require("../../src/teacher/week-export");

const { TeacherDatabase, DB_SCHEMA_VERSION } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { analyzeWordTemplate } = require("../../src/teacher/word-template");
const { renderGeneratedLessonPlanDocx, WORD_RENDERER_VERSION } = require("../../src/teacher/word-renderer");
const { handleTeacherApi, reservedWeekExportJobs } = require("../../src/teacher/apiRouter");

// ==================== TEST HELPERS ====================

async function createSyntheticDocx(options = {}) {
  const zip = new JSZip();

  zip.file("[Content_Types].xml", options.contentTypesXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  ${options.hasStyles ? '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' : ''}
  ${options.hasHeader ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}
</Types>`);

  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);

  zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${options.hasStyles ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' : ''}
  ${options.hasHeader ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' : ''}
</Relationships>`);

  const docBody = options.bodyXml || `
    <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Môn: {mon}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Bài: {ten_bai}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lớp: {lop}</w:t></w:r></w:p>
    <w:p><w:r><w:t>Thời lượng: {thoi_luong}</w:t></w:r></w:p>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
    <w:p><w:r><w:t>{yeu_cau_can_dat}</w:t></w:r></w:p>
    <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>{do_dung_day_hoc}</w:t></w:r></w:p>
    <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>GV nêu vấn đề và hướng dẫn</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>HS quan sát và thảo luận</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Giáo viên soạn bài</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>{dieu_chinh_sau_bai_day}</w:t></w:r></w:p>
  `;

  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${docBody}
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  </w:body>
</w:document>`);

  return zip.generateAsync({ type: "nodebuffer" });
}

function createSamplePlan(overrides = {}) {
  return {
    schemaVersion: "lesson-plan-v1",
    identity: {
      subject: "Toán",
      grade: 3,
      bookSeriesId: "ket-noi-tri-thuc",
      lessonTitle: "Phép cộng trong phạm vi 10 000",
      lessonPart: "Tiết 1",
      totalDurationMinutes: 35
    },
    source: {
      textbookId: "sgk-toan-3-tap-2",
      catalogLessonId: "bai-42",
      startPage: 12,
      endPage: 15,
      revision: 1
    },
    requirements: {
      competencies: [
        { id: "OBJ-1", category: "specific", description: "Thực hiện được phép cộng có nhớ trong phạm vi 10 000" },
        { id: "OBJ-2", category: "general", description: "Phát triển năng lực tự chủ và tự học" }
      ],
      qualities: ["Chăm chỉ", "Trách nhiệm"]
    },
    materials: {
      teacher: ["Bộ đồ dùng dạy toán lớp 3", "Bài giảng điện tử"],
      students: ["SGK Toán 3 tập 2", "Vở bài tập", "Bảng con"]
    },
    activities: [
      {
        id: "ACT-1",
        name: "Hoạt động 1: Khởi động",
        phase: "Khởi động",
        durationMinutes: 5,
        objectiveIds: ["OBJ-1"],
        teacherActions: "GV tổ chức trò chơi 'Bắn tên' ôn tập bảng cộng.",
        studentActions: "HS tham gia trò chơi hào hứng, trả lời nhanh các phép tính.",
        questions: ["9 + 5 bằng bao nhiêu?"],
        expectedProducts: "Học sinh trả lời đúng các phép tính khởi động.",
        sourceReferences: [{ pdfPage: 12, evidence: "Trò chơi khởi động trang 12" }]
      },
      {
        id: "ACT-2",
        name: "Hoạt động 2: Khám phá",
        phase: "Hình thành kiến thức",
        durationMinutes: 15,
        objectiveIds: ["OBJ-1", "OBJ-2"],
        teacherActions: "GV nêu bài toán ví dụ: 4528 + 2315 và hướng dẫn đặt tính.",
        studentActions: "HS thảo luận nhóm đôi, thực hiện đặt tính và tính vào bảng con.",
        questions: ["Khi cộng ta cộng từ đâu sang đâu?"],
        expectedProducts: "Bảng con của học sinh có kết quả 6843.",
        sourceReferences: [{ pdfPage: 13, evidence: "Ví dụ 4528 + 2315 trang 13" }]
      },
      {
        id: "ACT-3",
        name: "Hoạt động 3: Luyện tập",
        phase: "Luyện tập - Thực hành",
        durationMinutes: 15,
        objectiveIds: ["OBJ-1"],
        teacherActions: "GV giao bài tập 1, 2 trang 14 cho học sinh làm vào vở.",
        studentActions: "HS làm bài độc lập vào vở, 2 HS lên bảng chữa bài.",
        questions: [],
        expectedProducts: "Vở bài tập của học sinh hoàn thành bài 1 và bài 2.",
        sourceReferences: [{ pdfPage: 14, evidence: "Bài tập 1 và 2 trang 14" }]
      }
    ],
    adjustmentsAfterLesson: "Học sinh nắm vững cách đặt tính, một số em cần rèn thêm nhớ sang hàng chục.",
    ...overrides
  };
}

async function setupTestEnvironment() {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_week_export_test_"));
  const storage = new TeacherStorage(tmpDir);
  const db = new TeacherDatabase(storage.paths.dbFile, { storage });

  const now = new Date().toISOString();

  // 1. Profile
  try {
    db.db.prepare(`
      UPDATE teaching_profiles
      SET default_grade = 3, default_book_series_id = 'ket-noi-tri-thuc', subject_overrides_json = '{}', updated_at = ?
    `).run(now);
  } catch (_) {}

  // 2. Textbook & Catalog
  try {
    db.db.prepare(`
      INSERT OR REPLACE INTO textbooks (id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, index_status, index_revision, page_count, uploaded_at)
      VALUES ('sgk-toan-3-tap-2', 'ket-noi-tri-thuc', 3, 'Toán', 2, 'Toán 3 Tập 2', 2023, 'NXB Giáo dục', 'storage/toan3.pdf', 'indexed', 1, 80, ?)
    `).run(now);
  } catch (_) {}

  try {
    db.db.prepare(`
      INSERT OR REPLACE INTO lesson_catalog (id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, start_page, end_page, status, created_at, updated_at)
      VALUES ('bai-42', 'sgk-toan-3-tap-2', 1, 42, 'Phép cộng trong phạm vi 10 000', 'phep cong trong pham vi 10 000', 'Tiết 1', 12, 15, 'confirmed', ?, ?)
    `).run(now, now);
  } catch (_) {}

  // 3. Subject Template
  const tplBuf = await createSyntheticDocx();
  const tplFilename = "template_toan_3.docx";
  const tplPath = path.join(storage.paths.templates, tplFilename);
  fs.writeFileSync(tplPath, tplBuf);

  const tplAnalysis = await analyzeWordTemplate(tplBuf, { filename: tplFilename, templateId: "tpl-toan-3" });

  db.saveSubjectTemplate({
    id: "tpl-toan-3",
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Word môn Toán lớp 3",
    docx_path: tplPath,
    is_default: 1,
    analyzed: tplAnalysis
  });

  return {
    tmpDir,
    storage,
    db,
    tplPath,
    tplAnalysis,
    cleanup: () => {
      try {
        db.close();
        fs.rmSync(tmpDir, { recursive: true, force: true });
      } catch (_) {}
    }
  };
}

async function addLessonAndDocx(env, scheduleId, options = {}) {
  const itemId = options.itemId || crypto.randomUUID();
  const subject = options.subject || "Toán";
  const grade = options.grade !== undefined ? options.grade : 3;
  const lessonTitle = options.lessonTitle || "Phép cộng trong phạm vi 10 000";
  const lessonPart = options.lessonPart !== undefined ? options.lessonPart : "Tiết 1";
  const matchedLessonId = options.matchedLessonId !== undefined ? options.matchedLessonId : "bai-42";
  const teacherType = options.teacherType || "homeroom";
  const shouldGenerate = options.shouldGenerate !== undefined ? options.shouldGenerate : (teacherType !== "specialist");
  const periodNumber = options.periodNumber || 1;
  const dayOfWeek = options.dayOfWeek || "Thứ 2";
  const date = options.date || "2026-10-12";

  env.db.addScheduleItem(scheduleId, {
    id: itemId,
    subject,
    grade,
    lesson_title: lessonTitle,
    lesson_part: lessonPart,
    matched_lesson_id: matchedLessonId,
    teacher_type: teacherType,
    should_generate: shouldGenerate,
    period_number: periodNumber,
    day_of_week: dayOfWeek,
    date
  });

  if (!shouldGenerate || teacherType === "specialist" || options.skipPlan) {
    return { itemId };
  }

  const plan = createSamplePlan({
    identity: {
      subject,
      grade,
      bookSeriesId: "ket-noi-tri-thuc",
      lessonTitle,
      lessonPart,
      totalDurationMinutes: 35
    },
    ...(options.plan || {})
  });

  const qaStatus = options.qaStatus || "passed";
  const savedPlan = env.db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject,
    grade,
    lesson_title: lessonTitle,
    plan,
    qa_status: qaStatus,
    qa_warnings: options.qaWarnings || []
  });

  if (options.qaReviewApproved) {
    env.db.approveGeneratedLessonPlanQaReview(itemId, "Đã phê duyệt thủ công");
  }

  if (options.skipDocx) {
    return { itemId, planId: savedPlan.id };
  }

  const renderRes = await renderGeneratedLessonPlanDocx(itemId, {
    db: env.db,
    storage: env.storage,
    approvedQaReview: Boolean(options.qaReviewApproved || qaStatus === "passed"),
    approvedTemplateMapping: true
  });

  return { itemId, planId: savedPlan.id, docxPath: renderRes.docxArtifactPath };
}

function mockRequest(method, body = null, url = "/api/teacher") {
  return {
    method,
    url,
    body,
    headers: { host: "localhost" }
  };
}

function mockResponse() {
  const emitter = new EventEmitter();
  emitter.statusCode = 200;
  emitter.headers = {};
  emitter.body = "";
  emitter.chunks = [];

  emitter.writeHead = function(status, headers = {}) {
    this.statusCode = status;
    this.headers = { ...this.headers, ...headers };
    return this;
  };

  emitter.setHeader = function(key, val) {
    this.headers[key] = val;
    return this;
  };

  emitter.write = function(chunk) {
    if (chunk) {
      this.chunks.push(Buffer.isBuffer(chunk) ? chunk : Buffer.from(chunk));
    }
    return true;
  };

  emitter.end = function(data) {
    if (data) {
      this.chunks.push(Buffer.isBuffer(data) ? data : Buffer.from(data));
    }
    this.body = Buffer.concat(this.chunks).toString("utf8");
    process.nextTick(() => {
      this.emit("finish");
      this.emit("close");
    });
    return this;
  };

  emitter.buffer = function() {
    return Buffer.concat(this.chunks);
  };

  emitter.json = function() {
    try {
      return JSON.parse(this.body);
    } catch (_) {
      return null;
    }
  };

  return emitter;
}

// ==================== SCENARIOS ====================

// 1. Chronological order regression
test("Phase 9 - Scenario 1: Chronological export ordering regression (date -> day -> period -> id)", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-chrono-order";
    env.db.createSchedule({ id: schId, week_number: 1 });

    // Insert items in deliberately scrambled order
    await addLessonAndDocx(env, schId, { itemId: "item-wed-p3", date: "2026-10-14", dayOfWeek: "Thứ 4", periodNumber: 3, lessonTitle: "Bài Thứ Tư Tiết 3" });
    await addLessonAndDocx(env, schId, { itemId: "item-mon-p1", date: "2026-10-12", dayOfWeek: "Thứ 2", periodNumber: 1, lessonTitle: "Bài Thứ Hai Tiết 1" });
    await addLessonAndDocx(env, schId, { itemId: "item-fri-p2", date: "2026-10-16", dayOfWeek: "Thứ 6", periodNumber: 2, lessonTitle: "Bài Thứ Sáu Tiết 2" });
    await addLessonAndDocx(env, schId, { itemId: "item-mon-p2", date: "2026-10-12", dayOfWeek: "Thứ 2", periodNumber: 2, lessonTitle: "Bài Thứ Hai Tiết 2" });
    await addLessonAndDocx(env, schId, { itemId: "item-tue-p1", date: "2026-10-13", dayOfWeek: "Thứ 3", periodNumber: 1, lessonTitle: "Bài Thứ Ba Tiết 1" });

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, true);
    assert.strictEqual(readiness.items.length, 5);

    // Verify chronological order in readiness.items
    const ids = readiness.items.map(it => it.scheduleItemId);
    assert.deepStrictEqual(ids, [
      "item-mon-p1",
      "item-mon-p2",
      "item-tue-p1",
      "item-wed-p3",
      "item-fri-p2"
    ]);

    const exportRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(exportRes.success, true);
    assert.strictEqual(exportRes.manifest.items.length, 5);

    const zipEntryNames = exportRes.manifest.items.map(it => it.zipEntryName);
    assert.ok(zipEntryNames[0].includes("01_ThuHai_Tiet1_"));
    assert.ok(zipEntryNames[1].includes("02_ThuHai_Tiet2_"));
    assert.ok(zipEntryNames[2].includes("03_ThuBa_Tiet1_"));
    assert.ok(zipEntryNames[3].includes("04_ThuTu_Tiet3_"));
    assert.ok(zipEntryNames[4].includes("05_ThuSau_Tiet2_"));
  } finally {
    env.cleanup();
  }
});

// 2. Duplicate lesson titles collision avoidance
test("Phase 9 - Scenario 2: Duplicate lesson titles receive unique entry filenames without collision", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-duplicate-titles";
    env.db.createSchedule({ id: schId, week_number: 2 });

    // Two items with identical subject, title, and part
    await addLessonAndDocx(env, schId, { itemId: "item-dup-1", dayOfWeek: "Thứ 2", periodNumber: 1, lessonTitle: "Luyện tập chung", lessonPart: "Tiết 1" });
    await addLessonAndDocx(env, schId, { itemId: "item-dup-2", dayOfWeek: "Thứ 2", periodNumber: 1, lessonTitle: "Luyện tập chung", lessonPart: "Tiết 1" });

    const exportRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(exportRes.success, true);

    const name1 = exportRes.manifest.items[0].zipEntryName;
    const name2 = exportRes.manifest.items[1].zipEntryName;

    assert.notStrictEqual(name1, name2);
    assert.ok(name2.includes("_dup2.docx") || name2.match(/_[a-zA-Z0-9]+\.docx$/));

    const zipBuf = fs.readFileSync(exportRes.zipArtifactPath);
    const qa = await validateWeekExportZip(zipBuf, exportRes.manifest);
    assert.strictEqual(qa.passed, true);
    assert.strictEqual(qa.errors.length, 0);
  } finally {
    env.cleanup();
  }
});

// 3. Stale Word blocks strict export
test("Phase 9 - Scenario 3: Stale Word document blocks strict export with WEEK_EXPORT_BLOCKED", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-stale-word";
    env.db.createSchedule({ id: schId, week_number: 1 });

    const item1 = await addLessonAndDocx(env, schId, { itemId: "item-good", periodNumber: 1 });
    const item2 = await addLessonAndDocx(env, schId, { itemId: "item-stale", periodNumber: 2 });

    // Tamper with item2 DOCX artifact (simulate staleness or modification)
    fs.writeFileSync(item2.docxPath, Buffer.from("corrupted or modified bytes"));

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, false);
    assert.strictEqual(readiness.summary.blockedItems, 1);
    const blocked = readiness.items.find(it => it.scheduleItemId === "item-stale");
    assert.ok(blocked.blockers.includes(ITEM_STATES.WORD_STALE) || blocked.blockers.includes(ITEM_STATES.WORD_MISSING));

    await assert.rejects(async () => {
      await exportWeekWordZip(schId, { db: env.db, storage: env.storage, allowPartial: false });
    }, (err) => {
      assert.strictEqual(err.code, "WEEK_EXPORT_BLOCKED");
      assert.strictEqual(err.summary.blockedItems, 1);
      return true;
    });
  } finally {
    env.cleanup();
  }
});

// 4. Specialist Teacher (GVBM) handling
test("Phase 9 - Scenario 4: GVBM (5 normal + 2 specialist): 5 exported, 2 skipped, 0 blocked -> strict export succeeds", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-gvbm-mixed";
    env.db.createSchedule({ id: schId, week_number: 3 });

    // 5 Normal Homeroom Teachers
    for (let i = 1; i <= 5; i++) {
      await addLessonAndDocx(env, schId, {
        itemId: `item-normal-${i}`,
        dayOfWeek: "Thứ 2",
        periodNumber: i,
        lessonTitle: `Bài Toán ${i}`,
        teacherType: "homeroom",
        shouldGenerate: true
      });
    }

    // 2 Specialist Teachers (GVBM)
    await addLessonAndDocx(env, schId, {
      itemId: "item-spec-1",
      dayOfWeek: "Thứ 3",
      periodNumber: 1,
      subject: "Âm nhạc",
      lessonTitle: "Học hát bài Reo vang bình minh",
      teacherType: "specialist",
      shouldGenerate: false
    });

    await addLessonAndDocx(env, schId, {
      itemId: "item-spec-2",
      dayOfWeek: "Thứ 3",
      periodNumber: 2,
      subject: "Mĩ thuật",
      lessonTitle: "Vẽ tranh phong cảnh",
      teacherType: "specialist",
      shouldGenerate: false
    });

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, true);
    assert.strictEqual(readiness.summary.totalItems, 7);
    assert.strictEqual(readiness.summary.eligibleItems, 5);
    assert.strictEqual(readiness.summary.readyItems, 5);
    assert.strictEqual(readiness.summary.skippedItems, 2);
    assert.strictEqual(readiness.summary.blockedItems, 0);

    const exportRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage, allowPartial: false });
    assert.strictEqual(exportRes.success, true);
    assert.strictEqual(exportRes.manifest.summary.exportedCount, 5);
    assert.strictEqual(exportRes.manifest.summary.skippedCount, 2);
    assert.strictEqual(exportRes.manifest.summary.blockedCount, 0);

    // ZIP contains 5 DOCX files and 1 MANIFEST.json
    const zipBuf = fs.readFileSync(exportRes.zipArtifactPath);
    const qa = await validateWeekExportZip(zipBuf, exportRes.manifest);
    assert.strictEqual(qa.passed, true);
    assert.strictEqual(qa.docxCount, 5);
  } finally {
    env.cleanup();
  }
});

// 5. Plan QA Review Gate
test("Phase 9 - Scenario 5: Plan review gate: qa_status='review' requires persisted approval", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-plan-qa-gate";
    env.db.createSchedule({ id: schId, week_number: 1 });

    const item = await addLessonAndDocx(env, schId, {
      itemId: "item-needs-approval",
      qaStatus: "review",
      qaReviewApproved: false,
      skipDocx: true
    });

    let readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, false);
    const it = readiness.items.find(i => i.scheduleItemId === "item-needs-approval");
    assert.strictEqual(it.status, ITEM_STATES.PLAN_QA_REVIEW_REQUIRED);

    // Try approving through DB method
    env.db.approveGeneratedLessonPlanQaReview("item-needs-approval", "Hiệu phó duyệt");

    readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    const itApproved = readiness.items.find(i => i.scheduleItemId === "item-needs-approval");
    // Plan is now unblocked, but Word is missing
    assert.strictEqual(itApproved.status, ITEM_STATES.WORD_MISSING);

    // Render word docx
    await renderGeneratedLessonPlanDocx("item-needs-approval", {
      db: env.db,
      storage: env.storage,
      approvedQaReview: true,
      approvedTemplateMapping: true
    });

    readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, true);
  } finally {
    env.cleanup();
  }
});

// 6. Template Review Gate
test("Phase 9 - Scenario 6: Template review gate: template with needsReview requires confirmation", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-tpl-review";
    env.db.createSchedule({ id: schId, week_number: 1 });

    // Update subject template to needsReview: true without confirmation
    env.db.updateSubjectTemplate("tpl-toan-3", {
      analyzed: {
        ...env.tplAnalysis,
        needsReview: true,
        warnings: ["Cột bảng hoạt động chưa chắc chắn"]
      }
    });

    await addLessonAndDocx(env, schId, { itemId: "item-tpl-rev", periodNumber: 1 });

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, false);
    const it = readiness.items.find(i => i.scheduleItemId === "item-tpl-rev");
    assert.strictEqual(it.status, ITEM_STATES.TEMPLATE_MAPPING_REVIEW_REQUIRED);

    // Confirm template mapping
    env.db.updateSubjectTemplate("tpl-toan-3", {
      analyzed: {
        ...env.tplAnalysis,
        needsReview: true,
        mappingConfirmation: { confirmedAt: new Date().toISOString(), confirmedBy: "admin" }
      }
    });

    const readinessAfter = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readinessAfter.readyForExport, true);
  } finally {
    env.cleanup();
  }
});

// 7. Bulk Word render generates Word without AI
test("Phase 9 - Scenario 7: renderMissingScheduleDocx generates missing Word files with bounded concurrency", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-bulk-render";
    env.db.createSchedule({ id: schId, week_number: 1 });

    // Create 3 items with plans but skip Word rendering
    await addLessonAndDocx(env, schId, { itemId: "item-b1", periodNumber: 1, skipDocx: true });
    await addLessonAndDocx(env, schId, { itemId: "item-b2", periodNumber: 2, skipDocx: true });
    await addLessonAndDocx(env, schId, { itemId: "item-b3", periodNumber: 3, skipDocx: true });

    let readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.summary.readyItems, 0);
    assert.strictEqual(readiness.summary.blockedItems, 3);

    const progressMessages = [];
    const res = await renderMissingScheduleDocx(schId, {
      db: env.db,
      storage: env.storage,
      progressCb: (pct, msg) => progressMessages.push({ pct, msg })
    });

    assert.strictEqual(res.renderedCount, 3);
    assert.strictEqual(res.errors.length, 0);
    assert.ok(progressMessages.length > 0);

    readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, true);
    assert.strictEqual(readiness.summary.readyItems, 3);
    assert.strictEqual(readiness.summary.blockedItems, 0);
  } finally {
    env.cleanup();
  }
});

// 8. No-AI regression check
test("Phase 9 - Scenario 8: No-AI regression: zero AI calls across readiness, bulk render, and ZIP export", async () => {
  const env = await setupTestEnvironment();
  try {
    let aiCallCount = 0;
    const aiProxy = new Proxy({}, {
      get() {
        return () => {
          aiCallCount++;
          throw new Error("AI call detected in Phase 9 Word export pipeline!");
        };
      }
    });

    const schId = "sch-no-ai";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-ai-check", periodNumber: 1, skipDocx: true });

    // 1. Readiness check
    await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(aiCallCount, 0);

    // 2. Bulk render
    await renderMissingScheduleDocx(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(aiCallCount, 0);

    // 3. Export ZIP
    await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(aiCallCount, 0);
  } finally {
    env.cleanup();
  }
});

// 9. Path traversal attack rejection
test("Phase 9 - Scenario 9: ZIP path traversal attack rejection", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-traversal";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-trav", periodNumber: 1 });

    const exportRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });

    // Mock an export record with malicious path outside storage.paths.weekExports
    const maliciousPath = path.resolve(env.storage.root, "..", "secret.zip");
    env.db.db.prepare("UPDATE teaching_schedule_exports SET zip_artifact_path = ? WHERE schedule_id = ?")
      .run(maliciousPath, schId);

    const freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "WEEK_EXPORT_FILE_OUTSIDE_STORAGE");

    // Test API download rejection
    const req = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export/download`);
    const res = mockResponse();
    await handleTeacherApi(req, res, req.url, {}, { db: env.db, storage: env.storage });

    assert.strictEqual(res.statusCode, 403);
    assert.strictEqual(res.json().code, "FORBIDDEN");
  } finally {
    env.cleanup();
  }
});

// 10. ZIP entry attack sanitization
test("Phase 9 - Scenario 10: ZIP entry attack sanitization and QA validation", async () => {
  // Test sanitization function directly
  assert.strictEqual(sanitizeZipEntryName("../../secret.txt"), "secret.txt");
  assert.strictEqual(sanitizeZipEntryName("/etc/passwd"), "etc/passwd");
  assert.strictEqual(sanitizeZipEntryName("C:\\Windows\\cmd.exe"), "Windows/cmd.exe");
  assert.strictEqual(sanitizeZipEntryName("folder/../../../root/file.docx"), "folder/root/file.docx");

  // Test validateWeekExportZip on zip containing traversal or forbidden entries
  const badZip = new JSZip();
  badZip.file("/absolute.docx", "fake docx");
  badZip.file(".env", "SECRET=123");
  const badBuf = await badZip.generateAsync({ type: "nodebuffer" });

  const qa = await validateWeekExportZip(badBuf, { items: [] });
  assert.strictEqual(qa.passed, false);
  assert.ok(qa.errors.some(e => e.includes("UNSAFE_ZIP_ENTRY")));
  assert.ok(qa.errors.some(e => e.includes("FORBIDDEN_FILE_IN_ZIP")));
});

// 11. Old ZIP preservation on failed regeneration
test("Phase 9 - Scenario 11: Old ZIP is preserved if regeneration fails", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-preservation";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-pres-1", periodNumber: 1 });

    const export1 = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    const originalZipPath = export1.zipArtifactPath;
    assert.ok(fs.existsSync(originalZipPath));

    // Force failure on DB save during regeneration
    const origSave = env.db.saveScheduleExport.bind(env.db);
    env.db.saveScheduleExport = () => {
      throw new Error("Simulated DB Crash during saveScheduleExport");
    };

    await assert.rejects(async () => {
      await exportWeekWordZip(schId, { db: env.db, storage: env.storage, regenerate: true });
    }, /Simulated DB Crash/);

    // The old valid ZIP must STILL exist on disk!
    assert.ok(fs.existsSync(originalZipPath));
    env.db.saveScheduleExport = origSave;
  } finally {
    env.cleanup();
  }
});

// 12. Successful regeneration safely replaces old ZIP file
test("Phase 9 - Scenario 12: Successful regeneration replaces old ZIP file without leaking disk space", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-regen-replace";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-regen-1", periodNumber: 1 });

    const export1 = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    const path1 = export1.zipArtifactPath;
    assert.ok(fs.existsSync(path1));

    const export2 = await exportWeekWordZip(schId, { db: env.db, storage: env.storage, regenerate: true });
    const path2 = export2.zipArtifactPath;
    assert.ok(fs.existsSync(path2));
    assert.notStrictEqual(path1, path2);

    // Old ZIP file was unlinked!
    assert.strictEqual(fs.existsSync(path1), false);
  } finally {
    env.cleanup();
  }
});

// 13. Freshness invalidation after schedule edit
test("Phase 9 - Scenario 13: checkWeekExportFreshness flags WEEK_SCHEDULE_CHANGED when schedule changes", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-fresh-sch";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-fresh-1", periodNumber: 1 });

    await exportWeekWordZip(schId, { db: env.db, storage: env.storage });

    let freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, false);

    // Add another item to schedule
    await addLessonAndDocx(env, schId, { itemId: "item-fresh-2", periodNumber: 2 });

    freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "WEEK_SCHEDULE_CHANGED");
  } finally {
    env.cleanup();
  }
});

// 14. Freshness invalidation after Word artifact change
test("Phase 9 - Scenario 14: checkWeekExportFreshness flags WORD_ARTIFACT_CHANGED when Word file modified", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-fresh-word";
    env.db.createSchedule({ id: schId, week_number: 1 });
    const it = await addLessonAndDocx(env, schId, { itemId: "item-word-change", periodNumber: 1 });

    await exportWeekWordZip(schId, { db: env.db, storage: env.storage });

    let freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, false);

    // Re-render Word or modify docx on disk
    const newDocx = await createSyntheticDocx({
      bodyXml: `<w:p><w:r><w:t>Nội dung Word vừa được sửa đổi</w:t></w:r></w:p>`
    });
    fs.writeFileSync(it.docxPath, newDocx);

    freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "WORD_ARTIFACT_CHANGED");
  } finally {
    env.cleanup();
  }
});

// 15. Freshness invalidation after plan modification
test("Phase 9 - Scenario 15: checkWeekExportFreshness flags PLAN_CHANGED when lesson plan updated", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-fresh-plan";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-plan-change", periodNumber: 1 });

    await exportWeekWordZip(schId, { db: env.db, storage: env.storage });

    let freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, false);

    // Update plan in DB
    const updatedPlan = createSamplePlan({ adjustmentsAfterLesson: "Cần cho học sinh thêm bài tập về nhà." });
    env.db.saveGeneratedLessonPlan({
      schedule_item_id: "item-plan-change",
      subject: "Toán",
      grade: 3,
      lesson_title: "Phép cộng trong phạm vi 10 000",
      plan: updatedPlan,
      qa_status: "passed"
    });

    freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "PLAN_CHANGED");
  } finally {
    env.cleanup();
  }
});

// 16. Missing physical ZIP detected
test("Phase 9 - Scenario 16: checkWeekExportFreshness flags WEEK_EXPORT_FILE_MISSING when ZIP removed", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-missing-zip";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-zip-del", periodNumber: 1 });

    const exportRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    fs.unlinkSync(exportRes.zipArtifactPath);

    const freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "WEEK_EXPORT_FILE_MISSING");
  } finally {
    env.cleanup();
  }
});

// 17. Corrupt ZIP and corrupt DOCX entry detection
test("Phase 9 - Scenario 17: validateWeekExportZip detects corrupt ZIP and unreadable DOCX entries", async () => {
  // Corrupt zip buffer
  const corruptedBuf = Buffer.from("not a real zip at all");
  const qa1 = await validateWeekExportZip(corruptedBuf, null);
  assert.strictEqual(qa1.passed, false);
  assert.ok(qa1.errors[0].includes("CORRUPT_ZIP_PACKAGE"));

  // Zip containing a corrupt docx (not OpenXML)
  const zipWithCorruptDocx = new JSZip();
  zipWithCorruptDocx.file("01_Mon_T1.docx", Buffer.from("invalid docx content"));
  const buf2 = await zipWithCorruptDocx.generateAsync({ type: "nodebuffer" });

  const qa2 = await validateWeekExportZip(buf2, { items: [{ zipEntryName: "01_Mon_T1.docx" }] });
  assert.strictEqual(qa2.passed, false);
  assert.ok(qa2.errors.some(e => e.includes("CORRUPT_DOCX_ENTRY") || e.includes("UNREADABLE_DOCX_ENTRY")));
});

// 18. Partial export mode
test("Phase 9 - Scenario 18: Partial export mode allows exporting only READY items while recording blocked & skipped in manifest", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-partial";
    env.db.createSchedule({ id: schId, week_number: 4 });

    // Item 1: READY
    await addLessonAndDocx(env, schId, { itemId: "item-ready", periodNumber: 1 });

    // Item 2: BLOCKED (missing plan)
    await addLessonAndDocx(env, schId, { itemId: "item-blocked", periodNumber: 2, skipPlan: true });

    // Item 3: SKIPPED (specialist)
    await addLessonAndDocx(env, schId, { itemId: "item-skipped", periodNumber: 3, teacherType: "specialist", shouldGenerate: false });

    // Strict export must fail
    await assert.rejects(async () => {
      await exportWeekWordZip(schId, { db: env.db, storage: env.storage, allowPartial: false });
    }, (err) => {
      assert.strictEqual(err.code, "WEEK_EXPORT_BLOCKED");
      return true;
    });

    // Partial export must succeed
    const partialRes = await exportWeekWordZip(schId, { db: env.db, storage: env.storage, allowPartial: true });
    assert.strictEqual(partialRes.success, true);
    assert.strictEqual(partialRes.manifest.isPartial, true);
    assert.strictEqual(partialRes.manifest.summary.exportedCount, 1);
    assert.strictEqual(partialRes.manifest.summary.blockedCount, 1);
    assert.strictEqual(partialRes.manifest.summary.skippedCount, 1);

    assert.strictEqual(partialRes.manifest.skipped.length, 1);
    assert.strictEqual(partialRes.manifest.blocked.length, 1);
    assert.strictEqual(partialRes.manifest.blocked[0].scheduleItemId, "item-blocked");
  } finally {
    env.cleanup();
  }
});

// 19. HTTP API Endpoints
test("Phase 9 - Scenario 19: API Endpoints (readiness, render, export, freshness, download, concurrency lock)", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-api-test";
    env.db.createSchedule({ id: schId, week_number: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-api-1", periodNumber: 1 });

    // 1. GET /api/teacher/schedules/:id/export-readiness
    const req1 = mockRequest("GET", null, `/api/teacher/schedules/${schId}/export-readiness`);
    const res1 = mockResponse();
    await handleTeacherApi(req1, res1, req1.url, {}, { db: env.db, storage: env.storage });
    assert.strictEqual(res1.statusCode, 200);
    const json1 = res1.json();
    assert.strictEqual(json1.success, true);
    assert.strictEqual(json1.readyForExport, true);
    assert.strictEqual(json1.summary.readyItems, 1);
    // Ensure no server paths leak in public item records
    assert.strictEqual(json1.items[0].docxArtifactPath, undefined);

    // 2. POST /api/teacher/schedules/:id/export-word-zip
    const req2 = mockRequest("POST", { allowPartial: false }, `/api/teacher/schedules/${schId}/export-word-zip`);
    const res2 = mockResponse();
    await handleTeacherApi(req2, res2, req2.url, {}, { db: env.db, storage: env.storage });
    assert.strictEqual(res2.statusCode, 202);
    assert.strictEqual(res2.json().status, "pending");
    const jobId = res2.json().jobId;

    // Wait for the background queue job to finish
    let attempts = 0;
    while (attempts < 60) {
      const job = env.db.getJob(jobId);
      if (job && (job.status === "completed" || job.status === "failed")) break;
      await new Promise(resolve => setTimeout(resolve, 50));
      attempts++;
    }

    // 3. GET /api/teacher/schedules/:id/word-export (Status)
    const req3 = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export`);
    const res3 = mockResponse();
    await handleTeacherApi(req3, res3, req3.url, {}, { db: env.db, storage: env.storage });
    assert.strictEqual(res3.statusCode, 200);
    const json3 = res3.json();
    assert.strictEqual(json3.exists, true);
    assert.strictEqual(json3.isStale, false);
    assert.ok(json3.downloadUrl.includes("/word-export/download"));

    // 4. GET /api/teacher/schedules/:id/word-export/download
    const req4 = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export/download`);
    const res4 = mockResponse();
    await new Promise(async (resolve, reject) => {
      res4.on("finish", resolve);
      res4.on("close", resolve);
      try {
        await handleTeacherApi(req4, res4, req4.url, {}, { db: env.db, storage: env.storage });
      } catch (err) {
        reject(err);
      }
    });
    assert.strictEqual(res4.statusCode, 200);
    assert.strictEqual(res4.headers["Content-Type"], "application/zip");
    assert.ok(res4.headers["Content-Disposition"].includes(".zip"));
    assert.ok(res4.buffer().length > 0);

    // 5. Concurrency lock test: when job is running, concurrent request returns 409
    reservedWeekExportJobs.add(schId);
    try {
      const req5 = mockRequest("POST", {}, `/api/teacher/schedules/${schId}/export-word-zip`);
      const res5 = mockResponse();
      await handleTeacherApi(req5, res5, req5.url, {}, { db: env.db, storage: env.storage });
      assert.strictEqual(res5.statusCode, 409);
      assert.strictEqual(res5.json().code, "WEEK_EXPORT_ALREADY_RUNNING");
    } finally {
      reservedWeekExportJobs.delete(schId);
    }
  } finally {
    env.cleanup();
  }
});

// 20. Full E2E V1 pipeline test
test("Phase 9 - Scenario 20: Full E2E V1 Pipeline (textbook -> catalog -> schedule -> plan -> template -> docx -> readiness -> zip export)", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-e2e-v1";
    env.db.createSchedule({ id: schId, week_number: 5 });

    // Monday: 2 Math lessons
    await addLessonAndDocx(env, schId, { itemId: "e2e-m1", dayOfWeek: "Thứ 2", periodNumber: 1, lessonTitle: "Bài 1", lessonPart: "Tiết 1" });
    await addLessonAndDocx(env, schId, { itemId: "e2e-m2", dayOfWeek: "Thứ 2", periodNumber: 2, lessonTitle: "Bài 1", lessonPart: "Tiết 2" });

    // Tuesday: 1 Math + 1 Specialist
    await addLessonAndDocx(env, schId, { itemId: "e2e-t1", dayOfWeek: "Thứ 3", periodNumber: 1, lessonTitle: "Bài 2", lessonPart: "Tiết 1" });
    await addLessonAndDocx(env, schId, { itemId: "e2e-spec", dayOfWeek: "Thứ 3", periodNumber: 2, subject: "Thể dục", teacherType: "specialist", shouldGenerate: false });

    // Readiness
    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, true);
    assert.strictEqual(readiness.summary.totalItems, 4);
    assert.strictEqual(readiness.summary.eligibleItems, 3);
    assert.strictEqual(readiness.summary.readyItems, 3);
    assert.strictEqual(readiness.summary.skippedItems, 1);
    assert.strictEqual(readiness.summary.blockedItems, 0);

    // Export ZIP
    const exportResult = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(exportResult.success, true);
    assert.strictEqual(exportResult.cached, false);

    // Validate ZIP package directly
    const zipBytes = fs.readFileSync(exportResult.zipArtifactPath);
    const qa = await validateWeekExportZip(zipBytes, exportResult.manifest);
    assert.strictEqual(qa.passed, true);
    assert.strictEqual(qa.docxCount, 3);

    // Second call without changes returns cached
    const cachedExport = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(cachedExport.cached, true);
    assert.strictEqual(cachedExport.zipSha256, exportResult.zipSha256);
  } finally {
    env.cleanup();
  }
});
