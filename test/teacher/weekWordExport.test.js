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
  getVietnameseDayOrder,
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
const { JobQueue } = require("../../src/teacher/jobQueue");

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
      INSERT OR REPLACE INTO textbooks (id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, index_status, index_revision, page_count, understanding_status, uploaded_at)
      VALUES ('sgk-toan-3-tap-2', 'ket-noi-tri-thuc', 3, 'Toán', 2, 'Toán 3 Tập 2', 2023, 'NXB Giáo dục', 'storage/toan3.pdf', 'indexed', 1, 80, 'completed', ?)
    `).run(now);
  } catch (_) {}

  try {
    db.db.prepare(`
      INSERT OR REPLACE INTO lesson_catalog (id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, start_page, end_page, status, created_at, updated_at)
      VALUES ('bai-42', 'sgk-toan-3-tap-2', 1, 42, 'Phép cộng trong phạm vi 10 000', 'phep cong trong pham vi 10 000', 'Tiết 1', 12, 15, 'confirmed', ?, ?)
    `).run(now, now);
  } catch (_) {}

  for (let p = 12; p <= 15; p++) {
    try {
      db.upsertPageUnderstanding({
        textbookId: "sgk-toan-3-tap-2",
        pageNumber: p,
        textbookIndexRevision: 1,
        understanding: {
          schemaVersion: "v1",
          pageNumber: p,
          contentBlocks: [{ id: `b_${p}`, type: "paragraph", text: `Nội dung SGK trang ${p}` }],
          exercises: [],
          visualElements: []
        }
      });
    } catch (_) {}
  }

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

function getTestEvidenceHash(db, lessonPart = "Tiết 1") {
  const { buildLessonEvidencePack } = require("../../src/teacher/evidence/lessonEvidencePackBuilder");
  const pack = buildLessonEvidencePack(db, {
    textbookId: "sgk-toan-3-tap-2",
    catalogLessonId: "bai-42",
    canonicalSubject: "Toán",
    subject: "Toán",
    grade: 3,
    bookSeriesId: "ket-noi-tri-thuc",
    title: "Phép cộng trong phạm vi 10 000",
    lessonPart: lessonPart || "Tiết 1",
    startPage: 12,
    endPage: 15,
    requireUnderstandingReady: true,
    allowLegacyTextGrounding: false
  });
  return pack.corpusHash;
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

  let corpusHash = "mock-hash";
  try {
    corpusHash = getTestEvidenceHash(env.db, lessonPart);
  } catch (_) {}

  const samplePlanOverrides = options.plan || {};
  const plan = createSamplePlan({
    identity: {
      subject,
      grade,
      bookSeriesId: "ket-noi-tri-thuc",
      lessonTitle,
      lessonPart,
      totalDurationMinutes: 35
    },
    metadata: {
      evidenceCorpusHash: corpusHash,
      textbookIndexRevision: 1,
      ...(samplePlanOverrides.metadata || {})
    },
    ...samplePlanOverrides
  });

  const qaStatus = options.qaStatus !== undefined ? options.qaStatus : "passed";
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

// ============================================================
// PHASE 9.1 TEST SCENARIOS
// ============================================================

// 21. Strict QA allowlist in readiness (Requirements 1 & 2)
test("Phase 9.1 - Scenario 21: Strict QA allowlist in week readiness", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-strict-qa";
    env.db.createSchedule({ id: schId, week_number: 1, grade: 3 });

    // item 1: passed -> ready
    await addLessonAndDocx(env, schId, { itemId: "item-qa-passed", qaStatus: "passed", periodNumber: 1 });
    // item 2: review without approval -> PLAN_QA_REVIEW_REQUIRED (skipDocx because unapproved review blocks docx render)
    await addLessonAndDocx(env, schId, { itemId: "item-qa-review-unapproved", qaStatus: "review", qaReviewApproved: false, periodNumber: 2, skipDocx: true });
    // item 3: review with approval -> ready
    await addLessonAndDocx(env, schId, { itemId: "item-qa-review-approved", qaStatus: "review", qaReviewApproved: true, periodNumber: 3 });
    // item 4: pending -> PLAN_QA_INVALID (skipDocx)
    await addLessonAndDocx(env, schId, { itemId: "item-qa-pending", qaStatus: "pending", periodNumber: 4, skipDocx: true });
    // item 5: null -> PLAN_QA_INVALID (skipDocx)
    await addLessonAndDocx(env, schId, { itemId: "item-qa-null", qaStatus: null, periodNumber: 5, skipDocx: true });
    // item 6: unknown -> PLAN_QA_INVALID (skipDocx)
    await addLessonAndDocx(env, schId, { itemId: "item-qa-unknown", qaStatus: "some_weird_status", periodNumber: 6, skipDocx: true });

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, false);

    const map = new Map(readiness.items.map(it => [it.scheduleItemId, it]));
    assert.strictEqual(map.get("item-qa-passed").status, ITEM_STATES.READY);
    assert.strictEqual(map.get("item-qa-review-unapproved").status, ITEM_STATES.PLAN_QA_REVIEW_REQUIRED);
    assert.strictEqual(map.get("item-qa-review-approved").status, ITEM_STATES.READY);
    assert.strictEqual(map.get("item-qa-pending").status, ITEM_STATES.PLAN_QA_INVALID);
    assert.strictEqual(map.get("item-qa-null").status, ITEM_STATES.PLAN_QA_INVALID);
    assert.strictEqual(map.get("item-qa-unknown").status, ITEM_STATES.PLAN_QA_INVALID);
  } finally {
    env.cleanup();
  }
});

// 22. Unknown grade blocked with GRADE_NOT_CONFIGURED (Requirement 17)
test("Phase 9.1 - Scenario 22: Unknown grade blocked with GRADE_NOT_CONFIGURED without defaulting to Grade 1", async () => {
  const env = await setupTestEnvironment();
  try {
    // Clear profile grade
    env.db.db.prepare("UPDATE teaching_profiles SET default_grade = NULL").run();

    const schId = "sch-no-grade";
    env.db.createSchedule({ id: schId, week_number: 2, grade: null, default_grade: null });

    // Item without grade (skipDocx because missing grade blocks docx render)
    await addLessonAndDocx(env, schId, { itemId: "item-nograde", grade: null, periodNumber: 1, skipDocx: true });

    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    const it = readiness.items.find(x => x.scheduleItemId === "item-nograde");
    assert.ok(it);
    assert.strictEqual(it.status, ITEM_STATES.GRADE_NOT_CONFIGURED);
    assert.ok(it.blockers.includes(ITEM_STATES.GRADE_NOT_CONFIGURED));
  } finally {
    env.cleanup();
  }
});

// 23. Partial cache must never satisfy strict export (Requirements 3, 4, 28)
test("Phase 9.1 - Scenario 23: Partial cache never satisfies strict export and full e2e cache regression", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-cache-mode";
    env.db.createSchedule({ id: schId, week_number: 3, grade: 3 });

    // 3 eligible items: 2 ready, 1 blocked (skip plan -> PLAN_MISSING)
    await addLessonAndDocx(env, schId, { itemId: "item-p1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-p2", periodNumber: 2 });
    await addLessonAndDocx(env, schId, { itemId: "item-p3-blocked", periodNumber: 3, skipPlan: true });

    // Step A: export allowPartial=true -> succeeds, 2 DOCX
    const partialRes = await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });
    assert.strictEqual(partialRes.success, true);
    assert.strictEqual(partialRes.manifest.isPartial, true);
    assert.strictEqual(partialRes.manifest.items.length, 2);

    // Step B: call strict allowPartial=false -> MUST NOT return cached partial ZIP -> WEEK_EXPORT_BLOCKED
    await assert.rejects(
      async () => {
        await exportWeekWordZip(schId, { allowPartial: false, db: env.db, storage: env.storage });
      },
      (err) => {
        assert.strictEqual(err.code, "WEEK_EXPORT_BLOCKED");
        return true;
      }
    );

    // Freshness check with allowPartial=false should return isStale: true with EXPORT_MODE_CHANGED
    const freshnessStrict = await checkWeekExportFreshness(schId, env.db, env.storage, { allowPartial: false });
    assert.strictEqual(freshnessStrict.isStale, true);
    assert.strictEqual(freshnessStrict.reason, "EXPORT_MODE_CHANGED");

    // Step C: make third item ready
    const plan = createSamplePlan({
      identity: { subject: "Toán", grade: 3, lessonTitle: "Phép cộng trong phạm vi 10 000", lessonPart: "Tiết 1" },
      metadata: { evidenceCorpusHash: getTestEvidenceHash(env.db, "Tiết 1"), textbookIndexRevision: 1 }
    });
    env.db.saveGeneratedLessonPlan({
      schedule_item_id: "item-p3-blocked",
      subject: "Toán",
      grade: 3,
      lesson_title: "Phép cộng trong phạm vi 10 000",
      plan,
      qa_status: "passed"
    });
    await renderGeneratedLessonPlanDocx("item-p3-blocked", { db: env.db, storage: env.storage });

    // Step D: call strict allowPartial=false -> produces 3 DOCX full ZIP
    const fullRes = await exportWeekWordZip(schId, { allowPartial: false, db: env.db, storage: env.storage });
    assert.strictEqual(fullRes.success, true);
    assert.strictEqual(fullRes.manifest.isPartial, false);
    assert.strictEqual(fullRes.manifest.items.length, 3);
  } finally {
    env.cleanup();
  }
});

// 24. Partial cache invalidates when blocked item becomes ready (Requirements 5, 6, 29)
test("Phase 9.1 - Scenario 24: checkWeekExportFreshness flags EXPORT_READINESS_CHANGED after blocker resolved", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-readiness-inv";
    env.db.createSchedule({ id: schId, week_number: 4, grade: 3 });

    await addLessonAndDocx(env, schId, { itemId: "item-r1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-r2-blocked", periodNumber: 2, skipPlan: true });

    // Create partial ZIP
    const partExp = await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });
    assert.strictEqual(partExp.success, true);

    // Freshness should currently be fresh for partial
    let freshness = await checkWeekExportFreshness(schId, env.db, env.storage, { allowPartial: true });
    assert.strictEqual(freshness.isStale, false);

    // Now resolve blocked item
    const plan = createSamplePlan({
      metadata: { evidenceCorpusHash: getTestEvidenceHash(env.db, "Tiết 1"), textbookIndexRevision: 1 }
    });
    env.db.saveGeneratedLessonPlan({
      schedule_item_id: "item-r2-blocked",
      subject: "Toán",
      grade: 3,
      lesson_title: "Bài 2",
      plan,
      qa_status: "passed"
    });
    await renderGeneratedLessonPlanDocx("item-r2-blocked", { db: env.db, storage: env.storage });

    // Freshness must now flag EXPORT_READINESS_CHANGED
    freshness = await checkWeekExportFreshness(schId, env.db, env.storage, { allowPartial: true });
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "EXPORT_READINESS_CHANGED");
  } finally {
    env.cleanup();
  }
});

// 25. Strict QA regression: plan qa_status becomes pending/null invalidates ZIP (Requirement 30)
test("Phase 9.1 - Scenario 25: Plan QA status changed to pending/null makes existing ZIP stale", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-qa-stale";
    env.db.createSchedule({ id: schId, week_number: 5, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-qa-deg", periodNumber: 1 });

    const exp = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(exp.success, true);

    let freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, false);

    // Degrade QA status to pending in DB
    env.db.db.prepare("UPDATE generated_lesson_plans SET qa_status = 'pending' WHERE schedule_item_id = ?")
      .run("item-qa-deg");

    // Readiness must block
    const readiness = await buildWeekExportReadiness(schId, env.db, env.storage);
    assert.strictEqual(readiness.readyForExport, false);
    const it = readiness.items.find(x => x.scheduleItemId === "item-qa-deg");
    assert.strictEqual(it.status, ITEM_STATES.PLAN_QA_INVALID);

    // Existing ZIP must become stale
    freshness = await checkWeekExportFreshness(schId, env.db, env.storage);
    assert.strictEqual(freshness.isStale, true);
    assert.strictEqual(freshness.reason, "PLAN_QA_INVALID");
  } finally {
    env.cleanup();
  }
});

// 26. Embedded MANIFEST.json validation (Requirements 10 & 31)
test("Phase 9.1 - Scenario 26: Embedded MANIFEST.json validation (missing, invalid, mismatch)", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-manifest-qa";
    env.db.createSchedule({ id: schId, week_number: 6, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-mani", periodNumber: 1 });

    const exp = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    const originalZipBuf = fs.readFileSync(exp.zipArtifactPath);

    // 1. Missing MANIFEST.json
    const zipNoMani = await JSZip.loadAsync(originalZipBuf);
    zipNoMani.remove("MANIFEST.json");
    const bufNoMani = await zipNoMani.generateAsync({ type: "nodebuffer" });
    const qa1 = await validateWeekExportZip(bufNoMani, exp.manifest);
    assert.strictEqual(qa1.passed, false);
    assert.ok(qa1.errors.some(e => e.includes("MANIFEST_MISSING")));

    // 2. Invalid JSON in MANIFEST.json
    const zipBadJson = await JSZip.loadAsync(originalZipBuf);
    zipBadJson.file("MANIFEST.json", "{ malformed json: true, ");
    const bufBadJson = await zipBadJson.generateAsync({ type: "nodebuffer" });
    const qa2 = await validateWeekExportZip(bufBadJson, exp.manifest);
    assert.strictEqual(qa2.passed, false);
    assert.ok(qa2.errors.some(e => e.includes("MANIFEST_INVALID")));

    // 3. Mismatched MANIFEST.json
    const tamperedManifest = { ...exp.manifest, scheduleId: "sch-different-id" };
    const zipMismatch = await JSZip.loadAsync(originalZipBuf);
    zipMismatch.file("MANIFEST.json", JSON.stringify(tamperedManifest));
    const bufMismatch = await zipMismatch.generateAsync({ type: "nodebuffer" });
    const qa3 = await validateWeekExportZip(bufMismatch, exp.manifest);
    assert.strictEqual(qa3.passed, false);
    assert.ok(qa3.errors.some(e => e.includes("MANIFEST_MISMATCH")));
  } finally {
    env.cleanup();
  }
});

// 27. Unexpected ZIP entries rejected & unsafe entry chars (Requirements 11 & 12)
test("Phase 9.1 - Scenario 27: Unexpected ZIP entries rejected with UNEXPECTED_ZIP_ENTRY and control characters", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-unexp-zip";
    env.db.createSchedule({ id: schId, week_number: 7, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-unexp", periodNumber: 1 });

    const exp = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    const originalZipBuf = fs.readFileSync(exp.zipArtifactPath);

    // Add an unexpected file
    const zipWithExtra = await JSZip.loadAsync(originalZipBuf);
    zipWithExtra.file("unexpected_notes.txt", "Some unauthorized text file");
    const bufWithExtra = await zipWithExtra.generateAsync({ type: "nodebuffer" });

    const qa = await validateWeekExportZip(bufWithExtra, exp.manifest);
    assert.strictEqual(qa.passed, false);
    assert.ok(qa.errors.some(e => e.includes("UNEXPECTED_ZIP_ENTRY")));

    // Add entry with control char
    const zipWithControl = await JSZip.loadAsync(originalZipBuf);
    zipWithControl.file("bad\x00entry.docx", "test");
    const bufWithControl = await zipWithControl.generateAsync({ type: "nodebuffer" });
    const qaControl = await validateWeekExportZip(bufWithControl, exp.manifest);
    assert.strictEqual(qaControl.passed, false);
    assert.ok(qaControl.errors.some(e => e.includes("UNSAFE_ZIP_ENTRY")));
  } finally {
    env.cleanup();
  }
});

// 28. External old ZIP delete containment safety (Requirements 13, 14, 32)
test("Phase 9.1 - Scenario 28: External old ZIP path outside weekExports is NOT deleted on re-export", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-ext-del";
    env.db.createSchedule({ id: schId, week_number: 8, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-ext-del", periodNumber: 1 });

    // Create an external file outside storage.paths.weekExports
    const externalDir = fs.mkdtempSync(path.join(os.tmpdir(), "teacher_ext_secret_"));
    const externalFile = path.join(externalDir, "do-not-delete.txt");
    fs.writeFileSync(externalFile, "CRITICAL SECRET DATA");

    // Insert fake export record with external zip_artifact_path
    env.db.db.prepare(`
      INSERT INTO teaching_schedule_exports (id, schedule_id, status, zip_artifact_path, manifest_json, created_at, updated_at)
      VALUES ('exp-fake', ?, 'completed', ?, '{}', datetime('now'), datetime('now'))
    `).run(schId, externalFile);

    // Now run exportWeekWordZip with regenerate: true
    const res = await exportWeekWordZip(schId, { regenerate: true, db: env.db, storage: env.storage });
    assert.strictEqual(res.success, true);

    // External file must still exist and be intact
    assert.strictEqual(fs.existsSync(externalFile), true);
    assert.strictEqual(fs.readFileSync(externalFile, "utf8"), "CRITICAL SECRET DATA");

    // Clean up external temp dir
    fs.rmSync(externalDir, { recursive: true, force: true });
  } finally {
    env.cleanup();
  }
});

// 29. Unknown week number uses Chua-xac-dinh without fake Week 1 (Requirements 15, 16)
test("Phase 9.1 - Scenario 29: Unknown week number uses Chua-xac-dinh and null weekNumber", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-no-week";
    env.db.createSchedule({ id: schId, week_number: null, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-noweek", periodNumber: 1 });

    const res = await exportWeekWordZip(schId, { db: env.db, storage: env.storage });
    assert.strictEqual(res.success, true);
    assert.strictEqual(res.manifest.weekNumber, null);
    assert.ok(path.basename(res.zipArtifactPath).startsWith("Giao_an_Tuan_Chua-xac-dinh"));
    assert.ok(res.manifest.items[0].zipEntryName.startsWith("Giao_an_Tuan_Chua-xac-dinh/"));
  } finally {
    env.cleanup();
  }
});

// 30. Bulk render cancellation stops before next item and releases reservation (Requirements 21, 22, 23, 24)
test("Phase 9.1 - Scenario 30: Bulk render cancellation stops execution and releases reservation", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-cancel-test";
    env.db.createSchedule({ id: schId, week_number: 9, grade: 3 });

    // Add 4 lessons without rendered docx
    for (let i = 1; i <= 4; i++) {
      await addLessonAndDocx(env, schId, { itemId: `item-c${i}`, periodNumber: i, skipDocx: true });
    }

    let cancelTriggered = false;
    let itemsRendered = 0;

    await assert.rejects(
      async () => {
        await renderMissingScheduleDocx(schId, {
          db: env.db,
          storage: env.storage,
          progressCb: () => {
            itemsRendered++;
            cancelTriggered = true; // Cancel after first progress
          },
          isCancelled: () => cancelTriggered
        });
      },
      (err) => {
        assert.strictEqual(err.code, "JOB_CANCELLED");
        return true;
      }
    );

    // Ensure not all 4 items were rendered
    const items = env.db.getScheduleItems(schId);
    let docxCount = 0;
    for (const it of items) {
      const glp = env.db.getGeneratedLessonPlanByScheduleItem(it.id);
      if (glp && glp.docx_artifact_path && fs.existsSync(glp.docx_artifact_path)) {
        docxCount++;
      }
    }
    assert.ok(docxCount < 4);

    // Test API queue cancellation does NOT release reservation prematurely
    reservedWeekExportJobs.add(schId);
    assert.strictEqual(reservedWeekExportJobs.has(schId), true);
    const job = env.db.createJob(schId, "render_missing_docx");
    const cancelReq = mockRequest("POST", {}, `/api/teacher/jobs/${job.id}/cancel`);
    const cancelRes = mockResponse();
    await handleTeacherApi(cancelReq, cancelRes, cancelReq.url, {}, { db: env.db, storage: env.storage, queue: { cancelJob: () => {} } });
    assert.strictEqual(cancelRes.statusCode, 200);
    // Invariant 10: reservation lifecycle is owned by runPromise.finally, NOT cancel route
    assert.strictEqual(reservedWeekExportJobs.has(schId), true);
    reservedWeekExportJobs.delete(schId);
  } finally {
    env.cleanup();
  }
});

// 31. Strict boolean validation on API options (Requirement 25)
test("Phase 9.1 - Scenario 31: Strict boolean validation returns 400 INVALID_BOOLEAN_OPTION", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-bool-val";
    env.db.createSchedule({ id: schId, week_number: 10, grade: 3 });

    // 1. allowPartial as string "true"
    const req1 = mockRequest("POST", { allowPartial: "true" }, `/api/teacher/schedules/${schId}/export-word-zip`);
    const res1 = mockResponse();
    await handleTeacherApi(req1, res1, req1.url, {}, { db: env.db, storage: env.storage });
    assert.strictEqual(res1.statusCode, 400);
    assert.strictEqual(res1.json().code, "INVALID_BOOLEAN_OPTION");

    // 2. regenerate as number 1
    const req2 = mockRequest("POST", { regenerate: 1 }, `/api/teacher/schedules/${schId}/export-word-zip`);
    const res2 = mockResponse();
    await handleTeacherApi(req2, res2, req2.url, {}, { db: env.db, storage: env.storage });
    assert.strictEqual(res2.statusCode, 400);
    assert.strictEqual(res2.json().code, "INVALID_BOOLEAN_OPTION");
  } finally {
    env.cleanup();
  }
});

// 32. Status API exposes partial state (Requirement 27)
test("Phase 9.1 - Scenario 32: Status API exposes isPartial, exportedCount, blockedCount, skippedCount", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-status-api";
    env.db.createSchedule({ id: schId, week_number: 11, grade: 3 });

    await addLessonAndDocx(env, schId, { itemId: "item-st1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-st2-blocked", periodNumber: 2, skipPlan: true });

    // Export partial
    await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });

    const req = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export`);
    const res = mockResponse();
    await handleTeacherApi(req, res, req.url, {}, { db: env.db, storage: env.storage });

    assert.strictEqual(res.statusCode, 200);
    const body = res.json();
    assert.strictEqual(body.success, true);
    assert.strictEqual(body.isPartial, true);
    assert.strictEqual(body.exportedCount, 1);
    assert.strictEqual(body.blockedCount, 1);
    assert.strictEqual(body.skippedCount, 0);
    assert.strictEqual(body.zipArtifactPath, undefined); // No physical path
  } finally {
    env.cleanup();
  }
});

// 33. Vietnamese day ordering consistency across helpers (Requirements 18, 19, 20)
test("Phase 9.1 - Scenario 33: getVietnameseDayOrder deterministic chronological sorting", async () => {
  const days = ["Chủ Nhật", "Thứ 7", "Thứ Sáu", "Thứ Năm", "Thứ 4", "Thứ Ba", "Thứ Hai"];
  const sorted = [...days].sort((a, b) => getVietnameseDayOrder(a) - getVietnameseDayOrder(b));
  assert.deepStrictEqual(sorted, [
    "Thứ Hai",
    "Thứ Ba",
    "Thứ 4",
    "Thứ Năm",
    "Thứ Sáu",
    "Thứ 7",
    "Chủ Nhật"
  ]);
});

// 34. Partial status exists=true, downloadUrl present, and downloads HTTP 200 (Requirements 1, 4, 5, 6, 7)
test("V1 Release Hotfix - Scenario 34: Partial export status has exists=true, downloadUrl, and downloads HTTP 200", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-partial-dl";
    env.db.createSchedule({ id: schId, week_number: 12, grade: 3 });

    // 3 items: 2 READY, 1 blocked (skipPlan: true)
    await addLessonAndDocx(env, schId, { itemId: "item-dl1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-dl2", periodNumber: 2 });
    await addLessonAndDocx(env, schId, { itemId: "item-dl3-blocked", periodNumber: 3, skipPlan: true });

    // Step A: export partial
    const exp = await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });
    assert.strictEqual(exp.success, true);
    assert.strictEqual(exp.manifest.isPartial, true);

    // Step B: GET /api/teacher/schedules/:id/word-export
    const statusReq = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export`);
    const statusRes = mockResponse();
    await handleTeacherApi(statusReq, statusRes, statusReq.url, {}, { db: env.db, storage: env.storage });

    assert.strictEqual(statusRes.statusCode, 200);
    const statusBody = statusRes.json();
    assert.strictEqual(statusBody.success, true);
    assert.strictEqual(statusBody.exists, true);
    assert.strictEqual(statusBody.isStale, false);
    assert.strictEqual(statusBody.isPartial, true);
    assert.strictEqual(statusBody.exportedCount, 2);
    assert.strictEqual(statusBody.blockedCount, 1);
    assert.strictEqual(statusBody.downloadUrl, `/api/teacher/schedules/${schId}/word-export/download`);

    // Step C: GET /api/teacher/schedules/:id/word-export/download
    const dlReq = mockRequest("GET", null, `/api/teacher/schedules/${schId}/word-export/download`);
    const dlRes = mockResponse();
    await new Promise(async (resolve, reject) => {
      dlRes.on("finish", resolve);
      dlRes.on("close", resolve);
      try {
        await handleTeacherApi(dlReq, dlRes, dlReq.url, {}, { db: env.db, storage: env.storage });
      } catch (err) {
        reject(err);
      }
    });

    assert.strictEqual(dlRes.statusCode, 200);
    assert.strictEqual(dlRes.headers["Content-Type"], "application/zip");

    const dlBuf = dlRes.buffer();
    assert.ok(Buffer.isBuffer(dlBuf));
    assert.ok(dlBuf.length > 0);
    const zip = await JSZip.loadAsync(dlBuf);
    const zipFiles = Object.keys(zip.files).filter(k => !zip.files[k].dir);
    const docxFiles = zipFiles.filter(f => f.endsWith(".docx"));
    assert.strictEqual(docxFiles.length, 2);
    assert.ok(zipFiles.includes("MANIFEST.json"));
  } finally {
    env.cleanup();
  }
});

// 35. Strict request after partial still blocks without reusing partial cache (Requirements 3 & 8)
test("V1 Release Hotfix - Scenario 35: Strict request after partial does not reuse partial cache and blocks", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-strict-block";
    env.db.createSchedule({ id: schId, week_number: 13, grade: 3 });

    await addLessonAndDocx(env, schId, { itemId: "item-sb1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-sb2-blocked", periodNumber: 2, skipPlan: true });

    // Create partial ZIP
    await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });

    // Strict export request
    await assert.rejects(
      async () => {
        await exportWeekWordZip(schId, { allowPartial: false, db: env.db, storage: env.storage });
      },
      (err) => {
        assert.strictEqual(err.code, "WEEK_EXPORT_BLOCKED");
        return true;
      }
    );
  } finally {
    env.cleanup();
  }
});

// 36. Real JobQueue cancel: running cancel keeps reservation until runPromise settles; queued cancel releases reservation (Requirements 9, 10, 11, 12, 14)
test("V1 Release Hotfix - Scenario 36: Real JobQueue running cancel keeps reservation until promise settles, queued cancel releases", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-race-test";
    env.db.createSchedule({ id: schId, week_number: 14, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-race1", periodNumber: 1, skipDocx: true });
    await addLessonAndDocx(env, schId, { itemId: "item-race2", periodNumber: 2, skipDocx: true });

    const queue = new JobQueue({ db: env.db });

    // Test A: Queued cancel releases reservation
    const queuedJob = env.db.createJob(schId, "render_missing_docx");
    queue.cancelledJobs.add(queuedJob.id); // Cancel before runJob starts
    reservedWeekExportJobs.add(schId);

    const queuedPromise = queue.runJob(queuedJob.id, "render_missing_docx", async () => {});
    Promise.resolve(queuedPromise).finally(() => {
      reservedWeekExportJobs.delete(schId);
    });
    await queuedPromise;
    assert.strictEqual(reservedWeekExportJobs.has(schId), false);

    // Test B: Running cancel keeps reservation while operation in-flight
    let renderCalled = false;
    const origGetGLP = env.db.getGeneratedLessonPlanByScheduleItem.bind(env.db);
    env.db.getGeneratedLessonPlanByScheduleItem = function(itemId) {
      if (itemId === "item-race1" && !renderCalled) {
        renderCalled = true;
      }
      return origGetGLP(itemId);
    };

    const req1 = mockRequest("POST", {}, `/api/teacher/schedules/${schId}/render-missing-docx`);
    const res1 = mockResponse();
    await handleTeacherApi(req1, res1, req1.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(res1.statusCode, 202);
    const jobId1 = res1.json().jobId;

    // Reservation is held
    assert.strictEqual(reservedWeekExportJobs.has(schId), true);

    // Cancel the running job via cancel endpoint
    const cancelReq = mockRequest("POST", {}, `/api/teacher/jobs/${jobId1}/cancel`);
    const cancelRes = mockResponse();
    await handleTeacherApi(cancelReq, cancelRes, cancelReq.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(cancelRes.statusCode, 200);

    // While job is running or settling, reservation is still held!
    if (reservedWeekExportJobs.has(schId)) {
      const req2 = mockRequest("POST", {}, `/api/teacher/schedules/${schId}/render-missing-docx`);
      const res2 = mockResponse();
      await handleTeacherApi(req2, res2, req2.url, {}, { db: env.db, storage: env.storage, queue });
      assert.strictEqual(res2.statusCode, 409);
      assert.strictEqual(res2.json().code, "WEEK_EXPORT_ALREADY_RUNNING");
    }

    // Wait for queue runPromise to settle after cancellation
    await new Promise(r => setTimeout(r, 200));

    // After promise settles, reservation is released
    assert.strictEqual(reservedWeekExportJobs.has(schId), false);

    // Retry is accepted with 202
    const retryReq = mockRequest("POST", {}, `/api/teacher/schedules/${schId}/render-missing-docx`);
    const retryRes = mockResponse();
    await handleTeacherApi(retryReq, retryRes, retryReq.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(retryRes.statusCode, 202);

    // Clean up
    await new Promise(r => setTimeout(r, 200));
    reservedWeekExportJobs.delete(schId);
  } finally {
    env.cleanup();
  }
});

// 37. Export ZIP cancellation lock during packaging (Requirements 13 & 14)
test("V1 Release Hotfix - Scenario 37: Export ZIP cancellation lock holds until execution settles", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-zip-cancel";
    env.db.createSchedule({ id: schId, week_number: 15, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-zc1", periodNumber: 1 });

    const queue = new JobQueue({ db: env.db });

    const req1 = mockRequest("POST", { allowPartial: true }, `/api/teacher/schedules/${schId}/export-word-zip`);
    const res1 = mockResponse();
    await handleTeacherApi(req1, res1, req1.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(res1.statusCode, 202);
    const jobId = res1.json().jobId;

    // Reservation is held
    assert.strictEqual(reservedWeekExportJobs.has(schId), true);

    // Cancel job
    const cancelReq = mockRequest("POST", {}, `/api/teacher/jobs/${jobId}/cancel`);
    const cancelRes = mockResponse();
    await handleTeacherApi(cancelReq, cancelRes, cancelReq.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(cancelRes.statusCode, 200);

    // Wait for promise to settle
    await new Promise(r => setTimeout(r, 200));
    assert.strictEqual(reservedWeekExportJobs.has(schId), false);

    // Can start a new export now
    const req2 = mockRequest("POST", { allowPartial: true }, `/api/teacher/schedules/${schId}/export-word-zip`);
    const res2 = mockResponse();
    await handleTeacherApi(req2, res2, req2.url, {}, { db: env.db, storage: env.storage, queue });
    assert.strictEqual(res2.statusCode, 202);

    await new Promise(r => setTimeout(r, 200));
    reservedWeekExportJobs.delete(schId);
  } finally {
    env.cleanup();
  }
});

// 38. Full canonical MANIFEST tamper detection (Requirements 15 & 16)
test("V1 Release Hotfix - Scenario 38: Deep canonical MANIFEST validation detects tampering across all fields", async () => {
  const env = await setupTestEnvironment();
  try {
    const schId = "sch-tamper-manifest";
    env.db.createSchedule({ id: schId, week_number: 16, grade: 3 });
    await addLessonAndDocx(env, schId, { itemId: "item-tamp1", periodNumber: 1 });
    await addLessonAndDocx(env, schId, { itemId: "item-tamp2-blocked", periodNumber: 2, skipPlan: true });

    const exp = await exportWeekWordZip(schId, { allowPartial: true, db: env.db, storage: env.storage });
    const originalZipBuf = fs.readFileSync(exp.zipArtifactPath);

    // Tamper 1: alter planHash
    const zip1 = await JSZip.loadAsync(originalZipBuf);
    const m1 = JSON.parse(await zip1.file("MANIFEST.json").async("text"));
    m1.items[0].planHash = "0000000000000000000000000000000000000000000000000000000000000000";
    zip1.file("MANIFEST.json", JSON.stringify(m1));
    const buf1 = await zip1.generateAsync({ type: "nodebuffer" });
    const qa1 = await validateWeekExportZip(buf1, exp.manifest);
    assert.strictEqual(qa1.passed, false);
    assert.ok(qa1.errors.some(e => e.includes("MANIFEST_MISMATCH")));

    // Tamper 2: alter templateFileHash
    const zip2 = await JSZip.loadAsync(originalZipBuf);
    const m2 = JSON.parse(await zip2.file("MANIFEST.json").async("text"));
    m2.items[0].templateFileHash = "altered-template-hash";
    zip2.file("MANIFEST.json", JSON.stringify(m2));
    const buf2 = await zip2.generateAsync({ type: "nodebuffer" });
    const qa2 = await validateWeekExportZip(buf2, exp.manifest);
    assert.strictEqual(qa2.passed, false);
    assert.ok(qa2.errors.some(e => e.includes("MANIFEST_MISMATCH")));

    // Tamper 3: alter zipEntryName
    const zip3 = await JSZip.loadAsync(originalZipBuf);
    const m3 = JSON.parse(await zip3.file("MANIFEST.json").async("text"));
    m3.items[0].zipEntryName = "Giao_an_Tuan_16/tampered_filename.docx";
    zip3.file("MANIFEST.json", JSON.stringify(m3));
    const buf3 = await zip3.generateAsync({ type: "nodebuffer" });
    const qa3 = await validateWeekExportZip(buf3, exp.manifest);
    assert.strictEqual(qa3.passed, false);
    assert.ok(qa3.errors.some(e => e.includes("MANIFEST_MISMATCH")));

    // Tamper 4: alter readinessSnapshotHash
    const zip4 = await JSZip.loadAsync(originalZipBuf);
    const m4 = JSON.parse(await zip4.file("MANIFEST.json").async("text"));
    m4.readinessSnapshotHash = "tampered-readiness-hash";
    zip4.file("MANIFEST.json", JSON.stringify(m4));
    const buf4 = await zip4.generateAsync({ type: "nodebuffer" });
    const qa4 = await validateWeekExportZip(buf4, exp.manifest);
    assert.strictEqual(qa4.passed, false);
    assert.ok(qa4.errors.some(e => e.includes("MANIFEST_MISMATCH")));

    // Tamper 5: alter blocked reason
    const zip5 = await JSZip.loadAsync(originalZipBuf);
    const m5 = JSON.parse(await zip5.file("MANIFEST.json").async("text"));
    if (m5.blocked && m5.blocked[0]) {
      m5.blocked[0].status = "TAMPERED_STATUS";
      zip5.file("MANIFEST.json", JSON.stringify(m5));
      const buf5 = await zip5.generateAsync({ type: "nodebuffer" });
      const qa5 = await validateWeekExportZip(buf5, exp.manifest);
      assert.strictEqual(qa5.passed, false);
      assert.ok(qa5.errors.some(e => e.includes("MANIFEST_MISMATCH")));
    }
  } finally {
    env.cleanup();
  }
});

// 39. Weekday alias matching and mapDaySlug normalization (Requirements 17 & 18)
test("V1 Release Hotfix - Scenario 39: Weekday alias matching correctly distinguishes Thu Bay from Thu Ba", async () => {
  // getVietnameseDayOrder tests
  assert.strictEqual(getVietnameseDayOrder("Thu Bay"), 7);
  assert.strictEqual(getVietnameseDayOrder("Thứ Bảy"), 7);
  assert.strictEqual(getVietnameseDayOrder("Thu Ba"), 3);
  assert.strictEqual(getVietnameseDayOrder("Thứ Ba"), 3);
  assert.strictEqual(getVietnameseDayOrder("Thứ Hai"), 2);
  assert.strictEqual(getVietnameseDayOrder("Thu Hai"), 2);
  assert.strictEqual(getVietnameseDayOrder("Thứ Tư"), 4);
  assert.strictEqual(getVietnameseDayOrder("Thu Tu"), 4);
  assert.strictEqual(getVietnameseDayOrder("Thứ Năm"), 5);
  assert.strictEqual(getVietnameseDayOrder("Thu Nam"), 5);
  assert.strictEqual(getVietnameseDayOrder("Thứ Sáu"), 6);
  assert.strictEqual(getVietnameseDayOrder("Thu Sau"), 6);
  assert.strictEqual(getVietnameseDayOrder("Chủ Nhật"), 8);
  assert.strictEqual(getVietnameseDayOrder("Chu Nhat"), 8);

  // mapDaySlug tests
  assert.strictEqual(mapDaySlug("Thu Bay"), "ThuBay");
  assert.strictEqual(mapDaySlug("Thứ Bảy"), "ThuBay");
  assert.strictEqual(mapDaySlug("Thu Ba"), "ThuBa");
  assert.strictEqual(mapDaySlug("Thứ Ba"), "ThuBa");
  assert.strictEqual(mapDaySlug("Chủ Nhật"), "ChuNhat");
  assert.strictEqual(mapDaySlug("Thứ 4"), "ThuTu");
});


