"use strict";

const test = require("node:test");
const assert = require("node:assert");
const crypto = require("crypto");
const fs = require("fs");
const path = require("path");
const os = require("os");
const JSZip = require("jszip");

const {
  escapeXml,
  unescapeXml,
  formatTextForOoxmlRun,
  replacePlaceholdersInParagraph,
  replaceSemanticLabelsInParagraph,
  isSignatureRow,
  parseRowCells,
  generateActivityRowXml,
  renderActivityTableInDocumentXml,
  buildPlaceholderDictionary,
  editDocumentXml,
  validateRenderedDocx,
  checkRenderedDocxFreshness,
  renderGeneratedLessonPlanDocx,
  WORD_RENDERER_VERSION,
  sha256
} = require("../../src/teacher/word-renderer");

const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const { analyzeWordTemplate } = require("../../src/teacher/word-template");
const { handleTeacherApi } = require("../../src/teacher/apiRouter");

/**
 * Creates an in-memory synthetic DOCX buffer for testing
 */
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

  if (options.hasStyles) {
    zip.file("word/styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman"/><w:sz w:val="28"/></w:rPr></w:rPrDefault></w:docDefaults>
</w:styles>`);
  }

  if (options.hasHeader) {
    zip.file("word/header1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Trường Tiểu Học Kim Đồng - Giáo án 2026</w:t></w:r></w:p>
</w:hdr>`);
  }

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

function setupFreshGroundedLessonPlan(db, overrides = {}) {
  const schId = overrides.schId || crypto.randomUUID();
  const itemId = overrides.itemId || crypto.randomUUID();
  const now = new Date().toISOString();

  try {
    db.db.prepare(`
      UPDATE teaching_profiles
      SET default_grade = 3, default_book_series_id = 'ket-noi-tri-thuc', subject_overrides_json = '{}', updated_at = ?
    `).run(now);
  } catch (_) {}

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

  const { buildLessonEvidencePack } = require("../../src/teacher/evidence/lessonEvidencePackBuilder");
  let corpusHash = "mock-hash";
  try {
    const pack = buildLessonEvidencePack(db, {
      textbookId: "sgk-toan-3-tap-2",
      catalogLessonId: "bai-42",
      canonicalSubject: "Toán",
      subject: "Toán",
      grade: 3,
      bookSeriesId: "ket-noi-tri-thuc",
      title: "Phép cộng trong phạm vi 10 000",
      lessonPart: "Tiết 1",
      startPage: 12,
      endPage: 15,
      requireUnderstandingReady: true,
      allowLegacyTextGrounding: false
    });
    if (pack && pack.corpusHash) {
      corpusHash = pack.corpusHash;
    }
  } catch (_) {}

  db.createSchedule({ id: schId, week_number: 1 });
  db.addScheduleItem(schId, {
    id: itemId,
    subject: overrides.subject || "Toán",
    grade: overrides.grade !== undefined ? overrides.grade : 3,
    lesson_title: overrides.lesson_title || "Phép cộng trong phạm vi 10 000",
    lesson_part: overrides.lesson_part !== undefined ? overrides.lesson_part : "Tiết 1",
    matched_lesson_id: overrides.matched_lesson_id !== undefined ? overrides.matched_lesson_id : "bai-42",
    period_number: 1,
    date: "2026-10-15",
    ...(overrides.scheduleItem || {})
  });

  const samplePlanOverrides = overrides.plan || {};
  const plan = createSamplePlan({
    ...samplePlanOverrides,
    metadata: {
      evidenceCorpusHash: corpusHash,
      textbookIndexRevision: 1,
      ...(samplePlanOverrides.metadata || {})
    }
  });
  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: overrides.subject || "Toán",
    grade: overrides.grade !== undefined ? overrides.grade : 3,
    lesson_title: overrides.lesson_title || "Phép cộng trong phạm vi 10 000",
    plan,
    qa_status: overrides.qa_status || overrides.qaStatus || "passed",
    qa_warnings: overrides.qa_warnings || overrides.qaWarnings || []
  });

  return { schId, itemId, plan };
}

// ==================== SCENARIOS ====================

// 1. escapeXml & unescapeXml
test("Phase 8 - Scenario 1: escapeXml & unescapeXml handle special characters safely", () => {
  const raw = `Toán & Tiếng Việt <Lớp 3> "Cánh Diều" '2026'`;
  const escaped = escapeXml(raw);
  assert.strictEqual(escaped, "Toán &amp; Tiếng Việt &lt;Lớp 3&gt; &quot;Cánh Diều&quot; &apos;2026&apos;");
  const unescaped = unescapeXml(escaped);
  assert.strictEqual(unescaped, raw);

  assert.strictEqual(escapeXml(null), "");
  assert.strictEqual(escapeXml(undefined), "");
  assert.strictEqual(escapeXml(1234), "1234");
});

// 2. formatTextForOoxmlRun
test("Phase 8 - Scenario 2: formatTextForOoxmlRun converts newlines to w:br", () => {
  const multiline = "Dòng 1\nDòng 2\r\nDòng 3";
  const formatted = formatTextForOoxmlRun(multiline);
  assert.ok(formatted.includes("<w:br/>"));
  assert.strictEqual((formatted.match(/<w:br\/>/g) || []).length, 2);

  const singleLine = "Một dòng duy nhất";
  assert.strictEqual(formatTextForOoxmlRun(singleLine), "Một dòng duy nhất");
});

// 3. replacePlaceholdersInParagraph single run
test("Phase 8 - Scenario 3: replacePlaceholdersInParagraph replaces tag in single run", () => {
  const pXml = `<w:p><w:r><w:t>Tên bài: {ten_bai}</w:t></w:r></w:p>`;
  const result = replacePlaceholdersInParagraph(pXml, { ten_bai: "Phép cộng có nhớ" });
  assert.ok(result.includes("Tên bài: Phép cộng có nhớ"));
  assert.ok(!result.includes("{ten_bai}"));
});

// 4. replacePlaceholdersInParagraph split run
test("Phase 8 - Scenario 4: replacePlaceholdersInParagraph handles split-run tags across multiple runs", () => {
  const pXml = `<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Bài học: {</w:t></w:r><w:r><w:t>ten_bai</w:t></w:r><w:r><w:t>}</w:t></w:r></w:p>`;
  const result = replacePlaceholdersInParagraph(pXml, { ten_bai: "Hình tam giác" });
  assert.ok(result.includes("Hình tam giác"));
  assert.ok(!result.includes("{ten_bai}"));
  assert.ok(!result.includes("}"));
});

// 5. replacePlaceholdersInParagraph double braces {{tag}}
test("Phase 8 - Scenario 5: replacePlaceholdersInParagraph handles double braces {{tag}}", () => {
  const pXml = `<w:p><w:r><w:t>Môn học: {{mon}} - Lớp: {{lop}}</w:t></w:r></w:p>`;
  const result = replacePlaceholdersInParagraph(pXml, { mon: "Toán học", lop: "3" });
  assert.ok(result.includes("Môn học: Toán học - Lớp: 3"));
});

// 6. replaceSemanticLabelsInParagraph
test("Phase 8 - Scenario 6: replaceSemanticLabelsInParagraph replaces value after label while keeping label", () => {
  const pXml = `<w:p><w:r><w:t>Tên bài dạy: [Chưa có nội dung]</w:t></w:r></w:p>`;
  const labels = [
    { patterns: [/^(?:Tên\s*bài(?:\s*học|\s*dạy)?)\s*[:：]\s*/i], value: "Phép nhân số có 4 chữ số" }
  ];
  const result = replaceSemanticLabelsInParagraph(pXml, labels);
  assert.ok(result.includes("Tên bài dạy:"));
  assert.ok(result.includes("Phép nhân số có 4 chữ số"));
  assert.ok(!result.includes("[Chưa có nội dung]"));
});

// 7. replaceSemanticLabelsInParagraph multiple labels
test("Phase 8 - Scenario 7: replaceSemanticLabelsInParagraph handles multiple labels on same line", () => {
  const pXml = `<w:p><w:r><w:t>Môn: Tự nhiên   Lớp: 2</w:t></w:r></w:p>`;
  const labels = [
    { patterns: [/^Môn\s*:\s*/i], value: "Khoa học" },
    { patterns: [/Lớp\s*:\s*/i], value: "4" }
  ];
  const result = replaceSemanticLabelsInParagraph(pXml, labels);
  assert.ok(result.includes("Môn:"));
  assert.ok(result.includes("Khoa học"));
});

// 8. isSignatureRow
test("Phase 8 - Scenario 8: isSignatureRow detects signature keywords and rejects regular activity rows", () => {
  const sigRow1 = `<w:tr><w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc></w:tr>`;
  const sigRow2 = `<w:tr><w:tc><w:p><w:r><w:t>Hiệu trưởng phê duyệt</w:t></w:r></w:p></w:tc></w:tr>`;
  const actRow = `<w:tr><w:tc><w:p><w:r><w:t>GV giao bài tập cho học sinh</w:t></w:r></w:p></w:tc></w:tr>`;

  assert.strictEqual(isSignatureRow(sigRow1), true);
  assert.strictEqual(isSignatureRow(sigRow2), true);
  assert.strictEqual(isSignatureRow(actRow), false);
});

// 9. parseRowCells & logical columns
test("Phase 8 - Scenario 9: parseRowCells calculates logical column ranges with gridSpan", () => {
  const rowXml = `<w:tr>
    <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Tiến trình</w:t></w:r></w:p></w:tc>
    <w:tc><w:p><w:r><w:t>Hoạt động GV</w:t></w:r></w:p></w:tc>
    <w:tc><w:p><w:r><w:t>Hoạt động HS</w:t></w:r></w:p></w:tc>
  </w:tr>`;
  const cells = parseRowCells(rowXml);
  assert.strictEqual(cells.length, 3);
  assert.strictEqual(cells[0].logicalStart, 0);
  assert.strictEqual(cells[0].logicalEnd, 1);
  assert.strictEqual(cells[1].logicalStart, 2);
  assert.strictEqual(cells[2].logicalStart, 3);
});

// 10. generateActivityRowXml
test("Phase 8 - Scenario 10: generateActivityRowXml generates cloned rows with teacher and student actions", () => {
  const protoXml = `<w:tr><w:tc><w:p><w:r><w:t>GV mẫu</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS mẫu</w:t></w:r></w:p></w:tc></w:tr>`;
  const act = {
    activityNumber: 1,
    title: "Khởi động",
    phase: "Khởi động",
    durationMinutes: 5,
    teacherActivity: "GV cho học sinh chơi trò chơi.",
    studentActivity: "HS hào hứng tham gia trò chơi."
  };
  const mapping = { teacherColumn: 0, studentColumn: 1 };
  const renderedRow = generateActivityRowXml(protoXml, act, mapping, { includeSourceReferences: false });

  assert.ok(renderedRow.includes("Khởi động"));
  assert.ok(renderedRow.includes("GV cho học sinh chơi trò chơi."));
  assert.ok(renderedRow.includes("HS hào hứng tham gia trò chơi."));
});

// 11. generateActivityRowXml with source references
test("Phase 8 - Scenario 11: generateActivityRowXml includes source references when enabled", () => {
  const protoXml = `<w:tr><w:tc><w:p><w:r><w:t>GV</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS</w:t></w:r></w:p></w:tc></w:tr>`;
  const act = {
    activityNumber: 2,
    title: "Khám phá",
    teacherActivity: "GV giảng giải.",
    studentActivity: "HS theo dõi.",
    sourceReferences: [{ textbook: "Toán 3", page: 45 }]
  };
  const mapping = { teacherColumn: 0, studentColumn: 1 };
  const renderedRow = generateActivityRowXml(protoXml, act, mapping, { includeSourceReferences: true });

  assert.ok(renderedRow.includes("Nguồn SGK: Toán 3 tr. 45"));
});

// 12. renderActivityTableInDocumentXml preserves header & signature rows
test("Phase 8 - Scenario 12: renderActivityTableInDocumentXml preserves header and signature rows", () => {
  const docXml = `<w:document><w:body>
    <w:tbl>
      <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>GV</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>GV cũ</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS cũ</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Giáo viên soạn</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body></w:document>`;

  const tableMapping = { tableIndex: 0, headerRowIndex: 0, prototypeRowIndex: 1, teacherColumn: 0, studentColumn: 1 };
  const activities = [
    { activityNumber: 1, title: "Hoạt động 1", teacherActivity: "GV làm mẫu", studentActivity: "HS quan sát" },
    { activityNumber: 2, title: "Hoạt động 2", teacherActivity: "GV nhận xét", studentActivity: "HS thực hành" }
  ];

  const updatedXml = renderActivityTableInDocumentXml(docXml, tableMapping, activities);

  assert.ok(updatedXml.includes("<w:tblHeader/>"), "Phải giữ nguyên hàng tiêu đề");
  assert.ok(updatedXml.includes("Hoạt động 1"), "Phải có Hoạt động 1");
  assert.ok(updatedXml.includes("Hoạt động 2"), "Phải có Hoạt động 2");
  assert.ok(!updatedXml.includes("GV cũ"), "Hàng mẫu cũ phải được thay thế");
  assert.ok(updatedXml.includes("Tổ trưởng chuyên môn ký duyệt"), "Phải giữ nguyên hàng chữ ký");
});

// 13. buildPlaceholderDictionary
test("Phase 8 - Scenario 13: buildPlaceholderDictionary generates complete dictionary", () => {
  const plan = createSamplePlan();
  const scheduleItem = { week_number: 15, date: "2026-10-20", period_number: 2 };
  const dict = buildPlaceholderDictionary(plan, scheduleItem);

  assert.strictEqual(dict.ten_bai, "Phép cộng trong phạm vi 10 000");
  assert.strictEqual(dict.mon, "Toán");
  assert.strictEqual(dict.lop, "3");
  assert.strictEqual(dict.thoi_luong, "35 phút");
  assert.strictEqual(dict.tuan, "15");
  assert.strictEqual(dict.ngay_day, "2026-10-20");
  assert.strictEqual(dict.tiet, "2");
  assert.ok(dict.yeu_cau_can_dat.includes("Năng lực đặc thù"));
  assert.ok(dict.do_dung_day_hoc.includes("Giáo viên:"));
});

// 14. editDocumentXml
test("Phase 8 - Scenario 14: editDocumentXml coordinates placeholder and activity table replacement", () => {
  const docXml = `<w:document><w:body>
    <w:p><w:r><w:t>BÀI HỌC: {ten_bai}</w:t></w:r></w:p>
    <w:p><w:r><w:t>MÔN: {mon}</w:t></w:r></w:p>
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>GV</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Mẫu GV</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Mẫu HS</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  </w:body></w:document>`;

  const plan = createSamplePlan();
  const analysis = { mappings: { activityTable: { tableIndex: 0, headerRowIndex: 0, prototypeRowIndex: 1, teacherColumn: 0, studentColumn: 1 } } };
  const updatedXml = editDocumentXml(docXml, { plan, analysis });

  assert.ok(updatedXml.includes("BÀI HỌC: Phép cộng trong phạm vi 10 000"));
  assert.ok(updatedXml.includes("MÔN: Toán"));
  assert.ok(updatedXml.includes("Khởi động"));
});

// 15. validateRenderedDocx untouched parts verification
test("Phase 8 - Scenario 15: validateRenderedDocx passes when untouched parts have exact SHA-256 match", async () => {
  const origBuf = await createSyntheticDocx({ hasStyles: true, hasHeader: true });
  const plan = createSamplePlan();
  const analysis = await analyzeWordTemplate(origBuf);

  // Load and modify only word/document.xml
  const zip = await JSZip.loadAsync(origBuf);
  const docXml = await zip.file("word/document.xml").async("string");
  const updatedDocXml = editDocumentXml(docXml, { plan, analysis });
  zip.file("word/document.xml", updatedDocXml);
  const renderedBuf = await zip.generateAsync({ type: "nodebuffer" });

  const qa = await validateRenderedDocx(renderedBuf, origBuf, analysis, plan);
  assert.strictEqual(qa.passed, true);
  assert.strictEqual(qa.errors.length, 0);
  assert.ok(qa.stats.untouchedPartsVerified >= 4);
});

// 16. validateRenderedDocx fails when untouched part is modified
test("Phase 8 - Scenario 16: validateRenderedDocx fails with UNTOUCHED_PART_MODIFIED if styles.xml was touched", async () => {
  const origBuf = await createSyntheticDocx({ hasStyles: true });
  const plan = createSamplePlan();
  const analysis = await analyzeWordTemplate(origBuf);

  const zip = await JSZip.loadAsync(origBuf);
  // Illegally modify styles.xml
  zip.file("word/styles.xml", "<w:styles><w:corrupted/></w:styles>");
  const renderedBuf = await zip.generateAsync({ type: "nodebuffer" });

  const qa = await validateRenderedDocx(renderedBuf, origBuf, analysis, plan);
  assert.strictEqual(qa.passed, false);
  assert.ok(qa.errors.some(e => e.includes("UNTOUCHED_PART_MODIFIED")));
});

// 17. validateRenderedDocx warns on unresolved placeholders
test("Phase 8 - Scenario 17: validateRenderedDocx warns when unresolved placeholders remain", async () => {
  const origBuf = await createSyntheticDocx();
  const plan = createSamplePlan();

  // Test optional tag gives warning
  const zipWarn = await JSZip.loadAsync(origBuf);
  zipWarn.file("word/document.xml", "<w:document><w:body><w:p><w:r><w:t>Ghi chú {dieu_chinh_sau_bai_day}</w:t></w:r></w:p></w:body></w:document>");
  const renderedWarnBuf = await zipWarn.generateAsync({ type: "nodebuffer" });

  const qaWarn = await validateRenderedDocx(renderedWarnBuf, origBuf, {}, plan);
  assert.ok(qaWarn.warnings.some(w => w.includes("UNRESOLVED_PLACEHOLDER")));

  // Test required tag gives fatal error
  const zipErr = await JSZip.loadAsync(origBuf);
  zipErr.file("word/document.xml", "<w:document><w:body><w:p><w:r><w:t>Bài {ten_bai}</w:t></w:r></w:p></w:body></w:document>");
  const renderedErrBuf = await zipErr.generateAsync({ type: "nodebuffer" });

  const qaErr = await validateRenderedDocx(renderedErrBuf, origBuf, {}, plan);
  assert.strictEqual(qaErr.passed, false);
  assert.ok(qaErr.errors.some(e => e.includes("UNRESOLVED_REQUIRED_PLACEHOLDER")));
});

// 18. checkRenderedDocxFreshness
test("Phase 8 - Scenario 18: checkRenderedDocxFreshness returns fresh when files and hashes match", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-fresh-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_Lop3.docx", tplBuf);
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  const tpl = db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });
  const tplId = tpl.id;

  const { itemId, plan } = setupFreshGroundedLessonPlan(db, {
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1"
  });
  const planJson = JSON.stringify(plan);
  const planHash = sha256(Buffer.from(planJson, "utf8"));

  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const renderMetadata = {
    templateId: tplId,
    templateFileHash: tplHash,
    planHash,
    rendererVersion: WORD_RENDERER_VERSION,
    renderedAt: new Date().toISOString(),
    scheduleItemId: itemId,
    generatedPlanId: glp.id,
    generatedPlanUpdatedAt: glp.updated_at,
    analyzerVersion: "1.1.0",
    catalogLessonId: "bai-42",
    textbookId: "sgk-toan-3-tap-2",
    textbookIndexRevision: 1
  };

  db.updateGeneratedLessonPlanDocx(itemId, rendSaved.absolutePath, renderMetadata);

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, false);
});

// 19. checkRenderedDocxFreshness RENDERED_FILE_MISSING
test("Phase 8 - Scenario 19: checkRenderedDocxFreshness flags RENDERED_FILE_MISSING when file removed", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-miss-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId, week_number: 1 });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1", period_number: 1 });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    docx_artifact_path: path.join(storage.paths.lessonPlans, "non_existent.docx"),
    docx_render_metadata_json: { planHash: "abc" }
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDERED_FILE_MISSING");
});

// 20. checkRenderedDocxFreshness PLAN_MODIFIED
test("Phase 8 - Scenario 20: checkRenderedDocxFreshness flags PLAN_MODIFIED when plan changes", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-pmod-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_Lop3.docx", tplBuf);
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  const tpl = db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId, plan } = setupFreshGroundedLessonPlan(db, {
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1"
  });

  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const renderMetadata = {
    templateId: tpl.id,
    templateFileHash: tplHash,
    planHash: "old_plan_hash_123",
    rendererVersion: WORD_RENDERER_VERSION,
    renderedAt: new Date().toISOString(),
    scheduleItemId: itemId,
    generatedPlanId: glp.id,
    generatedPlanUpdatedAt: glp.updated_at,
    analyzerVersion: "1.1.0",
    catalogLessonId: "bai-42",
    textbookId: "sgk-toan-3-tap-2",
    textbookIndexRevision: 1
  };

  db.updateGeneratedLessonPlanDocx(itemId, rendSaved.absolutePath, renderMetadata);

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "PLAN_MODIFIED");
});

// 21. checkRenderedDocxFreshness TEMPLATE_FILE_MODIFIED
test("Phase 8 - Scenario 21: checkRenderedDocxFreshness flags TEMPLATE_FILE_MODIFIED when template changes", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-tmod-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_Lop3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  const tpl = db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });
  const tplId = tpl.id;

  const { itemId, plan } = setupFreshGroundedLessonPlan(db);
  const planHash = sha256(Buffer.from(JSON.stringify(plan), "utf8"));
  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);

  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: rendSaved.absolutePath,
    renderMetadata: {
      templateId: tplId,
      templateFileHash: "different_template_hash",
      planHash,
      rendererVersion: WORD_RENDERER_VERSION,
      renderedAt: new Date().toISOString(),
      scheduleItemId: itemId,
      generatedPlanId: glp.id,
      generatedPlanUpdatedAt: glp.updated_at,
      analyzerVersion: "1.1.0",
      catalogLessonId: "bai-42",
      textbookId: "sgk-toan-3-tap-2",
      textbookIndexRevision: 1
    }
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "TEMPLATE_FILE_MODIFIED");
});

// 22. renderGeneratedLessonPlanDocx end-to-end
test("Phase 8 - Scenario 22: renderGeneratedLessonPlanDocx performs end-to-end rendering and saves artifact", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-e2e-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx({ hasStyles: true, hasHeader: true });
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  const result = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(result.success, true);
  assert.strictEqual(result.cached, false);
  assert.ok(fs.existsSync(result.docxArtifactPath));
  assert.strictEqual(result.renderMetadata.rendererVersion, WORD_RENDERER_VERSION);
  assert.strictEqual(result.qa.passed, true);

  // Check DB updated
  const updatedGlp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  assert.strictEqual(updatedGlp.docx_artifact_path, result.docxArtifactPath);
  assert.ok(updatedGlp.renderMetadata);
  assert.strictEqual(updatedGlp.renderMetadata.activityCount, 3);
});

// 23. renderGeneratedLessonPlanDocx caching
test("Phase 8 - Scenario 23: renderGeneratedLessonPlanDocx returns cached: true without rewriting when fresh", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-cache-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  const firstRender = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(firstRender.cached, false);

  const secondRender = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(secondRender.cached, true);
  assert.strictEqual(secondRender.docxArtifactPath, firstRender.docxArtifactPath);
});

// 24. renderGeneratedLessonPlanDocx regenerate: true
test("Phase 8 - Scenario 24: renderGeneratedLessonPlanDocx regenerates when regenerate: true is passed", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-regen-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  const forcedRender = await renderGeneratedLessonPlanDocx(itemId, { db, storage, regenerate: true });
  assert.strictEqual(forcedRender.cached, false);
});

// 25. QA Gate blocks review plan without approval and blocks failed plan always
test("Phase 8 - Scenario 25: QA gate blocks review plan when approvedQaReview is false", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-qa-block-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    qaStatus: "review",
    qaWarnings: [{ message: "Thiếu mục tiêu cần đạt" }]
  });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedQaReview: false });
    },
    (err) => {
      assert.strictEqual(err.code, "QA_REVIEW_REQUIRED");
      return true;
    }
  );
});

// 26. QA Gate allows review plan with manual approval
test("Phase 8 - Scenario 26: QA gate allows review plan when approvedQaReview is true", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-qa-allow-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    qaStatus: "review",
    qaWarnings: [{ message: "Cần xem lại mục tiêu" }]
  });

  const res = await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedQaReview: true });
  assert.strictEqual(res.success, true);
  assert.strictEqual(res.renderMetadata.approvedQaReview, true);
});

// 27. Template grade mismatch rejection
test("Phase 8 - Scenario 27: renderGeneratedLessonPlanDocx rejects wrong-grade template", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-gmis-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_4.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  // Template for Grade 4
  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "4",
    name: "Mẫu Toán 4",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, { grade: 3 });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage });
    },
    (err) => {
      assert.ok(err.code === "TEMPLATE_NOT_FOUND" || err.code === "TEMPLATE_GRADE_MISMATCH");
      return true;
    }
  );
});

// 28. Stale template rejection
test("Phase 8 - Scenario 28: renderGeneratedLessonPlanDocx rejects stale template analysis", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-tstale-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  // Stored analysis has different hash
  const staleAnalysis = {
    ...analysis,
    template: { ...(analysis.template || {}), fileHash: "old_hash_outdated" }
  };
  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: staleAnalysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage });
    },
    (err) => {
      assert.strictEqual(err.code, "TEMPLATE_STALE");
      return true;
    }
  );
});

// 29. API POST /api/teacher/schedule-items/:id/render-docx
test("Phase 8 - Scenario 29: API POST /schedule-items/:id/render-docx succeeds and returns downloadUrl without docxArtifactPath", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-api-post-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  let resStatus = 0;
  let resData = null;
  const req = { method: "POST", body: {} };
  const res = {
    writeHead(s) { resStatus = s; },
    end(d) { resData = JSON.parse(d); }
  };

  await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/render-docx`, {}, { db, storage });
  assert.strictEqual(resStatus, 200);
  assert.strictEqual(resData.success, true);
  assert.ok(resData.downloadUrl.includes(`/download`));
  assert.strictEqual(resData.docxArtifactPath, undefined);
});

// 30. API GET /api/teacher/schedule-items/:id/rendered-docx
test("Phase 8 - Scenario 30: API GET /schedule-items/:id/rendered-docx returns status", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-api-get-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  let resStatus = 0;
  let resData = null;
  const req = { method: "GET" };
  const res = {
    writeHead(s) { resStatus = s; },
    end(d) { resData = JSON.parse(d); }
  };

  await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/rendered-docx`, {}, { db, storage });
  assert.strictEqual(resStatus, 200);
  assert.strictEqual(resData.exists, false);
});

// 31. API GET /api/teacher/schedule-items/:id/rendered-docx/download
test("Phase 8 - Scenario 31: API GET /download streams physical docx file", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p8-api-dl-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // Render first
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  let resStatus = 0;
  let resHeaders = {};

  const req = { method: "GET" };
  const res = {
    writeHead(s, h) { resStatus = s; resHeaders = h; },
    on() {},
    once() {},
    emit() {},
    write() {},
    end() {}
  };

  await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/rendered-docx/download`, {}, { db, storage });
  assert.strictEqual(resStatus, 200);
  assert.strictEqual(resHeaders["Content-Type"], "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  assert.ok(resHeaders["Content-Disposition"].includes("attachment;"));
});

// ==================== PHASE 8.1 HARDENING SCENARIOS (41-54) ====================

// 41. No-tag template E2E replaces sections and metadata while preserving styles and headers
test("Phase 8.1 - Scenario 41: no-tag template E2E replaces sections and metadata while preserving styles and headers", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-notag-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  // Create template without curly brace placeholders, purely semantic headings
  const noTagBody = `
    <w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Môn học: Toán</w:t></w:r></w:p>
    <w:p><w:r><w:t>Tên bài dạy: Bài mẫu</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lớp: 3</w:t></w:r></w:p>
    <w:p><w:r><w:t>Thời gian thực hiện: 35 phút</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
    <w:p><w:r><w:t>Mô tả yêu cầu cần đạt mẫu của giáo viên</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>Đồ dùng mẫu của giáo viên và học sinh</w:t></w:r></w:p>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC CHỦ YẾU</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>GV tổ chức khởi động</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>HS tham gia tích cực</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:rPr><w:b/></w:rPr><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Ghi chú điều chỉnh mẫu</w:t></w:r></w:p>
  `;

  const tplBuf = await createSyntheticDocx({ bodyXml: noTagBody, hasStyles: true, hasHeader: true });
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_NoTag_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu NoTag Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  const renderResult = await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedTemplateMapping: true });
  assert.strictEqual(renderResult.success, true);
  assert.ok(fs.existsSync(renderResult.docxArtifactPath));

  // Inspect generated document
  const renderedBuf = fs.readFileSync(renderResult.docxArtifactPath);
  const zip = await JSZip.loadAsync(renderedBuf);
  const docXml = await zip.file("word/document.xml").async("text");

  // Headings preserved
  assert.ok(docXml.includes("I. YÊU CẦU CẦN ĐẠT"));
  assert.ok(docXml.includes("II. ĐỒ DÙNG DẠY HỌC"));
  assert.ok(docXml.includes("IV. ĐIỀU CHỈNH SAU BÀI DẠY"));

  // Content replaced with grounded plan content
  assert.ok(docXml.includes("Thực hiện được phép cộng có nhớ"));
  assert.ok(docXml.includes("Bộ đồ dùng dạy toán lớp 3"));
  assert.ok(docXml.includes("SGK Toán 3 tập 2"));

  // QA check
  const qa = await validateRenderedDocx(renderedBuf, tplBuf, analysis, createSamplePlan());
  assert.strictEqual(qa.passed, true);
});

// 42. Stale plan rejected with PLAN_STALE before render
test("Phase 8.1 - Scenario 42: stale plan rejected with PLAN_STALE before render", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-stale-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // Alter schedule item to make plan stale (lesson_part changed)
  db.updateScheduleItem(itemId, { lesson_part: "Tiết 2" });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage });
    },
    (err) => {
      assert.strictEqual(err.code, "PLAN_STALE");
      assert.strictEqual(err.reason, "LESSON_PART_CHANGED");
      return true;
    }
  );
});

// 43. QA review status requires approvedQaReview: true
test("Phase 8.1 - Scenario 43: QA review status requires approvedQaReview: true", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-qarev-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    qaStatus: "review",
    qaWarnings: [{ message: "Đồ dùng dạy học chưa chi tiết" }]
  });

  // Without approval -> blocked
  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedQaReview: false });
    },
    (err) => {
      assert.strictEqual(err.code, "QA_REVIEW_REQUIRED");
      return true;
    }
  );

  // With approval -> allowed
  const res = await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedQaReview: true });
  assert.strictEqual(res.success, true);
  assert.strictEqual(res.renderMetadata.approvedQaReview, true);
});

// 44. QA failed or error status ALWAYS blocked with LESSON_PLAN_QA_FAILED
test("Phase 8.1 - Scenario 44: QA failed or error status ALWAYS blocked with LESSON_PLAN_QA_FAILED", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-qafail-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  // Test failed
  const { itemId: failedItemId } = setupFreshGroundedLessonPlan(db, {
    qaStatus: "failed",
    qaWarnings: [{ message: "Mục tiêu không đạt chuẩn" }]
  });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(failedItemId, { db, storage, approvedQaReview: true });
    },
    (err) => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );

  // Test error
  const { itemId: errorItemId } = setupFreshGroundedLessonPlan(db, {
    qaStatus: "error",
    qaWarnings: [{ message: "Lỗi cấu trúc nghiêm trọng" }]
  });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(errorItemId, { db, storage, approvedQaReview: true });
    },
    (err) => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );
});

// 45. Template with needsReview requires mappingConfirmation or approvedTemplateMapping
test("Phase 8.1 - Scenario 45: template with needsReview requires mappingConfirmation or approvedTemplateMapping", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-needsrev-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);
  analysis.needsReview = true;

  const tplRecord = db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // Without confirmation and without approvedTemplateMapping -> blocked
  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage });
    },
    (err) => {
      assert.strictEqual(err.code, "TEMPLATE_MAPPING_REVIEW_REQUIRED");
      return true;
    }
  );

  // With option approvedTemplateMapping: true -> allowed
  const res1 = await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedTemplateMapping: true });
  assert.strictEqual(res1.success, true);

  // With mappingConfirmation stored on template -> allowed without approvedTemplateMapping option
  analysis.mappingConfirmation = {
    confirmed: true,
    confirmedAt: new Date().toISOString(),
    templateFileHash: tplHash,
    analyzerVersion: analysis.analyzerVersion || "1.1.0"
  };
  db.updateSubjectTemplate(tplRecord.id, { analyzed: analysis });

  const res2 = await renderGeneratedLessonPlanDocx(itemId, { db, storage, regenerate: true });
  assert.strictEqual(res2.success, true);
});

// 46. Activity row replacement strictly bounded by activityStartRow and activityEndRow
test("Phase 8.1 - Scenario 46: activity row replacement strictly bounded by activityStartRow and activityEndRow", async () => {
  const tableXml = `
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>Tiêu đề chính 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Tiêu đề chính 2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Tiêu đề chính 3</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Hoạt động</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>GV</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>HĐ 1</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>GV làm việc</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS làm việc</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>HĐ 2</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>GV củng cố</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>HS ghi nhớ</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Tổ trưởng ký tên</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ghi chú cuối</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Giáo viên ký tên</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  `;

  const activities = [
    { name: "Hoạt động khởi động mới", teacherActions: "GV hướng dẫn bài tập mới", studentActions: "HS làm bài mới" }
  ];

  const columnMapping = { name: 0, teacherActions: 1, studentActions: 2 };
  const rendered = renderActivityTableInDocumentXml(tableXml, activities, {
    prototypeRowIndex: 2,
    activityStartRow: 2,
    activityEndRow: 3,
    columnMapping
  });

  // Headers preserved
  assert.ok(rendered.includes("Tiêu đề chính 1"));
  assert.ok(rendered.includes("Hoạt động"));

  // Trailing signatures preserved
  assert.ok(rendered.includes("Tổ trưởng ký tên"));
  assert.ok(rendered.includes("Giáo viên ký tên"));

  // Replaced content present
  assert.ok(rendered.includes("Hoạt động khởi động mới"));
  assert.ok(rendered.includes("GV hướng dẫn bài tập mới"));
  assert.ok(rendered.includes("HS làm bài mới"));

  // Old activity content replaced
  assert.ok(!rendered.includes("HĐ 1"));
  assert.ok(!rendered.includes("HĐ 2"));
});

// 47. prototypeRowIndex out of bounds throws ACTIVITY_PROTOTYPE_ROW_NOT_FOUND
test("Phase 8.1 - Scenario 47: prototypeRowIndex out of bounds throws ACTIVITY_PROTOTYPE_ROW_NOT_FOUND", () => {
  const tableXml = `
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr><w:tc><w:p><w:r><w:t>Row 1</w:t></w:r></w:p></w:tc></w:tr>
    </w:tbl>
  `;

  assert.throws(
    () => {
      renderActivityTableInDocumentXml(tableXml, [{ name: "A", teacherActions: "B", studentActions: "C" }], {
        prototypeRowIndex: 10,
        activityStartRow: 1,
        activityEndRow: 1,
        columnMapping: { name: 0, teacherActions: 0, studentActions: 0 }
      });
    },
    (err) => {
      assert.strictEqual(err.code, "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND");
      return true;
    }
  );
});

// 48. vMerge continuation in prototype row throws UNSAFE_PROTOTYPE_MERGE
test("Phase 8.1 - Scenario 48: vMerge continuation in prototype row throws UNSAFE_PROTOTYPE_MERGE", () => {
  const tableXml = `
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:vMerge/></w:tcPr><w:p><w:r><w:t>Merged continuation</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Normal</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  `;

  assert.throws(
    () => {
      renderActivityTableInDocumentXml(tableXml, [{ name: "A", teacherActions: "B", studentActions: "C" }], {
        prototypeRowIndex: 1,
        activityStartRow: 1,
        activityEndRow: 1,
        columnMapping: { name: 0, teacherActions: 1, studentActions: 1 }
      });
    },
    (err) => {
      assert.strictEqual(err.code, "UNSAFE_PROTOTYPE_MERGE");
      return true;
    }
  );
});

// 49. gridSpan logical column collision throws AMBIGUOUS_ACTIVITY_COLUMN_MAPPING
test("Phase 8.1 - Scenario 49: gridSpan logical column collision throws AMBIGUOUS_ACTIVITY_COLUMN_MAPPING", () => {
  const tableXml = `
    <w:tbl>
      <w:tr><w:tc><w:p><w:r><w:t>Header</w:t></w:r></w:p></w:tc></w:tr>
      <w:tr>
        <w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr><w:p><w:r><w:t>Col 0 and 1 merged</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Col 2</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  `;

  assert.throws(
    () => {
      renderActivityTableInDocumentXml(tableXml, [{ name: "A", teacherActions: "B", studentActions: "C" }], {
        prototypeRowIndex: 1,
        activityStartRow: 1,
        activityEndRow: 1,
        columnMapping: { teacherActions: 0, studentActions: 1 }
      });
    },
    (err) => {
      assert.strictEqual(err.code, "AMBIGUOUS_ACTIVITY_COLUMN_MAPPING");
      return true;
    }
  );
});

// 50. Zero pedagogical fabrication: empty materials stays empty with MATERIALS_EMPTY warning
test("Phase 8.1 - Scenario 50: zero pedagogical fabrication: empty materials stays empty with MATERIALS_EMPTY warning", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-nomat-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    plan: {
      materials: { teacher: [], students: [] }
    }
  });

  const result = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(result.success, true);

  // Inspect generated DOCX: should NOT fabricate random school equipment
  const renderedBuf = fs.readFileSync(result.docxArtifactPath);
  const zip = await JSZip.loadAsync(renderedBuf);
  const docXml = await zip.file("word/document.xml").async("text");

  assert.ok(!docXml.includes("Bộ đồ dùng dạy toán lớp 3"));
  assert.ok(!docXml.includes("máy tính bảng"));
  assert.ok(!docXml.includes("phấn màu"));

  // Check QA has warning MATERIALS_EMPTY
  assert.ok(result.qa.warnings.some((w) => (w.code === "MATERIALS_EMPTY" || (typeof w === "string" && w.includes("MATERIALS_EMPTY")))));
});

// 51. Missing teacher or student actions in activity throws ACTIVITY_CONTENT_MISSING
test("Phase 8.1 - Scenario 51: missing teacher or student actions in activity throws ACTIVITY_CONTENT_MISSING", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-actmiss-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    plan: {
      activities: [
        {
          id: "ACT-1",
          name: "Khởi động",
          phase: "Khởi động",
          durationMinutes: 5,
          objectiveIds: ["OBJ-1"],
          teacherActions: "", // EMPTY!
          studentActions: "HS trả lời câu hỏi",
          expectedProducts: "Sản phẩm khởi động"
        }
      ]
    }
  });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage });
    },
    (err) => {
      assert.strictEqual(err.code, "RENDER_QA_FAILED");
      assert.ok(err.qaErrors.some((e) => e.includes("ACTIVITY_CONTENT_MISSING")));
      return true;
    }
  );
});

// 52. Renderer version change triggers RENDERER_VERSION_CHANGED
test("Phase 8.1 - Scenario 52: renderer version change triggers RENDERER_VERSION_CHANGED", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-ver-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // Render once
  const res = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(res.cached, false);

  // Update DB metadata with older renderer version
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const modifiedMetadata = {
    ...glp.renderMetadata,
    rendererVersion: "0.1.0"
  };
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: glp.docx_artifact_path,
    renderMetadata: modifiedMetadata
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDERER_VERSION_CHANGED");
});

// 53. API strips docxArtifactPath from public JSON endpoints and enforces containment in storage.paths.lessonPlans
test("Phase 8.1 - Scenario 53: API strips docxArtifactPath from public JSON endpoints and enforces containment in storage.paths.lessonPlans", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-api-sec-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // 1. POST /render-docx
  let postData = null;
  let postStatus = 0;
  await handleTeacherApi(
    { method: "POST", body: {} },
    { writeHead(s) { postStatus = s; }, end(d) { postData = JSON.parse(d); } },
    `/api/teacher/schedule-items/${itemId}/render-docx`,
    {},
    { db, storage }
  );
  assert.strictEqual(postStatus, 200);
  assert.strictEqual(postData.docxArtifactPath, undefined);
  assert.ok(postData.downloadUrl);

  // 2. GET /rendered-docx
  let getStatus = 0;
  let getData = null;
  await handleTeacherApi(
    { method: "GET" },
    { writeHead(s) { getStatus = s; }, end(d) { getData = JSON.parse(d); } },
    `/api/teacher/schedule-items/${itemId}/rendered-docx`,
    {},
    { db, storage }
  );
  assert.strictEqual(getStatus, 200);
  assert.strictEqual(getData.docxArtifactPath, undefined);
  assert.strictEqual(getData.exists, true);

  // 3. Containment check on /download: path outside storage.paths.lessonPlans is rejected
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const outsidePath = path.join(storage.paths.temp, "evil.docx");
  fs.writeFileSync(outsidePath, "fake content");
  db.updateGeneratedLessonPlanDocx(itemId, { docxArtifactPath: outsidePath, renderMetadata: glp.renderMetadata });

  let dlStatus = 0;
  let dlData = null;
  await handleTeacherApi(
    { method: "GET" },
    { writeHead(s) { dlStatus = s; }, end(d) { dlData = JSON.parse(d); } },
    `/api/teacher/schedule-items/${itemId}/rendered-docx/download`,
    {},
    { db, storage }
  );
  assert.strictEqual(dlStatus, 403);
  assert.strictEqual(dlData.code, "FORBIDDEN");
});

// 54. Atomic rerender uses unique temp file and rolls back on DB failure without corrupting old artifact
test("Phase 8.1 - Scenario 54: atomic rerender uses unique temp file and rolls back on DB failure without corrupting old artifact", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p81-atomic-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);

  // Initial successful render
  const initialResult = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(initialResult.success, true);
  const origArtifactPath = initialResult.docxArtifactPath;
  const origContent = fs.readFileSync(origArtifactPath);

  // Now monkey-patch db.updateGeneratedLessonPlanDocx to fail
  const origUpdate = db.updateGeneratedLessonPlanDocx.bind(db);
  db.updateGeneratedLessonPlanDocx = () => {
    throw new Error("DB transaction failure simulated");
  };

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage, regenerate: true });
    },
    (err) => {
      assert.ok(err.message.includes("DB transaction failure simulated"));
      return true;
    }
  );

  // Verify original artifact still exists with unmodified content
  assert.ok(fs.existsSync(origArtifactPath));
  assert.deepStrictEqual(fs.readFileSync(origArtifactPath), origContent);

  // Verify temp directory contains no leftover candidate docx
  const tempFiles = fs.readdirSync(storage.paths.temp).filter((f) => f.endsWith(".docx"));
  assert.strictEqual(tempFiles.length, 0);

  // Restore method
  db.updateGeneratedLessonPlanDocx = origUpdate;
});

// 55. Old 1.0.0 artifact triggers RENDERER_VERSION_CHANGED
test("Phase 8.2 - Scenario 55: old 1.0.0 artifact triggers RENDERER_VERSION_CHANGED", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-v10-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  const res = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(res.cached, false);

  // Set rendererVersion to 1.0.0
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: glp.docx_artifact_path,
    renderMetadata: {
      ...glp.renderMetadata,
      rendererVersion: "1.0.0"
    }
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDERER_VERSION_CHANGED");
  assert.strictEqual(freshness.recordedRendererVersion, "1.0.0");
  assert.strictEqual(freshness.currentRendererVersion, "1.1.0");
});

// 56. Missing rendererVersion in metadata triggers RENDER_METADATA_INCOMPLETE
test("Phase 8.2 - Scenario 56: missing rendererVersion in metadata triggers RENDER_METADATA_INCOMPLETE", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-nover-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const metaNoVer = { ...glp.renderMetadata };
  delete metaNoVer.rendererVersion;

  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: glp.docx_artifact_path,
    renderMetadata: metaNoVer
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDER_METADATA_INCOMPLETE");
  assert.strictEqual(freshness.missingField, "rendererVersion");
});

// 57. Incomplete render provenance triggers RENDER_METADATA_INCOMPLETE
test("Phase 8.2 - Scenario 57: incomplete render provenance triggers RENDER_METADATA_INCOMPLETE", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-prov-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);

  // Missing planHash
  const metaNoHash = { ...glp.renderMetadata };
  delete metaNoHash.planHash;
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: glp.docx_artifact_path,
    renderMetadata: metaNoHash
  });

  let freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDER_METADATA_INCOMPLETE");
  assert.strictEqual(freshness.missingField, "planHash");

  // Missing analyzerVersion
  const metaNoAnalyzer = { ...glp.renderMetadata, planHash: "somehash" };
  delete metaNoAnalyzer.analyzerVersion;
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: glp.docx_artifact_path,
    renderMetadata: metaNoAnalyzer
  });

  freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDER_METADATA_INCOMPLETE");
  assert.strictEqual(freshness.missingField, "analyzerVersion");
});

// 58. Strict QA allowlist: qa_status="pending" blocked even with approvedQaReview: true
test("Phase 8.2 - Scenario 58: strict QA allowlist: qa_status='pending' blocked even with approvedQaReview: true", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-qapend-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    qa_status: "pending"
  });

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedQaReview: true });
    },
    (err) => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );
});

// 59. Strict QA allowlist: qa_status=null or "unknown_status" blocked with LESSON_PLAN_QA_FAILED
test("Phase 8.2 - Scenario 59: strict QA allowlist: qa_status=null or unknown string blocked with LESSON_PLAN_QA_FAILED", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-qanull-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  // Null QA status
  const { itemId: idNull } = setupFreshGroundedLessonPlan(db);
  db.db.prepare("UPDATE generated_lesson_plans SET qa_status = NULL WHERE schedule_item_id = ?").run(idNull);

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(idNull, { db, storage, approvedQaReview: true });
    },
    (err) => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );

  // Unknown QA status
  const { itemId: idUnknown } = setupFreshGroundedLessonPlan(db);
  db.db.prepare("UPDATE generated_lesson_plans SET qa_status = 'something_else' WHERE schedule_item_id = ?").run(idUnknown);

  await assert.rejects(
    async () => {
      await renderGeneratedLessonPlanDocx(idUnknown, { db, storage, approvedQaReview: true });
    },
    (err) => {
      assert.strictEqual(err.code, "LESSON_PLAN_QA_FAILED");
      return true;
    }
  );
});

// 60. Freshness path containment: artifact outside storage.paths.lessonPlans returns RENDERED_FILE_OUTSIDE_STORAGE
test("Phase 8.2 - Scenario 60: artifact outside storage.paths.lessonPlans returns RENDERED_FILE_OUTSIDE_STORAGE", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-cont-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);

  // Test prefix attack: e.g. path.join(storage.paths.lessonPlans + "-evil", "a.docx")
  const evilDir = storage.paths.lessonPlans + "-evil";
  fs.mkdirSync(evilDir, { recursive: true });
  const evilFile = path.join(evilDir, "a.docx");
  fs.writeFileSync(evilFile, "evil");

  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: evilFile,
    renderMetadata: glp.renderMetadata
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "RENDERED_FILE_OUTSIDE_STORAGE");
});

// 61. Freshness template path containment: template outside storage.paths.templates returns TEMPLATE_FILE_OUTSIDE_STORAGE
test("Phase 8.2 - Scenario 61: template outside storage.paths.templates returns TEMPLATE_FILE_OUTSIDE_STORAGE", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-tplcont-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  // Save template in evil prefix dir outside storage.paths.templates
  const evilDir = storage.paths.templates + "-evil";
  fs.mkdirSync(evilDir, { recursive: true });
  const evilTpl = path.join(evilDir, "fake.docx");
  fs.writeFileSync(evilTpl, tplBuf);

  const analysis = await analyzeWordTemplate(tplBuf);

  const tpl = db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: evilTpl,
    analyzed: analysis
  });

  const { itemId, plan } = setupFreshGroundedLessonPlan(db);
  const planHash = sha256(Buffer.from(JSON.stringify(plan), "utf8"));

  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: rendSaved.absolutePath,
    renderMetadata: {
      templateId: tpl.id,
      templateFileHash: sha256(tplBuf),
      planHash,
      rendererVersion: "1.1.0",
      renderedAt: new Date().toISOString(),
      scheduleItemId: itemId,
      generatedPlanId: glp.id,
      generatedPlanUpdatedAt: glp.updated_at,
      analyzerVersion: "1.1.0",
      catalogLessonId: "bai-42",
      textbookId: "sgk-toan-3-tap-2",
      textbookIndexRevision: 1
    }
  });

  const freshness = await checkRenderedDocxFreshness(itemId, db, storage);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "TEMPLATE_FILE_OUTSIDE_STORAGE");
});

// 62. Section IV followed by signature table preserves signature table intact
test("Phase 8.2 - Scenario 62: normal section replacement does not cross table boundaries; Section IV followed by signature table preserves signature table intact", async () => {
  const bodyWithSigTable = `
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
    </w:tbl>
    <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>{dieu_chinh_sau_bai_day}</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Giáo viên bộ môn soạn bài</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
  `;

  const tplBuf = await createSyntheticDocx({ bodyXml: bodyWithSigTable });

  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-sig-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    plan: {
      adjustmentsAfterLesson: "Cần cho học sinh làm thêm bài tập 3 trong tiết ôn tập."
    }
  });

  const result = await renderGeneratedLessonPlanDocx(itemId, { db, storage, approvedTemplateMapping: true });
  assert.strictEqual(result.success, true);

  const rendZip = await JSZip.loadAsync(fs.readFileSync(result.docxArtifactPath));
  const rendDocXml = await rendZip.file("word/document.xml").async("text");

  // Verify IV heading preserved
  assert.ok(rendDocXml.includes("IV. ĐIỀU CHỈNH SAU BÀI DẠY"));
  // Verify adjustment body replaced
  assert.ok(rendDocXml.includes("Cần cho học sinh làm thêm bài tập 3 trong tiết ôn tập."));
  // Verify table and signature text intact
  assert.ok(rendDocXml.includes("<w:tbl>"));
  assert.ok(rendDocXml.includes("Tổ trưởng chuyên môn ký duyệt"));
  assert.ok(rendDocXml.includes("Giáo viên bộ môn soạn bài"));

  const qa = await validateRenderedDocx(fs.readFileSync(result.docxArtifactPath), tplBuf);
  assert.strictEqual(qa.passed, true);
});

// 63. Section I or II with intentional table is preserved
test("Phase 8.2 - Scenario 63: section I or II with intentional table is preserved", async () => {
  const docXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
    <w:p><w:r><w:t>Nội dung cũ cần thay thế</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Bảng tiêu chí đánh giá năng lực</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>Đồ dùng cũ</w:t></w:r></w:p>
  </w:body>
</w:document>`;

  const mapping = {
    requirementsSection: { startParagraphIndex: 0, endParagraphIndex: 3 }
  };

  const plan = createSamplePlan();
  const updatedXml = editDocumentXml(docXml, { plan, analysis: { mappings: mapping } });

  // Verify requirements content was inserted
  assert.ok(updatedXml.includes("1. Về năng lực:"));
  // Verify rubric table was NOT deleted or mangled
  assert.ok(updatedXml.includes("<w:tbl>"));
  assert.ok(updatedXml.includes("Bảng tiêu chí đánh giá năng lực"));
  assert.ok(updatedXml.includes("</w:tbl>"));
});

// 64. Homework not silently dropped: inserts before Section IV or returns HOMEWORK_NOT_RENDERED warning
test("Phase 8.2 - Scenario 64: homework not silently dropped: inserts before Section IV or returns HOMEWORK_NOT_RENDERED warning", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-hw-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db, {
    plan: {
      homework: "Về nhà làm bài tập 1, 2 trong vở bài tập Toán trang 45."
    }
  });

  const result = await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  assert.strictEqual(result.success, true);

  const rendZip = await JSZip.loadAsync(fs.readFileSync(result.docxArtifactPath));
  const rendDocXml = await rendZip.file("word/document.xml").async("text");

  // Verify homework is rendered before Section IV
  assert.ok(rendDocXml.includes("Bài tập về nhà:"));
  assert.ok(rendDocXml.includes("Về nhà làm bài tập 1, 2 trong vở bài tập Toán trang 45."));
});

// 65. OPC relationship resolution: ../customXml/item1.xml resolves cleanly and passes when present, fails when missing
test("Phase 8.2 - Scenario 65: OPC relationship resolution: ../customXml/item1.xml resolves cleanly and passes when present, fails when missing", async () => {
  const origBuf = await createSyntheticDocx({
    bodyXml: '<w:p><w:r><w:t>Văn bản mẫu không có thẻ giữ chỗ</w:t></w:r></w:p>'
  });

  // Create template with customXml and relationships
  const origWithCustomXml = await JSZip.loadAsync(origBuf);
  origWithCustomXml.file("customXml/item1.xml", "<customXmlRoot/>");
  origWithCustomXml.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rIdCustom" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>
  <Relationship Id="rIdExt" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" Target="https://moet.gov.vn" TargetMode="External"/>
</Relationships>`);
  const origCustomBuf = await origWithCustomXml.generateAsync({ type: "nodebuffer" });

  // 1. Target exists in rendered package -> QA passes
  const rendBufPass = origCustomBuf;
  const qaPass = await validateRenderedDocx(rendBufPass, origCustomBuf);
  assert.strictEqual(qaPass.passed, true);
  assert.strictEqual(qaPass.errors.length, 0);

  // 2. Target missing in rendered package -> BROKEN_PACKAGE_RELATIONSHIP
  const zipMissingCustomXml = await JSZip.loadAsync(origCustomBuf);
  zipMissingCustomXml.remove("customXml/item1.xml");
  const rendBufFail = await zipMissingCustomXml.generateAsync({ type: "nodebuffer" });
  const qaFail = await validateRenderedDocx(rendBufFail, origCustomBuf);
  assert.strictEqual(qaFail.passed, false);
  assert.ok(qaFail.errors.some(e => e.includes("BROKEN_PACKAGE_RELATIONSHIP") && e.includes("customXml/item1.xml")));
});

// 66. API GET rendered-docx returns exists=false, isStale=true, reason=RENDERED_FILE_OUTSIDE_STORAGE when outside storage
test("Phase 8.2 - Scenario 66: API GET rendered-docx returns exists=false, isStale=true, reason=RENDERED_FILE_OUTSIDE_STORAGE when outside storage", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-apisec-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  const glp = db.getGeneratedLessonPlanByScheduleItem(itemId);
  // Point artifact outside storage
  const outsidePath = path.join(tmpDir, "outside.docx");
  fs.writeFileSync(outsidePath, "fake content");
  db.updateGeneratedLessonPlanDocx(itemId, {
    docxArtifactPath: outsidePath,
    renderMetadata: glp.renderMetadata
  });

  let getStatus = 0;
  let getData = null;
  await handleTeacherApi(
    { method: "GET" },
    { writeHead(s) { getStatus = s; }, end(d) { getData = JSON.parse(d); } },
    `/api/teacher/schedule-items/${itemId}/rendered-docx`,
    {},
    { db, storage }
  );

  assert.strictEqual(getStatus, 200);
  assert.strictEqual(getData.exists, false);
  assert.strictEqual(getData.isStale, true);
  assert.strictEqual(getData.reason, "RENDERED_FILE_OUTSIDE_STORAGE");
  assert.strictEqual(getData.downloadUrl, null);
  assert.strictEqual(getData.docxArtifactPath, undefined);
});

// 67. generated_lesson_plans.updated_at is NOT mutated during rendering
test("Phase 8.2 - Scenario 67: generated_lesson_plans.updated_at is NOT mutated during rendering", async () => {
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "p82-upd-"));
  const db = new TeacherDatabase(":memory:");
  const storage = new TeacherStorage(tmpDir);

  const tplBuf = await createSyntheticDocx();
  const tplSaved = storage.saveSubjectTemplateFile("Toán", "Mau_Toan_3.docx", tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const { itemId } = setupFreshGroundedLessonPlan(db);
  const glpBefore = db.getGeneratedLessonPlanByScheduleItem(itemId);
  const beforeUpdatedAt = glpBefore.updated_at;

  // Render document
  await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  const glpAfter = db.getGeneratedLessonPlanByScheduleItem(itemId);
  assert.strictEqual(glpAfter.updated_at, beforeUpdatedAt);
});

