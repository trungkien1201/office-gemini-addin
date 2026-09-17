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

  const zip = await JSZip.loadAsync(origBuf);
  zip.file("word/document.xml", "<w:document><w:body><w:p><w:r><w:t>Bài {ten_bai}</w:t></w:r></w:p></w:body></w:document>");
  const renderedBuf = await zip.generateAsync({ type: "nodebuffer" });

  const qa = await validateRenderedDocx(renderedBuf, origBuf, {}, plan);
  assert.ok(qa.warnings.some(w => w.includes("UNRESOLVED_PLACEHOLDER")));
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId, week_number: 1 });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1", period_number: 1 });

  const plan = createSamplePlan();
  const planJson = JSON.stringify(plan);
  const planHash = sha256(Buffer.from(planJson, "utf8"));

  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  const renderMetadata = {
    templateId: tplId,
    templateFileHash: tplHash,
    planHash,
    rendererVersion: WORD_RENDERER_VERSION
  };

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan,
    docx_artifact_path: rendSaved.absolutePath,
    docx_render_metadata_json: renderMetadata
  });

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
    docx_artifact_path: path.join(tmpDir, "non_existent.docx"),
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

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);
  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan({ identity: { lessonTitle: "Bài 1 Mới" } }),
    docx_artifact_path: rendSaved.absolutePath,
    docx_render_metadata_json: {
      planHash: "old_plan_hash_123",
      templateFileHash: tplHash
    }
  });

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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  const plan = createSamplePlan();
  const planHash = sha256(Buffer.from(JSON.stringify(plan), "utf8"));
  const rendSaved = storage.saveRenderedDocx("GiaoAn_Toan_Test.docx", tplBuf);

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan,
    docx_artifact_path: rendSaved.absolutePath,
    docx_render_metadata_json: {
      templateId: tplId,
      templateFileHash: "different_template_hash",
      planHash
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
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId, week_number: 1 });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, {
    id: itemId,
    subject: "Toán",
    lesson_title: "Phép cộng trong phạm vi 10 000",
    period_number: 1,
    date: "2026-10-15"
  });

  const plan = createSamplePlan();
  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Phép cộng trong phạm vi 10 000",
    plan,
    qa_status: "passed"
  });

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
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "passed"
  });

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
  const tplHash = sha256(tplBuf);
  const analysis = await analyzeWordTemplate(tplBuf);

  db.saveSubjectTemplate({
    subject: "Toán",
    grade_scope: "3",
    name: "Mẫu Toán 3",
    docx_path: tplSaved.absolutePath,
    analyzed: analysis
  });

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "passed"
  });

  await renderGeneratedLessonPlanDocx(itemId, { db, storage });
  const forcedRender = await renderGeneratedLessonPlanDocx(itemId, { db, storage, regenerate: true });
  assert.strictEqual(forcedRender.cached, false);
});

// 25. QA Gate blocks failed plan without approval
test("Phase 8 - Scenario 25: QA gate blocks failed plan when approvedQaReview is false", async () => {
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "failed",
    qa_warnings: [{ message: "Thiếu mục tiêu cần đạt" }]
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

// 26. QA Gate allows failed plan with manual approval
test("Phase 8 - Scenario 26: QA gate allows failed plan when approvedQaReview is true", async () => {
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "failed",
    qa_warnings: [{ message: "Thiếu mục tiêu cần đạt" }]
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  // Plan for Grade 3
  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan({ identity: { grade: 3 } }),
    qa_status: "passed"
  });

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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "passed"
  });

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
test("Phase 8 - Scenario 29: API POST /schedule-items/:id/render-docx succeeds and returns downloadUrl", async () => {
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "passed"
  });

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
  assert.ok(fs.existsSync(resData.docxArtifactPath));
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

  const schId = crypto.randomUUID();
  db.createSchedule({ id: schId });
  const itemId = crypto.randomUUID();
  db.addScheduleItem(schId, { id: itemId, subject: "Toán", lesson_title: "Bài 1" });

  db.saveGeneratedLessonPlan({
    schedule_item_id: itemId,
    subject: "Toán",
    grade: 3,
    lesson_title: "Bài 1",
    plan: createSamplePlan(),
    qa_status: "passed"
  });

  // Render first
  const renderRes = await renderGeneratedLessonPlanDocx(itemId, { db, storage });

  let resStatus = 0;
  let resHeaders = {};
  let streamed = false;

  const req = { method: "GET" };
  const res = {
    writeHead(s, h) { resStatus = s; resHeaders = h; },
    on() {},
    once() {},
    emit() {},
    write() { streamed = true; },
    end() { streamed = true; }
  };

  await handleTeacherApi(req, res, `/api/teacher/schedule-items/${itemId}/rendered-docx/download`, {}, { db, storage });
  assert.strictEqual(resStatus, 200);
  assert.strictEqual(resHeaders["Content-Type"], "application/vnd.openxmlformats-officedocument.wordprocessingml.document");
  assert.ok(resHeaders["Content-Disposition"].includes("attachment;"));
});
