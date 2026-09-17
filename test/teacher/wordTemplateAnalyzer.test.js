"use strict";

const test = require("node:test");
const assert = require("node:assert");
const crypto = require("crypto");
const JSZip = require("jszip");

const {
  readDocxPackage,
  inventoryDocxPackage,
  computeBufferHash,
  analyzeWordTemplate,
  isTemplateAnalysisStale,
  WORD_TEMPLATE_ANALYZER_VERSION
} = require("../../src/teacher/word-template");

const {
  resolveAiRuntime,
  setSessionKeys
} = require("../../src/teacher/aiService");

const {
  checkGeneratedPlanFreshness
} = require("../../src/teacher/lesson-plan");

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
  ${options.hasNumbering ? '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>' : ''}
  ${options.hasHeader ? '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' : ''}
  ${options.hasFooter ? '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' : ''}
</Types>`);

  zip.file("_rels/.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`);

  zip.file("word/_rels/document.xml.rels", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  ${options.hasStyles ? '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' : ''}
  ${options.hasNumbering ? '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' : ''}
  ${options.hasHeader ? '<Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' : ''}
  ${options.hasFooter ? '<Relationship Id="rId5" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/>' : ''}
</Relationships>`);

  const docBody = options.bodyXml || `
    <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Môn: Toán</w:t></w:r></w:p>
    <w:p><w:r><w:t>Bài: Phép cộng có nhớ</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lớp: 3</w:t></w:r></w:p>
    <w:p><w:r><w:t>Thời lượng: 35 phút</w:t></w:r></w:p>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
    <w:p><w:r><w:t>Học sinh nắm vững phép cộng có nhớ trong phạm vi 1000.</w:t></w:r></w:p>
    <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>Que tính, thẻ số, bảng phụ.</w:t></w:r></w:p>
    <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>GV nêu vấn đề và ghi bảng</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>HS quan sát và thảo luận nhóm</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Cần rèn thêm cho học sinh chậm tính toán.</w:t></w:r></w:p>
  `;

  const sectPr = options.sectPrXml || `
    <w:sectPr>
      <w:pgSz w:w="11906" w:h="16838" w:orient="portrait"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>
    </w:sectPr>
  `;

  zip.file("word/document.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <w:body>
    ${docBody}
    ${sectPr}
  </w:body>
</w:document>`);

  if (options.hasStyles) {
    zip.file("word/styles.xml", options.stylesXml || `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>
        <w:sz w:val="26"/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>`);
  }

  if (options.hasNumbering) {
    zip.file("word/numbering.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:abstractNum w:abstractNumId="0">
    <w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/></w:lvl>
  </w:abstractNum>
  <w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>`);
  }

  if (options.hasHeader) {
    zip.file("word/header1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Trường Tiểu Học Kim Đồng - Tiêu đề đầu trang</w:t></w:r></w:p>
</w:hdr>`);
  }

  if (options.hasFooter) {
    zip.file("word/footer1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:ftr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:p><w:r><w:t>Trang 1 / Chân trang</w:t></w:r></w:p>
</w:ftr>`);
  }

  return await zip.generateAsync({ type: "nodebuffer" });
}

// 1. Valid DOCX package
test("Phase 7 - Scenario 1: valid DOCX package successfully analyzed", async () => {
  const buf = await createSyntheticDocx();
  const analysis = await analyzeWordTemplate(buf, { filename: "test_template.docx" });

  assert.strictEqual(analysis.schemaVersion, "word-template-analysis-v1");
  assert.strictEqual(analysis.analyzerVersion, WORD_TEMPLATE_ANALYZER_VERSION);
  assert.strictEqual(analysis.fatalErrors.length, 0);
  assert.strictEqual(analysis.document.orientation, "portrait");
  assert.ok(analysis.headings.length >= 4);
  assert.ok(analysis.tables.length >= 1);
  assert.strictEqual(analysis.mappings.activityTable.teacherColumn, 0);
  assert.strictEqual(analysis.mappings.activityTable.studentColumn, 1);
});

// 2. Invalid DOCX
test("Phase 7 - Scenario 2: invalid DOCX rejected with INVALID_DOCX / DOCUMENT_XML_MISSING", async () => {
  const badBuffer = Buffer.from("not a docx file at all");
  await assert.rejects(async () => {
    await analyzeWordTemplate(badBuffer);
  }, (err) => err.code === "INVALID_DOCX");

  const zip = new JSZip();
  zip.file("dummy.txt", "hello");
  const noDocBuffer = await zip.generateAsync({ type: "nodebuffer" });
  await assert.rejects(async () => {
    await analyzeWordTemplate(noDocBuffer);
  }, (err) => err.code === "DOCUMENT_XML_MISSING");
});

// 3. Headings I-IV
test("Phase 7 - Scenario 3: detects Vietnamese headings I through IV cleanly", async () => {
  const buf = await createSyntheticDocx();
  const analysis = await analyzeWordTemplate(buf);

  const sections = analysis.detectedSections;
  assert.ok(sections.requirements, "Mục I Yêu cầu cần đạt phải tồn tại");
  assert.ok(sections.materials, "Mục II Đồ dùng dạy học phải tồn tại");
  assert.ok(sections.activities, "Mục III Các hoạt động dạy học phải tồn tại");
  assert.ok(sections.adjustments, "Mục IV Điều chỉnh sau bài dạy phải tồn tại");
});

// 4. Tag detection
test("Phase 7 - Scenario 4: detects placeholder tags {ten_bai}, {mon}, {lop}, {thoi_luong}", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY: {ten_bai}</w:t></w:r></w:p>
      <w:p><w:r><w:t>Môn: {mon} - Lớp: {lop} - Thời lượng: {thoi_luong}</w:t></w:r></w:p>
      <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
      <w:p><w:r><w:t>{muc_tieu}</w:t></w:r></w:p>
      <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
      <w:p><w:r><w:t>Thiết bị</w:t></w:r></w:p>
      <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  assert.ok(analysis.detectedTags.includes("ten_bai"));
  assert.ok(analysis.detectedTags.includes("mon"));
  assert.ok(analysis.detectedTags.includes("lop"));
  assert.ok(analysis.detectedTags.includes("thoi_luong"));
  assert.strictEqual(analysis.mappings.lessonTitle.type, "tag");
  assert.strictEqual(analysis.mappings.lessonTitle.confidence, 1.0);
});

// 5. Split-run tags
test("Phase 7 - Scenario 5: handles split-run placeholder tags across multiple w:r/w:t runs", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <w:p>
        <w:r><w:t>{ten_</w:t></w:r>
        <w:r><w:t>bai}</w:t></w:r>
      </w:p>
      <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
      <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
      <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Hoạt động GV</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động HS</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  assert.ok(analysis.detectedTags.includes("ten_bai"), "Phải nhận diện được thẻ split-run {ten_bai}");
  assert.strictEqual(analysis.mappings.lessonTitle.tag, "ten_bai");
});

// 6. No-tag semantic mapping
test("Phase 7 - Scenario 6: infers semantic mapping on normal DOCX without any placeholder tags", async () => {
  const buf = await createSyntheticDocx();
  const analysis = await analyzeWordTemplate(buf);

  assert.strictEqual(analysis.mappings.lessonTitle.type, "paragraph");
  assert.strictEqual(analysis.mappings.lessonTitle.strategy, "after-label");
  assert.strictEqual(analysis.mappings.subject.strategy, "after-label");
  assert.strictEqual(analysis.mappings.grade.strategy, "after-label");
  assert.ok(analysis.mappings.lessonTitle.confidence >= 0.90);
});

// 7. 2-col activity table
test("Phase 7 - Scenario 7: detects 2-column activity table (GV vs HS)", async () => {
  const buf = await createSyntheticDocx();
  const analysis = await analyzeWordTemplate(buf);

  const actTable = analysis.mappings.activityTable;
  assert.ok(actTable);
  assert.strictEqual(actTable.teacherColumn, 0);
  assert.strictEqual(actTable.studentColumn, 1);
  assert.strictEqual(actTable.phaseColumn, null);
});

// 8. 3-col activity table
test("Phase 7 - Scenario 8: detects 3-column activity table (Tiến trình | GV | HS)", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
      <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
      <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Tiến trình hoạt động</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>1. Khởi động</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hát bài khởi động</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Vỗ tay hát theo</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  const actTable = analysis.mappings.activityTable;
  assert.ok(actTable);
  assert.strictEqual(actTable.phaseColumn, 0);
  assert.strictEqual(actTable.teacherColumn, 1);
  assert.strictEqual(actTable.studentColumn, 2);
});

// 9. Multiple table disambiguation
test("Phase 7 - Scenario 9: disambiguates multiple tables and selects activity table over signature table", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <!-- Table 0: Metadata/School info -->
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Trường Tiểu học Thăng Long</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Năm học: 2026 - 2027</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>

      <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
      <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
      <w:p><w:r><w:t>III. TIẾN TRÌNH DẠY HỌC</w:t></w:r></w:p>

      <!-- Table 1: Activity Table -->
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc><w:p><w:r><w:t>GV giao bài tập</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>HS làm bài tập vào vở</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>

      <!-- Table 2: Signature Table -->
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn (Ký duyệt)</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hiệu trưởng (Ký và đóng dấu)</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  assert.strictEqual(analysis.tables.length, 3);
  assert.strictEqual(analysis.mappings.activityTable.tableIndex, 1, "Phải chọn đúng Bảng 1 làm bảng hoạt động");
});

// 10. vMerge
test("Phase 7 - Scenario 10: correctly detects and models w:vMerge vertical cell merge", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>Hoạt động GV</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>Hoạt động HS</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc>
            <w:tcPr><w:vMerge w:val="restart"/></w:tcPr>
            <w:p><w:r><w:t>Merged GV cell start</w:t></w:r></w:p>
          </w:tc>
          <w:tc><w:p><w:r><w:t>HS Step 1</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc>
            <w:tcPr><w:vMerge w:val="continue"/></w:tcPr>
            <w:p><w:r><w:t></w:t></w:r></w:p>
          </w:tc>
          <w:tc><w:p><w:r><w:t>HS Step 2</w:t></w:r></w:p></w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  const table = analysis.tables[0];
  assert.strictEqual(table.rows[1].cells[0].vMerge, "restart");
  assert.strictEqual(table.rows[2].cells[0].vMerge, "continue");
});

// 11. gridSpan
test("Phase 7 - Scenario 11: correctly represents w:gridSpan horizontal cell merge", async () => {
  const buf = await createSyntheticDocx({
    bodyXml: `
      <w:tbl>
        <w:tr>
          <w:tc><w:p><w:r><w:t>GV</w:t></w:r></w:p></w:tc>
          <w:tc><w:p><w:r><w:t>HS</w:t></w:r></w:p></w:tc>
        </w:tr>
        <w:tr>
          <w:tc>
            <w:tcPr><w:gridSpan w:val="2"/></w:tcPr>
            <w:p><w:r><w:t>Hoạt động 1: Khởi động (tiêu đề chung cả 2 cột)</w:t></w:r></w:p>
          </w:tc>
        </w:tr>
      </w:tbl>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  const table = analysis.tables[0];
  assert.strictEqual(table.rows[1].cells[0].gridSpan, 2);
  assert.strictEqual(table.logicalColumnCount, 2);
});

// 12. Header/footer inventory
test("Phase 7 - Scenario 12: inventories headers and footers without modifying them", async () => {
  const buf = await createSyntheticDocx({ hasHeader: true, hasFooter: true });
  const analysis = await analyzeWordTemplate(buf);

  assert.strictEqual(analysis.headers.length, 1);
  assert.strictEqual(analysis.footers.length, 1);
  assert.strictEqual(analysis.headers[0].name, "word/header1.xml");
  assert.strictEqual(analysis.footers[0].name, "word/footer1.xml");
});

// 13. Margins/orientation
test("Phase 7 - Scenario 13: captures page orientation landscape and custom margins", async () => {
  const buf = await createSyntheticDocx({
    sectPrXml: `
      <w:sectPr>
        <w:pgSz w:w="16838" w:h="11906" w:orient="landscape"/>
        <w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1701"/>
      </w:sectPr>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  assert.strictEqual(analysis.document.orientation, "landscape");
  assert.strictEqual(analysis.document.pageMargins.topTwips, 1134);
  assert.strictEqual(analysis.document.pageMargins.leftTwips, 1701);
});

// 14. Font/style detection
test("Phase 7 - Scenario 14: extracts document font family and font size without forcing Times New Roman", async () => {
  const buf = await createSyntheticDocx({
    hasStyles: true,
    stylesXml: `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
      <w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
        <w:docDefaults>
          <w:rPrDefault>
            <w:rPr>
              <w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/>
              <w:sz w:val="28"/>
            </w:rPr>
          </w:rPrDefault>
        </w:docDefaults>
      </w:styles>
    `
  });

  const analysis = await analyzeWordTemplate(buf);
  assert.strictEqual(analysis.document.defaultFont, "Calibri");
  assert.strictEqual(analysis.document.defaultFontSize, 14);
});

// 15. Numbering awareness
test("Phase 7 - Scenario 15: detects numbering awareness when numbering.xml is present", async () => {
  const buf = await createSyntheticDocx({ hasNumbering: true });
  const pkg = await readDocxPackage(buf);
  assert.ok(pkg.numberingXml.includes("abstractNum"));

  const inv = await inventoryDocxPackage(buf);
  assert.strictEqual(inv.hasNumbering, true);
});

// 16. File hash
test("Phase 7 - Scenario 16: generates deterministic SHA-256 fileHash for template", async () => {
  const buf = await createSyntheticDocx();
  const hash = computeBufferHash(buf);
  const analysis = await analyzeWordTemplate(buf);

  assert.strictEqual(analysis.template.fileHash, hash);
});

// 17. Stale analysis
test("Phase 7 - Scenario 17: detects stale analysis when DOCX content changes", async () => {
  const buf1 = await createSyntheticDocx();
  const analysis1 = await analyzeWordTemplate(buf1);

  const freshCheck = isTemplateAnalysisStale(analysis1, buf1);
  assert.strictEqual(freshCheck.isStale, false);

  const buf2 = await createSyntheticDocx({
    bodyXml: `<w:p><w:r><w:t>Khác biệt hoàn toàn</w:t></w:r></w:p>`
  });
  const staleCheck = isTemplateAnalysisStale(analysis1, buf2);
  assert.strictEqual(staleCheck.isStale, true);
  assert.strictEqual(staleCheck.reason, "TEMPLATE_ANALYSIS_STALE");
});

// 18. Manual override persistence
test("Phase 7 - Scenario 18: manual mapping overrides take precedence and persist with confidence 1.0", async () => {
  const buf = await createSyntheticDocx();
  const analysis = await analyzeWordTemplate(buf, {
    manualOverrides: {
      activityTable: {
        tableIndex: 0,
        teacherColumn: 1,
        studentColumn: 0
      }
    }
  });

  assert.strictEqual(analysis.mappings.activityTable.teacherColumn, 1);
  assert.strictEqual(analysis.mappings.activityTable.studentColumn, 0);
  assert.strictEqual(analysis.mappings.activityTable.isManualOverride, true);
  assert.strictEqual(analysis.mappings.activityTable.confidence, 1.0);
});

// 19. Analyzer doesn't mutate original
test("Phase 7 - Scenario 19: analyzer leaves original DOCX buffer byte-for-byte immutable", async () => {
  const buf = await createSyntheticDocx();
  const hashBefore = computeBufferHash(buf);

  await analyzeWordTemplate(buf);

  const hashAfter = computeBufferHash(buf);
  assert.strictEqual(hashBefore, hashAfter, "Buffer tuyệt đối không bị thay đổi.");
});

// 20. Preflight runtime model selection
test("Phase 7 - Scenario 20: Preflight 0.1 - session selectedModel outranks serverConfig.routerModel", () => {
  const serverConfig = {
    routerModel: "ag/server-default",
    routerBaseUrl: "http://127.0.0.1:20128/v1"
  };

  setSessionKeys({
    selectedProvider: "9router",
    selectedModel: "ag/user-selected"
  });

  const runtime = resolveAiRuntime({}, serverConfig);
  assert.strictEqual(runtime.model, "ag/user-selected", "Phải ưu tiên session model thay vì serverConfig default");
});

// 21. Malformed old plan stale
test("Phase 7 - Scenario 21: Preflight 0.2 - malformed plan missing grounding source metadata is stale", () => {
  const dummyItem = { id: "item-1", matched_lesson_id: "cat-1", lesson_part: null };
  const malformedPlan1 = null;
  const malformedPlan2 = { schemaVersion: "lesson-plan-v1" }; // missing source
  const malformedPlan3 = { schemaVersion: "lesson-plan-v1", source: { catalogLessonId: "cat-1" } }; // missing revision

  const f1 = checkGeneratedPlanFreshness(null, malformedPlan1, dummyItem);
  assert.strictEqual(f1.isStale, true);
  assert.strictEqual(f1.reason, "PLAN_GROUNDING_METADATA_MISSING");

  const f2 = checkGeneratedPlanFreshness(null, malformedPlan2, dummyItem);
  assert.strictEqual(f2.isStale, true);
  assert.strictEqual(f2.reason, "PLAN_GROUNDING_METADATA_MISSING");

  const f3 = checkGeneratedPlanFreshness(null, malformedPlan3, dummyItem);
  assert.strictEqual(f3.isStale, true);
  assert.strictEqual(f3.reason, "PLAN_GROUNDING_METADATA_MISSING");
});

// 22. lessonPart freshness
test("Phase 7 - Scenario 22: Preflight 0.3 - lessonPart changed triggers LESSON_PART_CHANGED stale reason", () => {
  const plan = {
    schemaVersion: "lesson-plan-v1",
    identity: { lessonPart: "T1", totalDurationMinutes: 35 },
    source: { catalogLessonId: "cat-1", textbookId: "tb-1", revision: 1 }
  };
  const itemChanged = {
    id: "item-1",
    matched_lesson_id: "cat-1",
    lesson_part: "T2"
  };

  const freshness = checkGeneratedPlanFreshness(null, plan, itemChanged);
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "LESSON_PART_CHANGED");
});

// 23. Changed duration fresh-guard behavior
test("Phase 7 - Scenario 23: Preflight 0.3 - changed duration triggers GENERATION_OPTIONS_CHANGED", () => {
  const plan = {
    schemaVersion: "lesson-plan-v1",
    identity: { lessonPart: "T1", totalDurationMinutes: 35 },
    source: { catalogLessonId: "cat-1", textbookId: "tb-1", revision: 1 }
  };
  const item = {
    id: "item-1",
    matched_lesson_id: "cat-1",
    lesson_part: "T1"
  };

  const freshness = checkGeneratedPlanFreshness(null, plan, item, { totalDurationMinutes: 40 });
  assert.strictEqual(freshness.isStale, true);
  assert.strictEqual(freshness.reason, "GENERATION_OPTIONS_CHANGED");
});

function createMockRes(resolve) {
  let statusCode = 200;
  let headers = {};
  let responseBody = "";
  return {
    writeHead(code, h) {
      statusCode = code;
      headers = h;
    },
    end(data) {
      responseBody = data;
      let parsed = null;
      try {
        parsed = JSON.parse(responseBody);
      } catch (_) {
        parsed = responseBody;
      }
      resolve({ status: statusCode, headers, body: parsed });
    }
  };
}

const { handleTeacherApi } = require("../../src/teacher/apiRouter");
const { TeacherDatabase } = require("../../src/teacher/db");
const { TeacherStorage } = require("../../src/teacher/storage");
const fs = require("fs");
const path = require("path");
const os = require("os");

function createTestDb() {
  const tempDir = fs.mkdtempSync(path.join(os.tmpdir(), "tpl-test-"));
  const storage = new TeacherStorage(tempDir);
  const db = new TeacherDatabase(":memory:");
  db.storage = storage;
  return db;
}

// 24. API Upload & Auto-Analyze
test("Phase 7 - Scenario 24: API POST /api/teacher/subject-templates uploads and auto-analyzes template", async () => {
  const db = createTestDb();
  const buf = await createSyntheticDocx();
  const base64 = buf.toString("base64");

  const req = {
    method: "POST",
    body: {
      filename: "mau_toan_lop_3.docx",
      base64,
      subject: "Toán",
      gradeScope: "3"
    }
  };

  const resData = await new Promise((resolve) => {
    handleTeacherApi(req, createMockRes(resolve), "/api/teacher/subject-templates", {}, { db });
  });

  assert.strictEqual(resData.status, 201);
  assert.ok(resData.body.template);
  assert.ok(resData.body.analysis);
  assert.strictEqual(resData.body.template.subject, "Toán");
  assert.strictEqual(resData.body.analysis.schemaVersion, "word-template-analysis-v1");
  assert.strictEqual(resData.body.analysis.mappings.activityTable.teacherColumn, 0);
  assert.strictEqual(resData.body.analysis.mappings.activityTable.studentColumn, 1);
});

// 25. API GET /analysis & Freshness
test("Phase 7 - Scenario 25: API GET /api/teacher/subject-templates/:id/analysis returns analysis and freshness", async () => {
  const db = createTestDb();
  const buf = await createSyntheticDocx();
  const tmpFile = path.join(db.storage.paths.templates, "test_template.docx");
  fs.writeFileSync(tmpFile, buf);

  const tpl = db.saveSubjectTemplate({
    id: "tpl-1",
    name: "Mẫu Toán",
    subject: "Toán",
    docx_path: tmpFile
  });

  // 1. Analyze first
  const analyzeReq = { method: "POST", body: {} };
  await new Promise((resolve) => {
    handleTeacherApi(analyzeReq, createMockRes(resolve), `/api/teacher/subject-templates/${tpl.id}/analyze`, {}, { db });
  });

  // 2. Query analysis
  const getReq = { method: "GET" };
  const resData = await new Promise((resolve) => {
    handleTeacherApi(getReq, createMockRes(resolve), `/api/teacher/subject-templates/${tpl.id}/analysis`, {}, { db });
  });

  assert.strictEqual(resData.status, 200);
  assert.strictEqual(resData.body.isStale, false);
  assert.strictEqual(resData.body.analysis.schemaVersion, "word-template-analysis-v1");
});

// 26. API PATCH /mapping manual overrides
test("Phase 7 - Scenario 26: API PATCH /api/teacher/subject-templates/:id/mapping updates manual mapping overrides", async () => {
  const db = createTestDb();
  const buf = await createSyntheticDocx();
  const tmpFile = path.join(db.storage.paths.templates, "test_template_override.docx");
  fs.writeFileSync(tmpFile, buf);

  const tpl = db.saveSubjectTemplate({
    id: "tpl-override",
    name: "Mẫu Toán Override",
    subject: "Toán",
    docx_path: tmpFile
  });

  const patchReq = {
    method: "PATCH",
    body: {
      activityTable: {
        tableIndex: 0,
        teacherColumn: 1,
        studentColumn: 0
      }
    }
  };

  const resData = await new Promise((resolve) => {
    handleTeacherApi(patchReq, createMockRes(resolve), `/api/teacher/subject-templates/${tpl.id}/mapping`, {}, { db });
  });

  assert.strictEqual(resData.status, 200);
  assert.strictEqual(resData.body.analysis.mappings.activityTable.teacherColumn, 1);
  assert.strictEqual(resData.body.analysis.mappings.activityTable.studentColumn, 0);
  assert.strictEqual(resData.body.analysis.mappings.activityTable.isManualOverride, true);
});

