const assert = require("node:assert/strict");
const test = require("node:test");
const PizZip = require("pizzip");
const renderer = require("../src/wordDocxRenderer");

test("wordDocxRenderer - renders valid DOCX buffer and base64 with A4 page setup and ND30 margins", async () => {
  const blocks = [
    { type: "header_table", quocHieu: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", tieuNgu: "Độc lập - Tự do - Hạnh phúc" },
    { type: "date_line", text: "Lệ Độ, ngày 21 tháng 01 năm 2025" },
    { type: "title", text: "ĐƠN KHIẾU NẠI" },
    { type: "subtitle", text: "(Về việc giải quyết chế độ)" },
    { type: "recipient_list", header: "Kính gửi:", items: ["Ban chỉ huy Quân sự Thị xã Quế Võ;", "Chủ tịch UBND Thị xã Quế Võ;"] },
    { type: "form_field", label: "Tôi là:" },
    { type: "form_field", fields: [{ label: "Sinh ngày:", value: "" }, { label: "Giới tính:", value: "" }] },
    { type: "body_paragraph", text: "Tôi làm đơn này để khiếu nại về quyết định số 01 của cơ quan có thẩm quyền theo quy định pháp luật." },
    { type: "signature_table", signerTitle: "Người làm đơn", signerNote: "(Ký, ghi rõ họ tên)", signerName: "Nguyễn Văn A" }
  ];

  const buffer = await renderer.renderVietnameseAdministrativeDocx(blocks);
  assert.ok(Buffer.isBuffer(buffer), "Phải trả về Buffer hợp lệ");
  assert.ok(buffer.length > 5000, "Buffer file DOCX phải lớn hơn 5KB");

  const base64 = await renderer.renderDocxBase64(blocks);
  assert.equal(typeof base64, "string", "Base64 phải là chuỗi");
  assert.ok(base64.length > 5000, "Chuỗi Base64 phải có độ dài hợp lệ");
  assert.equal(base64.indexOf("data:"), -1, "Không chứa prefix data URL");

  const zip = new PizZip(buffer);
  const docXml = zip.file("word/document.xml").asText();

  // 1. Kiểm tra khổ giấy A4
  assert.ok(docXml.includes('w:w="11906"'), "Khổ giấy A4 chiều rộng phải là 11906 DXA");
  assert.ok(docXml.includes('w:h="16838"'), "Khổ giấy A4 chiều cao phải là 16838 DXA");

  // 2. Kiểm tra lề giấy chuẩn Nghị định 30/2020/NĐ-CP (top 20mm=1134, bottom 20mm=1134, left 30mm=1701, right 20mm=1134)
  assert.ok(docXml.includes('w:top="1134"'), "Lề trên phải là 1134 DXA (20mm)");
  assert.ok(docXml.includes('w:bottom="1134"'), "Lề dưới phải là 1134 DXA (20mm)");
  assert.ok(docXml.includes('w:left="1701"'), "Lề trái phải là 1701 DXA (30mm)");
  assert.ok(docXml.includes('w:right="1134"'), "Lề phải phải là 1134 DXA (20mm)");

  // 3. Kiểm tra font Times New Roman
  assert.ok(docXml.includes('w:ascii="Times New Roman"'), "Font chữ phải là Times New Roman");

  // 4. Kiểm tra TabStops với leader DOT sát lề phải (~9070 DXA) và thẻ <w:tab/>
  assert.ok(docXml.includes('w:leader="dot"'), "Phải có TabStop với leader dot");
  assert.ok(docXml.includes('w:pos="9070"'), "TabStop sát lề phải tại vị trí 9070 DXA");
  assert.ok(docXml.includes("<w:tab/>"), "Phải có thẻ OpenXML <w:tab/>");

  // 5. Tuyệt đối không dùng chuỗi dấu chấm cứng >= 5 ký tự
  assert.equal(/(?:\.|\u2026){5,}/.test(docXml), false, "Tuyệt đối không chứa chuỗi dấu chấm cứng '.....'");

  // 6. Kiểm tra thụt đầu dòng 720 DXA (1.27cm) cho đoạn thân văn bản
  assert.ok(docXml.includes('w:firstLine="720"'), "Đoạn thân văn bản phải có thụt đầu dòng 720 DXA");

  // 7. Kiểm tra bảng ẩn viền (borders: none / w:val="none")
  assert.ok(docXml.includes('w:val="none"'), "Bảng Quốc hiệu và Chữ ký phải có border: none");
});

test("wordDocxRenderer - Anti-off-centering rule: Center and Right paragraphs always have firstLine=0", async () => {
  const blocks = [
    { type: "title", text: "QUYẾT ĐỊNH" },
    { type: "date_line", text: "Hà Nội, ngày 01 tháng 01 năm 2025" },
    { type: "body_paragraph", text: "Đoạn căn giữa đặc biệt", alignment: "center" },
    { type: "body_paragraph", text: "Đoạn căn phải đặc biệt", alignment: "right" }
  ];

  const buffer = await renderer.renderVietnameseAdministrativeDocx(blocks);
  const zip = new PizZip(buffer);
  const docXml = zip.file("word/document.xml").asText();

  // Trích xuất các đoạn văn căn giữa và căn phải
  const pRegex = /<w:p\b[\s\S]*?<\/w:p>/g;
  let match;
  while ((match = pRegex.exec(docXml)) !== null) {
    const pContent = match[0];
    const isCenter = pContent.includes('w:jc w:val="center"');
    const isRight = pContent.includes('w:jc w:val="right"');
    if (isCenter || isRight) {
      assert.ok(!pContent.includes('w:firstLine="720"'), "Đoạn căn giữa hoặc căn phải không được có firstLine > 0");
    }
  }
});

test("wordDocxRenderer - Multi-field rows render clean borderless table with separate dot tab stops", async () => {
  const blocks = [
    {
      type: "form_field",
      fields: [
        { label: "CCCD/CMND số:", value: "" },
        { label: "Ngày cấp:", value: "" },
        { label: "Nơi cấp:", value: "" }
      ]
    }
  ];

  const buffer = await renderer.renderVietnameseAdministrativeDocx(blocks);
  const zip = new PizZip(buffer);
  const docXml = zip.file("word/document.xml").asText();

  assert.ok(docXml.includes("<w:tbl>"), "Dòng nhiều trường phải dùng Bảng ẩn viền để chống vỡ hàng");
  assert.ok(docXml.includes('w:val="none"'), "Bảng nhiều trường phải ẩn viền");
  assert.ok(docXml.includes('w:leader="dot"'), "Mỗi cột phải có dot leader riêng");
});

test("wordDocxRenderer - parseTextToSemanticBlocks automatically detects structure from raw text", () => {
  const rawText = [
    "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM",
    "Độc lập - Tự do - Hạnh phúc",
    "---o0o---",
    "Lệ Độ, ngày 21 tháng 01 năm 2025",
    "ĐƠN KHIẾU NẠI",
    "(Về giấy gọi nhập ngũ)",
    "Kính gửi: Ban chỉ huy Quân sự Thị xã Quế Võ",
    "- Trung tâm Y tế Thị xã Quế Võ",
    "Tôi là: .......................................",
    "Sinh ngày: ...../...../......... Giới tính: ..............",
    "Địa chỉ hiện tại: .............................",
    "Tôi hiện đang sinh sống tại địa chỉ trên. Chiếu theo quy định pháp luật tôi làm đơn này.",
    "Người làm đơn",
    "(Ký, ghi rõ họ tên)",
    "Nguyễn Văn A"
  ].join("\n");

  const blocks = renderer.parseTextToSemanticBlocks(rawText);
  assert.ok(Array.isArray(blocks) && blocks.length >= 8, "Phải bóc tách được ít nhất 8 khối ngữ nghĩa");

  const types = blocks.map(b => b.type);
  assert.ok(types.includes("header_table"), "Phải có header_table");
  assert.ok(types.includes("date_line"), "Phải có date_line");
  assert.ok(types.includes("title"), "Phải có title");
  assert.ok(types.includes("subtitle"), "Phải có subtitle");
  assert.ok(types.includes("recipient_list"), "Phải có recipient_list");
  assert.ok(types.includes("form_field"), "Phải có form_field");
  assert.ok(types.includes("body_paragraph"), "Phải có body_paragraph");
  assert.ok(types.includes("signature_table"), "Phải có signature_table");
});
