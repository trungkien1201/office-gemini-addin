"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const WordEditAdapter = require("../src/wordEditAdapter");
const ExcelEditAdapter = require("../src/excelEditAdapter");

test("WordEditAdapter - applyReplaceSelection bảo tồn tiền tố d. khi đoạn là isListItem", async () => {
  let insertedHtml = null;
  let insertLoc = null;

  const mockParagraph = {
    isListItem: true,
    text: "Trong quá trình thực hiện Hợp đồng..."
  };

  const mockContext = {
    document: {
      getSelection: () => ({
        paragraphs: {
          items: [mockParagraph],
          load: () => {}
        },
        insertHtml: (html, loc) => {
          insertedHtml = html;
          insertLoc = loc;
        }
      })
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const result = await WordEditAdapter.applyReplaceSelection("d. Trong quá trình thực hiện Hợp đồng đã được cập nhật...", { run: mockRun });

  assert.equal(result.success, true);
  assert.equal(result.isListPreserved, true);
  assert.equal(insertLoc, "Replace");
  // Không được chèn thẻ khối <p> hay <div> làm mất bullet/numbering
  assert.equal(insertedHtml.includes("<p"), false);
  assert.equal(insertedHtml.includes("<div"), false);
  // Phải tước bỏ chữ "d." thừa do AI tự gõ
  assert.equal(insertedHtml.includes(">d.<"), false);
  assert.ok(insertedHtml.includes("Trong quá trình thực hiện Hợp đồng đã được cập nhật"));
});

test("WordEditAdapter - applyReplaceSelection từ chối văn bản rỗng và không gọi Office API", async () => {
  await assert.rejects(
    async () => WordEditAdapter.applyReplaceSelection(""),
    /không được để trống/
  );
  await assert.rejects(
    async () => WordEditAdapter.applyReplaceSelection("   "),
    /không được để trống/
  );
});

test("WordEditAdapter - applyReplaceSelection fallback an toàn sang insertText khi sync ném InvalidArgument", async () => {
  let textFallback = null;
  let locFallback = null;
  let syncCount = 0;

  const mockContext = {
    document: {
      getSelection: () => ({
        paragraphs: {
          items: [{ isListItem: false }],
          load: () => {}
        },
        insertHtml: () => {},
        insertText: (t, loc) => {
          textFallback = t;
          locFallback = loc;
        }
      })
    },
    sync: async () => {
      syncCount++;
      if (syncCount === 1) {
        // Lần sync đầu tiên bị giả lập lỗi InvalidArgument từ Word
        const err = new Error("The argument is invalid");
        err.code = "InvalidArgument";
        throw err;
      }
    }
  };

  const mockRun = async (callback) => callback(mockContext);
  const result = await WordEditAdapter.applyReplaceSelection("Kế hoạch giáo án tuần 1 lớp 2B", { run: mockRun });

  assert.equal(result.success, true);
  assert.equal(textFallback, "Kế hoạch giáo án tuần 1 lớp 2B");
  assert.equal(locFallback, "Replace");
});

test("WordEditAdapter - applyInsertAfterSelection gọi insertHtml với vị trí After", async () => {
  let insertedHtml = null;
  let insertLoc = null;

  const mockContext = {
    document: {
      getSelection: () => ({
        insertHtml: (html, loc) => {
          insertedHtml = html;
          insertLoc = loc;
        }
      })
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const result = await WordEditAdapter.applyInsertAfterSelection("Đoạn sau", { run: mockRun });

  assert.equal(result.success, true);
  assert.equal(insertLoc, "After");
  assert.ok(insertedHtml.includes("Times New Roman"));
});

test("WordEditAdapter - buildProcessDiagramHtml tạo bảng HTML quy trình dọc với đầy đủ các bước và mũi tên nối", () => {
  const html = WordEditAdapter.buildProcessDiagramHtml({
    title: "QUY TRÌNH ĐỀ XUẤT SỬA CHỮA XE",
    orientation: "vertical",
    steps: [
      { step: "BƯỚC 1", title: "Tiếp nhận & Báo cáo", actor: "Lái xe / Anh Sử", action: "Phát hiện sự cố và báo cho Anh Thắng", outcome: "Biên bản hỏng hóc", badgeColor: "#1e40af" },
      { step: "BƯỚC 2", title: "Lập tờ trình", actor: "Anh Thắng", action: "Lập tờ trình xin chủ trương", outcome: "Tờ trình phê duyệt", badgeColor: "#0369a1" }
    ]
  });

  assert.ok(html.includes("<table"));
  assert.ok(html.includes("QUY TRÌNH ĐỀ XUẤT SỬA CHỮA XE"));
  assert.ok(html.includes("BƯỚC 1"));
  assert.ok(html.includes("Lái xe / Anh Sử"));
  assert.ok(html.includes("Biên bản hỏng hóc"));
  assert.ok(html.includes("▼")); // Mũi tên nối khối tam giác đậm
  assert.ok(html.includes("#1e40af"));
});

test("WordEditAdapter - buildProcessDiagramHtml tạo bảng HTML quy trình phân vai làn bơi (swimlane)", () => {
  const html = WordEditAdapter.buildProcessDiagramHtml({
    title: "QUY TRÌNH SỬA XE PHÂN VAI",
    orientation: "swimlane",
    lanes: ["Lái xe", "A Thắng", "Tổng Giám đốc", "Đơn vị sửa chữa"],
    steps: [
      { step: "BƯỚC 1", title: "Báo sự cố", actor: "Lái xe", action: "Báo xe hỏng" },
      { step: "BƯỚC 2", title: "Lập đề xuất", actor: "A Thắng", action: "Lập tờ trình" }
    ]
  });

  assert.ok(html.includes("<table"));
  assert.ok(html.includes("QUY TRÌNH SỬA XE PHÂN VAI"));
  assert.ok(html.includes("Lái xe"));
  assert.ok(html.includes("A Thắng"));
  assert.ok(html.includes("Tổng Giám đốc"));
  assert.ok(html.includes("Đơn vị sửa chữa"));
});

test("WordEditAdapter - buildSwimlaneInfographicSvg tạo mã SVG làn bơi chuẩn Infographic với đường nối vuông góc và rẽ nhánh Có/Không", () => {
  const svg = WordEditAdapter.buildSwimlaneInfographicSvg({
    title: "SƠ ĐỒ QUY TRÌNH ĐỀ XUẤT, PHÊ DUYỆT VÀ THANH TOÁN SỬA CHỮA XE",
    orientation: "swimlane",
    lanes: ["Lái xe / Anh Sử", "Anh Thắng", "Tổng Giám đốc (TGĐ)"],
    steps: [
      { step: "1", title: "Tiếp nhận & báo cáo hỏng hóc", actor: "Lái xe / Anh Sử", action: "Phát hiện sự cố và báo cho Anh Thắng." },
      { step: "2", title: "Lập đề xuất chủ trương sửa chữa", actor: "Anh Thắng", action: "Tiếp nhận thông tin, lập tờ trình xin sửa chữa trình TGĐ." },
      { step: "3", title: "TGĐ phê duyệt chủ trương?", actor: "Tổng Giám đốc (TGĐ)", outcome: "Dừng / bổ sung hồ sơ" },
      { step: "4", title: "Tìm đơn vị & lấy báo giá", actor: "Anh Thắng", action: "Liên hệ gara/nhà cung cấp, khảo sát và thu thập 2–3 báo giá." },
      { step: "5", title: "TGĐ duyệt báo giá / chọn đơn vị?", actor: "TGĐ", outcome: "Khảo sát lại / bổ sung báo giá" },
      { step: "6", title: "Tiến hành sửa chữa / mua vật tư", actor: "Anh Thắng", action: "Mang xe đến gara đã duyệt hoặc mua vật tư, thiết bị thay thế." },
      { step: "7", title: "Nghiệm thu hoàn thành sửa chữa", actor: "Anh Sử / Anh Thắng", action: "Kiểm tra vận hành, xác nhận hoàn thành, lập biên bản nghiệm thu." },
      { step: "8", title: "Lập hồ sơ thanh quyết toán", actor: "Anh Thắng", action: "Tập hợp hồ sơ, trình duyệt và thanh toán cho đơn vị sửa chữa." }
    ]
  });

  assert.ok(typeof svg === "string");
  assert.ok(svg.startsWith("<svg"));
  assert.ok(svg.endsWith("</svg>"));
  assert.ok(svg.includes("SƠ ĐỒ QUY TRÌNH ĐỀ XUẤT, PHÊ DUYỆT VÀ THANH TOÁN SỬA CHỮA XE"));
  assert.ok(svg.includes("Lái xe / Anh Sử"));
  assert.ok(svg.includes("Anh Thắng"));
  assert.ok(svg.includes("Tổng Giám đốc (TGĐ)"));
  assert.ok(svg.includes("Bắt đầu"));
  assert.ok(svg.includes("Quay lại bước 2"));
  assert.ok(svg.includes("Quay lại bước 4"));
  assert.ok(svg.includes("Hoàn tất quy trình"));
  assert.ok(svg.includes('id="arr-blue"'));
  assert.ok(svg.includes('id="arr-green"'));
  assert.ok(svg.includes('id="arr-red"'));
});

test("WordEditAdapter - buildProcessDiagramHtml tạo bảng HTML quy trình ngang", () => {
  const html = WordEditAdapter.buildProcessDiagramHtml({
    orientation: "horizontal",
    steps: [
      { step: "BƯỚC 1", title: "Khảo sát", actor: "Kỹ thuật" },
      { step: "BƯỚC 2", title: "Nghiệm thu", actor: "Khách hàng" }
    ]
  });

  assert.ok(html.includes("<table"));
  assert.ok(html.includes("BƯỚC 1"));
  assert.ok(html.includes("➔")); // Mũi tên nối ngang
});

test("WordEditAdapter - applyInsertProcessDiagram gọi insertHtml với vị trí After", async () => {
  let insertedHtml = null;
  let insertLoc = null;

  const mockContext = {
    document: {
      getSelection: () => ({
        insertHtml: (h, loc) => {
          insertedHtml = h;
          insertLoc = loc;
        }
      })
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const res = await WordEditAdapter.applyInsertProcessDiagram({
    title: "QUY TRÌNH BẢO TRÌ",
    steps: [{ step: "BƯỚC 1", title: "Kiểm tra", actor: "Tổ bảo dưỡng" }]
  }, { run: mockRun });

  assert.equal(res.success, true);
  assert.equal(res.action, "insertProcessDiagram");
  assert.equal(insertLoc, "After");
  assert.ok(insertedHtml.includes("QUY TRÌNH BẢO TRÌ"));
  assert.ok(insertedHtml.includes("<table"));
});

test("WordEditAdapter - applyInsertImage gọi insertInlinePictureFromBase64 với clean Base64 và vị trí After", async () => {
  let insertedBase64 = null;
  let insertLoc = null;
  let mockPic = { width: 0, height: 0, altTextTitle: "" };

  const mockContext = {
    document: {
      getSelection: () => ({
        insertInlinePictureFromBase64: (base64, loc) => {
          insertedBase64 = base64;
          insertLoc = loc;
          return mockPic;
        }
      })
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const rawPng = "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
  const res = await WordEditAdapter.applyInsertImage(rawPng, {
    run: mockRun,
    width: 600,
    height: 400,
    altTextTitle: "Sơ đồ phân vai làn bơi"
  });

  assert.equal(res.success, true);
  assert.equal(res.action, "insertImage");
  assert.equal(insertLoc, "After");
  // Phải tước bỏ prefix data:image/png;base64,
  assert.equal(insertedBase64.startsWith("data:"), false);
  assert.equal(insertedBase64.startsWith("iVBORw0KGgo"), true);
  assert.equal(mockPic.width, 600);
  assert.equal(mockPic.height, 400);
  assert.equal(mockPic.altTextTitle, "Sơ đồ phân vai làn bơi");
});

test("WordEditAdapter - applyInsertImage quăng lỗi nếu chuỗi base64 rỗng hoặc không hợp lệ", async () => {
  await assert.rejects(async () => {
    await WordEditAdapter.applyInsertImage("", {});
  }, /không hợp lệ/);

  await assert.rejects(async () => {
    await WordEditAdapter.applyInsertImage("data:image/png;base64,", {});
  }, /không hợp lệ/);
});

test("WordEditAdapter - applyInsertAfterSelection bảo tồn mã HTML bảng không bị escape thành text", async () => {
  let insertedHtml = null;

  const mockContext = {
    document: {
      getSelection: () => ({
        insertHtml: (h) => { insertedHtml = h; }
      })
    },
    sync: async () => {}
  };

  const rawTable = "<table border='1'><tr><td>Khối quy trình</td></tr></table>";
  const mockRun = async (callback) => callback(mockContext);
  await WordEditAdapter.applyInsertAfterSelection(rawTable, { run: mockRun });

  assert.ok(insertedHtml.includes("<table border='1'><tr><td>Khối quy trình</td></tr></table>"));
  assert.equal(insertedHtml.includes("&lt;table"), false);
});

test("WordEditAdapter - applyReplaceExactMatch thay thế đúng vị trí tìm thấy bằng insertHtml", async () => {
  const items = [
    { text: "khoản 4.1", paragraphs: { items: [{ isListItem: false }], load: () => {} }, insertHtml: (h, loc) => { items[0].replaced = h; } },
    { text: "khoản 4.1", paragraphs: { items: [{ isListItem: false }], load: () => {} }, insertHtml: (h, loc) => { items[1].replaced = h; } }
  ];

  const mockContext = {
    document: {
      body: {
        search: (findText) => ({
          items: items,
          load: () => {}
        })
      }
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const res = await WordEditAdapter.applyReplaceExactMatch("khoản 4.1", "khoản 5.2", 1, { run: mockRun });

  assert.equal(res.success, true);
  assert.ok(items[1].replaced.includes("khoản 5.2"));
  assert.equal(items[0].replaced, undefined);
});

test("WordEditAdapter - applyReplaceExactMatch bảo tồn font Times New Roman, size và italic cho cụm từ inline", async () => {
  let insertedHtml = "";
  const mockFont = { name: "Times New Roman", size: 14, italic: true, bold: false, color: "#111111", load: () => {} };
  const items = [
    {
      text: "cụm từ cũ",
      font: mockFont,
      paragraphs: { items: [{ isListItem: false }], load: () => {} },
      insertHtml: (h, loc) => {
        insertedHtml = h;
        return { font: mockFont };
      }
    }
  ];

  const mockContext = {
    document: {
      body: {
        search: () => ({ items, load: () => {} })
      }
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);
  const res = await WordEditAdapter.applyReplaceExactMatch("cụm từ cũ", "cụm từ mới thay thế", 0, { run: mockRun });

  assert.equal(res.success, true);
  assert.ok(insertedHtml.includes("Times New Roman"));
  assert.ok(insertedHtml.includes("14pt"));
  assert.ok(insertedHtml.includes("font-style:italic"));
  assert.ok(insertedHtml.includes("cụm từ mới thay thế"));
  assert.equal(insertedHtml.includes("<p"), false);
});

test("ExcelEditAdapter - computeRangeFingerprint tạo mã định danh nhất quán", () => {
  const fp1 = ExcelEditAdapter.computeRangeFingerprint("Sheet1!A1:B2", 2, 2, "100");
  const fp2 = ExcelEditAdapter.computeRangeFingerprint("Sheet1!A1:B2", 2, 2, "100");
  const fp3 = ExcelEditAdapter.computeRangeFingerprint("Sheet1!A1:B2", 2, 2, "200");

  assert.equal(fp1, fp2);
  assert.notEqual(fp1, fp3);
});

test("ExcelEditAdapter - applyUpdateExcelRange từ chối nếu fingerprint không khớp và bảo toàn định dạng", async () => {
  const mockRange = {
    address: "Sheet1!A1:B2",
    rowCount: 2,
    columnCount: 2,
    values: [["100", "200"], ["300", "400"]],
    formulas: [["100", "200"], ["300", "400"]],
    numberFormat: [["0.00", "0.00"], ["0.00", "0.00"]],
    load: () => {}
  };

  const mockContext = {
    workbook: {
      getSelectedRange: () => mockRange
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);

  await assert.rejects(async () => {
    await ExcelEditAdapter.applyUpdateExcelRange([["X", "Y"]], "LỆCH_FINGERPRINT", true, { run: mockRun });
  }, /Vùng dữ liệu trên Sheet đã bị thay đổi/);
});

test("ExcelEditAdapter - applyUpdateExcelRange cập nhật đúng targetAddress, sheetName và tải updateRange.address", async () => {
  let requestedSheet = null;
  let requestedAddress = null;
  let loadedProps = [];
  let updateLoadedProps = [];
  let appliedValues = null;

  const mockUpdateRange = {
    address: "DanhMuc_NhanSu!A38:F38",
    rowCount: 1,
    columnCount: 6,
    values: [["", "", "", "", "", ""]],
    formulas: [["", "", "", "", "", ""]],
    numberFormat: [["@", "@", "@", "@", "@", "@"]],
    load: (props) => { updateLoadedProps = props; }
  };

  const mockRange = {
    address: "DanhMuc_NhanSu!A38:F38",
    rowCount: 1,
    columnCount: 6,
    values: [["", "", "", "", "", ""]],
    formulas: [["", "", "", "", "", ""]],
    numberFormat: [["@", "@", "@", "@", "@", "@"]],
    load: (props) => { loadedProps = props; },
    getCell: () => ({
      getResizedRange: () => mockUpdateRange
    })
  };

  Object.defineProperty(mockUpdateRange, "values", {
    get: () => [["", "", "", "", "", ""]],
    set: (v) => { appliedValues = v; }
  });

  const mockWorksheet = {
    name: "DanhMuc_NhanSu",
    getRange: (addr) => {
      requestedAddress = addr;
      return mockRange;
    }
  };

  const mockContext = {
    workbook: {
      worksheets: {
        getItem: (name) => {
          requestedSheet = name;
          return mockWorksheet;
        }
      }
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);

  const newValues = [["NV01", "Nguyễn Văn A", "Kế toán", "15,000,000", "Chính thức", "01/01/2024"]];
  const res = await ExcelEditAdapter.applyUpdateExcelRange(
    newValues,
    null,
    true,
    { targetAddress: "DanhMuc_NhanSu!A38:F38" },
    null,
    { run: mockRun }
  );

  assert.equal(res.success, true);
  assert.equal(requestedSheet, "DanhMuc_NhanSu");
  assert.equal(requestedAddress, "A38:F38");
  assert.ok(loadedProps.includes("address"));
  assert.ok(updateLoadedProps.includes("address"));
  assert.equal(res.address, "DanhMuc_NhanSu!A38:F38");
  assert.deepEqual(appliedValues, newValues);
  assert.equal(res.snapshot.sheetName, "DanhMuc_NhanSu");
  assert.equal(res.snapshot.address, "DanhMuc_NhanSu!A38:F38");

  // Kiểm tra hoàn tác với snapshot.sheetName
  let restoredSheet = null;
  let restoredAddress = null;
  let restoredValues = null;
  const mockRestoreRange = {
    set values(v) { restoredValues = v; }
  };
  mockWorksheet.getRange = (addr) => {
    restoredAddress = addr;
    return mockRestoreRange;
  };
  mockContext.workbook.worksheets.getItem = (name) => {
    restoredSheet = name;
    return mockWorksheet;
  };

  const undoRes = await ExcelEditAdapter.restoreRangeSnapshot(res.snapshot, { run: mockRun });
  assert.equal(undoRes.success, true);
  assert.equal(restoredSheet, "DanhMuc_NhanSu");
  assert.equal(restoredAddress, "A38:F38");
});

test("ExcelEditAdapter - parseDateToSerial chuyển đổi ngày DD/MM/YYYY sang số serial Excel chuẩn xác", () => {
  const d1 = ExcelEditAdapter.parseDateToSerial("05/09/2026");
  assert.ok(d1);
  assert.equal(d1.serial, 46270);
  assert.equal(d1.format, "dd/mm/yyyy");

  const d2 = ExcelEditAdapter.parseDateToSerial("01/12/2026");
  assert.ok(d2);
  assert.equal(d2.serial, 46357);
  assert.equal(d2.format, "dd/mm/yyyy");

  const d3 = ExcelEditAdapter.parseDateToSerial("2026-09-05");
  assert.ok(d3);
  assert.equal(d3.serial, 46270);

  // Không phải ngày
  assert.equal(ExcelEditAdapter.parseDateToSerial("DB 5960862"), null);
  assert.equal(ExcelEditAdapter.parseDateToSerial("DN1"), null);
  assert.equal(ExcelEditAdapter.parseDateToSerial("ER1369529"), null);
  assert.equal(ExcelEditAdapter.parseDateToSerial("31/02/2026"), null); // Ngày không tồn tại
});

test("ExcelEditAdapter - applyUpdateExcelRange chuẩn hóa ngày tháng chống đảo lộn MM/DD/YYYY và gán numberFormat", async () => {
  let appliedValues = null;
  let appliedFormats = null;

  const mockRange = {
    address: "LichSu_LuuTru!C36:G36",
    rowCount: 1,
    columnCount: 5,
    values: [["", "", "", "", ""]],
    formulas: [["", "", "", "", ""]],
    numberFormat: [["General", "General", "General", "General", "General"]],
    load: () => {},
    getCell: () => ({
      getResizedRange: () => mockRange
    })
  };

  Object.defineProperty(mockRange, "values", {
    get: () => [["", "", "", "", ""]],
    set: (v) => { appliedValues = v; }
  });

  Object.defineProperty(mockRange, "numberFormat", {
    get: () => [["General", "General", "General", "General", "General"]],
    set: (f) => { appliedFormats = f; }
  });

  const mockContext = {
    workbook: {
      worksheets: {
        getItem: () => ({
          getRange: () => mockRange
        })
      }
    },
    sync: async () => {}
  };

  const mockRun = async (callback) => callback(mockContext);

  const rawValues = [["DB 5960862", "DN1", "05/09/2026", "05/09/2026", "01/12/2026"]];
  const res = await ExcelEditAdapter.applyUpdateExcelRange(
    rawValues,
    null,
    true,
    { targetAddress: "LichSu_LuuTru!C36:G36" },
    null,
    { run: mockRun }
  );

  assert.equal(res.success, true);
  // Các ô text giữ nguyên, các ô ngày được chuyển thành serial number Excel
  assert.equal(appliedValues[0][0], "DB 5960862");
  assert.equal(appliedValues[0][1], "DN1");
  assert.equal(appliedValues[0][2], 46270); // 05/09/2026
  assert.equal(appliedValues[0][3], 46270); // 05/09/2026
  assert.equal(appliedValues[0][4], 46357); // 01/12/2026

  // Định dạng ngày được áp dụng 'dd/mm/yyyy'
  assert.equal(appliedFormats[0][0], "General");
  assert.equal(appliedFormats[0][1], "General");
  assert.equal(appliedFormats[0][2], "dd/mm/yyyy");
  assert.equal(appliedFormats[0][3], "dd/mm/yyyy");
  assert.equal(appliedFormats[0][4], "dd/mm/yyyy");
});

test("ExcelEditAdapter - colIndexToLetter và letterToColIndex chuyển đổi chính xác", () => {
  assert.equal(ExcelEditAdapter.colIndexToLetter(0), "A");
  assert.equal(ExcelEditAdapter.colIndexToLetter(1), "B");
  assert.equal(ExcelEditAdapter.colIndexToLetter(25), "Z");
  assert.equal(ExcelEditAdapter.colIndexToLetter(26), "AA");
  assert.equal(ExcelEditAdapter.colIndexToLetter(27), "AB");

  assert.equal(ExcelEditAdapter.letterToColIndex("A"), 0);
  assert.equal(ExcelEditAdapter.letterToColIndex("B"), 1);
  assert.equal(ExcelEditAdapter.letterToColIndex("Z"), 25);
  assert.equal(ExcelEditAdapter.letterToColIndex("AA"), 26);
  assert.equal(ExcelEditAdapter.letterToColIndex("AB"), 27);
});

test("ExcelEditAdapter - preflightFormulaBatch kiểm tra all-or-nothing (sheet khóa hoặc sai fingerprint)", async () => {
  const mockWorksheets = {
    items: [
      { name: "SheetProtected" },
      { name: "SheetNormal" }
    ],
    load: () => {},
    getItem: (name) => {
      if (name === "SheetProtected") {
        return {
          name: "SheetProtected",
          protection: { protected: true, load: () => {} },
          load: () => {},
          getRange: () => ({ load: () => {}, rowCount: 1, columnCount: 1, values: [["Val"]], address: "SheetProtected!A1" })
        };
      }
      if (name === "SheetNormal") {
        return {
          name: "SheetNormal",
          protection: { protected: false, load: () => {} },
          load: () => {},
          getRange: () => ({ load: () => {}, rowCount: 2, columnCount: 2, values: [["100", "200"], ["300", "400"]], address: "SheetNormal!A1:B2" })
        };
      }
      const err = new Error("ItemNotFound");
      err.code = "ItemNotFound";
      throw err;
    }
  };

  const mockContext = {
    workbook: { worksheets: mockWorksheets },
    sync: async () => {}
  };
  const mockRun = async (cb) => cb(mockContext);

  // 1. Thất bại nếu sheet không tồn tại
  await assert.rejects(async () => {
    await ExcelEditAdapter.preflightFormulaBatch([
      { type: "writeFormulaPlan", sheetName: "SheetKhongTonTai", targetAddress: "A1:A5", formulasR1C1: "=RC[-1]*2" }
    ], { run: mockRun });
  }, /không tìm thấy/i);

  // 2. Thất bại nếu sheet bị khóa (Protected)
  await assert.rejects(async () => {
    await ExcelEditAdapter.preflightFormulaBatch([
      { type: "writeFormulaPlan", sheetName: "SheetProtected", targetAddress: "A1", formulasR1C1: "=1+1" }
    ], { run: mockRun });
  }, /đang bị khóa bảo vệ/i);

  // 3. Thất bại nếu fingerprint bị lệch
  await assert.rejects(async () => {
    await ExcelEditAdapter.preflightFormulaBatch([
      { type: "writeFormulaPlan", sheetName: "SheetNormal", targetAddress: "A1:B2", formulasR1C1: "=RC[-1]*2", fingerprint: "SheetNormal|A1:B2|2|2|GIA_TRI_CU" }
    ], { run: mockRun });
  }, /dữ liệu trên vùng đích đã thay đổi/i);

  // 4. Thành công nếu mọi điều kiện đều thỏa mãn
  const validFp = ExcelEditAdapter.computeRangeFingerprint("SheetNormal!A1:B2", 2, 2, "100");
  const preflightRes = await ExcelEditAdapter.preflightFormulaBatch([
    { type: "writeFormulaPlan", sheetName: "SheetNormal", targetAddress: "A1:B2", formulasR1C1: "=RC[-1]*2", fingerprint: validFp }
  ], { run: mockRun });
  assert.equal(preflightRes.success, true);
});

test("ExcelEditAdapter - applyFormulaBatch ghi công thức, chèn cột và phát hiện lỗi tính toán", async () => {
  let calculateCalled = false;
  let insertedColumnCount = 0;

  const mockTargetRange = {
    address: "Data!C2:C5",
    rowCount: 4,
    columnCount: 1,
    values: [[10], [20], [30], [40]],
    formulas: [[""], [""], [""], [""]],
    formulasR1C1: [[""], [""], [""], [""]],
    numberFormat: [["@"], ["@"], ["@"], ["@"]],
    text: [["#DIV/0!"], ["100"], ["200"], ["300"]], // Mô phỏng ô đầu tiên sinh lỗi chia cho 0
    load: () => {}
  };

  const mockWorksheet = {
    name: "Data",
    protection: { protected: false, load: () => {} },
    load: () => {},
    getRange: (addr) => mockTargetRange,
    getUsedRange: () => ({
      address: "Data!A1:D5",
      rowCount: 5,
      columnCount: 4,
      rowIndex: 0,
      columnIndex: 0,
      values: [[1, 2, 3, 4]],
      load: () => {}
    }),
    getRangeByIndexes: () => mockTargetRange,
    getCell: () => ({
      getEntireColumn: () => ({
        insert: () => { insertedColumnCount++; }
      })
    })
  };

  const mockContext = {
    workbook: {
      worksheets: { getItem: () => mockWorksheet },
      application: {
        calculate: (mode) => {
          if (mode === "Full") calculateCalled = true;
        }
      }
    },
    sync: async () => {}
  };
  const mockRun = async (cb) => cb(mockContext);

  const actions = [
    {
      type: "insertExcelColumn",
      sheetName: "Data",
      insertIndex: 2,
      header: "Cột Phụ",
      formulasR1C1: "=RC[-1]*2"
    },
    {
      type: "writeFormulaPlan",
      sheetName: "Data",
      targetAddress: "C2:C5",
      formulasR1C1: "=RC[-2]/RC[-1]"
    }
  ];

  const result = await ExcelEditAdapter.applyFormulaBatch(actions, { run: mockRun });

  assert.equal(result.success, true);
  assert.equal(calculateCalled, true);
  assert.equal(insertedColumnCount, 1);
  assert.ok(result.snapshot);
  assert.equal(result.snapshot.items.length, 2);
  // Có cảnh báo lỗi #DIV/0!
  assert.ok(result.warnings.length > 0);
  assert.ok(result.warnings[0].includes("#DIV/0!"));
});

test("ExcelEditAdapter - restoreFormulaBatch hoàn tác toàn bộ gói thao tác", async () => {
  let deletedColumnCount = 0;
  let restoredValues = null;
  let calculateCalled = false;

  const mockTargetRange = {
    address: "Data!C2:C5",
    load: () => {},
    set formulasR1C1(val) { restoredValues = val; },
    numberFormat: null
  };

  const mockWorksheet = {
    name: "Data",
    getRange: () => mockTargetRange,
    getCell: () => ({
      getEntireColumn: () => ({
        delete: () => { deletedColumnCount++; }
      })
    })
  };

  const mockContext = {
    workbook: {
      worksheets: { getItem: () => mockWorksheet },
      application: {
        calculate: () => { calculateCalled = true; }
      }
    },
    sync: async () => {}
  };
  const mockRun = async (cb) => cb(mockContext);

  const batchSnapshot = {
    insertedColumns: [
      { sheetName: "Data", columnIndex: 2, header: "Cột Phụ" }
    ],
    targetSnapshots: [
      {
        sheetName: "Data",
        targetAddress: "C2:C5",
        oldValues: [[10], [20], [30], [40]],
        oldFormulas: [[""], [""], [""], [""]],
        oldFormulasR1C1: [["=RC[-1]+1"], ["=RC[-1]+1"], ["=RC[-1]+1"], ["=RC[-1]+1"]],
        oldNumberFormat: [["@"], ["@"], ["@"], ["@"]]
      }
    ]
  };

  const res = await ExcelEditAdapter.restoreFormulaBatch(batchSnapshot, { run: mockRun });
  assert.equal(res.success, true);
  assert.equal(deletedColumnCount, 1);
  assert.equal(calculateCalled, true);
  assert.deepEqual(restoredValues, batchSnapshot.targetSnapshots[0].oldFormulasR1C1);
});

test("ExcelEditAdapter - applyFormulaBatch và restoreFormulaBatch cho setDataValidation", async () => {
  let appliedRule = null;
  let appliedPrompt = null;
  let appliedErrorAlert = null;
  let clearedValidation = false;

  const mockDataValidation = {
    load: () => {},
    rule: null,
    prompt: null,
    errorAlert: null,
    clear: () => { clearedValidation = true; }
  };

  Object.defineProperty(mockDataValidation, "rule", {
    get: () => appliedRule,
    set: (val) => { appliedRule = val; }
  });
  Object.defineProperty(mockDataValidation, "prompt", {
    get: () => appliedPrompt,
    set: (val) => { appliedPrompt = val; }
  });
  Object.defineProperty(mockDataValidation, "errorAlert", {
    get: () => appliedErrorAlert,
    set: (val) => { appliedErrorAlert = val; }
  });

  const mockTargetRange = {
    address: "Sheet1!D9:D100",
    rowCount: 92,
    columnCount: 1,
    values: [["29A-12345"]],
    dataValidation: mockDataValidation,
    load: () => {}
  };

  const mockWorksheet = {
    name: "Sheet1",
    getRange: () => mockTargetRange
  };

  const mockContext = {
    workbook: {
      worksheets: { getItem: () => mockWorksheet },
      application: { calculate: () => {} }
    },
    sync: async () => {}
  };
  const mockRun = async (cb) => cb(mockContext);

  const dvAction = {
    type: "setDataValidation",
    sheetName: "Sheet1",
    targetAddress: "D9:D100",
    validationType: "list",
    source: "=Sheet1!$N$9:$N$100",
    prompt: { title: "Chọn biển số", message: "Vui lòng chọn từ danh sách" },
    errorAlert: { style: "Stop", title: "Lỗi", message: "Biển số không hợp lệ" }
  };

  // 1. Áp dụng setDataValidation
  const applyRes = await ExcelEditAdapter.applyFormulaBatch([dvAction], { run: mockRun });
  assert.equal(applyRes.success, true);
  assert.ok(applyRes.snapshot);
  assert.equal(applyRes.snapshot.items[0].type, "setDataValidation");
  assert.deepEqual(appliedRule, {
    list: {
      source: "=Sheet1!$N$9:$N$100",
      inCellDropDown: true
    }
  });
  assert.equal(appliedPrompt.title, "Chọn biển số");
  assert.equal(appliedErrorAlert.style, "Stop");

  // 2. Hoàn tác setDataValidation (trước đó ô chưa có quy tắc nào -> gọi clear())
  const restoreRes = await ExcelEditAdapter.restoreFormulaBatch(applyRes.snapshot, { run: mockRun });
  assert.equal(restoreRes.success, true);
  assert.equal(clearedValidation, true);
});

test("WordEditAdapter - applyStandardFormatWord chuẩn hóa font, Heading, khoảng trắng và căn bảng", async () => {
  const p1 = {
    style: "Heading 1",
    text: "CHƯƠNG 1",
    font: { name: "", size: 0, bold: false, italic: false },
    alignment: "",
    lineSpacing: 0,
    spaceAfter: 0
  };
  const p2 = {
    style: "Normal",
    text: "Nội dung  văn bản mẫu",
    font: { name: "", size: 0, bold: false, italic: false },
    alignment: "",
    lineSpacing: 0,
    spaceAfter: 0
  };

  let tableDistributed = false;
  const mockTable = {
    alignment: "",
    font: { name: "" },
    distributeColumns: () => { tableDistributed = true; }
  };

  let spaceReplaced = false;
  const mockSearchResult = {
    insertText: (replacement, location) => {
      if (replacement === " " && location === "Replace") spaceReplaced = true;
    }
  };

  const mockContext = {
    document: {
      body: {
        font: { name: "" },
        paragraphs: {
          items: [p1, p2],
          load: () => {}
        },
        tables: {
          items: [mockTable],
          load: () => {}
        },
        search: (query) => ({
          items: [mockSearchResult],
          load: () => {}
        })
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const res = await WordEditAdapter.applyStandardFormatWord({
    fontName: "Times New Roman",
    cleanSpaces: true,
    autofit: true
  }, { run: mockRun });

  assert.equal(res.success, true);
  assert.equal(res.host, "Word");
  assert.equal(res.paragraphsFormatted, 2);
  assert.equal(res.tablesStandardized, 1);
  assert.equal(res.cleanedSpaces, 1);

  // Kiểm tra font body và bảng
  assert.equal(mockContext.document.body.font.name, "Times New Roman");
  assert.equal(mockTable.font.name, "Times New Roman");

  // Kiểm tra font và cỡ chữ
  assert.equal(p1.font.name, "Times New Roman");
  assert.equal(p1.font.size, 14);
  assert.equal(p1.font.bold, true);

  assert.equal(p2.font.name, "Times New Roman");
  assert.equal(p2.font.size, 13);
  assert.equal(p2.paragraphFormat.alignment, "Justified");
  assert.equal(p2.paragraphFormat.lineSpacing, 18);
  assert.equal(p2.paragraphFormat.spaceAfter, 6);

  // Kiểm tra căn bảng
  assert.equal(mockTable.alignment, "Center");
  assert.equal(tableDistributed, true);
  assert.equal(spaceReplaced, true);
});

test("WordEditAdapter - applyStandardFormatWord không ném lỗi Assignment to read-only properties khi Paragraph có getter font/paragraphFormat", async () => {
  const innerFont = { name: "Calibri", size: 11, bold: false, italic: false };
  const innerFmt = { alignment: "", lineSpacing: 0, spaceAfter: 0, spaceBefore: 0 };
  const readOnlyPara = {
    style: "Normal",
    text: "Văn bản thử nghiệm",
    isListItem: false
  };
  // Định nghĩa getter chỉ đọc giống hệt Office.js Word.Paragraph
  Object.defineProperty(readOnlyPara, "font", {
    get: () => innerFont,
    enumerable: true,
    configurable: true
  });
  Object.defineProperty(readOnlyPara, "paragraphFormat", {
    get: () => innerFmt,
    enumerable: true,
    configurable: true
  });

  const mockContext = {
    document: {
      body: {
        paragraphs: {
          items: [readOnlyPara],
          load: () => {}
        },
        tables: {
          items: [],
          load: () => {}
        }
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const res = await WordEditAdapter.applyStandardFormatWord({
    fontName: "Times New Roman"
  }, { run: mockRun });

  assert.equal(res.success, true);
  assert.equal(innerFont.name, "Times New Roman");
  assert.equal(innerFont.size, 13);
  assert.equal(innerFmt.alignment, "Justified");
});

test("ExcelEditAdapter - applyStandardFormatExcel chuẩn hóa font, dòng tiêu đề, làm sạch ô và autofit", async () => {
  let autofitColsCalled = false;
  let autofitRowsCalled = false;

  const mockUsedRange = {
    rowCount: 2,
    columnCount: 2,
    values: [
      ["Họ và tên", "Tổng tiền"],
      ["Nguyễn  Văn   A  ", 1000]
    ],
    formulas: [
      ["Họ và tên", "Tổng tiền"],
      ["Nguyễn  Văn   A  ", "=SUM(A1:A5)"]
    ],
    format: {
      font: { name: "", size: 0 },
      borders: {
        getItem: () => ({ color: null, style: null })
      },
      autofitColumns: () => { autofitColsCalled = true; },
      autofitRows: () => { autofitRowsCalled = true; }
    },
    getRow: (idx) => ({
      format: {
        font: { bold: false, size: 0 },
        fill: { color: "" },
        horizontalAlignment: ""
      }
    }),
    load: () => {}
  };

  const mockContext = {
    workbook: {
      worksheets: {
        getActiveWorksheet: () => ({
          getUsedRange: () => mockUsedRange
        })
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const res = await ExcelEditAdapter.applyStandardFormatExcel({
    fontName: "Aptos",
    cleanSpaces: true,
    autofit: true
  }, { run: mockRun });

  assert.equal(res.success, true);
  assert.equal(res.host, "Excel");
  assert.equal(res.rowsFormatted, 2);
  assert.equal(res.colsFormatted, 2);
  assert.equal(res.cleanedCells, 1);
  assert.equal(autofitColsCalled, true);
  assert.equal(autofitRowsCalled, true);

  // Ô văn bản đã được làm sạch khoảng trắng thừa
  assert.equal(mockUsedRange.values[1][0], "Nguyễn Văn A");
  // Ô công thức được giữ nguyên không ghi đè
  assert.equal(mockUsedRange.values[1][1], 1000);
});

test("WordEditAdapter - textToWordHtml định dạng giáo án chuẩn bảng đen kẻ nét liền và căn giữa tiêu đề", () => {
  const lessonPlanMarkdown = `
TUẦN 22
Thứ hai ngày 10 tháng 2 năm 2025
TIẾNG VIỆT
BÀI 1: HẠT THÓC (TIẾT 1 + 2)

I. YÊU CẦU CẦN ĐẠT
1. Năng lực đặc thù: Đọc đúng, rõ ràng bài thơ.

III. CÁC HOẠT ĐỘNG DẠY HỌC CHỦ YẾU
| Hoạt động của giáo viên | Hoạt động của học sinh |
| --- | --- |
| 1. Khởi động<br>- Cho HS hát bài Hạt gạo làng ta.<br>- Giới thiệu bài mới. | - HS hát tập thể.<br>- Lắng nghe và ghi vở. |
| 2. Khám phá<br>- GV đọc mẫu toàn bài. | - HS theo dõi SGK. |
`;

  const html = WordEditAdapter.textToWordHtml(lessonPlanMarkdown);

  assert.ok(html.includes("border:1px solid #000000;"));
  assert.ok(html.includes("border-collapse:collapse;"));
  assert.ok(html.includes("background-color:#f2f2f2;"));
  assert.ok(html.includes("width:55%;"));
  assert.ok(html.includes("width:45%;"));
  assert.ok(html.includes("<br />- Cho HS hát"));
  assert.ok(!html.includes("&lt;br&gt;"));
  assert.ok(html.includes("text-align:center;"));
  assert.ok(html.includes("TUẦN 22"));
  assert.ok(html.includes("BÀI 1: HẠT THÓC"));
});

test("WordEditAdapter - auditWordLayout phát hiện lỗi toạc chữ STRETCHED_JUSTIFIED_FIELD, UNRESOLVED_LINE_BREAK và FONT_MISMATCH", async () => {
  const p1 = {
    text: "Kết quả khám sức khỏe của tôi như sau: ........................................................",
    alignment: "Justified",
    font: { name: "Times New Roman" }
  };
  const p2 = {
    text: "Nội dung phản ánh:\\nTôi không đồng ý với kết quả giám định y khoa.",
    alignment: "Left",
    font: { name: "Times New Roman" }
  };
  const p3 = {
    text: "quân sự tại: ....................",
    alignment: "Left",
    font: { name: "Calibri" }
  };
  const mockTable = {
    font: { name: "Aptos" },
    rows: { items: [] }
  };

  const mockContext = {
    document: {
      body: {
        paragraphs: {
          items: [p1, p2, p3],
          load: () => {}
        },
        tables: {
          items: [mockTable],
          load: () => {}
        }
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const audit = await WordEditAdapter.auditWordLayout({ fontName: "Times New Roman" }, { run: mockRun });

  assert.equal(audit.isClean, false);
  assert.equal(audit.stats.paragraphCount, 3);
  assert.equal(audit.stats.tableCount, 1);
  assert.equal(audit.stats.stretchedJustifiedCount, 1);
  assert.equal(audit.stats.unresolvedBreakCount, 1);
  assert.equal(audit.stats.fontMismatchCount, 2);

  const issueTypes = audit.issues.map(i => i.type);
  assert.ok(issueTypes.includes("STRETCHED_JUSTIFIED_FIELD"));
  assert.ok(issueTypes.includes("UNRESOLVED_LINE_BREAK"));
  assert.ok(issueTypes.includes("FONT_MISMATCH"));
});

test("WordEditAdapter - lintAndFixWordDocument tự động sửa triệt để toạc chữ, xóa \\n và đồng bộ font Times New Roman", async () => {
  const p1 = {
    text: "Kết quả khám sức khỏe của tôi như sau: ........................................................",
    alignment: "Justified",
    paragraphFormat: { alignment: "Justified", firstLineIndent: 10 },
    font: { name: "Times New Roman" }
  };
  const p2 = {
    text: "Nội dung phản ánh:\\nTôi không đồng ý với kết quả giám định y khoa.",
    alignment: "Left",
    paragraphFormat: { alignment: "Left" },
    font: { name: "Times New Roman" }
  };
  const p3 = {
    text: "quân sự tại: ....................",
    alignment: "Left",
    paragraphFormat: { alignment: "Left" },
    font: { name: "Calibri" }
  };
  const mockTable = {
    font: { name: "Aptos" },
    rows: { items: [] }
  };

  const mockContext = {
    document: {
      body: {
        paragraphs: {
          items: [p1, p2, p3],
          load: () => {}
        },
        tables: {
          items: [mockTable],
          load: () => {}
        }
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const fixRes = await WordEditAdapter.lintAndFixWordDocument({ fontName: "Times New Roman" }, { run: mockRun });

  assert.equal(fixRes.success, true);
  assert.ok(fixRes.fixedIssues.length >= 3);

  // Kiểm tra paragraph 1 đã được chuyển về Left và indent 0
  assert.equal(p1.paragraphFormat.alignment, "Left");
  assert.equal(p1.paragraphFormat.firstLineIndent, 0);

  // Kiểm tra paragraph 2 đã xóa ký tự literal \n
  assert.equal(p2.text.includes("\\n"), false);

  // Kiểm tra paragraph 3 và table đã được đồng bộ font Times New Roman
  assert.equal(p3.font.name, "Times New Roman");
  assert.equal(mockTable.font.name, "Times New Roman");

  // Kiểm tra kết quả audit sau khi sửa phải hoàn toàn sạch (clean)
  assert.equal(fixRes.audit.isClean, true);
  assert.equal(fixRes.audit.issues.length, 0);
});

test("WordEditAdapter - textToWordHtml và sanitizeWordHtml bảo vệ dòng chấm dài không bao giờ rơi vào text-align:justify", () => {
  const rawText = "Kết quả khám sức khỏe của tôi như sau: ........................................................................\nquân sự tại: ....................";
  const html = WordEditAdapter.textToWordHtml(rawText);

  // Dù độ dài chuỗi > 60 ký tự, tuyệt đối không được gán text-align:justify
  assert.ok(html.includes("text-align:left;"));
  assert.ok(html.includes("text-indent:0;"));
  assert.equal(html.includes("text-align:justify"), false);

  // Kiểm tra sanitizeWordHtml đối với HTML chứa sẵn text-align:justify
  const rawHtml = '<p style="text-align:justify; font-size:13pt;">quân sự tại: ........................................................</p>';
  const sanitized = WordEditAdapter.sanitizeWordHtml(rawHtml);
  assert.ok(sanitized.includes("text-align:left"));
  assert.ok(sanitized.includes("text-indent:0"));
  assert.equal(sanitized.includes("text-align:justify"), false);
});

test("WordEditAdapter - applyRebuildFormattedDocument gọi body.insertFileFromBase64 với Replace để giữ Undo stack", async () => {
  let receivedBase64 = null;
  let receivedLoc = null;

  const mockContext = {
    document: {
      body: {
        insertFileFromBase64: (b64, loc) => {
          receivedBase64 = b64;
          receivedLoc = loc;
        }
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const sampleBase64 = "UEsDBAoAAAAAANQzcl0AAAAAAAAAAAAAAAAFAAAAd29yZC9QSw";
  const res = await WordEditAdapter.applyRebuildFormattedDocument(sampleBase64, { run: mockRun });

  assert.equal(res.success, true);
  assert.equal(res.action, "rebuild_formatted_document");
  assert.equal(receivedBase64, sampleBase64);
  assert.equal(receivedLoc, "Replace");

  // Từ chối base64 rỗng
  await assert.rejects(
    async () => WordEditAdapter.applyRebuildFormattedDocument("", { run: mockRun }),
    /không hợp lệ hoặc bị trống/
  );
});

test("WordEditAdapter - applyFormatSelection ép firstLineIndent = 0 khi căn giữa hoặc căn phải", async () => {
  const mockPara = { paragraphFormat: { alignment: "Justified", firstLineIndent: 36 } };
  const mockSelection = {
    font: {},
    paragraphFormat: { alignment: "Justified", firstLineIndent: 36 },
    paragraphs: {
      items: [mockPara],
      load: () => {}
    }
  };
  const mockContext = {
    document: {
      getSelection: () => mockSelection
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);
  const resCenter = await WordEditAdapter.applyFormatSelection({ align: "center" }, { run: mockRun });
  assert.equal(resCenter.success, true);
  assert.equal(mockSelection.paragraphFormat.alignment, "Centered");
  assert.equal(mockSelection.paragraphFormat.firstLineIndent, 0);
  assert.equal(mockPara.paragraphFormat.alignment, "Centered");
  assert.equal(mockPara.paragraphFormat.firstLineIndent, 0);

  mockSelection.paragraphFormat.firstLineIndent = 36;
  mockPara.paragraphFormat.firstLineIndent = 36;
  const resRight = await WordEditAdapter.applyFormatSelection({ align: "right" }, { run: mockRun });
  assert.equal(resRight.success, true);
  assert.equal(mockSelection.paragraphFormat.alignment, "Right");
  assert.equal(mockSelection.paragraphFormat.firstLineIndent, 0);
  assert.equal(mockPara.paragraphFormat.firstLineIndent, 0);
});


