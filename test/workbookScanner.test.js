"use strict";

const test = require("node:test");
const assert = require("node:assert/strict");

const WorkbookScanner = require("../src/workbookScanner");

test("WorkbookScanner - inferColumnType nhận diện đúng các kiểu dữ liệu", () => {
  assert.equal(WorkbookScanner.inferColumnType([null, undefined, ""]), "empty");
  assert.equal(WorkbookScanner.inferColumnType([100, 250.5, "123"]), "number");
  assert.equal(WorkbookScanner.inferColumnType([true, false, "TRUE"]), "boolean");
  assert.equal(WorkbookScanner.inferColumnType(["2026-03-05", "15/08/2025"]), "date");
  assert.equal(WorkbookScanner.inferColumnType(["=SUM(A1:A10)", "=RC[-1]*2"]), "formula");
  assert.equal(WorkbookScanner.inferColumnType(["Nguyễn Văn A", "Hà Nội", 45]), "text");
});

test("WorkbookScanner - isFormulaError phát hiện chính xác các mã lỗi Excel", () => {
  assert.equal(WorkbookScanner.isFormulaError("#REF!"), true);
  assert.equal(WorkbookScanner.isFormulaError("#NAME?"), true);
  assert.equal(WorkbookScanner.isFormulaError("#VALUE!"), true);
  assert.equal(WorkbookScanner.isFormulaError("#DIV/0!"), true);
  assert.equal(WorkbookScanner.isFormulaError("#N/A"), true);
  assert.equal(WorkbookScanner.isFormulaError(12345), false);
  assert.equal(WorkbookScanner.isFormulaError("Hợp đồng kinh tế"), false);
});

test("WorkbookScanner - extractCrossSheetRefs bóc tách đúng tham chiếu có và không có dấu ngoặc đơn", () => {
  const formulas = [
    "=SUM('Doanh Thu'!A1:A10)",
    "=ChiPhi!B5 * 2",
    "='Báo Cáo 2026'!C10 + 'Doanh Thu'!B2"
  ];
  const refs = WorkbookScanner.extractCrossSheetRefs(formulas);
  assert.deepEqual(refs.sort(), ["Báo Cáo 2026", "ChiPhi", "Doanh Thu"].sort());
});

test("WorkbookScanner - scanWorkbook quét đa sheet, trích xuất cấu trúc và theo dõi tiến độ", async () => {
  const progressCalls = [];

  const mockSheets = [
    {
      name: "DoanhThu",
      position: 0,
      visibility: "Visible",
      protection: { protected: false, load: () => {} },
      load: () => {},
      getUsedRange: () => ({
        address: "DoanhThu!A1:C5",
        rowCount: 5,
        columnCount: 3,
        rowIndex: 0,
        columnIndex: 0,
        values: [
          ["Mã SP", "Số Lượng", "Đơn Giá"],
          ["SP01", 10, 1000],
          ["SP02", 5, 2000],
          ["SP03", 2, 5000],
          ["SP04", 20, 500]
        ],
        formulas: [
          ["Mã SP", "Số Lượng", "Đơn Giá"],
          ["SP01", 10, 1000],
          ["SP02", 5, 2000],
          ["SP03", 2, 5000],
          ["SP04", 20, 500]
        ],
        formulasR1C1: [
          ["Mã SP", "Số Lượng", "Đơn Giá"],
          ["SP01", 10, 1000],
          ["SP02", 5, 2000],
          ["SP03", 2, 5000],
          ["SP04", 20, 500]
        ],
        load: () => {}
      })
    },
    {
      name: "TongHop",
      position: 1,
      visibility: "Visible",
      protection: { protected: false, load: () => {} },
      load: () => {},
      getUsedRange: () => ({
        address: "TongHop!A1:B3",
        rowCount: 3,
        columnCount: 2,
        rowIndex: 0,
        columnIndex: 0,
        values: [
          ["Chỉ tiêu", "Tổng"],
          ["Doanh thu", 50000],
          ["Lỗi tính", "#DIV/0!"]
        ],
        formulas: [
          ["Chỉ tiêu", "Tổng"],
          ["Doanh thu", "=SUM(DoanhThu!C2:C5)"],
          ["Lỗi tính", "=1/0"]
        ],
        formulasR1C1: [
          ["Chỉ tiêu", "Tổng"],
          ["Doanh thu", "=SUM(DoanhThu!R2C3:R5C3)"],
          ["Lỗi tính", "=1/0"]
        ],
        load: () => {}
      })
    }
  ];

  const mockContext = {
    workbook: {
      worksheets: {
        items: mockSheets,
        load: () => {}
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);

  const result = await WorkbookScanner.scanWorkbook({
    run: mockRun,
    onProgress: (p) => progressCalls.push(p)
  });

  assert.equal(result.sheets.length, 2);
  assert.equal(progressCalls.length, 2);
  assert.equal(progressCalls[0].currentSheet, "DoanhThu");
  assert.equal(progressCalls[1].currentSheet, "TongHop");

  // Kiểm tra sheet DoanhThu
  const s1 = result.sheets[0];
  assert.equal(s1.name, "DoanhThu");
  assert.equal(s1.rowCount, 5);
  assert.equal(s1.columnCount, 3);
  assert.deepEqual(s1.headers, ["Mã SP", "Số Lượng", "Đơn Giá"]);
  assert.equal(s1.hasFormulas, false);
  assert.equal(s1.errors.length, 0);

  // Kiểm tra sheet TongHop
  const s2 = result.sheets[1];
  assert.equal(s2.name, "TongHop");
  assert.equal(s2.hasFormulas, true);
  assert.equal(s2.formulaCount, 2);
  assert.equal(s2.errors.length, 1);
  assert.equal(s2.errors[0].error, "#DIV/0!");
  assert.deepEqual(s2.crossSheetRefs, ["DoanhThu"]);

  // Kiểm tra thống kê tổng hợp
  assert.equal(result.summary.totalSheets, 2);
  assert.equal(result.summary.totalFormulas, 2);
  assert.equal(result.summary.totalErrors, 1);
});

test("WorkbookScanner - scanWorkbook xử lý an toàn sheet trống và sheet bị protect", async () => {
  const mockSheets = [
    {
      name: "SheetRong",
      position: 0,
      visibility: "Visible",
      protection: { protected: false, load: () => {} },
      load: () => {},
      getUsedRange: () => {
        const err = new Error("ItemNotFound");
        err.code = "ItemNotFound";
        throw err;
      }
    },
    {
      name: "SheetKhoa",
      position: 1,
      visibility: "Visible",
      protection: { protected: true, load: () => {} },
      load: () => {},
      getUsedRange: () => ({
        address: "SheetKhoa!A1:A2",
        rowCount: 2,
        columnCount: 1,
        rowIndex: 0,
        columnIndex: 0,
        values: [["Dữ liệu khóa"], ["123"]],
        formulas: [["Dữ liệu khóa"], ["123"]],
        formulasR1C1: [["Dữ liệu khóa"], ["123"]],
        load: () => {}
      })
    }
  ];

  const mockContext = {
    workbook: {
      worksheets: {
        items: mockSheets,
        load: () => {}
      }
    },
    sync: async () => {}
  };

  const mockRun = async (cb) => cb(mockContext);

  const result = await WorkbookScanner.scanWorkbook({ run: mockRun });

  assert.equal(result.sheets.length, 2);
  assert.equal(result.sheets[0].isEmpty, true);
  assert.equal(result.sheets[0].headers.length, 0);

  assert.equal(result.sheets[1].isProtected, true);
  assert.equal(result.sheets[1].isEmpty, false);
});

test("WorkbookScanner - scanWorkbook dừng ngay khi nhận được tín hiệu isCancelled", async () => {
  let cancelFlag = false;

  const mockSheets = [
    {
      name: "Sheet1",
      position: 0,
      visibility: "Visible",
      protection: { protected: false, load: () => {} },
      load: () => {},
      getUsedRange: () => ({
        address: "Sheet1!A1", rowCount: 1, columnCount: 1, values: [["A"]], formulas: [["A"]], formulasR1C1: [["A"]], load: () => {}
      })
    },
    {
      name: "Sheet2",
      position: 1,
      visibility: "Visible",
      protection: { protected: false, load: () => {} },
      load: () => {},
      getUsedRange: () => ({
        address: "Sheet2!A1", rowCount: 1, columnCount: 1, values: [["B"]], formulas: [["B"]], formulasR1C1: [["B"]], load: () => {}
      })
    }
  ];

  const mockContext = {
    workbook: { worksheets: { items: mockSheets, load: () => {} } },
    sync: async () => {}
  };
  const mockRun = async (cb) => cb(mockContext);

  await assert.rejects(async () => {
    await WorkbookScanner.scanWorkbook({
      run: mockRun,
      onProgress: (p) => {
        if (p.index === 1) cancelFlag = true;
      },
      isCancelled: () => cancelFlag
    });
  }, /Thao tác quét Workbook đã bị hủy bởi người dùng/);
});

test("WorkbookScanner - generateWorkbookDigest tạo Markdown tổng quan cô đọng cho AI", () => {
  const scanResult = {
    sheets: [
      {
        name: "Bán Hàng",
        address: "Bán Hàng!A1:D100",
        rowCount: 100,
        columnCount: 4,
        isProtected: false,
        isEmpty: false,
        headers: ["Mã", "Số lượng", "Đơn giá", "Thành tiền"],
        columns: [
          { index: 0, letter: "A", header: "Mã", type: "text", sample: ["A01", "A02"] },
          { index: 1, letter: "B", header: "Số lượng", type: "number", sample: [10, 20] },
          { index: 2, letter: "C", header: "Đơn giá", type: "number", sample: [1000, 2000] },
          { index: 3, letter: "D", header: "Thành tiền", type: "formula", sample: [10000, 40000] }
        ],
        hasFormulas: true,
        formulaCount: 99,
        sampleFormulasR1C1: ["=RC[-2]*RC[-1]"],
        errors: [{ cell: "D10", error: "#VALUE!" }],
        crossSheetRefs: ["Kho"]
      }
    ],
    summary: {
      totalSheets: 1,
      totalFormulas: 99,
      totalErrors: 1,
      totalCrossSheetRefs: 1
    }
  };

  const digest = WorkbookScanner.generateWorkbookDigest(scanResult);

  assert.ok(digest.includes("## Sheet: 'Bán Hàng'"));
  assert.ok(digest.includes("UsedRange: Bán Hàng!A1:D100"));
  assert.ok(digest.includes("Mã: text"));
  assert.ok(digest.includes("Thành tiền: formula"));
  assert.ok(digest.includes("=RC[-2]*RC[-1]"));
  assert.ok(digest.includes("D10: #VALUE!"));
  assert.ok(digest.includes("Tham chiếu đến: 'Kho'"));
});
