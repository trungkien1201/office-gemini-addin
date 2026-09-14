"use strict";

var assert = require("assert");
var DataTools = require("../src/dataTools");
var ExcelAdapter = require("../src/excelAdapter");
var WordAdapter = require("../src/wordAdapter");

function testCleaning() {
  var plan = DataTools.cleanTable([
    ["Họ và tên", "SĐT", "Ngày sinh", "Phòng ban"],
    ["  nguyen   van   an ", "+84 912 345 678", "1/9/2026", "Kế toán"],
    ["Nguyen Van An", "0912345678", "01-09-2026", "Kế toán"],
    ["Trần Thị B", "090 000 0000", "2026/09/02", "Kho"],
    ["Lê Văn C", "0900000001", "2026/09/03", ""],
    ["Phạm D", "0900000002", "2026/09/04", "Kho"]
  ], null, {
    splitNames: true,
    normalizePhones: true,
    normalizeDates: true,
    removeDuplicates: true,
    fillMissing: true
  });

  assert.strictEqual(plan.summary.duplicateRows, 1, "removeDuplicates maps to dedupe");
  assert.strictEqual(plan.values[1][0], "Nguyen Van An");
  assert.strictEqual(plan.values[1][1], "0912345678");
  assert.strictEqual(plan.values[1][2], "2026-09-01");
  assert.strictEqual(plan.values[1][4], "Nguyen Van");
  assert.strictEqual(plan.values[1][5], "An");
  assert.strictEqual(plan.summary.filledCells, 1, "only matching neighbours fill a blank");
  assert.strictEqual(plan.values[3][3], "Kho");

  var formulaPlan = DataTools.cleanTable([
    ["Họ và tên", "Kết quả"],
    ["  nguyen van a ", "giá trị tính từ công thức"]
  ], [
    ["", ""],
    ["", "=A2"]
  ], { splitNames: false, dedupe: false });
  assert.strictEqual(formulaPlan.values[1][1], "giá trị tính từ công thức", "formula output is not rewritten");
  assert.strictEqual(formulaPlan.skippedFormulaCells.length, 1);
}

function testOcr() {
  var ocr = DataTools.parseOcrPayload("```json\n{\"kind\":\"invoice\",\"headers\":[\"Mã\",\"Ghi chú\"],\"rows\":[[\"A-01\",\"=SUM(A1:A2)\"]],\"confidence\":0.93}\n```");
  assert.deepStrictEqual(ocr.headers, ["Mã", "Ghi chú"]);
  assert.strictEqual(ocr.rows[0][1], "'=SUM(A1:A2)", "OCR formulas become literal text");
  assert.strictEqual(ocr.confidence, 0.93);
  assert.throws(function () {
    DataTools.parseOcrPayload({ headers: ["A"], rows: [["one", "two"]] });
  }, /khớp số cột/);
}

function testNormalizeOcr() {
  var fromObj = DataTools.normalizeOcrPayload([
    { "Họ tên": "Phường văn Hải", "Mã số": "0102002 - 1" },
    { "Họ tên": "Bùi đình phúc", "Mã số": "04005824 - 1" }
  ]);
  assert.deepStrictEqual(fromObj.headers, ["Họ tên", "Mã số"]);
  assert.strictEqual(fromObj.rows.length, 2);
  assert.strictEqual(fromObj.rows[0][0], "Phường văn Hải");
  assert.strictEqual(fromObj.rows[0][1], "0102002 - 1");

  var mismatched = DataTools.normalizeOcrPayload({
    headers: ["Mục", "Nội dung"],
    rows: [
      ["A", "B"],
      ["C"]
    ]
  });
  assert.deepStrictEqual(mismatched.headers, ["Mục", "Nội dung"]);
  assert.strictEqual(mismatched.rows[1].length, 2);
  assert.strictEqual(mismatched.rows[1][1], "");

  var extra = DataTools.normalizeOcrPayload({
    headers: ["A"],
    rows: [["1", "2"]]
  });
  assert.strictEqual(extra.headers.length, 2);
  assert.strictEqual(extra.rows[0].length, 2);
}

function testMergeOcr() {
  var p1 = {
    sourceFile: "f1.pdf",
    headers: ["Tên", "Giá"],
    rows: [["A", "100"]]
  };
  var p2 = {
    sourceFile: "f2.jpg",
    headers: ["Tên", "Giá", "Ghi chú"],
    rows: [["B", "200", "KM"]]
  };
  var merged = DataTools.mergeOcrPayloads([p1, p2]);
  assert.deepStrictEqual(merged.headers, ["Tệp nguồn", "Tên", "Giá", "Ghi chú"]);
  assert.strictEqual(merged.rows.length, 2);
  assert.deepStrictEqual(merged.rows[0], ["f1.pdf", "A", "100", ""]);
  assert.deepStrictEqual(merged.rows[1], ["f2.jpg", "B", "200", "KM"]);
}

function testAnalysis() {
  var analysis = DataTools.analyzeTable([
    ["Ngày", "Doanh thu"],
    ["2026-01-01", 10], ["2026-01-02", 11], ["2026-01-03", 10], ["2026-01-04", 12],
    ["2026-01-05", 10], ["2026-01-06", 11], ["2026-01-07", 10], ["2026-01-08", 500]
  ]);
  assert.strictEqual(analysis.chart.type, "line");
  assert.ok(analysis.anomalies.some(function (item) { return item.value === 500; }), "MAD flags an extreme point");

  var phoneSafe = DataTools.analyzeTable([
    ["Ngày", "SĐT", "Doanh thu"],
    ["2026-01-01", "0912345678", 10],
    ["2026-01-02", "0987654321", 20],
    ["2026-01-03", "0900000000", 30]
  ]);
  assert.deepStrictEqual(phoneSafe.chart.seriesColumns, [2], "phone-like columns are excluded from chart series");
  assert.strictEqual(phoneSafe.chart.categoryColumn, 0, "date column remains the chart category");
}

function fakeSelectionRun(values, formulas) {
  return function (callback) {
    var range = {
      values: values,
      formulas: formulas,
      numberFormat: values.map(function (row) { return row.map(function () { return "General"; }); }),
      address: "A1:B2",
      rowIndex: 0,
      columnIndex: 0,
      rowCount: values.length,
      columnCount: values[0].length,
      worksheet: { name: "Sheet1", load: function () {} },
      load: function () {}
    };
    return Promise.resolve(callback({ workbook: { getSelectedRange: function () { return range; } }, sync: function () { return Promise.resolve(); } }));
  };
}

function testExcelPreviewAndConfirmation() {
  return ExcelAdapter.previewClean({ splitNames: false, removeDuplicates: false }, {
    run: fakeSelectionRun([["Tên", "SĐT"], ["  An ", "0912 345 678"]], [["", ""], ["", ""]])
  }).then(function (preview) {
    assert.strictEqual(preview.address, "A1:B2");
    assert.strictEqual(preview.rowsWritten, 2);
    assert.strictEqual(preview.report.changedCells, 2);
    assert.throws(function () { ExcelAdapter.applyClean(preview, {}); }, /xác nhận/);
    assert.throws(function () { ExcelAdapter.applyOcr({}, {}); }, /xác nhận/);
    assert.throws(function () { ExcelAdapter.applyAnalysis({}, {}); }, /xác nhận/);
  });
}

function makeOcrRuntime(outputValues, outputFormulas) {
  var output = {
    values: outputValues,
    formulas: outputFormulas,
    address: "C3:D4",
    load: function () {},
    getRow: function () { return { format: { font: {}, fill: {} } }; },
    format: { autofitColumns: function () {} }
  };
  var selection = {
    values: [[""]],
    formulas: [[""]],
    numberFormat: [["General"]],
    address: "C3",
    rowIndex: 2,
    columnIndex: 2,
    rowCount: 1,
    columnCount: 1,
    worksheet: { name: "Sheet1", load: function () {} },
    load: function () {}
  };
  return {
    output: output,
    run: function (callback) {
      return Promise.resolve(callback({
        workbook: {
          getSelectedRange: function () { return selection; },
          worksheets: { getItem: function () { return { getCell: function () { return { getResizedRange: function () { return output; } }; } }; } }
        },
        sync: function () { return Promise.resolve(); }
      }));
    }
  };
}

function testOcrOverwriteProtection() {
  var payload = { headers: ["Mã", "Giá trị"], rows: [["A-1", 42]] };
  var occupied = makeOcrRuntime([["cũ", ""], ["", ""]], [["", ""], ["", ""]]);
  return ExcelAdapter.previewOcr(payload, { run: occupied.run }).then(function (preview) {
    assert.strictEqual(preview.requiresOverwrite, true, "preview reports occupied OCR destination");
    assert.ok(preview.destinationFingerprint, "preview snapshots the destination");
    return assert.rejects(ExcelAdapter.applyOcr(preview, { confirmed: true, run: occupied.run }), /xác nhận ghi đè/);
  }).then(function () {
    var formulaTarget = makeOcrRuntime([["cũ", ""], ["", ""]], [["=A1", ""], ["", ""]]);
    return ExcelAdapter.previewOcr(payload, { run: formulaTarget.run }).then(function (preview) {
      assert.strictEqual(preview.hasFormula, true);
      return assert.rejects(ExcelAdapter.applyOcr(preview, { confirmed: true, allowOverwrite: true, run: formulaTarget.run }), /có công thức/);
    });
  }).then(function () {
    var confirmed = makeOcrRuntime([["cũ", ""], ["", ""]], [["", ""], ["", ""]]);
    return ExcelAdapter.previewOcr(payload, { run: confirmed.run }).then(function (preview) {
      return ExcelAdapter.applyOcr(preview, { confirmed: true, allowOverwrite: true, run: confirmed.run }).then(function () {
        assert.strictEqual(confirmed.output.values[0][0], "Mã", "confirmed overwrite writes only after preview fingerprint matches");
      });
    });
  });
}

function paragraph() {
  return { font: {}, alignment: "", spaceAfter: 0, spaceBefore: 0, firstLineIndent: 0, lineSpacing: 0 };
}

function textContainer(text, records) {
  return {
    text: text || "",
    font: {},
    load: function () {},
    insertParagraph: function (value) {
      records.push(value);
      return paragraph();
    }
  };
}

function fakeWordRun(records, state) {
  return function (callback) {
    var cells = [0, 1].map(function () {
      return { body: { paragraphs: { getFirst: paragraph } } };
    });
    var table = {
      load: function () {},
      rows: { items: [0, 1, 2, 3].map(function () { return { cells: { items: cells } }; }) },
      getCell: function (_, columnIndex) { return cells[columnIndex]; },
      getBorder: function () { return {}; }
    };
    var body = textContainer("", records.body);
    body.insertTable = function (_, __, ___, values) {
      if (values[0] && values[0][1] === "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM") records.masthead = values;
      else records.signature = values;
      return table;
    };
    var header = { body: textContainer(state.header, records.header) };
    var footer = { body: textContainer(state.footer, records.footer) };
    var section = {
      pageSetup: {},
      getHeader: function () { return header; },
      getFooter: function () { return footer; }
    };
    return Promise.resolve(callback({
      document: { body: body, sections: { getFirst: function () { return section; } } },
      sync: function () { records.syncCalls = (records.syncCalls || 0) + 1; return Promise.resolve(); }
    })).then(function (result) {
      records.margins = section.pageSetup;
      return result;
    });
  };
}

function testWordDraft() {
  var records = { body: [], header: [], footer: [] };
  return WordAdapter.createAdministrativeDocument({
    type: "to-trinh",
    title: "Tờ trình mua sắm",
    content: ["Kính trình cấp có thẩm quyền xem xét."]
  }, { confirmed: true, run: fakeWordRun(records, { header: "", footer: "" }) }).then(function (result) {
    assert.strictEqual(result.applied, true);
    assert.strictEqual(records.masthead[0][1], "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM");
    assert.strictEqual(records.header.length, 1, "empty header receives a document label");
    assert.strictEqual(records.footer.length, 1, "empty footer receives the safety note");
    assert.strictEqual(records.signature.length, 4, "signature placeholders are created");
    assert.ok(records.margins.leftMargin > records.margins.rightMargin, "Vietnamese administrative margins are applied");
    assert.strictEqual(records.syncCalls, 2, "Word creation uses only two Office sync round-trips");
  });
}

Promise.resolve()
  .then(testCleaning)
  .then(testOcr)
  .then(testNormalizeOcr)
  .then(testMergeOcr)
  .then(testAnalysis)
  .then(testExcelPreviewAndConfirmation)
  .then(testOcrOverwriteProtection)
  .then(testWordDraft)
  .then(function () { console.log("officeTools.test.js: PASS"); })
  .catch(function (error) {
    console.error(error.stack || error);
    process.exitCode = 1;
  });
