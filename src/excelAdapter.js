(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};

  function getDataTools() {
    if (OfficeTools.DataTools) return OfficeTools.DataTools;
    if (typeof module !== "undefined" && module.exports) return require("./dataTools");
    throw new Error("Chưa tải src/dataTools.js trước src/excelAdapter.js.");
  }

  function assertExcel(options) {
    var run = options && options.run;
    if (run) return run;
    if (!root.Excel || typeof root.Excel.run !== "function") {
      throw new Error("Tác vụ này chỉ chạy trong Excel desktop hoặc Excel on the web có Office.js.");
    }
    var requirements = root.Office && root.Office.context && root.Office.context.requirements;
    if (requirements && typeof requirements.isSetSupported === "function" && !requirements.isSetSupported("ExcelApi", "1.1")) {
      throw new Error("Phiên bản Excel này chưa hỗ trợ ExcelApi 1.1 cần cho làm sạch và biểu đồ. Hãy cập nhật Office rồi thử lại.");
    }
    return root.Excel.run;
  }

  function runExcel(options, callback) {
    return assertExcel(options)(callback);
  }

  function cloneTarget(range, worksheetName) {
    return {
      worksheetName: worksheetName,
      address: range.address,
      rowIndex: range.rowIndex,
      columnIndex: range.columnIndex,
      rowCount: range.rowCount,
      columnCount: range.columnCount
    };
  }

  function hasFormula(formulas) {
    return formulas.some(function (row) {
      return row.some(function (value) {
        return typeof value === "string" && value.trim().charAt(0) === "=";
      });
    });
  }

  function isBlank(value) {
    return value === null || value === undefined || (typeof value === "string" && value.trim() === "");
  }

  function hasContent(values, formulas, skipRows, skipColumns) {
    for (var row = 0; row < values.length; row += 1) {
      for (var column = 0; column < values[row].length; column += 1) {
        if (row < skipRows && column < skipColumns) continue;
        if (!isBlank(values[row][column]) || (formulas[row] && formulas[row][column])) return true;
      }
    }
    return false;
  }

  function makeFormatMatrix(rowCount, format) {
    var result = [];
    for (var row = 0; row < rowCount; row += 1) result.push([format]);
    return result;
  }

  function safeExcelValue(value) {
    if (typeof value !== "string") return value;
    // Preserve text that Excel would otherwise execute as a formula after a rewrite.
    return /^[\t\r\n ]*[=+\-@]/.test(value) ? "'" + value : value;
  }

  function safeExcelMatrix(values) {
    return values.map(function (row) {
      return row.map(safeExcelValue);
    });
  }

  function requireConfirmation(options, action) {
    if (!options || options.confirmed !== true) {
      throw new Error("Cần xác nhận rõ ràng trước khi " + action + ".");
    }
  }

  function getRangeFromTarget(context, target) {
    if (!target || !target.worksheetName || typeof target.rowIndex !== "number" || typeof target.columnIndex !== "number") {
      throw new Error("Bản xem trước không có vị trí Excel hợp lệ. Hãy tạo xem trước lại.");
    }
    var sheet = context.workbook.worksheets.getItem(target.worksheetName);
    return sheet.getRangeByIndexes(target.rowIndex, target.columnIndex, target.rowCount, target.columnCount);
  }

  function readSelection(options) {
    return runExcel(options, function (context) {
      var range = context.workbook.getSelectedRange();
      var worksheet = range.worksheet;
      range.load(["address", "values", "formulas", "numberFormat", "rowIndex", "columnIndex", "rowCount", "columnCount"]);
      worksheet.load("name");
      return context.sync().then(function () {
        getDataTools().assertMatrix(range.values, "Vùng chọn Excel");
        return {
          values: range.values,
          formulas: range.formulas,
          numberFormat: range.numberFormat,
          target: cloneTarget(range, worksheet.name),
          sourceFingerprint: getDataTools().fingerprint({ values: range.values, formulas: range.formulas })
        };
      });
    });
  }

  function previewClean(cleanOptions, runtimeOptions) {
    return readSelection(runtimeOptions).then(function (selection) {
      var plan = getDataTools().cleanTable(selection.values, selection.formulas, cleanOptions || {});
      plan.target = selection.target;
      plan.address = selection.target.address;
      plan.sourceFingerprint = selection.sourceFingerprint;
      plan.rowsWritten = plan.values.length;
      plan.report = plan.summary;
      return plan;
    });
  }

  function applyColumnFormats(range, plan) {
    var dataRows = plan.values.length - 1;
    if (dataRows <= 0) return;
    (plan.phoneColumns || []).forEach(function (column) {
      if (column < plan.values[0].length) {
        range.getCell(1, column).getResizedRange(dataRows - 1, 0).numberFormat = makeFormatMatrix(dataRows, "@");
      }
    });
    (plan.dateColumns || []).forEach(function (column) {
      if (column < plan.values[0].length) {
        range.getCell(1, column).getResizedRange(dataRows - 1, 0).numberFormat = makeFormatMatrix(dataRows, "yyyy-mm-dd");
      }
    });
  }

  function applyClean(plan, options) {
    requireConfirmation(options, "ghi dữ liệu đã làm sạch vào Excel");
    if (!plan || !Array.isArray(plan.values) || !plan.target || !plan.sourceFingerprint) {
      throw new Error("Bản xem trước làm sạch không hợp lệ. Hãy tạo xem trước lại.");
    }
    return runExcel(options, function (context) {
      var source = getRangeFromTarget(context, plan.target);
      source.load(["values", "formulas", "rowCount", "columnCount"]);
      return context.sync().then(function () {
        var currentFingerprint = getDataTools().fingerprint({ values: source.values, formulas: source.formulas });
        if (currentFingerprint !== plan.sourceFingerprint) {
          throw new Error("Vùng nguồn đã thay đổi kể từ khi xem trước. Hãy xem trước lại để tránh ghi đè dữ liệu mới.");
        }
        var outputRows = plan.values.length;
        var outputColumns = plan.values[0].length;
        if (!plan.structuralChange) {
          plan.cellChanges.forEach(function (change) {
            source.getCell(change.row, change.column).values = [[safeExcelValue(change.after)]];
          });
          applyColumnFormats(source, plan);
          return context.sync().then(function () {
            return {
              applied: true,
              mode: "cell-updates",
              changedCells: plan.cellChanges.length,
              address: plan.target.address
            };
          });
        }

        if (hasFormula(source.formulas)) {
          throw new Error("Vùng chọn có công thức. Để bảo toàn công thức, không tự động thêm/xóa cột hoặc dòng; hãy bỏ tách tên/xóa trùng hoặc chọn vùng dữ liệu không có công thức.");
        }
        var output = source.getCell(0, 0).getResizedRange(outputRows - 1, outputColumns - 1);
        output.load(["values", "formulas", "address"]);
        return context.sync().then(function () {
          if (hasContent(output.values, output.formulas, source.rowCount, source.columnCount)) {
            throw new Error("Vùng liền kề cần cho cột mới đang có dữ liệu. Không thể mở rộng vùng chọn an toàn.");
          }
          // Structural rewrites are permitted only for formula-free ranges after explicit confirmation.
          source.clear(root.Excel && root.Excel.ClearApplyTo ? root.Excel.ClearApplyTo.contents : "Contents");
          output.values = safeExcelMatrix(plan.values);
          applyColumnFormats(output, plan);
          return context.sync().then(function () {
            return {
              applied: true,
              mode: "structural-rewrite",
              changedCells: plan.summary.changedCells,
              duplicateRowsRemoved: plan.removedRows.length,
              addedColumns: plan.addedColumns.length,
              address: output.address
            };
          });
        });
      });
    });
  }

  function previewOcr(payload, runtimeOptions) {
    var ocr = getDataTools().parseOcrPayload(payload);
    return readSelection(runtimeOptions).then(function (selection) {
      return runExcel(runtimeOptions, function (context) {
        var sheet = context.workbook.worksheets.getItem(selection.target.worksheetName);
        var output = sheet.getCell(selection.target.rowIndex, selection.target.columnIndex)
          .getResizedRange(ocr.values.length - 1, ocr.values[0].length - 1);
        output.load(["values", "formulas", "address"]);
        return context.sync().then(function () {
          return {
            ocr: ocr,
            values: ocr.values,
            target: {
              worksheetName: selection.target.worksheetName,
              rowIndex: selection.target.rowIndex,
              columnIndex: selection.target.columnIndex
            },
            address: output.address,
            destinationFingerprint: getDataTools().fingerprint({ values: output.values, formulas: output.formulas }),
            requiresOverwrite: hasContent(output.values, output.formulas, 0, 0),
            hasFormula: hasFormula(output.formulas),
            rowsWritten: ocr.values.length,
            summary: {
              rows: ocr.values.length,
              columns: ocr.headers.length,
              confidence: ocr.confidence,
              warnings: ocr.warnings
            }
          };
        });
      });
    });
  }

  function applyOcr(preview, options) {
    requireConfirmation(options, "ghi kết quả OCR vào Excel");
    if (!preview || !preview.ocr || !preview.target || !Array.isArray(preview.values)) {
      throw new Error("Bản xem trước OCR không hợp lệ. Hãy quét và xem trước lại.");
    }
    return runExcel(options, function (context) {
      var sheet = context.workbook.worksheets.getItem(preview.target.worksheetName);
      var output = sheet.getCell(preview.target.rowIndex, preview.target.columnIndex)
        .getResizedRange(preview.values.length - 1, preview.values[0].length - 1);
      output.load(["values", "formulas", "address"]);
      return context.sync().then(function () {
        var fingerprint = getDataTools().fingerprint({ values: output.values, formulas: output.formulas });
        if (preview.destinationFingerprint && fingerprint !== preview.destinationFingerprint) {
          throw new Error("Vùng đích OCR đã thay đổi kể từ khi xem trước. Hãy quét và xem trước lại.");
        }
        if (hasFormula(output.formulas)) {
          throw new Error("Vùng đích OCR có công thức. Add-in không tự động ghi đè công thức.");
        }
        if (hasContent(output.values, output.formulas, 0, 0) && options.allowOverwrite !== true) {
          throw new Error("Vùng đích OCR đã có dữ liệu. Cần xác nhận ghi đè trong bản xem trước.");
        }
        output.values = safeExcelMatrix(preview.values);
        var header = output.getRow(0);
        header.format.font.bold = true;
        header.format.font.color = "#FFFFFF";
        header.format.fill.color = "#1F4E78";
        output.format.autofitColumns();
        return context.sync().then(function () {
          return {
            applied: true,
            address: output.address,
            rows: preview.values.length,
            columns: preview.values[0].length,
            warnings: preview.ocr.warnings
          };
        });
      });
    });
  }

  function previewAnalysis(analysisOptions, runtimeOptions) {
    return readSelection(runtimeOptions).then(function (selection) {
      var analysis = getDataTools().analyzeTable(selection.values, analysisOptions || {});
      analysis.target = selection.target;
      analysis.address = selection.target.address;
      analysis.sourceFingerprint = selection.sourceFingerprint;
      analysis.rowsWritten = 0;
      analysis.report = {
        rowCount: analysis.rowCount,
        numericMetrics: analysis.numericMetrics.length,
        anomalies: analysis.anomalies.length,
        chart: analysis.chart
      };
      return analysis;
    });
  }

  function chartType(type) {
    var map = { line: "line", pie: "pie", columnClustered: "columnClustered" };
    var key = map[type] || "columnClustered";
    if (root.Excel && root.Excel.ChartType && root.Excel.ChartType[key]) return root.Excel.ChartType[key];
    return key;
  }

  function applyAnalysis(analysis, options) {
    requireConfirmation(options, "chèn biểu đồ vào Excel");
    if (!analysis || !analysis.target || !analysis.sourceFingerprint || !analysis.chart) {
      throw new Error("Bản phân tích chưa có cấu hình biểu đồ. Hãy phân tích lại vùng dữ liệu có ít nhất hai giá trị số.");
    }
    return runExcel(options, function (context) {
      var source = getRangeFromTarget(context, analysis.target);
      source.load(["values", "formulas", "address"]);
      return context.sync().then(function () {
        var fingerprint = getDataTools().fingerprint({ values: source.values, formulas: source.formulas });
        if (fingerprint !== analysis.sourceFingerprint) {
          throw new Error("Vùng phân tích đã thay đổi. Hãy phân tích lại trước khi chèn biểu đồ.");
        }
        var seriesBy = root.Excel && root.Excel.ChartSeriesBy ? root.Excel.ChartSeriesBy.columns : "Columns";
        var chart = source.worksheet.charts.add(chartType(analysis.chart.type), source, seriesBy);
        chart.title.text = analysis.chart.title;
        chart.title.visible = true;
        chart.series.load("items/name");
        return context.sync().then(function () {
          var allowedNames = (analysis.chart.seriesColumns || []).map(function (column) { return String(analysis.headers[column]); });
          chart.series.items.slice().forEach(function (series) {
            if (allowedNames.indexOf(String(series.name)) < 0 && typeof series.delete === "function") series.delete();
          });
          if (chart.series.items.length && analysis.chart.categoryColumn !== null && analysis.chart.categoryColumn !== undefined) {
            var category = source.getColumn(analysis.chart.categoryColumn).getResizedRange(-1, 0);
            chart.series.items.forEach(function (series) {
              if ("categoryFormula" in series) series.categoryFormula = category.address;
            });
          }
          if (options && options.position && options.position.start && options.position.end) {
            chart.setPosition(options.position.start, options.position.end);
          }
          chart.load("name");
          return context.sync().then(function () {
            return {
              applied: true,
              chartName: chart.name,
              chartType: analysis.chart.type,
              sourceAddress: source.address,
              anomalies: analysis.anomalies.length
            };
          });
        });
      });
    });
  }

  var api = {
    readSelection: readSelection,
    previewClean: previewClean,
    applyClean: applyClean,
    previewOcr: previewOcr,
    applyOcr: applyOcr,
    previewAnalysis: previewAnalysis,
    applyAnalysis: applyAnalysis,
    safeExcelValue: safeExcelValue
  };

  OfficeTools.ExcelAdapter = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
