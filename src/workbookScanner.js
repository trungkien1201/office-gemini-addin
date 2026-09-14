(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    module.exports = factory();
  } else {
    root.OfficeTools = root.OfficeTools || {};
    root.OfficeTools.WorkbookScanner = factory();
  }
}(typeof self !== "undefined" ? self : this, function () {
  "use strict";

  var DEFAULT_SAMPLE_ROWS = 5;
  var DEFAULT_CHUNK_SIZE = 100;

  function assertExcel(options) {
    var run = options && options.run;
    if (run) return run;
    if (typeof Excel !== "undefined" && typeof Excel.run === "function") {
      return Excel.run;
    }
    throw new Error("Tác vụ quét Workbook chỉ khả dụng trong Excel với Office.js.");
  }

  function safeTrim(value) {
    return value === null || value === undefined ? "" : String(value).trim();
  }

  function inferCellType(val) {
    if (val === null || val === undefined || val === "") return "empty";
    if (typeof val === "number") return "number";
    if (typeof val === "boolean") return "boolean";
    var str = String(val).trim();
    if (str.charAt(0) === "=") return "formula";
    if (/^(true|false)$/i.test(str)) return "boolean";
    if (/^-?\d+(?:\.\d+)?$/.test(str)) return "number";
    if (/^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$/.test(str)) return "date";
    if (/^0\d{8,11}$/.test(str)) return "phone";
    return "text";
  }

  function inferColumnType(samples) {
    if (!samples || !samples.length) return "empty";
    var types = {};
    for (var i = 0; i < samples.length; i++) {
      var t = inferCellType(samples[i]);
      if (t !== "empty") {
        types[t] = (types[t] || 0) + 1;
      }
    }
    var keys = Object.keys(types);
    if (keys.length === 0) return "empty";
    var maxType = "text";
    var maxCount = 0;
    keys.forEach(function (k) {
      if (types[k] > maxCount) {
        maxCount = types[k];
        maxType = k;
      }
    });
    return maxType;
  }

  function extractCrossSheetRefs(formulaInput) {
    if (!formulaInput) return [];
    var strList = Array.isArray(formulaInput) ? formulaInput : [formulaInput];
    var refs = [];
    var regex = /(?:'([^']+)'|([A-Za-z0-9_À-ɏẠ-ỹ]+))!/g;
    for (var s = 0; s < strList.length; s++) {
      var formulaStr = strList[s];
      if (!formulaStr || typeof formulaStr !== "string") continue;
      regex.lastIndex = 0;
      var match;
      while ((match = regex.exec(formulaStr)) !== null) {
        var sheetName = match[1] || match[2];
        if (sheetName && refs.indexOf(sheetName) < 0) {
          refs.push(sheetName);
        }
      }
    }
    return refs;
  }

  function colIndexToLetter(colIndex) {
    var temp;
    var letter = "";
    var num = (colIndex || 0) + 1;
    while (num > 0) {
      temp = (num - 1) % 26;
      letter = String.fromCharCode(temp + 65) + letter;
      num = Math.floor((num - temp - 1) / 26);
    }
    return letter;
  }

  var FORMULA_ERRORS = new Set([
    "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"
  ]);

  function isFormulaError(val) {
    if (!val || typeof val !== "string") return false;
    var trimmed = val.trim();
    return FORMULA_ERRORS.has(trimmed);
  }

  function computeSheetFingerprint(sheetName, address, rowCount, columnCount, firstValue) {
    var preview = safeTrim(firstValue).slice(0, 30).replace(/[\r\n|]/g, " ");
    return [sheetName, address, rowCount, columnCount, preview].join("|");
  }

  function scanSingleSheet(sheet, context, options) {
    var sampleRowsLimit = (options && options.sampleRows) || DEFAULT_SAMPLE_ROWS;

    sheet.load(["name", "position", "visibility"]);

    var usedRange;
    try {
      usedRange = sheet.getUsedRange();
      usedRange.load(["address", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
    } catch (e) {
      if (e && (e.code === "ItemNotFound" || String(e.message).indexOf("ItemNotFound") >= 0)) {
        return Promise.resolve({
          name: sheet.name,
          index: sheet.position !== undefined ? sheet.position : 0,
          visibility: "Visible",
          isProtected: false,
          isEmpty: true,
          address: "A1",
          rowCount: 0,
          columnCount: 0,
          dimensions: { rowCount: 0, columnCount: 0 },
          headers: [],
          columns: [],
          crossSheetRefs: [],
          stats: { totalCells: 0, formulaCount: 0, errorCount: 0 },
          fingerprint: computeSheetFingerprint(sheet.name, "A1", 0, 0, "")
        });
      }
      return Promise.reject(e);
    }

    var isProtected = false;
    try {
      if (sheet.protection) {
        sheet.protection.load("protected");
      }
    } catch (_) {}

    return context.sync().then(function () {
      try {
        if (sheet.protection && typeof sheet.protection.protected === "boolean") {
          isProtected = sheet.protection.protected;
        }
      } catch (_) {}

      var rowCount = usedRange.rowCount;
      var columnCount = usedRange.columnCount;
      var address = usedRange.address;
      var rowIndex = usedRange.rowIndex || 0;
      var columnIndex = usedRange.columnIndex || 0;

      if (!rowCount || !columnCount || rowCount <= 0 || columnCount <= 0) {
        return {
          name: sheet.name,
          index: sheet.position !== undefined ? sheet.position : 0,
          visibility: sheet.visibility || "Visible",
          isProtected: isProtected,
          isEmpty: true,
          address: "A1",
          rowCount: 0,
          columnCount: 0,
          dimensions: { rowCount: 0, columnCount: 0 },
          headers: [],
          columns: [],
          crossSheetRefs: [],
          stats: { totalCells: 0, formulaCount: 0, errorCount: 0 },
          fingerprint: computeSheetFingerprint(sheet.name, "A1", 0, 0, "")
        };
      }

      var getSubRange = function (r, c, rCount, cCount) {
        if (typeof sheet.getRangeByIndexes === "function") {
          return sheet.getRangeByIndexes(r, c, rCount, cCount);
        }
        if (typeof sheet.getCell === "function") {
          var cell = sheet.getCell(r, c);
          if (typeof cell.getResizedRange === "function") {
            return cell.getResizedRange(Math.max(0, rCount - 1), Math.max(0, cCount - 1));
          }
        }
        if (usedRange && typeof usedRange.getCell === "function") {
          return usedRange.getCell(r - rowIndex, c - columnIndex).getResizedRange(Math.max(0, rCount - 1), Math.max(0, cCount - 1));
        }
        return usedRange;
      };

      var headerRange = getSubRange(rowIndex, columnIndex, 1, columnCount);
      headerRange.load(["values", "text"]);

      var sampleRowCount = Math.min(rowCount > 1 ? rowCount - 1 : 1, sampleRowsLimit);
      var sampleStartRow = rowCount > 1 ? rowIndex + 1 : rowIndex;
      var sampleRange = getSubRange(sampleStartRow, columnIndex, sampleRowCount, columnCount);
      sampleRange.load(["values", "formulas", "formulasR1C1", "numberFormat", "text"]);

      return context.sync().then(function () {
        var rawHeaders = (headerRange.values && headerRange.values[0]) || [];
        var headers = [];
        for (var c = 0; c < columnCount; c++) {
          var h = safeTrim(rawHeaders[c]);
          headers.push(h || ("Cột " + (c + 1)));
        }

        var sampleVals = sampleRange.values || [];
        var sampleForms = sampleRange.formulas || [];
        var sampleFormsR1C1 = sampleRange.formulasR1C1 || [];
        var sampleTexts = sampleRange.text || [];

        var columns = [];
        var allCrossRefs = [];
        var totalFormulaCount = 0;
        var totalErrorCount = 0;
        var firstValStr = sampleVals.length && sampleVals[0].length ? String(sampleVals[0][0]) : "";

        for (var colIdx = 0; colIdx < columnCount; colIdx++) {
          var colSamples = [];
          var colFormulasR1C1 = [];
          var colFormulasA1 = [];
          var colErrors = [];
          var hasFormulas = false;

          for (var r = 0; r < sampleVals.length; r++) {
            var cellVal = sampleVals[r][colIdx];
            var cellForm = sampleForms[r] ? sampleForms[r][colIdx] : "";
            var cellFormR1C1 = sampleFormsR1C1[r] ? sampleFormsR1C1[r][colIdx] : "";
            var cellText = sampleTexts[r] ? sampleTexts[r][colIdx] : "";

            if (cellVal !== null && cellVal !== undefined && cellVal !== "") {
              colSamples.push(cellVal);
            }

            if (cellForm && String(cellForm).charAt(0) === "=") {
              hasFormulas = true;
              totalFormulaCount++;
              if (colFormulasA1.indexOf(cellForm) < 0) colFormulasA1.push(cellForm);
              if (cellFormR1C1 && colFormulasR1C1.indexOf(cellFormR1C1) < 0) colFormulasR1C1.push(cellFormR1C1);

              var refs = extractCrossSheetRefs(cellForm);
              for (var rf = 0; rf < refs.length; rf++) {
                if (allCrossRefs.indexOf(refs[rf]) < 0 && refs[rf] !== sheet.name) {
                  allCrossRefs.push(refs[rf]);
                }
              }
            }

            if (isFormulaError(cellText) || isFormulaError(String(cellVal))) {
              totalErrorCount++;
              colErrors.push({
                rowOffset: r + 1,
                error: isFormulaError(cellText) ? cellText : String(cellVal)
              });
            }
          }

          var inferredType = hasFormulas ? "formula" : inferColumnType(colSamples);

          columns.push({
            index: colIdx,
            letter: colIndexToLetter(columnIndex + colIdx),
            header: headers[colIdx],
            inferredType: inferredType,
            hasFormulas: hasFormulas,
            sampleValues: colSamples.slice(0, 3),
            sampleFormulasR1C1: colFormulasR1C1.slice(0, 2),
            sampleFormulasA1: colFormulasA1.slice(0, 2),
            formulaErrors: colErrors
          });
        }

        var fingerprint = computeSheetFingerprint(sheet.name, address, rowCount, columnCount, firstValStr);

        var allSheetErrors = [];
        columns.forEach(function (c) {
          if (c.formulaErrors && c.formulaErrors.length) {
            c.formulaErrors.forEach(function (fe) {
              allSheetErrors.push(fe);
            });
          }
        });

        return {
          name: sheet.name,
          index: sheet.position !== undefined ? sheet.position : 0,
          visibility: sheet.visibility || "Visible",
          isProtected: isProtected,
          isEmpty: false,
          address: address,
          rowCount: rowCount,
          columnCount: columnCount,
          dimensions: { rowCount: rowCount, columnCount: columnCount },
          headers: headers,
          columns: columns,
          hasFormulas: totalFormulaCount > 0,
          formulaCount: totalFormulaCount,
          errors: allSheetErrors,
          crossSheetRefs: allCrossRefs,
          stats: {
            totalCells: rowCount * columnCount,
            formulaCount: totalFormulaCount,
            errorCount: totalErrorCount
          },
          fingerprint: fingerprint
        };
      });
    }).catch(function (err) {
      if (err && (err.code === "ItemNotFound" || String(err.message).indexOf("ItemNotFound") >= 0)) {
        return {
          name: sheet.name,
          index: sheet.position !== undefined ? sheet.position : 0,
          visibility: "Visible",
          isProtected: isProtected,
          isEmpty: true,
          address: "A1",
          rowCount: 0,
          columnCount: 0,
          dimensions: { rowCount: 0, columnCount: 0 },
          headers: [],
          columns: [],
          crossSheetRefs: [],
          stats: { totalCells: 0, formulaCount: 0, errorCount: 0 },
          fingerprint: computeSheetFingerprint(sheet.name, "A1", 0, 0, "")
        };
      }
      throw err;
    });
  }

  function scanWorkbook(options) {
    var run = assertExcel(options);
    var onProgress = options && typeof options.onProgress === "function" ? options.onProgress : function () {};
    var isCancelled = options && typeof options.isCancelled === "function" ? options.isCancelled : function () { return false; };

    return run(function (context) {
      var worksheets = context.workbook.worksheets;
      worksheets.load(["items/name", "items/position", "items/visibility"]);

      return context.sync().then(function () {
        if (isCancelled()) throw new Error("Thao tác quét Workbook đã bị hủy bởi người dùng.");

        var sheetItems = worksheets.items || [];
        var totalSheets = sheetItems.length;
        var scannedSheets = [];

        function scanNext(idx) {
          if (idx >= totalSheets) {
            return Promise.resolve(scannedSheets);
          }

          if (isCancelled()) {
            return Promise.reject(new Error("Thao tác quét Workbook đã bị hủy bởi người dùng."));
          }

          var currentSheet = sheetItems[idx];
          onProgress({
            phase: "scanning",
            currentSheet: currentSheet.name,
            index: idx + 1,
            total: totalSheets
          });

          return scanSingleSheet(currentSheet, context, options).then(function (meta) {
            scannedSheets.push(meta);
            return scanNext(idx + 1);
          });
        }

        return scanNext(0).then(function (sheets) {
          var dependencyGraph = {};
          var totalFormulas = 0;
          var totalErrors = 0;

          sheets.forEach(function (sh) {
            dependencyGraph[sh.name] = sh.crossSheetRefs || [];
            totalFormulas += (sh.stats && sh.stats.formulaCount) || 0;
            totalErrors += (sh.stats && sh.stats.errorCount) || 0;
          });

          return {
            sheets: sheets,
            dependencyGraph: dependencyGraph,
            summary: {
              totalSheets: sheets.length,
              totalFormulas: totalFormulas,
              totalErrors: totalErrors
            },
            scannedAt: new Date().toISOString()
          };
        });
      });
    });
  }

  function generateWorkbookDigest(scanResult) {
    if (!scanResult || !scanResult.sheets || !scanResult.sheets.length) {
      return "Workbook hiện tại không có dữ liệu.";
    }

    var lines = [
      "=== TỔNG QUAN WORKBOOK HIỆN TẠI ===",
      "Số sheet: " + scanResult.sheets.length + " | Tổng công thức: " + (scanResult.summary.totalFormulas || 0) +
      " | Lỗi phát hiện: " + (scanResult.summary.totalErrors || 0)
    ];

    scanResult.sheets.forEach(function (sh, sIdx) {
      lines.push("\n## Sheet: '" + sh.name + "'");
      if (sh.isEmpty) {
        lines.push("  Trạng thái: Trống (Không có dữ liệu)");
        return;
      }
      if (sh.isProtected) {
        lines.push("  CẢNH BÁO: Sheet đang bị khóa bảo vệ (Protected)!");
      }
      var rCount = (sh.dimensions && sh.dimensions.rowCount !== undefined) ? sh.dimensions.rowCount : (sh.rowCount || 0);
      var cCount = (sh.dimensions && sh.dimensions.columnCount !== undefined) ? sh.dimensions.columnCount : (sh.columnCount || 0);
      lines.push("  UsedRange: " + (sh.address || "A1") + " (" + rCount + " dòng x " + cCount + " cột)");
      if (sh.fingerprint) {
        lines.push("  Fingerprint: " + sh.fingerprint);
      }

      if (sh.crossSheetRefs && sh.crossSheetRefs.length) {
        lines.push("  Tham chiếu đến: " + sh.crossSheetRefs.map(function (r) { return "'" + r + "'"; }).join(", "));
      }

      if (sh.sampleFormulasR1C1 && sh.sampleFormulasR1C1.length) {
        lines.push("  Công thức mẫu R1C1: " + sh.sampleFormulasR1C1.join("; "));
      }

      if (sh.columns && sh.columns.length) {
        lines.push("  Cấu trúc các cột:");
        sh.columns.forEach(function (col) {
          var colInfo = "    - " + col.header + ": " + (col.inferredType || col.type || "text");
          if (col.hasFormulas && col.sampleFormulasR1C1 && col.sampleFormulasR1C1.length) {
            colInfo += " | Công thức R1C1: " + col.sampleFormulasR1C1.join("; ");
          } else if (col.sample && col.sample.length) {
            colInfo += " | Mẫu: " + col.sample.slice(0, 2).map(function (v) { return JSON.stringify(v); }).join(", ");
          } else if (col.sampleValues && col.sampleValues.length) {
            colInfo += " | Mẫu: " + col.sampleValues.slice(0, 2).map(function (v) { return JSON.stringify(v); }).join(", ");
          }
          if (col.formulaErrors && col.formulaErrors.length) {
            colInfo += " | Lỗi: " + col.formulaErrors.map(function (e) { return e.error; }).join(", ");
          }
          lines.push(colInfo);
        });
      }

      if (sh.errors && sh.errors.length) {
        lines.push("  Lỗi công thức phát hiện:");
        sh.errors.forEach(function (err) {
          lines.push("    - " + (err.cell || ("Dòng " + err.row)) + ": " + err.error);
        });
      }
    });

    lines.push("\n=== HƯỚNG DẪN KẾ HOẠCH CHO AI ===");
    lines.push("Khi đề xuất công thức, hãy sử dụng 2 action chuẩn:");
    lines.push("1. 'writeFormulaPlan': áp dụng công thức vào cột/vùng sẵn có.");
    lines.push("2. 'insertExcelColumn': chèn cột tính toán mới và gán tiêu đề + công thức.");
    lines.push("Yêu cầu công thức:");
    lines.push("- Bắt buộc dùng R1C1 notation chuẩn tiếng Anh (dấu phẩy , phân cách).");
    lines.push("- Tương thích Excel 2019 trở về trước (INDEX/MATCH, VLOOKUP, SUMIFS, IFERROR... Không dùng LET, LAMBDA).");

    return lines.join("\n");
  }

  return {
    scanWorkbook: scanWorkbook,
    generateWorkbookDigest: generateWorkbookDigest,
    extractCrossSheetRefs: extractCrossSheetRefs,
    isFormulaError: isFormulaError,
    computeSheetFingerprint: computeSheetFingerprint,
    inferColumnType: inferColumnType
  };
}));
