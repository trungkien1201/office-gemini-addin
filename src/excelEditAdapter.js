(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};

  function assertExcel(options) {
    var run = options && options.run;
    if (run) return run;
    if (!root.Excel || typeof root.Excel.run !== "function") {
      throw new Error("Tác vụ này chỉ chạy trong Excel có Office.js.");
    }
    return root.Excel.run;
  }

  function computeRangeFingerprint(address, rowCount, columnCount, firstValue) {
    return [address, rowCount, columnCount, String(firstValue || "").slice(0, 30)].join("|");
  }

  function colIndexToLetter(colIndex) {
    var temp;
    var letter = "";
    var num = colIndex + 1;
    while (num > 0) {
      temp = (num - 1) % 26;
      letter = String.fromCharCode(temp + 65) + letter;
      num = (num - temp - 1) / 26;
    }
    return letter;
  }

  function letterToColIndex(letter) {
    var str = String(letter || "").toUpperCase().trim();
    var num = 0;
    for (var i = 0; i < str.length; i++) {
      num = num * 26 + (str.charCodeAt(i) - 64);
    }
    return Math.max(0, num - 1);
  }

  function isR1C1Formula(formula) {
    if (!formula || typeof formula !== "string") return false;
    return /(?:R\[-?\d+\]|C\[-?\d+\]|\bRC\b|\bR\d+C\d+\b)/i.test(formula);
  }

  function normalizeFormulaSeparators(formula) {
    if (!formula || typeof formula !== "string") return formula;
    var inQuote = false;
    var result = "";
    for (var i = 0; i < formula.length; i++) {
      var ch = formula.charAt(i);
      if (ch === '"') {
        inQuote = !inQuote;
        result += ch;
      } else if (ch === ';' && !inQuote) {
        result += ',';
      } else {
        result += ch;
      }
    }
    return result;
  }

  function parseDateToSerial(val) {
    if (typeof val !== "string") return null;
    var trimmed = val.trim();
    if (!trimmed || trimmed.length < 8 || trimmed.length > 10) return null;

    var d = 0, m = 0, y = 0;
    // Khớp định dạng ngày kiểu Việt Nam / quốc tế: DD/MM/YYYY, DD-MM-YYYY, DD.MM.YYYY
    var matchDmy = trimmed.match(/^(\d{1,2})[\/\-\.](\d{1,2})[\/\-](\d{4})$/);
    if (matchDmy) {
      d = parseInt(matchDmy[1], 10);
      m = parseInt(matchDmy[2], 10);
      y = parseInt(matchDmy[3], 10);
    } else {
      // Khớp định dạng ISO: YYYY-MM-DD hoặc YYYY/MM/DD
      var matchYmd = trimmed.match(/^(\d{4})[\/\-](\d{1,2})[\/\-](\d{1,2})$/);
      if (matchYmd) {
        y = parseInt(matchYmd[1], 10);
        m = parseInt(matchYmd[2], 10);
        d = parseInt(matchYmd[3], 10);
      } else {
        return null;
      }
    }

    if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 2100) {
      return null;
    }

    // Kiểm tra tính hợp lệ ngày theo lịch (tránh 31/02 hay tháng thiếu ngày)
    var testDate = new Date(Date.UTC(y, m - 1, d));
    if (testDate.getUTCFullYear() !== y || testDate.getUTCMonth() !== m - 1 || testDate.getUTCDate() !== d) {
      return null;
    }

    // Số serial Excel tính từ Epoch 30/12/1899 (bù lỗi năm nhuận 1900 của Lotus/Excel)
    var excelEpoch = Date.UTC(1899, 11, 30);
    var serial = Math.round((testDate.getTime() - excelEpoch) / 86400000);
    return {
      serial: serial,
      format: "dd/mm/yyyy"
    };
  }

  var CRITICAL_FORMULA_ERRORS = new Set(["#REF!", "#NAME?", "#VALUE!", "#DIV/0!"]);
  var ALL_FORMULA_ERRORS = new Set(["#REF!", "#NAME?", "#VALUE!", "#DIV/0!", "#N/A", "#NULL!", "#NUM!"]);

  function inspectSelectedRange(options) {
    return inspectRange(null, null, options);
  }

  function inspectRange(targetAddress, sheetName, options) {
    var run = assertExcel(options);
    return run(function (context) {
      var workbook = context.workbook;
      var sheet;
      try {
        if (sheetName && typeof sheetName === "string" && sheetName.trim()) {
          var cleanSheetName = sheetName.trim();
          if (!workbook.worksheets || typeof workbook.worksheets.getItem !== "function") {
            return Promise.resolve({
              success: false,
              host: "excel",
              error: "Workbook không hỗ trợ truy xuất sheet theo tên: " + cleanSheetName
            });
          }
          sheet = workbook.worksheets.getItem(cleanSheetName);
        } else {
          sheet = workbook.worksheets.getActiveWorksheet();
        }
      } catch (sheetErr) {
        return Promise.resolve({
          success: false,
          host: "excel",
          error: "Sheet '" + sheetName + "' không tồn tại trong sổ tính Excel.",
          details: sheetErr && sheetErr.message ? sheetErr.message : String(sheetErr)
        });
      }

      var range;
      var cleanAddress = targetAddress && typeof targetAddress === "string" ? targetAddress.trim().replace(/\s+/g, "") : null;
      if (cleanAddress) {
        range = sheet.getRange(cleanAddress);
      } else {
        range = workbook.getSelectedRange();
      }

      range.load(["address", "rowCount", "columnCount", "formulas", "values", "numberFormat"]);
      sheet.load(["name"]);

      return context.sync().then(function () {
        var formulaCount = 0;
        var formulaCells = [];
        var errorCells = [];

        var formulas = Array.isArray(range.formulas) ? range.formulas : [];
        var values = Array.isArray(range.values) ? range.values : [];

        for (var r = 0; r < formulas.length; r++) {
          for (var c = 0; c < (formulas[r] ? formulas[r].length : 0); c++) {
            var fVal = String(formulas[r][c] || "");
            var vVal = String((values[r] && values[r][c] !== undefined) ? values[r][c] : "");
            var cellCoord = "R" + (r + 1) + "C" + (c + 1);

            if (fVal.charAt(0) === "=") {
              formulaCount++;
              if (formulaCells.length < 10) {
                formulaCells.push({ cell: cellCoord, formula: fVal });
              }
            }

            if (ALL_FORMULA_ERRORS.has(vVal) || ALL_FORMULA_ERRORS.has(fVal)) {
              var errCode = ALL_FORMULA_ERRORS.has(vVal) ? vVal : fVal;
              errorCells.push({ cell: cellCoord, error: errCode, formula: fVal });
            }
          }
        }

        var firstVal = (values[0] && values[0][0]) !== undefined ? values[0][0] : "";
        var fingerprint = computeRangeFingerprint(range.address, range.rowCount, range.columnCount, firstVal);

        return {
          success: true,
          host: "excel",
          sheetName: sheet.name || (sheetName || "ActiveSheet"),
          address: range.address,
          rowCount: range.rowCount,
          columnCount: range.columnCount,
          fingerprint: fingerprint,
          values: values,
          formulas: formulas,
          formulaCount: formulaCount,
          formulaCells: formulaCells.map(function (fc) { return fc.cell; }),
          formulaDetails: formulaCells,
          errorCells: errorCells,
          hasErrors: errorCells.length > 0,
          hasFormulas: formulaCount > 0
        };
      }).catch(function (err) {
        var msg = err && err.message ? err.message : String(err);
        if (sheetName && (msg.indexOf("ItemNotFound") !== -1 || msg.indexOf("NotFound") !== -1 || msg.indexOf("not exist") !== -1)) {
          return {
            success: false,
            host: "excel",
            error: "Sheet '" + sheetName + "' không tồn tại trong sổ tính Excel.",
            details: msg
          };
        }
        return {
          success: false,
          host: "excel",
          error: "Không thể kiểm tra vùng ô: " + msg,
          details: msg
        };
      });
    });
  }

  function applyUpdateExcelRange(newValues, expectedFingerprint, preserveFormulas, optionsOrAddress, maybeSheet, maybeOptions) {
    var targetAddress = null;
    var sheetName = null;
    var options = null;

    if (typeof optionsOrAddress === "string") {
      targetAddress = optionsOrAddress;
      sheetName = typeof maybeSheet === "string" ? maybeSheet : null;
      options = (maybeSheet && typeof maybeSheet === "object") ? maybeSheet : (maybeOptions || null);
    } else if (optionsOrAddress && typeof optionsOrAddress === "object") {
      targetAddress = optionsOrAddress.targetAddress || optionsOrAddress.rangeAddress || null;
      sheetName = optionsOrAddress.sheetName || null;
      options = optionsOrAddress;
      if (maybeOptions && typeof maybeOptions === "object") {
        options = {
          run: maybeOptions.run || optionsOrAddress.run,
          targetAddress: targetAddress,
          sheetName: sheetName
        };
      } else if (maybeSheet && typeof maybeSheet === "object") {
        options = {
          run: maybeSheet.run || optionsOrAddress.run,
          targetAddress: targetAddress,
          sheetName: sheetName
        };
      }
    }

    if (targetAddress && typeof targetAddress === "string") {
      targetAddress = targetAddress.trim().replace(/\s+/g, "");
      if (targetAddress.indexOf("!") !== -1) {
        var addrParts = targetAddress.split("!");
        if (!sheetName && addrParts[0]) {
          sheetName = addrParts[0].replace(/^'+|'+$/g, "").trim();
        }
        targetAddress = addrParts[1].trim();
      }
    }
    if (sheetName && typeof sheetName === "string") {
      sheetName = sheetName.trim().replace(/^'+|'+$/g, "");
    }

    var run = assertExcel(options);
    return run(function (context) {
      var range = null;
      if (sheetName && targetAddress && context.workbook && context.workbook.worksheets && typeof context.workbook.worksheets.getItem === "function") {
        try {
          range = context.workbook.worksheets.getItem(sheetName).getRange(targetAddress);
        } catch (_) {
          range = context.workbook.worksheets.getActiveWorksheet().getRange(targetAddress);
        }
      } else if (targetAddress && context.workbook && context.workbook.worksheets && typeof context.workbook.worksheets.getActiveWorksheet === "function") {
        range = context.workbook.worksheets.getActiveWorksheet().getRange(targetAddress);
      } else {
        range = context.workbook.getSelectedRange();
      }

      range.load(["address", "rowCount", "columnCount", "formulas", "values", "numberFormat"]);
      return context.sync().then(function () {
        var firstVal = (range.values && range.values[0] && range.values[0][0]) !== undefined ? range.values[0][0] : "";
        var currentFingerprint = computeRangeFingerprint(range.address, range.rowCount, range.columnCount, firstVal);

        if (expectedFingerprint && currentFingerprint !== expectedFingerprint) {
          throw new Error("Vùng dữ liệu trên Sheet đã bị thay đổi vị trí hoặc nội dung kể từ lúc AI phân tích. Vui lòng bấm phân tích lại.");
        }

        var targetRows = newValues.length;
        var targetCols = newValues[0] ? newValues[0].length : 0;
        var updateRange = (range.getCell && typeof range.getCell === "function")
          ? range.getCell(0, 0).getResizedRange(targetRows - 1, targetCols - 1)
          : range;

        if (updateRange.load && typeof updateRange.load === "function") {
          updateRange.load(["address", "rowCount", "columnCount", "formulas", "values", "numberFormat"]);
        }

        return context.sync().then(function () {
          var effectiveAddress = updateRange.address || range.address;
          // Snapshot dữ liệu và định dạng cũ để phục vụ Hoàn tác (Undo)
          var snapshot = {
            sheetName: sheetName || null,
            address: effectiveAddress,
            rowCount: targetRows,
            columnCount: targetCols,
            oldValues: JSON.parse(JSON.stringify(updateRange.values || range.values || [])),
            oldFormulas: JSON.parse(JSON.stringify(updateRange.formulas || [])),
            oldNumberFormat: JSON.parse(JSON.stringify(updateRange.numberFormat || [])),
            timestamp: new Date().toISOString()
          };

          // Bảo vệ công thức nếu preserveFormulas = true
          if (preserveFormulas !== false && Array.isArray(updateRange.formulas)) {
            for (var r = 0; r < targetRows; r++) {
              for (var c = 0; c < targetCols; c++) {
                if (updateRange.formulas[r] && String(updateRange.formulas[r][c] || "").charAt(0) === "=") {
                  // Giữ nguyên công thức cũ
                  newValues[r][c] = updateRange.formulas[r][c];
                }
              }
            }
          }

          // Chuẩn hóa ngày tháng sang số serial Excel kèm định dạng dd/mm/yyyy
          // Tránh lỗi Excel COM/Office.js tự ép chuỗi DD/MM/YYYY theo chuẩn US MM/DD/YYYY làm đảo lộn ngày/tháng
          var targetNumberFormats = [];
          var hasFormatChange = false;
          var originalFormats = Array.isArray(updateRange.numberFormat) ? updateRange.numberFormat : [];

          for (var fr = 0; fr < targetRows; fr++) {
            var rowFmts = [];
            var origRow = originalFormats[fr] || [];
            for (var fc = 0; fc < targetCols; fc++) {
              var curFmt = origRow[fc] || "General";
              var cellVal = (newValues[fr] && newValues[fr][fc] !== undefined) ? newValues[fr][fc] : "";
              var dateInfo = parseDateToSerial(cellVal);
              if (dateInfo) {
                newValues[fr][fc] = dateInfo.serial;
                rowFmts.push(dateInfo.format);
                hasFormatChange = true;
              } else {
                rowFmts.push(curFmt);
              }
            }
            targetNumberFormats.push(rowFmts);
          }

          if (hasFormatChange && updateRange.numberFormat !== undefined) {
            try {
              updateRange.numberFormat = targetNumberFormats;
            } catch (_) {}
          }

          // Ghi giá trị mới (chỉ cập nhật giá trị, giữ nguyên 100% màu ô, font chữ, viền kẻ border và định dạng số)
          updateRange.values = newValues;

          return context.sync().then(function () {
            return {
              success: true,
              action: "updateExcelRange",
              address: effectiveAddress,
              rowsUpdated: targetRows,
              colsUpdated: targetCols,
              formatPreserved: true,
              snapshot: snapshot
            };
          });
        });
      });
    });
  }

  function restoreRangeSnapshot(snapshot, options) {
    if (!snapshot || !snapshot.address) {
      return Promise.reject(new Error("Dữ liệu snapshot không hợp lệ để hoàn tác."));
    }

    var run = assertExcel(options);
    return run(function (context) {
      var range = null;
      var cleanAddr = snapshot.address;
      if (typeof cleanAddr === "string" && cleanAddr.indexOf("!") !== -1) {
        cleanAddr = cleanAddr.split("!")[1];
      }
      if (snapshot.sheetName && context.workbook && context.workbook.worksheets && typeof context.workbook.worksheets.getItem === "function") {
        try {
          range = context.workbook.worksheets.getItem(snapshot.sheetName).getRange(cleanAddr);
        } catch (_) {
          range = context.workbook.worksheets.getActiveWorksheet().getRange(cleanAddr);
        }
      } else if (context.workbook && context.workbook.worksheets && typeof context.workbook.worksheets.getActiveWorksheet === "function") {
        range = context.workbook.worksheets.getActiveWorksheet().getRange(cleanAddr);
      } else {
        range = context.workbook.getSelectedRange ? context.workbook.getSelectedRange() : null;
      }
      if (Array.isArray(snapshot.oldValues) && snapshot.oldValues.length > 0) {
        range.values = snapshot.oldValues;
      }
      if (Array.isArray(snapshot.oldNumberFormat) && snapshot.oldNumberFormat.length > 0) {
        range.numberFormat = snapshot.oldNumberFormat;
      }
      return context.sync().then(function () {
        return {
          success: true,
          action: "restoreRangeSnapshot",
          address: snapshot.address
        };
      });
    });
  }

  function preflightFormulaBatch(actions, options) {
    if (!Array.isArray(actions) || actions.length === 0) {
      return Promise.reject(new Error("Danh sách hành động công thức trống."));
    }

    var run = assertExcel(options);
    return run(function (context) {
      var worksheets = context.workbook.worksheets;
      if (typeof worksheets.load === "function") {
        worksheets.load(["items/name"]);
      }

      return context.sync().then(function () {
        var existingSheets = {};
        if (worksheets.items) {
          (worksheets.items || []).forEach(function (sh) {
            existingSheets[sh.name] = true;
          });
        }

        // 1. Kiểm tra sự tồn tại của sheet
        for (var i = 0; i < actions.length; i++) {
          var act = actions[i];
          if (worksheets.items && (!act.sheetName || !existingSheets[act.sheetName])) {
            throw new Error("Sheet '" + (act.sheetName || "") + "' không tìm thấy trong Workbook hiện tại.");
          }
        }

        // 2. Kiểm tra Protection và Fingerprint trên từng sheet
        var sheetMap = {};
        for (var s = 0; s < actions.length; s++) {
          var actionItem = actions[s];
          if (!sheetMap[actionItem.sheetName]) {
            var sh;
            try {
              sh = worksheets.getItem(actionItem.sheetName);
            } catch (findErr) {
              throw new Error("Sheet '" + actionItem.sheetName + "' không tìm thấy trong Workbook.");
            }
            if (!sh) {
              throw new Error("Sheet '" + actionItem.sheetName + "' không tìm thấy trong Workbook.");
            }
            if (typeof sh.load === "function") sh.load(["name"]);
            try {
              if (sh.protection && typeof sh.protection.load === "function") sh.protection.load("protected");
            } catch (_) {}
            sheetMap[actionItem.sheetName] = sh;
          }
        }

        return context.sync().then(function () {
          Object.keys(sheetMap).forEach(function (name) {
            var sh = sheetMap[name];
            try {
              if (sh.protection && sh.protection.protected) {
                throw new Error("Sheet '" + name + "' đang bị khóa bảo vệ (Protected). Hãy mở khóa sheet trước khi áp dụng công thức.");
              }
            } catch (protErr) {
              if (String(protErr.message).indexOf("khóa bảo vệ") >= 0) throw protErr;
            }
          });

          // 3. Tải range đích để kiểm tra fingerprint nếu có
          var rangeChecks = [];
          for (var a = 0; a < actions.length; a++) {
            var action = actions[a];
            var targetSheet = sheetMap[action.sheetName];

            if ((action.type === "writeFormulaPlan" || action.type === "setDataValidation") && action.targetAddress) {
              var trgRange = targetSheet.getRange(action.targetAddress);
              trgRange.load(["address", "rowCount", "columnCount", "values"]);
              rangeChecks.push({ action: action, range: trgRange, sheetName: action.sheetName });
            } else if (action.type === "insertExcelColumn") {
              var used = targetSheet.getUsedRange();
              used.load(["address", "rowCount", "columnCount", "values"]);
              rangeChecks.push({ action: action, range: used, sheetName: action.sheetName, isInsert: true });
            }
          }

          return context.sync().then(function () {
            for (var c = 0; c < rangeChecks.length; c++) {
              var item = rangeChecks[c];
              var expectedFp = item.action.fingerprint;
              if (expectedFp) {
                var firstVal = (item.range.values && item.range.values[0] && item.range.values[0][0] !== undefined) ? item.range.values[0][0] : "";
                var currentFp;
                if (item.isInsert) {
                  currentFp = [item.sheetName, item.range.address, item.range.rowCount, item.range.columnCount, String(firstVal).slice(0, 30)].join("|");
                } else {
                  currentFp = computeRangeFingerprint(item.range.address, item.range.rowCount, item.range.columnCount, firstVal);
                }

                // Nếu fingerprint không khớp
                if (expectedFp !== currentFp) {
                  throw new Error("Dữ liệu trên vùng đích đã thay đổi kể từ khi AI phân tích. Vui lòng bấm phân tích lại.");
                }
              }
            }

            return {
              success: true,
              valid: true,
              actionCount: actions.length,
              checkedSheets: Object.keys(sheetMap)
            };
          });
        });
      });
    });
  }

  function applyFormulaBatch(actions, options) {
    if (!Array.isArray(actions) || actions.length === 0) {
      return Promise.reject(new Error("Danh sách hành động công thức trống."));
    }

    var run = assertExcel(options);
    return run(function (context) {
      var worksheets = context.workbook.worksheets;
      var batchId = "pkg_" + Date.now();
      var snapshotItems = [];

      // Nhóm thao tác và nạp metadata các vùng cần ghi/chèn
      var prepList = [];
      for (var i = 0; i < actions.length; i++) {
        var act = actions[i];
        var sheet = worksheets.getItem(act.sheetName);
        if (act.type === "writeFormulaPlan") {
          var targetRange = sheet.getRange(act.targetAddress);
          targetRange.load(["address", "rowCount", "columnCount", "values", "formulas", "numberFormat"]);
          prepList.push({ action: act, sheet: sheet, targetRange: targetRange });
        } else if (act.type === "insertExcelColumn") {
          var usedRange = sheet.getUsedRange();
          usedRange.load(["address", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
          prepList.push({ action: act, sheet: sheet, usedRange: usedRange });
        } else if (act.type === "setDataValidation") {
          var valTargetRange = sheet.getRange(act.targetAddress);
          valTargetRange.load(["address", "rowCount", "columnCount", "values"]);
          if (valTargetRange.dataValidation && typeof valTargetRange.dataValidation.load === "function") {
            valTargetRange.dataValidation.load(["rule", "errorAlert", "prompt"]);
          }
          prepList.push({ action: act, sheet: sheet, targetRange: valTargetRange });
        }
      }

      return context.sync().then(function () {
        // 1. Tạo Snapshot cho từng mục trước khi ghi
        for (var p = 0; p < prepList.length; p++) {
          var prep = prepList[p];
          if (prep.action.type === "writeFormulaPlan") {
            var tr = prep.targetRange;
            snapshotItems.push({
              type: "writeFormulaPlan",
              sheetName: prep.action.sheetName,
              address: tr.address,
              rowCount: tr.rowCount,
              columnCount: tr.columnCount,
              oldValues: JSON.parse(JSON.stringify(tr.values || [])),
              oldFormulas: JSON.parse(JSON.stringify(tr.formulas || [])),
              oldNumberFormat: JSON.parse(JSON.stringify(tr.numberFormat || []))
            });
          } else if (prep.action.type === "insertExcelColumn") {
            var u = prep.usedRange;
            var insIdx = prep.action.insertIndex;
            if (typeof insIdx !== "number" || insIdx === null) {
              if (prep.action.insertAfterColumn) {
                insIdx = letterToColIndex(prep.action.insertAfterColumn) + 1;
              } else {
                insIdx = (u.columnIndex || 0) + (u.columnCount || 1);
              }
            }
            snapshotItems.push({
              type: "insertExcelColumn",
              sheetName: prep.action.sheetName,
              insertedIndex: insIdx,
              header: prep.action.header
            });
          } else if (prep.action.type === "setDataValidation") {
            var vr = prep.targetRange;
            var oldDv = vr.dataValidation;
            var oldRule = null;
            var oldPrompt = null;
            var oldErrorAlert = null;
            if (oldDv) {
              if (oldDv.rule) {
                try { oldRule = JSON.parse(JSON.stringify(oldDv.rule)); } catch (_) { oldRule = oldDv.rule; }
              }
              if (oldDv.prompt) {
                try { oldPrompt = JSON.parse(JSON.stringify(oldDv.prompt)); } catch (_) { oldPrompt = oldDv.prompt; }
              }
              if (oldDv.errorAlert) {
                try { oldErrorAlert = JSON.parse(JSON.stringify(oldDv.errorAlert)); } catch (_) { oldErrorAlert = oldDv.errorAlert; }
              }
            }
            snapshotItems.push({
              type: "setDataValidation",
              sheetName: prep.action.sheetName,
              address: vr.address || prep.action.targetAddress,
              oldRule: oldRule,
              oldPrompt: oldPrompt,
              oldErrorAlert: oldErrorAlert
            });
          }
        }

        // 2. Thực thi ghi dữ liệu và chèn cột
        var formulaTargetsToInspect = [];

        for (var e = 0; e < prepList.length; e++) {
          var item = prepList[e];
          var action = item.action;
          var sh = item.sheet;

          if (action.type === "insertExcelColumn") {
            var colIdx = snapshotItems[e].insertedIndex;
            var colToInsert = sh.getCell(0, colIdx).getEntireColumn();
            var shiftDir = (typeof Excel !== "undefined" && Excel.InsertShiftDirection) ? Excel.InsertShiftDirection.right : "Right";
            colToInsert.insert(shiftDir);

            var usedR = item.usedRange;
            var headerRow = usedR.rowIndex || 0;
            var headerCell = sh.getCell(headerRow, colIdx);
            headerCell.values = [[action.header]];

            var dataRows = Math.max(1, (usedR.rowCount || 1) - 1);
            if (dataRows > 0) {
              var dataRange = sh.getRangeByIndexes(headerRow + 1, colIdx, dataRows, 1);
              var formRaw = normalizeFormulaSeparators(action.formulasR1C1 || action.formula || "");
              if (formRaw && formRaw.charAt(0) !== "=") formRaw = "=" + formRaw;
              var isR1C1 = isR1C1Formula(formRaw);
              var formMatrix = [];
              for (var dr = 0; dr < dataRows; dr++) {
                formMatrix.push([formRaw]);
              }
              if (isR1C1) {
                dataRange.formulasR1C1 = formMatrix;
              } else {
                dataRange.formulas = formMatrix;
              }
              formulaTargetsToInspect.push(dataRange);
            }
          } else if (action.type === "writeFormulaPlan") {
            var range = item.targetRange;
            var formRaw = normalizeFormulaSeparators(action.formulasR1C1 || action.formula || "");
            if (formRaw && formRaw.charAt(0) !== "=") formRaw = "=" + formRaw;
            var isR1C1 = isR1C1Formula(formRaw);
            var mode = action.overwriteMode || "all";
            var rows = range.rowCount;
            var cols = range.columnCount;
            var oldVals = snapshotItems[e].oldValues;

            var fMatrix = [];
            for (var r = 0; r < rows; r++) {
              var rowF = [];
              for (var cl = 0; cl < cols; cl++) {
                var curVal = (oldVals[r] && oldVals[r][cl] !== undefined) ? oldVals[r][cl] : "";
                if (mode === "emptyOnly" && curVal !== null && curVal !== undefined && curVal !== "") {
                  // Giữ nguyên giá trị cũ
                  rowF.push(snapshotItems[e].oldFormulas[r] && snapshotItems[e].oldFormulas[r][cl] ? snapshotItems[e].oldFormulas[r][cl] : curVal);
                } else {
                  rowF.push(formRaw);
                }
              }
              fMatrix.push(rowF);
            }

            if (isR1C1) {
              range.formulasR1C1 = fMatrix;
            } else {
              range.formulas = fMatrix;
            }
            formulaTargetsToInspect.push(range);
          } else if (action.type === "setDataValidation") {
            var dRange = item.targetRange;
            var dv = dRange.dataValidation;
            if (dv) {
              var vType = action.validationType || "list";
              var ruleObj = {};

              if (typeof dv.clear === "function") {
                try { dv.clear(); } catch (_) {}
              }

              if (vType === "list") {
                var sourceVal = action.source || action.formula1 || "";
                ruleObj.list = {
                  source: sourceVal,
                  inCellDropDown: action.showDropdown !== false
                };
              } else if (vType === "wholeNumber" || vType === "decimal" || vType === "date" || vType === "textLength") {
                var numRule = {
                  operator: action.operator || "Between",
                  formula1: action.formula1 || action.source
                };
                if (action.formula2 !== undefined && action.formula2 !== null && action.formula2 !== "") {
                  numRule.formula2 = action.formula2;
                }
                ruleObj[vType] = numRule;
              } else if (vType === "custom") {
                ruleObj.custom = {
                  formula: action.formula1 || action.source
                };
              }

              if (Object.keys(ruleObj).length > 0) {
                dv.rule = ruleObj;
              }

              if (typeof action.allowBlank === "boolean") {
                dv.ignoreBlanks = action.allowBlank;
              }

              if (action.prompt) {
                dv.prompt = {
                  showPrompt: action.prompt.showPrompt !== false,
                  title: action.prompt.title || "",
                  message: action.prompt.message || ""
                };
              }

              if (action.errorAlert) {
                dv.errorAlert = {
                  showAlert: action.errorAlert.showAlert !== false,
                  style: action.errorAlert.style || "Stop",
                  title: action.errorAlert.title || "",
                  message: action.errorAlert.message || ""
                };
              }
            }
          }
        }

        // 3. Tính toán lại toàn bộ Workbook và quét tìm lỗi
        try {
          if (context.workbook.application && typeof context.workbook.application.calculate === "function") {
            context.workbook.application.calculate("Full");
          }
        } catch (_) {}

        formulaTargetsToInspect.forEach(function (rng) {
          rng.load(["address", "text", "values"]);
        });

        return context.sync().then(function () {
          var warnings = [];
          for (var t = 0; t < formulaTargetsToInspect.length; t++) {
            var target = formulaTargetsToInspect[t];
            var texts = target.text || [];
            var vals = target.values || [];

            for (var tr = 0; tr < texts.length; tr++) {
              for (var tc = 0; tc < texts[tr].length; tc++) {
                var cellText = String(texts[tr][tc] || "");
                var cellVal = String(vals[tr] ? vals[tr][tc] : "");
                if (CRITICAL_FORMULA_ERRORS.has(cellText) || CRITICAL_FORMULA_ERRORS.has(cellVal)) {
                  var errCode = CRITICAL_FORMULA_ERRORS.has(cellText) ? cellText : cellVal;
                  warnings.push("Vùng " + target.address + " phát sinh lỗi tính toán " + errCode + ".");
                  break;
                }
              }
              if (warnings.length > 5) break;
            }
          }

          var batchSnapshot = {
            batchId: batchId,
            timestamp: new Date().toISOString(),
            actionsApplied: actions.length,
            items: snapshotItems
          };

          return {
            success: true,
            batchId: batchId,
            appliedCount: actions.length,
            snapshot: batchSnapshot,
            warnings: warnings
          };
        });
      });
    });
  }

  function restoreFormulaBatch(batchSnapshot, options) {
    if (!batchSnapshot || typeof batchSnapshot !== "object") {
      return Promise.reject(new Error("Snapshot hoàn tác gói công thức không hợp lệ."));
    }

    var items = [];
    if (Array.isArray(batchSnapshot.items)) {
      items = batchSnapshot.items.slice();
    } else if (Array.isArray(batchSnapshot.targetSnapshots) || Array.isArray(batchSnapshot.insertedColumns)) {
      (batchSnapshot.insertedColumns || []).forEach(function (c) {
        items.push({
          type: "insertExcelColumn",
          sheetName: c.sheetName,
          insertedIndex: c.insertedIndex !== undefined ? c.insertedIndex : c.columnIndex,
          header: c.header
        });
      });
      (batchSnapshot.targetSnapshots || []).forEach(function (t) {
        items.push({
          type: "writeFormulaPlan",
          sheetName: t.sheetName,
          address: t.targetAddress || t.address,
          oldValues: t.oldValues,
          oldFormulas: t.oldFormulas,
          oldFormulasR1C1: t.oldFormulasR1C1,
          oldNumberFormat: t.oldNumberFormat
        });
      });
    }

    if (items.length === 0) {
      return Promise.reject(new Error("Snapshot hoàn tác gói công thức không hợp lệ."));
    }

    var run = assertExcel(options);
    return run(function (context) {
      var worksheets = context.workbook.worksheets;

      // Khôi phục theo thứ tự ngược lại (Reverse order)
      var reversedItems = items.slice().reverse();

      for (var i = 0; i < reversedItems.length; i++) {
        var item = reversedItems[i];
        var sheet = worksheets.getItem(item.sheetName);

        if (item.type === "insertExcelColumn") {
          // Xóa cột đã chèn
          var colToDelete = sheet.getCell(0, item.insertedIndex).getEntireColumn();
          var delShift = (typeof Excel !== "undefined" && Excel.DeleteShiftDirection) ? Excel.DeleteShiftDirection.left : "Left";
          colToDelete.delete(delShift);
        } else if (item.type === "writeFormulaPlan") {
          // Khôi phục lại công thức và giá trị cũ
          var range = sheet.getRange(item.address);
          if (item.oldFormulasR1C1 && item.oldFormulasR1C1.length) {
            range.formulasR1C1 = item.oldFormulasR1C1;
          } else if (item.oldFormulas && item.oldFormulas.length) {
            range.formulas = item.oldFormulas;
          } else if (item.oldValues && item.oldValues.length) {
            range.values = item.oldValues;
          }
          if (item.oldNumberFormat && item.oldNumberFormat.length) {
            try { range.numberFormat = item.oldNumberFormat; } catch (_) {}
          }
        } else if (item.type === "setDataValidation") {
          var valRange = sheet.getRange(item.address);
          var dv = valRange.dataValidation;
          if (dv) {
            if (item.oldRule && item.oldRule.type !== "None" && (item.oldRule.list || item.oldRule.wholeNumber || item.oldRule.decimal || item.oldRule.date || item.oldRule.textLength || item.oldRule.custom)) {
              dv.rule = item.oldRule;
              if (item.oldPrompt) dv.prompt = item.oldPrompt;
              if (item.oldErrorAlert) dv.errorAlert = item.oldErrorAlert;
            } else {
              if (typeof dv.clear === "function") {
                dv.clear();
              } else {
                dv.rule = null;
              }
            }
          }
        }
      }

      try {
        if (context.workbook.application && typeof context.workbook.application.calculate === "function") {
          context.workbook.application.calculate("Full");
        }
      } catch (_) {}

      return context.sync().then(function () {
        return {
          success: true,
          action: "restoreFormulaBatch",
          batchId: batchSnapshot.batchId,
          restoredCount: items.length
        };
      });
    });
  }

  function applyStandardFormatExcel(options, runnerOptions) {
    var run = assertExcel((runnerOptions && runnerOptions.run) ? runnerOptions : options);
    return run(function (context) {
      var workbook = context.workbook;
      var sheet;
      if (options && options.sheetName && typeof options.sheetName === "string" && options.sheetName.trim() && workbook.worksheets && typeof workbook.worksheets.getItem === "function") {
        try {
          sheet = workbook.worksheets.getItem(options.sheetName.trim());
        } catch (_) {
          return Promise.resolve({
            success: false,
            host: "Excel",
            error: "Sheet '" + options.sheetName + "' không tồn tại trong sổ tính Excel."
          });
        }
      } else {
        sheet = workbook.worksheets.getActiveWorksheet();
      }

      var targetRange;
      var scopeType = "usedRange";

      // 1. Thứ tự ưu tiên: targetAddress
      if (options && options.targetAddress && typeof options.targetAddress === "string" && options.targetAddress.trim()) {
        scopeType = "targetAddress";
        var cleanAddr = options.targetAddress.trim().replace(/\s+/g, "");
        try {
          targetRange = sheet.getRange(cleanAddr);
        } catch (rErr) {
          return Promise.resolve({
            success: false,
            host: "Excel",
            error: "Vùng targetAddress không hợp lệ: " + options.targetAddress
          });
        }
      } else if (options && options.scope === "selection") {
        // 2. scope: "selection"
        scopeType = "selection";
        if (!workbook || typeof workbook.getSelectedRange !== "function") {
          return Promise.resolve({
            success: false,
            host: "Excel",
            error: "Không tìm thấy vùng chọn (selection) hợp lệ trong Excel."
          });
        }
        targetRange = workbook.getSelectedRange();
      } else if (options && options.scope === "usedRange") {
        // 3. scope: "usedRange"
        scopeType = "usedRange";
        targetRange = sheet.getUsedRange();
      } else {
        // 4. Mặc định an toàn khi thiếu cả scope và targetAddress
        if (workbook && typeof workbook.getSelectedRange === "function") {
          try {
            var maybeSel = workbook.getSelectedRange();
            if (maybeSel) {
              scopeType = "selection";
              targetRange = maybeSel;
            }
          } catch (_) {}
        }
        if (!targetRange) {
          scopeType = "usedRange";
          targetRange = sheet.getUsedRange();
        }
      }

      targetRange.load(["address", "rowCount", "columnCount", "values", "formulas"]);

      return context.sync().then(function () {
        var rows = targetRange.rowCount || 0;
        var cols = targetRange.columnCount || 0;
        if (!rows || !cols) {
          if (scopeType === "selection") {
            return { success: false, host: "Excel", error: "Vùng chọn (selection) đang trống." };
          }
          return { success: true, host: "Excel", message: "Bảng tính trống." };
        }

        var fontName = options && options.fontName;
        var rawSize = options && options.fontSize;
        var fontSize = typeof rawSize === "number" ? rawSize : (rawSize ? parseFloat(String(rawSize).replace(/[^\d.]/g, "")) : null);
        if (fontSize !== null && (isNaN(fontSize) || fontSize <= 0)) fontSize = null;

        var cleanSpaces = Boolean(options && options.cleanSpaces === true);
        var autofit = Boolean(options && (options.autofit === true || options.autoFit === true));
        var applyBorders = Boolean(options && (options.borders === true || options.border === true));
        var formatHeader = Boolean(options && options.formatHeader === true);

        function parseColor(c) {
          if (!c || typeof c !== "string") return null;
          var low = c.trim().toLowerCase();
          if (low === "black" || low === "đen" || low === "chữ đen") return "#000000";
          if (low === "white" || low === "trắng" || low === "chữ trắng") return "#FFFFFF";
          if (low === "red" || low === "đỏ") return "#FF0000";
          if (low === "blue" || low === "xanh" || low === "xanh dương") return "#0070C0";
          if (low === "green" || low === "xanh lá") return "#00B050";
          if (low === "yellow" || low === "vàng") return "#FFFF00";
          if (/^#[0-9A-Fa-f]{3,8}$/.test(low)) return low;
          return c;
        }

        var fontColor = parseColor(options && (options.fontColor || options.color));
        var fillColor = parseColor(options && (options.fillColor || options.backgroundColor || options.bg));

        if (targetRange.format) {
          if (targetRange.format.font) {
            if (fontName) targetRange.format.font.name = fontName;
            if (fontSize) targetRange.format.font.size = fontSize;
            if (options && options.bold !== undefined) targetRange.format.font.bold = Boolean(options.bold);
            if (options && options.italic !== undefined) targetRange.format.font.italic = Boolean(options.italic);
            if (fontColor) {
              try { targetRange.format.font.color = fontColor; } catch (_) {}
            }
          }

          if (fillColor && targetRange.format.fill) {
            try { targetRange.format.fill.color = fillColor; } catch (_) {}
          }

          if (options && (options.align || options.horizontalAlignment)) {
            var hAlign = String(options.align || options.horizontalAlignment).toLowerCase();
            var excelAlign = "Left";
            if (hAlign === "center" || hAlign === "centered") excelAlign = "Center";
            else if (hAlign === "right") excelAlign = "Right";
            else if (hAlign === "justify" || hAlign === "justified") excelAlign = "Justify";
            targetRange.format.horizontalAlignment = excelAlign;
          }
        }

        if (formatHeader && rows > 0) {
          var headerRow = (typeof targetRange.getRow === "function") ? targetRange.getRow(0) : null;
          if (headerRow && headerRow.format) {
            if (headerRow.format.font) {
              headerRow.format.font.bold = true;
              if (fontSize) headerRow.format.font.size = fontSize;
              if (fontColor) {
                try { headerRow.format.font.color = fontColor; } catch (_) {}
              }
            }
            if (headerRow.format.fill) {
              try { headerRow.format.fill.color = fillColor || "#F2F4F7"; } catch (_) {}
            }
            headerRow.format.horizontalAlignment = "Center";
            headerRow.format.verticalAlignment = "Center";
            headerRow.format.wrapText = true;
          }
        }

        var cleanedCount = 0;
        var vals = targetRange.values || [];
        var forms = targetRange.formulas || [];
        var hasTextChanges = false;

        if (cleanSpaces) {
          for (var r = 0; r < rows; r++) {
            for (var c = 0; c < cols; c++) {
              var cellForm = String((forms[r] && forms[r][c]) || "");
              if (cellForm.charAt(0) === "=") continue;

              var cellVal = (vals[r] && vals[r][c] !== undefined) ? vals[r][c] : "";
              if (typeof cellVal === "string" && cellVal.length > 0) {
                var cleaned = cellVal.replace(/[\t\r\n ]+/g, " ").trim().replace(/\s+([,.:;!])/g, "$1");
                if (cleaned !== cellVal) {
                  vals[r][c] = cleaned;
                  cleanedCount++;
                  hasTextChanges = true;
                }
              }
            }
          }
          if (hasTextChanges) {
            targetRange.values = vals;
          }
        }

        if (applyBorders) {
          try {
            if (targetRange.format && targetRange.format.borders) {
              var borderStyle = (typeof Excel !== "undefined" && Excel.BorderLineStyle) ? Excel.BorderLineStyle.continuous : "Continuous";
              targetRange.format.borders.getItem("InsideHorizontal").style = borderStyle;
              targetRange.format.borders.getItem("InsideVertical").style = borderStyle;
              targetRange.format.borders.getItem("EdgeTop").style = borderStyle;
              targetRange.format.borders.getItem("EdgeBottom").style = borderStyle;
              targetRange.format.borders.getItem("EdgeLeft").style = borderStyle;
              targetRange.format.borders.getItem("EdgeRight").style = borderStyle;
            }
          } catch (_) {}
        }

        if (autofit && targetRange.format) {
          if (typeof targetRange.format.autofitColumns === "function") {
            targetRange.format.autofitColumns();
          }
          if (typeof targetRange.format.autofitRows === "function") {
            targetRange.format.autofitRows();
          }
        }

        return context.sync().then(function () {
          return {
            success: true,
            action: "standardizeFormatting",
            host: "Excel",
            scope: scopeType,
            address: targetRange.address,
            rowsFormatted: rows,
            colsFormatted: cols,
            cleanedCells: cleanedCount,
            fontApplied: fontName || null
          };
        });
      });
    });
  }

  function manageWorksheet(action, options) {
    var run = assertExcel(options);
    return run(function (context) {
      var act = action && action.actionType;
      if (act === "createSheet") {
        var sheetName = (action.sheetName || "SheetMoi").trim().replace(/[:\\/?*\[\]]/g, "_").slice(0, 31);
        var added = context.workbook.worksheets.add(sheetName);
        if (typeof added.activate === "function") added.activate();
        return context.sync().then(function () {
          return { success: true, action: "createSheet", sheetName: sheetName };
        });
      }
      if (act === "renameSheet") {
        var targetSheet = action.sheetName ? context.workbook.worksheets.getItem(action.sheetName) : context.workbook.worksheets.getActiveWorksheet();
        var newName = (action.newSheetName || action.newName || "Sheet_Moi").trim().replace(/[:\\/?*\[\]]/g, "_").slice(0, 31);
        targetSheet.name = newName;
        return context.sync().then(function () {
          return { success: true, action: "renameSheet", newName: newName };
        });
      }
      return Promise.resolve({ success: false, error: "Hành động quản lý sheet không hợp lệ: " + act });
    });
  }

  function createExcelTable(action, options) {
    var run = assertExcel(options);
    return run(function (context) {
      var sheet = action.sheetName ? context.workbook.worksheets.getItem(action.sheetName) : context.workbook.worksheets.getActiveWorksheet();
      var headers = Array.isArray(action.headers) ? action.headers : [];
      var rows = Array.isArray(action.rows) ? action.rows : [];
      var startAddr = (action.targetAddress || "A1").trim().replace(/\s+/g, "");

      var matrix = [];
      if (headers.length > 0) matrix.push(headers);
      for (var i = 0; i < rows.length; i++) {
        matrix.push(rows[i]);
      }
      if (matrix.length === 0) {
        matrix = [["Cột 1", "Cột 2"], ["", ""]];
      }

      var startCell = sheet.getRange(startAddr);
      startCell.load(["rowIndex", "columnIndex"]);

      return context.sync().then(function () {
        var startRow = startCell.rowIndex || 0;
        var startCol = startCell.columnIndex || 0;
        var numRows = matrix.length;
        var numCols = matrix[0].length;

        var targetRange = sheet.getRangeByIndexes(startRow, startCol, numRows, numCols);
        targetRange.values = matrix;

        var tableName = (action.tableName || "Bang_" + Math.random().toString(36).substring(2, 7)).replace(/[^A-Za-z0-9_]/g, "_").slice(0, 31);
        if (/^[0-9]/.test(tableName)) tableName = "T_" + tableName;

        var table = sheet.tables.add(targetRange, headers.length > 0);
        table.name = tableName;
        try { table.style = action.tableStyle || "TableStyleMedium2"; } catch (_) {}

        return context.sync().then(function () {
          return {
            success: true,
            action: "createTable",
            tableName: tableName,
            address: targetRange.address,
            rows: numRows,
            cols: numCols
          };
        });
      });
    });
  }

  var ExcelEditAdapter = {
    inspectSelectedRange: inspectSelectedRange,
    inspectRange: inspectRange,
    applyUpdateExcelRange: applyUpdateExcelRange,
    restoreRangeSnapshot: restoreRangeSnapshot,
    computeRangeFingerprint: computeRangeFingerprint,
    colIndexToLetter: colIndexToLetter,
    letterToColIndex: letterToColIndex,
    parseDateToSerial: parseDateToSerial,
    preflightFormulaBatch: preflightFormulaBatch,
    applyFormulaBatch: applyFormulaBatch,
    restoreFormulaBatch: restoreFormulaBatch,
    applyStandardFormatExcel: applyStandardFormatExcel,
    standardizeFormatting: applyStandardFormatExcel,
    manageWorksheet: manageWorksheet,
    createExcelTable: createExcelTable,
    isR1C1Formula: isR1C1Formula,
    normalizeFormulaSeparators: normalizeFormulaSeparators
  };

  OfficeTools.ExcelEditAdapter = ExcelEditAdapter;

  if (typeof module !== "undefined" && module.exports) {
    module.exports = ExcelEditAdapter;
  }
}(typeof globalThis !== "undefined" ? globalThis : this));
