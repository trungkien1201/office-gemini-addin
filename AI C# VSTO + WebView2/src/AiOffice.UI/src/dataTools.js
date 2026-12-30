(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};
  var MAX_ROWS = 5000;
  var MAX_COLUMNS = 100;
  var MAX_OCR_CELLS = 10000;

  function fail(message) {
    throw new Error(message);
  }

  function isPlainObject(value) {
    if (!value || Object.prototype.toString.call(value) !== "[object Object]") return false;
    var prototype = Object.getPrototypeOf(value);
    return prototype === Object.prototype || prototype === null;
  }

  function isBlank(value) {
    return value === null || value === undefined || (typeof value === "string" && value.trim() === "");
  }

  function cloneMatrix(matrix) {
    return matrix.map(function (row) { return row.slice(); });
  }

  function assertMatrix(matrix, label) {
    if (!Array.isArray(matrix) || matrix.length === 0) {
      fail((label || "Dữ liệu") + " phải là bảng có ít nhất một dòng.");
    }
    if (matrix.length > MAX_ROWS) fail("Bảng vượt quá " + MAX_ROWS + " dòng an toàn cho một lần xử lý.");
    var width = Array.isArray(matrix[0]) ? matrix[0].length : 0;
    if (width === 0 || width > MAX_COLUMNS) {
      fail("Bảng phải có từ 1 đến " + MAX_COLUMNS + " cột.");
    }
    matrix.forEach(function (row, index) {
      if (!Array.isArray(row) || row.length !== width) {
        fail("Dòng " + (index + 1) + " không có cùng số cột với dòng đầu tiên.");
      }
    });
    return width;
  }

  function cleanText(value) {
    if (typeof value !== "string") return value;
    return value
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, " ")
      .replace(/\s+/g, " ")
      .trim();
  }

  function padLeft(value, length) {
    var text = String(value);
    while (text.length < length) text = "0" + text;
    return text;
  }

  function normalizeHeader(value) {
    var text = cleanText(String(value === undefined || value === null ? "" : value))
      .toLocaleLowerCase("vi-VN");
    if (text.normalize) text = text.normalize("NFD");
    return text
      .replace(/[\u0300-\u036f]/g, "")
      .replace(/đ/g, "d")
      .replace(/[^a-z0-9]+/g, " ")
      .trim();
  }

  function titleCaseVietnamese(value) {
    var text = cleanText(value);
    if (!text) return text;
    return text.split(" ").map(function (word) {
      if (!word) return word;
      return word.charAt(0).toLocaleUpperCase("vi-VN") + word.slice(1).toLocaleLowerCase("vi-VN");
    }).join(" ");
  }

  function isFormula(formula) {
    return typeof formula === "string" && formula.trim().charAt(0) === "=";
  }

  function matrixFormulaAt(formulas, row, column) {
    return !!(formulas && formulas[row] && isFormula(formulas[row][column]));
  }

  function formatDate(year, month, day) {
    var parsed = new Date(Date.UTC(year, month - 1, day));
    if (parsed.getUTCFullYear() !== year || parsed.getUTCMonth() !== month - 1 || parsed.getUTCDate() !== day) {
      return null;
    }
    return padLeft(year, 4) + "-" + padLeft(month, 2) + "-" + padLeft(day, 2);
  }

  function normalizeDate(value) {
    if (typeof value === "number" && isFinite(value)) return value;
    if (typeof value !== "string") return null;
    var text = cleanText(value);
    var match = text.match(/^(\d{4})[.\/-](\d{1,2})[.\/-](\d{1,2})$/);
    if (match) return formatDate(Number(match[1]), Number(match[2]), Number(match[3]));
    match = text.match(/^(\d{1,2})[.\/-](\d{1,2})[.\/-](\d{2}|\d{4})$/);
    if (!match) return null;
    var year = Number(match[3]);
    if (year < 100) year += year >= 50 ? 1900 : 2000;
    return formatDate(year, Number(match[2]), Number(match[1]));
  }

  function normalizeVietnamPhone(value) {
    if (typeof value !== "string" && typeof value !== "number") return null;
    var original = cleanText(String(value));
    if (!original) return null;
    var digits = original.replace(/[\s().-]/g, "");
    if (!/^\+?\d+$/.test(digits)) return null;
    digits = digits.replace(/^\+/, "");
    if (digits.indexOf("0084") === 0) digits = "0" + digits.slice(4);
    else if (digits.indexOf("84") === 0) digits = "0" + digits.slice(2);
    else if (digits.length === 9 && /^[35789]/.test(digits)) digits = "0" + digits;
    if (!/^0\d{9,10}$/.test(digits)) return null;
    return digits;
  }

  function splitFullName(value) {
    var normalized = titleCaseVietnamese(value);
    if (!normalized) return { familyAndMiddle: "", givenName: "" };
    var words = normalized.split(" ");
    return {
      familyAndMiddle: words.length > 1 ? words.slice(0, -1).join(" ") : "",
      givenName: words[words.length - 1]
    };
  }

  function buildHeaderIndex(headers) {
    var result = Object.create(null);
    headers.forEach(function (header, index) {
      var key = normalizeHeader(header);
      if (key && result[key] === undefined) result[key] = index;
    });
    return result;
  }

  function findFirstColumn(headers, predicate) {
    for (var index = 0; index < headers.length; index += 1) {
      if (predicate(normalizeHeader(headers[index]), index)) return index;
    }
    return -1;
  }

  function isNameHeader(header) {
    return /^(ho va ten|ho ten|ten khach hang|ten nhan vien|nhan vien|full name|customer name)$/.test(header);
  }

  function isFamilyHeader(header) {
    return /^(ho va ten dem|ho dem|ho va chu dem|family name|last name)$/.test(header);
  }

  function isGivenHeader(header) {
    return /^(ten|ten rieng|given name|first name)$/.test(header);
  }

  function isPhoneHeader(header) {
    return /(dien thoai|so dien thoai|sdt|phone|mobile|tel)/.test(header);
  }

  function isDateHeader(header) {
    return /(ngay|date|ngay sinh|han|thang)/.test(header);
  }

  function resolveColumnReferences(headers, references) {
    if (!references) return null;
    var index = buildHeaderIndex(headers);
    var resolved = [];
    (Array.isArray(references) ? references : [references]).forEach(function (reference) {
      var column = typeof reference === "number" ? reference : index[normalizeHeader(reference)];
      if (typeof column === "number" && column >= 0 && column < headers.length && resolved.indexOf(column) < 0) {
        resolved.push(column);
      }
    });
    return resolved;
  }

  function uniqueByValue(values) {
    var result = [];
    values.forEach(function (value) {
      if (result.indexOf(value) < 0) result.push(value);
    });
    return result;
  }

  function getFillDefault(headers, column, fillDefaults) {
    if (!fillDefaults || !isPlainObject(fillDefaults)) return undefined;
    var rawHeader = String(headers[column]);
    if (Object.prototype.hasOwnProperty.call(fillDefaults, rawHeader)) return fillDefaults[rawHeader];
    var wanted = normalizeHeader(rawHeader);
    var keys = Object.keys(fillDefaults);
    for (var index = 0; index < keys.length; index += 1) {
      if (normalizeHeader(keys[index]) === wanted) return fillDefaults[keys[index]];
    }
    return undefined;
  }

  function stableDigest(value) {
    var source = JSON.stringify(value);
    var hash = 2166136261;
    for (var index = 0; index < source.length; index += 1) {
      hash ^= source.charCodeAt(index);
      hash += (hash << 1) + (hash << 4) + (hash << 7) + (hash << 8) + (hash << 24);
    }
    return padLeft((hash >>> 0).toString(16), 8);
  }

  function safeOcrValue(value) {
    if (value === null || value === undefined || typeof value === "boolean") return value;
    if (typeof value === "number") {
      if (!isFinite(value)) fail("OCR chứa số không hợp lệ.");
      return value;
    }
    if (typeof value !== "string") fail("OCR chỉ được chứa văn bản, số, true/false hoặc ô trống.");
    // Excel interprets these prefixes as formulas. An apostrophe preserves the visible text.
    return /^[\t\r\n ]*[=+\-@]/.test(value) ? "'" + value : value;
  }

  function findJsonText(text) {
    var trimmed = text.trim();
    var fence = trimmed.match(/^```(?:json)?\s*([\s\S]*?)\s*```$/i);
    if (fence) return fence[1];
    return trimmed;
  }

  function parseOcrPayload(payload) {
    var parsed = payload;
    if (typeof payload === "string") {
      try {
        parsed = JSON.parse(findJsonText(payload));
      } catch (error) {
        fail("Kết quả OCR phải là JSON hợp lệ theo mẫu { headers: [...], rows: [[...]] }. Không ghi TSV trực tiếp vào Excel.");
      }
    }
    if (isPlainObject(parsed) && typeof parsed.text === "string" && !parsed.headers && !parsed.rows) {
      return parseOcrPayload(parsed.text);
    }
    if (!isPlainObject(parsed)) fail("Kết quả OCR phải là một đối tượng JSON.");
    var table = isPlainObject(parsed.table) ? parsed.table : parsed;
    var headers = table.headers || table.columns;
    var rows = table.rows || table.data || table.items;
    if (!Array.isArray(headers) || !Array.isArray(rows)) {
      fail("OCR thiếu mảng headers và rows.");
    }
    if (headers.length === 0 || headers.length > MAX_COLUMNS || rows.length > MAX_ROWS) {
      fail("Kích thước bảng OCR vượt giới hạn an toàn.");
    }
    var safeHeaders = headers.map(function (value) {
      if (isBlank(value)) fail("Tiêu đề cột OCR không được để trống.");
      return safeOcrValue(String(value));
    });
    var safeRows = rows.map(function (row, rowIndex) {
      if (!Array.isArray(row) || row.length !== safeHeaders.length) {
        fail("Dòng OCR " + (rowIndex + 1) + " không khớp số cột tiêu đề.");
      }
      return row.map(safeOcrValue);
    });
    if ((safeRows.length + 1) * safeHeaders.length > MAX_OCR_CELLS) {
      fail("Bảng OCR vượt quá " + MAX_OCR_CELLS + " ô cho một lần ghi.");
    }
    var confidence = Number(parsed.confidence === undefined ? table.confidence : parsed.confidence);
    return {
      kind: typeof parsed.kind === "string" ? parsed.kind : "table",
      headers: safeHeaders,
      rows: safeRows,
      values: [safeHeaders].concat(safeRows),
      confidence: isFinite(confidence) && confidence >= 0 && confidence <= 1 ? confidence : null,
      warnings: uniqueByValue((Array.isArray(parsed.warnings) ? parsed.warnings : []).map(function (warning) {
        return cleanText(String(warning));
      }).filter(Boolean)),
      sourceFingerprint: stableDigest({ headers: safeHeaders, rows: safeRows })
    };
  }

  function normalizeOcrPayload(rawPayload) {
    if (!rawPayload) return { headers: ["Thông tin / Mục", "Chi tiết / Nội dung"], rows: [["", ""]] };
    var parsed = rawPayload;
    if (typeof rawPayload === "string") {
      try {
        parsed = JSON.parse(findJsonText(rawPayload));
      } catch (_) {
        var trimmed = rawPayload.trim();
        var fBrace = trimmed.indexOf("{");
        var lBrace = trimmed.lastIndexOf("}");
        if (fBrace !== -1 && lBrace > fBrace) {
          try { parsed = JSON.parse(trimmed.substring(fBrace, lBrace + 1)); } catch (_) {}
        }
        if (!parsed || typeof parsed !== "object") {
          var fBrack = trimmed.indexOf("[");
          var lBrack = trimmed.lastIndexOf("]");
          if (fBrack !== -1 && lBrack > fBrack) {
            try { parsed = JSON.parse(trimmed.substring(fBrack, lBrack + 1)); } catch (_) {}
          }
        }
      }
    }
    if (!parsed || typeof parsed !== "object") {
      parsed = { headers: ["Thông tin"], rows: [[String(rawPayload || "")]] };
    }

    var data = parsed;
    if (data.document && (data.document.headers || data.document.rows)) data = data.document;
    else if (data.table && (data.table.headers || data.table.rows)) data = data.table;
    else if (data.data && (data.data.headers || data.data.rows)) data = data.data;

    var headers = [];
    var rows = [];

    if (Array.isArray(data)) {
      if (data.length > 0 && typeof data[0] === "object" && !Array.isArray(data[0])) {
        var keyMap = {};
        data.forEach(function (obj) {
          if (obj && typeof obj === "object") {
            Object.keys(obj).forEach(function (k) { keyMap[k] = true; });
          }
        });
        headers = Object.keys(keyMap);
        rows = data.map(function (obj) {
          return headers.map(function (k) { return obj && obj[k] !== undefined ? String(obj[k]) : ""; });
        });
      } else if (data.length > 0 && Array.isArray(data[0])) {
        headers = data[0].map(function (c, i) { return String(c || ("Cột " + (i + 1))); });
        rows = data.slice(1);
      }
    } else if (typeof data === "object") {
      headers = Array.isArray(data.headers) ? data.headers : (Array.isArray(data.columns) ? data.columns : []);
      rows = Array.isArray(data.rows) ? data.rows : (Array.isArray(data.items) ? data.items : (Array.isArray(data.data) ? data.data : []));
    }

    if (!headers.length && rows.length && Array.isArray(rows[0])) {
      var maxCols = 0;
      rows.forEach(function (r) { if (Array.isArray(r) && r.length > maxCols) maxCols = r.length; });
      for (var i = 0; i < maxCols; i++) headers.push("Cột " + (i + 1));
    }

    headers = headers.map(function (h, idx) {
      var s = String(h || "").trim();
      return s || ("Cột " + (idx + 1));
    });

    if (headers.length === 0) {
      headers = ["Thông tin / Mục", "Chi tiết / Nội dung"];
    }

    var targetColCount = headers.length;
    rows.forEach(function (r) {
      if (Array.isArray(r) && r.length > targetColCount) targetColCount = r.length;
    });

    while (headers.length < targetColCount) {
      headers.push("Cột " + (headers.length + 1));
    }

    var normalizedRows = [];
    rows.forEach(function (r) {
      if (Array.isArray(r)) {
        var newRow = [];
        for (var c = 0; c < headers.length; c++) {
          var val = r[c];
          newRow.push(val !== undefined && val !== null ? String(val) : "");
        }
        normalizedRows.push(newRow);
      } else if (r !== undefined && r !== null && typeof r === "object") {
        normalizedRows.push(headers.map(function (h) { return r[h] !== undefined ? String(r[h]) : ""; }));
      } else if (typeof r === "string") {
        var parts = r.split(/\s*[:|;\t]\s*/);
        var padded = [];
        for (var sc = 0; sc < headers.length; sc++) {
          padded.push(parts[sc] || "");
        }
        normalizedRows.push(padded);
      }
    });

    if (normalizedRows.length === 0) {
      normalizedRows.push(headers.map(function () { return ""; }));
    }

    return {
      kind: typeof data.kind === "string" ? data.kind : "document",
      headers: headers,
      rows: normalizedRows,
      values: [headers].concat(normalizedRows),
      confidence: typeof data.confidence === "number" ? data.confidence : 0.95,
      warnings: Array.isArray(data.warnings) ? data.warnings : []
    };
  }

  function mergeOcrPayloads(payloadList) {
    if (!Array.isArray(payloadList) || payloadList.length === 0) {
      return { headers: ["Thông tin / Mục", "Chi tiết / Nội dung"], rows: [["", ""]], values: [["Thông tin / Mục", "Chi tiết / Nội dung"], ["", ""]] };
    }
    if (payloadList.length === 1) return payloadList[0];

    var headerMap = {};
    var headers = [];
    var hasMultiple = payloadList.length > 1;
    var hasSourceFile = payloadList.some(function (p) { return !!p.sourceFile; });

    if (hasMultiple && hasSourceFile) {
      headers.push("Tệp nguồn");
      headerMap["Tệp nguồn"] = 0;
    }

    payloadList.forEach(function (payload) {
      (payload.headers || []).forEach(function (h) {
        var name = String(h || "").trim();
        if (name && headerMap[name] === undefined) {
          headerMap[name] = headers.length;
          headers.push(name);
        }
      });
    });

    if (headers.length === 0) headers = ["Thông tin / Mục", "Chi tiết / Nội dung"];

    var allRows = [];
    payloadList.forEach(function (payload) {
      var src = payload.sourceFile || "";
      var pHeaders = payload.headers || [];
      var pRows = payload.rows || [];
      pRows.forEach(function (row) {
        var newRow = new Array(headers.length).fill("");
        if (hasMultiple && hasSourceFile) newRow[0] = src;
        for (var c = 0; c < pHeaders.length; c++) {
          var hName = String(pHeaders[c] || "").trim();
          var targetIdx = headerMap[hName];
          if (targetIdx !== undefined) {
            newRow[targetIdx] = row[c] !== undefined && row[c] !== null ? String(row[c]) : "";
          }
        }
        allRows.push(newRow);
      });
    });

    if (allRows.length === 0) {
      allRows.push(headers.map(function () { return ""; }));
    }

    return {
      kind: "document",
      headers: headers,
      rows: allRows,
      values: [headers].concat(allRows),
      confidence: 0.95,
      warnings: []
    };
  }

  function parseNumber(value) {
    if (typeof value === "number") return isFinite(value) ? value : null;
    if (typeof value !== "string") return null;
    var text = cleanText(value).replace(/\s/g, "");
    if (!text || /^[+\-]?\d{9,11}$/.test(text)) return null;
    if (/^[+\-]?\d{1,3}(\.\d{3})+(,\d+)?$/.test(text)) text = text.replace(/\./g, "").replace(",", ".");
    else if (/^[+\-]?\d{1,3}(,\d{3})+(\.\d+)?$/.test(text)) text = text.replace(/,/g, "");
    else if (/^[+\-]?\d+,\d+$/.test(text)) text = text.replace(",", ".");
    if (!/^[+\-]?(?:\d+(?:\.\d+)?|\.\d+)$/.test(text)) return null;
    var parsed = Number(text);
    return isFinite(parsed) ? parsed : null;
  }

  function percentile(sorted, fraction) {
    if (!sorted.length) return null;
    var position = (sorted.length - 1) * fraction;
    var lower = Math.floor(position);
    var upper = Math.ceil(position);
    if (lower === upper) return sorted[lower];
    return sorted[lower] + (sorted[upper] - sorted[lower]) * (position - lower);
  }

  function calculateTrend(numbers) {
    if (numbers.length < 2) return null;
    var n = numbers.length;
    var sumX = 0;
    var sumY = 0;
    var sumXY = 0;
    var sumXX = 0;
    numbers.forEach(function (value, index) {
      sumX += index;
      sumY += value;
      sumXY += index * value;
      sumXX += index * index;
    });
    var denominator = n * sumXX - sumX * sumX;
    var slope = denominator === 0 ? 0 : (n * sumXY - sumX * sumY) / denominator;
    var changePercent = numbers[0] === 0 ? null : ((numbers[n - 1] - numbers[0]) / Math.abs(numbers[0])) * 100;
    return { slope: slope, changePercent: changePercent };
  }

  function analyzeTable(values, options) {
    options = options || {};
    var width = assertMatrix(values, "Dữ liệu phân tích");
    var hasHeader = options.hasHeader !== false;
    var headers = hasHeader ? values[0].map(function (value, index) {
      var text = cleanText(String(value === undefined || value === null ? "" : value));
      return text || ("Cột " + (index + 1));
    }) : Array.apply(null, Array(width)).map(function (_, index) { return "Cột " + (index + 1); });
    var firstDataRow = hasHeader ? 1 : 0;
    var dataRows = values.slice(firstDataRow);
    var numericMetrics = [];
    var anomalies = [];
    var dateColumn = findFirstColumn(headers, isDateHeader);
    var categoryColumn = dateColumn >= 0 ? dateColumn : -1;

    for (var column = 0; column < width; column += 1) {
      var headerKey = normalizeHeader(headers[column]);
      if (isPhoneHeader(headerKey) || isDateHeader(headerKey)) continue;
      var points = [];
      dataRows.forEach(function (row, rowIndex) {
        var number = parseNumber(row[column]);
        if (number !== null) points.push({ value: number, row: rowIndex + firstDataRow });
      });
      if (points.length < 2 || points.length / Math.max(dataRows.length, 1) < 0.6) continue;
      if (categoryColumn < 0) categoryColumn = column === 0 && width > 1 ? 1 : 0;
      var numbers = points.map(function (point) { return point.value; });
      var sorted = numbers.slice().sort(function (a, b) { return a - b; });
      var sum = numbers.reduce(function (total, value) { return total + value; }, 0);
      var average = sum / numbers.length;
      var variance = numbers.reduce(function (total, value) { return total + Math.pow(value - average, 2); }, 0) / numbers.length;
      var standardDeviation = Math.sqrt(variance);
      var q1 = percentile(sorted, 0.25);
      var q3 = percentile(sorted, 0.75);
      var iqr = q3 - q1;
      var lower = q1 - 1.5 * iqr;
      var upper = q3 + 1.5 * iqr;
      var median = percentile(sorted, 0.5);
      var deviations = numbers.map(function (value) { return Math.abs(value - median); }).sort(function (a, b) { return a - b; });
      var mad = percentile(deviations, 0.5);
      points.forEach(function (point) {
        var isIqrOutlier = iqr > 0 && (point.value < lower || point.value > upper);
        var zScore = standardDeviation === 0 ? 0 : Math.abs((point.value - average) / standardDeviation);
        var modifiedZScore = mad === 0 ? (point.value === median ? 0 : Infinity) : 0.6745 * Math.abs(point.value - median) / mad;
        var isMadOutlier = numbers.length >= 3 && modifiedZScore >= 3.5;
        if (isIqrOutlier || isMadOutlier || (numbers.length >= 8 && zScore >= 3)) {
          anomalies.push({
            row: point.row,
            column: column,
            header: headers[column],
            value: point.value,
            method: isIqrOutlier ? "IQR" : (isMadOutlier ? "MAD" : "Z-score"),
            score: isIqrOutlier ? null : (isMadOutlier ? (isFinite(modifiedZScore) ? Number(modifiedZScore.toFixed(2)) : null) : Number(zScore.toFixed(2)))
          });
        }
      });
      numericMetrics.push({
        column: column,
        header: headers[column],
        count: numbers.length,
        sum: sum,
        average: average,
        minimum: sorted[0],
        maximum: sorted[sorted.length - 1],
        median: percentile(sorted, 0.5),
        trend: calculateTrend(numbers)
      });
    }

    if (categoryColumn >= 0 && numericMetrics.some(function (metric) { return metric.column === categoryColumn; })) {
      categoryColumn = findFirstColumn(headers, function (_, index) {
        return !numericMetrics.some(function (metric) { return metric.column === index; });
      });
    }
    var seriesColumns = numericMetrics.slice(0, 3).map(function (metric) { return metric.column; });
    var useLine = dateColumn >= 0;
    var usePie = !useLine && seriesColumns.length === 1 && dataRows.length > 0 && dataRows.length <= 8;
    var chartType = useLine ? "line" : (usePie ? "pie" : "columnClustered");
    var findings = numericMetrics.slice(0, 3).map(function (metric) {
      if (!metric.trend || metric.trend.changePercent === null) {
        return metric.header + ": trung bình " + Number(metric.average.toFixed(2)) + ".";
      }
      var direction = metric.trend.slope > 0 ? "tăng" : (metric.trend.slope < 0 ? "giảm" : "ổn định");
      return metric.header + ": xu hướng " + direction + " (" + Number(metric.trend.changePercent.toFixed(2)) + "%).";
    });
    if (anomalies.length) findings.push("Phát hiện " + anomalies.length + " điểm cần rà soát.");
    if (!findings.length) findings.push("Chưa có đủ dữ liệu số hợp lệ để kết luận xu hướng.");

    return {
      headers: headers,
      rowCount: dataRows.length,
      numericMetrics: numericMetrics,
      anomalies: anomalies.slice(0, 100),
      findings: findings.slice(0, 3),
      chart: seriesColumns.length ? {
        type: chartType,
        categoryColumn: categoryColumn >= 0 ? categoryColumn : null,
        seriesColumns: seriesColumns,
        title: "Phân tích " + seriesColumns.map(function (column) { return headers[column]; }).join(", ")
      } : null,
      sourceFingerprint: stableDigest({ values: values })
    };
  }

  function cleanTable(values, formulas, options) {
    options = options || {};
    if (options.removeDuplicates !== undefined && options.dedupe === undefined) {
      options.dedupe = options.removeDuplicates;
    }
    var width = assertMatrix(values, "Dữ liệu làm sạch");
    if (formulas) {
      assertMatrix(formulas, "Công thức");
      if (formulas.length !== values.length || formulas[0].length !== width) {
        fail("Kích thước ma trận công thức không khớp dữ liệu.");
      }
    }
    var hasHeader = options.hasHeader !== false;
    var headerRows = hasHeader ? 1 : 0;
    var result = cloneMatrix(values);
    var headers = hasHeader ? result[0].map(function (header, index) {
      var cleaned = cleanText(String(header === undefined || header === null ? "" : header));
      return cleaned || ("Cột " + (index + 1));
    }) : Array.apply(null, Array(width)).map(function (_, index) { return "Cột " + (index + 1); });
    if (hasHeader) result[0] = headers.slice();
    var warnings = [];
    var nameColumn = options.nameColumn === undefined
      ? findFirstColumn(headers, isNameHeader)
      : (resolveColumnReferences(headers, options.nameColumn) || [-1])[0];
    var phoneColumns = options.phoneColumns === undefined
      ? headers.map(function (header, index) { return isPhoneHeader(normalizeHeader(header)) ? index : -1; }).filter(function (index) { return index >= 0; })
      : (resolveColumnReferences(headers, options.phoneColumns) || []);
    var dateColumns = options.dateColumns === undefined
      ? headers.map(function (header, index) { return isDateHeader(normalizeHeader(header)) ? index : -1; }).filter(function (index) { return index >= 0; })
      : (resolveColumnReferences(headers, options.dateColumns) || []);
    var skipFormulaCells = [];

    for (var row = headerRows; row < result.length; row += 1) {
      for (var column = 0; column < result[row].length; column += 1) {
        if (matrixFormulaAt(formulas, row, column)) {
          skipFormulaCells.push({ row: row, column: column });
          continue;
        }
        var before = result[row][column];
        var after = typeof before === "string" ? cleanText(before) : before;
        if (column === nameColumn && typeof after === "string" && after && options.titleCaseNames !== false) {
          after = titleCaseVietnamese(after);
        }
        if (phoneColumns.indexOf(column) >= 0 && options.normalizePhones !== false && !isBlank(after)) {
          var phone = normalizeVietnamPhone(after);
          if (phone) after = phone;
          else warnings.push("Không chuẩn hóa được số điện thoại ở dòng " + (row + 1) + ".");
        }
        if (dateColumns.indexOf(column) >= 0 && options.normalizeDates !== false && !isBlank(after)) {
          var date = normalizeDate(after);
          if (date !== null) after = date;
          else warnings.push("Không chuẩn hóa được ngày ở dòng " + (row + 1) + ".");
        }
        result[row][column] = after;
      }
    }

    var addedColumns = [];
    if (hasHeader && nameColumn >= 0 && options.splitNames !== false) {
      var familyColumn = findFirstColumn(headers, isFamilyHeader);
      var givenColumn = findFirstColumn(headers, isGivenHeader);
      if (familyColumn < 0) {
        familyColumn = headers.length;
        headers.push("Họ và tên đệm");
        addedColumns.push({ index: familyColumn, header: "Họ và tên đệm" });
        result.forEach(function (line) { line.push(""); });
      }
      if (givenColumn < 0) {
        givenColumn = headers.length;
        headers.push("Tên");
        addedColumns.push({ index: givenColumn, header: "Tên" });
        result.forEach(function (line) { line.push(""); });
      }
      result[0] = headers.slice();
      for (row = headerRows; row < result.length; row += 1) {
        if (!isBlank(result[row][nameColumn])) {
          var names = splitFullName(result[row][nameColumn]);
          if (isBlank(result[row][familyColumn])) result[row][familyColumn] = names.familyAndMiddle;
          if (isBlank(result[row][givenColumn])) result[row][givenColumn] = names.givenName;
        }
      }
    }

    var filledCells = [];
    if (options.fillMissing !== false) {
      for (row = headerRows; row < result.length; row += 1) {
        for (column = 0; column < headers.length; column += 1) {
          if (matrixFormulaAt(formulas, row, column) || !isBlank(result[row][column])) continue;
          var fillValue = getFillDefault(headers, column, options.fillDefaults);
          if (fillValue !== undefined && fillValue !== null) {
            result[row][column] = cleanText(String(fillValue));
            filledCells.push({ row: row, column: column, strategy: "explicit-default" });
            continue;
          }
          // This intentionally fills only an unambiguous one-row gap, never a formula cell.
          var previous = row > headerRows ? result[row - 1][column] : null;
          var next = row < result.length - 1 ? result[row + 1][column] : null;
          if (!matrixFormulaAt(formulas, row - 1, column) && !matrixFormulaAt(formulas, row + 1, column) &&
              !isBlank(previous) && previous === next) {
            result[row][column] = previous;
            filledCells.push({ row: row, column: column, strategy: "matching-neighbors" });
          }
        }
      }
    }

    var sourceRows = result.map(function (_, index) { return index; });
    var removedRows = [];
    if (options.dedupe !== false && result.length > headerRows) {
      var dedupeColumns = resolveColumnReferences(headers, options.dedupeColumns);
      if (!dedupeColumns || !dedupeColumns.length) {
        dedupeColumns = Array.apply(null, Array(headers.length)).map(function (_, index) { return index; });
      }
      var seen = Object.create(null);
      var deduplicated = result.slice(0, headerRows);
      var deduplicatedSourceRows = sourceRows.slice(0, headerRows);
      for (row = headerRows; row < result.length; row += 1) {
        var keyValues = dedupeColumns.map(function (index) { return cleanText(String(result[row][index] === undefined || result[row][index] === null ? "" : result[row][index])); });
        if (keyValues.every(function (value) { return value === ""; })) {
          deduplicated.push(result[row]);
          deduplicatedSourceRows.push(sourceRows[row]);
          continue;
        }
        var key = JSON.stringify(keyValues);
        if (seen[key]) {
          removedRows.push(sourceRows[row]);
        } else {
          seen[key] = true;
          deduplicated.push(result[row]);
          deduplicatedSourceRows.push(sourceRows[row]);
        }
      }
      result = deduplicated;
      sourceRows = deduplicatedSourceRows;
    }

    var cellChanges = [];
    var comparableRows = Math.min(values.length, result.length);
    var comparableColumns = Math.min(width, result[0].length);
    for (row = 0; row < comparableRows; row += 1) {
      for (column = 0; column < comparableColumns; column += 1) {
        if (!matrixFormulaAt(formulas, row, column) && values[row][column] !== result[row][column]) {
          cellChanges.push({ row: row, column: column, before: values[row][column], after: result[row][column] });
        }
      }
    }
    if (removedRows.length) warnings.push("Đã đánh dấu " + removedRows.length + " dòng trùng để xóa sau khi xác nhận.");
    if (addedColumns.length) warnings.push("Sẽ thêm " + addedColumns.length + " cột tách họ tên; vùng liền kề phải trống.");
    if (filledCells.length) warnings.push("Đã điền " + filledCells.length + " ô trống khi hai ô liền kề trong cùng cột có cùng giá trị.");

    return {
      headers: headers,
      values: result,
      sourceRows: sourceRows,
      sourceFingerprint: stableDigest({ values: values, formulas: formulas || null }),
      cellChanges: cellChanges,
      filledCells: filledCells,
      skippedFormulaCells: skipFormulaCells,
      removedRows: removedRows,
      addedColumns: addedColumns,
      structuralChange: removedRows.length > 0 || addedColumns.length > 0,
      phoneColumns: phoneColumns,
      dateColumns: dateColumns,
      warnings: uniqueByValue(warnings),
      summary: {
        inputRows: values.length - headerRows,
        outputRows: result.length - headerRows,
        changedCells: cellChanges.length,
        duplicateRows: removedRows.length,
        addedColumns: addedColumns.length,
        filledCells: filledCells.length,
        skippedFormulaCells: skipFormulaCells.length
      }
    };
  }

  var api = {
    MAX_OCR_CELLS: MAX_OCR_CELLS,
    cleanTable: cleanTable,
    analyzeTable: analyzeTable,
    parseOcrPayload: parseOcrPayload,
    normalizeOcrPayload: normalizeOcrPayload,
    mergeOcrPayloads: mergeOcrPayloads,
    normalizeVietnamPhone: normalizeVietnamPhone,
    normalizeDate: normalizeDate,
    splitFullName: splitFullName,
    safeOcrValue: safeOcrValue,
    fingerprint: stableDigest,
    assertMatrix: assertMatrix,
    cleanText: cleanText
  };

  OfficeTools.DataTools = api;
  if (typeof module !== "undefined" && module.exports) module.exports = api;
})(typeof globalThis !== "undefined" ? globalThis : this);
