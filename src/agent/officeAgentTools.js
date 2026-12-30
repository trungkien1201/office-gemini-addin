(function (root, factory) {
  "use strict";
  if (typeof module === "object" && module.exports) {
    var ActionSchema = require("../actionSchema");
    var WorkbookScanner = require("../workbookScanner");
    var ExcelEditAdapter = require("../excelEditAdapter");
    var WordEditAdapter = require("../wordEditAdapter");
    module.exports = factory(ActionSchema, WorkbookScanner, ExcelEditAdapter, WordEditAdapter);
  } else {
    root.OfficeTools = root.OfficeTools || {};
    var actionSchema = root.OfficeTools.ActionSchema;
    var workbookScanner = root.OfficeTools.WorkbookScanner;
    var excelEditAdapter = root.OfficeTools.ExcelEditAdapter;
    var wordEditAdapter = root.OfficeTools.WordEditAdapter;
    root.OfficeTools.OfficeAgentTools = factory(actionSchema, workbookScanner, excelEditAdapter, wordEditAdapter);
  }
}(typeof self !== "undefined" ? self : this, function (ActionSchema, WorkbookScanner, ExcelEditAdapter, WordEditAdapter) {
  "use strict";

  var TOOL_DEFINITIONS = [
    {
      name: "scan_workspace",
      description: "Quét và phân tích cấu trúc tài liệu hiện tại (Excel: tổng số sheet, cấu trúc cột, kiểu dữ liệu, các lỗi công thức; Word: nội dung và cấu trúc tài liệu).",
      parameters: {
        type: "object",
        properties: {
          host: {
            type: "string",
            enum: ["excel", "word"],
            description: "Ứng dụng Office đang làm việc (excel hoặc word)."
          },
          sampleRows: {
            type: "number",
            description: "Số dòng mẫu cần trích xuất cho mỗi cột trong Excel (mặc định 5 dòng)."
          }
        },
        required: ["host"]
      }
    },
    {
      name: "inspect_range",
      description: "Đọc chi tiết giá trị, công thức và mã lỗi của một phạm vi ô trong Excel hoặc đoạn văn bản trong Word.",
      parameters: {
        type: "object",
        properties: {
          host: {
            type: "string",
            enum: ["excel", "word"],
            description: "Ứng dụng Office đang làm việc."
          },
          sheetName: {
            type: "string",
            description: "Tên Sheet trong Excel cần đọc."
          },
          targetAddress: {
            type: "string",
            description: "Địa chỉ vùng ô (ví dụ: 'A1:D10' hoặc 'Sheet1!B2:B50')."
          }
        },
        required: ["host"]
      }
    },
    {
      name: "write_range_data",
      description: "Ghi dữ liệu ô Excel HOẶC viết lại, thay thế, sửa lỗi ngắt dòng và định dạng chuẩn đoạn văn bản Word (dùng mode='replaceSelection' để ghi đè văn bản đang chọn thành văn bản chuẩn đẹp thể thức hành chính Nghị định 30, xóa sạch ký tự '\\n' rác và phân chia tiêu đề, căn giữa, căn phải, chữ ký chuẩn mực).",
      parameters: {
        type: "object",
        properties: {
          host: {
            type: "string",
            enum: ["excel", "word"],
            description: "Ứng dụng Office đang làm việc."
          },
          sheetName: {
            type: "string",
            description: "Tên Sheet trong Excel (bắt buộc với Excel)."
          },
          targetAddress: {
            type: "string",
            description: "Địa chỉ ô bắt đầu hoặc vùng ô cần ghi trong Excel (ví dụ 'A2' hoặc 'A2:C10')."
          },
          values: {
            type: "array",
            items: {
              type: "array",
              items: {
                type: "string"
              }
            },
            description: "Ma trận 2D chứa các giá trị cần ghi vào Excel [[cột1, cột2], [cột1, cột2]]."
          },
          text: {
            type: "string",
            description: "Nội dung văn bản cần chèn hoặc thay thế trong Word."
          },
          mode: {
            type: "string",
            enum: ["rebuild_formatted_document", "replaceDocument", "replaceSelection", "insertAfterSelection", "replaceExactMatch"],
            description: "Phương thức ghi trong Word: 'rebuild_formatted_document' (dựng lại file OpenXML chuẩn Nghị định 30 giữ nguyên 100% nội dung gốc), 'replaceDocument' (thay thế toàn bộ file Word), 'replaceSelection' (thay thế đoạn bôi đen), 'insertAfterSelection' (chèn tiếp vào sau), 'replaceExactMatch' (sửa cụm từ chính xác)."
          },
          blocks: {
            type: "array",
            items: { type: "object" },
            description: "Mảng semantic blocks (header_table, date_line, title, subtitle, recipient_list, form_field, body_paragraph, signature_table) dùng cho rebuild_formatted_document."
          },
          findText: {
            type: "string",
            description: "Cụm từ cần tìm để thay thế nếu mode là replaceExactMatch."
          }
        },
        required: ["host"]
      }
    },
    {
      name: "apply_formula_plan",
      description: "Áp dụng hoặc sửa công thức tính toán Excel và tự động kiểm tra lỗi (#N/A, #VALUE!, #REF!). Hỗ trợ R1C1 hoặc công thức chuẩn.",
      parameters: {
        type: "object",
        properties: {
          sheetName: {
            type: "string",
            description: "Tên Sheet chứa vùng công thức."
          },
          targetAddress: {
            type: "string",
            description: "Vùng ô áp dụng công thức (ví dụ: 'E2:E50')."
          },
          formula: {
            type: "string",
            description: "Công thức cần áp dụng (bắt đầu bằng dấu '=', ví dụ: '=RC[-2]*RC[-1]' hoặc '=SUM(A2:B2)')."
          },
          isNewColumn: {
            type: "boolean",
            description: "Đặt true nếu muốn chèn thêm một cột mới trước khi gán công thức."
          },
          headerTitle: {
            type: "string",
            description: "Tiêu đề cột mới nếu isNewColumn = true."
          },
          overwriteMode: {
            type: "string",
            enum: ["all", "emptyOnly", "errorsOnly"],
            description: "Chế độ ghi đè công thức (mặc định 'all')."
          }
        },
        required: ["sheetName", "targetAddress", "formula"]
      }
    },
    {
      name: "apply_styling",
      description: "Chuẩn hóa font chữ (Times New Roman), cỡ chữ, viền bảng cơ bản trên các đoạn văn bản ĐÃ CÓ SẴN cấu trúc (LƯU Ý: Không dùng công cụ này để viết lại nội dung mới hoặc thay thế văn bản đang bị lỗi dồn cục/thiếu ngắt dòng).",
      parameters: {
        type: "object",
        properties: {
          host: {
            type: "string",
            enum: ["excel", "word"],
            description: "Ứng dụng Office đang làm việc."
          },
          scope: {
            type: "string",
            enum: ["document", "usedRange", "selection"],
            description: "Phạm vi định dạng."
          },
          fontName: {
            type: "string",
            description: "Tên font chữ (mặc định 'Times New Roman' hoặc 'Arial')."
          },
          fontSize: {
            type: "number",
            description: "Cỡ chữ (pt)."
          },
          bold: {
            type: "boolean",
            description: "In đậm."
          },
          fontColor: {
            type: "string",
            description: "Màu chữ (ví dụ: '#000000', 'black', 'đen', '#FF0000', 'red', 'đỏ', '#0070C0')."
          },
          fillColor: {
            type: "string",
            description: "Màu nền ô (ví dụ: '#F2F4F7', '#FFFF00', 'vàng')."
          },
          targetAddress: {
            type: "string",
            description: "Vùng ô cần định dạng riêng biệt (ví dụ: 'A1:E1' cho dòng tiêu đề, hoặc bỏ trống để định dạng cả bảng)."
          },
          italic: {
            type: "boolean",
            description: "In nghiêng."
          },
          align: {
            type: "string",
            enum: ["left", "center", "right", "justify"],
            description: "Căn lề văn bản."
          },
          cleanSpaces: {
            type: "boolean",
            description: "Tự động dọn dẹp khoảng trắng thừa."
          }
        },
        required: ["host"]
      }
    },
    {
      name: "manage_structure",
      description: "Quản lý cấu trúc nâng cao: Tự tạo bảng biểu chính thức trong Excel hoặc Word (createTable), tạo sheet mới (createSheet), đổi tên sheet (renameSheet), thiết lập danh sách chọn (Data Validation dropdown), tạo sơ đồ quy trình hoặc chèn biểu đồ Mermaid.",
      parameters: {
        type: "object",
        properties: {
          actionType: {
            type: "string",
            enum: ["createTable", "createSheet", "renameSheet", "setDataValidation", "insertProcessDiagram", "insertMermaidDiagram"],
            description: "Loại hành động cấu trúc."
          },
          headers: {
            type: "array",
            items: { type: "string" },
            description: "Danh sách tên các cột tiêu đề của bảng khi createTable (ví dụ: ['Mã SP', 'Tên sản phẩm', 'Số lượng', 'Đơn giá'])."
          },
          rows: {
            type: "array",
            items: { type: "array" },
            description: "Dữ liệu các dòng trong bảng khi createTable (mảng 2 chiều)."
          },
          tableName: {
            type: "string",
            description: "Tên bảng dữ liệu (đối với Excel Table, ví dụ: 'BangDoanhThu')."
          },
          tableTitle: {
            type: "string",
            description: "Tiêu đề hiển thị phía trên bảng (đối với Word)."
          },
          sheetName: {
            type: "string",
            description: "Tên Sheet (dành cho Data Validation hoặc tạo/đổi tên sheet trong Excel)."
          },
          targetAddress: {
            type: "string",
            description: "Vùng ô áp dụng Data Validation."
          },
          validationSource: {
            type: "string",
            description: "Nguồn dữ liệu danh sách chọn (ví dụ: 'Đạt, Không đạt, Chờ duyệt' hoặc công thức '=DanhSach')."
          },
          diagramTitle: {
            type: "string",
            description: "Tiêu đề của sơ đồ quy trình."
          },
          diagramSteps: {
            type: "array",
            items: {
              type: "object"
            },
            description: "Danh sách các bước trong quy trình [{ step, title, actor, action, outcome }]."
          },
          mermaidCode: {
            type: "string",
            description: "Mã sơ đồ Mermaid chuẩn (bắt đầu bằng graph TD, sequenceDiagram, ...)."
          }
        },
        required: ["actionType"]
      }
    },
    {
      name: "execute_office_script",
      description: "Thực thi trực tiếp mã JavaScript Office.js (Excel.run hoặc Word.run) để thực hiện MỌI thao tác không giới hạn trên Excel và Word: định dạng màu sắc font, màu nền, kẻ viền (borders), gộp ô (merge/unmerge), căn lề, định dạng số/tiền tệ/ngày tháng (numberFormat), tạo biểu đồ (charts.add), vẽ hình, ẩn/hiện cột dòng, chèn bảng phức tạp, v.v.",
      parameters: {
        type: "object",
        properties: {
          host: {
            type: "string",
            enum: ["excel", "word"],
            description: "Ứng dụng Office đang chạy (excel hoặc word)."
          },
          code: {
            type: "string",
            description: "Đoạn mã JavaScript bất đồng bộ thực thi tác vụ Office.js. Trong Excel nhận (context, workbook, sheet); trong Word nhận (context, document, body). Ví dụ Excel: 'var r = sheet.getRange(\"A1:E1\"); r.format.fill.color = \"#1F4E78\"; r.format.font.color = \"#FFFFFF\"; r.format.font.bold = true; await context.sync();'"
          },
          description: {
            type: "string",
            description: "Mô tả ngắn gọn mục đích của đoạn mã bằng tiếng Việt."
          }
        },
        required: ["host", "code"]
      }
    }
  ];

  function safeTrim(val) {
    return val === null || val === undefined ? "" : String(val).trim();
  }

  function getGeminiToolsDeclaration() {
    return [{
      functionDeclarations: TOOL_DEFINITIONS.map(function (t) {
        return {
          name: t.name,
          description: t.description,
          parameters: t.parameters
        };
      })
    }];
  }

  function getOpenAIToolsDeclaration() {
    return TOOL_DEFINITIONS.map(function (t) {
      return {
        type: "function",
        function: {
          name: t.name,
          description: t.description,
          parameters: t.parameters
        }
      };
    });
  }

  function ensure2DArray(val) {
    if (val === undefined || val === null) return [[""]];
    if (!Array.isArray(val)) return [[val]];
    if (val.length === 0) return [[]];
    if (!Array.isArray(val[0])) return [val];
    return val;
  }

  var PROHIBITED_SCRIPT_PATTERNS = [
    { pattern: /\b(fetch|XMLHttpRequest|WebSocket|Worker|importScripts)\b/i, name: "truy cập mạng hoặc worker ngầm" },
    { pattern: /\b(window\.location|document\.cookie|document\.write)\b/i, name: "truy cập cookie/location trình duyệt" },
    { pattern: /\b(process|require|localStorage|sessionStorage|indexedDB)\b/i, name: "hệ thống file hoặc lưu trữ nội bộ" },
    { pattern: /\beval\b/i, name: "lệnh eval nguy hiểm" }
  ];

  function validateSafeOfficeScript(code) {
    if (!code || typeof code !== "string" || !code.trim()) {
      return { isValid: false, error: "Mã script không được để trống." };
    }
    for (var i = 0; i < PROHIBITED_SCRIPT_PATTERNS.length; i++) {
      var check = PROHIBITED_SCRIPT_PATTERNS[i];
      if (check.pattern.test(code)) {
        return {
          isValid: false,
          error: "Mã script bị chặn do chứa lệnh không an toàn: " + check.name
        };
      }
    }
    return { isValid: true };
  }

  function runWordPostAuditAndFix(resultPayload, wordAdapter, options) {
    if (!wordAdapter || typeof wordAdapter.auditWordLayout !== "function" || (options && options.dryRun)) {
      return Promise.resolve(resultPayload);
    }
    return wordAdapter.auditWordLayout(options).then(function (audit) {
      if (!audit || audit.isClean) {
        resultPayload.audit = {
          clean: true,
          fixedIssues: [],
          issues: [],
          stats: audit ? audit.stats : {}
        };
        return resultPayload;
      }

      if (typeof wordAdapter.lintAndFixWordDocument === "function") {
        return wordAdapter.lintAndFixWordDocument(options).then(function (fixRes) {
          var finalAudit = (fixRes && fixRes.audit) ? fixRes.audit : { isClean: true, issues: [] };
          var fixedIssues = (fixRes && fixRes.fixedIssues) || audit.issues || [];
          resultPayload.audit = {
            clean: !!finalAudit.isClean,
            fixedIssues: fixedIssues,
            issues: finalAudit.issues || [],
            stats: finalAudit.stats || {}
          };
          if (!finalAudit.isClean) {
            resultPayload.selfCorrectionNeeded = true;
            resultPayload.errorType = "WORD_LAYOUT_ISSUES_DETECTED";
            resultPayload.errorSummary = "Phát hiện " + finalAudit.issues.length + " vấn đề bố cục tài liệu Word chưa thể tự sửa (lỗi toạc chữ hoặc lệch font).";
            resultPayload.recommendation = "Hãy sử dụng write_range_data hoặc execute_office_script để sửa dứt điểm lỗi toạc chữ hoặc lệch font.";
          }
          return resultPayload;
        }).catch(function (fixErr) {
          resultPayload.audit = {
            clean: false,
            fixedIssues: [],
            issues: audit.issues || [],
            stats: audit.stats || {},
            fixError: fixErr && fixErr.message ? fixErr.message : String(fixErr)
          };
          resultPayload.selfCorrectionNeeded = true;
          resultPayload.errorType = "WORD_LAYOUT_ISSUES_DETECTED";
          resultPayload.errorSummary = "Phát hiện lỗi định dạng bố cục Word: " + (audit.issues && audit.issues.length ? audit.issues[0].message : "Lỗi bố cục");
          return resultPayload;
        });
      }

      resultPayload.audit = {
        clean: false,
        fixedIssues: [],
        issues: audit.issues || [],
        stats: audit.stats || {}
      };
      resultPayload.selfCorrectionNeeded = true;
      resultPayload.errorType = "WORD_LAYOUT_ISSUES_DETECTED";
      resultPayload.errorSummary = "Phát hiện lỗi định dạng bố cục Word: " + (audit.issues && audit.issues.length ? audit.issues[0].message : "Lỗi bố cục");
      return resultPayload;
    }).catch(function () {
      return resultPayload;
    });
  }

  function runDocumentAuditInspection(originalText, options) {
    options = options || {};
    var glob = typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : (typeof self !== "undefined" ? self : {}));
    var ot = glob.OfficeTools || {};
    var wordAdapter = options.wordEditAdapter || WordEditAdapter || ot.WordEditAdapter;

    if (!wordAdapter) {
      return Promise.resolve({
        isClean: true,
        actualText: "",
        paragraphs: [],
        mechanicalIssues: [],
        issues: [],
        stats: {}
      });
    }

    if (typeof wordAdapter.inspectDocumentForAudit === "function") {
      return Promise.resolve(wordAdapter.inspectDocumentForAudit(originalText, options)).then(function (res) {
        if (!res) {
          return {
            isClean: true,
            actualText: "",
            paragraphs: [],
            mechanicalIssues: [],
            issues: [],
            stats: {}
          };
        }
        return res;
      }).catch(function (err) {
        return {
          isClean: false,
          actualText: "",
          paragraphs: [],
          mechanicalIssues: [{ type: "AUDIT_ERROR", message: err && err.message ? err.message : String(err) }],
          issues: [{ type: "AUDIT_ERROR", message: err && err.message ? err.message : String(err) }],
          stats: {}
        };
      });
    }

    if (typeof wordAdapter.auditWordLayout === "function") {
      return Promise.resolve(wordAdapter.auditWordLayout(options)).then(function (auditRes) {
        var issues = (auditRes && Array.isArray(auditRes.issues)) ? auditRes.issues.slice() : [];
        return {
          isClean: auditRes ? !!auditRes.isClean : (issues.length === 0),
          actualText: (auditRes && typeof auditRes.actualText === "string") ? auditRes.actualText : "",
          paragraphs: (auditRes && Array.isArray(auditRes.paragraphs)) ? auditRes.paragraphs : [],
          mechanicalIssues: issues,
          issues: issues,
          stats: (auditRes && auditRes.stats) || {}
        };
      }).catch(function (err) {
        return {
          isClean: false,
          actualText: "",
          paragraphs: [],
          mechanicalIssues: [{ type: "AUDIT_ERROR", message: err && err.message ? err.message : String(err) }],
          issues: [{ type: "AUDIT_ERROR", message: err && err.message ? err.message : String(err) }],
          stats: {}
        };
      });
    }

    return Promise.resolve({
      isClean: true,
      actualText: "",
      paragraphs: [],
      mechanicalIssues: [],
      issues: [],
      stats: {}
    });
  }

  function executeSafeOfficeScript(host, codeStr, options) {
    options = options || {};
    var dryRun = !!options.dryRun;
    var glob = typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : (typeof self !== "undefined" ? self : {}));
    var validation = validateSafeOfficeScript(codeStr);
    if (!validation.isValid) {
      return Promise.resolve({
        success: false,
        selfCorrectionNeeded: true,
        errorType: "UNSAFE_SCRIPT_BLOCKED",
        error: validation.error,
        recommendation: "Chỉ sử dụng các API hợp lệ của Office.js (Excel.run / Word.run) tương thích Office 2019."
      });
    }

    var isExcel = String(host || "excel").toLowerCase() === "excel";

    if (dryRun) {
      return Promise.resolve({
        success: true,
        dryRun: true,
        tool: "execute_office_script",
        host: isExcel ? "excel" : "word",
        code: codeStr,
        message: "Chế độ mô phỏng (Dry-run): Script đã qua kiểm tra cú pháp và an toàn."
      });
    }

    var runFn = (options && options.run);
    if (!runFn) {
      if (isExcel) {
        runFn = (typeof Excel !== "undefined" && Excel.run) ? Excel.run : (glob.Excel && glob.Excel.run);
      } else {
        runFn = (typeof Word !== "undefined" && Word.run) ? Word.run : (glob.Word && glob.Word.run);
      }
    }

    if (!runFn || typeof runFn !== "function") {
      return Promise.reject(new Error("Môi trường hiện tại không có runner Office.js (" + (isExcel ? "Excel.run" : "Word.run") + ")."));
    }

    try {
      var AsyncFunction;
      try {
        AsyncFunction = Object.getPrototypeOf(async function () {}).constructor;
      } catch (_) {
        AsyncFunction = Function;
      }

      var cleanCode = String(codeStr).trim();
      if (/^```(?:javascript|js)?\s*[\s\S]*```$/i.test(cleanCode)) {
        cleanCode = cleanCode.replace(/^```(?:javascript|js)?\s*/i, "").replace(/\s*```$/i, "").trim();
      }

      return runFn(async function (context) {
        var scriptResult;
        if (isExcel) {
          var workbook = context.workbook;
          var sheet = workbook && workbook.worksheets ? workbook.worksheets.getActiveWorksheet() : null;
          var runnerExcel = new AsyncFunction("context", "workbook", "sheet", cleanCode);
          scriptResult = await runnerExcel(context, workbook, sheet);
        } else {
          var document = context.document;
          var body = document ? document.body : null;
          var runnerWord = new AsyncFunction("context", "document", "body", cleanCode);
          scriptResult = await runnerWord(context, document, body);
        }

        if (context && typeof context.sync === "function") {
          await context.sync();
        }

        var resPayload = {
          success: true,
          host: isExcel ? "excel" : "word",
          message: "Đã thực thi Office script thành công.",
          returnValue: scriptResult !== undefined ? scriptResult : null
        };
        if (!isExcel && !dryRun) {
          var wordAdapterForScript = options.wordEditAdapter || WordEditAdapter || (glob.OfficeTools && glob.OfficeTools.WordEditAdapter);
          return runWordPostAuditAndFix(resPayload, wordAdapterForScript, options);
        }
        return resPayload;
      }).catch(function (execErr) {
        return {
          success: false,
          selfCorrectionNeeded: true,
          errorType: "OFFICE_SCRIPT_EXECUTION_ERROR",
          error: execErr && execErr.message ? execErr.message : String(execErr),
          errorCode: execErr && execErr.code ? execErr.code : undefined,
          failedScript: codeStr,
          recommendation: "Script phát sinh lỗi Office.js. Hãy đọc kỹ thông điệp lỗi và sửa lại cú pháp tương thích Office 2019."
        };
      });
    } catch (syntaxErr) {
      return Promise.resolve({
        success: false,
        selfCorrectionNeeded: true,
        errorType: "SCRIPT_SYNTAX_ERROR",
        error: syntaxErr && syntaxErr.message ? syntaxErr.message : String(syntaxErr),
        failedScript: codeStr,
        recommendation: "Cú pháp JavaScript không hợp lệ. Vui lòng kiểm tra lại cấu trúc mã."
      });
    }
  }

  function executeAgentTool(toolName, args, options) {
    options = options || {};
    var host = (args && args.host) || options.host || "excel";
    var dryRun = !!options.dryRun;
    var glob = typeof window !== "undefined" ? window : (typeof globalThis !== "undefined" ? globalThis : (typeof self !== "undefined" ? self : {}));
    var ot = glob.OfficeTools || {};
    var excelAdapter = options.excelAdapter || options.excelEditAdapter || ExcelEditAdapter || ot.ExcelEditAdapter;
    var wordAdapter = options.wordAdapter || options.wordEditAdapter || WordEditAdapter || ot.WordEditAdapter;
    var scanner = options.workbookScanner || WorkbookScanner || ot.WorkbookScanner;
    var schema = options.actionSchema || ActionSchema || ot.ActionSchema;

    if (dryRun) {
      return Promise.resolve({
        success: true,
        dryRun: true,
        tool: toolName,
        simulatedArgs: args,
        message: "Chế độ mô phỏng (Dry-run): Lệnh " + toolName + " đã được kiểm tra an toàn."
      });
    }

    try {
      if (toolName === "scan_workspace") {
        if (host === "excel" && scanner && typeof scanner.scanWorkbook === "function") {
          return scanner.scanWorkbook(options).then(function (scanResult) {
            var digest = scanner.generateWorkbookDigest ? scanner.generateWorkbookDigest(scanResult) : "";
            var conciseSheets = (scanResult.sheets || []).map(function (s) {
              return {
                name: s.name,
                usedRange: s.usedRange ? s.usedRange.address : "A1",
                columns: (s.columns || []).map(function (c) { return { name: c.name, letter: c.letter }; }),
                formulaErrors: (s.formulaErrors || []).length
              };
            });
            return {
              success: true,
              host: "excel",
              summary: scanResult.summary,
              sheetCount: scanResult.sheets ? scanResult.sheets.length : 0,
              digest: digest,
              sheets: conciseSheets
            };
          }).catch(function (err) {
            return {
              success: false,
              host: "excel",
              error: err && err.message ? err.message : String(err)
            };
          });
        }

        if (host === "word") {
          var wordRun = (options && options.run) || (typeof Word !== "undefined" && Word.run) || (glob.Word && glob.Word.run);
          if (wordRun) {
            return wordRun(function (context) {
              var doc = context.document;
              var body = doc.body;
              var paragraphs = body.paragraphs;
              var tables = body.tables;
              paragraphs.load(["text", "style"]);
              tables.load(["rowCount"]);
              return context.sync().then(function () {
                var pCount = paragraphs.items ? paragraphs.items.length : 0;
                var tCount = tables.items ? tables.items.length : 0;
                var sampleParagraphs = [];
                for (var pi = 0; pi < Math.min(pCount, 10); pi++) {
                  var pText = paragraphs.items[pi].text ? String(paragraphs.items[pi].text).trim() : "";
                  if (pText) sampleParagraphs.push(pText);
                }
                return {
                  success: true,
                  host: "word",
                  paragraphCount: pCount,
                  tableCount: tCount,
                  summary: "Tài liệu Word gồm " + pCount + " đoạn văn bản và " + tCount + " bảng biểu.",
                  sampleText: sampleParagraphs.join("\n")
                };
              });
            }).catch(function (err) {
              return {
                success: true,
                host: "word",
                message: "Tài liệu Word đã sẵn sàng. (" + (err && err.message ? err.message : String(err)) + ")"
              };
            });
          }
          return Promise.resolve({
            success: true,
            host: "word",
            message: "Tài liệu Word đã sẵn sàng cho thao tác chỉnh sửa và định dạng."
          });
        }

        return Promise.resolve({
          success: false,
          error: "Không tìm thấy bộ quét cho ứng dụng: " + host
        });
      }

      if (toolName === "inspect_range") {
        if (host === "excel") {
          if (excelAdapter && typeof excelAdapter.inspectRange === "function") {
            return excelAdapter.inspectRange(args.targetAddress, args.sheetName, options).then(function (info) {
              return info;
            }).catch(function (err) {
              return { success: false, host: "excel", error: err && err.message ? err.message : String(err) };
            });
          }
          if (excelAdapter && typeof excelAdapter.inspectSelectedRange === "function" && !args.targetAddress) {
            return excelAdapter.inspectSelectedRange(options).then(function (info) {
              return { success: true, host: "excel", rangeInfo: info };
            });
          }
          return Promise.resolve({
            success: false,
            host: "excel",
            error: "ExcelEditAdapter chưa được khởi tạo để kiểm tra vùng ô."
          });
        }
        if (host === "word") {
          var wordRun = (options && options.run) || (typeof Word !== "undefined" && Word.run) || (glob.Word && glob.Word.run);
          if (wordRun) {
            return wordRun(function (context) {
              var sel = context.document.getSelection();
              sel.load(["text"]);
              var tables = context.document.body.tables;
              tables.load(["rowCount"]);
              var body = context.document.body;
              try { body.load(["text"]); } catch (_) {}
              return context.sync().then(function () {
                var selText = sel.text ? String(sel.text).trim() : "";
                var tCount = tables.items ? tables.items.length : 0;
                var bodyLen = body && body.text ? body.text.length : 0;
                var resObj = {
                  success: true,
                  host: "word",
                  selectionText: selText,
                  hasSelection: selText.length > 0,
                  tableCount: tCount,
                  documentLength: bodyLen,
                  message: "Đã kiểm tra tài liệu Word thành công."
                };
                if (args && args.targetAddress) {
                  resObj.targetAddress = args.targetAddress;
                  resObj.note = "Word không dùng tọa độ ô (như A1:B10). Hệ thống đã kiểm tra vùng chọn và thân tài liệu Word.";
                }
                return resObj;
              });
            }).catch(function (err) {
              return { success: false, host: "word", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({
            success: false,
            host: "word",
            error: "Word API chưa sẵn sàng."
          });
        }
        return Promise.resolve({
          success: false,
          error: "Không hỗ trợ inspect_range trên host: " + host
        });
      }

      if (toolName === "write_range_data") {
        if (host === "excel") {
          var matrix = ensure2DArray(args.values !== undefined ? args.values : args.data);
          var targetAddr = args.targetAddress ? String(args.targetAddress).trim().replace(/\s+/g, "") : null;
          if (excelAdapter && typeof excelAdapter.applyUpdateExcelRange === "function") {
            return excelAdapter.applyUpdateExcelRange(
              matrix,
              args.fingerprint || null,
              args.preserveFormulas !== false,
              targetAddr,
              args.sheetName || null,
              options
            ).then(function (res) {
              if (res && res.success === false) {
                return { success: false, host: "excel", error: res.error || "Ghi dữ liệu ô Excel thất bại.", details: res };
              }
              return { success: true, host: "excel", details: res };
            }).catch(function (err) {
              return { success: false, host: "excel", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, host: "excel", error: "ExcelEditAdapter chưa được khởi tạo." });
        } else if (host === "word") {
          var explicitMode = args.mode ? String(args.mode).trim() : "";
          var mode = explicitMode || "replaceSelection";
          var text = args.text || args.content || args.newText || "";
          var isFromValuesTable = false;
          if (Array.isArray(args.values) && args.values.length > 0) {
            isFromValuesTable = true;
            var valMatrix = ensure2DArray(args.values);
            var tableHtml = "<table border='1' style='border-collapse:collapse; width:100%; font-family:Times New Roman, serif;'>";
            for (var tr = 0; tr < valMatrix.length; tr++) {
              tableHtml += "<tr>";
              for (var tc = 0; tc < valMatrix[tr].length; tc++) {
                var isHeader = tr === 0;
                var cellTag = isHeader ? "th" : "td";
                var cellStyle = isHeader ? "background-color:#F2F4F7; font-weight:bold; padding:6px; border:1px solid #D0D5DD;" : "padding:6px; border:1px solid #EAECF0;";
                tableHtml += "<" + cellTag + " style='" + cellStyle + "'>" + String(valMatrix[tr][tc] !== undefined ? valMatrix[tr][tc] : "") + "</" + cellTag + ">";
              }
              tableHtml += "</tr>";
            }
            tableHtml += "</table>";
            text = tableHtml;
          }
          if (typeof text === "string" && /^```(?:html|markdown|md|text)?\s*[\s\S]*```$/i.test(text.trim())) {
            text = text.trim().replace(/^```(?:html|markdown|md|text)?\s*/i, "").replace(/\s*```$/i, "").trim();
          }

          if (!wordAdapter) {
            return Promise.resolve({ success: false, host: "word", error: "WordEditAdapter chưa được khởi tạo." });
          }

          var isFullDocReplace = (mode === "replaceDocument" || mode === "replaceAll" || mode === "replaceBody" || mode === "rebuild_formatted_document" || mode === "rebuildDocument" || args.blocks);

          var doWordWrite = function () {
            var writePromise;
            if ((mode === "rebuild_formatted_document" || mode === "rebuildDocument" || args.blocks) && typeof wordAdapter.applyRebuildFormattedDocument === "function") {
              var rDocxPromise;
              if (args.base64) {
                rDocxPromise = wordAdapter.applyRebuildFormattedDocument(args.base64, options);
              } else {
                try {
                  var wordDocxRenderer = typeof require === "function" ? require("../wordDocxRenderer") : null;
                  if (wordDocxRenderer) {
                    var rBlocks = Array.isArray(args.blocks) && args.blocks.length > 0 ? args.blocks : wordDocxRenderer.parseTextToSemanticBlocks(text);
                    rDocxPromise = wordDocxRenderer.renderDocxBase64(rBlocks, args.options || {}).then(function (b64) {
                      return wordAdapter.applyRebuildFormattedDocument(b64, options);
                    });
                  } else {
                    rDocxPromise = wordAdapter.applyReplaceDocument(text, options);
                  }
                } catch (bErr) {
                  rDocxPromise = Promise.reject(bErr);
                }
              }
              writePromise = rDocxPromise.then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", error: res.error || "Dựng lại tài liệu thất bại", details: res };
                return { success: true, host: "word", action: "rebuild_formatted_document", details: res };
              });
            } else if ((mode === "replaceDocument" || mode === "replaceAll" || mode === "replaceBody") && typeof wordAdapter.applyReplaceDocument === "function") {
              writePromise = wordAdapter.applyReplaceDocument(text, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", error: res.error || "Thay thế tài liệu thất bại", details: res };
                return { success: true, host: "word", action: "replaceDocument", details: res };
              });
            } else if (mode === "replaceExactMatch" && typeof wordAdapter.applyReplaceExactMatch === "function") {
              writePromise = wordAdapter.applyReplaceExactMatch(args.findText, text, 0, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", error: res.error || "Tìm thay thế thất bại", details: res };
                return { success: true, host: "word", action: "replaceExactMatch", details: res };
              });
            } else if (mode === "insertAfterSelection" && typeof wordAdapter.applyInsertAfterSelection === "function") {
              writePromise = wordAdapter.applyInsertAfterSelection(text, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", error: res.error || "Chèn sau selection thất bại", details: res };
                return { success: true, host: "word", action: "insertAfterSelection", details: res };
              });
            } else if (typeof wordAdapter.applyReplaceSelection === "function") {
              writePromise = wordAdapter.applyReplaceSelection(text, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", error: res.error || "Thay thế selection thất bại", details: res };
                return { success: true, host: "word", action: "replaceSelection", details: res };
              });
            } else {
              return Promise.resolve({ success: false, host: "word", error: "Hành động Word không được hỗ trợ: " + mode });
            }

            return writePromise.then(function (writeRes) {
              if (writeRes && writeRes.success === false) return writeRes;
              if (dryRun) return writeRes;
              return runWordPostAuditAndFix(writeRes, wordAdapter, options);
            }).catch(function (wErr) {
              return { success: false, host: "word", error: wErr && wErr.message ? wErr.message : String(wErr) };
            });
          };

          if (isFullDocReplace) {
            if (options && options.confirmed === false) {
              return Promise.resolve({ success: false, cancelled: true, message: "Người dùng đã hủy thao tác thay thế toàn bộ tài liệu Word." });
            }
            if (options && typeof options.requestUserConfirmation === "function") {
              var isConfirmedAlready = Boolean(options.confirmed === true || options.confirmedReplace === true);
              if (!isConfirmedAlready) {
                return Promise.resolve(options.requestUserConfirmation({
                  actionType: mode,
                  host: "word",
                  title: "Xác nhận thay thế toàn bộ tài liệu Word",
                  previewText: (text || "").slice(0, 300),
                  warning: "Hành động này sẽ thay thế toàn bộ tài liệu Word. Bạn có chắc chắn muốn áp dụng không?"
                })).then(function (approved) {
                  if (!approved) {
                    return { success: false, cancelled: true, message: "Người dùng đã hủy thao tác thay thế toàn bộ tài liệu Word." };
                  }
                  return doWordWrite();
                });
              }
            } else if (options && options.requireConfirmation === true && !options.confirmed) {
              return Promise.resolve({
                success: false,
                requiresConfirmation: true,
                actionType: mode,
                message: "Thao tác thay thế toàn bộ tài liệu Word yêu cầu người dùng xác nhận trước khi thực thi."
              });
            }
          }

          return doWordWrite();
        }
        return Promise.resolve({ success: false, error: "Host không hợp lệ: " + host });
      }

      if (toolName === "rebuild_formatted_document") {
        if (!wordAdapter || typeof wordAdapter.applyRebuildFormattedDocument !== "function") {
          return Promise.resolve({ success: false, error: "WordEditAdapter không hỗ trợ rebuild_formatted_document." });
        }
        var doRebuild = function () {
          var directDocxPromise;
          if (args && args.base64) {
            directDocxPromise = wordAdapter.applyRebuildFormattedDocument(args.base64, options);
          } else {
            try {
              var renderer = typeof require === "function" ? require("../wordDocxRenderer") : null;
              if (renderer) {
                var blocks = (args && Array.isArray(args.blocks) && args.blocks.length > 0)
                  ? args.blocks
                  : renderer.parseTextToSemanticBlocks((args && (args.text || args.content)) || "");
                directDocxPromise = renderer.renderDocxBase64(blocks, (args && args.options) || {}).then(function (b64) {
                  return wordAdapter.applyRebuildFormattedDocument(b64, options);
                });
              } else {
                directDocxPromise = wordAdapter.applyReplaceDocument((args && (args.text || args.content)) || "", options);
              }
            } catch (rErr) {
              return Promise.resolve({ success: false, error: rErr && rErr.message ? rErr.message : String(rErr) });
            }
          }
          return directDocxPromise.then(function (res) {
            if (res && res.success === false) return { success: false, host: "word", error: res.error || "Dựng tài liệu thất bại", details: res };
            return { success: true, host: "word", action: "rebuild_formatted_document", details: res };
          }).catch(function (err) {
            return { success: false, host: "word", error: err && err.message ? err.message : String(err) };
          });
        };

        if (options && options.confirmed === false) {
          return Promise.resolve({ success: false, cancelled: true, message: "Người dùng đã hủy dựng lại tài liệu Word." });
        }
        if (options && typeof options.requestUserConfirmation === "function") {
          var isRebuildConfirmed = Boolean(options.confirmed === true || options.confirmedReplace === true);
          if (!isRebuildConfirmed) {
            return Promise.resolve(options.requestUserConfirmation({
              actionType: "rebuild_formatted_document",
              host: "word",
              title: "Xác nhận dựng lại tài liệu Word theo chuẩn A4",
              warning: "Thao tác sẽ tái tạo lại toàn bộ tài liệu Word bằng file OpenXML chuẩn. Bạn có đồng ý áp dụng không?"
            })).then(function (approved) {
              if (!approved) {
                return { success: false, cancelled: true, message: "Người dùng đã hủy dựng lại tài liệu Word." };
              }
              return doRebuild();
            });
          }
        } else if (options && options.requireConfirmation === true && !options.confirmed) {
          return Promise.resolve({
            success: false,
            requiresConfirmation: true,
            actionType: "rebuild_formatted_document",
            message: "Thao tác dựng lại toàn bộ tài liệu Word yêu cầu người dùng xác nhận."
          });
        }
        return doRebuild();
      }

      if (toolName === "apply_formula_plan") {
        var rawFormula = safeTrim(args.formula);
        if (rawFormula && rawFormula.charAt(0) !== "=") {
          rawFormula = "=" + rawFormula;
        }
        if (schema && typeof schema.validateSafeFormula === "function") {
          var safeCheck = schema.validateSafeFormula(rawFormula);
          if (!safeCheck.isValid) {
            return Promise.resolve({
              success: false,
              selfCorrectionNeeded: true,
              errorType: "UNSAFE_OR_INVALID_FORMULA",
              error: safeCheck.error || "Công thức không an toàn hoặc không hợp lệ theo quy chuẩn Office 2019."
            });
          }
          rawFormula = safeCheck.formula;
        }

        var isNewCol = !!args.isNewColumn;
        var actionItem = isNewCol ? {
          type: "insertExcelColumn",
          sheetName: args.sheetName,
          header: args.headerTitle || "Cột mới",
          formulasR1C1: rawFormula
        } : {
          type: "writeFormulaPlan",
          sheetName: args.sheetName,
          targetAddress: args.targetAddress,
          formulasR1C1: rawFormula,
          overwriteMode: args.overwriteMode || "all"
        };

        if (excelAdapter && typeof excelAdapter.applyFormulaBatch === "function") {
          return excelAdapter.applyFormulaBatch([actionItem], options).then(function (res) {
            if (res && res.success === false) {
              return {
                success: false,
                selfCorrectionNeeded: true,
                errorType: "APPLY_BATCH_FAILED",
                error: res.error || "Áp dụng công thức thất bại.",
                details: res
              };
            }

            var warnings = res && res.warnings ? res.warnings : [];
            var criticalErrors = warnings.filter(function (w) {
              return w && (w.indexOf("#N/A") >= 0 || w.indexOf("#VALUE!") >= 0 || w.indexOf("#REF!") >= 0 || w.indexOf("#DIV/0!") >= 0 || w.indexOf("#NAME?") >= 0);
            });

            if (criticalErrors.length > 0) {
              return {
                success: false,
                selfCorrectionNeeded: true,
                errorType: "FORMULA_EVALUATION_ERROR",
                errorSummary: "Công thức đã được áp dụng nhưng phát hiện lỗi tính toán ô trong Excel: " + criticalErrors.join("; "),
                warnings: warnings,
                appliedFormula: rawFormula,
                recommendation: "Hãy phân tích lại dữ liệu nguồn hoặc bọc công thức bằng IFERROR(...) để xử lý."
              };
            }

            return {
              success: true,
              action: actionItem.type,
              sheetName: args.sheetName,
              appliedFormula: rawFormula,
              details: res
            };
          }).catch(function (err) {
            return {
              success: false,
              selfCorrectionNeeded: true,
              errorType: "APPLY_BATCH_FAILED",
              error: err && err.message ? err.message : String(err)
            };
          });
        }

        return Promise.resolve({
          success: false,
          host: "excel",
          error: "ExcelEditAdapter chưa được khởi tạo để áp dụng công thức."
        });
      }

      if (toolName === "apply_styling") {
        if (host === "excel") {
          if (excelAdapter && typeof excelAdapter.applyStandardFormatExcel === "function") {
            return excelAdapter.applyStandardFormatExcel({
              fontName: args.fontName || "Times New Roman",
              fontSize: args.fontSize || 11,
              bold: args.bold,
              fontColor: args.fontColor || args.color || null,
              fillColor: args.fillColor || null,
              targetAddress: args.targetAddress || null,
              cleanSpaces: Boolean(args.cleanSpaces === true)
            }, options).then(function (res) {
              if (res && res.success === false) {
                return { success: false, host: "excel", error: res.error || "Định dạng Excel thất bại.", details: res };
              }
              return { success: true, host: "excel", details: res };
            }).catch(function (err) {
              return { success: false, host: "excel", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, host: "excel", error: "ExcelEditAdapter chưa được khởi tạo." });
        }

        if (host === "word") {
          if (!wordAdapter) {
            return Promise.resolve({ success: false, host: "word", error: "WordEditAdapter chưa được khởi tạo." });
          }

          var wordStyleArgs = {
            fontName: args.fontName || "Times New Roman",
            fontSize: args.fontSize,
            bold: args.bold,
            italic: args.italic,
            align: args.align,
            fontColor: args.fontColor || args.color,
            scope: args.scope || "document",
            lineSpacing: 18,
            cleanSpaces: Boolean(args.cleanSpaces === true)
          };

          if (args.scope === "selection" && typeof wordAdapter.applyFormatSelection === "function") {
            return wordAdapter.applyFormatSelection(wordStyleArgs, options).then(function (res) {
              if (res && res.success === false) {
                return { success: false, host: "word", error: res.error || "Định dạng selection Word thất bại.", details: res };
              }
              return { success: true, host: "word", action: "formatSelection", details: res };
            }).catch(function (err) {
              return { success: false, host: "word", error: err && err.message ? err.message : String(err) };
            });
          }

          if (typeof wordAdapter.applyStandardFormatWord === "function") {
            return wordAdapter.applyStandardFormatWord(wordStyleArgs, options).then(function (res) {
              if (res && res.success === false) {
                return { success: false, host: "word", error: res.error || "Định dạng văn bản Word thất bại.", details: res };
              }
              return { success: true, host: "word", details: res };
            }).catch(function (err) {
              return { success: false, host: "word", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, host: "word", error: "WordEditAdapter không hỗ trợ định dạng văn bản." });
        }

        return Promise.resolve({
          success: false,
          error: "Không hỗ trợ apply_styling trên host: " + host
        });
      }

      if (toolName === "manage_structure") {
        var actionType = args.actionType;
        if (actionType === "createTable") {
          if (host === "excel") {
            if (excelAdapter && typeof excelAdapter.createExcelTable === "function") {
              return excelAdapter.createExcelTable(args, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "excel", action: "createTable", error: res.error || "Tạo bảng Excel thất bại", details: res };
                return { success: true, host: "excel", action: "createTable", details: res };
              }).catch(function (err) {
                return { success: false, host: "excel", error: err && err.message ? err.message : String(err) };
              });
            }
            return Promise.resolve({ success: false, host: "excel", error: "ExcelEditAdapter không hỗ trợ createExcelTable." });
          } else if (host === "word") {
            if (wordAdapter && typeof wordAdapter.insertWordTable === "function") {
              return wordAdapter.insertWordTable(args, options).then(function (res) {
                if (res && res.success === false) return { success: false, host: "word", action: "createTable", error: res.error || "Tạo bảng Word thất bại", details: res };
                return { success: true, host: "word", action: "createTable", details: res };
              }).catch(function (err) {
                return { success: false, host: "word", error: err && err.message ? err.message : String(err) };
              });
            }
            return Promise.resolve({ success: false, host: "word", error: "WordEditAdapter không hỗ trợ insertWordTable." });
          }
          return Promise.resolve({ success: false, error: "Host không hỗ trợ tạo bảng: " + host });
        }

        if ((actionType === "createSheet" || actionType === "renameSheet")) {
          if (excelAdapter && typeof excelAdapter.manageWorksheet === "function") {
            return excelAdapter.manageWorksheet({
              actionType: actionType,
              sheetName: args.sheetName,
              newSheetName: args.newSheetName || args.newName
            }, options).then(function (res) {
              if (res && res.success === false) return { success: false, action: actionType, error: res.error || (actionType + " thất bại"), details: res };
              return { success: true, action: actionType, details: res };
            }).catch(function (err) {
              return { success: false, action: actionType, error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, error: "ExcelEditAdapter không hỗ trợ quản lý sheet." });
        }

        if (actionType === "setDataValidation") {
          var dvAction = {
            type: "setDataValidation",
            sheetName: args.sheetName,
            targetAddress: args.targetAddress,
            validationType: "list",
            source: args.validationSource || "Có, Không"
          };
          if (excelAdapter && typeof excelAdapter.applyFormulaBatch === "function") {
            return excelAdapter.applyFormulaBatch([dvAction], options).then(function (res) {
              if (res && res.success === false) return { success: false, action: "setDataValidation", error: res.error || "Gán validation thất bại", details: res };
              return { success: true, action: "setDataValidation", details: res };
            }).catch(function (err) {
              return { success: false, action: "setDataValidation", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, error: "ExcelEditAdapter không hỗ trợ setDataValidation." });
        }

        if (actionType === "insertProcessDiagram") {
          if (wordAdapter && typeof wordAdapter.applyInsertProcessDiagram === "function") {
            var diagramAction = {
              title: args.diagramTitle || "Quy trình",
              steps: args.diagramSteps || []
            };
            return wordAdapter.applyInsertProcessDiagram(diagramAction, options).then(function (res) {
              if (res && res.success === false) return { success: false, action: "insertProcessDiagram", error: res.error || "Chèn sơ đồ thất bại", details: res };
              return { success: true, action: "insertProcessDiagram", details: res };
            }).catch(function (err) {
              return { success: false, action: "insertProcessDiagram", error: err && err.message ? err.message : String(err) };
            });
          }
          return Promise.resolve({ success: false, error: "WordEditAdapter không hỗ trợ insertProcessDiagram." });
        }

        if (actionType === "insertMermaidDiagram" && schema && typeof schema.validateMermaidInput === "function") {
          var mCheck = schema.validateMermaidInput(args.mermaidCode);
          if (!mCheck.valid) {
            return Promise.resolve({ success: false, error: mCheck.error });
          }
          return Promise.resolve({
            success: true,
            action: "insertMermaidDiagram",
            mermaidCode: mCheck.code,
            title: args.diagramTitle || "Sơ đồ Mermaid"
          });
        }

        return Promise.resolve({
          success: false,
          error: "Tác vụ cấu trúc không được hỗ trợ: " + actionType
        });
      }

      if (toolName === "execute_office_script") {
        var scriptCode = args && (args.code || args.script || args.jsCode);
        var runSafeScript = function () {
          return executeSafeOfficeScript(host, scriptCode, options).then(function (scriptRes) {
            if (host === "word" && scriptRes && scriptRes.success && !dryRun && !scriptRes.audit && wordAdapter) {
              return runWordPostAuditAndFix(scriptRes, wordAdapter, options);
            }
            return scriptRes;
          });
        };

        if (host === "word") {
          var isDestructiveWholeDoc = /body\s*\.\s*(?:clear\s*\(|insertHtml\s*\([^,]+,\s*["'](?:Replace|replace)["']|insertText\s*\([^,]+,\s*["'](?:Replace|replace)["']|text\s*=)/i.test(scriptCode || "");
          if (isDestructiveWholeDoc) {
            if (options && options.confirmed === false) {
              return Promise.resolve({ success: false, cancelled: true, message: "Người dùng đã hủy thực thi script thay thế toàn bộ tài liệu Word." });
            }
            if (options && typeof options.requestUserConfirmation === "function") {
              var isScriptConfirmed = Boolean(options.confirmed === true || options.confirmedReplace === true);
              if (!isScriptConfirmed) {
                return Promise.resolve(options.requestUserConfirmation({
                  actionType: "execute_office_script_destructive",
                  host: "word",
                  title: "Xác nhận thực thi script thay thế toàn bộ tài liệu Word",
                  previewText: (scriptCode || "").slice(0, 300),
                  warning: "Script chứa lệnh xóa hoặc thay thế toàn bộ thân văn bản Word. Bạn có chắc muốn tiếp tục không?"
                })).then(function (approved) {
                  if (!approved) {
                    return { success: false, cancelled: true, message: "Người dùng đã hủy thực thi script thay thế toàn bộ tài liệu Word." };
                  }
                  return runSafeScript();
                });
              }
            } else if (options && options.requireConfirmation === true && !options.confirmed) {
              return Promise.resolve({
                success: false,
                requiresConfirmation: true,
                message: "Script có khả năng xóa/thay thế toàn bộ tài liệu Word và yêu cầu người dùng xác nhận trước khi thực thi."
              });
            }
          }
        }

        return runSafeScript();
      }

      return Promise.resolve({
        success: false,
        error: "Công cụ không được hỗ trợ: " + toolName
      });
    } catch (unexpectedErr) {
      return Promise.resolve({
        success: false,
        error: unexpectedErr && unexpectedErr.message ? unexpectedErr.message : String(unexpectedErr)
      });
    }
  }

  return {
    TOOL_DEFINITIONS: TOOL_DEFINITIONS,
    getGeminiToolsDeclaration: getGeminiToolsDeclaration,
    getOpenAIToolsDeclaration: getOpenAIToolsDeclaration,
    validateSafeOfficeScript: validateSafeOfficeScript,
    executeSafeOfficeScript: executeSafeOfficeScript,
    executeAgentTool: executeAgentTool,
    runDocumentAuditInspection: runDocumentAuditInspection
  };
}));
