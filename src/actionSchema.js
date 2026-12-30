(function (root) {
  "use strict";

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};

  var MAX_ACTIONS = 20;
  var MAX_TEXT_LENGTH = 50000;
  var MAX_EXCEL_ROWS = 200;
  var MAX_EXCEL_COLS = 30;

  var ALLOWED_ACTION_TYPES = Object.freeze({
    rebuild_formatted_document: true,
    edit_document_content: true,
    rebuildFormattedDocument: true,
    editDocumentContent: true,
    replaceDocument: true,
    replaceSelection: true,
    insertAfterSelection: true,
    replaceExactMatch: true,
    formatSelection: true,
    standardizeFormatting: true,
    updateExcelRange: true,
    writeFormulaPlan: true,
    insertExcelColumn: true,
    setDataValidation: true,
    insertProcessDiagram: true,
    insertMermaidDiagram: true,
    insertImage: true
  });

  var ACTION_TYPE_ALIASES = Object.freeze({
    rebuild_formatted_document: "rebuild_formatted_document",
    rebuildformatteddocument: "rebuild_formatted_document",
    rebuilddocument: "rebuild_formatted_document",
    rebuilddocx: "rebuild_formatted_document",
    formatadministrative: "rebuild_formatted_document",
    formatadministrativedocument: "rebuild_formatted_document",
    edit_document_content: "edit_document_content",
    editdocumentcontent: "edit_document_content",
    editcontent: "edit_document_content",
    editdocument: "edit_document_content",
    replacedocument: "replaceDocument",
    formatdocument: "replaceDocument",
    overwritedocument: "replaceDocument",
    insertdocument: "replaceSelection",
    createdocument: "replaceSelection",
    writedocument: "replaceSelection",
    insertlessonplan: "replaceSelection",
    createlessonplan: "replaceSelection",
    lessonplan: "replaceSelection",
    draftlessonplan: "replaceSelection",
    writelessonplan: "replaceSelection",
    inserttable: "replaceSelection",
    insertcontent: "insertAfterSelection",
    inserttext: "insertAfterSelection",
    appenddocument: "insertAfterSelection",
    appendtext: "insertAfterSelection",
    writeplan: "replaceSelection",
    replaceselection: "replaceSelection",
    insertafterselection: "insertAfterSelection",
    replaceexactmatch: "replaceExactMatch",
    formatselection: "formatSelection",
    standardizeformatting: "standardizeFormatting",
    updateexcelrange: "updateExcelRange",
    writeformulaplan: "writeFormulaPlan",
    insertexcelcolumn: "insertExcelColumn",
    setdatavalidation: "setDataValidation",
    insertprocessdiagram: "insertProcessDiagram",
    insertmermaiddiagram: "insertMermaidDiagram",
    insertimage: "insertImage"
  });

  function sanitizeJsonString(str) {
    if (!str || typeof str !== "string") return str;
    var result = "";
    var inString = false;
    var escaped = false;
    for (var i = 0; i < str.length; i++) {
      var ch = str[i];
      if (ch === '"' && !escaped) {
        inString = !inString;
        result += ch;
      } else if (inString) {
        if (ch === '\\') {
          escaped = !escaped;
          result += ch;
        } else {
          escaped = false;
          if (ch === '\n') {
            result += '\\n';
          } else if (ch === '\r') {
            result += '\\r';
          } else if (ch === '\t') {
            result += '\\t';
          } else {
            result += ch;
          }
        }
      } else {
        result += ch;
      }
    }
    return result;
  }

  // Blacklist các hàm và mẫu nguy hiểm cho công thức Excel
  var DANGEROUS_FORMULA_PATTERNS = [
    /\bWEBSERVICE\s*\(/i,
    /\bFILTERXML\s*\(/i,
    /\bHYPERLINK\s*\(/i,
    /\bCALL\s*\(/i,
    /\bREGISTER\s*\(/i,
    /\bEXEC\s*\(/i,
    /\bCMD\s*\(/i,
    /\bSHELL\s*\(/i,
    /\bPOWERSHELL\s*\(/i,
    /\bMSHTA\s*\(/i,
    /\bREG\s*\(/i,
    /\|/ // Chặn DDE pipe syntax
  ];

  // Chặn tham chiếu file ngoài (external workbook refs) hoặc URL
  var EXTERNAL_REF_PATTERNS = [
    /\[[^\]]+\.xl[a-z0-9]*\]/i,
    /https?:\/\//i,
    /ftp:\/\//i,
    /\\\\[^\\]+\\/i
  ];

  // Các hàm mới của Office 365 / Excel 2021 không chạy được trên Excel 2019
  var UNSUPPORTED_EXCEL_2019_FUNCTIONS = [
    /\bXLOOKUP\s*\(/i,
    /\bXMATCH\s*\(/i,
    /\bFILTER\s*\(/i,
    /\bSORT\s*\(/i,
    /\bSORTBY\s*\(/i,
    /\bUNIQUE\s*\(/i,
    /\bSEQUENCE\s*\(/i,
    /\bRANDARRAY\s*\(/i,
    /\bLAMBDA\s*\(/i,
    /\bLET\s*\(/i,
    /\bMAP\s*\(/i,
    /\bREDUCE\s*\(/i,
    /\bSCAN\s*\(/i,
    /\bMAKEARRAY\s*\(/i,
    /\bBYROW\s*\(/i,
    /\bBYCOL\s*\(/i,
    /\bCHOOSEROWS\s*\(/i,
    /\bCHOOSECOLS\s*\(/i,
    /\bTOCOL\s*\(/i,
    /\bTOROW\s*\(/i,
    /\bWRAPROWS\s*\(/i,
    /\bWRAPCOLS\s*\(/i,
    /\bTAKE\s*\(/i,
    /\bDROP\s*\(/i,
    /\bEXPAND\s*\(/i
  ];

  function validateSafeFormula(formulaStr) {
    if (typeof formulaStr !== "string") {
      return { isValid: false, error: "Công thức phải là dạng chuỗi ký tự." };
    }
    var trimmed = formulaStr.trim();
    if (trimmed.length < 2 || trimmed.charAt(0) !== "=") {
      return { isValid: false, error: "Công thức bắt buộc phải bắt đầu bằng dấu '='." };
    }
    var content = trimmed.substring(1).trim();
    if (!content) {
      return { isValid: false, error: "Công thức không được để rỗng." };
    }

    for (var d = 0; d < DANGEROUS_FORMULA_PATTERNS.length; d++) {
      if (DANGEROUS_FORMULA_PATTERNS[d].test(content)) {
        return { isValid: false, error: "Công thức chứa hàm hoặc ký tự không an toàn bị cấm." };
      }
    }

    for (var e = 0; e < EXTERNAL_REF_PATTERNS.length; e++) {
      if (EXTERNAL_REF_PATTERNS[e].test(content)) {
        return { isValid: false, error: "Công thức không được tham chiếu tới file hoặc URL bên ngoài." };
      }
    }

    for (var u = 0; u < UNSUPPORTED_EXCEL_2019_FUNCTIONS.length; u++) {
      if (UNSUPPORTED_EXCEL_2019_FUNCTIONS[u].test(content)) {
        return { isValid: false, error: "Công thức chứa hàm mới không tương thích với Excel 2019." };
      }
    }

    return { isValid: true, formula: trimmed };
  }

  var MAX_MERMAID_SOURCE_CHARS = 25000;
  var MAX_MERMAID_SVG_CHARS = 500000;

  function isUnsafeMermaidCode(code) {
    if (!code || typeof code !== "string") return true;
    if (code.length > MAX_MERMAID_SOURCE_CHARS) return true;
    var raw = code.trim();
    if (!raw) return true;

    // Reject ALL Mermaid directives matching %%{ ... }%%
    if (/%%\{[\s\S]*?\}%%/.test(raw)) {
      return true;
    }

    if (/securityLevel\s*[:=]/i.test(raw)) {
      return true;
    }

    if (/<script\b|javascript:|onerror\s*=|onload\s*=|onclick\s*=|eval\s*\(|<iframe\b|<foreignObject\b/i.test(raw)) {
      return true;
    }

    return false;
  }

  function validateMermaidInput(code) {
    if (!code || typeof code !== "string") {
      return { valid: false, error: "Mã Mermaid trống hoặc không hợp lệ." };
    }
    if (code.length > MAX_MERMAID_SOURCE_CHARS) {
      return { valid: false, error: "Mã Mermaid vượt quá kích thước cho phép (" + MAX_MERMAID_SOURCE_CHARS + " ký tự)." };
    }
    var raw = code.trim();
    if (!raw) {
      return { valid: false, error: "Mã Mermaid trống." };
    }

    // Reject ALL Mermaid directives matching %%{ ... }%%
    if (/%%\{[\s\S]*?\}%%/.test(raw)) {
      return { valid: false, error: "Chỉ thị cấu hình Mermaid (%%{...}%%) bị cấm vì lý do an toàn bảo mật." };
    }

    if (/securityLevel\s*[:=]/i.test(raw)) {
      return { valid: false, error: "Mã Mermaid chứa chỉ thị thay đổi securityLevel bị chặn vì lý do bảo mật." };
    }

    if (/<script\b|javascript:|onerror\s*=|onload\s*=|onclick\s*=|eval\s*\(|<iframe\b|<foreignObject\b/i.test(raw)) {
      return { valid: false, error: "Mã Mermaid chứa mã thực thi nguy hiểm." };
    }

    return { valid: true, code: raw };
  }

  function validateRenderedMermaidSvg(svg) {
    if (!svg || typeof svg !== "string") {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (svg.length > MAX_MERMAID_SVG_CHARS) {
      return { valid: false, error: "MERMAID_OUTPUT_TOO_LARGE" };
    }
    if (!/<svg\b[^>]*>/i.test(svg) || !/<\/svg>/i.test(svg)) {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (/<script\b/i.test(svg) || /<iframe\b/i.test(svg) || /<foreignObject\b/i.test(svg)) {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (/on[a-z]+\s*=/i.test(svg) || /javascript:/i.test(svg)) {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (/(?:href|src|xlink:href)\s*=\s*["']\s*(?:https?:|\/\/)/i.test(svg)) {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (/url\(\s*["']?\s*(?:https?:|\/\/)/i.test(svg)) {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    return { valid: true, svg: svg };
  }

  function safeTrim(value) {
    return value === null || value === undefined ? "" : String(value).trim();
  }

  function validateAction(action, index) {
    if (!action || typeof action !== "object") return null;

    var rawType = safeTrim(action.type || action.actionType || action.action);
    var normKey = rawType.toLowerCase().replace(/[-_\s]/g, "");
    var type = ACTION_TYPE_ALIASES[normKey] || rawType;

    if (!ALLOWED_ACTION_TYPES[type]) {
      if (action.newText || action.text || action.lessonPlan || action.document || action.markdown || action.content || action.docText) {
        type = "replaceSelection";
      } else {
        return null;
      }
    }

    var reason = safeTrim(action.reason) || "Đề xuất chỉnh sửa từ AI";

    var validated = {
      type: type,
      reason: reason
    };

    if (type === "rebuild_formatted_document" || type === "rebuildFormattedDocument") {
      validated.type = "rebuild_formatted_document";
      var rawBlocks = Array.isArray(action.blocks) ? action.blocks : (Array.isArray(action.semanticBlocks) ? action.semanticBlocks : null);
      if (rawBlocks) {
        var cleanBlocks = [];
        for (var b = 0; b < rawBlocks.length; b++) {
          var blk = rawBlocks[b];
          if (blk && typeof blk === "object") {
            cleanBlocks.push(blk);
          }
        }
        if (cleanBlocks.length > 0) {
          validated.blocks = cleanBlocks;
        }
      }

      if (action.base64 || action.base64Docx || action.data) {
        validated.base64 = safeTrim(action.base64 || action.base64Docx || action.data);
      }
      if (action.options && typeof action.options === "object") {
        validated.options = action.options;
      }
      if (action.text || action.content) {
        validated.text = safeTrim(action.text || action.content);
      }

      if (!validated.blocks && !validated.base64 && !validated.text) return null;
    } else if (type === "edit_document_content" || type === "editDocumentContent") {
      validated.type = "edit_document_content";
      var editMode = safeTrim(action.editMode || action.mode || "").toLowerCase();
      if (editMode === "replaceexactmatch" || editMode === "exactmatch" || action.findText || action.oldText || action.find) {
        validated.editMode = "replaceExactMatch";
        validated.findText = safeTrim(action.findText || action.oldText || action.find || action.search || action.targetText);
        var rVal = action.replaceText !== undefined ? action.replaceText : (action.newText !== undefined ? action.newText : (action.text || ""));
        validated.replaceText = String(rVal || "");
        validated.occurrenceIndex = typeof action.occurrenceIndex === "number" ? Math.max(0, Math.floor(action.occurrenceIndex)) : 0;
        if (!validated.findText) return null;
      } else if (editMode === "insertafterselection" || editMode === "insertafter" || editMode === "append") {
        validated.editMode = "insertAfterSelection";
        var insVal = action.text !== undefined ? action.text : (action.newText !== undefined ? action.newText : (action.content || ""));
        validated.text = String(insVal || "");
        if (!validated.text.trim()) return null;
      } else if (editMode === "replacedocument" || editMode === "replaceall") {
        validated.editMode = "replaceDocument";
        var docVal = action.newText !== undefined ? action.newText : (action.text !== undefined ? action.text : (action.content || ""));
        validated.newText = String(docVal || "");
        if (!validated.newText.trim()) return null;
      } else {
        validated.editMode = "replaceSelection";
        var selVal = action.newText !== undefined ? action.newText : (action.text !== undefined ? action.text : (action.content || ""));
        validated.newText = String(selVal || "");
        if (!validated.newText.trim()) return null;
      }
    } else if (type === "replaceSelection" || type === "replaceDocument") {
      var rawNewText = action.newText !== undefined && action.newText !== null ? action.newText :
                       (action.text !== undefined && action.text !== null ? action.text :
                       (action.replaceText !== undefined && action.replaceText !== null ? action.replaceText :
                       (action.content !== undefined && action.content !== null ? action.content :
                       (action.lessonPlan !== undefined && action.lessonPlan !== null ? action.lessonPlan :
                       (action.document !== undefined && action.document !== null ? action.document :
                       (action.markdown !== undefined && action.markdown !== null ? action.markdown :
                       (action.plan !== undefined && action.plan !== null ? action.plan :
                       (action.docText !== undefined && action.docText !== null ? action.docText :
                       (action.replacement !== undefined && action.replacement !== null ? action.replacement :
                       (action.replacementText !== undefined && action.replacementText !== null ? action.replacementText :
                       (action.body !== undefined && action.body !== null ? action.body :
                       (action.value !== undefined && action.value !== null ? action.value : ""))))))))))));

      if (Array.isArray(rawNewText)) {
        rawNewText = rawNewText.map(function (line) {
          if (typeof line === "object" && line !== null) {
            return line.text || line.content || line.value || JSON.stringify(line);
          }
          return String(line);
        }).join("\n");
      } else if (typeof rawNewText === "object" && rawNewText !== null) {
        rawNewText = rawNewText.text || rawNewText.content || rawNewText.value || JSON.stringify(rawNewText);
      }

      var cleanedNewText = String(rawNewText || "");
      var htmlVal = action.html ? String(action.html) : "";

      // Không cho phép tạo action thay thế rỗng làm hỏng văn bản hoặc quăng lỗi InvalidArgument
      if (!cleanedNewText.trim() && !htmlVal.trim()) return null;

      validated.newText = cleanedNewText;
      if (htmlVal) validated.html = htmlVal;
      if (action.oldText) validated.oldText = String(action.oldText);
    } else if (type === "insertAfterSelection") {
      var rawText = action.text !== undefined && action.text !== null ? action.text :
                    (action.newText !== undefined && action.newText !== null ? action.newText :
                    (action.replaceText !== undefined && action.replaceText !== null ? action.replaceText :
                    (action.content !== undefined && action.content !== null ? action.content :
                    (action.lessonPlan !== undefined && action.lessonPlan !== null ? action.lessonPlan :
                    (action.document !== undefined && action.document !== null ? action.document :
                    (action.markdown !== undefined && action.markdown !== null ? action.markdown :
                    (action.plan !== undefined && action.plan !== null ? action.plan :
                    (action.docText !== undefined && action.docText !== null ? action.docText :
                    (action.replacement !== undefined && action.replacement !== null ? action.replacement :
                    (action.replacementText !== undefined && action.replacementText !== null ? action.replacementText :
                    (action.body !== undefined && action.body !== null ? action.body :
                    (action.value !== undefined && action.value !== null ? action.value : ""))))))))))));

      if (Array.isArray(rawText)) {
        rawText = rawText.map(function (line) {
          if (typeof line === "object" && line !== null) {
            return line.text || line.content || line.value || JSON.stringify(line);
          }
          return String(line);
        }).join("\n");
      } else if (typeof rawText === "object" && rawText !== null) {
        rawText = rawText.text || rawText.content || rawText.value || JSON.stringify(rawText);
      }

      var cleanedText = String(rawText || "");
      var htmlVal2 = action.html ? String(action.html) : "";

      if (!cleanedText.trim() && !htmlVal2.trim()) return null;

      validated.text = cleanedText;
      if (htmlVal2) validated.html = htmlVal2;
    } else if (type === "replaceExactMatch") {
      var findText = safeTrim(action.findText || action.oldText || action.find || action.search || action.targetText);
      if (!findText) return null;
      validated.findText = findText;

      var rawRepl = action.replaceText !== undefined && action.replaceText !== null ? action.replaceText :
                    (action.newText !== undefined && action.newText !== null ? action.newText :
                    (action.text !== undefined && action.text !== null ? action.text :
                    (action.replacement !== undefined && action.replacement !== null ? action.replacement :
                    (action.content !== undefined && action.content !== null ? action.content : ""))));

      if (Array.isArray(rawRepl)) {
        rawRepl = rawRepl.map(function (l) { return typeof l === "object" && l ? (l.text || JSON.stringify(l)) : String(l); }).join("\n");
      } else if (typeof rawRepl === "object" && rawRepl !== null) {
        rawRepl = rawRepl.text || rawRepl.content || JSON.stringify(rawRepl);
      }

      validated.replaceText = String(rawRepl || "");
      validated.occurrenceIndex = typeof action.occurrenceIndex === "number" ? Math.max(0, Math.floor(action.occurrenceIndex)) : 0;
    } else if (type === "formatSelection") {
      var format = action.format || {};
      validated.format = {
        bold: typeof format.bold === "boolean" ? format.bold : undefined,
        italic: typeof format.italic === "boolean" ? format.italic : undefined,
        heading: ["Heading1", "Heading2", "Heading3", "Normal"].indexOf(format.heading) >= 0 ? format.heading : undefined,
        align: ["left", "center", "right", "justify"].indexOf(format.align) >= 0 ? format.align : undefined
      };
    } else if (type === "standardizeFormatting") {
      var validScopes = ["document", "usedRange", "selection", "all"];
      if (action.scope && validScopes.indexOf(action.scope) >= 0) {
        validated.scope = action.scope;
      } else {
        validated.scope = (action.host && safeTrim(action.host).toLowerCase() === "excel") ? "usedRange" : "document";
      }
      validated.fontName = action.fontName ? safeTrim(action.fontName) : "Times New Roman";
      if (typeof action.lineSpacing === "number") {
        if (action.lineSpacing >= 1 && action.lineSpacing <= 3) {
          validated.lineSpacing = action.lineSpacing;
        } else {
          validated.lineSpacing = Math.max(12, Math.min(36, action.lineSpacing));
        }
      } else {
        validated.lineSpacing = 18;
      }
      validated.cleanSpaces = action.cleanSpaces !== false;
      validated.autofit = action.autofit !== false;
      validated.host = action.host ? safeTrim(action.host) : null;
    } else if (type === "updateExcelRange") {
      if (!Array.isArray(action.values) || action.values.length === 0) return null;
      var rawValues = action.values.slice(0, MAX_EXCEL_ROWS);
      // Khóa an toàn: updateExcelRange chỉ dành cho giá trị thường, cấm ghi công thức
      var sanitizedValues = [];
      for (var r = 0; r < rawValues.length; r++) {
        var row = Array.isArray(rawValues[r]) ? rawValues[r].slice(0, MAX_EXCEL_COLS) : [];
        var sanitizedRow = [];
        for (var c = 0; c < row.length; c++) {
          var val = row[c];
          if (typeof val === "string" && val.length > 0 && val.charAt(0) === "=") {
            // Escape công thức thành chuỗi text thuần
            sanitizedRow.push("'" + val);
          } else {
            sanitizedRow.push(val);
          }
        }
        sanitizedValues.push(sanitizedRow);
      }
      validated.values = sanitizedValues;
      validated.rangeAddress = action.rangeAddress ? safeTrim(action.rangeAddress) : (action.targetAddress ? safeTrim(action.targetAddress) : null);
      validated.targetAddress = validated.rangeAddress;
      validated.sheetName = action.sheetName ? safeTrim(action.sheetName) : null;
      validated.fingerprint = action.fingerprint ? safeTrim(action.fingerprint) : (action.targetFingerprint ? safeTrim(action.targetFingerprint) : null);
      validated.preserveFormulas = action.preserveFormulas !== false;
    } else if (type === "writeFormulaPlan") {
      var sheetName = safeTrim(action.sheetName);
      var targetAddress = safeTrim(action.targetAddress);
      if (!sheetName || !targetAddress) return null;

      var formulaInput = action.formulasR1C1 || action.formulaR1C1 || action.formula;
      if (!formulaInput) return null;

      var singleFormula = typeof formulaInput === "string" ? formulaInput : (Array.isArray(formulaInput) && formulaInput[0] ? String(formulaInput[0][0] || formulaInput[0]) : "");
      var safeCheck = validateSafeFormula(singleFormula);
      if (!safeCheck.isValid) return null;

      validated.sheetName = sheetName;
      validated.targetAddress = targetAddress;
      validated.formulasR1C1 = safeCheck.formula;
      validated.oldFormula = action.oldFormula ? safeTrim(action.oldFormula) : (action.oldFormulaPreview ? safeTrim(action.oldFormulaPreview) : "");
      validated.newFormula = action.newFormula ? safeTrim(action.newFormula) : (action.newFormulaPreview ? safeTrim(action.newFormulaPreview) : safeCheck.formula);
      validated.overwriteMode = ["all", "emptyOnly", "errorsOnly"].indexOf(action.overwriteMode) >= 0 ? action.overwriteMode : "all";
      validated.fingerprint = action.fingerprint ? safeTrim(action.fingerprint) : (action.targetFingerprint ? safeTrim(action.targetFingerprint) : null);
    } else if (type === "insertExcelColumn") {
      var insSheet = safeTrim(action.sheetName);
      var header = safeTrim(action.header || action.headerTitle);
      if (!insSheet || !header) return null;

      var insFormulaInput = action.formulasR1C1 || action.formulaR1C1 || action.formula;
      if (!insFormulaInput) return null;

      var insSingle = typeof insFormulaInput === "string" ? insFormulaInput : (Array.isArray(insFormulaInput) && insFormulaInput[0] ? String(insFormulaInput[0][0] || insFormulaInput[0]) : "");
      var insSafeCheck = validateSafeFormula(insSingle);
      if (!insSafeCheck.isValid) return null;

      var colIdx = typeof action.insertIndex === "number" ? action.insertIndex : (typeof action.columnIndex === "number" ? action.columnIndex : null);

      validated.sheetName = insSheet;
      validated.header = header;
      validated.headerTitle = header;
      validated.formulasR1C1 = insSafeCheck.formula;
      validated.insertIndex = typeof colIdx === "number" ? Math.max(0, Math.floor(colIdx)) : null;
      validated.columnIndex = validated.insertIndex;
      validated.insertAfterColumn = action.insertAfterColumn ? safeTrim(action.insertAfterColumn).toUpperCase() : null;
      validated.fingerprint = action.fingerprint ? safeTrim(action.fingerprint) : (action.targetFingerprint ? safeTrim(action.targetFingerprint) : null);
    } else if (type === "setDataValidation") {
      var dvSheet = safeTrim(action.sheetName);
      var dvTarget = safeTrim(action.targetAddress);
      if (!dvSheet || !dvTarget) return null;

      var rawType = safeTrim(action.validationType || (action.prompt && !action.source && !action.formula1 ? "none" : "list")).toLowerCase();
      var vType = "list";
      if (rawType === "wholenumber") vType = "wholeNumber";
      else if (rawType === "decimal") vType = "decimal";
      else if (rawType === "date") vType = "date";
      else if (rawType === "textlength") vType = "textLength";
      else if (rawType === "custom") vType = "custom";
      else if (rawType === "list") vType = "list";
      else if (rawType === "none" || rawType === "promptonly") vType = "none";
      else return null;

      var rawSource = action.source !== undefined && action.source !== null ? action.source :
                      (action.formula1 !== undefined && action.formula1 !== null ? action.formula1 :
                      (action.formula !== undefined && action.formula !== null ? action.formula : ""));

      if (Array.isArray(rawSource)) {
        rawSource = rawSource.map(function (item) {
          return Array.isArray(item) ? item.join(", ") : String(item);
        }).join(", ");
      }

      var sourceStr = safeTrim(rawSource);
      if (!sourceStr && vType !== "none") return null;

      if (sourceStr) {
        // Kiểm tra an toàn công thức nếu bắt đầu bằng '='
        if (sourceStr.charAt(0) === "=") {
          var safeCheck = validateSafeFormula(sourceStr);
          if (!safeCheck.isValid) return null;
          sourceStr = safeCheck.formula;
        } else {
          // Ràng buộc custom bắt buộc phải là công thức bắt đầu bằng '='
          if (vType === "custom") return null;
          // Chặn DDE pipe injection và các mẫu hàm nguy hiểm
          if (/\|/.test(sourceStr)) return null;
          for (var dp = 0; dp < DANGEROUS_FORMULA_PATTERNS.length; dp++) {
            if (DANGEROUS_FORMULA_PATTERNS[dp].test(sourceStr)) return null;
          }
        }
      }

      var formula2Str = null;
      if (action.formula2 !== undefined && action.formula2 !== null && safeTrim(action.formula2) !== "") {
        var f2Raw = safeTrim(action.formula2);
        if (f2Raw.charAt(0) === "=") {
          var f2Check = validateSafeFormula(f2Raw);
          if (!f2Check.isValid) return null;
          formula2Str = f2Check.formula;
        } else {
          if (/\|/.test(f2Raw)) return null;
          formula2Str = f2Raw;
        }
      }

      var op = "Between";
      if (action.operator) {
        var opStr = safeTrim(action.operator);
        var validOps = ["Between", "NotBetween", "EqualTo", "NotEqualTo", "GreaterThan", "LessThan", "GreaterThanOrEqualTo", "LessThanOrEqualTo"];
        for (var vo = 0; vo < validOps.length; vo++) {
          if (validOps[vo].toLowerCase() === opStr.toLowerCase()) {
            op = validOps[vo];
            break;
          }
        }
      }

      var promptObj = null;
      if (action.prompt && typeof action.prompt === "object") {
        var pTitle = safeTrim(action.prompt.title);
        var pMsg = safeTrim(action.prompt.message);
        if (pTitle || pMsg || action.prompt.showPrompt !== undefined) {
          promptObj = {
            showPrompt: action.prompt.showPrompt !== false,
            title: pTitle,
            message: pMsg
          };
        }
      }

      var errorAlertObj = null;
      if (action.errorAlert && typeof action.errorAlert === "object") {
        var eTitle = safeTrim(action.errorAlert.title);
        var eMsg = safeTrim(action.errorAlert.message);
        var rawStyle = safeTrim(action.errorAlert.style).toLowerCase();
        var eStyle = "Stop";
        if (rawStyle === "warning") eStyle = "Warning";
        else if (rawStyle === "information" || rawStyle === "info") eStyle = "Information";
        if (eTitle || eMsg || action.errorAlert.showAlert !== undefined) {
          errorAlertObj = {
            showAlert: action.errorAlert.showAlert !== false,
            style: eStyle,
            title: eTitle,
            message: eMsg
          };
        }
      }

      validated.sheetName = dvSheet;
      validated.targetAddress = dvTarget;
      validated.validationType = vType;
      validated.source = sourceStr;
      validated.formula1 = sourceStr;
      if (formula2Str) validated.formula2 = formula2Str;
      if (vType !== "list" && vType !== "custom") validated.operator = op;
      if (promptObj) validated.prompt = promptObj;
      if (errorAlertObj) validated.errorAlert = errorAlertObj;
      validated.allowBlank = action.allowBlank !== false && action.ignoreBlanks !== false;
      validated.showDropdown = action.showDropdown !== false && action.inList !== false;
      validated.fingerprint = action.fingerprint ? safeTrim(action.fingerprint) : (action.targetFingerprint ? safeTrim(action.targetFingerprint) : null);
    } else if (type === "insertProcessDiagram") {
      validated.title = safeTrim(action.title);
      var orientation = safeTrim(action.orientation).toLowerCase();
      validated.orientation = (orientation === "horizontal" || orientation === "swimlane") ? orientation : "vertical";
      if (Array.isArray(action.lanes)) {
        validated.lanes = action.lanes.map(safeTrim).filter(Boolean).slice(0, 6);
      }

      if (Array.isArray(action.steps) && action.steps.length > 0) {
        validated.steps = action.steps.slice(0, 20).map(function (s, sIdx) {
          if (!s || typeof s !== "object") {
            return { step: "BƯỚC " + (sIdx + 1), title: String(s || ""), actor: "", action: "", outcome: "", badgeColor: "" };
          }
          var stepObj = {
            step: safeTrim(s.step) || ("BƯỚC " + (sIdx + 1)),
            title: safeTrim(s.title) || "Nhiệm vụ",
            actor: safeTrim(s.actor || s.person || s.assignee || ""),
            action: safeTrim(s.action || s.detail || s.description || ""),
            outcome: safeTrim(s.outcome || s.result || s.decision || ""),
            badgeColor: safeTrim(s.badgeColor || s.color || "")
          };
          if (s.icon) stepObj.icon = safeTrim(s.icon);
          if (s.isDecision !== undefined) stepObj.isDecision = !!s.isDecision;
          if (s.noAction) stepObj.noAction = safeTrim(s.noAction);
          if (s.noReturnStep !== undefined && s.noReturnStep !== null) stepObj.noReturnStep = s.noReturnStep;
          if (s.yesTargetStep !== undefined && s.yesTargetStep !== null) stepObj.yesTargetStep = s.yesTargetStep;
          return stepObj;
        });
      } else {
        validated.steps = [];
      }

      if (action.html) {
        validated.html = String(action.html);
      }

      var mCode = action.mermaidCode ? safeTrim(action.mermaidCode) : (action.mermaid ? safeTrim(action.mermaid) : "");
      if (mCode && !isUnsafeMermaidCode(mCode)) {
        validated.mermaidCode = mCode;
      }
    } else if (type === "insertMermaidDiagram") {
      validated.title = safeTrim(action.title) || "Sơ đồ Mermaid";
      var mCodeOnly = action.mermaidCode ? safeTrim(action.mermaidCode) : (action.code ? safeTrim(action.code) : (action.mermaid ? safeTrim(action.mermaid) : ""));
      if (!mCodeOnly || isUnsafeMermaidCode(mCodeOnly)) return null;
      validated.mermaidCode = mCodeOnly;
      validated.code = mCodeOnly;
    } else if (type === "insertImage") {
      var imgBase64 = action.imageBase64 ? safeTrim(action.imageBase64) : (action.base64 ? safeTrim(action.base64) : (action.image ? safeTrim(action.image) : ""));
      if (!imgBase64) return null;
      validated.imageBase64 = imgBase64;
      validated.title = safeTrim(action.title) || "Hình ảnh";
      if (action.caption) validated.caption = safeTrim(action.caption);
    }

    return validated;
  }

  function validateActionPayload(payload) {
    if (!payload || typeof payload !== "object") {
      return { message: safeTrim(payload), hasActions: false, actions: [] };
    }

    var message = typeof payload.message === "string" ? payload.message.trim() : (typeof payload.reply === "string" ? payload.reply.trim() : "");
    var rawActions = Array.isArray(payload.actions) ? payload.actions : [];

    // Tự động cắt tối đa MAX_ACTIONS, không bao giờ quăng lỗi làm hỏng toàn bộ tin nhắn
    if (rawActions.length > MAX_ACTIONS) {
      rawActions = rawActions.slice(0, MAX_ACTIONS);
    }

    var validatedActions = [];
    for (var i = 0; i < rawActions.length; i++) {
      var valid = validateAction(rawActions[i], i);
      if (valid) {
        validatedActions.push(valid);
      }
    }

    // Fallback thông minh: nếu không có action hợp lệ nhưng payload chứa văn bản soạn thảo / giáo án
    if (validatedActions.length === 0) {
      var fallbackDocText = payload.lessonPlan || payload.document || payload.newText || payload.content || payload.markdown || payload.docText;
      if (typeof fallbackDocText === "string" && fallbackDocText.trim()) {
        var synthAction = validateAction({
          type: "replaceSelection",
          reason: payload.reason || "Chèn nội dung đã soạn thảo vào tài liệu Word",
          newText: fallbackDocText.trim()
        }, 0);
        if (synthAction) validatedActions.push(synthAction);
      }
    }

    return {
      message: message || (validatedActions.length > 0 ? "Dưới đây là các đề xuất chỉnh sửa văn bản:" : ""),
      hasActions: validatedActions.length > 0,
      actions: validatedActions
    };
  }

  function tryParseJson(str) {
    if (!str || typeof str !== "string") return null;
    try {
      return JSON.parse(str);
    } catch (_) {
      try {
        return JSON.parse(sanitizeJsonString(str));
      } catch (_) {
        return null;
      }
    }
  }

  function extractJsonFromText(rawText) {
    if (!rawText || typeof rawText !== "string") return null;
    var text = rawText.trim();

    // 1. Thử parse trực tiếp nếu là JSON hợp lệ
    if ((text.charAt(0) === "{" && text.charAt(text.length - 1) === "}") ||
        (text.charAt(0) === "[" && text.charAt(text.length - 1) === "]")) {
      var p1 = tryParseJson(text);
      if (p1) return p1;
    }

    // 2. Tìm khối codeblock ```json ... ``` hoặc ``` ... ```
    var blockMatch = text.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
    if (blockMatch && blockMatch[1]) {
      var p2 = tryParseJson(blockMatch[1].trim());
      if (p2) return p2;
    }

    // 3. Tìm vùng mở ngoặc { ... } lớn nhất trong văn bản
    var firstBrace = text.indexOf("{");
    var lastBrace = text.lastIndexOf("}");
    if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
      var candidate = text.substring(firstBrace, lastBrace + 1);
      var p3 = tryParseJson(candidate);
      if (p3) return p3;
    }

    return null;
  }

  function parseAIResponse(rawText) {
    if (!rawText || typeof rawText !== "string") {
      return { message: "", hasActions: false, actions: [] };
    }

    try {
      var jsonCandidate = extractJsonFromText(rawText);
      if (jsonCandidate && typeof jsonCandidate === "object") {
        if (Array.isArray(jsonCandidate)) {
          return validateActionPayload({ message: "AI đề xuất các chỉnh sửa sau:", actions: jsonCandidate });
        }
        if (jsonCandidate.actions || jsonCandidate.type) {
          if (!jsonCandidate.actions && jsonCandidate.type) {
            jsonCandidate = { message: jsonCandidate.message || "Đề xuất chỉnh sửa:", actions: [jsonCandidate] };
          }
          return validateActionPayload(jsonCandidate);
        }
        if (jsonCandidate.message || jsonCandidate.reply) {
          return validateActionPayload(jsonCandidate);
        }
      }
    } catch (err) {
      console.warn("Lỗi parseAIResponse:", err);
    }

    // Không chứa lệnh JSON -> Trả về chat phản hồi thuần túy
    return {
      message: rawText.trim(),
      hasActions: false,
      actions: []
    };
  }

  var ActionSchema = {
    ALLOWED_ACTION_TYPES: ALLOWED_ACTION_TYPES,
    MAX_ACTIONS: MAX_ACTIONS,
    MAX_MERMAID_SOURCE_CHARS: MAX_MERMAID_SOURCE_CHARS,
    MAX_MERMAID_SVG_CHARS: MAX_MERMAID_SVG_CHARS,
    validateAction: validateAction,
    validateActionPayload: validateActionPayload,
    parseAIResponse: parseAIResponse,
    extractJsonFromText: extractJsonFromText,
    validateSafeFormula: validateSafeFormula,
    validateMermaidInput: validateMermaidInput,
    isUnsafeMermaidCode: isUnsafeMermaidCode,
    validateRenderedMermaidSvg: validateRenderedMermaidSvg
  };

  OfficeTools.ActionSchema = ActionSchema;

  if (typeof module !== "undefined" && module.exports) {
    module.exports = ActionSchema;
  }
}(typeof globalThis !== "undefined" ? globalThis : this));
