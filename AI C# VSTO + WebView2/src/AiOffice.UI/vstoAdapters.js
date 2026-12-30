(function (root) {
  "use strict";

  var vstoCall = root.__vstoCall;
  var onVstoEvent = root.__vstoOnEvent;
  if (typeof vstoCall !== "function") return;

  var OfficeTools = root.OfficeTools = root.OfficeTools || {};
  var BaseWorkbookScanner = OfficeTools.WorkbookScanner || {};

  function scopedWrite(action, input) {
    var scope = Date.now().toString(36) + "-" + Math.random().toString(36).slice(2);
    var documentContext = root.Office && root.Office.context && root.Office.context.document;
    var documentKey = documentContext && documentContext.documentKey;
    var unsubscribe = typeof onVstoEvent === "function" ? onVstoEvent("office_write_confirm_request", function (request, event) {
      if (!request || !request.id || request.scope !== scope || !event || !event.runId) return;
      var approved = false;
      try {
        approved = !!(documentContext && documentContext.documentKey === documentKey &&
          typeof root.confirm === "function" && root.confirm([request.title, request.previewText, request.warning].filter(Boolean).join("\n\n")));
      } catch (_) {}
      vstoCall("resolve_agent_confirmation", { id: request.id, runId: event.runId, approved: approved }).catch(function () {});
    }) : function () {};
    var payload = Object.assign({}, input, { documentKey: documentKey, confirmationScope: scope });
    return vstoCall(action, payload).then(function (result) {
      unsubscribe();
      return result;
    }, function (error) {
      unsubscribe();
      throw error;
    });
  }

  // Override WordEditAdapter with native VSTO COM backend
  OfficeTools.WordEditAdapter = {
    applyReplaceSelection: function (newText) {
      return scopedWrite("word_replace_selection", { text: String(newText || "") });
    },
    applyInsertAfterSelection: function (text) {
      return vstoCall("word_insert_after_selection", { text: String(text || "") });
    },
    applyReplaceDocument: function (newText) {
      return scopedWrite("word_replace_document", { text: String(newText || "") });
    },
    applyReplaceExactMatch: function (findText, replaceText, occurrenceIndex) {
      return vstoCall("word_replace_exact_match", {
        findText: String(findText || ""),
        replaceText: String(replaceText || ""),
        occurrenceIndex: Number(occurrenceIndex || 0)
      });
    },
    applyFormatSelection: function (format) {
      return vstoCall("word_format_selection", format || {});
    },
    applyStandardFormatWord: function (options) {
      return vstoCall("word_standard_format", options || {});
    },
    insertFormattedWord: function (action) {
      return scopedWrite("word_insert_formatted", { placement: action.placement, profile: action.profile, blocks: action.blocks });
    },
    applyRebuildFormattedDocument: function (base64OrAction, options) {
      if (typeof base64OrAction === "string") {
        return scopedWrite("word_rebuild_docx", { base64: base64OrAction, options: options || {} });
      }
      return scopedWrite("word_rebuild_docx", Object.assign({}, base64OrAction || {}, { options: options || {} }));
    },
    applyInsertImage: function (base64Image, options) {
      var opts = options || {};
      var payload = {
        imageBase64: String(base64Image || ""),
        altTextTitle: opts.altTextTitle || "Hình ảnh"
      };
      if (opts.imagePath !== undefined && opts.imagePath !== null && opts.imagePath !== "") {
        payload.imagePath = String(opts.imagePath);
      }
      if (opts.widthCm !== undefined && opts.widthCm !== null) {
        payload.widthCm = Number(opts.widthCm);
      }
      if (opts.heightCm !== undefined && opts.heightCm !== null) {
        payload.heightCm = Number(opts.heightCm);
      }
      if (opts.lockAspectRatio !== undefined && opts.lockAspectRatio !== null) {
        payload.lockAspectRatio = Boolean(opts.lockAspectRatio);
      }
      if (opts.align !== undefined && opts.align !== null && opts.align !== "") {
        payload.align = String(opts.align);
      }
      if (opts.wrapType !== undefined && opts.wrapType !== null && opts.wrapType !== "") {
        payload.wrapType = String(opts.wrapType);
      }
      if (opts.paragraphIndex !== undefined && opts.paragraphIndex !== null) {
        payload.paragraphIndex = Number(opts.paragraphIndex);
      }
      return vstoCall("word_insert_image", payload);
    },
    insertChart: function (req) {
      return vstoCall("word_insert_chart", req || {});
    },
    insertSmartArt: function (req) {
      return vstoCall("word_insert_smartart", req || {});
    },
    insertShape: function (req) {
      return vstoCall("word_insert_shape", req || {});
    },
    manageWordShapes: function (payload) {
      return vstoCall("word_manage_shapes", payload || {});
    },
    insertWordElement: function (req) {
      return vstoCall("word_insert_utility", req || {});
    },
    applyInsertProcessDiagram: function (diagramAction) {
      return vstoCall("word_insert_process_diagram", diagramAction || {});
    },
    insertWordTable: function (tableAction) {
      return vstoCall("word_insert_table", tableAction || {});
    },
    insertDocxSection: function (sectionReq) {
      var req = Object.assign({}, sectionReq || {});
      if (sectionReq && sectionReq.filePath !== undefined && sectionReq.filePath !== null && sectionReq.filePath !== "") {
        req.filePath = String(sectionReq.filePath);
      }
      return vstoCall("word_insert_docx_section", req);
    },
    inspectDocumentRange: function (req) {
      return vstoCall("word_inspect_range", req || {});
    },
    editWordParagraphs: function (req) {
      return scopedWrite("word_edit_paragraphs", req || {});
    },
    editWordTable: function (req) {
      return vstoCall("word_edit_table", req || {});
    },
    applyWordLayoutAction: function (req) {
      return vstoCall("word_layout_action", req || {});
    },
    executeWordReviewOrExport: function (req) {
      return vstoCall("word_review_export", req || {});
    },
    undoLastDocumentReplace: function (undoId) {
      return vstoCall("word_undo_last_replace", { undoId: undoId });
    },
    auditWordLayout: function (options) {
      return vstoCall("word_audit_layout", options || {});
    },
    lintAndFixWordDocument: function (options) {
      return vstoCall("word_lint_and_fix", options || {});
    },
    captureVisualPreview: function (payload) {
      return vstoCall("capture_visual_preview", payload || {});
    },
    executeMailMerge: function (payload) {
      return vstoCall("word_mail_merge", payload || {});
    }
  };

  OfficeTools.WordAdapter = Object.assign({}, OfficeTools.WordAdapter || {}, {
    createAdministrativeDocument: function (draftInput, options) {
      if (!options || options.confirmed !== true) {
        return Promise.reject(new Error("Cần xác nhận rõ ràng trước khi chèn dự thảo vào Word."));
      }
      var lines = [];
      if (draftInput && draftInput.headerTop) lines.push(String(draftInput.headerTop));
      if (draftInput && draftInput.headerBottom) lines.push(String(draftInput.headerBottom));
      if (draftInput && draftInput.dateLine) lines.push(String(draftInput.dateLine));
      if (draftInput && draftInput.title) lines.push(String(draftInput.title));
      if (draftInput && draftInput.subtitle) lines.push(String(draftInput.subtitle));
      if (Array.isArray(draftInput && draftInput.content)) {
        for (var i = 0; i < draftInput.content.length; i++) {
          lines.push(String(draftInput.content[i] || ""));
        }
      } else if (draftInput && draftInput.text) {
        lines.push(String(draftInput.text));
      }
      return vstoCall("word_rebuild_docx", { text: lines.join("\n") }).then(function (res) {
        return Object.assign({ applied: true, title: (draftInput && draftInput.title) || "Văn bản" }, res || {});
      });
    }
  });

  // Override WorkbookScanner + ExcelEditAdapter with native VSTO COM backend
  OfficeTools.WorkbookScanner = Object.assign({}, BaseWorkbookScanner, {
    scanWorkbook: function (options) {
      var sampleRows = (options && options.sampleRows) || 5;
      return vstoCall("scan_workbook", { sampleRows: sampleRows });
    },
    generateWorkbookDigest: function (scanResult) {
      if (scanResult && typeof scanResult.digest === "string" && scanResult.digest.length > 0) {
        return scanResult.digest;
      }
      if (typeof BaseWorkbookScanner.generateWorkbookDigest === "function") {
        return BaseWorkbookScanner.generateWorkbookDigest(scanResult);
      }
      return JSON.stringify(scanResult || {});
    }
  });

  OfficeTools.ExcelEditAdapter = {
    inspectSelectedRange: function () {
      return vstoCall("excel_inspect_range", {});
    },
    inspectRange: function (targetAddressOrOptions, sheetName) {
      if (targetAddressOrOptions && typeof targetAddressOrOptions === "object") {
        var payload = Object.assign({}, targetAddressOrOptions);
        if (sheetName !== undefined && sheetName !== null && payload.sheetName === undefined) {
          payload.sheetName = sheetName;
        }
        return vstoCall("excel_inspect_range", payload);
      }
      return vstoCall("excel_inspect_range", {
        targetAddress: targetAddressOrOptions || null,
        sheetName: sheetName || null
      });
    },
    inspectRangePaged: function (options) {
      return vstoCall("excel_inspect_range", options || {});
    },
    editExcelStructure: function (req) {
      return scopedWrite("excel_edit_structure", req || {});
    },
    insertExcelChart: function (req) {
      return vstoCall("excel_insert_chart", req || {});
    },
    insertExcelPivot: function (req) {
      return vstoCall("excel_insert_pivot", req || {});
    },
    manageExcelShapes: function (req) {
      return vstoCall("excel_manage_shapes", req || {});
    },
    executeExcelReviewOrExport: function (req) {
      return vstoCall("excel_review_export", req || {});
    },
    applyUpdateExcelRange: function (newValues, expectedFingerprint, preserveFormulas, optionsOrAddress, maybeSheet) {
      var addr = typeof optionsOrAddress === "string" ? optionsOrAddress : (optionsOrAddress && optionsOrAddress.targetAddress) || null;
      var sheet = typeof maybeSheet === "string" ? maybeSheet : (optionsOrAddress && optionsOrAddress.sheetName) || null;
      return vstoCall("excel_update_range", {
        values: newValues || [],
        fingerprint: expectedFingerprint || null,
        preserveFormulas: preserveFormulas !== false,
        targetAddress: addr,
        sheetName: sheet,
        excelWriteId: typeof optionsOrAddress === "object" && optionsOrAddress ? optionsOrAddress.excelWriteId : null
      });
    },
    preflightFormulaBatch: function (actions) {
      return vstoCall("excel_preflight_formulas", { actions: actions || [] });
    },
    applyFormulaBatch: function (actions) {
      var id = actions && actions.length ? actions[0].excelWriteId : null;
      if (actions && actions.some(function (action) { return action.excelWriteId !== id; }))
        return Promise.reject(new Error("Các đề xuất Excel không cùng đích đã chụp."));
      return vstoCall("excel_apply_formula_batch", { actions: actions || [], excelWriteId: id });
    },
    restoreRangeSnapshot: function (snapshot) {
      return vstoCall("excel_restore_snapshot", { snapshot: typeof snapshot === "string" ? snapshot : JSON.stringify(snapshot || {}) });
    },
    restoreFormulaBatch: function (snapshot) {
      return vstoCall("excel_restore_snapshot", { snapshot: typeof snapshot === "string" ? snapshot : JSON.stringify(snapshot || {}) });
    },
    applyStandardFormatExcel: function (options) {
      return vstoCall("excel_standard_format", options || {});
    },
    createExcelTable: function (action) {
      return vstoCall("excel_create_table", action || {});
    },
    manageWorksheet: function (action) {
      return vstoCall("excel_manage_sheet", action || {});
    },
    captureVisualPreview: function (payload) {
      return vstoCall("capture_visual_preview", payload || {});
    }
  };

  OfficeTools.VbaAdapter = {
    listModules: function (includeCode) {
      return vstoCall("vba_list_modules", { includeCode: !!includeCode });
    },
    readModule: function (moduleName, startLine, endLine) {
      return vstoCall("vba_read_module", {
        moduleName: String(moduleName || ""),
        startLine: startLine || null,
        endLine: endLine || null
      });
    },
    writeModule: function (request) {
      return vstoCall("vba_write_module", request || {});
    },
    restoreSnapshot: function (snapshot) {
      return vstoCall("vba_restore_snapshot", { undoId: snapshot && snapshot.undoId });
    }
  };

  // This adapter only transports the conversation and progress events. C# runs the Agent.
  OfficeTools.OfficeAgentLoop = {
    runAgentLoop: function (options) {
      options = options || {};
      var runId = "agent_" + root.crypto.randomUUID();
      if (typeof options.onRunStarted === "function") {
        options.onRunStarted(function () { return vstoCall("cancel_agent_run", { runId: runId }); });
      }
      var onStep = typeof options.onStep === "function" ? options.onStep : function () {};
      var confirmHandler = options.contextOptions && typeof options.contextOptions.requestUserConfirmation === "function"
        ? options.contextOptions.requestUserConfirmation
        : null;

      var unsub = typeof onVstoEvent === "function"
        ? onVstoEvent("agent_step", function (ev, event) { if (ev && event.runId === runId) onStep(ev); })
        : function () {};

      var seenConfirmIds = Object.create(null);
      var unsubConfirm = (typeof onVstoEvent === "function" && confirmHandler)
        ? onVstoEvent("agent_confirm_request", function (req, event) {
          if (!req || !req.id || event.runId !== runId) return;
          if (seenConfirmIds[req.id]) return;
          seenConfirmIds[req.id] = true;
          Promise.resolve().then(function () {
            return confirmHandler(req);
          }).then(function (approved) {
            return vstoCall("resolve_agent_confirmation", { id: req.id, runId: runId, approved: !!approved });
          }).catch(function () {
            return vstoCall("resolve_agent_confirmation", { id: req.id, runId: runId, approved: false });
          });
        })
        : function () {};

      function cleanupListeners() {
        try { unsub(); } catch (_) {}
        try { unsubConfirm(); } catch (_) {}
      }

      return vstoCall("run_agent_loop", {
          userGoal: options.userGoal || "",
          continuationGoal: options.continuationGoal || "",
          attachmentText: options.attachmentText || "",
          attachmentCount: options.attachmentCount || 0,
          continuationId: options.continuationId || null,
          host: options.host || (root.Office && root.Office.context && root.Office.context.host) || "excel",
          files: Array.isArray(options.files) ? options.files : [],
          conversationHistory: options.conversationHistory,
          maxTurns: options.maxTurns || 15,
          autoResume: options.autoResume !== false,
          enableDualAgentAudit: options.enableDualAgentAudit !== false,
          interactiveConfirm: !!confirmHandler,
          agentAutoApply: options.agentAutoApply === true,
          confirmed: true
        }, runId).then(function (result) {
        cleanupListeners();
        return result;
      }, function (err) {
        cleanupListeners();
        throw err;
      });
    }
  };

  if (typeof onVstoEvent === "function") {
    onVstoEvent("host_quick_scan", function (scan) {
      var input = root.document && root.document.getElementById("input-selection");
      if (input && scan) {
        input.value = scan.sampleText || scan.digest || JSON.stringify(scan, null, 2);
      }
    });
    onVstoEvent("host_quick_format", function (res) {
      var msg = (res && (res.message || res.error)) || "Đã thực hiện chuẩn hóa từ Ribbon.";
      if (root.console && typeof root.console.info === "function") {
        root.console.info("[VSTO Ribbon]", msg);
      }
    });
  }
}(typeof window !== "undefined" ? window : globalThis));
