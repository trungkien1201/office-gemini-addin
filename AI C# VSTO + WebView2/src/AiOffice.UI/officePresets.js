(function (root) {
  "use strict";
  function init(host, sendChat, documentKey) {
    function el(id) { return document.getElementById(id); }
    function call(action, payload, id) { return root.__vstoCall(action, payload || {}, id); }
    function status(value) { el("preset-status").textContent = value || ""; }
    function reportError(error) { status(error && error.message || "Không hoàn tất thao tác."); }
    var presets = [], editing = "", scanId = "", reportId = "", offset = 0;
    var picked = Object.create(null), summaryName = "", applying = false;
    var list = el("preset-list"), details = el("office-presets"), results = el("quality-results");
    if (!list || !details || !results) return;
    function current() { return presets.filter(function (preset) { return preset.id === list.value && preset.host === host(); })[0]; }
    function renderList() {
      var selected = list.value;
      list.textContent = "";
      presets.filter(function (preset) { return preset.host === host(); }).forEach(function (preset) {
        var option = document.createElement("option");
        option.textContent = preset.name;
        option.value = preset.id;
        list.appendChild(option);
      });
      if (presets.some(function (preset) { return preset.id === selected && preset.host === host(); })) list.value = selected;
    }
    function refresh(items) { presets = items; renderList(); }
    details.addEventListener("toggle", function () {
      if (details.open) call("office_presets_list").then(refresh, reportError);
    });
    if (root.__vstoOnEvent) {
      root.__vstoOnEvent("document_changed", renderList);
      root.__vstoOnEvent("excel_quality_progress", function (data, event) {
        if (event.runId === scanId) status("Đã quét " + data.scannedCells + "/" + data.totalCells + " ô · " + data.lastBlock);
      });
    }
    function showFields() {
      el("preset-prompt-label").hidden = el("preset-action").value !== "chat";
      el("preset-quality-options").hidden = el("preset-action").value !== "quality";
    }
    function edit(preset) {
      editing = preset ? preset.id : "";
      el("preset-name").value = preset ? preset.name : "";
      el("preset-action").value = preset ? preset.action : (host() === "excel" ? "quality" : "chat");
      for (var i = 0; i < el("preset-action").options.length; i++) {
        var option = el("preset-action").options[i];
        option.disabled = option.value === "quality" && host() !== "excel" || option.value === "wordSummary" && host() !== "word";
      }
      var quality = preset && preset.quality || {};
      el("preset-prompt").value = preset && preset.prompt || "";
      el("quality-scope").value = quality.scope || "selection";
      el("quality-address").value = quality.address || "";
      el("quality-header").value = quality.headerRow || 0;
      el("quality-required").value = quality.requiredColumns || "";
      el("quality-keys").value = quality.keyColumns || "";
      el("quality-formulas").checked = quality.formulaErrors !== false;
      el("preset-form").hidden = false;
      showFields();
    }
    el("preset-action").onchange = showFields;
    el("preset-new").onclick = function () { edit(null); };
    el("preset-edit").onclick = function () { if (current()) edit(current()); };
    el("preset-close").onclick = function () { el("preset-form").hidden = true; };
    el("preset-delete").onclick = function () {
      var preset = current();
      if (preset && root.confirm("Xóa lệnh mẫu “" + preset.name + "”?")) call("office_presets_delete", { id: preset.id }).then(refresh, reportError);
    };
    el("preset-save").onclick = function () {
      var action = el("preset-action").value;
      call("office_presets_save", { id: editing, name: el("preset-name").value.trim(), version: 1, host: host(), action: action,
        prompt: action === "chat" ? el("preset-prompt").value : "",
        quality: action === "quality" ? { scope: el("quality-scope").value, address: el("quality-address").value,
          headerRow: Number(el("quality-header").value), requiredColumns: el("quality-required").value,
          keyColumns: el("quality-keys").value, formulaErrors: el("quality-formulas").checked } : null
      }).then(function (items) { refresh(items); el("preset-form").hidden = true; status("Đã lưu lệnh mẫu."); }, reportError);
    };
    el("preset-run").onclick = function () {
      var preset = current();
      if (!preset || scanId) return;
      try {
        if (preset.action === "chat") { sendChat(preset.prompt); return; }
        if (preset.action === "wordSummary") {
          var expectedKey = documentKey();
          if (!expectedKey) { status("Mở tài liệu Word và chọn vùng văn bản trước."); return; }
          call("get_selection_text", { documentKey: expectedKey }).then(function (data) {
            if (host() !== "word" || expectedKey !== documentKey()) { status("Tài liệu đã đổi. Hãy chọn lại vùng văn bản."); return; }
            if (!data.text) { status("Chọn một vùng văn bản Word trước."); return; }
            sendChat("Chỉ tóm tắt nội dung vùng chọn Word đã đính kèm.", data.text);
          }).catch(reportError);
          return;
        }
        if (preset.action !== "quality" || host() !== "excel") return;
        scanId = "quality-" + root.crypto.randomUUID();
        el("preset-run").disabled = true;
        el("quality-cancel").hidden = false;
        results.hidden = true;
        status("Đang quét Excel…");
        call("excel_quality_scan", preset.quality, scanId).then(renderReport, reportError).then(function () {
          scanId = ""; el("preset-run").disabled = false; el("quality-cancel").hidden = true;
        });
      } catch (error) { reportError(error); }
    };
    el("quality-cancel").onclick = function () {
      if (scanId) call("cancel_agent_run", { runId: scanId }).catch(reportError);
    };
    function node(parent, tag, value) {
      var child = document.createElement(tag);
      if (value !== undefined) child.textContent = value;
      parent.appendChild(child);
      return child;
    }
    function button(parent, text, handler) {
      var btn = node(parent, "button", text);
      btn.type = "button"; btn.onclick = handler;
      return btn;
    }
    function success(result) {
      if (!result || result.success !== true) throw new Error(result && (result.error || result.message) || "Excel từ chối thao tác.");
      return result;
    }
    function renderReport(data) {
      if (!data || !data.id) { status(data && data.error || "Bản xem trước không còn hiệu lực."); return; }
      if (reportId !== data.id) { picked = Object.create(null); summaryName = ""; }
      reportId = data.id;
      offset = data.offset || 0;
      results.textContent = ""; results.hidden = false;
      status(data.error || (data.complete ? "Đã quét hết vùng." : "Kết quả một phần."));
      node(results, "p", data.sheetName + " · " + data.range + " · " + data.scannedCells + "/" + data.totalCells +
        " ô" + (data.complete ? "" : " · phần cuối đã quét: " + (data.lastBlock || "chưa có")));
      node(results, "p", data.rules);
      var labels = { formula: "Lỗi công thức", blank: "Ô thiếu", emptyFormula: "Công thức rỗng", duplicate: "Khóa trùng" };
      var checkboxes = [];
      Object.keys(labels).forEach(function (kind) {
        var label = node(results, "label");
        var check = node(label, "input");
        check.type = "checkbox"; check.value = kind; check.disabled = !data.complete || !(data.counts[kind] > 0);
        check.checked = !!picked[kind];
        check.onchange = function () { picked[kind] = check.checked; };
        node(label, "span", " " + labels[kind] + ": " + (data.counts[kind] || 0));
        checkboxes.push(check);
      });
      var table = node(results, "table");
      data.issues.forEach(function (issue, row) {
        var line = node(table, "tr");
        var index = offset + row;
        button(node(line, "td"), issue.address, function () {
          call("excel_quality_navigate", { id: reportId, index: index }).then(success).catch(reportError);
        });
        node(line, "td", issue.reason);
      });
      if (offset > 0) button(results, "Trang trước", function () {
        call("excel_quality_page", { id: reportId, offset: Math.max(0, offset - 50) }).then(renderReport, reportError);
      });
      if (offset + 50 < data.detailCount) button(results, "Trang sau", function () {
        call("excel_quality_page", { id: reportId, offset: offset + 50 }).then(renderReport, reportError);
      });
      var summary = node(results, "input");
      summary.setAttribute("aria-label", "Tên sheet báo cáo");
      summary.maxLength = 31; summary.placeholder = "Tên sheet báo cáo (tùy chọn)";
      summary.value = summaryName;
      summary.oninput = function () { summaryName = summary.value; };
      var preview = button(results, "Xem trước thay đổi", function () {
        if (applying) return;
        applying = true;
        preview.disabled = true;
        var kinds = checkboxes.filter(function (check) { return check.checked; }).map(function (check) { return check.value; });
        var summarySheet = summary.value.trim();
        call("excel_quality_preview", { id: reportId, kinds: kinds, summarySheet: summarySheet }).then(function (plan) {
          if (!plan.id) throw new Error(plan.error || "Không lập được bản xem trước.");
          var confirmation = plan.documentName + " · " + plan.sheetName + " · " + plan.range +
            "\nTô " + plan.cells + " ô" + (plan.summarySheet ? "; tạo sheet " + plan.summarySheet + " và biểu đồ" : "") +
            "\nÁp dụng các thay đổi trên?";
          if (!root.confirm(confirmation)) return;
          return call("excel_quality_apply", { id: plan.id, approved: true }).then(success).then(function (result) {
            status(result.message);
            if (result.details && result.details.snapshot) {
              var undo = button(results, "Hoàn tác lần áp dụng", function () {
                undo.disabled = true;
                call("excel_restore_snapshot", { snapshot: result.details.snapshot }).then(success).then(function (restored) {
                  status(restored.message);
                }).catch(function (error) { undo.disabled = false; reportError(error); });
              });
            }
          });
        }).catch(reportError).then(function () { applying = false; preview.disabled = !data.complete; });
      });
      preview.disabled = !data.complete;
    }
  }
  root.OfficePresets = { init: init };
})(window);
