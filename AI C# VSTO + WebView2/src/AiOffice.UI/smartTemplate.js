(function (root) {
  "use strict";

  function start() {
    var disclosure = document.getElementById("smart-template");
    var surface = document.getElementById("smart-template-ui");
    if (!disclosure || !surface || typeof root.__vstoCall !== "function") return;
    var host = new URLSearchParams(root.location.search).get("host");
    if (String(host).toLowerCase() !== "word") return;
    disclosure.hidden = false;

    var state = { sources: [], presets: [], fields: [], bindings: [], rows: new Set(), sessionId: null,
      page: null, offsets: [], templateSchema: "", columnSchema: "", preview: null, index: 0, resultPage: 0, run: null };
    var busy = false;
    var toolbar = node(surface, "div", "", "smart-actions");
    var title = node(toolbar, "strong", "1. Chọn nguồn và mẫu");
    var status = node(surface, "p", "", "smart-count");
    status.id = "smart-template-status";
    status.setAttribute("role", "status");
    var steps = [0, 1, 2, 3].map(function () { return node(surface, "fieldset"); });
    var stop = node(surface, "button", "Dừng xuất", "btn-sm btn-outline");
    stop.type = "button";
    stop.hidden = true;
    stop.onclick = function () {
      if (!state.run || stop.disabled) return;
      stop.disabled = true;
      status.textContent = "Đang dừng sau bản ghi hiện tại…";
      root.__vstoCall("cancel_agent_run", { runId: state.run }).catch(function (error) {
        stop.disabled = false;
        showError(error);
      });
    };
    var names = ["1. Chọn nguồn và mẫu", "2. Ánh xạ dữ liệu", "3. Xem trước và kiểm tra", "4. Xuất tài liệu"];
    var formatNames = {
      original: "Giữ nguyên", upper: "IN HOA", lower: "chữ thường", title: "Viết Hoa Từng Từ",
      date: "dd/MM/yyyy", longDate: "Ngày … tháng … năm …", currency: "Tiền Việt Nam",
      moneyWords: "Số tiền bằng chữ", decimal: "Số thập phân", identifier: "Mã/SĐT giữ số 0", sequence: "Số thứ tự"
    };

    function node(parent, tag, text, className) {
      var item = document.createElement(tag);
      if (text) item.textContent = text;
      if (className) item.className = className;
      if (parent) parent.appendChild(item);
      return item;
    }
    function label(parent, caption, tag) {
      var wrap = node(parent, "label", caption);
      return node(wrap, tag);
    }
    function opt(select, value, text) {
      var option = node(select, "option", text);
      option.value = value;
    }
    function check(parent, caption, checked) {
      var wrap = node(parent, "label", "", "smart-check");
      var input = node(wrap, "input");
      input.type = "checkbox";
      input.checked = checked;
      wrap.appendChild(document.createTextNode(" " + caption));
      return input;
    }
    function buttons(parent) { return node(parent, "div", "", "smart-actions"); }
    function button(parent, caption, action, primary) {
      var item = node(parent, "button", caption, primary ? "btn-sm btn-primary" : "btn-sm btn-outline");
      item.type = "button";
      item.onclick = function () { run(action); };
      return item;
    }
    function showError(err) { status.textContent = err && err.message ? err.message : String(err); }
    function run(action) {
      if (busy) return undefined;
      busy = true;
      steps.forEach(function (step) { step.disabled = true; });
      status.textContent = "";
      return Promise.resolve().then(action).catch(showError).then(function () {
        busy = false;
        steps.forEach(function (step) { step.disabled = false; });
      });
    }
    function ask(action, fields, runId) {
      var payload = Object.assign({ sessionId: state.sessionId }, fields || {});
      return root.__vstoCall("smart_template_" + action, payload, runId);
    }
    function go(stage) {
      title.textContent = names[stage];
      steps.forEach(function (step, i) { step.hidden = i !== stage; });
      if (stage !== 2) removePdf();
    }

    var workbook = label(steps[0], "Workbook đang mở", "select");
    var sourceButtons = buttons(steps[0]);
    button(sourceButtons, "Tải lại workbook", loadSources);
    button(sourceButtons, "Chọn workbook", function () {
      var source = state.sources[+workbook.value];
      if (!source) throw new Error("Chọn workbook trong danh sách.");
      return ask("open", { workbookId: source.id, processId: source.processId, approved: true }).then(function (data) {
        if (data.cancelled) return;
        state.sessionId = data.sessionId;
        state.page = null; state.fields = []; state.bindings = []; state.rows.clear(); state.preview = null;
        state.presetId = "";
        state.templateSchema = ""; state.columnSchema = "";
        templateInfo.textContent = "Chưa chọn mẫu Word.";
        folder.textContent = "Chọn thư mục xuất.";
        rowArea.textContent = "";
        sourceArea.hidden = false;
        sheet.textContent = "";
        data.sheets.forEach(function (name) { opt(sheet, name, name); });
        return loadTables();
      });
    }, true);
    var sourceArea = node(steps[0], "div");
    sourceArea.hidden = true;
    var sheet = label(sourceArea, "Sheet", "select");
    sheet.onchange = function () { run(loadTables); };
    var table = label(sourceArea, "Excel Table hoặc vùng", "select");
    var address = label(sourceArea, "Vùng A1", "input");
    address.maxLength = 32;
    var header = label(sourceArea, "Hàng tiêu đề", "input");
    header.type = "number";
    header.min = "1";
    var visibleOnly = check(sourceArea, "Chỉ lấy hàng đang hiển thị", true);
    table.onchange = function () { address.disabled = header.disabled = Boolean(table.value); invalidateRows(); };
    [address, header, visibleOnly].forEach(function (input) { input.onchange = invalidateRows; });
    function invalidateRows() { state.page = null; state.rows.clear(); state.preview = null; rowArea.textContent = ""; }
    function loadTables() {
      invalidateRows();
      return ask("scope", { sheet: sheet.value }).then(function (data) {
        table.textContent = "";
        opt(table, "", "Tự chọn vùng A1");
        data.page.tables.forEach(function (name) { opt(table, name, name); });
        address.value = data.page.address;
        header.value = data.page.headerRow;
        address.disabled = header.disabled = false;
      });
    }
    button(buttons(sourceArea), "Đọc vùng và chọn hàng", function () {
      var query = { sheet: sheet.value, visibleOnly: visibleOnly.checked };
      if (table.value) query.table = table.value;
      else { query.address = address.value.trim(); query.headerRow = Number(header.value); }
      return ask("scope", query).then(function (data) {
        state.rows.clear(); state.offsets = [0];
        state.bindings = data.bindings; state.columnSchema = data.schema;
        state.page = data.page; renderRows();
      });
    }, true);
    var all = check(sourceArea, "Chọn toàn bộ bản ghi trong phạm vi", true);
    all.onchange = renderRows;
    var rowArea = node(sourceArea, "div");
    function renderRows() {
      rowArea.textContent = "";
      if (!state.page) return;
      var selected = node(rowArea, "p", "", "smart-count");
      function updateCount() { selected.textContent = (all.checked ? state.page.total : state.rows.size) + " bản ghi được chọn"; }
      updateCount();
      if (!all.checked) {
        var list = node(rowArea, "div", "", "smart-records");
        state.page.records.forEach(function (record) {
          var cells = record.cells.filter(function (cell) { return cell.display || cell.raw; }).slice(0, 2);
          var text = cells.map(function (cell) { return String(cell.display || cell.raw).slice(0, 60); }).join(" · ");
          var input = check(list, "Hàng " + record.row + (text ? " · " + text : ""), state.rows.has(record.row));
          input.onchange = function () {
            if (input.checked) state.rows.add(record.row); else state.rows.delete(record.row);
            updateCount();
          };
        });
        var nav = buttons(rowArea);
        if (state.offsets.length > 1) button(nav, "Trang trước", function () {
          return loadPage(state.offsets[state.offsets.length - 2]).then(function () { state.offsets.pop(); renderRows(); });
        });
        if (state.page.nextOffset < state.page.total) button(nav, "Trang sau", function () {
          var next = state.page.nextOffset;
          return loadPage(next).then(function () { state.offsets.push(next); renderRows(); });
        });
      }
    }
    function loadPage(offset) { return ask("page", { offset: offset }).then(function (page) { state.page = page; }); }
    var templateInfo = node(steps[0], "p", "Chưa chọn mẫu Word.");
    var templateButtons = buttons(steps[0]);
    button(templateButtons, "Dùng Word đang mở", function () { return selectTemplate(false); });
    button(templateButtons, "Chọn file DOCX", function () { return selectTemplate(true); });
    function selectTemplate(file) {
      if (!state.sessionId) throw new Error("Chọn workbook trước.");
      return ask("template", { file: file }).then(function (data) {
        if (data.cancelled) return;
        state.fields = data.fields; state.bindings = data.bindings; state.templateSchema = data.schema;
        state.presetId = "";
        templateInfo.textContent = data.template + " · " + data.fields.length + " trường";
      });
    }
    button(buttons(steps[0]), "Ánh xạ dữ liệu", function () {
      if (!state.page || !state.page.total || !state.fields.length || !all.checked && !state.rows.size)
        throw new Error("Đọc vùng, chọn hàng và mở mẫu có trường điền.");
      drawBindings();
      go(1);
    }, true);

    var presetList = label(steps[1], "Cấu hình ánh xạ", "select");
    var presetName = label(steps[1], "Tên cấu hình", "input");
    presetName.maxLength = 80;
    var configButtons = buttons(steps[1]);
    button(configButtons, "Mở cấu hình", function () {
      var choice = state.presets.find(function (preset) { return preset.id === presetList.value; });
      if (!choice) return;
      if (choice.templateSchema !== state.templateSchema || choice.columnSchema !== state.columnSchema) {
        if (!root.confirm("Cấu trúc mẫu hoặc cột đã đổi. Mở những ánh xạ còn khớp để kiểm tra lại?")) return;
      }
      state.presetId = choice.id;
      presetName.value = choice.name;
      var fieldIds = state.fields.map(function (field) { return field.id; });
      var columnIds = state.page.columns.map(function (column) { return column.id; });
      state.bindings = choice.bindings.filter(function (item) { return fieldIds.indexOf(item.field) >= 0; })
        .map(function (item) {
          var copy = Object.assign({}, item);
          if (choice.columnSchema !== state.columnSchema || columnIds.indexOf(copy.column) < 0) copy.column = null;
          return copy;
        });
      filePattern.value = choice.filePattern; mode.value = choice.mode; drawBindings();
    });
    function save(copy) {
      var preset = configuration();
      if (copy) preset.id = "";
      return ask("save", { preset: preset }).then(function (items) {
        state.presets = items;
        state.presetId = (items[items.length - 1] || {}).id;
        displayPresets();
        status.textContent = "Đã lưu cấu hình.";
      });
    }
    button(configButtons, "Lưu", function () { return save(false); });
    button(configButtons, "Sao chép", function () { return save(true); });
    button(configButtons, "Xóa", function () {
      if (!presetList.value) return;
      return ask("delete", { presetId: presetList.value }).then(function (items) {
        if (!items.some(function (item) { return item.id === state.presetId; })) state.presetId = "";
        state.presets = items; displayPresets();
      });
    });
    button(buttons(steps[1]), "Gợi ý ánh xạ bằng AI", function () {
      return ask("ai").then(function (suggestions) {
        suggestions.forEach(function (item) {
          var binding = state.bindings.find(function (candidate) { return candidate.field === item.field; });
          if (binding && !binding.column) binding.column = item.column;
        });
        drawBindings();
      });
    });
    var filter = label(steps[1], "Tìm trường trong mẫu", "input");
    filter.type = "search";
    var mapping = node(null, "div");
    filter.oninput = function () {
      var query = filter.value.trim().toLocaleLowerCase("vi-VN");
      Array.from(mapping.children).forEach(function (card) {
        card.hidden = !card.dataset.field.includes(query);
      });
    };
    function drawBindings() {
      mapping.textContent = "";
      displayPresets();
      state.fields.forEach(function (field) {
        var card = node(mapping, "div", "", "smart-card");
        card.dataset.field = field.name.toLocaleLowerCase("vi-VN");
        node(card, "strong", field.name);
        node(card, "p", field.kind + " · " + field.occurrences + " vị trí");
        if (field.warning) { node(card, "p", field.warning); return; }
        var binding = state.bindings.find(function (item) { return item.field === field.id; });
        if (!binding) {
          binding = { field: field.id, column: null, format: "original", digits: 2, default: "", prefix: "", suffix: "", required: false };
          state.bindings.push(binding);
        }
        var choose = label(card, "Cột Excel", "select");
        opt(choose, "", "Chưa ánh xạ");
        state.page.columns.forEach(function (column) { opt(choose, column.id, column.id + " · " + (column.name || "Không có tên")); });
        choose.value = binding.column || "";
        var fmt = label(card, "Định dạng", "select");
        Object.keys(formatNames).forEach(function (format) { opt(fmt, format, formatNames[format]); });
        fmt.value = binding.format;
        var preview = node(card, "p");
        var required = check(card, "Bắt buộc", binding.required);
        required.onchange = function () { binding.required = required.checked; };
        var defaultValue = label(card, "Giá trị mặc định", "input");
        var prefix = label(card, "Tiền tố", "input");
        var suffix = label(card, "Hậu tố", "input");
        var digits = label(card, "Số chữ số", "input");
        digits.type = "number";
        digits.min = "0"; digits.max = "12";
        [ [defaultValue, "default", 1000], [prefix, "prefix", 100], [suffix, "suffix", 100] ].forEach(function (item) {
          item[0].value = binding[item[1]];
          item[0].maxLength = item[2];
          item[0].oninput = function () { binding[item[1]] = item[0].value; refresh(); };
        });
        digits.value = binding.digits;
        digits.oninput = function () { binding.digits = Number(digits.value); };
        function refresh() {
          var c = state.page.columns.findIndex(function (column) { return column.id === binding.column; });
          var cell = c >= 0 && state.page.records[0] ? state.page.records[0].cells[c] : null;
          preview.textContent = cell ? "Ví dụ nguồn · " + (cell.display || cell.raw || "Ô trống") :
            binding.default ? "Dùng giá trị mặc định khi thiếu dữ liệu" : binding.format === "sequence" ?
            "Số thứ tự sẽ được tính theo lô" : "Chưa chọn dữ liệu";
          if (cell && cell.kind === "error") preview.textContent += " · Lỗi ô nguồn";
          if (binding.required && binding.format !== "sequence" && !binding.default && (!cell || !cell.raw))
            preview.textContent += " · Cần dữ liệu bắt buộc";
          digits.parentElement.hidden = binding.format !== "sequence" && binding.format !== "decimal";
        }
        choose.onchange = function () { binding.column = choose.value || null; refresh(); };
        fmt.onchange = function () { binding.format = fmt.value; refresh(); };
        refresh();
      });
      filter.oninput();
    }
    function displayPresets() {
      presetList.textContent = "";
      opt(presetList, "", "Chọn cấu hình");
      state.presets.forEach(function (preset) { opt(presetList, preset.id, preset.name); });
      presetList.value = state.presetId || "";
    }
    var filePattern = label(steps[1], "Mẫu tên file · {{STT}}_{{HoTen}}", "input");
    filePattern.value = "{{STT}}";
    filePattern.maxLength = 160;
    var mode = label(steps[1], "Định dạng xuất", "select");
    opt(mode, "docx", "DOCX"); opt(mode, "pdf", "PDF"); opt(mode, "both", "DOCX + PDF");
    function configuration() {
      return { id: state.presetId || "", name: presetName.value.trim(),
        filePattern: filePattern.value.trim(), mode: mode.value, bindings: state.bindings };
    }
    var mapNext = buttons(steps[1]);
    button(mapNext, "Quay lại", function () { go(0); });
    button(mapNext, "Kiểm tra trước khi xuất", function () { clearPreview(); go(2); }, true);
    steps[1].appendChild(mapping);

    var folder = node(steps[2], "p", "Chọn thư mục xuất.");
    var previewButtons = buttons(steps[2]);
    button(previewButtons, "Quay lại ánh xạ", function () { go(1); });
    button(previewButtons, "Chọn thư mục", function () {
      return ask("folder").then(function (data) { if (!data.cancelled) { folder.textContent = data.folder; clearPreview(); } });
    });
    button(previewButtons, "Xem trước", function () {
      clearPreview();
      return ask("preview", { preset: configuration(), rows: all.checked ? null : Array.from(state.rows) }).then(function (data) {
        state.preview = data; state.index = 0; state.resultPage = 0; renderPreview();
        return showRecord(false);
      });
    }, true);
    var results = node(steps[2], "div");
    var pagePanel = node(steps[2], "div");
    pagePanel.hidden = true;
    var pageNav = buttons(pagePanel);
    var pageLabel = node(pagePanel, "p");
    var scrollPage = node(pagePanel, "div", "", "smart-page-scroll");
    var pdfFrame = node(scrollPage, "img");
    var valuePreview = node(steps[2], "div");
    pdfFrame.alt = "Trang xem trước bản điền Word";
    var currentPage = 1, pageCount = 0, zoom = 100;
    var previousPage = button(pageNav, "Trang trước", function () { return showRecord(true, currentPage - 1); });
    var nextPage = button(pageNav, "Trang sau", function () { return showRecord(true, currentPage + 1); });
    button(pageNav, "Thu nhỏ", function () { zoom = Math.max(50, zoom - 25); updatePage(); });
    button(pageNav, "Phóng to", function () { zoom = Math.min(300, zoom + 25); updatePage(); });
    button(pageNav, "Mở bản xem trước lớn", function () {
      return ask("enlarge", { previewId: state.preview.previewId, index: state.index, page: currentPage });
    });
    function updatePage() {
      previousPage.hidden = currentPage <= 1;
      nextPage.hidden = currentPage >= pageCount;
      pageLabel.textContent = "Trang " + currentPage + "/" + pageCount + " · " + zoom + "%";
      pdfFrame.style.width = zoom + "%";
    }
    function removePdf() {
      pdfFrame.removeAttribute("src");
      pagePanel.hidden = true;
    }
    function clearPreview() {
      state.preview = null;
      results.textContent = "";
      valuePreview.textContent = "";
      removePdf();
    }
    function showRecord(pdf, page) {
      if (!pdf) { removePdf(); currentPage = 1; pageCount = 0; zoom = 100; }
      if (!state.preview) return;
      return ask("record", { previewId: state.preview.previewId, index: state.index, pdf: pdf, page: page || 1 }).then(function (record) {
        valuePreview.textContent = "";
        node(valuePreview, "strong", "Hàng " + record.row + " · " + record.fileName);
        record.issues.forEach(function (issue) { node(valuePreview, "p", issue); });
        var fields = node(valuePreview, "details");
        node(fields, "summary", "Giá trị từng trường (" + record.values.length + ")");
        record.values.forEach(function (field) { node(fields, "p", field.name + " · " + (field.value == null ? "Giữ nguyên mẫu" : field.value)); });
        if (record.image) {
          currentPage = record.page;
          pageCount = record.pageCount;
          pdfFrame.src = "data:image/png;base64," + record.image;
          pagePanel.hidden = false;
          updatePage();
        } else removePdf();
      });
    }
    function renderPreview() {
      results.textContent = "";
      var data = state.preview;
      node(results, "p", data.workbook + " · " + data.sheet + " → " + data.template);
      node(results, "p", data.valid + "/" + data.count + " bản ghi có thể xuất");
      var recordNav = buttons(results);
      button(recordNav, "Bản ghi trước", function () { state.index = Math.max(0, state.index - 1); return showRecord(false); });
      button(recordNav, "Bản ghi sau", function () { state.index = Math.min(data.count - 1, state.index + 1); return showRecord(false); });
      button(recordNav, "Xem trang Word", function () { return showRecord(true, 1); });
      if (data.valid > 0) button(recordNav, "Tiếp tục xuất", exportPreview, true);
      var from = state.resultPage * 20;
      var items = node(results, "ol", "", "smart-records");
      items.start = from + 1;
      data.items.slice(from, from + 20).forEach(function (item) {
        var ext = data.mode === "both" ? " (.docx + .pdf)" : " (." + data.mode + ")";
        node(items, "li", "Hàng " + item.row + " · " + (item.fileName || "Tên chưa hợp lệ") + ext +
          (item.issues.length ? " · " + item.issues.join(" ") : ""));
      });
      var pages = buttons(results);
      if (from > 0) button(pages, "Trang tên trước", function () { state.resultPage--; renderPreview(); });
      if (from + 20 < data.count) button(pages, "Trang tên sau", function () { state.resultPage++; renderPreview(); });
    }

    var output = node(steps[3], "div");
    var exportButtons = buttons(steps[3]);
    button(exportButtons, "Quay lại xem trước", function () { go(2); });
    button(exportButtons, "Thử lại lỗi / phần chưa xuất", exportPreview);
    function exportPreview() {
      var data = state.preview;
      if (!data) throw new Error("Xem trước trước khi xuất.");
      go(3);
      state.run = "smart-" + Date.now() + "-" + Math.random().toString(16).slice(2);
      stop.hidden = false;
      stop.disabled = false;
      output.textContent = "";
      return ask("export", { previewId: data.previewId, approved: true }, state.run).then(function (result) {
        node(output, "p", result.cancelled ? "Đã dừng lô xuất." : "Đã kết thúc lô xuất.");
        var list = node(output, "ol", "", "smart-records");
        var labels = { done: "Thành công", skipped: "Bỏ qua", failed: "Lỗi", cancelled: "Đã hủy", pending: "Chưa xuất" };
        result.results.forEach(function (item) {
          node(list, "li", "Hàng " + item.row + " · " + labels[item.status] +
            (item.docx ? " · DOCX " + item.docx.split(/[\\/]/).pop() : "") + (item.pdf ? " · PDF " + item.pdf.split(/[\\/]/).pop() : "") +
            (item.error ? " · " + item.error : ""));
        });
      }).catch(showError).then(function () { stop.hidden = true; state.run = null; });
    }
    if (typeof root.__vstoOnEvent === "function") root.__vstoOnEvent("smart_template_progress", function (data, event) {
      if (event.runId === state.run && !stop.disabled) status.textContent = "Đã xử lý " + data.completed + "/" + data.total + " bản ghi";
    });
    function loadSources() {
      return ask("sources").then(function (data) {
        state.sources = data.sources; state.presets = data.presets; workbook.textContent = "";
        data.sources.forEach(function (source, index) { opt(workbook, index, source.name + " · phiên Excel " + source.processId); });
        if (!data.sources.length) status.textContent = "Mở workbook và task pane Excel có cùng phiên bản Add-in.";
      });
    }
    disclosure.addEventListener("toggle", function () { if (disclosure.open && !state.sessionId) run(loadSources); });
    root.addEventListener("pagehide", removePdf);
    go(0);
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start);
  else start();
})(window);
