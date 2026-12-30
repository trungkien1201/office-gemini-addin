(function (root) {
  "use strict";

  function start() {
    var disclosure = document.getElementById("word-review");
    var surface = document.getElementById("word-review-ui");
    if (!disclosure || !surface || typeof root.__vstoCall !== "function" ||
        new URLSearchParams(root.location.search).get("host") !== "Word") return;
    disclosure.hidden = false;

    var page = null, runId = null, confirmationId = null, busy = false, selection = new Set();
    var kindNames = { spacing: "Khoảng trắng", punctuation: "Dấu câu", repetition: "Từ lặp", brackets: "Dấu ngoặc",
      case: "Viết hoa", date: "Ngày tháng", layout: "Trình bày", duplicate: "Nội dung trùng", money: "Số tiền",
      number: "Số liệu", reference: "Tham chiếu", spelling: "Chính tả", grammar: "Ngữ pháp", style: "Văn phong", term: "Tên và thuật ngữ" };
    var mode = select(surface, "Chế độ", { quick: "Kiểm tra nhanh · cục bộ", smart: "Kiểm tra thông minh · AI", deep: "Kiểm tra chuyên sâu · cục bộ" });
    var scope = select(surface, "Phạm vi", { document: "Toàn bộ thân tài liệu", selection: "Vùng đang chọn", paragraph: "Đoạn hiện tại", tables: "Bảng biểu", headers: "Đầu trang và chân trang" });
    var layout = select(surface, "Quy tắc thân bài", { none: "Bỏ qua trình bày", office: "Văn phòng · Calibri 11, căn trái", administrative: "Hành chính · Times New Roman 13–14, căn đều" });
    var actions = element(surface, "div", "", "smart-actions");
    var controls = element(surface, "div");
    controls.hidden = true;
    var status = element(surface, "p");
    status.setAttribute("role", "status");
    var metrics = element(surface, "p");
    var filterKind = select(controls, "Loại lỗi", { "": "Tất cả" });
    var filterStatus = select(controls, "Trạng thái", { "": "Tất cả", open: "Còn mở", applied: "Đã tạo revision", dismissed: "Đã bỏ qua" });
    var group = element(controls, "div", "", "smart-actions");
    var addComment = check(controls, "Thêm bình luận giải thích khi áp dụng");
    var cards = element(controls, "div");

    function element(parent, tag, text, className) {
      var node = document.createElement(tag);
      if (text) node.textContent = text;
      if (className) node.className = className;
      parent.appendChild(node);
      return node;
    }
    function option(parent, value, text) { element(parent, "option", text).value = value; }
    function select(parent, label, items) {
      var input = element(element(parent, "label", label), "select");
      Object.keys(items).forEach(function (value) { option(input, value, items[value]); });
      return input;
    }
    function check(parent, label) {
      var wrapper = element(parent, "label", "", "smart-check");
      var input = element(wrapper, "input");
      input.type = "checkbox";
      wrapper.appendChild(document.createTextNode(" " + label));
      return input;
    }
    function button(parent, label, callback, primary) {
      var node = element(parent, "button", label, primary ? "btn-sm btn-primary" : "btn-sm btn-outline");
      node.type = "button";
      node.onclick = callback;
      return node;
    }
    function perform(work) {
      if (busy) return;
      busy = true;
      scan.disabled = true;
      status.textContent = "";
      Promise.resolve().then(work).catch(function (error) { status.textContent = error.message; }).then(function () {
        busy = false;
        scan.disabled = false;
        stop.hidden = true;
        runId = null;
        confirmationId = null;
      });
    }
    function call(action, extra, id) {
      var data = { reviewId: page && page.reviewId, kind: filterKind.value, status: filterStatus.value, offset: page ? page.offset : 0 };
      return root.__vstoCall("word_review_" + action, Object.assign(data, extra || {}), id);
    }
    var scan = button(actions, "Quét văn bản", function () {
      perform(function () {
        runId = "review-" + Date.now() + "-" + Math.random().toString(16).slice(2);
        confirmationId = runId;
        stop.hidden = false;
        stop.disabled = false;
        filterKind.value = "";
        filterStatus.value = "";
        return call("scan", { scope: scope.value, mode: mode.value, layout: layout.value, offset: 0 }, runId).then(function (data) {
          if (data.cancelled) { status.textContent = "Đã dừng rà soát."; return; }
          selection.clear();
          filterKind.textContent = "";
          option(filterKind, "", "Tất cả");
          data.page.kinds.forEach(function (kind) { option(filterKind, kind, kindNames[kind] || kind); });
          metrics.textContent = data.blocks + " đoạn · " + data.requests + " lượt AI · " + (data.elapsedMs / 1000).toFixed(1) + " giây" +
            (data.inputTokens == null || data.outputTokens == null ? " · Provider thiếu số token" :
              " · " + data.inputTokens + " token vào / " + data.outputTokens + " token ra") +
            (data.reused ? " · " + data.reused + " nhóm dùng lại" : "") +
            (data.skipped ? " · " + data.skipped + " đoạn ngoài ngân sách AI" : "") +
            (data.errors ? " · " + data.errors + " lỗi AI" : "");
          status.textContent = data.providerWarning || (data.errors ? "AI trả dữ liệu không hợp lệ ở một số nhóm." : "");
          render(data.page);
        });
      });
    }, true);
    var stop = button(actions, "Dừng quét", function () {
      if (!runId) return;
      stop.disabled = true;
      status.textContent = "Đang dừng…";
      root.__vstoCall("cancel_agent_run", { runId: runId }).catch(function (error) {
        stop.disabled = false;
        status.textContent = error.message;
      });
    });
    stop.hidden = true;
    if (typeof root.__vstoOnEvent === "function") {
      root.__vstoOnEvent("word_review_progress", function (data, event) {
        if (event.runId === runId && !stop.disabled) status.textContent = data.text;
      });
      root.__vstoOnEvent("office_write_confirm_request", function (request, event) {
        if (!confirmationId || event.runId !== confirmationId ||
            (request.scope !== "word-review-scan" && request.scope !== "word-review-apply")) return;
        var approved = root.confirm([request.title, request.previewText, request.warning].filter(Boolean).join("\n\n"));
        root.__vstoCall("resolve_agent_confirmation", { id: request.id, runId: event.runId, approved: approved })
          .catch(function (error) { status.textContent = error.message; });
      });
    }

    function paginate(offset) { perform(function () { return call("page", { offset: offset }).then(render); }); }
    filterKind.onchange = filterStatus.onchange = function () { selection.clear(); paginate(0); };
    function apply(action, ids) {
      perform(function () {
        confirmationId = "review-write-" + Date.now() + "-" + Math.random().toString(16).slice(2);
        return call(action, { ids: ids, withComment: addComment.checked }, confirmationId).then(function (reply) {
          if (reply.result.success || reply.result.partialWrite) ids.forEach(function (id) { selection.delete(id); });
          status.textContent = reply.result.error || reply.result.message || "Đã hủy thao tác.";
          render(reply.page);
        });
      });
    }
    function render(data) {
      page = data;
      controls.hidden = false;
      group.textContent = "";
      cards.textContent = "";
      var count = element(group, "span", "");
      var bulk = button(group, "Áp dụng mục đã chọn", function () { apply("apply", Array.from(selection)); }, true);
      function refreshSelection() {
        count.textContent = selection.size + " mục đã chọn";
        bulk.disabled = data.mustRescan || selection.size === 0;
      }
      refreshSelection();
      if (data.undo) button(group, "Hoàn tác lần ghi", function () {
        perform(function () {
          return call("undo").then(function (response) {
            status.textContent = response.result.error || response.result.message;
            if (response.result.success) { controls.hidden = true; page = null; selection.clear(); }
          });
        });
      });
      element(cards, "p", data.document + " · " + data.total + " vấn đề · Hiển thị " + data.filtered + " theo bộ lọc");
      data.items.forEach(function (item) {
        var card = element(cards, "article", "", "smart-card");
        element(card, "strong", (kindNames[item.kind] || item.kind) + " · " + item.location);
        element(card, "p", item.severity === "high" ? "Cần kiểm tra ưu tiên" :
          item.status === "applied" ? "Đã tạo revision" : item.status === "dismissed" ? "Đã bỏ qua" : "Đề xuất rà soát");
        element(card, "p", "Gốc · " + item.original);
        if (item.replacement != null) element(card, "p", item.replacement.length ? "Đề xuất · " + item.replacement : "Đề xuất · Xóa cụm này");
        var detail = element(card, "details");
        element(detail, "summary", "Xem giải thích");
        element(detail, "p", item.reason);
        var commands = element(card, "div", "", "smart-actions");
        if (item.status !== "applied") button(commands, "Đến vị trí", function () {
          perform(function () { return call("go", { issueId: item.id }); });
        });
        if (item.status !== "open") return;
        button(commands, "Bỏ qua", function () {
          perform(function () { selection.delete(item.id); return call("dismiss", { issueId: item.id }).then(render); });
        });
        if (!item.commented && !data.mustRescan) button(commands, "Thêm bình luận", function () { apply("comment", [item.id]); });
        if (item.canApply && !data.mustRescan) {
          var mark = check(card, "Chọn để áp dụng cùng nhóm");
          mark.checked = selection.has(item.id);
          mark.onchange = function () {
            if (!mark.checked) selection.delete(item.id);
            else if (selection.size < 30) selection.add(item.id);
            else { mark.checked = false; status.textContent = "Chỉ chọn tối đa 30 đề xuất mỗi lần."; }
            refreshSelection();
          };
          button(commands, "Áp dụng", function () { apply("apply", [item.id]); }, true);
        }
      });
      var pagination = element(cards, "div", "", "smart-actions");
      if (data.offset > 0) button(pagination, "Trang trước", function () { paginate(Math.max(0, data.offset - 20)); });
      if (data.offset + data.items.length < data.filtered) button(pagination, "Trang sau", function () { paginate(data.offset + 20); });
    }
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", start);
  else start();
})(window);
