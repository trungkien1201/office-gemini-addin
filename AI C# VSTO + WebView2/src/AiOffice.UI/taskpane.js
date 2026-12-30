/* Gemini Office Suite: client orchestration. Secrets remain in this tab only. */
(function () {
  "use strict";

  if (typeof Office !== "undefined" && !Office.initialize) {
    Office.initialize = function (reason) {};
  }

  var sessionApiKey = "";
  var currentHost = "Excel";
  var currentOcr = { base64: "", mime: "" };
  var currentOcrFiles = [];
  var selectedOcrIndex = 0;
  var lastOcrPayload = null;
  var pendingWordDraft = null;
  var wordCreationLocked = false;
  var PREFERENCES_KEY = "gemini_office_preferences_v2";
  var DEFAULT_PREFERENCES = {
    provider: "google",
    googleModel: "gemini-2.5-flash",
    routerModel: "ag/gemini-3.8-flash-high",
    temperature: 0.1,
    theme: "dark"
  };
  var preferences = copy(DEFAULT_PREFERENCES);

  function copy(source) {
    var result = {};
    Object.keys(source).forEach(function (key) { result[key] = source[key]; });
    return result;
  }

  function savedPreferences() {
    return {
      provider: preferences.provider,
      googleModel: preferences.googleModel,
      routerModel: preferences.routerModel,
      temperature: preferences.temperature,
      theme: preferences.theme
    };
  }

  function getElement(id) { return document.getElementById(id); }

  function safeTrim(value) { return value ? String(value).replace(/^\s+|\s+$/g, "") : ""; }

  function syncUIFromPreferences() {
    var provider = getElement("setting-provider");
    var key = getElement("setting-api-key");
    var model = getElement("setting-model-select");
    var routerModel = getElement("setting-model-custom");
    var temperature = getElement("setting-temperature");
    if (provider) provider.value = preferences.provider || DEFAULT_PREFERENCES.provider;
    if (key) key.value = sessionApiKey || "";
    if (model) model.value = preferences.googleModel || DEFAULT_PREFERENCES.googleModel;
    if (routerModel) routerModel.value = preferences.routerModel || DEFAULT_PREFERENCES.routerModel;
    if (temperature) temperature.value = String(preferences.temperature !== undefined ? preferences.temperature : DEFAULT_PREFERENCES.temperature);
    updateTemperatureLabel(preferences.temperature !== undefined ? preferences.temperature : DEFAULT_PREFERENCES.temperature);
    applyTheme(preferences.theme || "dark", true);
    toggleProviderFields(preferences.provider || "google");
    if (preferences.provider === "9router") {
      fetchRouterModels(true);
    }
  }

  function fetchSharedConfig(done) {
    var xhr = new XMLHttpRequest();
    xhr.open("GET", "/api/shared-config", true);
    xhr.timeout = 5000;
    xhr.onreadystatechange = function () {
      if (xhr.readyState === 4) {
        if (xhr.status >= 200 && xhr.status < 300) {
          try {
            var shared = JSON.parse(xhr.responseText || "{}");
            if (shared) {
              if (shared.provider) preferences.provider = shared.provider;
              if (shared.googleModel) preferences.googleModel = shared.googleModel;
              if (shared.routerModel) preferences.routerModel = shared.routerModel;
              if (shared.temperature !== undefined) preferences.temperature = shared.temperature;
              if (shared.theme) preferences.theme = shared.theme;
              var optimizeTools = getElement("setting-optimize-tools");
              if (optimizeTools) optimizeTools.checked = shared.optimizeAgentTools !== false;
              if (shared.apiKey !== undefined) sessionApiKey = safeTrim(shared.apiKey);
              syncUIFromPreferences();
              try { localStorage.setItem(PREFERENCES_KEY, JSON.stringify(savedPreferences())); } catch (_) {}
            }
          } catch (_) {}
        }
        if (typeof done === "function") done();
      }
    };
    try { xhr.send(); } catch (_) { if (typeof done === "function") done(); }
  }

  function loadSettings() {
    try {
      for (var i = localStorage.length - 1; i >= 0; i--) {
        var storedKey = localStorage.key(i);
        if (/^office_chat_|^office_gemini_action_history$|^vsto_doc_.*_gemini_chat_history$/i.test(storedKey || "")) {
          localStorage.removeItem(storedKey);
        }
      }
      localStorage.removeItem("gemini_office_config");
      var saved = localStorage.getItem(PREFERENCES_KEY);
      if (saved) preferences = copy(JSON.parse(saved));
      delete preferences.apiKey;
      localStorage.setItem(PREFERENCES_KEY, JSON.stringify(savedPreferences()));
    } catch (_) { preferences = copy(DEFAULT_PREFERENCES); }

    syncUIFromPreferences();
    fetchSharedConfig();
  }

  function saveSettings() {
    var provider = getElement("setting-provider");
    var key = getElement("setting-api-key");
    var model = getElement("setting-model-select");
    var routerModel = getElement("setting-model-custom");
    var temperature = getElement("setting-temperature");
    if (provider && provider.value === "9router" && routerModel && !safeTrim(routerModel.value)) {
      showStatusMessage("Hãy chọn hoặc nhập model 9router.", "error");
      return false;
    }
    preferences.provider = provider ? provider.value : "google";
    preferences.googleModel = model ? model.value : DEFAULT_PREFERENCES.googleModel;
    preferences.routerModel = routerModel ? safeTrim(routerModel.value) : DEFAULT_PREFERENCES.routerModel;
    preferences.temperature = temperature ? Number(temperature.value) : DEFAULT_PREFERENCES.temperature;
    sessionApiKey = key ? safeTrim(key.value) : "";
    try {
      localStorage.setItem(PREFERENCES_KEY, JSON.stringify(savedPreferences()));
    } catch (_) {}

    var syncPayload = {
      provider: preferences.provider,
      apiKey: sessionApiKey,
      optimizeAgentTools: !getElement("setting-optimize-tools") || getElement("setting-optimize-tools").checked,
      googleModel: preferences.googleModel,
      routerModel: preferences.routerModel,
      temperature: preferences.temperature,
      theme: preferences.theme
    };
    var xhr = new XMLHttpRequest();
    xhr.open("POST", "/api/shared-config", true);
    xhr.setRequestHeader("Content-Type", "application/json");
    xhr.onreadystatechange = function () {
      if (xhr.readyState === 4) {
        if (xhr.status < 200 || xhr.status >= 300) {
          showStatusMessage("Chưa đồng bộ được cấu hình AI. Hãy lưu lại trước khi chạy Agent.", "error");
        } else if (preferences.provider === "google" && !sessionApiKey) {
          showStatusMessage("Đã lưu tùy chọn. Hãy nhập Gemini API key để gọi AI.", "error");
        } else {
          showStatusMessage("Đã lưu cấu hình AI cho Word và Excel.", "success");
        }
      }
    };
    try {
      xhr.send(JSON.stringify(syncPayload));
    } catch (_) {
      showStatusMessage("Chưa đồng bộ được cấu hình AI. Hãy lưu lại trước khi chạy Agent.", "error");
      return false;
    }
  }

  var modelFetchId = 0;
  function fetchRouterModels(silent) {
    var provider = getElement("setting-provider").value;
    if (provider !== "9router") return;
    var fetchId = ++modelFetchId;
    var btn = getElement("btn-fetch-models");
    if (btn) btn.disabled = true;
    requestJson("/api/models", { provider: provider, apiKey: safeTrim(getElement("setting-api-key").value) }, function (data) {
      if (fetchId !== modelFetchId) return;
      if (btn) btn.disabled = false;
      var datalist = getElement("router-models-datalist");
      if (!datalist) return;
      var models = (data && data.models && Array.isArray(data.models)) ? data.models : [];
      if (models.length === 0) {
        if (!silent) showStatusMessage("Không tìm thấy model nào từ 9router.", "error");
        return;
      }
      datalist.innerHTML = "";
      for (var i = 0; i < models.length; i++) {
        var opt = document.createElement("option");
        opt.value = models[i];
        datalist.appendChild(opt);
      }
      var input = getElement("setting-model-custom");
      if (input && !safeTrim(input.value)) {
        input.value = models[0];
      }
      if (!silent) {
        showStatusMessage("Đã nạp thành công " + models.length + " model từ 9router.", "success");
      }
    }, function (error) {
      if (fetchId !== modelFetchId) return;
      if (btn) btn.disabled = false;
      if (!silent) {
        showStatusMessage("Không thể nạp model từ 9router: " + error.message, "error");
      }
    });
  }

  function toggleProviderFields(provider) {
    var googleModel = getElement("setting-model-select");
    var routerModel = getElement("setting-model-custom");
    var btnFetch = getElement("btn-fetch-models");
    var hint = getElement("key-hint");
    var modelHint = getElement("model-hint");
    if (googleModel) googleModel.style.display = provider === "google" ? "block" : "none";
    if (routerModel) routerModel.style.display = provider === "google" ? "none" : "block";
    if (btnFetch) btnFetch.style.display = provider === "google" ? "none" : "inline-block";
    if (hint) hint.textContent = provider === "google"
      ? "Nhập Gemini API key. Key được lưu cục bộ trên máy này."
      : "Dùng key của 9router nếu máy chủ yêu cầu. Chọn model GPT hoặc Gemini trong danh sách.";
    if (modelHint) {
      modelHint.textContent = provider === "google"
        ? "Chọn model Gemini chính hãng khả dụng."
        : "Bấm 'Tải model từ 9router' hoặc gõ để chọn từ danh sách model thực tế đang có.";
    }
  }

  function updateTemperatureLabel(value) {
    var label = getElement("val-temp");
    if (label) label.textContent = String(value);
  }

  function applyTheme(theme, silent) {
    document.body.className = theme === "light" ? "theme-light" : "theme-dark";
    preferences.theme = theme === "light" ? "light" : "dark";
    if (!silent) {
      try { localStorage.setItem(PREFERENCES_KEY, JSON.stringify(savedPreferences())); } catch (_) {}
    }
  }

  function showStatusMessage(message, type) {
    var status = getElement("settings-status");
    if (!status) return;
    status.textContent = message;
    status.className = "status-msg " + type;
  }

  function showLoading(show, message) {
    var overlay = getElement("loading-overlay");
    var label = getElement("loading-text");
    if (!overlay) return;
    if (show) {
      if (label) label.textContent = message || "Đang xử lý...";
      overlay.classList.remove("hidden");
    } else {
      overlay.classList.add("hidden");
    }
  }

  function createInlineChatActivity(initialHeadline) {
    var chatContainer = getElement("chat-messages");
    var container = document.createElement("div");
    container.className = "chat-msg ai-msg";

    var bubble = document.createElement("div");
    bubble.className = "msg-bubble ai-activity-bubble";

    var header = document.createElement("div");
    header.className = "ai-activity-header";

    var titleWrap = document.createElement("div");
    titleWrap.className = "ai-activity-title-wrap";

    var orb = document.createElement("span");
    orb.className = "ai-sparkle-orb";
    orb.innerHTML = "<svg viewBox='0 0 24 24' fill='currentColor' aria-hidden='true'><path d='M12 2L14.4 9.6L22 12L14.4 14.4L12 22L9.6 14.4L2 12L9.6 9.6L12 2Z'/></svg>";

    var titleEl = document.createElement("span");
    titleEl.className = "ai-shimmer-text";
    titleEl.textContent = initialHeadline || "Đang suy nghĩ...";

    titleWrap.appendChild(orb);
    titleWrap.appendChild(titleEl);

    var meta = document.createElement("div");
    meta.className = "ai-activity-meta";

    var timerEl = document.createElement("span");
    timerEl.className = "ai-activity-timer";
    timerEl.textContent = "0s";

    var toggleBtn = document.createElement("button");
    toggleBtn.type = "button";
    toggleBtn.className = "ai-activity-toggle";
    toggleBtn.title = "Ẩn/hiện tiến trình";
    toggleBtn.textContent = "▾";
    toggleBtn.style.display = "none";

    meta.appendChild(timerEl);
    meta.appendChild(toggleBtn);
    header.appendChild(titleWrap);
    header.appendChild(meta);
    bubble.appendChild(header);

    var thoughtEl = document.createElement("div");
    thoughtEl.className = "ai-activity-thought";
    thoughtEl.style.display = "none";
    bubble.appendChild(thoughtEl);

    var stepsEl = document.createElement("div");
    stepsEl.className = "ai-activity-steps";
    stepsEl.style.display = "none";
    bubble.appendChild(stepsEl);

    var isCollapsed = false;
    toggleBtn.onclick = function () {
      isCollapsed = !isCollapsed;
      if (isCollapsed) {
        stepsEl.classList.add("collapsed");
        toggleBtn.textContent = "▸";
      } else {
        stepsEl.classList.remove("collapsed");
        toggleBtn.textContent = "▾";
      }
    };

    container.appendChild(bubble);

    var startTs = Date.now();
    var timerId = setInterval(function () {
      var secs = Math.floor((Date.now() - startTs) / 1000);
      timerEl.textContent = secs + "s";
    }, 1000);

    var stepMap = {};
    var activeKey = null;

    function scrollChatBottom() {
      if (chatContainer) chatContainer.scrollTop = chatContainer.scrollHeight;
    }

    function setStepDot(row, state) {
      var dot = row.querySelector(".ai-step-dot");
      if (!dot) return;
      dot.className = "ai-step-dot is-" + state;
      if (state === "done") dot.textContent = "✓";
      else if (state === "warn") dot.textContent = "!";
      else if (state === "info") dot.textContent = "•";
      else dot.textContent = "";

      row.className = "ai-step-row" + (state === "active" ? " is-active" : "");
    }

    var controller = {
      el: container,
      mount: function () {
        if (chatContainer) {
          chatContainer.appendChild(container);
          scrollChatBottom();
        }
      },
      detach: function () {
        if (container && container.parentNode) {
          container.parentNode.removeChild(container);
        }
      },
      setHeadline: function (textLabel) {
        if (titleEl) titleEl.textContent = textLabel || "Đang xử lý...";
        scrollChatBottom();
      },
      setThought: function (thoughtText) {
        if (!thoughtEl) return;
        if (!thoughtText) {
          thoughtEl.style.display = "none";
          thoughtEl.textContent = "";
        } else {
          thoughtEl.style.display = "block";
          thoughtEl.textContent = thoughtText;
        }
        scrollChatBottom();
      },
      pushStep: function (key, htmlLabel, state) {
        var stepState = state || "active";
        if (stepState === "active" && activeKey && activeKey !== key && stepMap[activeKey]) {
          var prevRow = stepMap[activeKey];
          if (prevRow.classList.contains("is-active")) {
            setStepDot(prevRow, "done");
          }
        }

        var row = stepMap[key];
        if (!row) {
          row = document.createElement("div");
          row.className = "ai-step-row";
          row.innerHTML = "<span class='ai-step-dot'></span><div class='ai-step-body'></div>";
          stepsEl.appendChild(row);
          stepMap[key] = row;
          stepsEl.style.display = "flex";
          toggleBtn.style.display = "inline-flex";
        }

        var bodyEl = row.querySelector(".ai-step-body");
        if (bodyEl) bodyEl.innerHTML = htmlLabel;
        setStepDot(row, stepState);
        if (stepState === "active") activeKey = key;
        stepsEl.scrollTop = stepsEl.scrollHeight;
        scrollChatBottom();
      },
      dispose: function () {
        if (timerId) {
          clearInterval(timerId);
          timerId = null;
        }
        if (container && container.parentNode) {
          container.parentNode.removeChild(container);
        }
      }
    };

    controller.mount();
    return controller;
  }

  function renderResult(text) {
    clearPendingWordDraft();
    var output = getElement("output-result");
    if (output) output.innerText = text;
    var card = document.querySelector(".result-section");
    if (card && card.scrollIntoView) card.scrollIntoView({ behavior: "smooth" });
  }

  function clearPendingWordDraft() {
    pendingWordDraft = null;
    var genericActions = getElement("generic-result-actions");
    var wordAction = getElement("btn-create-word-draft");
    var ocrActions = getElement("ocr-result-actions");
    if (genericActions) genericActions.style.display = "flex";
    if (wordAction) wordAction.style.display = "none";
    if (ocrActions) ocrActions.style.display = "none";
  }

  function showOcrResultActions(payload) {
    lastOcrPayload = payload;
    var ocrActions = getElement("ocr-result-actions");
    if (ocrActions) ocrActions.style.display = "flex";
    var genericActions = getElement("generic-result-actions");
    if (genericActions) genericActions.style.display = "none";
    var wordAction = getElement("btn-create-word-draft");
    if (wordAction) wordAction.style.display = "none";
  }

  function showPendingWordDraft(draft) {
    pendingWordDraft = draft;
    var genericActions = getElement("generic-result-actions");
    var wordAction = getElement("btn-create-word-draft");
    var ocrActions = getElement("ocr-result-actions");
    if (genericActions) genericActions.style.display = "none";
    if (ocrActions) ocrActions.style.display = "none";
    if (wordAction) wordAction.style.display = "block";
  }

  function updateOcrButtonLabel() {
    var ocrBtn = getElement("btn-run-ocr");
    if (!ocrBtn) return;
    var h = String(currentHost).toLowerCase();
    var isWord = h === "word" || h === "document";
    var isPpt = h === "powerpoint" || h === "presentation";
    if (typeof Word !== "undefined" && Word.run) isWord = true;
    else if (typeof Excel !== "undefined" && Excel.run) { isWord = false; isPpt = false; }
    else if (typeof PowerPoint !== "undefined") { isPpt = true; isWord = false; }

    var count = (currentOcrFiles && currentOcrFiles.length) ? currentOcrFiles.length : (currentOcr && currentOcr.base64 ? 1 : 0);
    var targetApp = isPpt ? "PowerPoint" : (isWord ? "Word" : "Excel");
    if (count > 1) {
      ocrBtn.textContent = "⚡ Quét hàng loạt (" + count + " tệp) sang " + targetApp;
    } else {
      ocrBtn.textContent = isPpt ? "⚡ Chèn vào slide PowerPoint" : (isWord ? "⚡ Chèn bảng vào Word" : "⚡ Quét bảng sang Excel");
    }
  }

  function updateHostBadge(host) {
    var h = String(host || "").toLowerCase();
    var isWord = h === "word" || h === "document";
    var isPpt = h === "powerpoint" || h === "presentation";
    var isExcel = !isWord && !isPpt;

    var badge = getElement("host-badge");
    if (badge) {
      badge.textContent = isPpt ? "PowerPoint" : (isWord ? "Word" : "Excel");
      badge.className = "badge online";
    }
    var ocrTitle = getElement("ocr-group-title");
    if (ocrTitle) {
      if (isPpt) {
        ocrTitle.textContent = "📸 2. OCR ẢNH & NỘI DUNG SANG POWERPOINT";
      } else if (isWord) {
        ocrTitle.textContent = "📸 2. OCR ẢNH & VĂN BẢN SANG WORD";
      } else {
        ocrTitle.textContent = "📸 2. OCR ẢNH & HÓA ĐƠN SANG EXCEL";
      }
    }
    var excelGroups = document.querySelectorAll(".host-excel-only");
    for (var i = 0; i < excelGroups.length; i++) {
      excelGroups[i].style.display = isExcel ? "block" : "none";
    }
    var pptGroups = document.querySelectorAll(".host-powerpoint-only");
    for (var j = 0; j < pptGroups.length; j++) {
      pptGroups[j].style.display = isPpt ? "block" : "none";
    }
    updateOcrButtonLabel();
  }

  function requestJson(url, payload, onSuccess, onFailure) {
    var xhr = new XMLHttpRequest();
    xhr.open("POST", url, true);
    xhr.timeout = 240000;
    xhr.setRequestHeader("Content-Type", "application/json");
    xhr.onreadystatechange = function () {
      if (xhr.readyState !== 4) return;
      var data = {};
      try { data = JSON.parse(xhr.responseText || "{}"); } catch (_) {}
      if (xhr.status >= 200 && xhr.status < 300) onSuccess(data);
      else onFailure(new Error(data.error || ("Lỗi HTTP " + xhr.status)));
    };
    xhr.onerror = function () { onFailure(new Error("Không thể kết nối máy chủ add-in.")); };
    xhr.ontimeout = function () { onFailure(new Error("Yêu cầu quá thời gian phản hồi.")); };
    try { xhr.send(JSON.stringify(payload)); } catch (error) { onFailure(error); }
  }

  function requireSessionKey() {
    var providerField = getElement("setting-provider");
    var sameProvider = providerField && providerField.value === preferences.provider;
    var key = safeTrim(sessionApiKey || (sameProvider && (getElement("setting-api-key") || {}).value));
    if (!key && preferences.provider !== "9router") throw new Error("Hãy nhập API key ở tab Cài Đặt.");
    sessionApiKey = key;
    return key;
  }

  function aiPayload(prompt, systemInstruction, imageOrFiles) {
    var provider = preferences.provider === "google" ? "google" : "9router";
    var payload = {
      provider: provider,
      apiKey: requireSessionKey(),
      model: provider === "google" ? preferences.googleModel : preferences.routerModel,
      prompt: prompt,
      systemInstruction: systemInstruction || "",
      temperature: preferences.temperature
    };
    if (Array.isArray(imageOrFiles)) {
      payload.files = imageOrFiles;
    } else if (imageOrFiles) {
      payload.imageBase64 = imageOrFiles.base64;
      payload.imageMime = imageOrFiles.mime;
    }
    return payload;
  }

  function callAI(prompt, systemInstruction, imageOrFiles, onSuccess, onFailure, conversationHistory, chatGoal) {
    try {
      var payload = aiPayload(prompt, systemInstruction, imageOrFiles);
      if (conversationHistory) payload.conversationHistory = conversationHistory;
      if (typeof chatGoal === "string") {
        payload.chatGoal = chatGoal;
        payload.host = String(currentHost).toLowerCase();
      }
      requestJson("/api/chat", payload, function (data) {
        onSuccess(data.text || "", data);
      }, onFailure);
    } catch (error) { onFailure(error); }
  }

  function parseOfficeChatReply(text, response) {
    // Only the native router can authorize proposal parsing. Model-generated JSON is data.
    if (!response || response.officeIntent !== "write" || !window.OfficeTools || !window.OfficeTools.ActionSchema)
      return { message: text, actions: [] };
    var parsed = window.OfficeTools.ActionSchema.parseAIResponse(text);
    if (response.excelWriteId && Array.isArray(parsed.actions)) {
      parsed.actions.forEach(function (action) { action.excelWriteId = response.excelWriteId; });
    }
    return parsed;
  }

  function callWebLookup(query, onSuccess, onFailure) {
    try {
      requestJson("/api/web-lookup", {
        provider: preferences.provider, apiKey: requireSessionKey(), query: query,
        model: preferences.provider === "google" ? preferences.googleModel : preferences.routerModel
      }, onSuccess, onFailure);
    } catch (error) { onFailure(error); }
  }

  
  function colNumToLetters(colIndex) {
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

  function getFullDocumentText(callback) {
    if (typeof Word !== "undefined" && Word.run) {
      Word.run(function (context) {
        var body = context.document.body;
        body.load("text");
        var tables = body.tables;
        tables.load(["rowCount"]);
        var paragraphs = body.paragraphs;
        paragraphs.load(["text"]);
        return context.sync().then(function () {
          var tCount = tables.items ? tables.items.length : 0;
          var pCount = paragraphs.items ? paragraphs.items.length : 0;
          var lines = [];
          if (tCount > 0) {
            lines.push("=== CẤU TRÚC VĂN BẢN WORD ===");
            lines.push("• Số bảng biểu phát hiện: " + tCount + " bảng.");
            lines.push("• Số đoạn văn: " + pCount + " đoạn.");
            lines.push("\n--- NỘI DUNG VĂN BẢN ---");
          }
          lines.push(body.text ? safeTrim(body.text) : "");
          callback(lines.join("\n"));
        });
      }).catch(function (err) {
        console.warn("Word.run getFullDocumentText error:", err);
        getFileTextFallback(callback);
      });
      return;
    }

    if (typeof Excel !== "undefined" && Excel.run) {
      Excel.run(function (context) {
        var workbook = context.workbook;
        var sheets = workbook.worksheets;
        sheets.load(["items/name", "items/visibility", "items/position"]);
        var sheet = workbook.worksheets.getActiveWorksheet();
        sheet.load("name");
        var range;
        try {
          range = sheet.getUsedRange();
          range.load(["address", "text", "values", "formulas", "formulasR1C1", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
        } catch (_) {
          callback("");
          return;
        }

        return context.sync().then(function () {
          var rows = range.rowCount || 0;
          var cols = range.columnCount || 0;
          if (rows === 0 || cols === 0) {
            callback("");
            return;
          }

          var lines = [];
          var allSheets = (sheets && sheets.items) ? sheets.items.map(function (s) { return s.name; }) : [];
          lines.push("=== TOÀN BỘ SỔ TÍNH EXCEL (WORKBOOK) ===");
          lines.push("Các Sheet hiện có: " + (allSheets.length ? allSheets.map(function(n) { return "'" + n + "'"; }).join(", ") : "'" + sheet.name + "'"));
          lines.push("Sheet đang kích hoạt: '" + sheet.name + "'");
          lines.push("Vùng dữ liệu (UsedRange): " + range.address + " (" + rows + " dòng x " + cols + " cột)");

          var headers = [];
          var rawHeaders = (range.values && range.values[0]) ? range.values[0] : [];
          for (var c = 0; c < cols; c++) {
            var colLetter = colNumToLetters((range.columnIndex || 0) + c);
            var hTitle = safeTrim(rawHeaders[c]) || ("Cột " + colLetter);
            headers.push({ letter: colLetter, title: hTitle, index: c });
          }

          // Trích xuất công thức THỰC TẾ và lỗi của từng cột
          lines.push("\n--- CẤU TRÚC VÀ CÔNG THỨC THỰC TẾ CÁC CỘT ---");
          var errorsList = [];
          for (var colIdx = 0; colIdx < cols; colIdx++) {
            var cLetter = headers[colIdx].letter;
            var cTitle = headers[colIdx].title;
            var colFormulas = [];
            var colFormulasR1C1 = [];

            for (var r = 0; r < rows; r++) {
              var f = (range.formulas && range.formulas[r]) ? range.formulas[r][colIdx] : "";
              var fR1C1 = (range.formulasR1C1 && range.formulasR1C1[r]) ? range.formulasR1C1[r][colIdx] : "";
              var val = (range.values && range.values[r]) ? range.values[r][colIdx] : "";
              var txt = (range.text && range.text[r]) ? range.text[r][colIdx] : "";
              var cellAddr = cLetter + ((range.rowIndex || 0) + r + 1);

              if (f && String(f).charAt(0) === "=") {
                if (colFormulas.indexOf(f) < 0 && colFormulas.length < 3) {
                  colFormulas.push(cellAddr + ": " + f);
                }
                if (fR1C1 && colFormulasR1C1.indexOf(fR1C1) < 0 && colFormulasR1C1.length < 2) {
                  colFormulasR1C1.push(fR1C1);
                }
              }

              var cellStr = String(txt || val || "").trim();
              if (/^#(?:N\/A|VALUE!|REF!|DIV\/0!|NAME\?|NUM!|NULL!)/i.test(cellStr)) {
                if (errorsList.length < 20) {
                  errorsList.push(cellAddr + " (" + cTitle + "): " + cellStr + (f ? " [Công thức: " + f + "]" : ""));
                }
              }
            }

            var colDesc = "• Cột " + cLetter + " (" + cTitle + "): ";
            if (colFormulas.length > 0) {
              colDesc += "CÓ CÔNG THỨC -> " + colFormulas.join("; ");
              if (colFormulasR1C1.length > 0) {
                colDesc += " [Dạng R1C1: " + colFormulasR1C1[0] + "]";
              }
            } else {
              colDesc += "Dữ liệu thường (không có công thức)";
            }
            lines.push(colDesc);
          }

          if (errorsList.length > 0) {
            lines.push("\n--- DANH SÁCH Ô BỊ LỖI CÔNG THỨC PHÁT HIỆN ĐƯỢC ---");
            for (var el = 0; el < errorsList.length; el++) {
              lines.push("  ⚠️ " + errorsList[el]);
            }
            if (errorsList.length >= 20) {
              lines.push("  ... và các ô tương tự ở các dòng dưới.");
            }
          }

          lines.push("\n--- DỮ LIỆU BẢNG TÍNH HIỂN THỊ (MẪU ĐẦU BẢNG) ---");
          var maxSampleRows = Math.min(rows, 35);
          for (var sr = 0; sr < maxSampleRows; sr++) {
            var rowVals = [];
            for (var sc = 0; sc < Math.min(cols, 15); sc++) {
              var cellVal = (range.text && range.text[sr]) ? range.text[sr][sc] : "";
              rowVals.push(cellVal !== undefined && cellVal !== null ? String(cellVal) : "");
            }
            var rowNum = (range.rowIndex || 0) + sr + 1;
            lines.push("Dòng " + rowNum + ": " + rowVals.join("\t"));
          }
          if (rows > maxSampleRows) {
            lines.push("... (còn tiếp " + (rows - maxSampleRows) + " dòng phía dưới)");
          }

          callback(lines.join("\n"));
        });
      }).catch(function (err) {
        console.warn("Excel.run getFullDocumentText error:", err);
        getFileTextFallback(callback);
      });
      return;
    }

    getFileTextFallback(callback);
  }

  function getFileTextFallback(callback) {
    if (typeof Office === "undefined" || !Office.context || !Office.context.document || !Office.context.document.getFileAsync) {
      return callback("");
    }
    try {
      Office.context.document.getFileAsync(Office.FileType.Text, { sliceSize: 65536 }, function (result) {
        if (!result || result.status !== Office.AsyncResultStatus.Succeeded) return callback("");
        var file = result.value;
        var sliceCount = file.sliceCount;
        var fullText = "";
        var loaded = 0;
        if (!sliceCount || sliceCount === 0) {
          file.closeAsync();
          return callback("");
        }
        function next(i) {
          file.getSliceAsync(i, function (sliceRes) {
            if (sliceRes && sliceRes.status === Office.AsyncResultStatus.Succeeded) {
              fullText += sliceRes.value.data;
              loaded++;
              if (loaded >= sliceCount) {
                file.closeAsync();
                callback(safeTrim(fullText));
              } else {
                next(i + 1);
              }
            } else {
              file.closeAsync();
              callback(safeTrim(fullText));
            }
          });
        }
        next(0);
      });
    } catch (_) { callback(""); }
  }

  function getDocumentContextForChat(callback) {
    getDocumentSelection(function (selection) {
      callback(selection ? { label: "Dữ liệu vùng được chọn", tag: "📎 Vùng chọn", text: selection } : null);
    });
  }

  function getDocumentSelection(callback) {
    if (typeof Excel !== "undefined" && Excel.run) {
      Excel.run(function (context) {
        var range = context.workbook.getSelectedRange();
        range.load(["address", "values", "formulas", "formulasR1C1", "text", "rowCount", "columnCount", "rowIndex", "columnIndex"]);
        var sheet = context.workbook.worksheets.getActiveWorksheet();
        sheet.load("name");
        var hasDv = false;
        try {
          if (range.dataValidation && typeof range.dataValidation.load === "function") {
            range.dataValidation.load(["rule", "errorAlert", "prompt"]);
            hasDv = true;
          }
        } catch (_) {}
        return context.sync().then(function () {
          var rows = range.rowCount || 0;
          var cols = range.columnCount || 0;
          if (rows === 0 || cols === 0) {
            fallbackToOfficeSelectedData(callback);
            return;
          }

          var lines = [];
          lines.push("=== VÙNG CHỌN HIỆN TẠI TRONG EXCEL ===");
          lines.push("Sheet: '" + sheet.name + "' | Ô/Vùng: " + range.address + " (" + rows + " dòng x " + cols + " cột)");

          if (hasDv && range.dataValidation && range.dataValidation.rule) {
            var rule = range.dataValidation.rule;
            var dvInfo = [];
            if (rule.list && rule.list.source) {
              dvInfo.push("Danh sách Dropdown (List) có nguồn: " + rule.list.source + " [inCellDropDown: " + (rule.list.inCellDropDown !== false) + "]");
            }
            if (rule.wholeNumber) dvInfo.push("Số nguyên (" + (rule.wholeNumber.operator || "Between") + "): " + rule.wholeNumber.formula1 + (rule.wholeNumber.formula2 ? " đến " + rule.wholeNumber.formula2 : ""));
            if (rule.decimal) dvInfo.push("Số thập phân (" + (rule.decimal.operator || "Between") + "): " + rule.decimal.formula1);
            if (rule.date) dvInfo.push("Ngày tháng (" + (rule.date.operator || "Between") + "): " + rule.date.formula1);
            if (rule.custom && rule.custom.formula) dvInfo.push("Công thức tùy chỉnh: " + rule.custom.formula);
            var promptObj = range.dataValidation.prompt;
            if (promptObj && (promptObj.title || promptObj.message)) {
              dvInfo.push("Gợi ý nhập liệu (Prompt): \"" + (promptObj.title || "") + " - " + (promptObj.message || "") + "\"");
            }
            if (dvInfo.length > 0) {
              lines.push("• Quy tắc Data Validation thực tế tại ô này: " + dvInfo.join("; "));
            }
          }

          if (rows === 1 && cols === 1) {
            var val = (range.values && range.values[0]) ? range.values[0][0] : "";
            var formula = (range.formulas && range.formulas[0]) ? range.formulas[0][0] : "";
            var formulaR1C1 = (range.formulasR1C1 && range.formulasR1C1[0]) ? range.formulasR1C1[0][0] : "";
            var dispText = (range.text && range.text[0]) ? range.text[0][0] : val;

            if (formula && String(formula).charAt(0) === "=") {
              lines.push("• Công thức thực tế tại " + range.address + ": " + formula);
              if (formulaR1C1 && formulaR1C1 !== formula) {
                lines.push("• Công thức dạng R1C1: " + formulaR1C1);
              }
            } else {
              lines.push("• Ô này không có công thức (chỉ có giá trị thuần).");
            }
            lines.push("• Giá trị hiển thị: " + dispText);
          } else {
            lines.push("Dữ liệu các ô đang chọn:");
            var formulasList = [];
            for (var r = 0; r < Math.min(rows, 10); r++) {
              var rowParts = [];
              for (var c = 0; c < Math.min(cols, 10); c++) {
                var cVal = (range.values && range.values[r]) ? range.values[r][c] : "";
                var cForm = (range.formulas && range.formulas[r]) ? range.formulas[r][c] : "";
                var cText = (range.text && range.text[r]) ? range.text[r][c] : cVal;
                var cellLetter = colNumToLetters((range.columnIndex || 0) + c);
                var cellAddr = cellLetter + ((range.rowIndex || 0) + r + 1);

                if (cForm && String(cForm).charAt(0) === "=") {
                  formulasList.push(cellAddr + ": " + cForm);
                }
                rowParts.push(cellAddr + "=\"" + cText + "\"");
              }
              lines.push("  - " + rowParts.join(", "));
            }
            if (formulasList.length > 0) {
              lines.push("\nCông thức thực tế phát hiện trong vùng chọn:");
              for (var fl = 0; fl < Math.min(formulasList.length, 10); fl++) {
                lines.push("  • " + formulasList[fl]);
              }
            }
          }

          callback(lines.join("\n"));
        });
      }).catch(function (err) {
        console.warn("Excel.run getDocumentSelection error:", err);
        fallbackToOfficeSelectedData(callback);
      });
      return;
    }

    fallbackToOfficeSelectedData(callback);
  }

  function fallbackToOfficeSelectedData(callback) {
    if (typeof Office === "undefined" || !Office.context || !Office.context.document) return callback("");
    try {
      Office.context.document.getSelectedDataAsync(Office.CoercionType.Text, { valueFormat: "unformatted", filterType: "all" }, function (result) {
        callback(result && result.status === Office.AsyncResultStatus.Succeeded && result.value ? safeTrim(result.value) : "");
      });
    } catch (_) { callback(""); }
  }

    function cleanMarkdownIntro(text) {
    if (!text) return "";
    return text.replace(/^Dưới đây là [^\n]+(?:\n\n|\n)/i, "")
               .replace(/^[^\n]*sao chép vào Microsoft Word[^\n]*(?:\n\n|\n)/i, "");
  }

  function markdownToOfficeHtml(raw) {
    if (!raw) return "";
    var md = cleanMarkdownIntro(raw.trim());
    if (/^<(?:table|div|html|body|p)\b/i.test(md)) {
      return md;
    }
    var lines = md.split("\n");
    var html = '<div style="font-family:Times New Roman,serif; font-size:13pt; line-height:1.35; color:#000000;">';
    var inTable = false;
    var tableRows = [];

    function formatInline(str) {
      if (!str) return "";
      return str
        .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
        .replace(/\*\*([^*]+)\*\*/g, "<b>$1</b>")
        .replace(/\*([^*]+)\*/g, "<i>$1</i>")
        .replace(/`([^`]+)`/g, "<code>$1</code>");
    }

    function flushTable() {
      if (!tableRows.length) return "";
      var t = '<table style="width:100%; border-collapse:collapse; margin:8pt 0; font-family:Times New Roman,serif; font-size:12pt;" border="1">';
      for (var r = 0; r < tableRows.length; r++) {
        var row = tableRows[r];
        var isHeader = (r === 0);
        t += '<tr' + (isHeader ? ' style="background-color:#f2f2f2; font-weight:bold;"' : '') + '>';
        for (var c = 0; c < row.length; c++) {
          var tag = isHeader ? 'th' : 'td';
          t += '<' + tag + ' style="border:1px solid #000; padding:4pt 6pt;">' + formatInline(row[c]) + '</' + tag + '>';
        }
        t += '</tr>';
      }
      t += '</table>';
      tableRows = [];
      return t;
    }

    for (var i = 0; i < lines.length; i++) {
      var line = lines[i].trim();
      if (!line) {
        if (inTable) { html += flushTable(); inTable = false; }
        continue;
      }

      if (/^[-*_]{3,}/.test(line)) {
        if (inTable) { html += flushTable(); inTable = false; }
        continue;
      }

      if (/^\|.*\|$/.test(line)) {
        if (/^\|[\s\-:]+\|$/.test(line)) continue;
        var cells = line.slice(1, -1).split("|").map(function(c) { return c.trim(); });
        tableRows.push(cells);
        inTable = true;
        continue;
      } else if (inTable) {
        html += flushTable();
        inTable = false;
      }

      // Tách Điều X và các khoản con (1., 2. hoặc 1.1., 1.2., a), b)...)
      var matchDieu = line.match(/^(?:#{1,6}\s*)?(?:[*_]{2})?(Điều\s+\d+[\.:]?\s*[^0-9\n\r:]+[:\.]?)(?:[*_]{2})?\s*(.*)$/i);
      if (matchDieu) {
        var dTitle = matchDieu[1].replace(/[:\.\s]+$/, "").trim();
        var dBody = matchDieu[2].trim();
        html += '<p style="font-size:13pt; font-weight:bold; margin-top:14pt; margin-bottom:4pt; text-align:left;">' + formatInline(dTitle) + '</p>';
        if (dBody) {
          var splitRegex = /(?=(?:^|\s)(?:\d+\.\d+|\d+)\.?\s+[A-ZÀ-Ỹ])|(?=(?:^|\s)[a-z]\)\s+[A-ZÀ-Ỹa-zà-ỹ])/;
          var subClauses = dBody.split(splitRegex);
          for (var sc = 0; sc < subClauses.length; sc++) {
            var subText = subClauses[sc].trim();
            if (subText) {
              html += '<p style="text-align:justify; text-indent:24pt; margin-top:2pt; margin-bottom:4pt; line-height:1.35;">' + formatInline(subText) + '</p>';
            }
          }
        }
        continue;
      }

      var hMatch = line.match(/^(#{1,6})\s+(.*)$/);
      if (hMatch) {
        var level = hMatch[1].length;
        var hText = formatInline(hMatch[2]);
        var isCenter = /CỘNG HÒA|ĐỘC LẬP|HỢP ĐỒNG|BIÊN BẢN|TỜ TRÌNH/i.test(hText);
        html += '<p style="font-size:14pt; font-weight:bold; margin-top:12pt; margin-bottom:4pt; text-align:' + (isCenter ? 'center' : 'left') + ';">' + hText + '</p>';
        continue;
      }

      if (/^\*\*CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM\*\*/i.test(line) || /^\*\*Độc lập/i.test(line)) {
        html += '<p style="text-align:center; font-weight:bold; margin:2pt 0; font-size:13pt;">' + formatInline(line) + '</p>';
        continue;
      }

      if (/^[\*\-]\s+(.*)$/.test(line)) {
        var bText = formatInline(line.replace(/^[\*\-]\s+/, ""));
        html += '<p style="margin-left:24pt; margin-top:2pt; margin-bottom:2pt; text-align:justify; line-height:1.35;">• ' + bText + '</p>';
        continue;
      }

      var inlineFormatted = formatInline(line);
      var isTitle = /^(?:HỢP ĐỒNG|BIÊN BẢN|TỜ TRÌNH)/i.test(line.replace(/[*#]/g, "").trim());
      if (isTitle) {
        html += '<p style="text-align:center; font-weight:bold; font-size:15pt; margin-top:14pt; margin-bottom:8pt; text-transform:uppercase;">' + inlineFormatted + '</p>';
      } else {
        html += '<p style="text-align:justify; text-indent:24pt; margin-top:3pt; margin-bottom:4pt; line-height:1.35;">' + inlineFormatted + '</p>';
      }
    }

    if (inTable) html += flushTable();
    html += '</div>';
    return html;
  }

  function replaceSelection(text, callback) {
    if (!text) return callback(false);
    if (typeof Office === "undefined" || !Office.context || !Office.context.document) {
      renderResult(text);
      return callback(true);
    }
    var html = markdownToOfficeHtml(text);
    try {
      Office.context.document.setSelectedDataAsync(html, { coercionType: Office.CoercionType.Html }, function (result) {
        if (result && result.status === Office.AsyncResultStatus.Succeeded) {
          callback(true);
        } else {
          var cleanPlain = text.replace(/[*#`_]/g, "");
          Office.context.document.setSelectedDataAsync(cleanPlain, { coercionType: Office.CoercionType.Text }, function (txtRes) {
            callback(txtRes && txtRes.status === Office.AsyncResultStatus.Succeeded);
          });
        }
      });
    } catch (_) { callback(false); }
  }

  function resolveThenable(thenable, onSuccess, onFailure) {
    if (!thenable || typeof thenable.then !== "function") return onFailure(new Error("Office.js không trả về tác vụ hợp lệ."));
    thenable.then(onSuccess, onFailure);
  }

  function resolveThenableWithTimeout(thenable, timeoutMs, onSuccess, onFailure) {
    if (!thenable || typeof thenable.then !== "function") return onFailure(new Error("Office.js không trả về tác vụ hợp lệ."), false);
    var complete = false;
    var timer = setTimeout(function () {
      if (complete) return;
      complete = true;
      onFailure(new Error("Word không phản hồi sau 15 giây. Dự thảo có thể vẫn đang được Word xử lý; không bấm tạo lại. Hãy kiểm tra tài liệu rồi đóng/mở lại task pane."), true);
    }, timeoutMs);
    thenable.then(function (result) {
      if (complete) return;
      complete = true;
      clearTimeout(timer);
      onSuccess(result);
    }, function (error) {
      if (complete) return;
      complete = true;
      clearTimeout(timer);
      onFailure(error, false);
    });
  }

  function ensureExcel() {
    if (typeof OfficeTools === "undefined" || !OfficeTools.ExcelAdapter) throw new Error("Chưa tải mô-đun Excel.");
    if (String(currentHost).toLowerCase() !== "excel") throw new Error("Hãy mở tác vụ này trong Excel.");
  }

  function ensureWord() {
    if (typeof OfficeTools === "undefined" || !OfficeTools.WordAdapter) throw new Error("Chưa tải mô-đun Word.");
    if (String(currentHost).toLowerCase() !== "word") throw new Error("Hãy mở tác vụ này trong Word.");
  }

  function previewMessage(title, lines) {
    return title + "\n\n" + lines.filter(Boolean).join("\n") + "\n\nChọn OK để áp dụng. Chọn Hủy để giữ nguyên dữ liệu.";
  }

  function runExcelClean() {
    try { ensureExcel(); } catch (error) { return renderResult("Lỗi: " + error.message); }
    showLoading(true, "Đang tạo bản xem trước làm sạch Excel...");
    resolveThenable(OfficeTools.ExcelAdapter.previewClean({ splitNames: true, normalizePhones: true, normalizeDates: true, removeDuplicates: true, fillMissing: true }), function (plan) {
      showLoading(false);
      var summary = plan.summary || {};
      var message = previewMessage("BẢN XEM TRƯỚC LÀM SẠCH", [
        "Vùng: " + plan.address,
        "Ô sẽ cập nhật: " + (summary.changedCells || 0),
        "Dòng trùng sẽ bỏ: " + (summary.duplicateRows || 0),
        "Ô khuyết được điền: " + (summary.filledCells || 0),
        "Cột tách tên mới: " + ((plan.addedColumns || []).length)
      ]);
      renderResult(message.replace(/\n\nChọn OK[\s\S]*$/, ""));
      if (!window.confirm(message)) return;
      showLoading(true, "Đang ghi dữ liệu đã xác nhận vào Excel...");
      resolveThenable(OfficeTools.ExcelAdapter.applyClean(plan, { confirmed: true }), function (result) {
        showLoading(false); renderResult("Đã làm sạch Excel an toàn tại " + result.address + ".");
      }, function (error) { showLoading(false); renderResult("Lỗi làm sạch: " + error.message); });
    }, function (error) { showLoading(false); renderResult("Không thể tạo xem trước: " + error.message); });
  }

  function runExcelAnalysis() {
    try { ensureExcel(); } catch (error) { return renderResult("Lỗi: " + error.message); }
    showLoading(true, "Đang phân tích vùng Excel...");
    resolveThenable(OfficeTools.ExcelAdapter.previewAnalysis({}), function (analysis) {
      showLoading(false);
      var chart = analysis.chart;
      var message = previewMessage("BẢN XEM TRƯỚC PHÂN TÍCH", [
        "Vùng: " + analysis.address,
        (analysis.findings || []).join("\n"),
        "Điểm bất thường: " + (analysis.anomalies || []).length,
        chart ? "Biểu đồ: " + chart.type + " - " + chart.title : "Không đủ dữ liệu để chèn biểu đồ."
      ]);
      renderResult(message.replace(/\n\nChọn OK[\s\S]*$/, ""));
      if (!chart || !window.confirm(message)) return;
      showLoading(true, "Đang chèn biểu đồ Excel...");
      resolveThenable(OfficeTools.ExcelAdapter.applyAnalysis(analysis, { confirmed: true, position: { start: "H2", end: "P20" } }), function (result) {
        showLoading(false); renderResult("Đã chèn biểu đồ " + result.chartName + ". " + (analysis.findings || []).join("\n"));
      }, function (error) { showLoading(false); renderResult("Lỗi biểu đồ: " + error.message); });
    }, function (error) { showLoading(false); renderResult("Không thể phân tích: " + error.message); });
  }

  var workbookScanCancelled = false;

  function runWorkbookAnalysis(customUserPrompt, callbackWhenDone, chat) {
    try { ensureExcel(); } catch (error) { return renderResult("Lỗi: " + error.message); }
    if (!OfficeTools.WorkbookScanner) {
      return renderResult("Lỗi: Chưa tải mô-đun WorkbookScanner.");
    }

    var originDocIdentityKey = getDocumentStorageKey();

    var progressBox = getElement("workbook-scan-progress");
    var progressText = getElement("scan-progress-text");
    var progressBar = getElement("scan-progress-bar");
    var btnCancel = getElement("btn-cancel-scan");

    workbookScanCancelled = false;
    if (progressBox) progressBox.style.display = "block";
    if (progressText) progressText.innerText = "Đang bắt đầu quét các sheet...";
    if (progressBar) progressBar.style.width = "5%";

    if (btnCancel) {
      btnCancel.onclick = function () {
        workbookScanCancelled = true;
        if (progressText) progressText.innerText = "Đang hủy thao tác quét...";
      };
    }

    var scanOpts = {
      onProgress: function (p) {
        if (progressText) {
          progressText.innerText = "Đang quét: '" + p.currentSheet + "' (" + p.index + "/" + p.total + ")";
        }
        if (progressBar) {
          var pct = Math.round((p.index / p.total) * 100);
          progressBar.style.width = pct + "%";
        }
      },
      isCancelled: function () {
        return workbookScanCancelled;
      }
    };

    OfficeTools.WorkbookScanner.scanWorkbook(scanOpts).then(function (scanResult) {
      if (chat && !chat.isCurrent()) return;
      if (progressBox) progressBox.style.display = "none";

      var digest = OfficeTools.WorkbookScanner.generateWorkbookDigest(scanResult);

      var prompt = "Dưới đây là cấu trúc toàn bộ workbook Excel hiện tại:\n\n" + digest + "\n\n";
      if (customUserPrompt) {
        prompt += "[YÊU CẦU CỦA NGƯỜI DÙNG]: " + customUserPrompt + "\n\n";
      } else {
        prompt += "[YÊU CẦU]: Hãy phân tích toàn diện workbook, tìm các cột có thể tự động tính toán, phát hiện lỗi công thức (nếu có), và đề xuất giải pháp tối ưu hóa bằng công thức.\n\n";
      }

      var tabChat = getElement("tab-chat");
      var btnChatTab = document.querySelector(".nav-tabs .tab-btn[data-tab='tab-chat']");
      if (btnChatTab && tabChat) {
        Array.prototype.forEach.call(document.querySelectorAll(".nav-tabs .tab-btn"), function (item) { item.classList.remove("active"); });
        Array.prototype.forEach.call(document.querySelectorAll(".tab-content"), function (item) { item.classList.remove("active"); });
        btnChatTab.classList.add("active");
        tabChat.classList.add("active");
      }

      var wbActivity = createInlineChatActivity("Đang lập kế hoạch công thức Workbook...");
      wbActivity.pushStep("scan", "Đã quét " + scanResult.sheets.length + " sheet", "done");
      wbActivity.pushStep("plan", "Đang phân tích & tối ưu công thức...", "active");
      var system = "Bạn là chuyên gia tự động hóa và tối ưu công thức Microsoft Excel 2019. Luôn sử dụng cú pháp R1C1 tiếng Anh chuẩn xác.";

      if (chat && !chat.isCurrent()) {
        wbActivity.dispose();
        return;
      }
      callAI(prompt, system, null, function (reply, response) {
        wbActivity.dispose();
        var parsed = parseOfficeChatReply(reply, response);

        // Tự động gắn fingerprint của sheet tương ứng vào action để preflight an toàn
        if (parsed.actions && parsed.actions.length) {
          parsed.actions.forEach(function (act) {
            var matchingSheet = scanResult.sheets.find(function (sh) { return sh.name === act.sheetName; });
            if (matchingSheet && act.type === "insertExcelColumn") {
              act.fingerprint = matchingSheet.fingerprint;
            }
          });
        }

        if (chat) {
          if (!chat.isCurrent()) return;
          if (getDocumentStorageKey() === originDocIdentityKey) renderWorkbookOverviewCard(scanResult);
          chat.finish(parsed.message || reply, "📑 Phân tích Workbook (" + scanResult.sheets.length + " sheet)",
            parsed.actions, true, null, response && response.officeIntent);
          return;
        }
        if (getDocumentStorageKey() !== originDocIdentityKey) {
          saveBackgroundDocMessage(
            originDocIdentityKey,
            "ai",
            parsed.message || reply,
            "📑 Phân tích Workbook (" + scanResult.sheets.length + " sheet)",
            parsed.actions,
            null
          );
          showToast("AI đã phân tích xong Workbook nền.", "info");
          if (callbackWhenDone) callbackWhenDone(null, parsed);
          return;
        }

        // Hiển thị thẻ tổng quan cấu trúc Workbook trước
        renderWorkbookOverviewCard(scanResult);

        // Hiển thị bong bóng phản hồi kèm các Diff Card
        appendChatBubble(parsed.message || reply, "ai", "📑 Phân tích Workbook (" + scanResult.sheets.length + " sheet)",
          parsed.actions, false, null, null, null, { officeIntent: response && response.officeIntent });

        if (callbackWhenDone) callbackWhenDone(null, parsed);
      }, function (err) {
        wbActivity.dispose();
        var errText = "Lỗi phân tích AI: " + (err && err.message ? err.message : String(err));
        if (chat) {
          chat.finish(errText, "📑 Phân tích Workbook", null, false);
          return;
        }
        if (getDocumentStorageKey() !== originDocIdentityKey) {
          saveBackgroundDocMessage(originDocIdentityKey, "ai", errText, null, null, null);
          showToast("Phân tích Workbook nền gặp lỗi.", "warning");
          if (callbackWhenDone) callbackWhenDone(err);
          return;
        }
        if (callbackWhenDone) callbackWhenDone(err);
        else appendChatBubble(errText, "ai");
      }, chat && chat.history, customUserPrompt || "Phân tích toàn bộ workbook");
    }).catch(function (scanErr) {
      if (progressBox) progressBox.style.display = "none";
      showToast(scanErr.message, "warning");
      renderResult("Quét Workbook dừng: " + scanErr.message);
      if (callbackWhenDone) callbackWhenDone(scanErr);
    });
  }

  function renderWorkbookOverviewCard(scanResult) {
    var container = getElement("chat-messages");
    if (!container || !scanResult) return;

    var card = document.createElement("div");
    card.className = "workbook-overview-card";

    var header = document.createElement("div");
    header.className = "workbook-overview-header";
    header.innerHTML = "<span>📑 TỔNG QUAN WORKBOOK (" + scanResult.sheets.length + " SHEET)</span>" +
      "<span style='font-size:10px; color:#93c5fd;'>" + (scanResult.summary.totalFormulas || 0) + " công thức</span>";
    card.appendChild(header);

    var stats = document.createElement("div");
    stats.className = "workbook-overview-stats";
    stats.innerText = "Tổng số sheet: " + scanResult.sheets.length + " | Lỗi phát hiện: " + (scanResult.summary.totalErrors || 0);
    card.appendChild(stats);

    var chipList = document.createElement("div");
    chipList.className = "sheet-chip-list";

    scanResult.sheets.forEach(function (sh) {
      var chip = document.createElement("span");
      chip.className = "sheet-chip" + (sh.stats && sh.stats.errorCount > 0 ? " has-error" : "");
      var info = sh.name + " (" + sh.dimensions.rowCount + "×" + sh.dimensions.columnCount + ")";
      if (sh.isProtected) info += " 🔒";
      if (sh.stats && sh.stats.errorCount > 0) info += " ⚠️ " + sh.stats.errorCount + " lỗi";
      chip.innerText = info;
      chipList.appendChild(chip);
    });

    card.appendChild(chipList);
    container.appendChild(card);
  }

  function safeEscapeHtml(str) {
    if (str === null || str === undefined) return "";
    return String(str)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }

  function parseJsonResult(text, label) {
    if (!text || typeof text !== "string") throw new Error(label + ": Phản hồi từ AI trống.");
    var trimmed = text.trim();
    if ((trimmed.charAt(0) === "{" && trimmed.charAt(trimmed.length - 1) === "}") ||
        (trimmed.charAt(0) === "[" && trimmed.charAt(trimmed.length - 1) === "]")) {
      try { return JSON.parse(trimmed); } catch (_) {}
    }
    var blockMatch = trimmed.match(/```(?:json)?\s*([\s\S]*?)\s*```/i);
    if (blockMatch && blockMatch[1]) {
      try { return JSON.parse(blockMatch[1].trim()); } catch (_) {}
    }
    var firstBrace = trimmed.indexOf("{");
    var lastBrace = trimmed.lastIndexOf("}");
    if (firstBrace !== -1 && lastBrace !== -1 && lastBrace > firstBrace) {
      try { return JSON.parse(trimmed.substring(firstBrace, lastBrace + 1)); } catch (_) {}
    }
    var firstBracket = trimmed.indexOf("[");
    var lastBracket = trimmed.lastIndexOf("]");
    if (firstBracket !== -1 && lastBracket !== -1 && lastBracket > firstBracket) {
      try { return JSON.parse(trimmed.substring(firstBracket, lastBracket + 1)); } catch (_) {}
    }
    throw new Error(label + " không đúng JSON. Hãy thử lại với ảnh/nội dung rõ hơn.");
  }

  function insertOcrToWord(payload, callback) {
    if (!payload || !payload.headers || !payload.rows) {
      if (callback) callback(false, "Không có dữ liệu bảng để chèn.");
      return;
    }
    var headers = payload.headers;
    var rows = payload.rows;

    var tableHtml = '<table style="width:100%; border-collapse:collapse; margin:10pt 0; font-family:\'Times New Roman\',serif; font-size:12pt;" border="1">' +
      '<thead><tr style="background-color:#1F4E78; color:#ffffff; font-weight:bold;">';
    headers.forEach(function(h) {
      tableHtml += '<th style="border:1px solid #000; padding:6pt 8pt; text-align:left;">' + safeEscapeHtml(h || "") + '</th>';
    });
    tableHtml += '</tr></thead><tbody>';
    rows.forEach(function(r, rIdx) {
      var bg = (rIdx % 2 === 1) ? ' style="background-color:#f9fbfd;"' : '';
      tableHtml += '<tr' + bg + '>';
      r.forEach(function(cell) {
        tableHtml += '<td style="border:1px solid #000; padding:5pt 8pt;">' + safeEscapeHtml(cell || "") + '</td>';
      });
      tableHtml += '</tr>';
    });
    tableHtml += '</tbody></table>';

    if (typeof Word !== "undefined" && Word.run) {
      Word.run(function (context) {
        var selection = context.document.getSelection();
        var insertLoc = (typeof Word !== "undefined" && Word.InsertLocation) ? Word.InsertLocation.replace : "Replace";
        selection.insertHtml(tableHtml, insertLoc);
        return context.sync();
      }).then(function () {
        if (callback) callback(true);
      }).catch(function (err) {
        if (typeof Office !== "undefined" && Office.context && Office.context.document && Office.context.document.setSelectedDataAsync) {
          Office.context.document.setSelectedDataAsync(tableHtml, { coercionType: Office.CoercionType.Html }, function (result) {
            if (result && result.status === Office.AsyncResultStatus.Succeeded) {
              if (callback) callback(true);
            } else {
              if (callback) callback(false, (result && result.error && result.error.message) || (err && err.message) || "Không thể chèn bảng vào Word.");
            }
          });
        } else {
          if (callback) callback(false, err ? err.message : "Word.run thất bại.");
        }
      });
    } else if (typeof Office !== "undefined" && Office.context && Office.context.document && Office.context.document.setSelectedDataAsync) {
      Office.context.document.setSelectedDataAsync(tableHtml, { coercionType: Office.CoercionType.Html }, function (result) {
        if (result && result.status === Office.AsyncResultStatus.Succeeded) {
          if (callback) callback(true);
        } else {
          if (callback) callback(false, (result && result.error && result.error.message) || "Không thể chèn vào tài liệu Word.");
        }
      });
    } else {
      if (callback) callback(false, "Không tìm thấy kết nối Office Word.");
    }
  }

  function insertOcrToExcel(payload, callback) {
    if (!payload || !payload.headers || !payload.rows) {
      if (callback) callback(false, "Không có dữ liệu bảng để chèn.");
      return;
    }
    showLoading(true, "Đang kiểm tra vị trí bảng tính Excel...");
    resolveThenable(OfficeTools.ExcelAdapter.previewOcr(payload), function (preview) {
      if (preview.hasFormula) {
        showLoading(false);
        var warn = "OCR đã dừng: vùng đích " + preview.address + " có công thức và không được phép ghi đè.";
        renderResult(warn);
        if (callback) callback(false, warn);
        return;
      }
      var shouldApply = false;
      var allowOverwrite = false;
      if (!preview.requiresOverwrite) {
        shouldApply = true;
        allowOverwrite = false;
      } else {
        var message = previewMessage("BẢN XEM TRƯỚC OCR", [
          "Vùng đích: " + preview.address,
          "Kích thước: " + preview.summary.rows + " dòng x " + preview.summary.columns + " cột",
          "Độ tin cậy: " + Math.round((preview.summary.confidence || 0) * 100) + "%",
          "CẢNH BÁO: vùng đích đang có dữ liệu. OK sẽ ghi đè các giá trị (không ghi đè công thức).",
          (preview.summary.warnings || []).join("\n")
        ]);
        if (typeof window.confirm === "function") {
          shouldApply = window.confirm(message);
        } else {
          shouldApply = true;
        }
        allowOverwrite = preview.requiresOverwrite;
      }

      if (!shouldApply) {
        showLoading(false);
        renderResult("Đã hủy ghi đè vào Excel. Bạn có thể chọn ô trống khác rồi bấm '📊 Điền vào Excel'.");
        if (callback) callback(false, "Đã hủy ghi đè.");
        return;
      }

      showLoading(true, "Đang ghi dữ liệu OCR vào Excel...");
      resolveThenable(OfficeTools.ExcelAdapter.applyOcr(preview, { confirmed: true, allowOverwrite: preview.requiresOverwrite }), function (result) {
        showLoading(false);
        if (callback) callback(true, result);
      }, function (error) {
        showLoading(false);
        if (callback) callback(false, error.message);
      });
    }, function (error) {
      showLoading(false);
      if (callback) callback(false, error.message);
    });
  }

  function runOcr() {
    var filesToProcess = (currentOcrFiles && currentOcrFiles.length) ? currentOcrFiles : (currentOcr && currentOcr.base64 ? [currentOcr] : []);
    if (!filesToProcess.length) return renderResult("Hãy chọn hoặc dán ít nhất 1 ảnh hoặc tệp PDF trước.");

    var isWord = String(currentHost).toLowerCase() === "word" || String(currentHost).toLowerCase() === "document";
    if (typeof Word !== "undefined" && Word.run) isWord = true;
    else if (typeof Excel !== "undefined" && Excel.run) isWord = false;

    var prompt = "Trích xuất toàn bộ thông tin hoặc bảng dữ liệu từ tài liệu/ảnh này thành bảng JSON duy nhất, không Markdown:\n" +
      "{\n" +
      "  \"kind\": \"document\",\n" +
      "  \"headers\": [\"Thông tin / Mục\", \"Chi tiết / Nội dung\"],\n" +
      "  \"rows\": [[\"...\", \"...\"]],\n" +
      "  \"confidence\": 0.95,\n" +
      "  \"warnings\": []\n" +
      "}.\n" +
      "Quy tắc quan trọng:\n" +
      "1. Nếu ảnh/tài liệu là chữ viết tay hoặc danh sách nhiều dòng, hãy đọc cẩn thận từng dòng, tách tên/mục sang cột 1 và mã số/chi tiết sang cột 2.\n" +
      "2. Nếu là hóa đơn hoặc bảng tính, giữ nguyên toàn bộ các cột và dòng dữ liệu thực tế.\n" +
      "3. Tất cả các phần tử trong rows phải có số lượng bằng đúng headers. Không bịa dữ liệu thiếu. Chỉ trả JSON thuần túy.";

    var totalFiles = filesToProcess.length;
    var extractedPayloads = [];
    var currentIdx = 0;

    function processNextFile() {
      if (currentIdx >= totalFiles) {
        finalizeBatch();
        return;
      }

      var fileItem = filesToProcess[currentIdx];
      var fileName = fileItem.name || ("Tệp " + (currentIdx + 1));
      showLoading(true, "Đang quét tệp " + (currentIdx + 1) + "/" + totalFiles + " (" + fileName + ")...");

      callAI(prompt, "Bạn là hệ thống OCR chứng từ và giấy tờ pháp lý chuẩn xác. Chỉ trả JSON.", { base64: fileItem.base64, mime: fileItem.mime }, function (text) {
        var rawParsed;
        try { rawParsed = parseJsonResult(text, "Kết quả OCR (" + fileName + ")"); }
        catch (error) {
          showLoading(false);
          return renderResult("Lỗi OCR ở tệp " + fileName + ": " + error.message);
        }

        var normalized;
        try {
          var dataTools = (typeof OfficeTools !== "undefined" && OfficeTools.DataTools) ? OfficeTools.DataTools : null;
          if (dataTools && typeof dataTools.normalizeOcrPayload === "function") {
            normalized = dataTools.normalizeOcrPayload(rawParsed);
          } else {
            normalized = rawParsed;
          }
        } catch (normErr) {
          showLoading(false);
          return renderResult("Lỗi xử lý bảng OCR (" + fileName + "): " + normErr.message);
        }

        normalized.sourceFile = fileName;
        extractedPayloads.push(normalized);
        currentIdx++;
        processNextFile();
      }, function (error) {
        showLoading(false);
        renderResult("Lỗi OCR ở tệp " + fileName + ": " + error.message);
      });
    }

    function finalizeBatch() {
      var dataTools = (typeof OfficeTools !== "undefined" && OfficeTools.DataTools) ? OfficeTools.DataTools : null;
      var finalPayload;
      if (dataTools && typeof dataTools.mergeOcrPayloads === "function") {
        finalPayload = dataTools.mergeOcrPayloads(extractedPayloads);
      } else if (extractedPayloads.length === 1) {
        finalPayload = extractedPayloads[0];
      } else {
        finalPayload = extractedPayloads[0] || { headers: [], rows: [] };
      }

      lastOcrPayload = finalPayload;

      var textContent = (finalPayload.headers && finalPayload.headers.length ? (finalPayload.headers.join(" | ") + "\n") : "") +
        (finalPayload.rows || []).map(function(r) { return r.join(" : "); }).join("\n");

      showLoading(false);
      renderResult(textContent);
      showOcrResultActions(finalPayload);

      var summaryHeader = totalFiles > 1 ? ("✅ ĐÃ QUÉT THÀNH CÔNG HÀNG LOẠT: " + totalFiles + " tệp (" + finalPayload.rows.length + " dòng dữ liệu)!\n\n") : "";

      if (isWord) {
        showLoading(true, "Đang tự động chèn bảng vào Word...");
        insertOcrToWord(finalPayload, function (success, err) {
          showLoading(false);
          if (success) {
            renderResult(summaryHeader + textContent + "\n\n✅ ĐÃ TỰ ĐỘNG CHÈN BẢNG VÀO WORD!\n(Bấm nút '📝 Chèn bảng vào Word' bên dưới nếu muốn chèn lại vào vị trí khác)");
          } else {
            renderResult(summaryHeader + textContent + "\n\n⚠️ ĐÃ ĐỌC XONG. Nhấp con trỏ vào tài liệu Word rồi bấm nút '📝 Chèn bảng vào Word' bên dưới để chèn. (" + (err || "Vui lòng bấm nút bên dưới") + ")");
          }
        });
      } else {
        showLoading(true, "Đang chuẩn bị điền bảng vào Excel...");
        insertOcrToExcel(finalPayload, function (success, resOrErr) {
          showLoading(false);
          if (success) {
            var addr = (resOrErr && resOrErr.address) ? (" (" + resOrErr.address + ")") : "";
            renderResult(summaryHeader + textContent + "\n\n✅ ĐÃ ĐIỀN THÀNH CÔNG VÀO EXCEL" + addr + "!\n(Bấm nút '📊 Điền vào Excel' bên dưới nếu muốn điền vào ô khác)");
          } else {
            renderResult(summaryHeader + textContent + "\n\n⚠️ ĐÃ ĐỌC XONG. Hãy chọn ô cần điền rồi bấm nút '📊 Điền vào Excel' bên dưới. (" + (resOrErr || "Chưa điền") + ")");
          }
        });
      }
    }

    processNextFile();
  }

  function runWordDraft(actionType, sourceText) {
      try { ensureWord(); } catch (error) { return renderResult("Lỗi: " + error.message); }
      if (!sourceText) return renderResult("Hãy nhập hoặc lấy nội dung làm dữ liệu cho văn bản Word.");
      var isContract = actionType === "draft-contract";
      var type = isContract ? "hop-dong" : "to-trinh";

      var prompt = isContract
        ? "Hãy đóng vai trò luật sư hợp đồng chuyên nghiệp. Dựa trên yêu cầu: \"" + sourceText + "\", hãy soạn thảo một bản HỢP ĐỒNG KINH TẾ / MUA BÁN hoàn chỉnh, chuẩn mực pháp lý theo Bộ luật Dân sự 2015 và Luật Thương mại 2005.\n\n" +
          "YÊU CẦU: Trả về duy nhất 1 JSON hợp lệ:\n" +
          "{\n" +
          '  "type": "hop-dong",\n' +
          '  "title": "HỢP ĐỒNG MUA BÁN VẬT TƯ",\n' +
          '  "documentNumber": "Số: 01/HĐMB-2026",\n' +
          '  "place": "Hà Nội",\n' +
          '  "date": "2026-09-03",\n' +
          '  "basis": [\n' +
          '    "Căn cứ Bộ luật Dân sự số 91/2015/QH13 ngày 24/11/2015;",\n' +
          '    "Căn cứ Luật Thương mại số 36/2005/QH11 ngày 14/06/2005;",\n' +
          '    "Căn cứ vào nhu cầu và năng lực thực tế của hai bên."\n' +
          '  ],\n' +
          '  "content": [\n' +
          '    "Hôm nay, ngày ... tháng ... năm ..., hai bên thống nhất ký kết Hợp đồng mua bán với các điều khoản sau:",\n' +
          '    "BÊN A (BÊN MUA): Công ty Cổ phần Xây dựng & Thương mại Á Châu - Địa chỉ: Hà Nội - Đại diện: Ông Nguyễn Văn A - Chức vụ: Giám đốc",\n' +
          '    "BÊN B (BÊN BÁN): Công ty TNHH Thiết bị & Vật tư Công nghiệp - Địa chỉ: Hà Nội - Đại diện: Ông Trần Văn B - Chức vụ: Giám đốc",\n' +
          '    "Điều 1. Đối tượng hợp đồng: Bên B đồng ý cung cấp và Bên A đồng ý mua các mặt hàng vật tư theo quy chuẩn chất lượng thỏa thuận.",\n' +
          '    "Điều 2. Giá trị hợp đồng và phương thức thanh toán: Tổng giá trị thanh toán bao gồm thuế GTGT. Thanh toán chuyển khoản qua ngân hàng.",\n' +
          '    "Điều 3. Thời gian và địa điểm giao nhận: Giao hàng tận nơi tại công trình của Bên A theo đúng tiến độ.",\n' +
          '    "Điều 4. Quyền và nghĩa vụ của Bên A: Tiếp nhận hàng, kiểm tra chất lượng và thanh toán đúng hạn.",\n' +
          '    "Điều 5. Quyền và nghĩa vụ của Bên B: Giao hàng đúng chủng loại, quy cách, bảo hành theo tiêu chuẩn nhà sản xuất.",\n' +
          '    "Điều 6. Phạt vi phạm và giải quyết tranh chấp: Mọi tranh chấp thương lượng không thành sẽ được đưa ra Tòa án có thẩm quyền giải quyết.",\n' +
          '    "Điều 7. Hiệu lực hợp đồng: Hợp đồng có hiệu lực kể từ ngày ký, lập thành 02 bản có giá trị như nhau, mỗi bên giữ 01 bản."\n' +
          '  ],\n' +
          '  "signerAName": "ĐẠI DIỆN BÊN A",\n' +
          '  "signerBName": "ĐẠI DIỆN BÊN B"\n' +
          "}\n\n" +
          "LƯU Ý CỰC KỲ QUAN TRỌNG: Không để toàn bộ là dấu chấm [....]. Hãy soạn sẵn các điều khoản mẫu thực tế hoàn chỉnh. Tuyệt đối KHÔNG có nơi nhận, lưu VT (đây là hợp đồng 2 bên ký, không phải công văn nhà nước)."
        : "Soạn dự thảo tờ trình hoặc biên bản theo thể thức Nghị định 30/2020/NĐ-CP dựa trên dữ liệu: " + sourceText + ". Trả về duy nhất JSON: {type, superiorAgency, issuingAgency, documentNumber, place, date, title, subject, basis:[...], content:[...], signerTitle, signerName, drafterTitle, drafterName}.";

      showLoading(true, isContract ? "AI đang soạn thảo Hợp đồng kinh tế hoàn chỉnh..." : "Đang tạo dự thảo thể thức hành chính...");
      callAI(prompt, "Bạn là chuyên gia pháp chế soạn thảo hợp đồng và văn bản thể thức chuẩn xác tại Việt Nam.", null, function (text) {
        var draft;
        try { draft = parseJsonResult(text, isContract ? "Hợp đồng" : "Dự thảo Word"); }
        catch (error) { showLoading(false); return renderResult("Lỗi soạn thảo: " + error.message); }

        // TỰ ĐỘNG CHÈN NGAY VÀO WORD
        showLoading(true, "Đang tự động chèn vào trang Word...");
        resolveThenableWithTimeout(OfficeTools.WordAdapter.createAdministrativeDocument(draft, { confirmed: true }), 15000, function () {
          showLoading(false);
          renderResult("✓ ĐÃ TỰ ĐỘNG CHÈN " + (isContract ? "HỢP ĐỒNG" : "VĂN BẢN") + " VÀO WORD!\n\nTiêu đề: " + draft.title + "\nLoại: " + (draft.type || type) + "\n\n(Nội dung đã được tạo hoàn chỉnh trên tài liệu Word)");
          showPendingWordDraft(null);
        }, function (error) {
          showLoading(false);
          renderResult("Lỗi định dạng Word: " + error.message);
          showPendingWordDraft(draft);
        });
      }, function (error) { showLoading(false); renderResult("Lỗi soạn thảo: " + error.message); });
    }

  function renderWebResult(data) {
    var sources = (data.sources || []).map(function (source, index) { return (index + 1) + ". " + source.title + "\n" + source.url; });
    renderResult((data.text || "") + "\n\nNguồn tra cứu:\n" + (sources.length ? sources.join("\n") : "Model không trả về nguồn web.") + "\n\nThời điểm tra cứu: " + (data.lookedUpAt || "không xác định"));
  }

  function runWebLookup(actionType, sourceText) {
    if (!sourceText) return renderResult("Hãy nhập nội dung cần tra cứu hoặc so chiếu.");
    var query = actionType === "fact-check"
      ? "So chiếu các nhận định sau với nguồn web hiện tại. Nêu rõ phần đúng, chưa đủ căn cứ hoặc cần kiểm tra; trích dẫn nguồn trong câu trả lời.\n\n" + sourceText
      : "Tra cứu thông tin cập nhật từ nguồn web đáng tin cậy, ghi rõ phạm vi/điều kiện áp dụng và không suy đoán.\n\n" + sourceText;
    showLoading(true, "Đang tra cứu web có nguồn và thời điểm...");
    callWebLookup(query, function (data) { showLoading(false); renderWebResult(data); }, function (error) { showLoading(false); renderResult("Lỗi tra cứu web: " + error.message); });
  }

  var PROMPTS = {
    "excel-formula": "Hãy đề xuất công thức Excel phù hợp, nêu rõ giả định và ví dụ ngắn:\n\n",
    "find-anomaly": "Hãy rà soát dữ liệu, nêu từng bất thường và lý do; không thay đổi dữ liệu:\n\n",
    "translate-vi": "Hãy dịch sang tiếng Việt tự nhiên, giữ nguyên số liệu và thuật ngữ:\n\n",
    "translate-en": "Translate into professional English while preserving all figures and names:\n\n",
    "grammar": "Hãy sửa chính tả, ngữ pháp và văn phong; không tự thêm dữ kiện:\n\n",
    "summarize": "Hãy tóm tắt các ý chính bằng gạch đầu dòng ngắn:\n\n",
    "generate-slide-outline": "Hãy phân tích nội dung sau và xây dựng dàn ý slide trình chiếu PowerPoint chi tiết. Mỗi slide gồm: Tiêu đề slide, 3-5 ý chính dạng bullet point ngắn gọn, và gợi ý hình ảnh minh họa phù hợp:\n\n",
    "summarize-bullets": "Hãy chuyển đổi nội dung sau thành các gạch đầu dòng súc tích, mỗi gạch đầu dòng tối đa 15 từ, phù hợp để đưa trực tiếp lên slide trình chiếu PowerPoint:\n\n",
    "suggest-activities": "Dựa trên nội dung sau, hãy thiết kế 2-3 hoạt động tương tác cho người nghe/học sinh (câu hỏi đố vui mở đầu, thảo luận nhóm 2 phút, và câu hỏi củng cố cuối bài) để đưa vào slide thuyết trình:\n\n"
  };

  function runGeneric(actionType, sourceText) {
    if (!sourceText) return renderResult("Hãy bôi đen dữ liệu hoặc nhập nội dung nguồn trước.");
    showLoading(true, "AI đang xử lý...");
    callAI((PROMPTS[actionType] || "Xử lý nội dung sau:\n\n") + sourceText, "Bạn là trợ lý Office tiếng Việt, trả lời rõ ràng và không tự bịa dữ kiện.", null, function (text) {
      showLoading(false); renderResult(text);
    }, function (error) { showLoading(false); renderResult("Lỗi AI: " + error.message); });
  }

  function sourceForAction(callback) {
    var input = getElement("input-selection");
    var text = input ? safeTrim(input.value) : "";
    if (text) return callback(text);
    getDocumentSelection(function (selection) {
      if (selection && input) input.value = selection;
      callback(selection);
    });
  }

  function runAction(actionType) {
    if (actionType === "sync-standard-format") {
      showLoading(true, "Đang đồng bộ định dạng chuẩn...");
      var p = (currentHost === "Excel")
        ? (OfficeTools.ExcelEditAdapter && OfficeTools.ExcelEditAdapter.applyStandardFormatExcel ? OfficeTools.ExcelEditAdapter.applyStandardFormatExcel() : Promise.reject(new Error("ExcelEditAdapter chưa sẵn sàng")))
        : (OfficeTools.WordEditAdapter && OfficeTools.WordEditAdapter.applyStandardFormatWord ? OfficeTools.WordEditAdapter.applyStandardFormatWord() : Promise.reject(new Error("WordEditAdapter chưa sẵn sàng")));
      p.then(function (res) {
        showLoading(false);
        renderResult("✅ Đã đồng bộ định dạng thành công (" + (res && res.host ? res.host : currentHost) + ")!\n\n" +
          (currentHost === "Excel"
            ? "• Đã chuẩn hóa font chữ và cỡ chữ cho toàn bộ bảng tính.\n• Dòng tiêu đề bảng đã được in đậm và đổ nền xám nhạt.\n• Đã làm sạch khoảng trắng thừa trong các ô dữ liệu.\n• Đã kẻ viền mỏng và tự động co giãn độ rộng cột & chiều cao dòng vừa vặn."
            : "• Đã chuẩn hóa font chữ (Times New Roman).\n• Đã chuẩn hóa cỡ chữ và kiểu dáng Heading / Thường (Title 16pt bold, H1 14pt bold, H2 13pt bold, H3 13pt bold/italic, Thường 13pt).\n• Đã căn đều hai bên (Justified), giãn dòng 1.25 và cách đoạn 6pt.\n• Đã xóa khoảng trắng thừa kép.\n• Đã căn giữa bảng biểu và tự động căn đều các cột vừa trang."));
        showToast("Đã đồng bộ định dạng chuẩn!", "success");
      }).catch(function (err) {
        showLoading(false);
        renderResult("Lỗi đồng bộ định dạng: " + (err && err.message ? err.message : String(err)));
        showToast("Lỗi: " + (err && err.message ? err.message : String(err)), "error");
      });
      return;
    }
    if (actionType === "analyze-workbook") return runWorkbookAnalysis();
    if (actionType === "clean-data") return runExcelClean();
    if (actionType === "insights-chart") return runExcelAnalysis();
    sourceForAction(function (text) {
      if (actionType === "draft-contract" || actionType === "draft-report") return runWordDraft(actionType, text);
      if (actionType === "web-lookup" || actionType === "fact-check") return runWebLookup(actionType, text);
      runGeneric(actionType, text);
    });
  }

  function initOcrEvents() {
    var dropzone = getElement("ocr-dropzone");
    var fileInput = getElement("ocr-file-input");
    var previewImage = getElement("ocr-preview-img");
    var previewContainer = getElement("ocr-preview-container");
    var fileSummary = getElement("ocr-file-summary");
    var fileListEl = getElement("ocr-file-list");
    var run = getElement("btn-run-ocr");

    var activeName = getElement("ocr-active-name");
    var activeCounter = getElement("ocr-active-counter");
    var imgWrapper = getElement("ocr-img-wrapper");
    var pdfCard = getElement("ocr-pdf-card");
    var pdfName = getElement("ocr-pdf-name");
    var btnViewPdf = getElement("btn-view-pdf");
    var btnOpenPdfTab = getElement("btn-open-pdf-tab");
    var btnPrev = getElement("btn-ocr-prev-file");
    var btnNext = getElement("btn-ocr-next-file");

    var modal = getElement("modal-ocr-preview");
    var modalTitle = getElement("modal-ocr-title");
    var modalIcon = getElement("modal-ocr-icon");
    var modalCounter = getElement("modal-ocr-counter");
    var modalImg = getElement("modal-ocr-img");
    var modalIframe = getElement("modal-ocr-iframe");
    var btnCloseModal = getElement("btn-close-ocr-preview");
    var btnCloseModal2 = getElement("btn-close-ocr-preview-2");
    var btnModalPrev = getElement("btn-modal-ocr-prev");
    var btnModalNext = getElement("btn-modal-ocr-next");
    var btnModalDelete = getElement("btn-modal-ocr-delete");
    var btnModalOpenTab = getElement("btn-modal-ocr-open-tab");

    // Chat uses the same preview even when the OCR upload controls are absent.
    function closeOcrPreviewModal() {
      if (modal) modal.style.display = "none";
      if (modalImg) { modalImg.removeAttribute("src"); modalImg.style.display = "none"; }
      if (modalIframe) { modalIframe.removeAttribute("src"); modalIframe.style.display = "none"; }
    }

    if (btnCloseModal) btnCloseModal.onclick = closeOcrPreviewModal;
    if (btnCloseModal2) btnCloseModal2.onclick = closeOcrPreviewModal;
    if (modal) {
      modal.onclick = function (event) {
        if (event.target === modal) closeOcrPreviewModal();
      };
      document.addEventListener("keydown", function (event) {
        if (event.key === "Escape" && modal.style.display === "flex") closeOcrPreviewModal();
      });
    }

    if (!dropzone || !fileInput) return;

    dropzone.onclick = function () { fileInput.click(); };
    fileInput.onchange = function (event) {
      if (event.target.files && event.target.files.length) {
        handleFiles(Array.prototype.slice.call(event.target.files));
      }
    };

    dropzone.addEventListener("dragover", function (event) {
      event.preventDefault();
      dropzone.style.borderColor = "var(--primary)";
    });
    dropzone.addEventListener("dragleave", function (event) {
      event.preventDefault();
      dropzone.style.borderColor = "";
    });
    dropzone.addEventListener("drop", function (event) {
      event.preventDefault();
      dropzone.style.borderColor = "";
      if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
        handleFiles(Array.prototype.slice.call(event.dataTransfer.files));
      }
    });

    document.addEventListener("paste", function (event) {
      var items = event.clipboardData && event.clipboardData.items;
      if (!items) return;
      var files = [];
      for (var index = 0; index < items.length; index += 1) {
        if (items[index].kind === "file") {
          var f = items[index].getAsFile();
          if (f) files.push(f);
        }
      }
      if (files.length) handleFiles(files);
    });

    var remove = getElement("btn-remove-img");
    if (remove) remove.onclick = function () {
      currentOcr = { base64: "", mime: "" };
      currentOcrFiles = [];
      selectedOcrIndex = 0;
      if (previewImage) { previewImage.src = ""; previewImage.style.display = "none"; }
      if (fileListEl) fileListEl.innerHTML = "";
      if (fileSummary) fileSummary.textContent = "";
      if (previewContainer) previewContainer.style.display = "none";
      dropzone.style.display = "flex";
      fileInput.value = "";
      closeOcrPreviewModal();
      updateOcrButtonLabel();
    };

    if (run) run.onclick = runOcr;

    var ocrToExcel = getElement("btn-ocr-to-excel");
    if (ocrToExcel) ocrToExcel.onclick = function () {
      if (!lastOcrPayload) return renderResult("Chưa có dữ liệu OCR. Hãy chọn ảnh/PDF và bấm quét trước.");
      insertOcrToExcel(lastOcrPayload, function (ok, res) {
        if (ok) {
          var addr = (res && res.address) ? (" (" + res.address + ")") : "";
          renderResult("✅ ĐÃ ĐIỀN THÀNH CÔNG VÀO EXCEL" + addr + "!");
        }
      });
    };

    var ocrToWord = getElement("btn-ocr-to-word");
    if (ocrToWord) ocrToWord.onclick = function () {
      if (!lastOcrPayload) return renderResult("Chưa có dữ liệu OCR. Hãy chọn ảnh/PDF và bấm quét trước.");
      insertOcrToWord(lastOcrPayload, function (ok, err) {
        if (ok) {
          renderResult("✅ ĐÃ CHÈN BẢNG THÀNH CÔNG VÀO TÀI LIỆU WORD!");
        } else {
          renderResult("Không thể chèn bảng vào Word: " + (err || "Hãy đặt con trỏ vào trang văn bản"));
        }
      });
    };

    function formatFileSize(bytes) {
      if (!bytes || bytes <= 0) return "0 B";
      if (bytes < 1024) return bytes + " B";
      if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
      return (bytes / (1024 * 1024)).toFixed(1) + " MB";
    }

    function isSupportedFile(file) {
      if (!file) return false;
      var type = String(file.type || "").toLowerCase();
      var name = String(file.name || "").toLowerCase();
      if (["image/jpeg", "image/png", "image/webp", "application/pdf"].indexOf(type) >= 0) return true;
      if (/\.(jpe?g|png|webp|pdf)$/i.test(name)) return true;
      return false;
    }

    function handleFiles(files) {
      var validFiles = files.filter(isSupportedFile);
      if (!validFiles.length) {
        return renderResult("Chỉ hỗ trợ tệp ảnh (JPEG, PNG, WebP) hoặc tài liệu PDF.");
      }
      var oversize = validFiles.filter(function (f) { return f.size > 15 * 1024 * 1024; });
      if (oversize.length) {
        return renderResult("Mỗi tệp phải nhỏ hơn hoặc bằng 15 MB. Tệp quá lớn: " + oversize.map(function(f){return f.name;}).join(", "));
      }

      currentOcrFiles = [];
      selectedOcrIndex = 0;
      var loadedCount = 0;
      var total = validFiles.length;

      validFiles.forEach(function (file, idx) {
        var reader = new FileReader();
        reader.onload = function (event) {
          var mime = file.type;
          if (!mime) {
            mime = /\.pdf$/i.test(file.name) ? "application/pdf" : "image/jpeg";
          }
          currentOcrFiles[idx] = {
            name: file.name,
            base64: event.target.result,
            mime: mime,
            size: file.size
          };
          loadedCount++;
          if (loadedCount === total) {
            currentOcr = currentOcrFiles[0];
            selectedOcrIndex = 0;
            updateFileListUI();
          }
        };
        reader.readAsDataURL(file);
      });
    }

    function selectOcrFile(idx) {
      if (idx < 0 || idx >= currentOcrFiles.length) return;
      selectedOcrIndex = idx;
      currentOcr = currentOcrFiles[selectedOcrIndex];
      if (fileListEl) {
        var chips = fileListEl.querySelectorAll(".ocr-file-chip");
        for (var i = 0; i < chips.length; i++) {
          if (i === selectedOcrIndex) chips[i].classList.add("active");
          else chips[i].classList.remove("active");
        }
      }
      renderActivePreview();
    }

    function renderActivePreview() {
      if (!currentOcrFiles.length) {
        if (previewContainer) previewContainer.style.display = "none";
        if (dropzone) dropzone.style.display = "flex";
        return;
      }
      if (selectedOcrIndex >= currentOcrFiles.length) {
        selectedOcrIndex = currentOcrFiles.length - 1;
      }
      var f = currentOcrFiles[selectedOcrIndex];
      if (!f) return;

      if (activeName) {
        activeName.textContent = f.name;
        activeName.title = f.name;
      }
      if (activeCounter) {
        activeCounter.textContent = (selectedOcrIndex + 1) + "/" + currentOcrFiles.length;
      }

      if (f.mime === "application/pdf") {
        if (imgWrapper) imgWrapper.style.display = "none";
        if (previewImage) { previewImage.src = ""; previewImage.style.display = "none"; }
        if (pdfCard) pdfCard.style.display = "block";
        if (pdfName) pdfName.textContent = f.name + " (" + formatFileSize(f.size) + ")";
      } else {
        if (pdfCard) pdfCard.style.display = "none";
        if (imgWrapper) imgWrapper.style.display = "flex";
        if (previewImage) {
          previewImage.src = f.base64;
          previewImage.style.display = "block";
        }
      }
    }

    function removeFileAt(idx, event) {
      if (event && event.stopPropagation) event.stopPropagation();
      if (idx < 0 || idx >= currentOcrFiles.length) return;
      currentOcrFiles.splice(idx, 1);
      if (currentOcrFiles.length === 0) {
        currentOcr = { base64: "", mime: "" };
        selectedOcrIndex = 0;
        if (previewImage) { previewImage.src = ""; previewImage.style.display = "none"; }
        if (fileListEl) fileListEl.innerHTML = "";
        if (fileSummary) fileSummary.textContent = "";
        if (previewContainer) previewContainer.style.display = "none";
        if (dropzone) dropzone.style.display = "flex";
        if (fileInput) fileInput.value = "";
        closeOcrPreviewModal();
      } else {
        if (selectedOcrIndex >= currentOcrFiles.length) {
          selectedOcrIndex = currentOcrFiles.length - 1;
        }
        currentOcr = currentOcrFiles[selectedOcrIndex];
        updateFileListUI();
        if (modal && modal.style.display === "flex") {
          updateModalContent();
        }
      }
      updateOcrButtonLabel();
    }

    function openPdfInNewTab(f) {
      if (!f || !f.base64) return;
      try {
        var base64Data = f.base64.indexOf(",") !== -1 ? f.base64.split(",")[1] : f.base64;
        var byteCharacters = atob(base64Data);
        var byteNumbers = new Array(byteCharacters.length);
        for (var i = 0; i < byteCharacters.length; i++) {
          byteNumbers[i] = byteCharacters.charCodeAt(i);
        }
        var byteArray = new Uint8Array(byteNumbers);
        var blob = new Blob([byteArray], { type: "application/pdf" });
        var blobUrl = URL.createObjectURL(blob);
        window.open(blobUrl, "_blank");
      } catch (_) {
        window.open(f.base64, "_blank");
      }
    }

    function openOcrPreviewModal(idx) {
      if (idx !== undefined && idx >= 0 && idx < currentOcrFiles.length) {
        selectOcrFile(idx);
      }
      if (!currentOcrFiles.length) return;
      updateModalContent();
      if (modal) modal.style.display = "flex";
    }

    function updateModalContent() {
      if (!currentOcrFiles.length || selectedOcrIndex >= currentOcrFiles.length) {
        closeOcrPreviewModal();
        return;
      }
      var f = currentOcrFiles[selectedOcrIndex];
      if (!f) return;
      if (modalIcon) modalIcon.textContent = f.mime === "application/pdf" ? "📄" : "🖼️";
      if (modalTitle) {
        modalTitle.textContent = f.name + " (" + formatFileSize(f.size) + ")";
        modalTitle.title = f.name;
      }
      if (modalCounter) {
        modalCounter.textContent = "(Tệp " + (selectedOcrIndex + 1) + "/" + currentOcrFiles.length + ")";
      }

      if (f.mime === "application/pdf") {
        if (modalImg) { modalImg.src = ""; modalImg.style.display = "none"; }
        if (modalIframe) {
          setOfficePdfPreview(modalIframe, f.base64);
          modalIframe.style.display = "block";
        }
        if (btnModalOpenTab) btnModalOpenTab.style.display = "inline-block";
      } else {
        if (modalIframe) { setOfficePdfPreview(modalIframe, ""); modalIframe.style.display = "none"; }
        if (modalImg) {
          modalImg.src = f.base64;
          modalImg.style.display = "block";
        }
        if (btnModalOpenTab) btnModalOpenTab.style.display = "none";
      }
    }

    if (imgWrapper) imgWrapper.onclick = function () { openOcrPreviewModal(selectedOcrIndex); };
    if (btnViewPdf) btnViewPdf.onclick = function () { openOcrPreviewModal(selectedOcrIndex); };
    if (btnOpenPdfTab) btnOpenPdfTab.onclick = function () { openPdfInNewTab(currentOcrFiles[selectedOcrIndex]); };
    if (btnModalOpenTab) btnModalOpenTab.onclick = function () { openPdfInNewTab(currentOcrFiles[selectedOcrIndex]); };
    if (btnPrev) btnPrev.onclick = function () {
      if (!currentOcrFiles.length) return;
      var prevIdx = (selectedOcrIndex - 1 + currentOcrFiles.length) % currentOcrFiles.length;
      selectOcrFile(prevIdx);
    };
    if (btnNext) btnNext.onclick = function () {
      if (!currentOcrFiles.length) return;
      var nextIdx = (selectedOcrIndex + 1) % currentOcrFiles.length;
      selectOcrFile(nextIdx);
    };
    if (btnModalPrev) btnModalPrev.onclick = function () {
      if (!currentOcrFiles.length) return;
      var prevIdx = (selectedOcrIndex - 1 + currentOcrFiles.length) % currentOcrFiles.length;
      selectOcrFile(prevIdx);
      updateModalContent();
    };
    if (btnModalNext) btnModalNext.onclick = function () {
      if (!currentOcrFiles.length) return;
      var nextIdx = (selectedOcrIndex + 1) % currentOcrFiles.length;
      selectOcrFile(nextIdx);
      updateModalContent();
    };
    if (btnModalDelete) btnModalDelete.onclick = function () {
      removeFileAt(selectedOcrIndex);
    };
    function updateFileListUI() {
      if (!currentOcrFiles.length) return;
      var imgCount = currentOcrFiles.filter(function (f) { return f.mime !== "application/pdf"; }).length;
      var pdfCount = currentOcrFiles.length - imgCount;

      if (fileSummary) {
        var summaryText = "📁 Đã chọn " + currentOcrFiles.length + " tệp";
        var parts = [];
        if (imgCount > 0) parts.push(imgCount + " ảnh");
        if (pdfCount > 0) parts.push(pdfCount + " PDF");
        if (parts.length) summaryText += " (" + parts.join(", ") + ")";
        fileSummary.textContent = summaryText;
      }

      if (fileListEl) {
        fileListEl.innerHTML = "";
        currentOcrFiles.forEach(function (f, idx) {
          var chip = document.createElement("div");
          chip.className = "ocr-file-chip" + (idx === selectedOcrIndex ? " active" : "");
          chip.title = "Nhấp để xem trước: " + f.name;
          var icon = f.mime === "application/pdf" ? "📄" : "🖼️";
          chip.innerHTML = icon + ' <span class="chip-name" title="' + safeEscapeHtml(f.name) + '">' + safeEscapeHtml(f.name) + '</span> <span class="chip-size">(' + formatFileSize(f.size) + ')</span> <span class="chip-remove" title="Xóa tệp này">&times;</span>';
          chip.onclick = function (e) {
            if (e.target && e.target.classList.contains("chip-remove")) {
              removeFileAt(idx, e);
              return;
            }
            selectOcrFile(idx);
          };
          chip.ondblclick = function (e) {
            if (e.target && e.target.classList.contains("chip-remove")) return;
            openOcrPreviewModal(idx);
          };
          fileListEl.appendChild(chip);
        });
      }

      renderActivePreview();
      if (previewContainer) previewContainer.style.display = "flex";
      dropzone.style.display = "none";
      updateOcrButtonLabel();
    }
  }

  function initUIEvents() {
    var theme = getElement("btn-theme");
    if (theme) theme.onclick = function () { applyTheme(preferences.theme === "light" ? "dark" : "light"); };
    Array.prototype.forEach.call(document.querySelectorAll(".nav-tabs .tab-btn"), function (button) {
      button.onclick = function () {
        Array.prototype.forEach.call(document.querySelectorAll(".nav-tabs .tab-btn"), function (item) { item.classList.remove("active"); });
        Array.prototype.forEach.call(document.querySelectorAll(".tab-content"), function (item) { item.classList.remove("active"); });
        button.classList.add("active");
        var targetId = button.getAttribute("data-tab");
        var target = getElement(targetId); if (target) target.classList.add("active");
        if (targetId === "tab-settings" && preferences.provider === "9router") {
          var datalist = getElement("router-models-datalist");
          if (datalist && datalist.options.length === 0) {
            fetchRouterModels(true);
          }
        }
      };
    });
    var provider = getElement("setting-provider");
    if (provider) provider.onchange = function () {
      modelFetchId++;
      getElement("btn-fetch-models").disabled = false;
      getElement("setting-api-key").value = provider.value === preferences.provider ? sessionApiKey : "";
      toggleProviderFields(provider.value);
      if (provider.value === "9router") {
        fetchRouterModels(true);
      }
    };
    var btnFetch = getElement("btn-fetch-models");
    if (btnFetch) btnFetch.onclick = function () { fetchRouterModels(false); };
    var temperature = getElement("setting-temperature");
    if (temperature) temperature.oninput = function () { updateTemperatureLabel(temperature.value); };
    var toggleKey = getElement("btn-toggle-key-visibility");
    if (toggleKey) toggleKey.onclick = function () { var key = getElement("setting-api-key"); if (key) key.type = key.type === "password" ? "text" : "password"; };
    var save = getElement("btn-save-settings"); if (save) save.onclick = saveSettings;
    var test = getElement("btn-test-connection");
    if (test) test.onclick = function () {
      if (saveSettings() === false) return;
      showLoading(true, "Đang kiểm tra kết nối AI...");
      callAI("Chỉ trả lời: OK", "Phản hồi đúng một từ.", null, function (text) {
        showLoading(false);
        showStatusMessage("Kết nối thành công: " + safeTrim(text), "success");
        if (preferences.provider === "9router") fetchRouterModels(true);
      }, function (error) {
        showLoading(false);
        showStatusMessage("Kết nối thất bại: " + error.message, "error");
      });
    };
    var selectFull = getElement("btn-get-full-doc");
    if (selectFull) selectFull.onclick = function () {
      showLoading(true, "Đang đọc toàn bộ file...");
      getFullDocumentText(function (text) {
        showLoading(false);
        var input = getElement("input-selection");
        if (input && text) input.value = text;
        else renderResult("Không lấy được nội dung tài liệu hoặc file đang trống.");
      });
    };
    var select = getElement("btn-get-selection"); if (select) select.onclick = function () { getDocumentSelection(function (text) { var input = getElement("input-selection"); if (input && text) input.value = text; else renderResult("Chưa có vùng chọn hoặc văn bản được bôi đen."); }); };
    Array.prototype.forEach.call(document.querySelectorAll(".action-card"), function (card) { card.onclick = function () { runAction(card.getAttribute("data-action")); }; });
    var copyButton = getElement("btn-copy-result"); if (copyButton) copyButton.onclick = function () { var text = (getElement("output-result") || {}).innerText || ""; if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(text); };
    var replace = getElement("btn-replace-selection"); if (replace) replace.onclick = function () { replaceSelection((getElement("output-result") || {}).innerText || "", function (success) { if (!success) renderResult("Không thể thay thế vùng chọn."); }); };
    var insert = getElement("btn-insert-below"); if (insert) insert.onclick = function () { replaceSelection("\n" + ((getElement("output-result") || {}).innerText || ""), function (success) { if (!success) renderResult("Không thể chèn vào vùng chọn."); }); };
    var createWord = getElement("btn-create-word-draft");
    if (createWord) createWord.onclick = function () {
      if (wordCreationLocked) return renderResult("Word đang xử lý hoặc trạng thái tác vụ chưa rõ. Không bấm tạo lại để tránh chèn trùng.");
      if (!pendingWordDraft) return renderResult("Bản xem trước Word đã hết hạn. Hãy tạo lại dự thảo.");
      var draft = pendingWordDraft;
      wordCreationLocked = true;
      createWord.disabled = true;
      showLoading(true, "Đang định dạng dự thảo trong Word...");
      var wordTask;
      try {
        wordTask = OfficeTools.WordAdapter.createAdministrativeDocument(draft, { confirmed: true });
      } catch (error) {
        wordCreationLocked = false;
        createWord.disabled = false;
        showLoading(false);
        renderResult("Lỗi định dạng Word: " + error.message);
        showPendingWordDraft(draft);
        return;
      }
      resolveThenableWithTimeout(wordTask, 15000, function () {
        wordCreationLocked = false;
        createWord.disabled = false;
        showLoading(false); renderResult("Đã chèn dự thảo Word. Kiểm tra thẩm quyền, số hiệu, nội dung và chữ ký trước khi ban hành.");
      }, function (error, uncertain) {
        showLoading(false);
        if (uncertain) {
          pendingWordDraft = null;
          createWord.textContent = "⚠ Word chưa phản hồi - không tạo lại";
          createWord.disabled = true;
          createWord.style.display = "block";
          var genericActions = getElement("generic-result-actions");
          if (genericActions) genericActions.style.display = "none";
          renderResult("Lỗi định dạng Word: " + error.message);
          createWord.style.display = "block";
          if (genericActions) genericActions.style.display = "none";
          return;
        }
        wordCreationLocked = false;
        createWord.disabled = false;
        showPendingWordDraft(draft);
        renderResult("Lỗi định dạng Word: " + error.message);
        showPendingWordDraft(draft);
      });
    };
    var chat = getElement("btn-send-chat"); if (chat) chat.onclick = sendChat;
    var chatInput = getElement("input-chat"); if (chatInput) chatInput.onkeydown = function (event) { if (event.key === "Enter" && !event.shiftKey) { event.preventDefault(); sendChat(); } };

    var btnAttach = getElement("btn-chat-attach");
    var btnAttachIcon = getElement("btn-chat-attach-icon");
    var chatFileInput = getElement("chat-file-input");

    if (btnAttach && chatFileInput) {
      btnAttach.onclick = function () { chatFileInput.click(); };
    }
    if (btnAttachIcon && chatFileInput) {
      btnAttachIcon.onclick = function () { chatFileInput.click(); };
    }
    if (chatFileInput) {
      chatFileInput.onchange = function (event) {
        if (event.target && event.target.files && event.target.files.length) {
          handleChatFiles(event.target.files);
          chatFileInput.value = "";
        }
      };
    }

    if (chatInput) {
      chatInput.addEventListener("paste", function (event) {
        var items = event.clipboardData && event.clipboardData.items;
        if (!items) return;
        var files = [];
        for (var idx = 0; idx < items.length; idx++) {
          if (items[idx].kind === "file") {
            var f = items[idx].getAsFile();
            if (f) files.push(f);
          }
        }
        if (files.length) {
          handleChatFiles(files);
          showToast("Đã dán " + files.length + " tệp/ảnh vào ô chat!", "info");
        }
      });
    }

    var chatContainer = document.querySelector(".chat-container");
    if (chatContainer) {
      chatContainer.addEventListener("dragover", function (event) {
        event.preventDefault();
        chatContainer.classList.add("chat-dragover");
      });
      chatContainer.addEventListener("dragleave", function (event) {
        event.preventDefault();
        chatContainer.classList.remove("chat-dragover");
      });
      chatContainer.addEventListener("drop", function (event) {
        event.preventDefault();
        chatContainer.classList.remove("chat-dragover");
        if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
          handleChatFiles(event.dataTransfer.files);
          showToast("Đã đính kèm " + event.dataTransfer.files.length + " tệp vào chat!", "info");
        }
      });
    }
  }

  var chatAttachments = [];

  function formatFileSize(bytes) {
    if (!bytes || bytes <= 0) return "0 B";
    if (bytes < 1024) return bytes + " B";
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + " KB";
    return (bytes / (1024 * 1024)).toFixed(1) + " MB";
  }

  function isTextFile(file) {
    var name = String(file.name || "").toLowerCase();
    var type = String(file.type || "").toLowerCase();
    if (type.indexOf("text/") === 0 || type === "application/json" || type === "application/xml" || type === "application/javascript") return true;
    return /\.(txt|csv|tsv|json|md|xml|log|py|js|ts|html|css|sql|yaml|yml|ini|env)$/i.test(name);
  }

  function isImageFile(file) {
    var name = String(file.name || "").toLowerCase();
    var type = String(file.type || "").toLowerCase();
    if (type.indexOf("image/") === 0) return true;
    return /\.(jpe?g|png|webp|gif|bmp|ico)$/i.test(name);
  }

  function isPdfFile(file) {
    var name = String(file.name || "").toLowerCase();
    var type = String(file.type || "").toLowerCase();
    return type === "application/pdf" || /\.pdf$/i.test(name);
  }

  function handleChatFiles(files) {
    if (!files || !files.length) return;
    var fileList = Array.prototype.slice.call(files);
    var oversize = fileList.filter(function (f) { return f.size > 20 * 1024 * 1024; });
    if (oversize.length) {
      showToast("Tệp vượt quá 20 MB: " + oversize.map(function (f) { return f.name; }).join(", "), "warning");
      fileList = fileList.filter(function (f) { return f.size <= 20 * 1024 * 1024; });
    }
    if (!fileList.length) return;

    var processed = 0;
    var total = fileList.length;
    var orderedFiles = [];

    fileList.forEach(function (file, index) {
      function finish(attachment) {
        if (attachment) orderedFiles[index] = attachment;
        else showToast("Không đọc được tệp " + file.name + ".", "warning");
        processed++;
        if (processed === total) {
          orderedFiles.forEach(function (item) { chatAttachments.push(item); });
          renderChatAttachmentTray();
        }
      }
      if (isImageFile(file)) {
        var reader = new FileReader();
        reader.onerror = function () { finish(null); };
        reader.onload = function (e) {
          var mime = file.type || "image/jpeg";
          finish({
            name: file.name,
            mime: mime,
            base64: e.target.result,
            type: "image",
            size: file.size
          });
        };
        reader.readAsDataURL(file);
      } else if (isPdfFile(file)) {
        var pReader = new FileReader();
        pReader.onerror = function () { finish(null); };
        pReader.onload = function (e) {
          finish({
            name: file.name,
            mime: "application/pdf",
            base64: e.target.result,
            type: "pdf",
            size: file.size
          });
        };
        pReader.readAsDataURL(file);
      } else if (isTextFile(file)) {
        var tReader = new FileReader();
        tReader.onerror = function () { finish(null); };
        tReader.onload = function (e) {
          finish({
            name: file.name,
            mime: file.type || "text/plain",
            textContent: e.target.result,
            type: "text",
            size: file.size
          });
        };
        tReader.readAsText(file, "utf-8");
      } else {
        var isOffice = /\.(xlsx|xls|docx|doc)$/i.test(file.name);
        if (isOffice && (typeof window.__vstoCall !== "function" || /\.(xls|doc)$/i.test(file.name))) {
          showToast("Hãy mở tệp trong Office hoặc lưu sang DOCX/XLSX để dùng trong chat VSTO.", "warning");
        }
        var bReader = new FileReader();
        bReader.onerror = function () { finish(null); };
        bReader.onload = function (e) {
          finish({
            name: file.name,
            mime: file.type || "application/octet-stream",
            base64: e.target.result,
            type: "file",
            size: file.size
          });
        };
        bReader.readAsDataURL(file);
      }
    });
  }

  function renderChatAttachmentTray() {
    var tray = getElement("chat-attachment-tray");
    if (!tray) return;
    if (!chatAttachments.length) {
      tray.innerHTML = "";
      tray.style.display = "none";
      return;
    }
    tray.style.display = "flex";
    tray.innerHTML = "";

    for (var i = 0; i < chatAttachments.length; i++) {
      (function (idx) {
        var att = chatAttachments[idx];
        var chip = document.createElement("div");
        chip.className = "chat-attachment-chip";

        if (att.type === "image" && att.base64) {
          var thumb = document.createElement("img");
          thumb.src = att.base64;
          thumb.className = "chat-attachment-thumb";
          thumb.alt = att.name;
          chip.appendChild(thumb);
        } else {
          var icon = document.createElement("span");
          icon.className = "chat-attachment-icon";
          icon.textContent = att.type === "pdf" ? "📄" : (att.mime && att.mime.indexOf("csv") !== -1 ? "📊" : "📁");
          chip.appendChild(icon);
        }

        var info = document.createElement("div");
        info.className = "chat-attachment-info";
        var nameSpan = document.createElement("span");
        nameSpan.className = "chat-attachment-name";
        nameSpan.textContent = att.name;
        nameSpan.title = att.name;
        info.appendChild(nameSpan);

        var sizeSpan = document.createElement("span");
        sizeSpan.className = "chat-attachment-size";
        sizeSpan.textContent = formatFileSize(att.size);
        info.appendChild(sizeSpan);
        chip.appendChild(info);

        var btnRemove = document.createElement("button");
        btnRemove.className = "chat-attachment-remove";
        btnRemove.innerHTML = "&times;";
        btnRemove.title = "Xóa tệp này";
        btnRemove.onclick = function (e) {
          e.stopPropagation();
          chatAttachments.splice(idx, 1);
          renderChatAttachmentTray();
        };
        chip.appendChild(btnRemove);

        tray.appendChild(chip);
      })(i);
    }

    if (chatAttachments.length > 1) {
      var btnClearAll = document.createElement("button");
      btnClearAll.className = "btn-sm btn-outline";
      btnClearAll.style.cssText = "font-size: 10px; padding: 2px 6px; align-self: center; margin-left: auto;";
      btnClearAll.textContent = "Xóa hết";
      btnClearAll.onclick = function () {
        chatAttachments = [];
        renderChatAttachmentTray();
      };
      tray.appendChild(btnClearAll);
    }
  }

  function setOfficePdfPreview(frame, source) {
    if (frame._officePdfUrl) URL.revokeObjectURL(frame._officePdfUrl);
    frame._officePdfUrl = null;
    if (typeof window.__vstoCall === "function" && /^data:application\/pdf;base64,/i.test(source || "")) {
      var raw = atob(source.slice(source.indexOf(",") + 1));
      var bytes = new Uint8Array(raw.length);
      for (var i = 0; i < raw.length; i++) bytes[i] = raw.charCodeAt(i);
      frame._officePdfUrl = URL.createObjectURL(new Blob([bytes], { type: "application/pdf" }));
      source = frame._officePdfUrl;
    }
    frame.src = source || "about:blank";
  }

  function openLightbox(src, name, mime) {
    var modal = getElement("modal-ocr-preview");
    var modalTitle = getElement("modal-ocr-title");
    var modalIcon = getElement("modal-ocr-icon");
    var modalCounter = getElement("modal-ocr-counter");
    var modalImg = getElement("modal-ocr-img");
    var modalIframe = getElement("modal-ocr-iframe");
    var navBtns = document.querySelector(".modal-nav-btns");
    var btnDelete = getElement("btn-modal-ocr-delete");
    var btnOpenTab = getElement("btn-modal-ocr-open-tab");

    if (!modal) return;
    if (navBtns) navBtns.style.display = "none";
    if (btnDelete) btnDelete.style.display = "none";
    if (btnOpenTab) btnOpenTab.style.display = "none";
    if (modalCounter) modalCounter.textContent = "";

    var isPdf = (mime === "application/pdf") || (name && /\.pdf$/i.test(name));
    if (modalIcon) modalIcon.textContent = isPdf ? "📄" : "🖼️";
    if (modalTitle) modalTitle.textContent = (name || (isPdf ? "Tài liệu PDF" : "Hình ảnh"));

    if (isPdf) {
      if (modalImg) { modalImg.src = ""; modalImg.style.display = "none"; }
      if (modalIframe) { setOfficePdfPreview(modalIframe, src); modalIframe.style.display = "block"; }
      if (btnOpenTab && typeof window.__vstoCall !== "function") {
        btnOpenTab.style.display = "inline-block";
        btnOpenTab.onclick = function () { window.open(src, "_blank"); };
      }
    } else {
      if (modalIframe) { setOfficePdfPreview(modalIframe, ""); modalIframe.style.display = "none"; }
      if (modalImg) { modalImg.src = src; modalImg.style.display = "block"; }
    }
    modal.style.display = "flex";
  }

  function sendChat() {
    var send = getElement("btn-send-chat");
    if (send && send.disabled) return;
    var input = getElement("input-chat");
    var text = input ? safeTrim(input.value) : "";
    var hasAttachments = chatAttachments && chatAttachments.length > 0;
    if (!text && !hasAttachments) return;

    if (!text && hasAttachments) {
      text = "Trích xuất thông tin từ các tệp hoặc ảnh đính kèm trong tin nhắn này.";
    }

    var cbContext = getElement("cb-include-doc-context");
    var includeContext = !hasAttachments && !!(cbContext && cbContext.checked);
    if (cbContext) cbContext.checked = false;
    if (input) input.value = "";

    var sentAttachments = chatAttachments.slice();
    chatAttachments = [];
    renderChatAttachmentTray();

    dispatchChatQuery(text, sentAttachments, {
      includeContext: includeContext
    });
  }

  var pendingConfirmResolvers = [];

  function registerConfirmResolver(confirmId, resolveFn) {
    var entry = {
      confirmId: confirmId ? String(confirmId) : "",
      settled: false,
      resolve: function (approved) {
        if (entry.settled) return;
        entry.settled = true;
        resolveFn(!!approved);
      }
    };
    pendingConfirmResolvers.push(entry);
    return entry;
  }

  function settleConfirmResolvers(confirmId, approved) {
    var targetId = (confirmId !== undefined && confirmId !== null && confirmId !== "") ? String(confirmId) : "";
    var remaining = [];
    for (var i = 0; i < pendingConfirmResolvers.length; i++) {
      var entry = pendingConfirmResolvers[i];
      if (!entry || entry.settled) continue;
      if (!targetId || entry.confirmId === targetId) {
        try { entry.resolve(!!approved); } catch (_) {}
      } else {
        remaining.push(entry);
      }
    }
    pendingConfirmResolvers = remaining;
  }

  function cleanupConfirmBoxes(confirmId) {
    settleConfirmResolvers(confirmId, false);
    var chatContainer = getElement("chat-messages");
    if (!chatContainer) return;
    var targetId = (confirmId !== undefined && confirmId !== null && confirmId !== "") ? String(confirmId) : "";
    var boxes = typeof chatContainer.querySelectorAll === "function"
      ? chatContainer.querySelectorAll(".agent-confirm-box")
      : (chatContainer.children || []);
    if (!boxes || !boxes.length) return;
    var list = [];
    for (var i = 0; i < boxes.length; i++) {
      list.push(boxes[i]);
    }
    for (var j = 0; j < list.length; j++) {
      var box = list[j];
      if (!box) continue;
      var hasClass = box.className && (" " + String(box.className) + " ").indexOf(" agent-confirm-box ") >= 0;
      if (!hasClass) continue;
      if (!targetId || (typeof box.getAttribute === "function" && box.getAttribute("data-confirm-id") === targetId)) {
        if (box.parentNode) box.parentNode.removeChild(box);
      }
    }
  }

  function dispatchChatQuery(text, sentAttachments, options) {
    if (!options) options = {};
    if (!sentAttachments) sentAttachments = [];
    var hasAttachments = sentAttachments && sentAttachments.length > 0;
    if (!text && !hasAttachments) return;

    var originDocIdentityKey = getDocumentStorageKey();

    var revision = chatRevisions[originDocIdentityKey] || 0;
    var question = options.question || null;
    var questionIndex = question ? findMessageInChatList(question) : -1;
    var conversationHistory = chatHistoryForModel(currentChatList, questionIndex < 0 ? currentChatList.length : questionIndex);
    var questionVersion = question ? question.activeVersionIndex || 0 : 0;

    function isCurrentConversation() {
      return (chatRevisions[originDocIdentityKey] || 0) === revision;
    }

    function showQuestion(tag) {
      if (options.skipUserBubble) return;
      var row = appendChatBubble(text, "user", tag, null, false, sentAttachments);
      question = row ? row._msgItem : null;
    }

    function finishConversation(reply, tag, actions, completed, continuationId, officeIntent, wordLayoutId, excelSourceId) {
      if (!isCurrentConversation()) return;
      var link = {
        questionId: question ? question.id : null,
        questionVersion: questionVersion,
        completed: completed,
        officeIntent: officeIntent,
        wordLayoutId: wordLayoutId,
        excelSourceId: excelSourceId
      };
      var target = options.targetAiMsg;
      if (getDocumentStorageKey() !== originDocIdentityKey) {
        saveBackgroundDocMessage(originDocIdentityKey, "ai", reply, tag, actions, target ? target.id : null, link);
        showToast(completed ? "AI đã trả lời xong cho tài liệu nền." : "AI đã dừng trên tài liệu nền.", completed ? "info" : "warning");
      } else if (target) {
        addBranchVersionToMsg(target, reply, actions, tag, continuationId, link);
      } else {
        appendChatBubble(reply, "ai", tag, actions, false, null, null, continuationId, link);
      }
    }

    var cbAgent = getElement("cb-agent-mode");
    var isAgentMode = (typeof options.agentMode === "boolean")
      ? options.agentMode
      : (cbAgent ? cbAgent.checked : true);
    var cbAgentAutoApply = getElement("cb-agent-auto-apply");
    var agentAutoApply = !!(isAgentMode && cbAgentAutoApply && cbAgentAutoApply.checked && !cbAgentAutoApply.disabled);

    function runAgentChat(finalPrompt, tag, filesForAI, activity) {
      if (!activity) activity = createInlineChatActivity("Đang suy nghĩ...");
      activity.detach();
      if (!isCurrentConversation() || getDocumentStorageKey() !== originDocIdentityKey) {
        activity.dispose();
        cleanupConfirmBoxes();
        return;
      }
      showQuestion(tag ? (tag + " • AI Agent") : "AI Agent");
      activity.mount();
      activity.setHeadline("Đang phân tích mục tiêu...");
      activity.pushStep("init", "Khởi tạo tác vụ", "active");

      var btnSend = getElement("btn-send-chat");
      if (btnSend) { btnSend.disabled = true; btnSend.innerText = "•••"; }
      var btnStop = getElement("btn-stop-agent");

      var tools = (typeof window !== "undefined" && window.OfficeTools) ? window.OfficeTools : (typeof globalThis !== "undefined" ? globalThis.OfficeTools : null);
      var chatContainer = getElement("chat-messages");
      var agentLog = createAgentRunLog();
      if (chatContainer) chatContainer.appendChild(agentLog.panel);

      tools.OfficeAgentLoop.runAgentLoop({
        userGoal: finalPrompt,
        onRunStarted: function (stop) {
          if (!btnStop) return;
          btnStop.hidden = false;
          btnStop.disabled = false;
          btnStop.onclick = function () {
            btnStop.disabled = true;
            activity.setHeadline("Đang dừng Agent...");
            stop().catch(function () { btnStop.disabled = false; });
          };
        },
        continuationGoal: text,
        attachmentText: attachedTextParts.join("\n"),
        attachmentCount: sentAttachments.length,
        continuationId: options.continuationId || null,
        host: String(currentHost).toLowerCase(),
        files: filesForAI || [],
        conversationHistory: conversationHistory,
        maxTurns: 15,
        autoResume: true,
        agentAutoApply: agentAutoApply,
        enableDualAgentAudit: String(currentHost).toLowerCase() === "word",
        contextOptions: {
          requestUserConfirmation: function (confirmData) {
            return new Promise(function (resolve) {
               if (!isCurrentConversation() || getDocumentStorageKey() !== originDocIdentityKey) {
                cleanupConfirmBoxes();
                resolve(false);
                return;
              }
              var confirmId = String(confirmData && confirmData.id ? confirmData.id : "");
              if (confirmId) {
                cleanupConfirmBoxes(confirmId);
              }
              var resolverEntry = registerConfirmResolver(confirmId, resolve);
              var isVbaWrite = confirmData && confirmData.actionType === "write_vba_module";
              var isDuplicateExcelFill = confirmData && confirmData.actionType === "fill_excel_duplicate";
              var confirmBox = document.createElement("div");
              confirmBox.className = "agent-confirm-box";
              confirmBox.setAttribute("data-confirm-id", confirmId);
              confirmBox.style.cssText = "background: #fffbeb; border: 1.5px solid #f59e0b; border-radius: 8px; padding: 10px 12px; margin: 8px 0; box-shadow: 0 2px 8px rgba(0,0,0,0.1); font-size: 12px;";
              var titleEl = document.createElement("div");
              titleEl.style.cssText = "font-weight: 700; color: #b45309; margin-bottom: 4px; font-size: 13px;";
              titleEl.innerText = (isVbaWrite ? "🔐 " : "⚠️ ") + ((confirmData && confirmData.title) || "Xác nhận thao tác");
              confirmBox.appendChild(titleEl);

              var warnEl = document.createElement("div");
              warnEl.style.cssText = "color: #4b5563; margin-bottom: 8px; line-height: 1.4; white-space: pre-line;";
              warnEl.innerText = (confirmData && confirmData.warning) || "Hành động này sẽ thay thế toàn bộ nội dung tài liệu Word hiện tại.";
              confirmBox.appendChild(warnEl);

              if (confirmData && confirmData.previewText) {
                var prevEl = document.createElement("pre");
                prevEl.style.cssText = "background: #1e293b; color: #e2e8f0; border: 1px solid #334155; border-radius: 6px; padding: 8px; max-height: " + (isVbaWrite ? "160px" : "80px") + "; overflow: auto; font-family: Consolas, monospace; font-size: 11px; margin: 0 0 8px 0; white-space: pre-wrap; word-break: break-word;";
                prevEl.innerText = confirmData.previewText;
                confirmBox.appendChild(prevEl);
              }

              var btnWrap = document.createElement("div");
              btnWrap.style.cssText = "display: flex; gap: 8px; justify-content: flex-end;";

              var btnCancel = document.createElement("button");
              btnCancel.className = "btn-secondary btn-sm";
              btnCancel.style.cssText = "padding: 4px 10px; cursor: pointer;";
              btnCancel.innerText = "Hủy";

              var btnConfirm = document.createElement("button");
              btnConfirm.className = "btn-primary btn-sm";
              btnConfirm.style.cssText = "padding: 4px 10px; cursor: pointer; background: #2563eb; color: #fff; border: none; border-radius: 4px;";
              btnConfirm.innerText = isDuplicateExcelFill ? "Vẫn ghi dữ liệu trùng"
                : (isVbaWrite ? "Xác nhận ghi VBA" : "Xác nhận thay thế");

              btnWrap.appendChild(btnCancel);
              btnWrap.appendChild(btnConfirm);
              confirmBox.appendChild(btnWrap);

              if (chatContainer) {
                chatContainer.appendChild(confirmBox);
                chatContainer.scrollTop = chatContainer.scrollHeight;
              }

              btnCancel.onclick = function () {
                resolverEntry.resolve(false);
                if (confirmId) cleanupConfirmBoxes(confirmId);
                if (confirmBox.parentNode) confirmBox.parentNode.removeChild(confirmBox);
              };
              btnConfirm.onclick = function () {
                resolverEntry.resolve(true);
                if (confirmId) cleanupConfirmBoxes(confirmId);
                if (confirmBox.parentNode) confirmBox.parentNode.removeChild(confirmBox);
              };
            });
          }
        },
        onStep: function (ev) {
          if (!isCurrentConversation()) return;
          agentLog.record(ev);
          if (getDocumentStorageKey() !== originDocIdentityKey) {
            activity.dispose();
            return;
          }
          if (ev.type === "step_start") {
            activity.setHeadline("Bước " + ev.turn + " · Đang suy nghĩ...");
            activity.pushStep("turn-" + ev.turn, "Bước " + ev.turn + " · Phân tích & lập kế hoạch", "active");
          } else if (ev.type === "agent_thought" && ev.text) {
            var thoughtPreview = ev.text.slice(0, 140) + (ev.text.length > 140 ? "..." : "");
            activity.setThought(thoughtPreview);
          } else if (ev.type === "tool_call") {
            activity.setHeadline("Đang chạy " + ev.name + "...");
            activity.pushStep(
              "tool-" + ev.turn + "-" + ev.name,
              "Thực thi <code>" + escapeHtml(ev.name) + "</code>",
              "active"
            );
          } else if (ev.type === "self_correction") {
            activity.setHeadline("Đang tự điều chỉnh...");
            activity.pushStep(
              "fix-" + ev.turn,
              "Tự điều chỉnh: " + escapeHtml(ev.errorSummary || "Đang thử lại phương án thay thế"),
              "warn"
            );
          } else if (ev.type === "checkpoint") {
            activity.pushStep(
              "ckpt-" + ev.turn,
              escapeHtml(ev.message || "Đang gia hạn chu trình làm việc..."),
              "info"
            );
          } else if (ev.type === "tool_result") {
            var isOk = ev.result && ev.result.success === true && (!ev.result.details || ev.result.details.success !== false);
            var writeCheck = ev.result && ev.result.writeCheck;
            var needsReview = writeCheck && writeCheck.verified !== true;
            var toolKey = "tool-" + ev.turn + "-" + ev.name;
            var statusHtml = writeCheck
              ? (needsReview ? "Cần kiểm tra " : "Đã kiểm tra ") + "<code>" + escapeHtml(ev.name) + "</code>: " + escapeHtml(writeCheck.summary || "")
              : isOk
                ? "Hoàn tất <code>" + escapeHtml(ev.name) + "</code>"
                : "<code>" + escapeHtml(ev.name) + "</code>: " + escapeHtml((ev.result && (ev.result.error || (ev.result.details && ev.result.details.error))) || "Lỗi thực thi");
            activity.pushStep(toolKey, statusHtml, isOk && !needsReview ? "done" : "warn");
            activity.setHeadline(isOk && !needsReview ? "Đang tổng hợp kết quả..." : "Đang xử lý sự cố...");
          } else if (ev.type === "auditor_start") {
            var cycleTxt = ev.cycle ? (" (vòng " + ev.cycle + ")") : "";
            activity.setHeadline("Đang kiểm tra chất lượng" + cycleTxt + "...");
            activity.setThought("");
            activity.pushStep(
              "audit-" + (ev.cycle || 1),
              "Kiểm định tài liệu & đối chiếu bản gốc" + escapeHtml(cycleTxt),
              "active"
            );
          } else if (ev.type === "auditor_reject") {
            var errList = "";
            if (Array.isArray(ev.issues) && ev.issues.length > 0) {
              errList = "<ul class='ai-step-issues'>" +
                ev.issues.slice(0, 3).map(function (iss) { return "<li>" + escapeHtml(String(iss)) + "</li>"; }).join("") +
                "</ul>";
            }
            activity.setHeadline("Đang chỉnh sửa theo kiểm định...");
            activity.pushStep(
              "audit-" + (ev.cycle || 1),
              "Phát hiện điểm cần sửa — đang khắc phục" + errList,
              "warn"
            );
          } else if (ev.type === "auditor_pass") {
            var scText = typeof ev.score === "number" ? (" (" + ev.score + "/100)") : "";
            activity.pushStep(
              "audit-" + (ev.cycle || 1),
              "Kiểm định đạt chuẩn" + escapeHtml(scText),
              "done"
            );
          }
        }
      }).then(function (result) {
        activity.dispose();
        if (!isCurrentConversation()) return;
        if (btnSend) { btnSend.disabled = false; btnSend.innerText = "Gửi"; }
        cleanupConfirmBoxes();

        agentLog.finish(result.completed ? "Đã kết thúc" : "Đã dừng hoặc cần xử lý tiếp");
        if (result.model) agentLog.finish("Model thực tế: " + result.model);
        if (result.mediaWarnings && result.mediaWarnings.length)
          showToast("Tệp/trang chưa gửi đầy đủ: " + result.mediaWarnings.join("; "), "warning");
        var finalMsg = result.finalMessage || "Nhiệm vụ AI Agent đã hoàn tất.";
        if (result.reachedLimit) {
          finalMsg = "⚠️ " + finalMsg;
          if (!result.continuationId) finalMsg += "\nChưa có tiến độ đủ an toàn để tiếp tục tự động.";
        }
        if (result.continuationSummary) {
          finalMsg += "\n\n" + result.continuationSummary;
        }
        var agentTag = (result.auditReport && result.auditReport.approved)
          ? ("AI Agent • Đã kiểm định (" + (result.turns || 1) + " bước)")
          : ("AI Agent (" + (result.turns || 1) + " bước)");

        finishConversation(finalMsg, agentTag, null, result.completed === true && result.success === true,
          result.continuationId, null, result.wordLayoutId, result.excelSourceId);
        if (getDocumentStorageKey() !== originDocIdentityKey) return;

        if (chatContainer) chatContainer.appendChild(agentLog.panel);

        if (chatContainer && result.continuationHistory) {
          var checkpointLog = document.createElement("details");
          var checkpointHeading = document.createElement("summary");
          checkpointHeading.textContent = "Tiến độ từ các phiên Agent";
          checkpointLog.appendChild(checkpointHeading);
          var checkpointBody = document.createElement("pre");
          checkpointBody.style.whiteSpace = "pre-wrap";
          checkpointBody.textContent = result.continuationHistory;
          checkpointLog.appendChild(checkpointBody);
          chatContainer.appendChild(checkpointLog);
        }

        if (chatContainer && Array.isArray(result.actionsTaken) && result.actionsTaken.length > 1) {
          var actionLedger = document.createElement("details");
          var ledgerTitle = document.createElement("summary");
          ledgerTitle.textContent = "Chi tiết " + result.actionsTaken.length + " bước Agent";
          actionLedger.appendChild(ledgerTitle);
          var ledgerRows = document.createElement("ol");
          for (var ledgerIdx = 0; ledgerIdx < result.actionsTaken.length; ledgerIdx++) {
            var ledgerEntry = result.actionsTaken[ledgerIdx];
            if (!ledgerEntry || !ledgerEntry.result) continue;
            var ledgerResult = ledgerEntry.result;
            var ledgerDetails = ledgerResult.details || {};
            var ledgerCheck = ledgerResult.writeCheck;
            var ledgerStatus = ledgerResult.cancelled ? "Đã hủy" :
              !ledgerResult.success ? "Chưa áp dụng" :
              ledgerCheck && ledgerCheck.verified === true ? "Đã áp dụng và kiểm tra" :
              ledgerCheck ? "Đã ghi, cần kiểm tra" : "Đã chạy";
            var ledgerText = ledgerCheck && ledgerCheck.summary ||
              ledgerResult.error || ledgerResult.message || ledgerEntry.name || "Thao tác";
            var ledgerRow = document.createElement("li");
            ledgerRow.textContent = ledgerStatus + " · " + ledgerText +
              (ledgerResult.success && (ledgerResult.supportsWordNativeUndo || ledgerDetails.snapshot)
                ? " · Có thông tin hoàn tác." : "");
            ledgerRows.appendChild(ledgerRow);
          }
          actionLedger.appendChild(ledgerRows);
          chatContainer.appendChild(actionLedger);
        }

        // Nút Hoàn tác (Undo) nếu vừa có hành động thay thế toàn bộ tài liệu Word, ghi VBA hoặc sửa dữ liệu Excel
        var hasDocReplace = false;
        var wordUndoId = null;
        var hasWordNativeUndo = false;
        var vbaSnapshots = [];
        var excelSnapshots = [];
        if (Array.isArray(result.actionsTaken)) {
          for (var actIdx = 0; actIdx < result.actionsTaken.length; actIdx++) {
            var aItem = result.actionsTaken[actIdx];
            var parsedArgs = aItem && aItem.args ? aItem.args : null;
            if (!parsedArgs && aItem && typeof aItem.argumentsJson === "string" && aItem.argumentsJson) {
              try {
                parsedArgs = JSON.parse(aItem.argumentsJson);
              } catch (_) {
                parsedArgs = null;
              }
            }
            if (aItem && aItem.result && aItem.result.wordUndoId) {
              hasDocReplace = true;
              wordUndoId = aItem.result.wordUndoId;
            }
            if (aItem && aItem.result && aItem.result.success === true && aItem.result.supportsWordNativeUndo === true) {
              hasWordNativeUndo = true;
            }
            if (aItem && aItem.result && aItem.result.success === true && (aItem.name === "rebuild_formatted_document" || (aItem.name === "write_range_data" && parsedArgs && (parsedArgs.mode === "replaceDocument" || (Array.isArray(parsedArgs.blocks) && parsedArgs.blocks.length > 0))))) {
              hasDocReplace = true;
            }
            if (aItem && aItem.name === "write_vba_module" && aItem.result && aItem.result.success && aItem.result.details && aItem.result.details.undoId) {
              var undo = aItem.result.details;
              vbaSnapshots.push({ undoId: undo.undoId, moduleName: undo.moduleName, existedBefore: undo.existedBefore });
            }
            if (aItem && aItem.result && (aItem.result.success || aItem.result.partialWrite) && aItem.result.details && aItem.result.details.snapshot && aItem.name !== "write_vba_module") {
              var snapStr = excelUndoToken(aItem.result.details.snapshot);
              if (snapStr) {
                excelSnapshots.push({
                  name: aItem.name || "excel_action",
                  snapshot: snapStr
                });
              }
            }
          }
        }
        if (vbaSnapshots.length > 0 && tools && tools.VbaAdapter && typeof tools.VbaAdapter.restoreSnapshot === "function") {
          for (var vIdx = 0; vIdx < vbaSnapshots.length; vIdx++) {
            (function (snap) {
              var vbaUndoBox = document.createElement("div");
              vbaUndoBox.style.cssText = "margin-top: 8px; padding: 6px 10px; background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: 6px; display: flex; align-items: center; justify-content: space-between; gap: 8px;";
              var vbaUndoInfo = document.createElement("span");
              vbaUndoInfo.style.cssText = "font-size: 11px; color: #475569;";
              vbaUndoInfo.innerText = snap.existedBefore
                ? ("ℹ️ Đã sao lưu code VBA gốc của module " + snap.moduleName + ".")
                : ("ℹ️ Đã ghi nhận trạng thái trước khi tạo module " + snap.moduleName + ".");
              var btnVbaUndo = document.createElement("button");
              btnVbaUndo.className = "btn-secondary btn-sm";
              btnVbaUndo.style.cssText = "font-size: 11px; padding: 3px 8px; cursor: pointer; color: #dc2626; border-color: #fca5a5; background: #fff; flex-shrink: 0;";
              btnVbaUndo.innerText = "↩️ Khôi phục VBA cũ";
              btnVbaUndo.onclick = function () {
                btnVbaUndo.disabled = true;
                btnVbaUndo.innerText = "⏳ Đang khôi phục...";
                tools.VbaAdapter.restoreSnapshot(snap).then(function (r) {
                  if (r && r.success === false) {
                    throw new Error(r.error || "Không khôi phục được VBA.");
                  }
                  btnVbaUndo.innerText = "✓ Đã khôi phục VBA";
                  showToast("Đã khôi phục mã VBA gốc của " + snap.moduleName + ".", "success");
                }).catch(function (undoErr) {
                  btnVbaUndo.disabled = false;
                  btnVbaUndo.innerText = "↩️ Thử lại";
                  showToast("Lỗi khôi phục VBA: " + (undoErr && undoErr.message ? undoErr.message : String(undoErr)), "error");
                });
              };
              vbaUndoBox.appendChild(vbaUndoInfo);
              vbaUndoBox.appendChild(btnVbaUndo);
              if (chatContainer) {
                chatContainer.appendChild(vbaUndoBox);
                chatContainer.scrollTop = chatContainer.scrollHeight;
              }
            }(vbaSnapshots[vIdx]));
          }
        }
        if (hasWordNativeUndo && !hasDocReplace && String(currentHost).toLowerCase() === "word" && chatContainer) {
          var nativeUndoInfo = document.createElement("p");
          nativeUndoInfo.className = "agent-undo-info";
          nativeUndoInfo.textContent = "Trong Word, nhấn Ctrl+Z để hoàn tác từng nhóm chỉnh sửa của Agent theo thứ tự ngược.";
          chatContainer.appendChild(nativeUndoInfo);
          chatContainer.scrollTop = chatContainer.scrollHeight;
        }
        if (hasDocReplace && wordUndoId && String(currentHost).toLowerCase() === "word" && tools && tools.WordEditAdapter && typeof tools.WordEditAdapter.undoLastDocumentReplace === "function") {
          var undoContainer = document.createElement("div");
          undoContainer.style.cssText = "margin-top: 8px; padding: 6px 10px; background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: 6px; display: flex; align-items: center; justify-content: space-between;";
          var undoInfo = document.createElement("span");
          undoInfo.style.cssText = "font-size: 11px; color: #64748b;";
          undoInfo.innerText = "ℹ️ Hoàn tác nhóm chỉnh sửa này trên đúng tài liệu.";
          var btnUndo = document.createElement("button");
          btnUndo.className = "btn-secondary btn-sm";
          btnUndo.style.cssText = "font-size: 11px; padding: 3px 8px; cursor: pointer; color: #dc2626; border-color: #fca5a5; background: #fff;";
          btnUndo.innerText = "↩️ Hoàn tác lần thay thế này";
          btnUndo.onclick = function () {
            btnUndo.disabled = true;
            btnUndo.innerText = "⏳ Đang hoàn tác...";
            tools.WordEditAdapter.undoLastDocumentReplace(wordUndoId).then(function (undoRes) {
              if (!undoRes || undoRes.success !== true) throw new Error((undoRes && (undoRes.error || undoRes.message)) || "Word chưa hoàn tác.");
              btnUndo.innerText = "✓ Đã hoàn tác";
              showToast("Đã khôi phục tài liệu Word về trạng thái trước khi thay thế.", "success");
            }).catch(function (undoErr) {
              btnUndo.disabled = false;
              btnUndo.innerText = "↩️ Thử lại hoàn tác";
              showToast("Lỗi hoàn tác: " + (undoErr && undoErr.message ? undoErr.message : String(undoErr)), "error");
            });
          };
          undoContainer.appendChild(undoInfo);
          undoContainer.appendChild(btnUndo);
          if (chatContainer) {
            chatContainer.appendChild(undoContainer);
            chatContainer.scrollTop = chatContainer.scrollHeight;
          }
        }
        if (excelSnapshots.length > 0 && String(currentHost).toLowerCase() === "excel" && tools && tools.ExcelEditAdapter && typeof tools.ExcelEditAdapter.restoreRangeSnapshot === "function") {
          (function (snaps) {
            var remaining = snaps.slice();
            var totalCount = snaps.length;
            var excelUndoBox = document.createElement("div");
            excelUndoBox.style.cssText = "margin-top: 8px; padding: 6px 10px; background: #f8fafc; border: 1px dashed #cbd5e1; border-radius: 6px; display: flex; align-items: center; justify-content: space-between; gap: 8px;";
            var excelUndoInfo = document.createElement("span");
            excelUndoInfo.style.cssText = "font-size: 11px; color: #475569;";
            excelUndoInfo.innerText = "ℹ️ Đã sao lưu " + totalCount + " trạng thái Excel trước khi chỉnh sửa.";
            var btnExcelUndo = document.createElement("button");
            btnExcelUndo.className = "btn-secondary btn-sm";
            btnExcelUndo.style.cssText = "font-size: 11px; padding: 3px 8px; cursor: pointer; color: #dc2626; border-color: #fca5a5; background: #fff; flex-shrink: 0;";
            btnExcelUndo.innerText = "↩️ Hoàn tác thao tác Excel";
            btnExcelUndo.onclick = function () {
              btnExcelUndo.disabled = true;
              btnExcelUndo.innerText = "⏳ Đang hoàn tác...";
              function restoreNext() {
                if (remaining.length === 0) {
                  return Promise.resolve();
                }
                if (getDocumentStorageKey() !== originDocIdentityKey) {
                  return Promise.reject(new Error("Hãy trở về sổ Excel của lần chạy này để hoàn tác."));
                }
                var entry = remaining[remaining.length - 1];
                return Promise.resolve(tools.ExcelEditAdapter.restoreRangeSnapshot(entry.snapshot)).then(function (r) {
                  if (!r || r.success !== true) {
                    throw new Error((r && (r.error || r.message)) || "Không khôi phục được dữ liệu Excel.");
                  }
                  remaining.pop();
                  if (r.action === "openRecoveryCopy") return r;
                  return restoreNext();
                });
              }
              restoreNext().then(function (recovery) {
                if (recovery) {
                  btnExcelUndo.innerText = "✓ Đã mở bản sao";
                  showToast(recovery.message, "success");
                  return;
                }
                btnExcelUndo.innerText = "✓ Đã hoàn tác Excel";
                showToast("Đã hoàn tác " + totalCount + " thao tác Excel về trạng thái trước đó.", "success");
              }).catch(function (undoErr) {
                btnExcelUndo.disabled = false;
                btnExcelUndo.innerText = "↩️ Thử lại hoàn tác (" + remaining.length + "/" + totalCount + ")";
                showToast("Đã hoàn tác " + (totalCount - remaining.length) + "/" + totalCount + " bước. " +
                  (undoErr && undoErr.message ? undoErr.message : String(undoErr)), "error");
              });
            };
            excelUndoBox.appendChild(excelUndoInfo);
            excelUndoBox.appendChild(btnExcelUndo);
            if (chatContainer) {
              chatContainer.appendChild(excelUndoBox);
              chatContainer.scrollTop = chatContainer.scrollHeight;
            }
          }(excelSnapshots));
        }
      }).catch(function (error) {
        activity.dispose();
        if (!isCurrentConversation()) return;
        if (btnSend) { btnSend.disabled = false; btnSend.innerText = "Gửi"; }
        cleanupConfirmBoxes();
        agentLog.finish("Kết nối hoặc yêu cầu Agent bị gián đoạn");
        var errMsg = "Lỗi AI Agent: " + (error && error.message ? error.message : String(error));
        var agentErrorTag = "AI Agent • Lỗi";
        finishConversation(errMsg, agentErrorTag, null, false);
        if (getDocumentStorageKey() !== originDocIdentityKey) return;
        if (chatContainer) chatContainer.appendChild(agentLog.panel);
      }).then(settleAgentButtons, settleAgentButtons);
      function settleAgentButtons() {
        if (btnStop) { btnStop.hidden = true; btnStop.disabled = false; btnStop.onclick = null; }
        if (btnSend) { btnSend.disabled = false; btnSend.innerText = "Gửi"; }
      }
    }

    function doCall(prompt, tag, activity) {
      var isLargeDoc = prompt && prompt.length > 50000;
      var loadingMsg = hasAttachments
        ? "Đang đọc tệp đính kèm & phân tích..."
        : (isLargeDoc ? "Đang phân tích tài liệu lớn..." : "Đang suy nghĩ...");

      if (!activity) activity = createInlineChatActivity(loadingMsg);
      activity.detach();
      if (!isCurrentConversation() || getDocumentStorageKey() !== originDocIdentityKey) {
        activity.dispose();
        cleanupConfirmBoxes();
        return;
      }
      showQuestion(tag);
      activity.mount();
      activity.setHeadline(loadingMsg);
      var btnSend = getElement("btn-send-chat");
      if (btnSend) { btnSend.disabled = true; btnSend.innerText = "•••"; }

      callAI(prompt, "Trả lời bằng văn bản trong chat.", filesForAI.length ? filesForAI : null, function (reply, response) {
        activity.dispose();
        if (!isCurrentConversation()) return;
        var btnSend = getElement("btn-send-chat");
        if (btnSend) { btnSend.disabled = false; btnSend.innerText = "Gửi"; }
        var parsed = parseOfficeChatReply(reply, response);
        if (response && response.mediaWarnings && response.mediaWarnings.length)
          showToast("Tệp/trang chưa gửi đầy đủ: " + response.mediaWarnings.join("; "), "warning");
        finishConversation(parsed.message || reply, tag, parsed.actions, !!safeTrim(reply), null,
          response && response.officeIntent, response && response.wordLayoutId, response && response.excelSourceId);
      }, function (error) {
        activity.dispose();
        if (!isCurrentConversation()) return;
        var btnSend = getElement("btn-send-chat");
        if (btnSend) { btnSend.disabled = false; btnSend.innerText = "Gửi"; }
        var errMsg = "Lỗi: " + (error && error.message ? error.message : String(error));
        finishConversation(errMsg, tag, null, false);
      }, conversationHistory, text);
    }

    var attachmentTag = hasAttachments
      ? (sentAttachments.length === 1 ? ("📎 " + sentAttachments[0].name) : ("📎 " + sentAttachments.length + " tệp/ảnh đính kèm"))
      : null;

    var attachedTextParts = [];
    var filesForAI = [];
    for (var a = 0; a < sentAttachments.length; a++) {
      var att = sentAttachments[a];
      if (att.textContent && typeof window.__vstoCall === "function" && /\.(csv|tsv)$/i.test(att.name || "")) {
        filesForAI.push({ name: att.name, mime: att.mime, textContent: att.textContent });
      } else if (att.textContent) {
        attachedTextParts.push("\n[NỘI DUNG TỆP ĐÍNH KÈM: " + att.name + " (" + formatFileSize(att.size) + ")]:\n```\n" + att.textContent + "\n```");
      }
      if (att.base64 && (att.type === "image" || att.type === "pdf" ||
          (att.mime && (att.mime.indexOf("image/") === 0 || att.mime === "application/pdf")) ||
          (typeof window.__vstoCall === "function" && /\.(docx|doc|xlsx|xls)$/i.test(att.name || "")))) {
        filesForAI.push({
          name: att.name,
          mime: att.mime,
          mimeType: att.mime,
          base64: att.base64
        });
      }
    }

    var includeContext = options.includeContext === true && !hasAttachments;

    var initialActivity = createInlineChatActivity(includeContext ? "Đang đọc ngữ cảnh tài liệu..." : "Đang suy nghĩ...");

    if (isAgentMode) {
      if (!window.OfficeTools || !window.OfficeTools.OfficeAgentLoop) {
        initialActivity.dispose();
        showQuestion("AI Agent");
        finishConversation("Không có kết nối với Agent trong Word hoặc Excel.", "AI Agent • Lỗi", null, false);
        return;
      }
      if (options.continuationId) runAgentChat("", "", [], initialActivity);
      else runAgentChat(text, attachmentTag, filesForAI, initialActivity);
      return;
    }

    function sendRegularChat() {
      if (!isCurrentConversation() || getDocumentStorageKey() !== originDocIdentityKey) {
        initialActivity.dispose();
        return;
      }
      if (!includeContext) {
        doCall(text + (attachedTextParts.length ? "\n" + attachedTextParts.join("\n") : ""), attachmentTag, initialActivity);
        return;
      }
      getDocumentContextForChat(function (ctx) {
        if (getDocumentStorageKey() !== originDocIdentityKey) {
          initialActivity.dispose();
          return;
        }
        if (ctx && ctx.text) {
          var fullPrompt = "[" + ctx.label + "]:\n" + ctx.text + "\n\n[Câu hỏi / Yêu cầu của người dùng]:\n" + text;
          if (attachedTextParts.length > 0) fullPrompt += "\n" + attachedTextParts.join("\n");
          var combinedTag = ctx.tag ? (attachmentTag ? (ctx.tag + " + " + attachmentTag) : ctx.tag) : attachmentTag;
          doCall(fullPrompt, combinedTag, initialActivity);
        } else {
          var plainPrompt = text;
          if (attachedTextParts.length > 0) plainPrompt += "\n" + attachedTextParts.join("\n");
          doCall(plainPrompt, attachmentTag, initialActivity);
        }
      });
    }

    sendRegularChat();
  }

  function escapeHtml(text) {
    if (text === null || text === undefined) return "";
    return text.toString()
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#039;");
  }

  if (!String.prototype.startsWith) {
    String.prototype.startsWith = function (search, pos) {
      return this.substr(!pos || pos < 0 ? 0 : +pos, search.length) === search;
    };
  }
  if (!String.prototype.endsWith) {
    String.prototype.endsWith = function (search, this_len) {
      if (this_len === undefined || this_len > this.length) this_len = this.length;
      return this.substring(this_len - search.length, this_len) === search;
    };
  }

  function formatInlineChat(str) {
    if (!str) return "";
    var s = escapeHtml(str);
    s = s.replace(/\*\*\*([^\*]+)\*\*\*/g, "<strong><em>$1</em></strong>");
    s = s.replace(/\*\*([^\*]+)\*\*/g, "<strong>$1</strong>");
    s = s.replace(/__([^_]+)__/g, "<strong>$1</strong>");
    s = s.replace(/\*([^\*]+)\*/g, "<em>$1</em>");
    s = s.replace(/_([^_]+)_/g, "<em>$1</em>");
    s = s.replace(/`([^`]+)`/g, "<code class='chat-inline-code'>$1</code>");
    return s;
  }

  function renderChatTable(rows) {
    if (!rows || rows.length === 0) return "";
    var html = "<div class='chat-table-wrapper'><table class='chat-table'>";
    for (var r = 0; r < rows.length; r++) {
      var isHeader = (r === 0);
      html += "<tr" + (isHeader ? " class='chat-table-header'" : "") + ">";
      for (var c = 0; c < rows[r].length; c++) {
        var tag = isHeader ? "th" : "td";
        html += "<" + tag + ">" + formatInlineChat(rows[r][c]) + "</" + tag + ">";
      }
      html += "</tr>";
    }
    html += "</table></div>";
    return html;
  }

  // ==========================================================================
  // MERMAID DIAGRAM ENGINE & EXPORT CONTROLLER
  // ==========================================================================
  function initMermaid() {
    if (typeof mermaid !== "undefined" && typeof mermaid.initialize === "function") {
      try {
        mermaid.initialize({
          startOnLoad: false,
          theme: "neutral",
          securityLevel: "strict",
          fontFamily: "'Times New Roman', 'Segoe UI', Arial, sans-serif",
          flowchart: {
            useMaxWidth: false,
            htmlLabels: false,
            curve: "basis"
          }
        });
      } catch (e) {
        console.warn("Mermaid init error:", e);
      }
    }
  }

  function ensureSvgDimensions(svgString) {
    if (!svgString) return "";
    var str = String(svgString);
    var viewBoxMatch = str.match(/viewBox\s*=\s*["']\s*([\d\.-]+)\s+([\d\.-]+)\s+([\d\.-]+)\s+([\d\.-]+)\s*["']/i);
    if (viewBoxMatch) {
      var vbW = Math.ceil(parseFloat(viewBoxMatch[3]));
      var vbH = Math.ceil(parseFloat(viewBoxMatch[4]));
      if (vbW > 0 && vbH > 0) {
        if (!/width\s*=\s*["'][\d\.]+(?:px)?["']/i.test(str)) {
          str = str.replace(/<svg\b/i, '<svg width="' + vbW + 'px" ');
        }
        if (!/height\s*=\s*["'][\d\.]+(?:px)?["']/i.test(str)) {
          str = str.replace(/<svg\b/i, '<svg height="' + vbH + 'px" ');
        }
      }
    }
    return str;
  }

  function ensureMermaidLoaded(callback) {
    var m = (typeof window !== "undefined" && window.mermaid) ? window.mermaid : (typeof mermaid !== "undefined" ? mermaid : null);
    if (m && (m.render || (m.mermaidAPI && m.mermaidAPI.render))) {
      return callback(null, m);
    }

    var attempts = 0;
    var interval = setInterval(function () {
      attempts++;
      var curM = (typeof window !== "undefined" && window.mermaid) ? window.mermaid : (typeof mermaid !== "undefined" ? mermaid : null);
      if (curM && (curM.render || (curM.mermaidAPI && curM.mermaidAPI.render))) {
        clearInterval(interval);
        initMermaid();
        return callback(null, curM);
      }
      if (attempts >= 20) {
        clearInterval(interval);
        callback(new Error("Không nạp được thư viện Mermaid cục bộ."));
      }
    }, 100);
  }

  function validateMermaidInput(code) {
    if (typeof OfficeTools !== "undefined" && OfficeTools.ActionSchema && typeof OfficeTools.ActionSchema.validateMermaidInput === "function") {
      return OfficeTools.ActionSchema.validateMermaidInput(code);
    }
    if (!code || typeof code !== "string") {
      return { valid: false, error: "Mã Mermaid trống hoặc không hợp lệ." };
    }
    if (code.length > 25000) {
      return { valid: false, error: "Mã Mermaid vượt quá kích thước cho phép (25000 ký tự)." };
    }
    var raw = code.trim();
    if (!raw) {
      return { valid: false, error: "Mã Mermaid trống." };
    }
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
    if (typeof OfficeTools !== "undefined" && OfficeTools.ActionSchema && typeof OfficeTools.ActionSchema.validateRenderedMermaidSvg === "function") {
      return OfficeTools.ActionSchema.validateRenderedMermaidSvg(svg);
    }
    if (!svg || typeof svg !== "string") {
      return { valid: false, error: "MERMAID_OUTPUT_UNSAFE" };
    }
    if (svg.length > 500000) {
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

  function renderMermaidToSvg(code, id, callback) {
    var check = validateMermaidInput(code);
    if (!check.valid) {
      return callback(new Error(check.error));
    }
    var validCode = check.code;

    ensureMermaidLoaded(function (loadErr, m) {
      if (loadErr || !m) {
        return callback(new Error("Thư viện Mermaid chưa được nạp."));
      }
      var cleanId = id || ("mermaid_" + Math.random().toString(36).replace(/[^a-z0-9]/g, "") + "_" + Date.now());
      var container = null;

      try {
        if (typeof document !== "undefined") {
          container = document.createElement("div");
          container.id = "ct_" + cleanId;
          container.style.cssText = "position: absolute; left: -9999px; top: -9999px; width: 1200px; visibility: hidden;";
          document.body.appendChild(container);
        }

        var isDone = false;
        function handleSuccess(svgText) {
          if (isDone) return;
          isDone = true;
          if (container && container.parentNode) {
            try { container.parentNode.removeChild(container); } catch (_) {}
          }
          var outCheck = validateRenderedMermaidSvg(svgText);
          if (!outCheck.valid) {
            return callback(new Error(outCheck.error));
          }
          callback(null, outCheck.svg);
        }
        function handleFail(err) {
          if (isDone) return;
          isDone = true;
          if (container && container.parentNode) {
            try { container.parentNode.removeChild(container); } catch (_) {}
          }
          callback(err);
        }

        var renderFn = m.render || (m.mermaidAPI && m.mermaidAPI.render);
        var res = renderFn.call(m, cleanId, validCode, function (svgCode) {
          handleSuccess(svgCode);
        }, container);

        if (res && typeof res.then === "function") {
          res.then(function (result) {
            handleSuccess(result && result.svg ? result.svg : result);
          }).catch(handleFail);
        } else if (typeof res === "string" && res.indexOf("<svg") !== -1) {
          handleSuccess(res);
        }
      } catch (e) {
        if (container && container.parentNode) {
          try { container.parentNode.removeChild(container); } catch (_) {}
        }
        callback(e);
      }
    });
  }

  function svgToPngBase64(svgString, scale, callback) {
    try {
      var s = scale || 2;
      var fixedSvg = ensureSvgDimensions(svgString);
      var svgBlob = new Blob([fixedSvg], { type: "image/svg+xml;charset=utf-8" });
      var url = URL.createObjectURL(svgBlob);
      var img = new Image();

      img.onload = function () {
        try {
          var width = img.naturalWidth || img.width || 800;
          var height = img.naturalHeight || img.height || 600;
          var canvas = document.createElement("canvas");
          canvas.width = Math.max(100, Math.round(width * s));
          canvas.height = Math.max(100, Math.round(height * s));

          var ctx = canvas.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, canvas.width, canvas.height);
          ctx.drawImage(img, 0, 0, canvas.width, canvas.height);

          URL.revokeObjectURL(url);
          var pngData = canvas.toDataURL("image/png");
          callback(null, pngData);
        } catch (drawErr) {
          URL.revokeObjectURL(url);
          callback(drawErr);
        }
      };

      img.onerror = function () {
        URL.revokeObjectURL(url);
        callback(new Error("Lỗi khi chuyển đổi SVG sang ảnh PNG."));
      };

      img.src = url;
    } catch (err) {
      callback(err);
    }
  }

  function processMermaidContainers(container) {
    if (!container) return;
    var cards = container.querySelectorAll(".chat-mermaid-card");
    if (!cards || cards.length === 0) return;

    for (var i = 0; i < cards.length; i++) {
      (function (card) {
        if (card.getAttribute("data-processed")) return;
        card.setAttribute("data-processed", "true");

        var codeEl = card.querySelector(".chat-mermaid-code code");
        var code = codeEl ? codeEl.innerText.trim() : "";
        var loadingEl = card.querySelector(".chat-mermaid-loading");
        var svgEl = card.querySelector(".chat-mermaid-svg");
        var actionsEl = card.querySelector(".chat-mermaid-actions");
        var btnInsert = card.querySelector(".btn-insert-mermaid-word");
        var btnZoom = card.querySelector(".btn-zoom-mermaid");
        var btnToggleCode = card.querySelector(".btn-toggle-mermaid-code");
        var codeContainer = card.querySelector(".chat-mermaid-code");

        if (!code) {
          if (loadingEl) loadingEl.innerText = "Không tìm thấy mã Mermaid hợp lệ.";
          return;
        }

        var uniqueId = "mermaid_chat_" + Math.random().toString(36).replace(/[^a-z0-9]/g, "") + "_" + Date.now();
        renderMermaidToSvg(code, uniqueId, function (err, svg) {
          if (err) {
            if (loadingEl) {
              loadingEl.innerHTML = "";
              var errDiv = document.createElement("div");
              errDiv.style.cssText = "color: #ef4444; font-size: 11px; padding: 6px;";
              errDiv.textContent = "⚠️ Lỗi kết xuất sơ đồ Mermaid: " + (err.message || String(err));
              loadingEl.appendChild(errDiv);
            }
            if (codeContainer) codeContainer.style.display = "block";
            return;
          }

          var cachedPng = null;
          svgToPngBase64(svg, 2, function (pngErr, png) {
            if (loadingEl) loadingEl.style.display = "none";
            if (pngErr || !png) {
              if (svgEl) {
                svgEl.style.display = "block";
                svgEl.innerHTML = "";
                var failDiv = document.createElement("div");
                failDiv.style.cssText = "color: #ef4444; font-size: 11px; padding: 8px;";
                failDiv.textContent = "⚠️ Không thể chuyển đổi sơ đồ sang ảnh PNG: " + (pngErr && pngErr.message ? pngErr.message : "Lỗi chuyển đổi ảnh");
                svgEl.appendChild(failDiv);
              }
              if (codeContainer) codeContainer.style.display = "block";
              return;
            }

            cachedPng = png;
            if (svgEl) {
              svgEl.style.display = "block";
              svgEl.innerHTML = "";
              var previewImg = document.createElement("img");
              previewImg.src = png;
              previewImg.className = "mermaid-rendered-img";
              previewImg.style.cssText = "max-width: 100%; height: auto; cursor: zoom-in; border-radius: 4px; display: block; margin: 0 auto; background: #fff;";
              previewImg.title = "Bấm để phóng to sơ đồ toàn màn hình";
              previewImg.onclick = function () {
                openLightbox(png, "Sơ đồ Mermaid", "image/png");
              };
              svgEl.appendChild(previewImg);
            }
            if (actionsEl) actionsEl.style.display = "flex";
          });

          if (btnInsert) {
            btnInsert.addEventListener("click", function () {
              if (currentHost !== "Word") {
                showToast("Sơ đồ này được tối ưu để chèn vào Word. Hãy mở Word để chèn.", "warning");
                return;
              }
              if (!OfficeTools.WordEditAdapter) {
                showToast("Lỗi: WordEditAdapter chưa được tải.", "error");
                return;
              }
              btnInsert.disabled = true;
              btnInsert.innerText = "⏳ Đang chèn...";

              function doInsert(pngToInsert) {
                OfficeTools.WordEditAdapter.applyInsertImage(pngToInsert, { altTextTitle: "Sơ đồ phân vai Mermaid" }).then(function () {
                  btnInsert.disabled = false;
                  btnInsert.innerText = "✅ Đã chèn vào Word";
                  showToast("Đã chèn sơ đồ thành công vào Word!", "success");
                }).catch(function (e) {
                  btnInsert.disabled = false;
                  btnInsert.innerText = "📥 Chèn vào Word";
                  showToast("Lỗi chèn ảnh Word: " + e.message, "error");
                });
              }

              if (cachedPng) {
                doInsert(cachedPng);
              } else {
                svgToPngBase64(svg, 2, function (pngErr, freshPng) {
                  if (pngErr || !freshPng) {
                    btnInsert.disabled = false;
                    btnInsert.innerText = "📥 Chèn vào Word";
                    showToast("Không thể kết xuất ảnh PNG từ sơ đồ.", "error");
                    return;
                  }
                  cachedPng = freshPng;
                  doInsert(freshPng);
                });
              }
            });
          }

          if (btnZoom) {
            btnZoom.addEventListener("click", function () {
              if (cachedPng) {
                openLightbox(cachedPng, "Sơ đồ Mermaid", "image/png");
              } else {
                svgToPngBase64(svg, 2, function (pngErr, freshPng) {
                  if (freshPng) openLightbox(freshPng, "Sơ đồ Mermaid", "image/png");
                });
              }
            });
          }

          if (btnToggleCode && codeContainer) {
            btnToggleCode.addEventListener("click", function () {
              var isHidden = codeContainer.style.display === "none";
              codeContainer.style.display = isHidden ? "block" : "none";
              btnToggleCode.innerText = isHidden ? "🙈 Ẩn mã" : "📋 Xem mã";
            });
          }
        });
      })(cards[i]);
    }
  }

  function formatChatMarkdown(raw) {
    if (!raw) return "";
    try {
      var lines = raw.split(/\r?\n/);
      var htmlLines = [];
      var inCodeBlock = false;
      var codeBlockLang = "";
      var codeBlockContent = [];
      var tableBuffer = [];

      function flushTable() {
        if (tableBuffer.length > 0) {
          htmlLines.push(renderChatTable(tableBuffer));
          tableBuffer = [];
        }
      }

      for (var i = 0; i < lines.length; i++) {
        var line = lines[i];

        var codeBlockStartMatch = line.trim().match(/^```([a-zA-Z0-9_\-\.]*)/);
        if (codeBlockStartMatch) {
          flushTable();
          if (inCodeBlock) {
            if (codeBlockLang === "mermaid") {
              var mermaidText = codeBlockContent.join("\n").trim();
              htmlLines.push("<div class='chat-mermaid-card'><div class='chat-mermaid-loading'>⏳ Đang kết xuất sơ đồ Mermaid trực quan...</div><div class='chat-mermaid-svg' style='display:none;'></div><div class='chat-mermaid-actions' style='display:none;'><button class='btn-sm btn-primary btn-insert-mermaid-word' title='Chèn sơ đồ này vào Word'>📥 Chèn vào Word</button><button class='btn-sm btn-outline btn-zoom-mermaid' title='Phóng to xem toàn màn hình'>🔍 Phóng to</button><button class='btn-sm btn-outline btn-toggle-mermaid-code' title='Xem mã nguồn Mermaid'>📋 Xem mã</button></div><pre class='chat-code chat-mermaid-code' style='display:none;'><code>" + escapeHtml(mermaidText) + "</code></pre></div>");
            } else {
              htmlLines.push("<pre class='chat-code'><code>" + escapeHtml(codeBlockContent.join("\n")) + "</code></pre>");
            }
            codeBlockContent = [];
            codeBlockLang = "";
            inCodeBlock = false;
          } else {
            inCodeBlock = true;
            codeBlockLang = (codeBlockStartMatch[1] || "").toLowerCase();
            codeBlockContent = [];
          }
          continue;
        }

        if (inCodeBlock) {
          codeBlockContent.push(line);
          continue;
        }

        var trimmed = line.trim();

        // Bảng Markdown
        if (/^\|.*\|$/.test(trimmed)) {
          var cells = trimmed.split("|").slice(1, -1);
          for (var cIdx = 0; cIdx < cells.length; cIdx++) {
            cells[cIdx] = cells[cIdx].trim();
          }
          var isSep = true;
          for (var k = 0; k < cells.length; k++) {
            if (!/^[\-:\s]+$/.test(cells[k])) {
              isSep = false;
              break;
            }
          }
          if (isSep) continue;
          tableBuffer.push(cells);
          continue;
        } else {
          flushTable();
        }

        if (!trimmed) {
          htmlLines.push("<div class='chat-space'></div>");
          continue;
        }

        // Đường kẻ phân cách
        if (/^(\-{3,}|\*{3,}|_{3,})$/.test(trimmed)) {
          htmlLines.push("<hr class='chat-hr' />");
          continue;
        }

        // Tiêu đề #, ##, ###, ####
        var hMatch = trimmed.match(/^(#{1,6})\s+(.+)$/);
        if (hMatch) {
          var level = Math.min(hMatch[1].length, 4);
          var title = hMatch[2].replace(/\s*#+$/, "");
          htmlLines.push("<div class='chat-h" + level + "'>" + formatInlineChat(title) + "</div>");
          continue;
        }

        // Đầu dòng: -, *, +, •
        var bulletMatch = trimmed.match(/^[\*\-\+•]\s*(.+)$/);
        if (bulletMatch) {
          htmlLines.push("<div class='chat-bullet'>" + formatInlineChat(bulletMatch[1]) + "</div>");
          continue;
        }

        // Danh sách số: 1., 2.
        var numMatch = trimmed.match(/^(\d+\.)\s+(.+)$/);
        if (numMatch) {
          htmlLines.push("<div class='chat-num-item'><span class='num-badge'>" + numMatch[1] + "</span> " + formatInlineChat(numMatch[2]) + "</div>");
          continue;
        }

        htmlLines.push("<div class='chat-p'>" + formatInlineChat(trimmed) + "</div>");
      }

      flushTable();
      if (inCodeBlock && codeBlockContent.length > 0) {
        htmlLines.push("<pre class='chat-code'><code>" + escapeHtml(codeBlockContent.join("\n")) + "</code></pre>");
      }

      return htmlLines.join("");
    } catch (err) {
      console.warn("Lỗi formatChatMarkdown:", err);
      return escapeHtml(raw).replace(/\n/g, "<br>");
    }
  }

  
  function formatErrorMessage(err) {
    if (!err) return "";
    var msg = err.message ? err.message : String(err);
    if (/cell-editing mode/i.test(msg) || /edit mode/i.test(msg)) {
      return "Excel đang ở chế độ chỉnh sửa ô (con trỏ chuột đang nhấp nháy trong ô hoặc thanh công thức). Vui lòng nhấn ENTER hoặc ESC trên bàn phím Excel, rồi bấm 'Thử lại'.";
    }
    return msg;
  }

  function showToast(message, type) {
    if (!message) return;
    try {
      var container = document.getElementById("app-toast-container");
      if (!container) {
        container = document.createElement("div");
        container.id = "app-toast-container";
        container.style.cssText = "position: fixed; bottom: 20px; left: 50%; transform: translateX(-50%); z-index: 99999; display: flex; flex-direction: column; gap: 8px; pointer-events: none;";
        document.body.appendChild(container);
      }
      var toast = document.createElement("div");
      var bgColor = type === "error" ? "#ef4444" : (type === "warning" ? "#f59e0b" : "#10b981");
      toast.style.cssText = "background: " + bgColor + "; color: #ffffff; padding: 8px 16px; border-radius: 6px; font-size: 12px; font-weight: 600; box-shadow: 0 4px 12px rgba(0,0,0,0.25); pointer-events: auto; max-width: 90vw; text-align: center;";
      toast.innerText = message;
      container.appendChild(toast);
      setTimeout(function () {
        toast.style.opacity = "0";
        toast.style.transition = "opacity 0.3s ease";
        setTimeout(function () {
          if (toast.parentNode) toast.parentNode.removeChild(toast);
        }, 300);
      }, 3000);
    } catch (_) {}
  }

  
  // ==========================================================================
  // DOCUMENT-LINKED SESSION CHAT
  // ==========================================================================
  var currentChatList = [];
  var sessionChatByDocument = Object.create(null);
  var actionHistory = [];
  var chatRevisions = Object.create(null);
  var MAX_CHAT_TURNS = 30;
  var tabChatSessionId = "";
  var lastLoadedDocKey = "";
  var DEFAULT_CHAT_WELCOME_HTML = '<div class="chat-msg ai-msg"><div class="msg-bubble">Xin chào! Tôi có thể hỗ trợ bạn giải quyết mọi tác vụ tính toán Excel, soạn thảo Word, phân tích dữ liệu hoặc lập trình công thức.</div></div>';

  function getTabChatSessionId() {
    if (tabChatSessionId) return tabChatSessionId;
    var sessionStorageKey = "gemini_office_tab_session_id";
    try {
      if (typeof sessionStorage !== "undefined" && sessionStorage) {
        var existing = sessionStorage.getItem(sessionStorageKey);
        if (existing) {
          tabChatSessionId = existing;
          return tabChatSessionId;
        }
      }
    } catch (_) {}

    tabChatSessionId = "tab_" + Date.now().toString(36) + "_" + Math.random().toString(36).substring(2, 10);
    try {
      if (typeof sessionStorage !== "undefined" && sessionStorage) {
        sessionStorage.setItem(sessionStorageKey, tabChatSessionId);
      }
    } catch (_) {}
    return tabChatSessionId;
  }

  function getDocumentStorageKey() {
    var docKey = "";
    var docUrl = "";
    if (typeof Office !== "undefined" && Office.context && Office.context.document) {
      docKey = Office.context.document.documentKey || "";
      docUrl = Office.context.document.url || "";
    }
    if (docKey) {
      return "office_chat_doc_" + encodeURIComponent(String(docKey).toLowerCase());
    }
    if (docUrl) {
      return "office_chat_url_" + encodeURIComponent(String(docUrl).toLowerCase());
    }
    return "office_chat_session_" + encodeURIComponent(getTabChatSessionId());
  }

  function resetChatUiToWelcome(container) {
    cleanupConfirmBoxes();
    currentChatList = [];
    if (container) {
      container.innerHTML = DEFAULT_CHAT_WELCOME_HTML;
    }
  }

  function activeChatVersion(item) {
    return (item.versions && item.versions[item.activeVersionIndex || 0]) || item;
  }

  function completedChatTurns(items, end) {
    var questions = Object.create(null);
    var replies = Object.create(null);
    for (var index = 0; index < end; index++) {
      var item = items[index];
      if (!item) continue;
      if (item.sender === "user") {
        if (item.id) questions[item.id] = index;
        continue;
      }
      if (item.sender !== "ai") continue;
      var version = activeChatVersion(item);
      var link = version.turn;
      var questionIndex = link ? questions[link.questionId] : index - 1;
      var question = items[questionIndex];
      if (!question || question.sender !== "user") continue;
      if (link && (question.activeVersionIndex || 0) !== link.questionVersion) continue;
      var userText = activeChatVersion(question).text;
      if (!safeTrim(userText) || !safeTrim(version.text)) continue;
      if (link ? !link.completed :
          (version.continuationId || /^(?:⚠️|Lỗi|Agent đã dừng|Đã áp dụng một phần|Chưa xác minh được)/i.test(version.text) ||
            /• Lỗi/.test(version.contextTag || ""))) continue;
      replies[questionIndex] = { questionIndex: questionIndex, replyIndex: index, user: userText,
        assistant: version.text, wordLayoutId: link && link.wordLayoutId, excelSourceId: link && link.excelSourceId };
    }
    return Object.keys(replies).map(function (index) { return replies[index]; }).slice(-MAX_CHAT_TURNS);
  }

  function chatHistoryForModel(items, end) {
    return completedChatTurns(items, end).map(function (turn) {
      var pair = { user: turn.user, assistant: turn.assistant };
      if (/^[a-f0-9]{32}$/i.test(turn.wordLayoutId || "")) pair.wordLayoutId = turn.wordLayoutId;
      if (/^[a-f0-9]{32}$/i.test(turn.excelSourceId || "")) pair.excelSourceId = turn.excelSourceId;
      return pair;
    });
  }

  function chatQuestionForReply(item) {
    var turn = activeChatVersion(item).turn;
    if (turn) {
      return currentChatList.find(function (question) {
        return question.sender === "user" && question.id === turn.questionId;
      }) || null;
    }
    var preceding = currentChatList[findMessageInChatList(item) - 1];
    return preceding && preceding.sender === "user" ? preceding : null;
  }

  function serializeChatHistory(items) {
    var keep = Object.create(null);
    var turns = completedChatTurns(items, items.length);
    for (var i = 0; i < turns.length; i++) {
      keep[turns[i].questionIndex] = true;
      keep[turns[i].replyIndex] = true;
    }
    // Keep recent errors and pending results visible as well. They never consume a completed turn.
    var start = turns.length > 0 ? turns[0].questionIndex : Math.max(0, items.length - MAX_CHAT_TURNS);
    for (var index = items.length - 1, extras = 0; index >= start && extras < MAX_CHAT_TURNS; index--) {
      if (keep[index]) continue;
      keep[index] = true;
      extras++;
    }
    return JSON.stringify(items.filter(function (_, index) { return keep[index]; }).map(function (item) {
      var copy = {
        id: item.id,
        sender: item.sender,
        text: item.text,
        contextTag: item.contextTag,
        actions: item.actions,
        time: item.time,
        activeVersionIndex: item.activeVersionIndex,
        versions: (item.versions || []).map(function (version) {
          return {
            text: version.text,
            actions: version.actions,
            contextTag: version.contextTag,
            time: version.time,
            turn: version.turn
          };
        })
      };
      if (item.attachments && item.attachments.length) {
        copy.attachments = item.attachments.map(function (file) {
          return {
            name: file.name, type: file.type, mime: file.mime, size: file.size,
            textContent: file.textContent,
            base64: (file.base64 && file.base64.length < 50000) ? file.base64 : null
          };
        });
      }
      return copy;
    }));
  }

  function saveBackgroundDocMessage(targetStorageKey, sender, text, contextTag, actions, targetMsgId, turn) {
    if (!targetStorageKey) return;
    if (!turn && sender === "ai") turn = { completed: false };
    try {
      var raw = sessionChatByDocument[targetStorageKey];
      var list = [];
      if (raw) {
        try {
          var parsed = JSON.parse(raw);
          if (Array.isArray(parsed)) list = parsed;
        } catch (_) {}
      }

      var updated = false;
      if (targetMsgId) {
        for (var i = 0; i < list.length; i++) {
          if (list[i] && list[i].id === targetMsgId) {
            var item = list[i];
            if (!item.versions || !item.versions.length) {
              item.versions = [{
                text: item.text || "",
                actions: item.actions || null,
                contextTag: item.contextTag || "",
                time: item.time || Date.now()
              }];
            }
            item.versions.push({
              text: text,
              actions: actions || null,
              contextTag: contextTag || "",
              turn: turn,
              time: Date.now()
            });
            item.activeVersionIndex = item.versions.length - 1;
            item.text = text;
            item.actions = actions || null;
            item.contextTag = contextTag || "";
            updated = true;
            break;
          }
        }
      }

      if (!updated) {
        list.push({
          id: "msg_" + Date.now() + "_" + Math.random().toString(36).substring(2, 7),
          sender: sender || "ai",
          text: text,
          contextTag: contextTag || "",
          actions: actions || null,
          time: Date.now(),
          activeVersionIndex: 0,
          versions: [{
            text: text,
            actions: actions || null,
            contextTag: contextTag || "",
            turn: turn,
            time: Date.now()
          }]
        });
      }

      sessionChatByDocument[targetStorageKey] = serializeChatHistory(list);
    } catch (e) {
      console.warn("Lỗi lưu phản hồi nền cho tài liệu gốc:", e);
    }
  }

  function saveChatHistory() {
    try {
      sessionChatByDocument[getDocumentStorageKey()] = serializeChatHistory(currentChatList);
    } catch (e) {
      console.warn("Lỗi lưu lịch sử chat:", e);
    }
  }

  function loadChatHistory() {
    cleanupConfirmBoxes();
    var key = getDocumentStorageKey();
    var raw = sessionChatByDocument[key];
    var container = getElement("chat-messages");

    if (raw) {
      try {
        var items = JSON.parse(raw);
        if (Array.isArray(items) && items.length > 0) {
          currentChatList = items;
          if (container) {
            container.innerHTML = "";
            for (var i = 0; i < items.length; i++) {
              appendChatBubble(items[i].text, items[i].sender, items[i].contextTag, items[i].actions, true, items[i].attachments, items[i]);
            }
            processMermaidContainers(container);
          }
          return;
        }
      } catch (e) {
        console.warn("Lỗi nạp lịch sử chat:", e);
      }
    }

    resetChatUiToWelcome(container);
  }

  var clearChatTimer = null;
  function clearDocumentChat() {
    var btn = getElement("btn-clear-chat");

    // Xác nhận 2 lần bấm an toàn trong UI, không dùng hộp thoại popup chặn màn hình
    if (btn && !btn.getAttribute("data-confirming")) {
      btn.setAttribute("data-confirming", "true");
      btn.innerHTML = "⚠️ Xác nhận?";
      btn.style.color = "#ef4444";
      btn.style.borderColor = "#ef4444";
      if (clearChatTimer) clearTimeout(clearChatTimer);
      clearChatTimer = setTimeout(function () {
        if (btn) {
          btn.removeAttribute("data-confirming");
          btn.innerHTML = "🗑️ Xóa";
          btn.style.color = "";
          btn.style.borderColor = "";
        }
      }, 3500);
      return;
    }

    if (clearChatTimer) clearTimeout(clearChatTimer);
    if (btn) {
      btn.removeAttribute("data-confirming");
      btn.innerHTML = "🗑️ Xóa";
      btn.style.color = "";
      btn.style.borderColor = "";
    }

    currentChatList = [];
    var key = getDocumentStorageKey();
    chatRevisions[key] = (chatRevisions[key] || 0) + 1;
    delete sessionChatByDocument[key];

    var container = getElement("chat-messages");
    resetChatUiToWelcome(container);

    chatAttachments = [];
    if (typeof renderChatAttachmentTray === "function") {
      renderChatAttachmentTray();
    }
    var chatInput = getElement("input-chat");
    if (chatInput) chatInput.value = "";
    var send = getElement("btn-send-chat");
    if (send) { send.disabled = false; send.innerText = "Gửi"; }

    showToast("Đã xóa sạch lịch sử cuộc trò chuyện!", "info");
  }

  // Agent results record what its tools did. Only ordinary chat proposes document actions.
  function isAgentResultTag(tag) {
    return /^AI Agent(?: \(\d+ bước\)| • (?:Đã kiểm định \(\d+ bước\)|Lỗi))$/.test(tag || "");
  }

  function appendChatBubble(text, sender, contextTag, actions, skipSave, attachments, existingMsgItem, continuationId, turn) {
    var container = getElement("chat-messages"); if (!container) return;

    if (sender === "ai" && (isAgentResultTag(contextTag) || !turn || turn.officeIntent !== "write")) actions = null;

    var msgItem = existingMsgItem;
    if (!msgItem) {
      var id = "msg_" + Date.now() + "_" + Math.random().toString(36).substr(2, 6);
      var savedAtts = null;
      if (attachments && attachments.length) {
        savedAtts = attachments.map(function (a) {
          return {
            name: a.name,
            type: a.type,
            mime: a.mime,
            size: a.size,
            base64: a.base64 || null,
            textContent: a.textContent || null
          };
        });
      }
      msgItem = {
        id: id,
        sender: sender,
        text: text,
        contextTag: contextTag,
        actions: actions || null,
        attachments: savedAtts,
        time: Date.now(),
        activeVersionIndex: 0,
        versions: [{
          text: text,
          actions: actions || null,
          contextTag: contextTag,
          attachments: savedAtts,
          continuationId: continuationId || null,
          turn: turn || (sender === "ai" ? { completed: false } : undefined),
          time: Date.now()
        }]
      };
    } else {
      if (!msgItem.id) {
        msgItem.id = "msg_" + (msgItem.time || Date.now()) + "_" + Math.random().toString(36).substr(2, 6);
      }
      if (!msgItem.versions || !msgItem.versions.length) {
        msgItem.versions = [{
          text: msgItem.text || "",
          actions: msgItem.actions || null,
          contextTag: msgItem.contextTag || "",
          attachments: msgItem.attachments || null,
          time: msgItem.time || Date.now()
        }];
        msgItem.activeVersionIndex = 0;
      }
      if (typeof msgItem.activeVersionIndex !== "number") {
        msgItem.activeVersionIndex = 0;
      }
    }

    var row = document.createElement("div");
    row.className = "chat-msg " + msgItem.sender + "-msg";
    row.setAttribute("data-msg-id", msgItem.id);
    row._msgItem = msgItem;

    renderBubbleContent(row, msgItem);

    container.appendChild(row);
    container.scrollTop = container.scrollHeight;

    if (!skipSave) {
      currentChatList.push(msgItem);
      saveChatHistory();
    }
    return row;
  }

  function renderBubbleContent(row, msgItem) {
    row.innerHTML = "";
    var verIdx = (typeof msgItem.activeVersionIndex === "number") ? msgItem.activeVersionIndex : 0;
    var versions = msgItem.versions || [];
    var curVer = (versions.length > 0 && versions[verIdx]) ? versions[verIdx] : msgItem;

    var text = curVer.text || "";
    var sender = msgItem.sender;
    var contextTag = curVer.contextTag || "";
    var actions = sender === "ai" && (isAgentResultTag(contextTag) || !curVer.turn || curVer.turn.officeIntent !== "write")
      ? null : curVer.actions || null;
    var attachments = curVer.attachments || msgItem.attachments || null;

    var bubble = document.createElement("div");
    bubble.className = "msg-bubble";

    if (attachments && attachments.length > 0) {
      var attWrap = document.createElement("div");
      attWrap.className = "chat-msg-attachments";
      for (var atIdx = 0; atIdx < attachments.length; atIdx++) {
        var att = attachments[atIdx];
        if (att.type === "image" && att.base64) {
          var imgEl = document.createElement("img");
          imgEl.src = att.base64;
          imgEl.className = "chat-bubble-img";
          imgEl.alt = att.name || "Ảnh";
          imgEl.title = (att.name || "Ảnh") + " (Nhấp để phóng to)";
          (function (src, n, m) {
            imgEl.onclick = function () { openLightbox(src, n, m); };
          })(att.base64, att.name, att.mime);
          attWrap.appendChild(imgEl);
        } else {
          var fileEl = document.createElement("div");
          fileEl.className = "chat-bubble-file";
          var icon = att.type === "pdf" ? "📄" : (att.mime && att.mime.indexOf("csv") !== -1 ? "📊" : "📁");
          var sz = att.size ? (" (" + formatFileSize(att.size) + ")") : "";
          fileEl.innerHTML = icon + " <span>" + escapeHtml(att.name || "Tệp") + sz + "</span>";
          if (att.base64 && att.type === "pdf") {
            fileEl.style.cursor = "pointer";
            fileEl.title = "Bấm để xem tài liệu PDF";
            (function (src, n, m) {
              fileEl.onclick = function () { openLightbox(src, n, m); };
            })(att.base64, att.name, att.mime);
          }
          attWrap.appendChild(fileEl);
        }
      }
      bubble.appendChild(attWrap);
    }

    var textDiv = document.createElement("div");
    if (sender === "ai") {
      try {
        textDiv.innerHTML = formatChatMarkdown(text);
        processMermaidContainers(textDiv);
      } catch (e) {
        console.error("Format error:", e);
        textDiv.innerText = text;
      }
    } else {
      textDiv.innerText = text;
    }
    bubble.appendChild(textDiv);
    row.appendChild(bubble);

    if (contextTag) {
      var tag = document.createElement("div");
      tag.className = "context-badge-tag";
      tag.innerText = contextTag;
      row.appendChild(tag);
    }

    if (sender === "ai" && isAgentResultTag(contextTag) && curVer.continuationId) {
      var continuationButton = document.createElement("button");
      continuationButton.type = "button";
      continuationButton.className = "btn-sm btn-primary";
      continuationButton.textContent = "Tiếp tục phần còn lại";
      var continuationDoc = getDocumentStorageKey();
      continuationButton.disabled = !!curVer.continuationStarted;
      continuationButton.addEventListener("click", function () {
        if (curVer.continuationStarted || continuationDoc !== getDocumentStorageKey()) return;
        curVer.continuationStarted = true;
        continuationButton.disabled = true;
        dispatchChatQuery("Tiếp tục phần còn lại", [], {
          continuationId: curVer.continuationId,
          question: chatQuestionForReply(msgItem),
          agentMode: true,
          skipUserBubble: true,
          includeContext: false
        });
      });
      row.appendChild(continuationButton);
    }

    // Hiển thị các thẻ Diff xem trước và nút Áp Dụng
    if (actions && actions.length > 0) {
      var actionCards = [];
      var masterToolbar = null;
      var countSpan = null;
      var btnApplyAll = null;

      function updateMasterToolbarText() {
        if (!masterToolbar || !countSpan || !btnApplyAll) return;
        var activeCount = actions.filter(function (a) { return !a.skipped; }).length;
        countSpan.innerText = "⚡ Chọn " + activeCount + "/" + actions.length + " đề xuất:";
        btnApplyAll.disabled = activeCount === 0;
        btnApplyAll.innerText = "⚡ Áp dụng " + activeCount + " đề xuất vào " + (currentHost === "Excel" ? "Excel" : "Word");
      }

      if (actions.length > 1) {
        masterToolbar = document.createElement("div");
        masterToolbar.className = "diff-master-toolbar";
        masterToolbar.style.cssText = "margin-top: 8px; display: flex; justify-content: space-between; align-items: center; background: rgba(37, 99, 235, 0.15); border: 1px solid rgba(37, 99, 235, 0.4); border-radius: 6px; padding: 8px 12px;";

        countSpan = document.createElement("span");
        countSpan.style.cssText = "font-size: 12px; font-weight: 600; color: #60a5fa;";
        masterToolbar.appendChild(countSpan);

        btnApplyAll = document.createElement("button");
        btnApplyAll.className = "btn-sm btn-primary";
        btnApplyAll.style.cssText = "font-size: 11px; padding: 4px 10px;";
        masterToolbar.appendChild(btnApplyAll);

        updateMasterToolbarText();
        row.appendChild(masterToolbar);

        btnApplyAll.addEventListener("click", function () {
          var unskippedActions = actions.filter(function (a) { return !a.skipped; });
          if (unskippedActions.length === 0) {
            showToast("Không có đề xuất nào được chọn để áp dụng.", "warning");
            return;
          }

          var hasFormulaActions = unskippedActions.some(function (a) {
            return a.type === "writeFormulaPlan" || a.type === "insertExcelColumn" || a.type === "setDataValidation";
          });

          btnApplyAll.disabled = true;

          // Nếu trong Excel và có công thức/cột -> Chạy Preflight và Batch Apply
          if (currentHost === "Excel" && hasFormulaActions) {
            if (!OfficeTools.ExcelEditAdapter) {
              showToast("Lỗi: ExcelEditAdapter chưa được tải.", "error");
              btnApplyAll.disabled = false;
              return;
            }

            btnApplyAll.innerText = "⏳ Đang kiểm tra All-or-Nothing...";
            showLoading(true, "Đang kiểm tra bảo vệ sheet và fingerprint các vùng đích...");

            OfficeTools.ExcelEditAdapter.preflightFormulaBatch(unskippedActions).then(function () {
              btnApplyAll.innerText = "⏳ Đang ghi gói công thức & tính toán...";
              return OfficeTools.ExcelEditAdapter.applyFormulaBatch(unskippedActions);
            }).then(function (batchResult) {
              showLoading(false);
              recordActionHistory({
                type: "batchFormulaPackage",
                reason: "Áp dụng gói " + unskippedActions.length + " công thức & cột tự động",
                detail: "Gói gồm " + unskippedActions.length + " thao tác (ID: " + batchResult.batchId + ")"
              }, batchResult);

              btnApplyAll.innerText = "✅ Đã áp dụng thành công gói " + unskippedActions.length + " đề xuất!";
              showToast("Đã áp dụng thành công toàn bộ gói công thức!", "success");

              // Cập nhật trạng thái từng card
              actionCards.forEach(function (cObj) {
                if (cObj.actionData && !cObj.actionData.skipped) {
                  cObj.footer.innerHTML = "<span class='diff-applied-badge'>✅ Đã áp dụng trong gói</span>";
                }
              });

              // Báo cáo cảnh báo nếu có lỗi công thức sau khi tính toán
              if (batchResult.warnings && batchResult.warnings.length > 0) {
                batchResult.warnings.forEach(function (w) {
                  showToast(w, "warning");
                });
              }
            }).catch(function (batchErr) {
              showLoading(false);
              btnApplyAll.disabled = false;
              btnApplyAll.innerText = "⚠️ Ghi thất bại - Bấm để thử lại";
              showToast("Dừng ghi (All-or-Nothing): " + formatErrorMessage(batchErr), "error");
            });
          } else {
            // Xử lý thông thường (Word hoặc các action đơn lẻ)
            btnApplyAll.innerText = "⏳ Đang ghi lần lượt...";
            var activeIdx = 0;

            function nextAction() {
              if (activeIdx >= unskippedActions.length) {
                btnApplyAll.disabled = false;
                btnApplyAll.innerText = "⚡ Áp dụng lại " + unskippedActions.length + " đề xuất";
                showToast("Đã áp dụng thành công toàn bộ thay đổi!", "success");
                return;
              }
              var currentAct = unskippedActions[activeIdx];
              var cardObj = actionCards.find(function (c) { return c.actionData === currentAct; });
              activeIdx++;
              executeDocumentAction(currentAct, cardObj ? cardObj.card : null, cardObj ? cardObj.footer : null, function () {
                setTimeout(nextAction, 200);
              });
            }
            nextAction();
          }
        });
      }

      for (var aIdx = 0; aIdx < actions.length; aIdx++) {
        var c = renderDiffCard(actions[aIdx], function () {
          updateMasterToolbarText();
        });
        actionCards.push(c);
        row.appendChild(c.card);
      }
    }

    // Render footer: Branching & Actions
    var footer = document.createElement("div");
    footer.className = "chat-msg-footer";

    // Branching Navigation (< 1/2 >)
    if (versions && versions.length > 1) {
      var branchNav = document.createElement("div");
      branchNav.className = "chat-branch-nav";

      var btnPrev = document.createElement("button");
      btnPrev.type = "button";
      btnPrev.className = "btn-branch btn-branch-prev";
      btnPrev.title = "Phiên bản trước";
      btnPrev.textContent = "‹";
      btnPrev.disabled = (verIdx <= 0);
      btnPrev.onclick = function () {
        switchMessageVersion(msgItem, verIdx - 1, row);
      };

      var counter = document.createElement("span");
      counter.className = "branch-counter";
      counter.textContent = (verIdx + 1) + "/" + versions.length;

      var btnNext = document.createElement("button");
      btnNext.type = "button";
      btnNext.className = "btn-branch btn-branch-next";
      btnNext.title = "Phiên bản tiếp theo";
      btnNext.textContent = "›";
      btnNext.disabled = (verIdx >= versions.length - 1);
      btnNext.onclick = function () {
        switchMessageVersion(msgItem, verIdx + 1, row);
      };

      branchNav.appendChild(btnPrev);
      branchNav.appendChild(counter);
      branchNav.appendChild(btnNext);
      footer.appendChild(branchNav);
    } else if (sender === "user") {
      var spacer = document.createElement("span");
      footer.appendChild(spacer);
    }

    // Action buttons (Edit on user, Regenerate & Copy on AI)
    var actionBtns = document.createElement("div");
    actionBtns.className = "chat-action-buttons";

    if (sender === "user") {
      var btnEdit = document.createElement("button");
      btnEdit.type = "button";
      btnEdit.className = "btn-chat-action btn-edit-msg";
      btnEdit.title = "Sửa câu hỏi này và gửi lại";
      btnEdit.innerHTML = "✏️ <span>Sửa</span>";
      btnEdit.onclick = function () {
        enterUserEditMode(row, msgItem);
      };
      actionBtns.appendChild(btnEdit);
    } else {
      var btnRegen = document.createElement("button");
      btnRegen.type = "button";
      btnRegen.className = "btn-chat-action btn-regenerate-msg";
      btnRegen.title = "Tạo lại câu trả lời này";
      btnRegen.innerHTML = "🔄 <span>Thử lại</span>";
      btnRegen.onclick = function () {
        handleRegenerateAiMessage(msgItem, row);
      };
      actionBtns.appendChild(btnRegen);

      var btnCopy = document.createElement("button");
      btnCopy.type = "button";
      btnCopy.className = "btn-chat-action btn-copy-msg";
      btnCopy.title = "Sao chép nội dung câu trả lời";
      btnCopy.innerHTML = "📋 <span>Sao chép</span>";
      btnCopy.onclick = function () {
        copyTextToClipboard(text, btnCopy);
      };
      actionBtns.appendChild(btnCopy);
    }

    footer.appendChild(actionBtns);
    row.appendChild(footer);
  }

  function findMessageInChatList(msgItem) {
    if (!msgItem) return -1;
    var idx = currentChatList.indexOf(msgItem);
    if (idx !== -1) return idx;
    if (msgItem.id) {
      for (var i = 0; i < currentChatList.length; i++) {
        if (currentChatList[i] && currentChatList[i].id === msgItem.id) return i;
      }
    }
    return -1;
  }

  function switchMessageVersion(msgItem, newIndex, row) {
    if (!msgItem || !msgItem.versions || newIndex < 0 || newIndex >= msgItem.versions.length) return;
    msgItem.activeVersionIndex = newIndex;
    var cur = msgItem.versions[newIndex];
    msgItem.text = cur.text || "";
    msgItem.actions = cur.actions || null;
    msgItem.contextTag = cur.contextTag || "";
    renderBubbleContent(row, msgItem);
    saveChatHistory();
  }

  function addBranchVersionToMsg(msgItem, newText, actions, tag, continuationId, turn) {
    if (!msgItem) return;
    if (!msgItem.versions || !msgItem.versions.length) {
      msgItem.versions = [{
        text: msgItem.text || "",
        actions: msgItem.actions || null,
        contextTag: msgItem.contextTag || "",
        attachments: msgItem.attachments || null,
        time: msgItem.time || Date.now()
      }];
    }

    if (msgItem.sender === "ai" && (isAgentResultTag(tag) || !turn || turn.officeIntent !== "write")) actions = null;

    var ver = {
      text: newText,
      actions: actions || null,
      continuationId: continuationId || null,
      turn: turn,
      contextTag: tag || "",
      time: Date.now()
    };
    msgItem.versions.push(ver);
    msgItem.activeVersionIndex = msgItem.versions.length - 1;
    msgItem.text = newText;
    msgItem.actions = actions || null;
    msgItem.contextTag = tag || "";

    var container = getElement("chat-messages");
    if (container && msgItem.id) {
      var row = container.querySelector('[data-msg-id="' + msgItem.id + '"]');
      if (row) {
        renderBubbleContent(row, msgItem);
        if (row.scrollIntoView) {
          row.scrollIntoView({ behavior: "smooth", block: "nearest" });
        }
      }
    }
    saveChatHistory();
  }

  function enterUserEditMode(row, msgItem) {
    row.innerHTML = "";
    var editorWrap = document.createElement("div");
    editorWrap.className = "chat-inline-editor";

    var curVer = (msgItem.versions && msgItem.versions[msgItem.activeVersionIndex || 0]) || msgItem;
    var textarea = document.createElement("textarea");
    textarea.className = "chat-edit-textarea";
    textarea.value = curVer.text || "";
    editorWrap.appendChild(textarea);

    var btnBar = document.createElement("div");
    btnBar.className = "chat-edit-btn-bar";

    var btnCancel = document.createElement("button");
    btnCancel.type = "button";
    btnCancel.className = "btn-secondary btn-sm";
    btnCancel.innerText = "✕ Hủy";
    btnCancel.onclick = function () {
      renderBubbleContent(row, msgItem);
    };

    var btnSubmit = document.createElement("button");
    btnSubmit.type = "button";
    btnSubmit.className = "btn-primary btn-sm";
    btnSubmit.innerText = "✓ Gửi lại";
    btnSubmit.onclick = function () {
      var newText = safeTrim(textarea.value);
      var currentAtts = curVer.attachments || msgItem.attachments || [];
      if (!newText && (!currentAtts || !currentAtts.length)) {
        showToast("Nội dung câu hỏi không được để trống.", "warning");
        return;
      }

      if (!msgItem.versions) {
        msgItem.versions = [{
          text: msgItem.text || "",
          actions: msgItem.actions || null,
          contextTag: msgItem.contextTag || "",
          attachments: currentAtts,
          time: msgItem.time || Date.now()
        }];
      }

      var newVer = {
        text: newText,
        attachments: currentAtts,
        contextTag: curVer.contextTag || msgItem.contextTag || "",
        time: Date.now()
      };
      msgItem.versions.push(newVer);
      msgItem.activeVersionIndex = msgItem.versions.length - 1;
      msgItem.text = newText;
      renderBubbleContent(row, msgItem);
      saveChatHistory();

      var userIdx = findMessageInChatList(msgItem);
      var followingAiMsg = null;
      if (userIdx !== -1 && userIdx + 1 < currentChatList.length && currentChatList[userIdx + 1].sender === "ai") {
        followingAiMsg = currentChatList[userIdx + 1];
      }

      dispatchChatQuery(newText, currentAtts, {
        isEdit: true,
        skipUserBubble: true,
        question: msgItem,
        targetAiMsg: followingAiMsg
      });
    };

    btnBar.appendChild(btnCancel);
    btnBar.appendChild(btnSubmit);
    editorWrap.appendChild(btnBar);
    row.appendChild(editorWrap);
    textarea.focus();
    if (textarea.setSelectionRange) {
      textarea.setSelectionRange(textarea.value.length, textarea.value.length);
    }
  }

  function handleRegenerateAiMessage(aiMsgItem, row) {
    var userMsg = chatQuestionForReply(aiMsgItem);
    if (!userMsg) {
      showToast("Không tìm thấy câu hỏi trước đó để thử lại.", "warning");
      return;
    }

    var curUserVer = (userMsg.versions && userMsg.versions[userMsg.activeVersionIndex || 0]) || userMsg;
    var promptToRun = curUserVer.text || "";
    var attsToRun = curUserVer.attachments || userMsg.attachments || [];

    dispatchChatQuery(promptToRun, attsToRun, {
      isRegenerate: true,
      skipUserBubble: true,
      question: userMsg,
      targetAiMsg: aiMsgItem
    });
  }

  function createAgentRunLog() {
    var start = Date.now();
    var lines = [];
    var openTools = {};
    var panel = document.createElement("details");
    panel.className = "agent-run-log";
    var heading = document.createElement("summary");
    heading.textContent = "Xem nhật ký Agent";
    panel.appendChild(heading);
    var output = document.createElement("pre");
    output.style.whiteSpace = "pre-wrap";
    output.style.maxHeight = "240px";
    output.style.overflowY = "auto";
    panel.appendChild(output);
    var copy = document.createElement("button");
    copy.type = "button";
    copy.className = "btn-sm btn-secondary";
    copy.textContent = "Sao chép nhật ký";
    copy.addEventListener("click", function () { copyTextToClipboard(output.textContent, copy); });
    panel.appendChild(copy);

    function add(label) {
      if (lines.length >= 200) lines.shift();
      lines.push("+" + ((Date.now() - start) / 1000).toFixed(1) + "s · " + label);
      output.textContent = lines.join("\n");
    }

    add("Bắt đầu phiên Agent");
    return {
      panel: panel,
      finish: add,
      record: function (ev) {
        if (!ev) return;
        var name = /^[a-z][a-z0-9_]{0,63}$/.test(ev.name || "") ? ev.name : "công cụ";
        var key = (Number(ev.turn) || 0) + ":" + name;
        var phase = {
          attachment_source: "Đọc nguồn đính kèm",
          destination_check: "Kiểm tra tài liệu đích",
          document_check: "Xác định tài liệu hoạt động",
          ai_response: "Chờ phản hồi AI",
          audit_response: "Kiểm định với AI",
          tool_execution: "Chạy công cụ"
        };
        if (ev.type === "source_stage") {
          if (Object.prototype.hasOwnProperty.call(phase, ev.message)) add(phase[ev.message]);
        } else if (ev.type === "step_start") {
          add("Lượt " + (Number(ev.turn) || 0) + " · Chờ AI");
        } else if (ev.type === "tool_call") {
          openTools[key] = Date.now();
          add("Đang chạy " + name);
        } else if (ev.type === "tool_result") {
          var result = ev.result || {};
          var time = openTools[key];
          delete openTools[key];
          var status = result.cancelled ? "Đã hủy" : result.success !== true ? "Lỗi hoặc bị chặn" :
            result.partialWrite ? "Đã áp dụng một phần" : result.writeCheck ?
              (result.writeCheck.verified === true ? "Đã ghi và kiểm tra" : "Đã ghi, cần kiểm tra") : "Đã chạy";
          var type = /^[A-Za-z0-9_]{1,40}$/.test(result.errorType || "") ? " · " + result.errorType : "";
          add(status + " · " + name + (time == null ? "" : " (" + ((Date.now() - time) / 1000).toFixed(1) + "s)") + type);
        } else if (ev.type === "run_error") {
          var errorPhase = Object.prototype.hasOwnProperty.call(phase, ev.message) ? phase[ev.message] : "Điều phối Agent";
          var code = /^(?:0x[0-9A-F]{8}|HTTP_[0-9]{3})$/.test(ev.errorType || "") ? " · " + ev.errorType : "";
          add("Lỗi · " + errorPhase + " · " + name + code);
        } else if (ev.type === "finish_limit") {
          add("Dừng vì đạt giới hạn lượt");
        }
      }
    };
  }

  function copyTextToClipboard(text, btn) {
    if (!text) return;
    if (typeof navigator !== "undefined" && navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(text).then(function () {
        if (btn) {
          var oldHtml = btn.innerHTML;
          btn.innerHTML = "✓ <span>Đã sao chép</span>";
          setTimeout(function () { btn.innerHTML = oldHtml; }, 2000);
        } else {
          showToast("Đã sao chép nội dung vào khay nhớ tạm!", "success");
        }
      }).catch(function () {
        fallbackCopyText(text, btn);
      });
    } else {
      fallbackCopyText(text, btn);
    }
  }

  function fallbackCopyText(text, btn) {
    try {
      var ta = document.createElement("textarea");
      ta.value = text;
      ta.style.position = "fixed";
      ta.style.left = "-9999px";
      document.body.appendChild(ta);
      ta.focus();
      ta.select();
      document.execCommand("copy");
      document.body.removeChild(ta);
      if (btn) {
        var oldHtml = btn.innerHTML;
        btn.innerHTML = "✓ <span>Đã sao chép</span>";
        setTimeout(function () { btn.innerHTML = oldHtml; }, 2000);
      } else {
        showToast("Đã sao chép nội dung vào khay nhớ tạm!", "success");
      }
    } catch (err) {
      showToast("Không thể sao chép văn bản: " + (err && err.message ? err.message : String(err)), "error");
    }
  }

  // ==========================================================================
  // ACTION HISTORY & DIFF PREVIEW CONTROLLERS
  // ==========================================================================

  function excelUndoToken(value) {
    if (typeof value !== "string" || value.length > 120) return null;
    try {
      var token = JSON.parse(value);
      if (token && Object.keys(token).length === 1 &&
          (/^[a-f0-9]{32}$/i.test(token.guardedExcelUndo || "") || /^[a-f0-9]{32}$/i.test(token.guardedDateUndo || "")))
        return value;
    } catch (_) {}
    return null;
  }

  function getActionHistory() {
    return actionHistory;
  }

  function recordActionHistory(action, result) {
    try {
      var history = getActionHistory();
      var entry = {
        id: "act_" + Date.now(),
        type: action.type,
        reason: action.reason || "Đề xuất chỉnh sửa",
        time: new Date().toLocaleTimeString("vi-VN", { hour: "2-digit", minute: "2-digit", second: "2-digit" }),
        date: new Date().toLocaleDateString("vi-VN"),
        host: currentHost || "Word",
        snapshot: excelUndoToken(result && (result.snapshot || (result.details && result.details.snapshot))),
        detail: action.findText ? ("Tìm: " + action.findText + " -> " + action.replaceText) :
                (action.type === "setDataValidation" ? ("Dropdown: " + action.targetAddress + " (" + (action.source || action.formula1 || "") + ")") :
                (action.newText || action.text || "Cập nhật dữ liệu"))
      };
      history.unshift(entry);
      if (history.length > 20) history = history.slice(0, 20);
      actionHistory = history;
    } catch (e) {
      console.warn("Lỗi lưu lịch sử:", e);
    }
  }

  function renderActionHistoryModal() {
    var list = getElement("history-list");
    if (!list) return;
    var history = getActionHistory();
    if (!history || history.length === 0) {
      list.innerHTML = "<div style='padding: 20px; text-align: center; color: var(--color-text-muted); font-size: 12px;'>Chưa có thao tác nào được áp dụng.</div>";
      return;
    }

    var html = "";
    for (var i = 0; i < history.length; i++) {
      var item = history[i];
      html += "<div class='history-item'>";
      html += "  <div class='history-item-header'>";
      html += "    <span class='history-item-type'>" + escapeHtml(formatActionTypeName(item.type)) + " (" + escapeHtml(item.host) + ")</span>";
      html += "    <span class='history-item-time'>" + escapeHtml(item.time) + "</span>";
      html += "  </div>";
      html += "  <div class='history-item-detail' title='" + escapeHtml(item.detail) + "'>" + escapeHtml(item.reason) + "</div>";
      if (item.snapshot && item.host === "Excel") {
        if (item.type === "batchFormulaPackage" || (item.snapshot && item.snapshot.batchId)) {
          html += "  <div style='margin-top: 4px;'><button class='btn-sm btn-undo-batch' data-id='" + item.id + "'>↩️ Hoàn tác gói công thức</button></div>";
        } else {
          html += "  <div style='margin-top: 4px;'><button class='btn-sm btn-outline btn-undo-excel' data-id='" + item.id + "' style='font-size: 10px; padding: 2px 6px;'>↩️ Hoàn tác Excel</button></div>";
        }
      }
      html += "</div>";
    }
    list.innerHTML = html;

    // Gắn sự kiện hoàn tác Excel (đơn vùng)
    var undoButtons = list.querySelectorAll(".btn-undo-excel");
    for (var b = 0; b < undoButtons.length; b++) {
      undoButtons[b].addEventListener("click", function () {
        var actId = this.getAttribute("data-id");
        var found = history.find(function (h) { return h.id === actId; });
        if (found && found.snapshot && OfficeTools.ExcelEditAdapter) {
          showLoading(true, "Đang khôi phục bảng tính...");
          OfficeTools.ExcelEditAdapter.restoreRangeSnapshot(found.snapshot).then(function (result) {
            if (!result || result.success !== true) throw new Error((result && (result.error || result.message)) || "Excel chưa hoàn tác.");
            showLoading(false);
            showToast(result.message || "Đã hoàn tác dữ liệu Excel.", "success");
          }).catch(function (err) {
            showLoading(false);
            showToast("Lỗi hoàn tác: " + err.message, "error");
          });
        }
      });
    }

    // Gắn sự kiện hoàn tác gói công thức (Batch Undo)
    var undoBatchButtons = list.querySelectorAll(".btn-undo-batch");
    for (var ub = 0; ub < undoBatchButtons.length; ub++) {
      undoBatchButtons[ub].addEventListener("click", function () {
        var actId = this.getAttribute("data-id");
        var found = history.find(function (h) { return h.id === actId; });
        if (found && found.snapshot && OfficeTools.ExcelEditAdapter) {
          showLoading(true, "Đang hoàn tác toàn bộ gói công thức...");
          OfficeTools.ExcelEditAdapter.restoreFormulaBatch(found.snapshot).then(function (res) {
            if (!res || res.success !== true) throw new Error((res && (res.error || res.message)) || "Excel chưa hoàn tác.");
            showLoading(false);
            showToast(res.message || "Đã hoàn tác gói công thức.", "success");
          }).catch(function (err) {
            showLoading(false);
            showToast("Lỗi hoàn tác gói: " + err.message, "error");
          });
        }
      });
    }
  }

  function formatActionTypeName(type, action) {
    switch (type) {
      case "insert_formatted_word": return "Chèn vào Word có định dạng";
      case "rebuild_formatted_document": return "🏛️ Dựng lại văn bản chuẩn OpenXML (Nghị định 30)";
      case "edit_document_content": return "✏️ Chỉnh sửa nội dung văn bản";
      case "replaceDocument": return "📄 Đồng bộ toàn bộ tài liệu Word";
      case "replaceSelection": return "✍️ Thay thế vùng chọn";
      case "insertAfterSelection": return "➕ Chèn sau con trỏ";
      case "replaceExactMatch": return "🔍 Tìm & Thay thế";
      case "formatSelection": return "🎨 Định dạng văn bản";
      case "standardizeFormatting": return "📐 Đồng bộ định dạng chuẩn";
      case "updateExcelRange": return "📊 Cập nhật bảng tính";
      case "writeFormulaPlan": return "⚡ Điền công thức (R1C1)";
      case "insertExcelColumn": return "📑 Chèn cột tính toán mới";
      case "setDataValidation":
        if (action && (action.validationType === "none" || (!action.source && !action.formula1 && action.prompt))) {
          return "💡 Hộp thoại gợi ý nhập liệu (Input Message)";
        }
        if (action && action.validationType && action.validationType !== "list") {
          return "🔒 Thiết lập ràng buộc ô (" + action.validationType + ")";
        }
        return "📋 Thiết lập danh sách chọn (Dropdown)";
      case "batchFormulaPackage": return "📦 Gói công thức tự động";
      case "insertProcessDiagram":
        if (action && (action.mermaidCode || action.mermaid)) {
          return "📊 Sơ đồ phân vai Mermaid (Vector/PNG)";
        }
        return "📊 Sơ đồ quy trình (SmartArt HTML)";
      case "insertMermaidDiagram": return "📊 Sơ đồ phân vai Mermaid (Vector/PNG)";
      case "insertImage": return "🖼️ Chèn hình ảnh";
      default: return "⚡ " + type;
    }
  }

  function renderDiffCard(action, onToggleSkip) {
    var card = document.createElement("div");
    card.className = "action-diff-card";
    card.actionData = action;

    var header = document.createElement("div");
    header.className = "diff-card-header";

    var typeBadge = document.createElement("span");
    typeBadge.className = "diff-type-badge";
    typeBadge.innerHTML = escapeHtml(formatActionTypeName(action.type, action));
    header.appendChild(typeBadge);

    // Checkbox bỏ qua/áp dụng cho từng diff
    var cbLabel = document.createElement("label");
    cbLabel.className = "diff-checkbox-label";
    var checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.checked = true;
    cbLabel.appendChild(checkbox);
    var cbText = document.createElement("span");
    cbText.innerText = "Áp dụng";
    cbLabel.appendChild(cbText);
    header.appendChild(cbLabel);

    card.appendChild(header);

    checkbox.addEventListener("change", function () {
      action.skipped = !checkbox.checked;
      if (action.skipped) {
        card.classList.add("diff-skipped");
        cbText.innerText = "Bỏ qua";
      } else {
        card.classList.remove("diff-skipped");
        cbText.innerText = "Áp dụng";
      }
      if (typeof onToggleSkip === "function") {
        onToggleSkip(action, !action.skipped);
      }
    });

    if (action.targetAddress || action.sheetName) {
      var targetBadge = document.createElement("div");
      targetBadge.className = "diff-formula-target";
      targetBadge.innerText = "📍 " + (action.sheetName ? (action.sheetName + "!") : "") + (action.targetAddress || ("Chèn sau cột " + (action.insertAfterColumn || "cuối")));
      card.appendChild(targetBadge);
    }

    if (action.reason) {
      var reasonDiv = document.createElement("div");
      reasonDiv.className = "diff-reason";
      reasonDiv.innerHTML = "<strong>Mục đích:</strong> " + escapeHtml(action.reason);
      card.appendChild(reasonDiv);
    }

    if (action.type === "writeFormulaPlan") {
      if (action.oldFormula) {
        var oldFLabel = document.createElement("div");
        oldFLabel.className = "diff-label-old";
        oldFLabel.innerText = "CÔNG THỨC / GIÁ TRỊ CŨ:";
        card.appendChild(oldFLabel);

        var oldFBox = document.createElement("div");
        oldFBox.className = "diff-box-old";
        oldFBox.innerText = action.oldFormula;
        card.appendChild(oldFBox);
      }

      var newFLabel = document.createElement("div");
      newFLabel.className = "diff-label-new";
      newFLabel.innerText = "CÔNG THỨC MỚI (R1C1):";
      card.appendChild(newFLabel);

      var newFBox = document.createElement("div");
      newFBox.className = "diff-box-new";
      newFBox.innerText = action.formulasR1C1 + (action.newFormula ? "  (" + action.newFormula + ")" : "");
      card.appendChild(newFBox);
    } else if (action.type === "insertExcelColumn") {
      var colInfoLabel = document.createElement("div");
      colInfoLabel.className = "diff-label-new";
      colInfoLabel.innerText = "CỘT MỚI: '" + (action.header || "Cột tính toán") + "' (Sau cột " + (action.insertAfterColumn || "hiện tại") + ")";
      card.appendChild(colInfoLabel);

      if (action.formulasR1C1) {
        var colFBox = document.createElement("div");
        colFBox.className = "diff-box-new";
        colFBox.innerText = "Công thức R1C1: " + action.formulasR1C1;
        card.appendChild(colFBox);
      }
    } else if (action.type === "replaceExactMatch") {
      var oldLabel = document.createElement("div");
      oldLabel.className = "diff-label-old";
      oldLabel.innerText = "ĐOẠN CŨ TRONG VĂN BẢN (SẼ ĐƯỢC THAY THẾ):";
      card.appendChild(oldLabel);

      var oldBox = document.createElement("div");
      oldBox.className = "diff-box-old";
      oldBox.innerText = action.findText;
      card.appendChild(oldBox);

      var newLabel = document.createElement("div");
      newLabel.className = "diff-label-new";
      newLabel.innerText = "NỘI DUNG SỬA LẠI:";
      card.appendChild(newLabel);

      var newBox = document.createElement("div");
      newBox.className = "diff-box-new";
      newBox.innerText = action.replaceText;
      card.appendChild(newBox);
    } else if (action.type === "rebuild_formatted_document" || action.type === "insert_formatted_word") {
      var rebuildLabel = document.createElement("div");
      rebuildLabel.className = "diff-label-new";
      var blockCount = Array.isArray(action.blocks) ? action.blocks.length : (action.text ? 1 : 0);
      rebuildLabel.innerText = (action.type === "insert_formatted_word" ? "CHÈN OPENXML" : "DỰNG OPENXML") +
        " (" + blockCount + " khối)";
      card.appendChild(rebuildLabel);

      var rebuildBox = document.createElement("div");
      rebuildBox.className = "diff-box-new";
      if (Array.isArray(action.blocks)) {
        rebuildBox.innerText = action.blocks.map(function (b, idx) {
          var desc = b.type || "block";
          var info = b.title || b.text || b.agency || b.label || b.signerTitle || "";
          if (info) desc += ": " + info;
          return (idx + 1) + ". [" + desc + "]";
        }).join("\n");
      } else {
        rebuildBox.innerText = action.text || "Dựng lại toàn bộ văn bản chuẩn A4 OpenXML.";
      }
      card.appendChild(rebuildBox);
    } else if (action.type === "edit_document_content") {
      if (action.findText) {
        var oldLbl = document.createElement("div");
        oldLbl.className = "diff-label-old";
        oldLbl.innerText = "CỤM TỪ CẦN SỬA:";
        card.appendChild(oldLbl);
        var oldB = document.createElement("div");
        oldB.className = "diff-box-old";
        oldB.innerText = action.findText;
        card.appendChild(oldB);
      }
      var newLbl = document.createElement("div");
      newLbl.className = "diff-label-new";
      newLbl.innerText = action.findText ? "NỘI DUNG MỚI THAY THẾ:" : "NỘI DUNG SỬA ĐỔI:";
      card.appendChild(newLbl);
      var newB = document.createElement("div");
      newB.className = "diff-box-new";
      newB.innerText = action.replaceText || action.newText || action.text || "";
      card.appendChild(newB);
    } else if (action.type === "replaceDocument" || action.type === "replaceSelection") {
      if (action.oldText && String(action.oldText).trim()) {
        var oldLabelSel = document.createElement("div");
        oldLabelSel.className = "diff-label-old";
        oldLabelSel.innerText = action.type === "replaceDocument"
          ? "NỘI DUNG HIỆN TẠI TRONG TÀI LIỆU (SẼ ĐƯỢC ĐỒNG BỘ LẠI):"
          : "ĐOẠN ĐANG CHỌN TRONG TÀI LIỆU (SẼ BỊ THAY THẾ):";
        card.appendChild(oldLabelSel);

        var oldBoxSel = document.createElement("div");
        oldBoxSel.className = "diff-box-old";
        oldBoxSel.innerText = action.oldText;
        card.appendChild(oldBoxSel);
      }

      var newLabelSel = document.createElement("div");
      newLabelSel.className = "diff-label-new";
      newLabelSel.innerText = action.type === "replaceDocument"
        ? "TOÀN BỘ NỘI DUNG MỚI ĐỀ XUẤT:"
        : "NỘI DUNG MỚI ĐỀ XUẤT:";
      card.appendChild(newLabelSel);

      var newBoxSel = document.createElement("div");
      newBoxSel.className = "diff-box-new";
      newBoxSel.innerText = action.newText || action.text || action.content || (action.html ? "(Nội dung HTML định dạng phong phú)" : "");
      card.appendChild(newBoxSel);
    } else if (action.type === "insertAfterSelection") {
      var newLabelIns = document.createElement("div");
      newLabelIns.className = "diff-label-new";
      newLabelIns.innerText = "NỘI DUNG CHÈN THÊM TẠI CON TRỎ:";
      card.appendChild(newLabelIns);

      var newBoxIns = document.createElement("div");
      newBoxIns.className = "diff-box-new";
      newBoxIns.innerText = action.text || action.newText || action.content || (action.html ? "(Nội dung HTML định dạng phong phú)" : "");
      card.appendChild(newBoxIns);
    } else if (action.type === "updateExcelRange") {
      var gridInfo = document.createElement("div");
      gridInfo.className = "diff-label-new";
      gridInfo.innerText = "BẢNG DỮ LIỆU MỚI: " + action.values.length + " DÒNG × " + (action.values[0] ? action.values[0].length : 0) + " CỘT";
      card.appendChild(gridInfo);

      var sampleBox = document.createElement("div");
      sampleBox.className = "diff-box-new";
      var previewLines = [];
      for (var r = 0; r < Math.min(action.values.length, 3); r++) {
        previewLines.push(action.values[r].join("  |  "));
      }
      if (action.values.length > 3) previewLines.push("... (và " + (action.values.length - 3) + " dòng tiếp theo)");
      sampleBox.innerText = previewLines.join("\n");
      card.appendChild(sampleBox);
    } else if (action.type === "setDataValidation") {
      var dvTypeLabel = document.createElement("div");
      dvTypeLabel.className = "diff-label-new";
      var vTypeName = "";
      if (action.validationType === "none" || (!action.source && !action.formula1 && action.prompt)) {
        vTypeName = "HỘP THOẠI GỢI Ý NHẬP LIỆU (INPUT MESSAGE)";
      } else if (action.validationType === "list") {
        vTypeName = "DANH SÁCH CHỌN (DROPDOWN)";
      } else {
        vTypeName = "RÀNG BUỘC KIỂU: " + (action.validationType || "list").toUpperCase();
      }
      dvTypeLabel.innerText = vTypeName;
      card.appendChild(dvTypeLabel);

      var dvBox = document.createElement("div");
      dvBox.className = "diff-box-new";
      var dvLines = [];
      if (action.source || action.formula1) {
        dvLines.push("• Nguồn dữ liệu / Giá trị: " + (action.source || action.formula1 || ""));
      }
      if (action.validationType && action.validationType !== "list" && action.validationType !== "none" && action.operator) {
        dvLines.push("• Điều kiện: " + action.operator + (action.formula2 ? (" (" + action.formula2 + ")") : ""));
      }
      if (action.prompt && (action.prompt.message || action.prompt.title)) {
        dvLines.push("• Hướng dẫn nhập: " + (action.prompt.title ? (action.prompt.title + " - ") : "") + (action.prompt.message || ""));
      }
      if (action.errorAlert && (action.errorAlert.message || action.errorAlert.title)) {
        dvLines.push("• Cảnh báo lỗi: [" + (action.errorAlert.style || "Stop") + "] " + (action.errorAlert.message || ""));
      }
      dvBox.innerText = dvLines.join("\n");
      card.appendChild(dvBox);
    } else if (action.type === "standardizeFormatting") {
      var stdLabel = document.createElement("div");
      stdLabel.className = "diff-label-new";
      stdLabel.innerText = "THÔNG SỐ ĐỒNG BỘ ĐỊNH DẠNG (" + (action.host || currentHost).toUpperCase() + "):";
      card.appendChild(stdLabel);

      var stdBox = document.createElement("div");
      stdBox.className = "diff-box-new";
      var stdLines = [];
      stdLines.push("• Font chữ: " + (action.fontName || "Chuẩn tự động (Times New Roman / Aptos)"));
      if (String(action.host || currentHost).toLowerCase() === "word") {
        stdLines.push("• Phân cấp Heading & cỡ chữ: Title 16pt bold, H1 14pt bold, H2 13pt bold, H3 13pt italic, Thường 13pt");
        stdLines.push("• Giãn dòng & căn lề: 1.25 (18pt), cách đoạn 6pt, căn đều hai bên (Justified)");
        stdLines.push("• Làm sạch: Loại bỏ khoảng trắng kép thừa và khoảng trắng đầu/cuối đoạn");
        stdLines.push("• Bảng biểu: Căn giữa trang và tự động căn đều các cột vừa trang");
      } else {
        stdLines.push("• Dòng tiêu đề: Cỡ chữ 11pt đậm, nền xám nhạt (#F2F4F7), căn giữa");
        stdLines.push("• Dữ liệu: Cỡ chữ 11pt, xóa khoảng trắng thừa ở các ô");
        stdLines.push("• Khung viền: Tự động kẻ viền mỏng (#D0D5DD) toàn bộ bảng");
        stdLines.push("• Co giãn: Tự động căn chỉnh độ rộng cột và chiều cao dòng vừa vặn");
      }
      stdBox.innerText = stdLines.join("\n");
      card.appendChild(stdBox);
    } else if (action.type === "insertImage") {
      var imgLabel = document.createElement("div");
      imgLabel.className = "diff-label-new";
      imgLabel.innerText = "HÌNH ẢNH CHÈN VÀO WORD:";
      card.appendChild(imgLabel);

      if (action.title) {
        var imgTitle = document.createElement("div");
        imgTitle.style.cssText = "font-size: 12px; font-weight: 700; color: #60a5fa; margin-bottom: 6px;";
        imgTitle.innerText = "🖼️ " + action.title;
        card.appendChild(imgTitle);
      }

      var imgBox = document.createElement("div");
      imgBox.className = "diff-mermaid-preview";
      var imgEl = document.createElement("img");
      var rawImgSrc = action.imageBase64 || action.image || "";
      imgEl.src = rawImgSrc.indexOf("data:") === 0 ? rawImgSrc : ("data:image/png;base64," + rawImgSrc);
      imgEl.style.cssText = "max-width: 100%; height: auto; border-radius: 4px; display: block; margin: 0 auto; cursor: zoom-in;";
      imgEl.onclick = function () { openLightbox(imgEl.src, action.title || "Hình ảnh", "image/png"); };
      imgBox.appendChild(imgEl);
      card.appendChild(imgBox);
    } else if (action.type === "insertMermaidDiagram" || (action.type === "insertProcessDiagram" && (action.orientation === "swimlane" || (action.lanes && action.lanes.length > 0) || action.mermaidCode || action.mermaid))) {
      var mermaidCode = action.mermaidCode || action.mermaid || action.code;
      var isSwimlane = (action.orientation === "swimlane") || (action.lanes && action.lanes.length > 0) || (action.title && action.title.toLowerCase().indexOf("xe") !== -1) || (mermaidCode && mermaidCode.indexOf("subgraph") !== -1);

      var mLabel = document.createElement("div");
      mLabel.className = "diff-label-new";
      mLabel.innerText = isSwimlane ? "SƠ ĐỒ PHÂN VAI LÀN BƠI INFOGRAPHIC (CHÈN WORD DẠNG ẢNH ĐỘ NÉT CAO):" : "SƠ ĐỒ QUY TRÌNH MERMAID (VECTOR/PNG CHÈN WORD):";
      card.appendChild(mLabel);

      if (action.title) {
        var mTitleBox = document.createElement("div");
        mTitleBox.style.cssText = "font-size: 12px; font-weight: 700; color: #60a5fa; margin-bottom: 6px; text-transform: uppercase;";
        mTitleBox.innerText = "📌 " + action.title;
        card.appendChild(mTitleBox);
      }

      var mPreviewBox = document.createElement("div");
      mPreviewBox.className = "diff-mermaid-preview";
      mPreviewBox.innerHTML = "<div style='padding: 16px; font-size: 12px; color: #64748b;'>⏳ Đang vẽ và kết xuất sơ đồ trực quan...</div>";
      card.appendChild(mPreviewBox);

      var mToolbar = document.createElement("div");
      mToolbar.className = "diff-mermaid-toolbar";
      mToolbar.style.cssText = "display: flex; justify-content: flex-end; gap: 6px; margin-bottom: 8px;";

      var btnZoomDiag = document.createElement("button");
      btnZoomDiag.className = "btn-sm btn-outline";
      btnZoomDiag.innerText = "🔍 Phóng to";
      btnZoomDiag.style.display = "none";
      mToolbar.appendChild(btnZoomDiag);

      var btnCodeToggle = document.createElement("button");
      btnCodeToggle.className = "btn-sm btn-outline";
      btnCodeToggle.innerText = "📋 Xem mã Mermaid";
      mToolbar.appendChild(btnCodeToggle);

      var mCodePre = document.createElement("pre");
      mCodePre.className = "chat-code";
      mCodePre.style.display = "none";
      if (mermaidCode) {
        mCodePre.innerHTML = "<code>" + escapeHtml(mermaidCode) + "</code>";
      }

      btnCodeToggle.addEventListener("click", function () {
        var isH = mCodePre.style.display === "none";
        mCodePre.style.display = isH ? "block" : "none";
        btnCodeToggle.innerText = isH ? "🙈 Ẩn mã" : "📋 Xem mã Mermaid";
      });

      card.appendChild(mToolbar);
      card.appendChild(mCodePre);

      if (isSwimlane && OfficeTools.WordEditAdapter && typeof OfficeTools.WordEditAdapter.buildSwimlaneInfographicSvg === "function") {
        btnCodeToggle.style.display = "none";
        var infographicSvg = OfficeTools.WordEditAdapter.buildSwimlaneInfographicSvg(action);
        svgToPngBase64(infographicSvg, 2, function (pngErr, pngData) {
          mPreviewBox.innerHTML = "";
          if (!pngErr && pngData) {
            action._renderedPngBase64 = pngData;
            var dImg = document.createElement("img");
            dImg.src = pngData;
            dImg.style.cssText = "max-width: 100%; height: auto; border-radius: 4px; display: block; margin: 0 auto; cursor: zoom-in;";
            dImg.title = "Bấm để phóng to sơ đồ toàn màn hình";
            dImg.onclick = function () {
              openLightbox(pngData, action.title || "Sơ đồ phân vai Infographic", "image/png");
            };
            mPreviewBox.appendChild(dImg);
            btnZoomDiag.style.display = "inline-block";
            btnZoomDiag.onclick = function () {
              openLightbox(pngData, action.title || "Sơ đồ phân vai Infographic", "image/png");
            };
          } else {
            var failBox = document.createElement("div");
            failBox.style.cssText = "color: #ef4444; font-size: 12px; padding: 10px;";
            failBox.textContent = "⚠️ Không thể tạo hình ảnh xem trước cho sơ đồ.";
            mPreviewBox.appendChild(failBox);
          }
        });
      } else {
        var uniqueMermaidId = "diff_mermaid_" + Math.random().toString(36).replace(/[^a-z0-9]/g, "") + "_" + Date.now();
        renderMermaidToSvg(mermaidCode, uniqueMermaidId, function (err, svg) {
          if (err) {
            mPreviewBox.innerHTML = "";
            var errBox = document.createElement("div");
            errBox.style.cssText = "color: #ef4444; font-size: 12px; padding: 10px;";
            errBox.textContent = "⚠️ Lỗi kết xuất sơ đồ: " + (err.message || String(err));
            mPreviewBox.appendChild(errBox);
            mCodePre.style.display = "block";
            return;
          }

          svgToPngBase64(svg, 2, function (pngErr, pngData) {
            mPreviewBox.innerHTML = "";
            if (!pngErr && pngData) {
              action._renderedPngBase64 = pngData;
              var dImg = document.createElement("img");
              dImg.src = pngData;
              dImg.style.cssText = "max-width: 100%; height: auto; border-radius: 4px; display: block; margin: 0 auto; cursor: zoom-in;";
              dImg.title = "Bấm để phóng to sơ đồ toàn màn hình";
              dImg.onclick = function () {
                openLightbox(pngData, action.title || "Sơ đồ làn bơi Mermaid", "image/png");
              };
              mPreviewBox.appendChild(dImg);
              btnZoomDiag.style.display = "inline-block";
              btnZoomDiag.onclick = function () {
                openLightbox(pngData, action.title || "Sơ đồ làn bơi Mermaid", "image/png");
              };
            } else {
              var failBox2 = document.createElement("div");
              failBox2.style.cssText = "color: #ef4444; font-size: 12px; padding: 10px;";
              failBox2.textContent = "⚠️ Không thể chuyển đổi sơ đồ sang định dạng hình ảnh an toàn.";
              mPreviewBox.appendChild(failBox2);
              mCodePre.style.display = "block";
            }
          });
        });
      }

      // Nếu có kèm các bước chi tiết dạng thẻ, hiển thị bên dưới
      if (action.steps && action.steps.length > 0) {
        var stepsHeader = document.createElement("div");
        stepsHeader.style.cssText = "font-size: 11px; font-weight: 600; color: #94a3b8; margin: 8px 0 4px 0;";
        stepsHeader.innerText = "CHI TIẾT CÁC BƯỚC NHIỆM VỤ (" + action.steps.length + " BƯỚC):";
        card.appendChild(stepsHeader);

        var pContainer = document.createElement("div");
        pContainer.className = "diff-diagram-preview";
        for (var sIdx = 0; sIdx < action.steps.length; sIdx++) {
          var sItem = action.steps[sIdx];
          var sCard = document.createElement("div");
          sCard.className = "diff-step-card";
          var sH = document.createElement("div");
          sH.className = "diff-step-header";
          sH.style.backgroundColor = sItem.badgeColor || "#2563eb";
          sH.innerHTML = "<span class='diff-step-badge'>" + escapeHtml(sItem.step || ("BƯỚC " + (sIdx + 1))) + "</span> " + escapeHtml(sItem.title || "");
          sCard.appendChild(sH);
          var sB = document.createElement("div");
          sB.className = "diff-step-body";
          var bH = "";
          if (sItem.actor) bH += "<div class='diff-step-actor'>👤 " + escapeHtml(sItem.actor) + "</div>";
          if (sItem.action) bH += "<div class='diff-step-action'>⚡ " + escapeHtml(sItem.action) + "</div>";
          if (sItem.outcome) bH += "<div class='diff-step-action'>📋 " + escapeHtml(sItem.outcome) + "</div>";
          sB.innerHTML = bH || "<div class='diff-step-action'>Thực hiện bước này</div>";
          sCard.appendChild(sB);
          pContainer.appendChild(sCard);
        }
        card.appendChild(pContainer);
      }
    } else if (action.type === "insertProcessDiagram") {
      var diagLabel = document.createElement("div");
      diagLabel.className = "diff-label-new";
      var stepCount = (action.steps && action.steps.length) ? action.steps.length : 0;
      var flowMode = (action.orientation === "horizontal") ? "BỐ CỤC NGANG" : "BỐ CỤC DỌC";
      diagLabel.innerText = "SƠ ĐỒ QUY TRÌNH HTML (" + flowMode + " - " + stepCount + " BƯỚC):";
      card.appendChild(diagLabel);

      if (action.title) {
        var diagTitleBox = document.createElement("div");
        diagTitleBox.style.cssText = "font-size: 12px; font-weight: 700; color: #60a5fa; margin-bottom: 6px; text-transform: uppercase;";
        diagTitleBox.innerText = "📌 " + action.title;
        card.appendChild(diagTitleBox);
      }

      var previewContainer = document.createElement("div");
      previewContainer.className = "diff-diagram-preview";

      if (action.steps && action.steps.length > 0) {
        for (var s = 0; s < action.steps.length; s++) {
          var stepItem = action.steps[s];
          var stepCard = document.createElement("div");
          stepCard.className = "diff-step-card";

          var sHeader = document.createElement("div");
          sHeader.className = "diff-step-header";
          var headerColor = stepItem.badgeColor || "#2563eb";
          sHeader.style.backgroundColor = headerColor;
          sHeader.innerHTML = "<span class='diff-step-badge'>" + escapeHtml(stepItem.step || ("BƯỚC " + (s + 1))) + "</span> " + escapeHtml(stepItem.title || "");
          stepCard.appendChild(sHeader);

          var sBody = document.createElement("div");
          sBody.className = "diff-step-body";
          var bodyHtml = "";
          if (stepItem.actor) {
            bodyHtml += "<div class='diff-step-actor'>👤 " + escapeHtml(stepItem.actor) + "</div>";
          }
          if (stepItem.action) {
            bodyHtml += "<div class='diff-step-action'>⚡ " + escapeHtml(stepItem.action) + "</div>";
          }
          if (stepItem.outcome) {
            bodyHtml += "<div class='diff-step-action'>📋 " + escapeHtml(stepItem.outcome) + "</div>";
          }
          sBody.innerHTML = bodyHtml || "<div class='diff-step-action'>Thực hiện bước này</div>";
          stepCard.appendChild(sBody);

          previewContainer.appendChild(stepCard);

          if (s < action.steps.length - 1) {
            var arrowEl = document.createElement("div");
            arrowEl.className = "diff-step-arrow";
            arrowEl.innerText = (action.orientation === "horizontal") ? "➔" : "▼";
            previewContainer.appendChild(arrowEl);
          }
        }
      } else if (action.html) {
        var htmlBox = document.createElement("div");
        htmlBox.className = "diff-box-new";
        htmlBox.innerText = "Sơ đồ khối HTML tùy chỉnh định dạng sẵn";
        previewContainer.appendChild(htmlBox);
      }

      card.appendChild(previewContainer);
    }

    var footer = document.createElement("div");
    footer.className = "diff-card-footer";

    var btnApply = document.createElement("button");
    btnApply.className = "btn-apply-action";
    if (action.type === "insertMermaidDiagram" || (action.type === "insertProcessDiagram" && (action.mermaidCode || action.mermaid))) {
      btnApply.innerHTML = "✓ Chèn ảnh sơ đồ vào Word";
    } else if (action.type === "insertImage") {
      btnApply.innerHTML = "✓ Chèn hình ảnh vào Word";
    } else {
      btnApply.innerHTML = "✓ Áp dụng riêng mục này";
    }

    var btnDismiss = document.createElement("button");
    btnDismiss.className = "btn-dismiss-action";
    btnDismiss.innerText = "✕ Bỏ qua";

    footer.appendChild(btnApply);
    footer.appendChild(btnDismiss);
    card.appendChild(footer);

    btnDismiss.addEventListener("click", function () {
      checkbox.checked = false;
      action.skipped = true;
      card.classList.add("diff-skipped");
      cbText.innerText = "Bỏ qua";
      footer.innerHTML = "<span class='diff-dismissed-badge'>🚫 Đã bỏ qua đề xuất này</span>";
      if (typeof onToggleSkip === "function") {
        onToggleSkip(action, false);
      }
    });

    btnApply.addEventListener("click", function () {
      btnApply.disabled = true;
      btnApply.innerText = "⏳ Đang ghi...";
      executeDocumentAction(action, card, footer);
    });

    return { card: card, footer: footer, checkbox: checkbox };
  }

  function executeDocumentAction(action, card, footer, onComplete) {
    var promise = null;

    if (currentHost === "Excel") {
      if (!OfficeTools.ExcelEditAdapter) {
        showToast("Lỗi: ExcelEditAdapter chưa được tải.", "error");
        resetFooter(footer, action);
        if (typeof onComplete === "function") onComplete();
        return;
      }

      if (action.type === "standardizeFormatting") {
        promise = OfficeTools.ExcelEditAdapter.applyStandardFormatExcel(action);
      } else if (action.type === "updateExcelRange") {
        promise = OfficeTools.ExcelEditAdapter.applyUpdateExcelRange(action.values, action.fingerprint || null, action.preserveFormulas, {
          targetAddress: action.targetAddress || action.rangeAddress || null,
          sheetName: action.sheetName || null,
          excelWriteId: action.excelWriteId || null
        });
      } else if (action.type === "writeFormulaPlan" || action.type === "insertExcelColumn" || action.type === "setDataValidation") {
        // Chạy Preflight an toàn trước khi áp dụng riêng lẻ
        showLoading(true, "Đang kiểm tra an toàn sheet & fingerprint...");
        promise = OfficeTools.ExcelEditAdapter.preflightFormulaBatch([action]).then(function () {
          return OfficeTools.ExcelEditAdapter.applyFormulaBatch([action]);
        }).then(function (batchRes) {
          showLoading(false);
          if (batchRes.warnings && batchRes.warnings.length) {
            batchRes.warnings.forEach(function (w) { showToast(w, "warning"); });
          }
          return batchRes;
        }).catch(function (err) {
          showLoading(false);
          throw err;
        });
      } else if (action.type === "insertProcessDiagram" || action.type === "insertMermaidDiagram" || action.type === "insertImage") {
        showToast("Sơ đồ và hình ảnh được tối ưu để chèn vào Word. Hãy mở Word để áp dụng.", "warning");
        resetFooter(footer, action);
        if (typeof onComplete === "function") onComplete();
        return;
      } else {
        showToast("Hành động này chỉ áp dụng trong Word.", "warning");
        resetFooter(footer, action);
        if (typeof onComplete === "function") onComplete();
        return;
      }
    } else {
      // Word host
      if (!OfficeTools.WordEditAdapter) {
        showToast("Lỗi: WordEditAdapter chưa được tải.", "error");
        resetFooter(footer, action);
        if (typeof onComplete === "function") onComplete();
        return;
      }

      if (action.type === "insert_formatted_word") {
        promise = OfficeTools.WordEditAdapter.insertFormattedWord(action);
      } else if (action.type === "rebuild_formatted_document") {
        if (action.base64) {
          promise = OfficeTools.WordEditAdapter.applyRebuildFormattedDocument(action.base64, action.options);
        } else if (Array.isArray(action.blocks) || action.text) {
          footer.innerHTML = "<span style='color: #2563eb;'>⏳ Đang dựng OpenXML chuẩn thể thức A4 từ server...</span>";
          promise = new Promise(function (resolve, reject) {
            requestJson("/api/render-docx", { blocks: action.blocks, text: action.text, options: action.options }, function (res) {
              if (res && res.base64) {
                action.base64 = res.base64;
                OfficeTools.WordEditAdapter.applyRebuildFormattedDocument(res.base64, action.options).then(resolve).catch(reject);
              } else {
                reject(new Error("Máy chủ không trả về dữ liệu Base64 file DOCX."));
              }
            }, function (err) {
              reject(err);
            });
          });
        } else {
          showToast("Hành động rebuild_formatted_document thiếu dữ liệu blocks hoặc Base64.", "warning");
          resetFooter(footer, action);
          if (typeof onComplete === "function") onComplete();
          return;
        }
      } else if (action.type === "edit_document_content") {
        if (action.editMode === "replaceExactMatch") {
          promise = OfficeTools.WordEditAdapter.applyReplaceExactMatch(action.findText, action.replaceText, action.occurrenceIndex || 0);
        } else if (action.editMode === "insertAfterSelection") {
          promise = OfficeTools.WordEditAdapter.applyInsertAfterSelection(action.text);
        } else if (action.editMode === "replaceDocument") {
          promise = OfficeTools.WordEditAdapter.applyReplaceDocument(action.newText);
        } else {
          promise = OfficeTools.WordEditAdapter.applyReplaceSelection(action.newText || action.text);
        }
      } else if (action.type === "standardizeFormatting") {
        promise = OfficeTools.WordEditAdapter.applyStandardFormatWord(action);
      } else if (action.type === "replaceDocument") {
        var docContentToReplace = action.html || action.newText || action.text || action.content;
        if (!docContentToReplace || !String(docContentToReplace).trim()) {
          showToast("Nội dung thay thế toàn văn bản đang trống, không thể áp dụng vào Word.", "warning");
          resetFooter(footer, action);
          if (typeof onComplete === "function") onComplete(new Error("Nội dung thay thế toàn văn bản rỗng."));
          return;
        }
        promise = OfficeTools.WordEditAdapter.applyReplaceDocument(docContentToReplace);
      } else if (action.type === "replaceSelection") {
        var contentToReplace = action.html || action.newText || action.text || action.content;
        if (!contentToReplace || !String(contentToReplace).trim()) {
          showToast("Nội dung thay thế đang trống, không thể áp dụng vào Word.", "warning");
          resetFooter(footer, action);
          if (typeof onComplete === "function") onComplete(new Error("Nội dung thay thế rỗng."));
          return;
        }
        promise = OfficeTools.WordEditAdapter.applyReplaceSelection(contentToReplace);
      } else if (action.type === "insertAfterSelection") {
        var contentToInsert = action.html || action.text || action.newText || action.content;
        if (!contentToInsert || !String(contentToInsert).trim()) {
          showToast("Nội dung chèn thêm đang trống, không thể áp dụng vào Word.", "warning");
          resetFooter(footer, action);
          if (typeof onComplete === "function") onComplete(new Error("Nội dung chèn rỗng."));
          return;
        }
        promise = OfficeTools.WordEditAdapter.applyInsertAfterSelection(contentToInsert);
      } else if (action.type === "replaceExactMatch") {
        promise = OfficeTools.WordEditAdapter.applyReplaceExactMatch(action.findText, action.replaceText, action.occurrenceIndex || 0);
      } else if (action.type === "formatSelection") {
        promise = OfficeTools.WordEditAdapter.applyFormatSelection(action.format);
      } else if (action.type === "insertImage") {
        promise = OfficeTools.WordEditAdapter.applyInsertImage(action.imageBase64, { altTextTitle: action.title || "Hình ảnh" });
      } else if (action.type === "insertMermaidDiagram") {
        if (action._renderedPngBase64) {
          promise = OfficeTools.WordEditAdapter.applyInsertImage(action._renderedPngBase64, { altTextTitle: action.title || "Sơ đồ Mermaid" });
        } else {
          var mCode = action.mermaidCode || action.code;
          promise = new Promise(function (resolve, reject) {
            renderMermaidToSvg(mCode, null, function (svgErr, svg) {
              if (svgErr) return reject(svgErr);
              svgToPngBase64(svg, 2, function (pngErr, png) {
                if (pngErr) return reject(pngErr);
                action._renderedPngBase64 = png;
                OfficeTools.WordEditAdapter.applyInsertImage(png, { altTextTitle: action.title || "Sơ đồ Mermaid" }).then(resolve).catch(reject);
              });
            });
          });
        }
      } else if (action.type === "insertProcessDiagram") {
        if (action._renderedPngBase64) {
          promise = OfficeTools.WordEditAdapter.applyInsertImage(action._renderedPngBase64, { altTextTitle: action.title || "Sơ đồ quy trình" });
        } else if (action.mermaidCode || action.mermaid) {
          var mCode2 = action.mermaidCode || action.mermaid;
          promise = new Promise(function (resolve, reject) {
            renderMermaidToSvg(mCode2, null, function (svgErr, svg) {
              if (svgErr) {
                return OfficeTools.WordEditAdapter.applyInsertProcessDiagram(action).then(resolve).catch(reject);
              }
              svgToPngBase64(svg, 2, function (pngErr, png) {
                if (pngErr || !png) {
                  return OfficeTools.WordEditAdapter.applyInsertProcessDiagram(action).then(resolve).catch(reject);
                }
                action._renderedPngBase64 = png;
                OfficeTools.WordEditAdapter.applyInsertImage(png, { altTextTitle: action.title || "Sơ đồ quy trình" }).then(resolve).catch(reject);
              });
            });
          });
        } else {
          promise = OfficeTools.WordEditAdapter.applyInsertProcessDiagram(action);
        }
      } else {
        showToast("Hành động không hỗ trợ trong Word.", "warning");
        resetFooter(footer, action);
        if (typeof onComplete === "function") onComplete();
        return;
      }
    }

    if (promise) {
      promise.then(function (result) {
        if (result && result.success === false) throw new Error(result.error || result.message || "Office chưa áp dụng thao tác.");
        recordActionHistory(action, result);
        footer.innerHTML = "<span class='diff-applied-badge'>✅ Đã áp dụng thành công vào " + (currentHost === "Excel" ? "Excel" : "Word") + "</span> " +
          "<button class='btn-reapply-action' style='background: none; border: 1px solid #10b981; color: #10b981; border-radius: 4px; padding: 2px 8px; font-size: 11px; cursor: pointer; margin-left: 6px;'>🔄 Ghi lại</button>";
        var btnReapply = footer.querySelector(".btn-reapply-action");
        if (btnReapply) {
          btnReapply.addEventListener("click", function () {
            btnReapply.disabled = true;
            btnReapply.innerText = "⏳ Đang ghi...";
            executeDocumentAction(action, card, footer, onComplete);
          });
        }
        if (result && result.wordUndoId && OfficeTools.WordEditAdapter && OfficeTools.WordEditAdapter.undoLastDocumentReplace) {
          var undoWord = document.createElement("button");
          undoWord.className = "btn-sm btn-outline";
          undoWord.textContent = "Hoàn tác lần ghi này";
          undoWord.onclick = function () {
            undoWord.disabled = true;
            OfficeTools.WordEditAdapter.undoLastDocumentReplace(result.wordUndoId).then(function (undoResult) {
              if (!undoResult || undoResult.success !== true) throw new Error((undoResult && undoResult.error) || "Word chưa hoàn tác.");
              undoWord.textContent = "Đã hoàn tác";
            }).catch(function (error) {
              undoWord.disabled = false;
              showToast(error.message, "error");
            });
          };
          footer.appendChild(undoWord);
        }
        try { showToast("Đã áp dụng thay đổi vào tài liệu!", "success"); } catch (_) {}
        if (typeof onComplete === "function") onComplete(null, result);
      }).catch(function (err) {
        console.error("Lỗi áp dụng hành động:", err);
        var errMsg = err && err.message ? err.message : String(err);
        var isCellEditError = /cell-editing mode/i.test(errMsg) || /edit mode/i.test(errMsg);
        var userNotice = isCellEditError
          ? "Excel đang ở chế độ chỉnh sửa ô (con trỏ chuột đang nhấp nháy trong ô hoặc thanh công thức). Vui lòng nhấn ENTER hoặc ESC trên bàn phím Excel, rồi bấm 'Thử lại' bên dưới."
          : errMsg;

        footer.innerHTML = "";
        var errDiv = document.createElement("div");
        errDiv.style.cssText = "color: #ef4444; font-size: 11px; margin-bottom: 6px; line-height: 1.4;";
        errDiv.innerHTML = "⚠️ <strong>Lỗi:</strong> " + escapeHtml(userNotice);
        footer.appendChild(errDiv);

        var btnRetry = document.createElement("button");
        btnRetry.className = "btn-apply-action";
        btnRetry.style.cssText = "font-size: 11px; padding: 3px 10px; margin-top: 2px;";
        btnRetry.innerHTML = "🔄 Thử lại ngay";
        btnRetry.addEventListener("click", function () {
          btnRetry.disabled = true;
          btnRetry.innerText = "⏳ Đang thử lại...";
          executeDocumentAction(action, card, footer, onComplete);
        });
        footer.appendChild(btnRetry);

        showToast(isCellEditError ? "Hãy nhấn ENTER hoặc ESC trên Excel để thoát chế độ sửa ô!" : ("Lỗi: " + errMsg), "error");
        if (typeof onComplete === "function") onComplete(err);
      });
    }
  }

  function resetFooter(footer, action) {
    footer.innerHTML = "";
    var btn = document.createElement("button");
    btn.className = "btn-apply-action";
    btn.innerHTML = "✓ Thử lại";
    btn.addEventListener("click", function () { executeDocumentAction(action, null, footer); });
    footer.appendChild(btn);
  }

  function handleTeacherFrameMessage(event) {
    if (!event || !event.data) return;
    if (event.data.type === "close-teacher-tab") {
      var btnTabChat = document.querySelector(".nav-tabs .tab-btn[data-tab='tab-chat']");
      if (btnTabChat) btnTabChat.click();
      return;
    }
    if (event.data.type === "check-word-host") {
      var isWordHost = currentHost === "Word" || (typeof Office !== "undefined" && Office.context && (Office.context.host === "Word" || (Office.HostType && Office.context.host === Office.HostType.Word)));
      if (!isWordHost && typeof Word !== "undefined" && typeof Word.run === "function") {
        try {
          isWordHost = Boolean(Office.context && Office.context.document);
        } catch (_) {
          isWordHost = false;
        }
      }
      if (event.source) {
        event.source.postMessage({
          type: "word-host-status",
          requestId: event.data.requestId || null,
          isWord: isWordHost
        }, "*");
      }
      return;
    }
    if (event.data.type === "insert-docx-to-word") {
      var reqId = event.data.requestId || null;
      var base64 = event.data.base64;
      var isSignatureOnly = Boolean(event.data.insertSignatureOnly);
      if (!base64 && !isSignatureOnly) {
        if (event.source) {
          event.source.postMessage({ type: "insert-docx-result", requestId: reqId, success: false, error: "Dữ liệu file Word bị trống." }, "*");
        }
        return;
      }
      if (typeof base64 === "string" && base64.indexOf(",") !== -1) {
        base64 = base64.split(",")[1];
      }
      var rawLoc = String(event.data.insertLocation || "end").toLowerCase();
      var insertLoc = rawLoc === "replace" ? "Replace" : (rawLoc === "start" ? "Start" : "End");
      var addPageBreak = Boolean(event.data.addPageBreak);
      var dividerType = event.data.dividerType || (addPageBreak ? "pageBreak" : "none");
      var silentToast = Boolean(event.data.silentToast);

      if (typeof window.__vstoCall === "function" && currentHost === "Word") {
        window.__vstoCall("word_insert_docx_section", {
          base64Docx: base64 || null,
          insertLocation: insertLoc,
          addPageBreak: addPageBreak,
          dividerType: dividerType,
          dayHeader: event.data.dayHeader || null,
          insertSignatureOnly: isSignatureOnly
        }).then(function (res) {
          if (!res || res.success !== true) {
            var resErr = new Error((res && res.error) || "Word chưa xác nhận đã chèn giáo án.");
            if (res && res.code) resErr.code = res.code;
            throw resErr;
          }
          if (!silentToast) {
            showToast("✓ Đã chèn giáo án thành công vào tài liệu Word!", "success");
          }
          if (event.source) {
            event.source.postMessage({
              type: "insert-docx-result",
              requestId: reqId,
              success: true,
              documentName: res.details && res.details.documentName
            }, "*");
          }
        }).catch(function (err) {
          var msg = (err && (err.message || err.error)) || "Lỗi khi chèn file vào Word.";
          var errCode = (err && err.code) || (typeof msg === "string" && msg.indexOf("Chưa có tài liệu Word") !== -1 ? "NOT_IN_WORD" : null);
          showToast("Lỗi chèn giáo án: " + msg, "error");
          if (event.source) {
            event.source.postMessage({ type: "insert-docx-result", requestId: reqId, success: false, error: msg, code: errCode }, "*");
          }
        });
      } else if (typeof Word !== "undefined" && typeof Word.run === "function") {
        Word.run(function (context) {
          var body = context.document.body;
          var locationEnum = (Word.InsertLocation && (Word.InsertLocation[insertLoc] || Word.InsertLocation[insertLoc.toLowerCase()])) || insertLoc;
          var endLoc = (Word.InsertLocation && (Word.InsertLocation.End || Word.InsertLocation.end)) || "End";

          if (isSignatureOnly) {
            try {
              body.insertParagraph("", endLoc);
              var pSignTitle = body.insertParagraph("KÍ DUYỆT CỦA TỔ CHUYÊN MÔN VÀ BAN GIÁM HIỆU", endLoc);
              pSignTitle.font.name = "Times New Roman";
              pSignTitle.font.size = 14;
              pSignTitle.font.bold = true;
              pSignTitle.alignment = "Centered";

              try {
                var signTable = body.insertTable(2, 2, endLoc, [
                  ["BAN GIÁM HIỆU KÍ", "TỔ CHUYÊN MÔN KÍ"],
                  ["", "GIÁO VIÊN"]
                ]);
                signTable.font.name = "Times New Roman";
                signTable.font.size = 14;
                signTable.font.bold = true;
                signTable.alignment = "Centered";
              } catch (_) {
                var pSignRoles = body.insertParagraph("BAN GIÁM HIỆU KÍ\t\t\t\t\t\tTỔ CHUYÊN MÔN KÍ", endLoc);
                pSignRoles.font.name = "Times New Roman";
                pSignRoles.font.size = 14;
                pSignRoles.font.bold = true;
                var pSignTeacher = body.insertParagraph("\t\t\t\t\t\t\tGIÁO VIÊN", endLoc);
                pSignTeacher.font.name = "Times New Roman";
                pSignTeacher.font.size = 14;
                pSignTeacher.font.bold = true;
              }
            } catch (_) {}
            return context.sync();
          }

          if (dividerType === "period") {
            try {
              var pSep = body.insertParagraph("---------------------------------------", endLoc);
              pSep.font.name = "Times New Roman";
              pSep.font.size = 14;
              pSep.font.color = "#475569";
              pSep.alignment = "Centered";
              body.insertParagraph("", endLoc);
            } catch (_) {}
          } else if (dividerType === "day") {
            try {
              var pDaySep = body.insertParagraph("________________________________________________________________________________", endLoc);
              pDaySep.font.name = "Times New Roman";
              pDaySep.font.size = 14;
              pDaySep.font.bold = true;
              pDaySep.font.color = "#0f172a";
              pDaySep.alignment = "Centered";
              body.insertParagraph("", endLoc);
            } catch (_) {}
          } else if (event.data.addPageBreak && insertLoc === "End") {
            try {
              var breakType = (Word.BreakType && (Word.BreakType.Page || Word.BreakType.page)) || "Page";
              body.insertBreak(breakType, endLoc);
            } catch (_) {}
          }

          if (event.data.dayHeader) {
            try {
              var pDayH = body.insertParagraph(event.data.dayHeader, endLoc);
              pDayH.font.name = "Times New Roman";
              pDayH.font.size = 14;
              pDayH.font.bold = true;
              pDayH.alignment = "Centered";
              body.insertParagraph("", endLoc);
            } catch (_) {}
          }

          var insertRange = body.insertFileFromBase64(base64, locationEnum);
          if (insertRange && insertRange.font) {
            insertRange.font.name = "Times New Roman";
            insertRange.font.size = 14;
          }
          return context.sync();
        }).then(function () {
          if (!silentToast) {
            showToast("✓ Đã chèn giáo án thành công vào tài liệu Word!", "success");
          }
          if (event.source) {
            event.source.postMessage({ type: "insert-docx-result", requestId: reqId, success: true }, "*");
          }
        }).catch(function (err) {
          var msg = (err && (err.message || err.error)) || "Lỗi khi chèn file vào Word.";
          showToast("Lỗi chèn giáo án: " + msg, "error");
          if (event.source) {
            event.source.postMessage({ type: "insert-docx-result", requestId: reqId, success: false, error: msg }, "*");
          }
        });
      } else {
        var errMsg = "Tính năng này chỉ hoạt động khi add-in đang mở trong Microsoft Word.";
        showToast(errMsg, "warning");
        if (event.source) {
          event.source.postMessage({ type: "insert-docx-result", requestId: reqId, success: false, error: errMsg }, "*");
        }
      }
    }
  }

  var vstoMermaidRenderBound = false;

  function bindVstoMermaidRenderBridge() {
    if (vstoMermaidRenderBound) return;
    if (typeof window === "undefined" || typeof window.__vstoOnEvent !== "function" || typeof window.__vstoCall !== "function") {
      return;
    }
    vstoMermaidRenderBound = true;
    window.__vstoOnEvent("mermaid_render_request", function (req, event) {
      if (!req || !req.id) return;
      var responded = false;
      function sendResolve(pngDataUrl, errMsg) {
        if (responded) return;
        responded = true;
        try {
          window.__vstoCall("resolve_mermaid_render", {
            id: req.id,
            runId: event.runId,
            pngBase64: pngDataUrl || "",
            error: errMsg || ""
          }).catch(function () {});
        } catch (_) {}
      }

      if (!req.mermaidCode) {
        sendResolve("", "Thiếu mã Mermaid để kết xuất.");
        return;
      }

      try {
        renderMermaidToSvg(req.mermaidCode, "vsto_m_" + Date.now(), function (err, svg) {
          if (err || !svg) {
            sendResolve("", (err && err.message) ? err.message : "Không thể kết xuất Mermaid sang SVG.");
            return;
          }
          try {
            svgToPngBase64(svg, 2, function (pngErr, pngDataUrl) {
              if (pngErr || !pngDataUrl) {
                sendResolve("", (pngErr && pngErr.message) ? pngErr.message : "Không thể chuyển đổi SVG sang PNG.");
                return;
              }
              sendResolve(pngDataUrl, "");
            });
          } catch (convErr) {
            sendResolve("", (convErr && convErr.message) ? convErr.message : String(convErr));
          }
        });
      } catch (renderErr) {
        sendResolve("", (renderErr && renderErr.message) ? renderErr.message : String(renderErr));
      }
    });
  }

  var vstoDocumentSyncBound = false;
  var docSwitchSeq = 0;
  var pendingTargetDocKey = "";
  var docSyncInFlight = false;

  function getActiveDocIdentityKey(info) {
    if (info && typeof info === "object") {
      if (info.documentKey) return String(info.documentKey);
      if (info.fullName) return String(info.fullName);
    }
    if (typeof Office !== "undefined" && Office.context && Office.context.document) {
      if (Office.context.document.documentKey) return String(Office.context.document.documentKey);
      if (Office.context.document.url) return String(Office.context.document.url);
    }
    return getDocumentStorageKey();
  }

  function applySyncedDocumentHistory(info, isDocumentSwitch) {
    if (info && info.host) {
      currentHost = info.host;
      updateHostBadge(currentHost);
    }
    var resolvedKey = getActiveDocIdentityKey(info);
    if (isDocumentSwitch && lastLoadedDocKey && resolvedKey === lastLoadedDocKey) {
      return;
    }
    if (isDocumentSwitch && lastLoadedDocKey && resolvedKey !== lastLoadedDocKey) {
      cleanupConfirmBoxes();
      chatAttachments = [];
      if (typeof renderChatAttachmentTray === "function") {
        renderChatAttachmentTray();
      }
    }
    lastLoadedDocKey = resolvedKey;
    loadChatHistory();
  }

  function bindVstoDocumentChangedBridge() {
    if (vstoDocumentSyncBound) return;
    if (typeof window === "undefined" || typeof window.__vstoOnEvent !== "function") return;
    vstoDocumentSyncBound = true;
    window.__vstoOnEvent("document_changed", function (info) {
      var nextKey = getActiveDocIdentityKey(info);
      if (!docSyncInFlight && nextKey && lastLoadedDocKey && nextKey === lastLoadedDocKey) {
        if (info && info.host && info.host !== currentHost) {
          currentHost = info.host;
          updateHostBadge(currentHost);
        }
        return;
      }
      var mySwitchSeq = ++docSwitchSeq;
      pendingTargetDocKey = nextKey;
      docSyncInFlight = true;
      if (typeof window.__vstoSyncDocumentContext === "function") {
        window.__vstoSyncDocumentContext(info).then(function (syncedIdentity) {
          if (mySwitchSeq !== docSwitchSeq) return;
          docSyncInFlight = false;
          pendingTargetDocKey = "";
          applySyncedDocumentHistory(syncedIdentity || info, true);
        }).catch(function () {
          if (mySwitchSeq !== docSwitchSeq) return;
          docSyncInFlight = false;
          pendingTargetDocKey = "";
          applySyncedDocumentHistory(info, true);
        });
      } else {
        docSyncInFlight = false;
        pendingTargetDocKey = "";
        applySyncedDocumentHistory(info, true);
      }
    });
  }

  function initApp() {
    var agentMode = getElement("cb-agent-mode");
    var agentAutoApply = getElement("cb-agent-auto-apply");
    if (agentMode && agentAutoApply) {
      var updateAgentAutoApply = function () { agentAutoApply.disabled = !agentMode.checked; };
      agentMode.addEventListener("change", updateAgentAutoApply);
      updateAgentAutoApply();
    }
    initMermaid();
    bindVstoMermaidRenderBridge();
    bindVstoDocumentChangedBridge();
    loadSettings(); initUIEvents(); initOcrEvents();
    if (window.OfficePresets && typeof window.__vstoCall === "function") {
      window.OfficePresets.init(function () { return String(currentHost).toLowerCase(); }, function (prompt, selection) {
        var send = getElement("btn-send-chat");
        if (send && send.disabled) throw new Error("Đợi phiên chat hiện tại kết thúc.");
        if (selection) dispatchChatQuery(prompt, [{ name: "Vùng chọn Word", textContent: selection }],
          { agentMode: false, includeContext: false });
        else dispatchChatQuery(prompt, [], { agentMode: false });
      }, function () {
        return Office.context.document.documentKey || "";
      });
    }
    window.addEventListener("message", handleTeacherFrameMessage);
    var btnClearChat = getElement("btn-clear-chat");
    if (btnClearChat) {
      btnClearChat.addEventListener("click", clearDocumentChat);
    }

    var hasVstoSync = typeof window !== "undefined" && typeof window.__vstoSyncDocumentContext === "function";
    if (!hasVstoSync) {
      lastLoadedDocKey = getActiveDocIdentityKey();
      loadChatHistory();
    }

    var btnOpenHist = getElement("btn-open-history");
    var modalHist = getElement("modal-action-history");
    var btnCloseHist = getElement("btn-close-history");
    var btnCloseHist2 = getElement("btn-close-history-2");
    var btnClearHist = getElement("btn-clear-history");

    if (btnOpenHist && modalHist) {
      btnOpenHist.addEventListener("click", function () {
        renderActionHistoryModal();
        modalHist.style.display = "flex";
      });
    }
    if (btnCloseHist && modalHist) {
      btnCloseHist.addEventListener("click", function () { modalHist.style.display = "none"; });
    }
    if (btnCloseHist2 && modalHist) {
      btnCloseHist2.addEventListener("click", function () { modalHist.style.display = "none"; });
    }
    if (btnClearHist) {
      btnClearHist.addEventListener("click", function () {
        actionHistory = [];
        renderActionHistoryModal();
        showToast("Đã xóa lịch sử thao tác!", "info");
      });
    }

    var myInitSwitch = docSwitchSeq;
    if (typeof Office !== "undefined" && Office.onReady) {
      Office.onReady(function (info) {
        if (docSwitchSeq !== myInitSwitch) return;
        currentHost = info && info.host ? info.host : currentHost;
        updateHostBadge(currentHost);
        if (typeof window !== "undefined" && typeof window.__vstoSyncDocumentContext === "function" && (!info || !info.documentKey)) {
          window.__vstoSyncDocumentContext().then(function (syncedIdentity) {
            if (docSwitchSeq !== myInitSwitch) return;
            applySyncedDocumentHistory(syncedIdentity || info, false);
          }).catch(function () {
            if (docSwitchSeq !== myInitSwitch) return;
            applySyncedDocumentHistory(info, false);
          });
        } else {
          applySyncedDocumentHistory(info, false);
        }
      });
    } else {
      updateHostBadge(currentHost);
      if (hasVstoSync) {
        window.__vstoSyncDocumentContext().then(function (syncedIdentity) {
          if (docSwitchSeq !== myInitSwitch) return;
          applySyncedDocumentHistory(syncedIdentity, false);
        }).catch(function () {
          if (docSwitchSeq !== myInitSwitch) return;
          applySyncedDocumentHistory(null, false);
        });
      }
    }
  }

  if (document.readyState === "loading") document.addEventListener("DOMContentLoaded", initApp); else initApp();
}());
