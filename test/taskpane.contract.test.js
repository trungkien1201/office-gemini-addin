const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");

const root = path.join(__dirname, "..");
const taskpane = fs.readFileSync(path.join(root, "taskpane.js"), "utf8");
const html = fs.readFileSync(path.join(root, "taskpane.html"), "utf8");

test("task pane has no hard-coded key and stores the user's local 9router settings", () => {
  assert.match(taskpane, /var sessionApiKey = ""/);
  assert.match(taskpane, /function savedPreferences\(\)/);
  assert.doesNotMatch(taskpane, /baseUrl\s*:/);
  assert.doesNotMatch(taskpane, /127\.0\.0\.1:20128/);
  assert.doesNotMatch(taskpane, /apiKey\s*:\s*["'](?:sk-|AIza)/);
  assert.doesNotMatch(html, /setting-base-url/);
  assert.doesNotMatch(taskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(taskpane, /\.(?:finally|includes)\s*\(/);
  assert.match(taskpane, /new XMLHttpRequest\(\)/);
  assert.match(taskpane, /localStorage\.removeItem\("gemini_office_config"\)/);
  assert.match(taskpane, /apiKey: sessionApiKey/);
  assert.match(taskpane, /routerModel: preferences\.routerModel/);
  assert.match(html, /id="setting-model-custom"/);
  assert.doesNotMatch(html, /setting-model-custom"[^>]*readonly/);
  assert.match(html, /id="router-models-datalist"/);
  assert.match(html, /id="btn-fetch-models"/);
  assert.match(taskpane, /fetchRouterModels/);
});

test("task pane loads native adapters and routes specialized actions through previews", () => {
  ["src/dataTools.js", "src/excelAdapter.js", "src/wordAdapter.js", "src/workbookScanner.js"].forEach(function(file) {
    assert.match(html, new RegExp("<script src=\\\"" + file.replace(".", "\\.") + "\\\""));
    assert.equal(fs.existsSync(path.join(root, file)), true);
  });
  assert.match(taskpane, /ExcelAdapter\.previewClean/);
  assert.match(taskpane, /ExcelAdapter\.previewOcr/);
  assert.match(taskpane, /ExcelAdapter\.previewAnalysis/);
  assert.match(taskpane, /WorkbookScanner\.scanWorkbook/);
  assert.match(taskpane, /runWorkbookAnalysis/);
  assert.match(html, /id="btn-analyze-workbook"/);
  assert.match(html, /id="workbook-scan-progress"/);
  assert.match(taskpane, /WordAdapter\.createAdministrativeDocument/);
  assert.match(taskpane, /\/api\/web-lookup/);
  assert.match(taskpane, /window\.confirm/);
  assert.match(taskpane, /allowOverwrite: preview\.requiresOverwrite/);
  assert.match(taskpane, /\/api\/web-lookup/);
  assert.doesNotMatch(html, /gemini-1\.5-pro/);
  assert.match(html, /id="btn-create-word-draft"/);
  assert.match(taskpane, /function showPendingWordDraft/);
  assert.match(taskpane, /function resolveThenableWithTimeout/);
  assert.match(taskpane, /15000/);
  assert.match(taskpane, /WordAdapter\.createAdministrativeDocument\(draft, \{ confirmed: true \}\)/);
  assert.match(taskpane, /formatErrorMessage/);
  assert.match(taskpane, /cell-editing mode/);
  const wordSection = taskpane.slice(taskpane.indexOf("function runWordDraft"), taskpane.indexOf("function renderWebResult"));
  assert.doesNotMatch(wordSection, /window\.confirm/);
});

test("task pane supports OCR for both Word and Excel", () => {
  assert.match(html, /id="ocr-group-title"/);
  assert.match(html, /id="btn-run-ocr"/);
  assert.match(html, /id="btn-ocr-to-excel"/);
  assert.match(html, /id="btn-ocr-to-word"/);
  assert.match(taskpane, /function insertOcrToWord/);
  assert.match(taskpane, /function insertOcrToExcel/);
  assert.match(taskpane, /function showOcrResultActions/);
});

test("task pane supports batch OCR file preview and lightbox modal", () => {
  assert.match(html, /id="ocr-active-card"/);
  assert.match(html, /id="modal-ocr-preview"/);
  assert.match(html, /id="btn-ocr-prev-file"/);
  assert.match(html, /id="btn-ocr-next-file"/);
  assert.match(taskpane, /function selectOcrFile/);
  assert.match(taskpane, /function openOcrPreviewModal/);
  assert.match(taskpane, /function removeFileAt/);
});

test("task pane supports image and file attachments in chat with preview and drag-drop", () => {
  assert.match(html, /id="chat-file-input"/);
  assert.match(html, /id="btn-chat-attach"/);
  assert.match(html, /id="btn-chat-attach-icon"/);
  assert.match(html, /id="chat-attachment-tray"/);
  assert.match(taskpane, /var chatAttachments = \[\];/);
  assert.match(taskpane, /function handleChatFiles\(/);
  assert.match(taskpane, /function renderChatAttachmentTray\(/);
  assert.match(taskpane, /chat-msg-attachments/);
  assert.match(taskpane, /openLightbox/);
});

test("task pane clearDocumentChat uses non-blocking 2-step confirmation and removes document chat keys", () => {
  assert.match(html, /id="btn-clear-chat"/);
  assert.match(taskpane, /function clearDocumentChat\(\)/);
  const clearChatCode = taskpane.slice(taskpane.indexOf("function clearDocumentChat()"), taskpane.indexOf("function appendChatBubble"));
  assert.doesNotMatch(clearChatCode, /\bconfirm\s*\(/);
  assert.match(clearChatCode, /data-confirming/);
  assert.match(clearChatCode, /office_chat_/);
});

test("task pane loads offline Mermaid.js bundle and includes Mermaid preview and rendering engine", () => {
  assert.match(html, /<script src="assets\/mermaid\.min\.js(?:\?v=[^"]+)?"/);
  assert.equal(fs.existsSync(path.join(root, "assets", "mermaid.min.js")), true);
  assert.match(taskpane, /function initMermaid/);
  assert.match(taskpane, /function renderMermaidToSvg/);
  assert.match(taskpane, /function svgToPngBase64/);
  assert.match(taskpane, /function processMermaidContainers/);
  assert.match(taskpane, /WordEditAdapter\.applyInsertImage/);
});

test("task pane enforces strict Mermaid security, output validation, and eliminates raw SVG DOM injection", () => {
  // A: taskpane.js contains no .innerHTML = svg or raw SVG assignment
  assert.doesNotMatch(taskpane, /\.innerHTML\s*=\s*(?:svg|infographicSvg|svgText)\b/);
  assert.doesNotMatch(taskpane, /\.innerHTML\s*=\s*svg;/);

  // taskpane Mermaid initialization does NOT contain securityLevel: "loose"
  assert.doesNotMatch(taskpane, /securityLevel\s*:\s*["']loose["']/);
  // securityLevel is "strict"
  assert.match(taskpane, /securityLevel\s*:\s*["']strict["']/);

  const ActionSchema = require("../src/actionSchema.js");

  // B: validateMermaidInput rejects %%{init: ...}%% and %%{config: ...}%% even without securityLevel mentioned
  const initDirective = "%%{init: {'theme': 'dark'}}%%\ngraph TD;\nA-->B;";
  const initResult = ActionSchema.validateMermaidInput(initDirective);
  assert.equal(initResult.valid, false);

  const configDirective = "%%{config: {'fontFamily': 'Arial'}}%%\ngraph TD;\nA-->B;";
  const configResult = ActionSchema.validateMermaidInput(configDirective);
  assert.equal(configResult.valid, false);

  const unsafeDirective = "%%{init: {'securityLevel': 'loose'}}%%\ngraph TD;\nA-->B;";
  const unsafeResult = ActionSchema.validateMermaidInput(unsafeDirective);
  assert.equal(unsafeResult.valid, false);

  const unsafeAction = ActionSchema.validateAction({
    type: "insertMermaidDiagram",
    title: "Test Unsafe",
    mermaidCode: unsafeDirective
  });
  assert.equal(unsafeAction, null);

  // C: simple flowchart still passes
  const safeFlowchart = "flowchart TD\n  subgraph L1 [Lái xe]\n  A[Báo hỏng] --> B[Sửa chữa]\n  end";
  const safeResult = ActionSchema.validateMermaidInput(safeFlowchart);
  assert.equal(safeResult.valid, true);

  const safeAction = ActionSchema.validateAction({
    type: "insertMermaidDiagram",
    title: "Sơ đồ luồng lái xe",
    mermaidCode: safeFlowchart
  });
  assert.ok(safeAction);
  assert.equal(safeAction.mermaidCode, safeFlowchart);

  // D: validateRenderedMermaidSvg rejects dangerous elements, handlers, and external URLs
  const scriptSvg = ActionSchema.validateRenderedMermaidSvg("<svg><script>alert(1)</script></svg>");
  assert.equal(scriptSvg.valid, false);
  assert.equal(scriptSvg.error, "MERMAID_OUTPUT_UNSAFE");

  const foreignObjectSvg = ActionSchema.validateRenderedMermaidSvg("<svg><foreignObject><div>x</div></foreignObject></svg>");
  assert.equal(foreignObjectSvg.valid, false);
  assert.equal(foreignObjectSvg.error, "MERMAID_OUTPUT_UNSAFE");

  const onloadSvg = ActionSchema.validateRenderedMermaidSvg("<svg onload=\"alert(1)\"></svg>");
  assert.equal(onloadSvg.valid, false);
  assert.equal(onloadSvg.error, "MERMAID_OUTPUT_UNSAFE");

  const javascriptSvg = ActionSchema.validateRenderedMermaidSvg("<svg><a href=\"javascript:alert(1)\">link</a></svg>");
  assert.equal(javascriptSvg.valid, false);
  assert.equal(javascriptSvg.error, "MERMAID_OUTPUT_UNSAFE");

  const externalHrefSvg = ActionSchema.validateRenderedMermaidSvg("<svg><a href=\"https://evil.example\">link</a></svg>");
  assert.equal(externalHrefSvg.valid, false);
  assert.equal(externalHrefSvg.error, "MERMAID_OUTPUT_UNSAFE");

  const externalCssUrlSvg = ActionSchema.validateRenderedMermaidSvg("<svg><rect style=\"fill: url(https://evil.example/x);\" /></svg>");
  assert.equal(externalCssUrlSvg.valid, false);
  assert.equal(externalCssUrlSvg.error, "MERMAID_OUTPUT_UNSAFE");

  // E: internal SVG references remain valid
  const internalHrefSvg = ActionSchema.validateRenderedMermaidSvg("<svg><use href=\"#node1\" xlink:href=\"#node1\" /></svg>");
  assert.equal(internalHrefSvg.valid, true);

  const internalMarkerSvg = ActionSchema.validateRenderedMermaidSvg("<svg><path style=\"marker-end: url(#arrowhead);\" /></svg>");
  assert.equal(internalMarkerSvg.valid, true);

  // F: oversized Mermaid source rejected
  const oversizedSource = "flowchart TD\n" + "A-->B\n".repeat(5000);
  const oversizedInputResult = ActionSchema.validateMermaidInput(oversizedSource);
  assert.equal(oversizedInputResult.valid, false);
  assert.match(oversizedInputResult.error, /vượt quá kích thước cho phép/i);

  // G: oversized SVG output rejected
  const oversizedSvg = "<svg>" + "x".repeat(500001) + "</svg>";
  const oversizedSvgResult = ActionSchema.validateRenderedMermaidSvg(oversizedSvg);
  assert.equal(oversizedSvgResult.valid, false);
  assert.equal(oversizedSvgResult.error, "MERMAID_OUTPUT_TOO_LARGE");
});

test("task pane has tab-teacher on the same level as tab-chat in navigation", () => {
  assert.match(html, /<button class="tab-btn" data-tab="tab-chat">💬 Chat<\/button>/);
  assert.match(html, /<button class="tab-btn" data-tab="tab-teacher">/);
  assert.match(html, /id="tab-teacher"/);
  assert.match(html, /id="teacher-frame"/);
  assert.match(html, /switchToTeacherTab/);
});

test("teacher workspace Soan Giao An AI contract and Office 2019 engine compatibility", () => {
  const teacherJs = fs.readFileSync(path.join(root, "teacher", "teacher.js"), "utf8");
  const teacherHtml = fs.readFileSync(path.join(root, "teacher", "index.html"), "utf8");

  // No incompatible optional chaining or nullish coalescing in teacher.js (IE / Edge legacy compatibility)
  assert.doesNotMatch(teacherJs, /\?\./);
  assert.doesNotMatch(teacherJs, /\?\?/);

  // 5 main tabs exist
  assert.match(teacherHtml, /data-tab="tab-sgk"/);
  assert.match(teacherHtml, /data-tab="tab-templates"/);
  assert.match(teacherHtml, /data-tab="tab-schedule"/);
  assert.match(teacherHtml, /data-tab="tab-generate"/);
  assert.match(teacherHtml, /data-tab="tab-preview"/);

  // Modals exist
  assert.match(teacherHtml, /id="modal-upload-sgk"/);
  assert.match(teacherHtml, /id="modal-upload-template"/);
  assert.match(teacherHtml, /id="modal-add-book-series"/);

  // Schedule dropzone & file input exist
  assert.match(teacherHtml, /id="input-schedule-file"/);
  assert.match(teacherHtml, /id="schedule-dropzone"/);

  // Critical interactive buttons are wired in teacher.js
  assert.match(teacherJs, /btn-back-to-addin/);
  assert.match(teacherJs, /btn-open-upload-sgk/);
  assert.match(teacherJs, /btn-add-book-series/);
  assert.match(teacherJs, /btn-open-upload-template/);
  assert.match(teacherJs, /getTextbookStatusPresentation/);
});

test("teacher.js defines and wires loadSchedule refresh helper contract", () => {
  const teacherJs = fs.readFileSync(path.join(root, "teacher", "teacher.js"), "utf8");

  // Function definition contract
  assert.match(teacherJs, /async function loadSchedule\s*\(\s*scheduleId\s*\)\s*\{/);
  assert.match(teacherJs, /apiCall\(\s*["']\/api\/teacher\/schedules\/["']\s*\+\s*scheduleId\s*\)/);
  assert.match(teacherJs, /TeacherState\.activeScheduleId\s*=\s*full\.schedule\.id;/);
  assert.match(teacherJs, /TeacherState\.activeSchedule\s*=\s*full\.schedule;/);
  assert.match(teacherJs, /showScheduleInfo\s*\(\s*full\.schedule\s*\);/);
  assert.match(teacherJs, /await refreshScheduleAvailability\s*\(\s*full\.schedule\.id\s*\);/);
  assert.match(teacherJs, /renderSchedulePreview\s*\(\s*full\.schedule\s*\);/);
  assert.match(teacherJs, /return full\.schedule;/);

  // loadSchedules reuses loadSchedule
  assert.match(teacherJs, /await loadSchedule\s*\(\s*latest\.id\s*\);/);

  // Call sites audit - loadSchedule is called across critical flows
  const awaitCalls = teacherJs.match(/await\s+loadSchedule\s*\(/g) || [];
  assert.equal(awaitCalls.length, 6, "Expected exactly 6 await loadSchedule call sites");

  // Module exports contract
  assert.match(teacherJs, /loadSchedule\s*,/);
  assert.match(teacherJs, /loadSchedules\s*/);
});

test("teacher workspace supports direct Word insertion contract", () => {
  const teacherJs = fs.readFileSync(path.join(root, "teacher", "teacher.js"), "utf8");
  const teacherHtml = fs.readFileSync(path.join(root, "teacher", "index.html"), "utf8");
  const taskpaneJs = fs.readFileSync(path.join(root, "taskpane.js"), "utf8");

  // Taskpane handles insert-docx-to-word message
  assert.match(taskpaneJs, /function handleTeacherFrameMessage\(/);
  assert.match(taskpaneJs, /event\.data\.type === "insert-docx-to-word"/);
  assert.match(taskpaneJs, /insertFileFromBase64/);

  // Teacher UI has buttons for inserting to Word
  assert.match(teacherHtml, /id="btn-insert-current-word"/);
  assert.match(teacherHtml, /id="modal-btn-insert-word"/);
  assert.match(teacherJs, /btn-insert-word/);

  // Functions defined and exported
  assert.match(teacherJs, /async function insertDocxBase64ToWord\(/);
  assert.match(teacherJs, /async function handleInsertDocxToWord\(/);
  assert.match(teacherJs, /handleInsertDocxToWord\s*,/);
  assert.match(teacherJs, /insertDocxBase64ToWord\s*/);

  // Strict compatibility: no optional chaining or nullish coalescing
  assert.doesNotMatch(teacherJs, /\?\./);
  assert.doesNotMatch(teacherJs, /\?\?/);
  assert.doesNotMatch(taskpaneJs, /\?\./);
  assert.doesNotMatch(taskpaneJs, /\?\?/);
});

test("task pane loads AI Agent scripts and wires autonomous agent chat mode", () => {
  ["src/agent/officeAgentTools.js", "src/agent/officeAgentLoop.js", "src/agent/index.js"].forEach(function(file) {
    assert.match(html, new RegExp("<script src=\\\"" + file.replace(/\./g, "\\.").replace(/\//g, "\\/") + "\\\""));
    assert.equal(fs.existsSync(path.join(root, file)), true);
  });
  assert.match(html, /id="cb-agent-mode"/);
  assert.match(taskpane, /cb-agent-mode/);
  assert.match(taskpane, /function runAgentChat\(/);
  assert.match(taskpane, /OfficeAgentLoop\.runAgentLoop/);
  assert.match(taskpane, /createInlineChatActivity/);
  assert.doesNotMatch(taskpane, /chu trình tự hành/i);
});

test("task pane supports Regenerate, Edit & Resubmit, and Branching history UX", () => {
  const css = fs.readFileSync(path.join(root, "taskpane.css"), "utf8");

  // CSS classes exist for all 3 features
  assert.match(css, /\.chat-msg-footer/);
  assert.match(css, /\.chat-branch-nav/);
  assert.match(css, /\.btn-branch/);
  assert.match(css, /\.branch-counter/);
  assert.match(css, /\.chat-action-buttons/);
  assert.match(css, /\.btn-chat-action/);
  assert.match(css, /\.chat-inline-editor/);
  assert.match(css, /\.chat-edit-textarea/);
  assert.match(css, /\.chat-edit-btn-bar/);

  // 1. Regenerate
  assert.match(taskpane, /btn-regenerate-msg/);
  assert.match(taskpane, /function handleRegenerateAiMessage\(/);
  assert.match(taskpane, /Tạo lại câu trả lời này/);

  // 2. Edit & Resubmit
  assert.match(taskpane, /btn-edit-msg/);
  assert.match(taskpane, /function enterUserEditMode\(/);
  assert.match(taskpane, /Sửa câu hỏi này và gửi lại/);
  assert.match(taskpane, /chat-edit-textarea/);
  assert.match(taskpane, /✓ Gửi lại/);
  assert.match(taskpane, /✕ Hủy/);

  // 3. Response History / Branching (‹ 1/2 ›)
  assert.match(taskpane, /chat-branch-nav/);
  assert.match(taskpane, /btn-branch-prev/);
  assert.match(taskpane, /btn-branch-next/);
  assert.match(taskpane, /branch-counter/);
  assert.match(taskpane, /function switchMessageVersion\(/);
  assert.match(taskpane, /function addBranchVersionToMsg\(/);
  assert.match(taskpane, /activeVersionIndex/);

  // 4. dispatchChatQuery & in-memory attachment preservation
  assert.match(taskpane, /function dispatchChatQuery\(/);
  assert.match(taskpane, /skipUserBubble/);
  assert.match(taskpane, /targetAiMsg/);
  assert.match(taskpane, /copyTextToClipboard/);

  // Strict compatibility: No modern syntax that breaks Office 2019
  assert.doesNotMatch(taskpane, /\?\./);
  assert.doesNotMatch(taskpane, /\?\?/);
  assert.doesNotMatch(taskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(taskpane, /\.(?:finally|includes)\s*\(/);
});

test("AI Agent mode forwards image/PDF files through taskpane.js and vstoAdapters.js", () => {
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoTaskpane = fs.readFileSync(path.join(vstoUiDir, "taskpane.js"), "utf8");
  const adapters = fs.readFileSync(path.join(vstoUiDir, "vstoAdapters.js"), "utf8");
  assert.match(vstoTaskpane, /files:\s*filesForAI\s*\|\|\s*\[\]/);
  assert.match(vstoTaskpane, /mimeType:\s*att\.mime/);
  assert.match(adapters, /files:\s*Array\.isArray\(options\.files\)\s*\?\s*options\.files\s*:\s*\[\]/);
});

test("VSTO WebView2 vstoBridge.js and taskpane.js enforce strict per-document chat history isolation", () => {
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoBridge = fs.readFileSync(path.join(vstoUiDir, "vstoBridge.js"), "utf8");
  const vstoTaskpane = fs.readFileSync(path.join(vstoUiDir, "taskpane.js"), "utf8");

  // 1. vstoBridge.js per-document cache & sync contract
  assert.match(vstoBridge, /var currentDocIdentity\s*=/);
  assert.match(vstoBridge, /var settingsCacheByDoc\s*=\s*Object\.create\(null\)/);
  assert.doesNotMatch(vstoBridge, /var settingsCache\s*=/);
  assert.doesNotMatch(vstoBridge, /vsto_doc_gemini_chat_history/);
  assert.doesNotMatch(vstoBridge, /localStorage\.(?:getItem|setItem|removeItem)\(\s*["']vsto_doc_["']\s*\+\s*key\s*\)/);
  assert.match(vstoBridge, /function syncDocumentContext\(/);
  assert.match(vstoBridge, /root\.__vstoSyncDocumentContext\s*=\s*syncDocumentContext/);
  assert.match(vstoBridge, /get_document_identity/);
  assert.match(vstoBridge, /subscribeVstoEvent\(\s*["']document_changed["']/);
  assert.match(vstoBridge, /initialSyncPromise/);
  assert.match(vstoBridge, /documentKey:\s*activeKey/);

  // 2. taskpane.js storage key isolation, reset, clearDocumentChat & event binding
  const getKeySlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function getDocumentStorageKey()"),
    vstoTaskpane.indexOf("function saveChatHistory()")
  );
  assert.match(getKeySlice, /Office\.context\.document\.documentKey/);
  assert.match(getKeySlice, /"office_chat_doc_"\s*\+/);
  assert.match(getKeySlice, /"office_chat_url_"\s*\+/);
  assert.match(getKeySlice, /"office_chat_session_"\s*\+/);
  assert.doesNotMatch(getKeySlice, /lastSlash/);
  assert.doesNotMatch(getKeySlice, /"office_chat_current_doc"/);

  const loadHistorySlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function loadChatHistory()"),
    vstoTaskpane.indexOf("function clearDocumentChat()")
  );
  assert.match(loadHistorySlice, /resetChatUiToWelcome|currentChatList\s*=\s*\[\]/);
  assert.match(loadHistorySlice, /processMermaidContainers/);

  const clearChatSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function clearDocumentChat()"),
    vstoTaskpane.indexOf("function appendChatBubble")
  );
  assert.doesNotMatch(clearChatSlice, /\bconfirm\s*\(/);
  assert.match(clearChatSlice, /data-confirming/);
  assert.match(clearChatSlice, /office_chat_/);
  assert.doesNotMatch(clearChatSlice, /localStorage\.key\s*\(/);

  assert.match(vstoTaskpane, /window\.__vstoOnEvent\(\s*["']document_changed["']/);
  assert.match(vstoTaskpane, /window\.__vstoSyncDocumentContext/);
  assert.match(vstoTaskpane, /lastLoadedDocKey/);

  // 3. Strict Office 2019 JS syntax compatibility
  assert.doesNotMatch(vstoTaskpane, /\?\./);
  assert.doesNotMatch(vstoTaskpane, /\?\?/);
  assert.doesNotMatch(vstoTaskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoTaskpane, /\.(?:finally|includes)\s*\(/);
  assert.doesNotMatch(vstoBridge, /\?\./);
  assert.doesNotMatch(vstoBridge, /\?\?/);
  assert.doesNotMatch(vstoBridge, /\.(?:finally|includes)\s*\(/);
});

test("vstoBridge.js isolates settings across document switches and writes null for empty docs", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoBridgeCode = fs.readFileSync(path.join(vstoUiDir, "vstoBridge.js"), "utf8");

  const storageMap = new Map();
  const mockLocalStorage = {
    getItem: (k) => (storageMap.has(k) ? storageMap.get(k) : null),
    setItem: (k, v) => storageMap.set(k, String(v)),
    removeItem: (k) => storageMap.delete(k)
  };
  // Pre-seed a legacy shared key to verify vstoBridge never reads it
  mockLocalStorage.setItem("vsto_doc_gemini_chat_history", JSON.stringify([{ text: "LEAKED" }]));

  const docData = {
    docA: {
      identity: { host: "Word", documentKey: "docA", name: "A.docx", fullName: "C:\\docs\\A.docx", isSaved: true },
      history: JSON.stringify([{ sender: "user", text: "Hello Doc A" }])
    },
    docB: {
      identity: { host: "Word", documentKey: "docB", name: "B.docx", fullName: "C:\\docs\\B.docx", isSaved: true },
      history: null
    }
  };
  let activeDoc = "docA";
  let messageListener = null;
  const sentCalls = [];

  const sandbox = {
    location: { search: "?host=Word" },
    localStorage: mockLocalStorage,
    URLSearchParams,
    Promise,
    Error,
    Object,
    Array,
    String,
    Boolean,
    Date,
    JSON,
    encodeURIComponent,
    setTimeout,
    clearTimeout,
    chrome: {
      webview: {
        addEventListener: (type, fn) => {
          if (type === "message") messageListener = fn;
        },
        postMessage: (msg) => {
          sentCalls.push(msg);
          queueMicrotask(() => {
            if (!messageListener) return;
            if (msg.action === "get_document_identity") {
              messageListener({ data: { id: msg.id, ok: true, data: docData[activeDoc].identity } });
            } else if (msg.action === "doc_settings_get") {
              const targetKey = (msg.payload && msg.payload.documentKey) || activeDoc;
              messageListener({
                data: {
                  id: msg.id,
                  ok: true,
                  data: { value: docData[targetKey].history, documentKey: targetKey }
                }
              });
            } else if (msg.action === "doc_settings_set") {
              const targetKey = (msg.payload && msg.payload.documentKey) || activeDoc;
              docData[targetKey].history = msg.payload.value;
              messageListener({ data: { id: msg.id, ok: true, data: { success: true } } });
            } else if (msg.action === "doc_settings_remove") {
              const targetKey = (msg.payload && msg.payload.documentKey) || activeDoc;
              docData[targetKey].history = null;
              messageListener({ data: { id: msg.id, ok: true, data: { success: true } } });
            }
          });
        }
      }
    }
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;

  vm.runInNewContext(vstoBridgeCode, sandbox);

  const readyInfo = await sandbox.Office.onReady();
  assert.equal(readyInfo.documentKey, "docA");
  assert.equal(sandbox.Office.context.document.documentKey, "docA");
  assert.equal(sandbox.Office.context.document.url, "C:\\docs\\A.docx");
  assert.equal(sandbox.Office.context.document.settings.get("gemini_chat_history"), docData.docA.history);

  // Switch to docB which has null history
  activeDoc = "docB";
  messageListener({
    data: {
      type: "event",
      event: "document_changed",
      data: docData.docB.identity
    }
  });
  await sandbox.__vstoSyncDocumentContext(docData.docB.identity);

  assert.equal(sandbox.Office.context.document.documentKey, "docB");
  assert.equal(sandbox.Office.context.document.url, "C:\\docs\\B.docx");
  assert.equal(sandbox.Office.context.document.settings.get("gemini_chat_history"), null);

  // Saving to docB must isolate storage and include documentKey: "docB"
  const docBHistory = JSON.stringify([{ sender: "user", text: "Doc B only" }]);
  sandbox.Office.context.document.settings.set("gemini_chat_history", docBHistory);
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(docData.docB.history, docBHistory);
  assert.notEqual(docData.docA.history, docBHistory);
  assert.equal(storageMap.get("vsto_doc_docB_gemini_chat_history"), docBHistory);
  assert.equal(storageMap.has("vsto_doc_docA_gemini_chat_history"), false);

  // Removing from docB must pass documentKey: "docB" and keep docA intact
  sandbox.Office.context.document.settings.remove("gemini_chat_history");
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(sandbox.Office.context.document.settings.get("gemini_chat_history"), null);
  assert.equal(docData.docB.history, null);
  assert.ok(docData.docA.history);
  assert.ok(sentCalls.some((c) => c.action === "doc_settings_remove" && c.payload.documentKey === "docB"));
});

test("vstoBridge.js and taskpane.js enforce race-condition guards (syncSeq, outer timeout >= 3500ms, docSwitchSeq, originDocIdentityKey)", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoBridgeCode = fs.readFileSync(path.join(vstoUiDir, "vstoBridge.js"), "utf8");
  const vstoTaskpane = fs.readFileSync(path.join(vstoUiDir, "taskpane.js"), "utf8");

  // 1. Static contracts in vstoBridge.js
  assert.match(vstoBridgeCode, /var syncSeq\s*=\s*0/);
  assert.match(vstoBridgeCode, /var mySeq\s*=\s*\+\+syncSeq/);
  assert.match(vstoBridgeCode, /if\s*\(\s*mySeq\s*!==\s*syncSeq\s*\)/);
  const initialSyncMatch = vstoBridgeCode.match(/initialSyncPromise\s*=\s*withTimeout\(\s*syncDocumentContext\(\)\s*,\s*(\d+)/);
  assert.ok(initialSyncMatch, "initialSyncPromise should wrap syncDocumentContext() with withTimeout");
  assert.ok(Number(initialSyncMatch[1]) >= 3500, "initialSyncPromise timeout must be >= 3500ms");

  // 2. Static contracts in taskpane.js for A->B->A switch race & in-flight AI reply guard
  assert.match(vstoTaskpane, /var docSwitchSeq\s*=\s*0/);
  assert.match(vstoTaskpane, /var pendingTargetDocKey\s*=\s*""/);
  assert.match(vstoTaskpane, /var docSyncInFlight\s*=\s*false/);
  assert.match(vstoTaskpane, /!docSyncInFlight/);
  assert.match(vstoTaskpane, /var mySwitchSeq\s*=\s*\+\+docSwitchSeq/);
  assert.match(vstoTaskpane, /if\s*\(\s*mySwitchSeq\s*!==\s*docSwitchSeq\s*\)\s*return/);

  assert.match(vstoTaskpane, /var originDocIdentityKey\s*=\s*getDocumentStorageKey\(\)/);
  assert.match(vstoTaskpane, /var originRawDocKey\s*=/);
  assert.match(vstoTaskpane, /function saveBackgroundDocMessage\(/);
  const originChecks = vstoTaskpane.match(/getDocumentStorageKey\(\)\s*!==\s*originDocIdentityKey/g) || [];
  assert.ok(originChecks.length >= 6, "Expected originDocIdentityKey guards across agent, chat, context, and error callbacks");

  // Strict ES5/Office 2019 compatibility check after race fixes
  assert.doesNotMatch(vstoTaskpane, /\?\./);
  assert.doesNotMatch(vstoTaskpane, /\?\?/);
  assert.doesNotMatch(vstoTaskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoTaskpane, /\.(?:finally|includes)\s*\(/);

  // 3. Runtime vm test: out-of-order stale sync response in vstoBridge.js cannot overwrite newer document
  const storageMap = new Map();
  let messageListener = null;
  const deferredRequests = [];
  const docHistories = {
    docA: JSON.stringify([{ sender: "ai", text: "Stale Doc A" }]),
    docB: JSON.stringify([{ sender: "ai", text: "Fresh Doc B" }])
  };

  const sandbox = {
    location: { search: "?host=Word" },
    localStorage: {
      getItem: (k) => (storageMap.has(k) ? storageMap.get(k) : null),
      setItem: (k, v) => storageMap.set(k, String(v)),
      removeItem: (k) => storageMap.delete(k)
    },
    URLSearchParams,
    Promise,
    Error,
    Object,
    Array,
    String,
    Boolean,
    Date,
    JSON,
    encodeURIComponent,
    setTimeout,
    clearTimeout,
    chrome: {
      webview: {
        addEventListener: (type, fn) => {
          if (type === "message") messageListener = fn;
        },
        postMessage: (msg) => {
          deferredRequests.push(msg);
        }
      }
    }
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;

  vm.runInNewContext(vstoBridgeCode, sandbox);

  // Settle initial startup get_document_identity -> doc_settings_get cleanly so no timer lingers
  const initIdReq = deferredRequests.find((m) => m.action === "get_document_identity");
  assert.ok(initIdReq);
  messageListener({ data: { id: initIdReq.id, ok: true, data: { host: "Word", documentKey: "docInit", name: "Init.docx", fullName: "C:\\Init.docx", isSaved: true } } });
  await new Promise((r) => setTimeout(r, 0));
  const initGetReq = deferredRequests.find((m) => m.action === "doc_settings_get" && m.payload && m.payload.documentKey === "docInit");
  if (initGetReq) {
    messageListener({ data: { id: initGetReq.id, ok: true, data: { value: null, documentKey: "docInit" } } });
  }
  await sandbox.Office.onReady();

  // Start sync for docA and wait a tick so doc_settings_get for docA is already in flight
  const pA = sandbox.__vstoSyncDocumentContext({ host: "Word", documentKey: "docA", name: "A.docx", fullName: "C:\\A.docx", isSaved: true });
  await new Promise((r) => setTimeout(r, 0));
  const reqA = deferredRequests.find((m) => m.action === "doc_settings_get" && m.payload && m.payload.documentKey === "docA");
  assert.ok(reqA);

  // Switch to docB while docA's doc_settings_get is still pending
  const pB = sandbox.__vstoSyncDocumentContext({ host: "Word", documentKey: "docB", name: "B.docx", fullName: "C:\\B.docx", isSaved: true });
  await new Promise((r) => setTimeout(r, 0));
  const reqB = deferredRequests.find((m) => m.action === "doc_settings_get" && m.payload && m.payload.documentKey === "docB");
  assert.ok(reqB);

  // Resolve docB first, then resolve stale docA AFTER docB
  messageListener({ data: { id: reqB.id, ok: true, data: { value: docHistories.docB, documentKey: "docB" } } });
  await pB;
  assert.equal(sandbox.Office.context.document.documentKey, "docB");
  assert.equal(sandbox.Office.context.document.settings.get("gemini_chat_history"), docHistories.docB);

  // Now stale docA arrives late
  messageListener({ data: { id: reqA.id, ok: true, data: { value: docHistories.docA, documentKey: "docA" } } });
  await pA;

  // docB must remain active and uncorrupted
  assert.equal(sandbox.Office.context.document.documentKey, "docB");
  assert.equal(sandbox.Office.context.document.settings.get("gemini_chat_history"), docHistories.docB);
});

test("VSTO UI removes tab-actions and makes tab-chat the default active tab", () => {
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoHtml = fs.readFileSync(path.join(vstoUiDir, "taskpane.html"), "utf8");
  const vstoTeacherJs = fs.readFileSync(path.join(vstoUiDir, "teacher", "teacher.js"), "utf8");

  assert.doesNotMatch(vstoHtml, /data-tab="tab-actions"/);
  assert.doesNotMatch(vstoHtml, /id="tab-actions"/);
  assert.match(vstoHtml, /<button class="tab-btn active" data-tab="tab-chat">💬 Chat<\/button>/);
  assert.match(vstoHtml, /<section id="tab-chat" class="tab-content active">/);
  assert.match(vstoHtml, /<button class="tab-btn" data-tab="tab-teacher">/);
  assert.match(vstoHtml, /<button class="tab-btn" data-tab="tab-settings">/);
  assert.match(vstoHtml, /function switchToTeacherTab\(/);
  assert.match(vstoHtml, /function openTeacherWorkspace\(/);
  assert.match(vstoHtml, /id="modal-ocr-preview"/);
  assert.doesNotMatch(vstoTeacherJs, /tab 'Tác Vụ'/);
  assert.match(vstoTeacherJs, /tab 'Chat'/);
});

test("vstoAdapters.js deduplicates agent_confirm_request by id and wires WordEditAdapter.manageWordShapes", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoAdaptersCode = fs.readFileSync(path.join(vstoUiDir, "vstoAdapters.js"), "utf8");

  // Static contracts & Office 2019 compatibility
  assert.match(vstoAdaptersCode, /var seenConfirmIds\s*=\s*Object\.create\(null\)/);
  assert.match(vstoAdaptersCode, /if\s*\(\s*seenConfirmIds\[req\.id\]\s*\)\s*return;/);
  assert.match(vstoAdaptersCode, /seenConfirmIds\[req\.id\]\s*=\s*true;/);
  assert.match(vstoAdaptersCode, /manageWordShapes:\s*function\s*\(payload\)\s*\{\s*return vstoCall\("word_manage_shapes",\s*payload \|\| \{\}\);/);
  assert.doesNotMatch(vstoAdaptersCode, /\?\./);
  assert.doesNotMatch(vstoAdaptersCode, /\?\?/);
  assert.doesNotMatch(vstoAdaptersCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoAdaptersCode, /\.(?:finally|includes)\s*\(/);

  // Runtime vm test: duplicate agent_confirm_request with same id invokes confirmHandler only once
  const eventHandlers = Object.create(null);
  const vstoCalls = [];
  let resolveRunLoop = null;

  const sandbox = {
    Promise,
    Object,
    Array,
    String,
    Boolean,
    Number,
    JSON,
    console,
    __vstoCall: (action, payload) => {
      vstoCalls.push({ action, payload });
      if (action === "get_shared_config") {
        return Promise.resolve({ provider: "9router", apiKey: "k", routerModel: "m" });
      }
      if (action === "run_agent_loop") {
        return new Promise((resolve) => {
          resolveRunLoop = resolve;
        });
      }
      return Promise.resolve({ success: true });
    },
    __vstoOnEvent: (eventName, fn) => {
      eventHandlers[eventName] = fn;
      return () => {
        delete eventHandlers[eventName];
      };
    }
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;

  vm.runInNewContext(vstoAdaptersCode, sandbox);

  let confirmInvocations = 0;
  const loopPromise = sandbox.OfficeTools.OfficeAgentLoop.runAgentLoop({
    userGoal: "Test dedup",
    host: "word",
    contextOptions: {
      requestUserConfirmation: () => {
        confirmInvocations += 1;
        return Promise.resolve(true);
      }
    }
  });

  // Flush get_shared_config -> run_agent_loop
  await new Promise((r) => setTimeout(r, 0));
  assert.equal(typeof eventHandlers.agent_confirm_request, "function");

  // Send two confirm events with the exact same id
  eventHandlers.agent_confirm_request({ id: "cfm-1", title: "Confirm 1" });
  eventHandlers.agent_confirm_request({ id: "cfm-1", title: "Confirm 1 duplicate" });
  await new Promise((r) => setTimeout(r, 10));

  assert.equal(confirmInvocations, 1, "confirmHandler must be invoked only once for duplicate req.id");
  const resolvedCalls = vstoCalls.filter((c) => c.action === "resolve_agent_confirmation" && c.payload.id === "cfm-1");
  assert.equal(resolvedCalls.length, 1);
  assert.equal(resolvedCalls[0].payload.approved, true);

  // Sending a different id should invoke confirmHandler once more
  eventHandlers.agent_confirm_request({ id: "cfm-2", title: "Confirm 2" });
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(confirmInvocations, 2);

  // Verify manageWordShapes adapter method
  await sandbox.OfficeTools.WordEditAdapter.manageWordShapes({ action: "list" });
  assert.ok(vstoCalls.some((c) => c.action === "word_manage_shapes" && c.payload.action === "list"));

  resolveRunLoop({ finalMessage: "Done", turns: 1 });
  const loopRes = await loopPromise;
  assert.equal(loopRes.finalMessage, "Done");
});

test("VSTO taskpane.js tags and deduplicates agent-confirm-box and cleans up on completion, error, and doc switch", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoTaskpane = fs.readFileSync(path.join(vstoUiDir, "taskpane.js"), "utf8");

  assert.match(vstoTaskpane, /var pendingConfirmResolvers\s*=\s*\[\]/);
  assert.match(vstoTaskpane, /function registerConfirmResolver\(/);
  assert.match(vstoTaskpane, /function settleConfirmResolvers\(/);
  assert.match(vstoTaskpane, /function cleanupConfirmBoxes\(/);
  assert.match(vstoTaskpane, /confirmBox\.className\s*=\s*["']agent-confirm-box["']/);
  assert.match(vstoTaskpane, /confirmBox\.setAttribute\(["']data-confirm-id["']/);

  const resetSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function resetChatUiToWelcome("),
    vstoTaskpane.indexOf("function saveBackgroundDocMessage(")
  );
  assert.match(resetSlice, /cleanupConfirmBoxes\(\)/);

  const loadSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function loadChatHistory()"),
    vstoTaskpane.indexOf("function clearDocumentChat()")
  );
  assert.match(loadSlice, /cleanupConfirmBoxes\(\)/);

  const applySyncSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function applySyncedDocumentHistory("),
    vstoTaskpane.indexOf("function bindVstoDocumentChangedBridge()")
  );
  assert.match(applySyncSlice, /cleanupConfirmBoxes\(\)/);

  const runAgentSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function runAgentChat("),
    vstoTaskpane.indexOf("function doCall(")
  );
  assert.match(runAgentSlice, /registerConfirmResolver\(confirmId,\s*resolve\)/);
  assert.match(runAgentSlice, /resolverEntry\.resolve\(true\);\s*if\s*\(confirmId\)\s*cleanupConfirmBoxes\(confirmId\)/);
  assert.match(runAgentSlice, /cleanupConfirmBoxes\(confirmId\)/);
  const cleanupCalls = runAgentSlice.match(/cleanupConfirmBoxes\(/g) || [];
  assert.ok(cleanupCalls.length >= 6, "Expected cleanupConfirmBoxes across duplicate check, button clicks, doc switch, .then, and .catch");

  const thenIdx = runAgentSlice.indexOf("}).then(function (result)");
  const catchIdx = runAgentSlice.indexOf("}).catch(function (error)");
  assert.ok(thenIdx > 0 && catchIdx > thenIdx);
  assert.match(runAgentSlice.slice(thenIdx, catchIdx), /cleanupConfirmBoxes\(\)/);
  assert.match(runAgentSlice.slice(catchIdx), /cleanupConfirmBoxes\(\)/);

  // Runtime vm verification of pendingConfirmResolvers + cleanupConfirmBoxes
  const helperStart = vstoTaskpane.indexOf("  var pendingConfirmResolvers = [];");
  const helperEnd = vstoTaskpane.indexOf("  function dispatchChatQuery(");
  assert.ok(helperStart > 0 && helperEnd > helperStart);
  const helperCode = vstoTaskpane.slice(helperStart, helperEnd);

  const boxes = [];
  const makeBox = (id) => {
    const box = {
      className: "agent-confirm-box",
      parentNode: null,
      getAttribute: (attr) => (attr === "data-confirm-id" ? id : null)
    };
    box.parentNode = {
      removeChild: (node) => {
        const idx = boxes.indexOf(node);
        if (idx >= 0) boxes.splice(idx, 1);
      }
    };
    boxes.push(box);
    return box;
  };

  const sandbox = {
    String,
    Array,
    getElement: (id) => (id === "chat-messages" ? {
      querySelectorAll: (sel) => (sel === ".agent-confirm-box" ? boxes.slice() : [])
    } : null)
  };
  vm.runInNewContext(helperCode, sandbox);

  const results = {};
  makeBox("c1");
  sandbox.registerConfirmResolver("c1", (val) => { results.c1 = (results.c1 || []).concat([val]); });
  makeBox("c2");
  sandbox.registerConfirmResolver("c2", (val) => { results.c2 = (results.c2 || []).concat([val]); });
  makeBox("c3");
  const entry3 = sandbox.registerConfirmResolver("c3", (val) => { results.c3 = (results.c3 || []).concat([val]); });

  // User approves c3, then cleanupConfirmBoxes("c3") runs: c3 stays [true]
  entry3.resolve(true);
  sandbox.cleanupConfirmBoxes("c3");
  assert.deepEqual(results.c3, [true]);
  assert.equal(boxes.some((b) => b.getAttribute("data-confirm-id") === "c3"), false);
  assert.equal(results.c1, undefined);
  assert.equal(results.c2, undefined);

  // cleanupConfirmBoxes() with no arg settles all remaining open confirm boxes as false
  sandbox.cleanupConfirmBoxes();
  assert.deepEqual(results.c1, [false]);
  assert.deepEqual(results.c2, [false]);
  assert.equal(boxes.length, 0);

  // Strict Office 2019 JS syntax compatibility
  assert.doesNotMatch(vstoTaskpane, /\?\./);
  assert.doesNotMatch(vstoTaskpane, /\?\?/);
  assert.doesNotMatch(vstoTaskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoTaskpane, /\.(?:finally|includes)\s*\(/);
});

test("VSTO UI officeAgentTools.js defines manage_word_shapes, includeShapes, and bulk-delete confirmation gate", async () => {
  const vstoToolsPath = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI", "src", "agent", "officeAgentTools.js");
  const vstoToolsCode = fs.readFileSync(vstoToolsPath, "utf8");
  assert.doesNotMatch(vstoToolsCode, /\?\./);
  assert.doesNotMatch(vstoToolsCode, /\?\?/);
  assert.doesNotMatch(vstoToolsCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoToolsCode, /\.(?:finally|includes)\s*\(/);

  const VstoAgentTools = require(vstoToolsPath);
  const inspectTool = VstoAgentTools.TOOL_DEFINITIONS.find((t) => t.name === "inspect_range");
  assert.ok(inspectTool);
  assert.ok(inspectTool.parameters.properties.includeShapes, "inspect_range must declare includeShapes");

  const shapesTool = VstoAgentTools.TOOL_DEFINITIONS.find((t) => t.name === "manage_word_shapes");
  assert.ok(shapesTool, "manage_word_shapes tool schema must be defined");
  assert.deepEqual(shapesTool.parameters.properties.action.enum, [
    "list", "update", "repositionBatch", "reflowToPage", "delete",
    "connect", "readSmartArt", "updateSmartArtNode", "addSmartArtNode", "deleteSmartArtNode"
  ]);
  [
    "shapeIndex", "shapeName", "shapeIndices", "text",
    "leftCm", "topCm", "widthCm", "heightCm",
    "deltaXCm", "deltaYCm", "targetPage", "anchorParagraphIndex",
    "fillHex", "lineHex", "fontColorHex", "fontSize", "updates"
  ].forEach((param) => {
    assert.ok(shapesTool.parameters.properties[param], "manage_word_shapes missing param: " + param);
  });

  const adapterCalls = [];
  const mockWordAdapter = {
    inspectDocumentRange: async (req) => {
      adapterCalls.push({ method: "inspectDocumentRange", req });
      return { success: true, shapes: [] };
    },
    manageWordShapes: async (req) => {
      adapterCalls.push({ method: "manageWordShapes", req });
      return { success: true, action: req.action };
    }
  };

  // inspect_range forwards includeShapes
  await VstoAgentTools.executeAgentTool("inspect_range", { host: "word", includeShapes: true }, { wordAdapter: mockWordAdapter });
  assert.equal(adapterCalls[0].method, "inspectDocumentRange");
  assert.equal(adapterCalls[0].req.includeShapes, true);

  // Single-shape delete runs without requiring confirmation
  let confirmPrompted = 0;
  const singleDel = await VstoAgentTools.executeAgentTool(
    "manage_word_shapes",
    { host: "word", action: "delete", shapeIndex: 1 },
    {
      wordAdapter: mockWordAdapter,
      requestUserConfirmation: async () => {
        confirmPrompted += 1;
        return false;
      }
    }
  );
  assert.equal(singleDel.success, true);
  assert.equal(confirmPrompted, 0);

  // Bulk delete (>= 2 shapes) requires confirmation and respects cancellation
  const bulkCancelled = await VstoAgentTools.executeAgentTool(
    "manage_word_shapes",
    { host: "word", action: "delete", shapeIndices: [1, 2] },
    {
      wordAdapter: mockWordAdapter,
      requestUserConfirmation: async () => {
        confirmPrompted += 1;
        return false;
      }
    }
  );
  assert.equal(confirmPrompted, 1);
  assert.equal(bulkCancelled.success, false);
  assert.equal(bulkCancelled.cancelled, true);

  // Bulk delete proceeds when confirmed
  const bulkApproved = await VstoAgentTools.executeAgentTool(
    "manage_word_shapes",
    { host: "word", action: "delete", shapeIndices: [1, 2] },
    {
      wordAdapter: mockWordAdapter,
      requestUserConfirmation: async () => true
    }
  );
  assert.equal(bulkApproved.success, true);
  assert.equal(adapterCalls[adapterCalls.length - 1].method, "manageWordShapes");
  assert.deepEqual(adapterCalls[adapterCalls.length - 1].req.shapeIndices, [1, 2]);
});

test("vstoAdapters.js exposes ExcelEditAdapter methods for paged inspect and 5 Excel upgrade groups", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoAdaptersCode = fs.readFileSync(path.join(vstoUiDir, "vstoAdapters.js"), "utf8");

  assert.doesNotMatch(vstoAdaptersCode, /\?\./);
  assert.doesNotMatch(vstoAdaptersCode, /\?\?/);
  assert.doesNotMatch(vstoAdaptersCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoAdaptersCode, /\.(?:finally|includes)\s*\(/);

  const vstoCalls = [];
  const sandbox = {
    Promise,
    Object,
    Array,
    String,
    Boolean,
    Number,
    JSON,
    console,
    __vstoCall: (action, payload) => {
      vstoCalls.push({ action, payload });
      return Promise.resolve({ success: true, action });
    },
    __vstoOnEvent: () => () => {}
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;

  vm.runInNewContext(vstoAdaptersCode, sandbox);
  const excelAdapter = sandbox.OfficeTools.ExcelEditAdapter;

  // Backward-compatible 2-arg inspectRange
  await excelAdapter.inspectRange("A1:D10", "Sheet1");
  assert.deepEqual(JSON.parse(JSON.stringify(vstoCalls[0])), {
    action: "excel_inspect_range",
    payload: { targetAddress: "A1:D10", sheetName: "Sheet1" }
  });

  // Object-form inspectRange preserves pagination & metadata fields
  const pagedPayload = {
    targetAddress: "A1:Z100",
    sheetName: "Data",
    startRow: 11,
    rowCount: 25,
    startCol: 2,
    colCount: 6,
    includeMetadata: true
  };
  await excelAdapter.inspectRange(pagedPayload);
  assert.equal(vstoCalls[1].action, "excel_inspect_range");
  assert.deepEqual(JSON.parse(JSON.stringify(vstoCalls[1].payload)), pagedPayload);

  await excelAdapter.inspectRangePaged({ sheetName: "Data", startRow: 1, rowCount: 50, includeMetadata: true });
  assert.equal(vstoCalls[2].action, "excel_inspect_range");
  assert.equal(vstoCalls[2].payload.startRow, 1);
  assert.equal(vstoCalls[2].payload.includeMetadata, true);

  await excelAdapter.editExcelStructure({ action: "freezePanes", startRow: 2 });
  await excelAdapter.insertExcelChart({ sourceAddress: "A1:D10", chartType: "column" });
  await excelAdapter.insertExcelPivot({ sourceAddress: "A1:F50", destinationAddress: "H2" });
  await excelAdapter.manageExcelShapes({ action: "list", sheetName: "Sheet1" });
  await excelAdapter.executeExcelReviewOrExport({ action: "exportPdf", outputPath: "C:\\out.pdf" });

  assert.deepEqual(
    vstoCalls.slice(3).map((c) => c.action),
    ["excel_edit_structure", "excel_insert_chart", "excel_insert_pivot", "excel_manage_shapes", "excel_review_export"]
  );
});

test("VSTO UI officeAgentTools.js defines schemas, routing, and confirmation gates for 5 Excel upgrade groups", async () => {
  const vstoToolsPath = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI", "src", "agent", "officeAgentTools.js");
  const vstoToolsCode = fs.readFileSync(vstoToolsPath, "utf8");

  assert.doesNotMatch(vstoToolsCode, /\?\./);
  assert.doesNotMatch(vstoToolsCode, /\?\?/);
  assert.doesNotMatch(vstoToolsCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoToolsCode, /\.(?:finally|includes)\s*\(/);

  const VstoAgentTools = require(vstoToolsPath);
  const byName = (name) => VstoAgentTools.TOOL_DEFINITIONS.find((t) => t.name === name);

  // 1. inspect_range pagination & metadata
  const inspectTool = byName("inspect_range");
  assert.ok(inspectTool);
  ["startRow", "rowCount", "startCol", "colCount", "includeMetadata"].forEach((prop) => {
    assert.ok(inspectTool.parameters.properties[prop], "inspect_range missing " + prop);
  });

  // 2. apply_styling advanced Excel props
  const styleTool = byName("apply_styling");
  assert.ok(styleTool);
  [
    "sheetName", "numberFormat", "horizontalAlign", "verticalAlign", "wrapText",
    "columnWidth", "rowHeight", "borderStyle", "merge", "unmerge",
    "conditionalFormatType", "conditionalFormula1", "conditionalFormula2",
    "conditionalFillColor", "conditionalFontColor"
  ].forEach((prop) => {
    assert.ok(styleTool.parameters.properties[prop], "apply_styling missing " + prop);
  });

  // 3. manage_structure supports autoFilter, freezePanes, freezeCol, insertImage & insertMermaidDiagram on Excel
  const structTool = byName("manage_structure");
  assert.ok(structTool);
  assert.ok(structTool.parameters.properties.actionType.enum.indexOf("autoFilter") >= 0);
  assert.ok(structTool.parameters.properties.actionType.enum.indexOf("freezePanes") >= 0);
  assert.ok(structTool.parameters.properties.freezeCol, "manage_structure must use freezeCol");
  assert.equal(structTool.parameters.properties.freezeColumn, undefined, "manage_structure must not define freezeColumn");

  // 4. 5 new Excel tools exist in TOOL_DEFINITIONS, Gemini, and OpenAI declarations with exact C# schemas
  const newExcelToolNames = [
    "edit_excel_structure",
    "insert_excel_chart",
    "insert_excel_pivot",
    "manage_excel_shapes",
    "excel_review_and_export"
  ];
  const geminiNames = VstoAgentTools.getGeminiToolsDeclaration()[0].functionDeclarations.map((t) => t.name);
  const openAiNames = VstoAgentTools.getOpenAIToolsDeclaration().map((t) => t.function.name);
  newExcelToolNames.forEach((toolName) => {
    assert.ok(byName(toolName), "Missing tool definition: " + toolName);
    assert.ok(geminiNames.indexOf(toolName) >= 0, "Missing Gemini declaration: " + toolName);
    assert.ok(openAiNames.indexOf(toolName) >= 0, "Missing OpenAI declaration: " + toolName);
  });

  const editStructTool = byName("edit_excel_structure");
  assert.deepEqual(editStructTool.parameters.properties.action.enum, [
    "insertRows", "deleteRows", "insertColumns", "deleteColumns",
    "hideRows", "showRows", "hideColumns", "showColumns",
    "copySheet", "deleteSheet", "setSheetVisibility",
    "autoFilter", "freezePanes", "sortRange", "removeDuplicates", "findReplace",
    "convertVietnameseEncoding", "normalizeDates", "splitColumn", "consolidateData"
  ]);
  [
    "sheetName", "newSheetName", "targetAddress", "startIndex", "count",
    "visibility", "enable", "freezeRow", "freezeCol", "hasHeaders",
    "sortKeys", "duplicateColumns", "findText", "replaceText", "matchCase", "matchEntireCell"
  ].forEach((prop) => {
    assert.ok(editStructTool.parameters.properties[prop], "edit_excel_structure missing " + prop);
  });

  const chartTool = byName("insert_excel_chart");
  [
    "chartType", "sheetName", "sourceRange", "targetCell", "title",
    "categoryAxisTitle", "valueAxisTitle", "showLegend", "showDataLabels",
    "leftCm", "topCm", "widthCm", "heightCm", "series"
  ].forEach((prop) => {
    assert.ok(chartTool.parameters.properties[prop], "insert_excel_chart missing " + prop);
  });
  assert.ok(chartTool.parameters.properties.series.items.properties.valuesRange);
  assert.ok(chartTool.parameters.properties.series.items.properties.categoriesRange);

  const pivotTool = byName("insert_excel_pivot");
  [
    "sourceSheetName", "sourceRange", "tableName", "destinationSheetName", "destinationCell",
    "pivotTableName", "rowFields", "columnFields", "filterFields", "dataFields"
  ].forEach((prop) => {
    assert.ok(pivotTool.parameters.properties[prop], "insert_excel_pivot missing " + prop);
  });
  assert.ok(pivotTool.parameters.properties.dataFields.items.properties.fieldName);
  assert.ok(pivotTool.parameters.properties.dataFields.items.properties.function);

  const excelShapesTool = byName("manage_excel_shapes");
  assert.deepEqual(excelShapesTool.parameters.properties.action.enum, [
    "list", "insertShape", "insertImage", "update", "delete"
  ]);
  [
    "sheetName", "shapeType", "shapeIndex", "shapeName", "shapeIndices",
    "text", "targetCell", "leftCm", "topCm", "widthCm", "heightCm",
    "endLeftCm", "endTopCm", "fillHex", "lineHex", "fontColorHex", "fontSize",
    "base64Image", "imageBase64", "imagePath", "lockAspectRatio", "updates"
  ].forEach((prop) => {
    assert.ok(excelShapesTool.parameters.properties[prop], "manage_excel_shapes missing " + prop);
  });

  const excelReviewTool = byName("excel_review_and_export");
  assert.deepEqual(excelReviewTool.parameters.properties.action.enum, [
    "listComments", "addComment", "deleteComment", "pageSetup", "saveWorkbook", "exportPdf"
  ]);
  [
    "sheetName", "cellAddress", "text", "paperSize", "orientation",
    "marginTopCm", "marginBottomCm", "marginLeftCm", "marginRightCm",
    "fitToPagesWide", "fitToPagesTall", "printTitleRows", "headerText", "footerText",
    "printGridlines", "outputPath", "exportAllSheets", "overwriteExisting"
  ].forEach((prop) => {
    assert.ok(excelReviewTool.parameters.properties[prop], "excel_review_and_export missing " + prop);
  });

  // 5. Runtime routing & confirmation gates
  const calls = [];
  const mockExcelAdapter = {
    inspectRange: async (targetAddress, sheetName) => {
      calls.push({ method: "inspectRange", targetAddress, sheetName });
      return { success: true };
    },
    inspectRangePaged: async (req) => {
      calls.push({ method: "inspectRangePaged", req });
      return { success: true, paged: true };
    },
    applyStandardFormatExcel: async (opts) => {
      calls.push({ method: "applyStandardFormatExcel", opts });
      return { success: true };
    },
    editExcelStructure: async (req) => {
      calls.push({ method: "editExcelStructure", req });
      return { success: true, action: req.action };
    },
    insertExcelChart: async (req) => {
      calls.push({ method: "insertExcelChart", req });
      return { success: true };
    },
    insertExcelPivot: async (req) => {
      calls.push({ method: "insertExcelPivot", req });
      return { success: true };
    },
    manageExcelShapes: async (req) => {
      calls.push({ method: "manageExcelShapes", req });
      return { success: true, action: req.action };
    },
    executeExcelReviewOrExport: async (req) => {
      calls.push({ method: "executeExcelReviewOrExport", req });
      return { success: true, action: req.action };
    }
  };

  // inspect_range paged vs unpaged
  await VstoAgentTools.executeAgentTool("inspect_range", { host: "excel", targetAddress: "A1:C5", sheetName: "Sheet1" }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "inspectRange");

  await VstoAgentTools.executeAgentTool(
    "inspect_range",
    { host: "excel", targetAddress: "A1:Z100", sheetName: "Sheet1", startRow: 1, rowCount: 20, includeMetadata: true },
    { excelAdapter: mockExcelAdapter }
  );
  assert.equal(calls[calls.length - 1].method, "inspectRangePaged");
  assert.equal(calls[calls.length - 1].req.rowCount, 20);
  assert.equal(calls[calls.length - 1].req.includeMetadata, true);

  // apply_styling forwards italic, align, and new Excel fields
  await VstoAgentTools.executeAgentTool(
    "apply_styling",
    {
      host: "excel",
      sheetName: "BaoCao",
      targetAddress: "B2:D10",
      italic: true,
      align: "center",
      numberFormat: "#,##0",
      horizontalAlign: "right",
      verticalAlign: "middle",
      wrapText: true,
      columnWidth: 18,
      rowHeight: 24,
      borderStyle: "thin",
      merge: true,
      unmerge: false,
      conditionalFormatType: "greaterThan",
      conditionalFormula1: "100",
      conditionalFormula2: "200",
      conditionalFillColor: "#DCFCE7",
      conditionalFontColor: "#166534"
    },
    { excelAdapter: mockExcelAdapter }
  );
  const styleCall = calls[calls.length - 1];
  assert.equal(styleCall.method, "applyStandardFormatExcel");
  assert.equal(styleCall.opts.sheetName, "BaoCao");
  assert.equal(styleCall.opts.italic, true);
  assert.equal(styleCall.opts.align, "center");
  assert.equal(styleCall.opts.numberFormat, "#,##0");
  assert.equal(styleCall.opts.horizontalAlign, "right");
  assert.equal(styleCall.opts.verticalAlign, "middle");
  assert.equal(styleCall.opts.wrapText, true);
  assert.equal(styleCall.opts.columnWidth, 18);
  assert.equal(styleCall.opts.rowHeight, 24);
  assert.equal(styleCall.opts.borderStyle, "thin");
  assert.equal(styleCall.opts.merge, true);
  assert.equal(styleCall.opts.unmerge, false);
  assert.equal(styleCall.opts.conditionalFormatType, "greaterThan");
  assert.equal(styleCall.opts.conditionalFormula1, "100");
  assert.equal(styleCall.opts.conditionalFormula2, "200");
  assert.equal(styleCall.opts.conditionalFillColor, "#DCFCE7");
  assert.equal(styleCall.opts.conditionalFontColor, "#166534");

  // manage_structure autoFilter / freezePanes (with freezeCol) / insertImage on Excel
  await VstoAgentTools.executeAgentTool("manage_structure", { host: "excel", actionType: "autoFilter", targetAddress: "A1:E20", enable: true }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "editExcelStructure");
  assert.equal(calls[calls.length - 1].req.action, "autoFilter");
  assert.equal(calls[calls.length - 1].req.enable, true);

  await VstoAgentTools.executeAgentTool("manage_structure", { host: "excel", actionType: "freezePanes", freezeRow: 1, freezeCol: 2 }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "editExcelStructure");
  assert.equal(calls[calls.length - 1].req.action, "freezePanes");
  assert.equal(calls[calls.length - 1].req.freezeCol, 2);

  await VstoAgentTools.executeAgentTool("manage_structure", { host: "excel", actionType: "insertImage", base64Image: "AAAA", targetCell: "F2", altTextTitle: "Chart" }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "manageExcelShapes");
  assert.equal(calls[calls.length - 1].req.action, "insertImage");
  assert.equal(calls[calls.length - 1].req.base64Image, "AAAA");
  assert.equal(calls[calls.length - 1].req.targetCell, "F2");

  // edit_excel_structure confirmation gate for deleteSheet, deleteRows, deleteColumns, removeDuplicates
  let structPrompts = 0;
  for (const destructiveAction of ["deleteSheet", "deleteRows", "deleteColumns", "removeDuplicates"]) {
    const cancelledRes = await VstoAgentTools.executeAgentTool(
      "edit_excel_structure",
      { host: "excel", action: destructiveAction, sheetName: "Temp", targetAddress: "A1:C10", startIndex: 2, count: 3 },
      {
        excelAdapter: mockExcelAdapter,
        requestUserConfirmation: async () => {
          structPrompts += 1;
          return false;
        }
      }
    );
    assert.equal(cancelledRes.success, false);
    assert.equal(cancelledRes.cancelled, true);
  }
  assert.equal(structPrompts, 4);

  const approvedStruct = await VstoAgentTools.executeAgentTool(
    "edit_excel_structure",
    { host: "excel", action: "deleteRows", sheetName: "Temp", startIndex: 5, count: 3 },
    { excelAdapter: mockExcelAdapter, requestUserConfirmation: async () => true }
  );
  assert.equal(approvedStruct.success, true);
  assert.equal(calls[calls.length - 1].method, "editExcelStructure");
  assert.equal(calls[calls.length - 1].req.startIndex, 5);
  assert.equal(calls[calls.length - 1].req.count, 3);

  // insert_excel_chart, insert_excel_pivot, excel_review_and_export
  const chartRes = await VstoAgentTools.executeAgentTool(
    "insert_excel_chart",
    { host: "excel", sourceRange: "A1:D10", targetCell: "F2", chartType: "line", title: "Doanh thu" },
    { excelAdapter: mockExcelAdapter }
  );
  assert.equal(chartRes.success, true);
  assert.equal(calls[calls.length - 1].method, "insertExcelChart");
  assert.equal(calls[calls.length - 1].req.sourceRange, "A1:D10");
  assert.equal(calls[calls.length - 1].req.targetCell, "F2");

  const pivotRes = await VstoAgentTools.executeAgentTool(
    "insert_excel_pivot",
    {
      host: "excel",
      sourceRange: "A1:F100",
      destinationCell: "H2",
      pivotTableName: "Pivot1",
      rowFields: ["KhuVuc"],
      dataFields: [{ fieldName: "DoanhThu", function: "sum" }]
    },
    { excelAdapter: mockExcelAdapter }
  );
  assert.equal(pivotRes.success, true);
  assert.equal(calls[calls.length - 1].method, "insertExcelPivot");
  assert.equal(calls[calls.length - 1].req.destinationCell, "H2");
  assert.equal(calls[calls.length - 1].req.pivotTableName, "Pivot1");

  const reviewRes = await VstoAgentTools.executeAgentTool(
    "excel_review_and_export",
    { host: "excel", action: "exportPdf", outputPath: "C:\\report.pdf", exportAllSheets: true },
    { excelAdapter: mockExcelAdapter }
  );
  assert.equal(reviewRes.success, true);
  assert.equal(calls[calls.length - 1].method, "executeExcelReviewOrExport");

  // excel_review_and_export confirmation gates: deleteComment without cellAddress, and overwriteExisting on saveWorkbook/exportPdf
  let reviewPrompts = 0;
  const deleteSingleComment = await VstoAgentTools.executeAgentTool(
    "excel_review_and_export",
    { host: "excel", action: "deleteComment", cellAddress: "B5" },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        reviewPrompts += 1;
        return false;
      }
    }
  );
  assert.equal(deleteSingleComment.success, true);
  assert.equal(reviewPrompts, 0);

  const deleteAllCommentsCancelled = await VstoAgentTools.executeAgentTool(
    "excel_review_and_export",
    { host: "excel", action: "deleteComment", sheetName: "Sheet1" },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        reviewPrompts += 1;
        return false;
      }
    }
  );
  assert.equal(reviewPrompts, 1);
  assert.equal(deleteAllCommentsCancelled.success, false);
  assert.equal(deleteAllCommentsCancelled.cancelled, true);

  const overwriteCancelled = await VstoAgentTools.executeAgentTool(
    "excel_review_and_export",
    { host: "excel", action: "saveWorkbook", outputPath: "C:\\out.xlsx", overwriteExisting: true },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        reviewPrompts += 1;
        return false;
      }
    }
  );
  assert.equal(reviewPrompts, 2);
  assert.equal(overwriteCancelled.success, false);
  assert.equal(overwriteCancelled.cancelled, true);

  const overwriteApproved = await VstoAgentTools.executeAgentTool(
    "excel_review_and_export",
    { host: "excel", action: "exportPdf", outputPath: "C:\\out.pdf", overwriteExisting: true },
    { excelAdapter: mockExcelAdapter, requestUserConfirmation: async () => true }
  );
  assert.equal(overwriteApproved.success, true);
  assert.equal(calls[calls.length - 1].method, "executeExcelReviewOrExport");

  // manage_excel_shapes single delete vs bulk (>= 2) vs deleteAll / empty target confirmation gate
  let excelShapePrompts = 0;
  const singleShapeDel = await VstoAgentTools.executeAgentTool(
    "manage_excel_shapes",
    { host: "excel", action: "delete", shapeIndex: 1 },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        excelShapePrompts += 1;
        return false;
      }
    }
  );
  assert.equal(singleShapeDel.success, true);
  assert.equal(excelShapePrompts, 0);

  const deleteAllByEmptyTarget = await VstoAgentTools.executeAgentTool(
    "manage_excel_shapes",
    { host: "excel", action: "delete", sheetName: "Sheet1", shapeIndices: [] },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        excelShapePrompts += 1;
        return false;
      }
    }
  );
  assert.equal(excelShapePrompts, 1);
  assert.equal(deleteAllByEmptyTarget.success, false);
  assert.equal(deleteAllByEmptyTarget.cancelled, true);

  const bulkShapeCancelled = await VstoAgentTools.executeAgentTool(
    "manage_excel_shapes",
    { host: "excel", action: "delete", shapeIndices: [1, 2] },
    {
      excelAdapter: mockExcelAdapter,
      requestUserConfirmation: async () => {
        excelShapePrompts += 1;
        return false;
      }
    }
  );
  assert.equal(excelShapePrompts, 2);
  assert.equal(bulkShapeCancelled.success, false);
  assert.equal(bulkShapeCancelled.cancelled, true);

  const bulkShapeApproved = await VstoAgentTools.executeAgentTool(
    "manage_excel_shapes",
    { host: "excel", action: "delete", shapeIndices: [1, 2] },
    { excelAdapter: mockExcelAdapter, requestUserConfirmation: async () => true }
  );
  assert.equal(bulkShapeApproved.success, true);
  assert.equal(calls[calls.length - 1].method, "manageExcelShapes");
  assert.deepEqual(calls[calls.length - 1].req.shapeIndices, [1, 2]);
});

test("vstoAdapters.js exposes captureVisualPreview and executeMailMerge with strict ES5 compliance", async () => {
  const vm = require("node:vm");
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoAdaptersCode = fs.readFileSync(path.join(vstoUiDir, "vstoAdapters.js"), "utf8");

  assert.doesNotMatch(vstoAdaptersCode, /\?\./);
  assert.doesNotMatch(vstoAdaptersCode, /\?\?/);
  assert.doesNotMatch(vstoAdaptersCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoAdaptersCode, /\.(?:finally|includes)\s*\(/);
  assert.doesNotMatch(vstoAdaptersCode, /\b(?:let|const|async|await)\b|=>/);

  const vstoCalls = [];
  const sandbox = {
    Promise,
    Object,
    Array,
    String,
    Boolean,
    Number,
    JSON,
    console,
    __vstoCall: (action, payload) => {
      vstoCalls.push({ action, payload });
      return Promise.resolve({ success: true, action });
    },
    __vstoOnEvent: () => () => {}
  };
  sandbox.window = sandbox;
  sandbox.globalThis = sandbox;

  vm.runInNewContext(vstoAdaptersCode, sandbox);
  const wordAdapter = sandbox.OfficeTools.WordEditAdapter;
  const excelAdapter = sandbox.OfficeTools.ExcelEditAdapter;

  assert.equal(typeof wordAdapter.captureVisualPreview, "function");
  assert.equal(typeof wordAdapter.executeMailMerge, "function");
  assert.equal(typeof excelAdapter.captureVisualPreview, "function");

  await wordAdapter.captureVisualPreview({ host: "word", target: "1" });
  await excelAdapter.captureVisualPreview({ host: "excel", target: "A1:F10", sheetName: "Sheet1" });
  await wordAdapter.executeMailMerge({ outputMode: "combinedDocx", outputPath: "C:\\out.docx" });

  assert.deepEqual(JSON.parse(JSON.stringify(vstoCalls)), [
    { action: "capture_visual_preview", payload: { host: "word", target: "1" } },
    { action: "capture_visual_preview", payload: { host: "excel", target: "A1:F10", sheetName: "Sheet1" } },
    { action: "word_mail_merge", payload: { outputMode: "combinedDocx", outputPath: "C:\\out.docx" } }
  ]);
});

test("VSTO UI officeAgentTools.js supports visual preview, SmartArt/Connector, mail merge, Excel data tools, and compactFormulas", async () => {
  const vstoToolsPath = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI", "src", "agent", "officeAgentTools.js");
  const vstoToolsCode = fs.readFileSync(vstoToolsPath, "utf8");

  assert.doesNotMatch(vstoToolsCode, /\?\./);
  assert.doesNotMatch(vstoToolsCode, /\?\?/);
  assert.doesNotMatch(vstoToolsCode, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoToolsCode, /\.(?:finally|includes)\s*\(/);

  const VstoAgentTools = require(vstoToolsPath);
  const byName = (name) => VstoAgentTools.TOOL_DEFINITIONS.find((t) => t.name === name);
  const geminiNames = VstoAgentTools.getGeminiToolsDeclaration()[0].functionDeclarations.map((t) => t.name);
  const openAiNames = VstoAgentTools.getOpenAIToolsDeclaration().map((t) => t.function.name);

  // 1. capture_visual_preview schema
  const previewTool = byName("capture_visual_preview");
  assert.ok(previewTool, "Missing capture_visual_preview");
  assert.ok(geminiNames.indexOf("capture_visual_preview") >= 0);
  assert.ok(openAiNames.indexOf("capture_visual_preview") >= 0);
  assert.deepEqual(previewTool.parameters.properties.host.enum, ["excel", "word"]);
  ["host", "target", "sheetName"].forEach((prop) => {
    assert.ok(previewTool.parameters.properties[prop], "capture_visual_preview missing " + prop);
  });

  // 2. word_mail_merge schema
  const mailMergeTool = byName("word_mail_merge");
  assert.ok(mailMergeTool, "Missing word_mail_merge");
  assert.ok(geminiNames.indexOf("word_mail_merge") >= 0);
  assert.ok(openAiNames.indexOf("word_mail_merge") >= 0);
  assert.deepEqual(mailMergeTool.parameters.properties.outputMode.enum, [
    "combinedDocx", "combinedPdf", "separateDocx", "separatePdf", "insertIntoActive"
  ]);
  [
    "templatePath", "dataFilePath", "records", "outputMode",
    "outputPath", "outputDirectory", "fileNamePattern", "separatorType", "overwriteExisting"
  ].forEach((prop) => {
    assert.ok(mailMergeTool.parameters.properties[prop], "word_mail_merge missing " + prop);
  });

  // 3. manage_word_shapes SmartArt + Connector actions & params
  const shapesTool = byName("manage_word_shapes");
  [
    "connect", "readSmartArt", "updateSmartArtNode", "addSmartArtNode", "deleteSmartArtNode"
  ].forEach((act) => {
    assert.ok(shapesTool.parameters.properties.action.enum.indexOf(act) >= 0, "manage_word_shapes missing action: " + act);
  });
  [
    "beginShapeIndex", "beginShapeName", "endShapeIndex", "endShapeName",
    "beginSite", "endSite", "inlineShapeIndex", "nodeIndex", "nodeText", "position"
  ].forEach((prop) => {
    assert.ok(shapesTool.parameters.properties[prop], "manage_word_shapes missing param: " + prop);
  });

  // 4. edit_excel_structure data transformation & consolidation actions & params
  const editStructTool = byName("edit_excel_structure");
  [
    "convertVietnameseEncoding", "normalizeDates", "splitColumn", "consolidateData"
  ].forEach((act) => {
    assert.ok(editStructTool.parameters.properties.action.enum.indexOf(act) >= 0, "edit_excel_structure missing action: " + act);
  });
  [
    "encoding", "targetDateFormat", "delimiter", "sourceSheets",
    "sourceFiles", "destinationSheet", "destinationCell", "includeSourceColumn"
  ].forEach((prop) => {
    assert.ok(editStructTool.parameters.properties[prop], "edit_excel_structure missing param: " + prop);
  });

  // 5. inspect_range compactFormulas
  const inspectTool = byName("inspect_range");
  assert.ok(inspectTool.parameters.properties.compactFormulas);
  assert.equal(inspectTool.parameters.properties.compactFormulas.type, "boolean");

  // 6. Routing & confirmation gates
  const calls = [];
  const mockWordAdapter = {
    captureVisualPreview: async (req) => {
      calls.push({ adapter: "word", method: "captureVisualPreview", req });
      return { success: true, imageBase64: "AAA" };
    },
    executeMailMerge: async (req) => {
      calls.push({ adapter: "word", method: "executeMailMerge", req });
      return { success: true, outputMode: req.outputMode };
    },
    manageWordShapes: async (req) => {
      calls.push({ adapter: "word", method: "manageWordShapes", req });
      return { success: true, action: req.action };
    }
  };
  const mockExcelAdapter = {
    captureVisualPreview: async (req) => {
      calls.push({ adapter: "excel", method: "captureVisualPreview", req });
      return { success: true, imageBase64: "BBB" };
    },
    editExcelStructure: async (req) => {
      calls.push({ adapter: "excel", method: "editExcelStructure", req });
      return { success: true, action: req.action };
    },
    inspectRangePaged: async (req) => {
      calls.push({ adapter: "excel", method: "inspectRangePaged", req });
      return { success: true, compactFormulas: req.compactFormulas };
    }
  };

  await VstoAgentTools.executeAgentTool("capture_visual_preview", { host: "word", target: "2" }, { wordAdapter: mockWordAdapter, excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].adapter, "word");
  assert.equal(calls[calls.length - 1].method, "captureVisualPreview");
  assert.equal(calls[calls.length - 1].req.target, "2");

  await VstoAgentTools.executeAgentTool("capture_visual_preview", { host: "excel", target: "A1:E20", sheetName: "Data" }, { wordAdapter: mockWordAdapter, excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].adapter, "excel");
  assert.equal(calls[calls.length - 1].method, "captureVisualPreview");
  assert.equal(calls[calls.length - 1].req.sheetName, "Data");

  await VstoAgentTools.executeAgentTool("manage_word_shapes", { host: "word", action: "connect", beginShapeIndex: 1, endShapeIndex: 2, beginSite: 3, endSite: 1 }, { wordAdapter: mockWordAdapter });
  assert.equal(calls[calls.length - 1].method, "manageWordShapes");
  assert.equal(calls[calls.length - 1].req.action, "connect");
  assert.equal(calls[calls.length - 1].req.beginShapeIndex, 1);

  await VstoAgentTools.executeAgentTool("manage_word_shapes", { host: "word", action: "addSmartArtNode", inlineShapeIndex: 1, nodeIndex: 2, nodeText: "Bước mới", position: "after" }, { wordAdapter: mockWordAdapter });
  assert.equal(calls[calls.length - 1].req.action, "addSmartArtNode");
  assert.equal(calls[calls.length - 1].req.nodeText, "Bước mới");

  await VstoAgentTools.executeAgentTool("edit_excel_structure", { host: "excel", action: "convertVietnameseEncoding", sheetName: "Data", targetAddress: "A1:D50", encoding: "tcvn3" }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "editExcelStructure");
  assert.equal(calls[calls.length - 1].req.action, "convertVietnameseEncoding");
  assert.equal(calls[calls.length - 1].req.encoding, "tcvn3");

  await VstoAgentTools.executeAgentTool("edit_excel_structure", { host: "excel", action: "consolidateData", sourceSheets: ["T1", "T2"], destinationSheet: "TongHop", destinationCell: "A1", includeSourceColumn: true }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].req.action, "consolidateData");
  assert.deepEqual(calls[calls.length - 1].req.sourceSheets, ["T1", "T2"]);
  assert.equal(calls[calls.length - 1].req.includeSourceColumn, true);

  await VstoAgentTools.executeAgentTool("inspect_range", { host: "excel", targetAddress: "A1:D100", compactFormulas: true }, { excelAdapter: mockExcelAdapter });
  assert.equal(calls[calls.length - 1].method, "inspectRangePaged");
  assert.equal(calls[calls.length - 1].req.compactFormulas, true);

  // word_mail_merge: combinedDocx without overwriteExisting runs without prompting; multi-file / insertIntoActive prompt
  let mergePrompts = 0;
  const combinedMerge = await VstoAgentTools.executeAgentTool(
    "word_mail_merge",
    { host: "word", outputMode: "combinedDocx", outputPath: "C:\\merged.docx", records: [{ Ten: "An" }] },
    {
      wordAdapter: mockWordAdapter,
      requestUserConfirmation: async () => {
        mergePrompts += 1;
        return false;
      }
    }
  );
  assert.equal(combinedMerge.success, true);
  assert.equal(mergePrompts, 0);

  for (const gatedMode of ["separateDocx", "separatePdf", "insertIntoActive"]) {
    const cancelledMerge = await VstoAgentTools.executeAgentTool(
      "word_mail_merge",
      { host: "word", outputMode: gatedMode, outputDirectory: "C:\\out", records: [{ Ten: "An" }] },
      {
        wordAdapter: mockWordAdapter,
        requestUserConfirmation: async () => {
          mergePrompts += 1;
          return false;
        }
      }
    );
    assert.equal(cancelledMerge.success, false);
    assert.equal(cancelledMerge.cancelled, true);
  }
  assert.equal(mergePrompts, 3);

  const approvedMerge = await VstoAgentTools.executeAgentTool(
    "word_mail_merge",
    { host: "word", outputMode: "separatePdf", outputDirectory: "C:\\out", fileNamePattern: "HD_{Ten}", records: [{ Ten: "An" }] },
    { wordAdapter: mockWordAdapter, requestUserConfirmation: async () => true }
  );
  assert.equal(approvedMerge.success, true);
  assert.equal(calls[calls.length - 1].method, "executeMailMerge");
  assert.equal(calls[calls.length - 1].req.outputMode, "separatePdf");

  // Verify synced word_mail_merge & inspect_range schemas
  const vstoDecls = VstoAgentTools.getOpenAIToolsDeclaration();
  const mailMergeDecl = vstoDecls.find((t) => t.function && t.function.name === "word_mail_merge");
  assert.ok(mailMergeDecl);
  assert.ok(mailMergeDecl.function.parameters.properties.outputMode.enum.indexOf("combinedPdf") >= 0);
  assert.match(mailMergeDecl.function.parameters.properties.fileNamePattern.description, /\{MaNV\}/);
  assert.match(mailMergeDecl.function.parameters.properties.separatorType.description, /sectionBreak/);
  const inspectDecl = vstoDecls.find((t) => t.function && t.function.name === "inspect_range");
  assert.match(inspectDecl.function.parameters.properties.compactFormulas.description, /sparseFormulas/);
});

test("VSTO taskpane.js collects excelSnapshots with argumentsJson fallback and renders reverse Excel undo button in strict ES5", () => {
  const vstoUiDir = path.join(root, "AI C# VSTO + WebView2", "src", "AiOffice.UI");
  const vstoTaskpane = fs.readFileSync(path.join(vstoUiDir, "taskpane.js"), "utf8");

  assert.doesNotMatch(vstoTaskpane, /\?\./);
  assert.doesNotMatch(vstoTaskpane, /\?\?/);
  assert.doesNotMatch(vstoTaskpane, /\bfetch\s*\(/);
  assert.doesNotMatch(vstoTaskpane, /\.(?:finally|includes)\s*\(/);

  const runAgentSlice = vstoTaskpane.slice(
    vstoTaskpane.indexOf("function runAgentChat("),
    vstoTaskpane.indexOf("function doCall(")
  );
  assert.ok(runAgentSlice.length > 0);
  assert.doesNotMatch(runAgentSlice, /\b(?:let|const|async|await)\b|=>/);
  assert.match(runAgentSlice, /parsedArgs\.blocks\.length\s*>\s*0/);
  assert.match(runAgentSlice, /var excelSnapshots\s*=\s*\[\]/);
  assert.match(runAgentSlice, /aItem\.argumentsJson/);
  assert.match(runAgentSlice, /JSON\.parse\(aItem\.argumentsJson\)/);
  assert.match(runAgentSlice, /aItem\.name\s*!==\s*["']write_vba_module["']/);
  assert.match(runAgentSlice, /typeof rawSnap\s*===\s*["']string["']\s*\?\s*rawSnap\s*:\s*JSON\.stringify\(rawSnap\)/);
  assert.match(runAgentSlice, /String\(currentHost\)\.toLowerCase\(\)\s*===\s*["']excel["']/);
  assert.match(runAgentSlice, /↩️ Hoàn tác thao tác Excel/);
  assert.match(runAgentSlice, /tools\.ExcelEditAdapter\.restoreRangeSnapshot\(entry\.snapshot\)/);
  assert.match(runAgentSlice, /remaining\.pop\(\)/);
  assert.match(runAgentSlice, /restoreNext\(\)/);
});





