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


