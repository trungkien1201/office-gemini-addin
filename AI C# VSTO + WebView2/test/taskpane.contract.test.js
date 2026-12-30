const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const test = require("node:test");
const vm = require("node:vm");

const uiRoot = path.join(__dirname, "..", "src", "AiOffice.UI");
const taskpane = fs.readFileSync(path.join(uiRoot, "taskpane.js"), "utf8");
const officePresets = fs.readFileSync(path.join(uiRoot, "officePresets.js"), "utf8");

function presetHarness(responses, initialHost) {
  function makeNode() {
    return {
      value: "", children: [], options: [], setAttribute() {},
      set textContent(value) { this.text = value; this.children = []; },
      get textContent() { return this.text; },
      appendChild(child) { this.children.push(child); },
      addEventListener(name, callback) { this[name] = callback; }
    };
  }
  const nodes = new Map();
  const node = id => {
    if (!nodes.has(id)) nodes.set(id, makeNode());
    return nodes.get(id);
  };
  const calls = [], chat = [], events = {}, confirmations = [];
  const context = { host: initialHost, key: "fixture-one", approve: false };
  const window = {
    crypto: { randomUUID: () => "scan-one" },
    __vstoOnEvent(name, listener) { events[name] = listener; },
    __vstoCall(action, payload, runId) {
      calls.push({ action, payload, runId });
      return Promise.resolve().then(() => responses[action](payload));
    },
    confirm(message) { confirmations.push(message); return context.approve; }
  };
  vm.runInNewContext(officePresets, { window, document: { getElementById: node, createElement: makeNode } });
  window.OfficePresets.init(() => context.host, (...args) => chat.push(args), () => context.key);
  node("office-presets").open = true;
  const settled = () => new Promise(resolve => setImmediate(resolve));
  return { node, calls, chat, events, confirmations, context, settled };
}

test("Word presets filter by host and discard a selection if the document changed", async () => {
  let respond;
  const h = presetHarness({
    office_presets_list: () => [
      { id: "excel-scan", name: "Quét", host: "excel", action: "quality" },
      { id: "word-summary", name: "Tóm tắt", host: "word", action: "wordSummary" }
    ],
    get_selection_text: () => new Promise(resolve => { respond = resolve; })
  }, "word");
  h.node("office-presets").toggle();
  await h.settled();
  assert.equal(h.node("preset-list").children.map(child => child.value).join(","), "word-summary");
  h.node("preset-list").value = "excel-scan";
  h.node("preset-run").onclick();
  assert.equal(h.calls.length, 1);
  h.node("preset-list").value = "word-summary";
  h.node("preset-run").onclick();
  await h.settled();
  assert.equal(h.calls[1].payload.documentKey, "fixture-one");
  h.context.key = "fixture-two";
  respond({ text: "Synthetic selection from the previous document." });
  await h.settled();
  assert.equal(h.chat.length, 0);
  h.node("preset-run").onclick();
  await h.settled();
  respond({ text: "Synthetic selection from the current document." });
  await h.settled();
  assert.equal(h.chat[0][1], "Synthetic selection from the current document.");
});

test("Excel preset runs locally and requires confirmation before one apply and Undo", async () => {
  const h = presetHarness({
    office_presets_list: () => [{ id: "excel-scan", name: "Quét", host: "excel", action: "quality", quality: { scope: "sheet" } }],
    excel_quality_scan: () => ({
      id: "report-one", sheetName: "Fixture", range: "A1:A2", complete: true, counts: { formula: 1 },
      totalCells: 2, scannedCells: 2, detailCount: 1, issues: [{ address: "A2", reason: "Formula error" }]
    }),
    excel_quality_preview: () => ({ id: "plan-one", documentName: "Fixture.xlsx", sheetName: "Fixture", range: "A1:A2", cells: 1 }),
    excel_quality_apply: () => ({ success: true, message: "Applied", details: { snapshot: "undo-one" } }),
    excel_restore_snapshot: () => ({ success: true, message: "Restored" })
  }, "excel");
  h.node("office-presets").toggle();
  await h.settled();
  h.node("preset-list").value = "excel-scan";
  h.node("preset-run").onclick();
  await h.settled();
  assert.equal(h.calls[1].runId, "quality-scan-one");
  assert.equal(h.chat.length, 0);
  const result = h.node("quality-results");
  const check = result.children.find(child => child.children[0]?.value === "formula").children[0];
  check.checked = true;
  check.onchange();
  const preview = result.children.find(child => child.textContent === "Xem trước thay đổi");
  preview.onclick();
  await h.settled();
  assert.match(h.confirmations[0], /Fixture\.xlsx · Fixture · A1:A2/);
  assert.equal(h.calls.filter(call => call.action === "excel_quality_apply").length, 0);
  h.context.approve = true;
  preview.onclick();
  preview.onclick();
  await h.settled();
  assert.equal(h.calls.filter(call => call.action === "excel_quality_apply").length, 1);
  result.children.find(child => child.textContent === "Hoàn tác lần áp dụng").onclick();
  await h.settled();
  assert.equal(h.calls.at(-1).payload.snapshot, "undo-one");
});

test("Full Agent authority is checked by default and forwarded per run", () => {
  const html = fs.readFileSync(path.join(uiRoot, "taskpane.html"), "utf8");
  const adapters = fs.readFileSync(path.join(uiRoot, "vstoAdapters.js"), "utf8");
  assert.match(html, /id="cb-agent-auto-apply" checked/);
  assert.match(taskpane, /agentAutoApply\.disabled = !agentMode\.checked/);
  assert.match(taskpane, /agentAutoApply: agentAutoApply/);
  assert.match(adapters, /agentAutoApply: options\.agentAutoApply === true/);
  assert.match(adapters, /interactiveConfirm: !!confirmHandler/);
});
const start = taskpane.indexOf("        var hasDocReplace = false;");
const end = taskpane.indexOf("        if (hasDocReplace &&", start);

function undoStatus(actionsTaken, currentHost = "word") {
  const children = [];
  vm.runInNewContext(taskpane.slice(start, end), {
    result: { actionsTaken },
    currentHost,
    chatContainer: { appendChild: function (child) { children.push(child); } },
    document: { createElement: function () { return {}; } }
  });
  return children;
}

test("Word local edits show one native Undo status for successful edits", function () {
  const result = { success: true, supportsWordNativeUndo: true };
  const actions = [
    { name: "edit_word_paragraphs", result },
    { name: "word_mail_merge", result }
  ];
  const entries = undoStatus(actions);
  assert.equal(entries.length, 1);
  assert.match(entries[0].textContent, /Ctrl\+Z/);
  assert.equal(undoStatus(actions, "excel").length, 0);
  assert.equal(undoStatus([{ name: "manage_word_shapes", result: { success: false } }]).length, 0);
});

test("Word replace keeps its existing undo box without duplicate native status", function () {
  assert.equal(undoStatus([
    { name: "edit_word_table", result: { success: true, supportsWordNativeUndo: true } },
    { name: "write_range_data", argumentsJson: '{"mode":"replaceDocument"}', result: { success: true, wordUndoId: "op-1" } }
  ]).length, 0);
  assert.match(taskpane.slice(end), /undoLastDocumentReplace\(wordUndoId\)/);
  assert.match(taskpane.slice(end), /undoRes\.success !== true/);
});

test("direct destructive Office requests only use their matching confirmation event", async () => {
  const calls = [];
  let listener;
  let answer;
  const context = { documentKey: "word-1" };
  const root = {
    Office: { context: { document: context } },
    __vstoOnEvent(name, handler) {
      if (name === "office_write_confirm_request") listener = handler;
      return () => { listener = null; };
    },
    confirm() { return true; },
    __vstoCall(action, payload) {
      calls.push({ action, payload });
      if (action === "word_replace_selection") return new Promise(resolve => { answer = resolve; });
      return Promise.resolve({ success: true });
    }
  };
  vm.runInNewContext(fs.readFileSync(path.join(uiRoot, "vstoAdapters.js"), "utf8"), { window: root });
  const result = root.OfficeTools.WordEditAdapter.applyReplaceSelection("New text");
  const scope = calls[0].payload.confirmationScope;
  assert.equal(calls[0].payload.documentKey, "word-1");
  listener({ id: "unrelated", scope: "different" });
  assert.equal(calls.length, 1);
  context.documentKey = "word-2";
  listener({ id: "expected", scope }, { runId: "expected-run" });
  assert.equal(calls[1].action, "resolve_agent_confirmation");
  assert.equal(calls[1].payload.approved, false);
  assert.equal(calls[1].payload.runId, "expected-run");
  answer({ success: false });
  assert.equal((await result).success, false);
  assert.equal(listener, null);
});

test("VSTO task pane respects the Office 2019 syntax restrictions", function () {
  assert.doesNotMatch(taskpane, /\?\.|\?\?|\bfetch\s*\(|\.(?:includes|finally)\s*\(/);
});

function chatHarness() {
  const makeElement = () => ({
    style: {},
    children: [],
    appendChild(child) { this.children.push(child); },
    setAttribute() {},
    addEventListener(name, callback) { this[name] = callback; },
  });
  const container = makeElement();
  container.querySelector = () => null;
  const state = {
    currentChatList: [],
    MAX_CHAT_TURNS: 30,
    currentHost: "Word",
    document: { createElement: makeElement },
    getElement: () => container,
    saveChatHistory() {},
    getDocumentStorageKey: () => "current-doc",
    dispatchChatQuery() {},
    safeTrim: value => value ? String(value).trim() : "",
    formatChatMarkdown: text => text,
    processMermaidContainers() {},
    renderDiffCard: () => ({ card: { className: "test-action-card" } }),
    window: { OfficeTools: { ActionSchema: {
      parseAIResponse(text) {
        return text === "JSON" ? { hasActions: true, actions: [{ type: "replaceSelection" }] } : null;
      }
    } } }
  };
  vm.createContext(state);
  vm.runInContext(taskpane.slice(
    taskpane.indexOf("  function isAgentResultTag("),
    taskpane.indexOf("  function enterUserEditMode(")
  ), state);
  vm.runInContext(taskpane.slice(
    taskpane.indexOf("  function activeChatVersion("),
    taskpane.indexOf("  function saveBackgroundDocMessage(")
  ), state);
  return state;
}

test("completed agent summary about a lesson plan never becomes a selection replacement", () => {
  const chat = chatHarness();
  const row = chat.appendChatBubble("Đã xóa cột sáng/chiều trong kế hoạch dạy học.", "ai", "AI Agent (6 bước)");
  assert.equal(row._msgItem.actions, null);
  assert.equal(row.children.some(child => child.className === "test-action-card"), false);
  chat.addBranchVersionToMsg(row._msgItem, "JSON", null, "AI Agent • Đã kiểm định (6 bước)");
  assert.equal(row._msgItem.versions[1].actions, null);
});

test("only chat proposals authorized by the native write route render action cards", () => {
  const chat = chatHarness();
  const stored = {
    id: "old_agent",
    sender: "ai",
    text: "Đã xóa cột trong kế hoạch dạy học.",
    contextTag: "AI Agent (6 bước)",
    actions: [{ type: "replaceSelection" }],
  };
  const restored = chat.appendChatBubble(stored.text, stored.sender, stored.contextTag, stored.actions, true, null, stored);
  assert.equal(restored.children.some(child => child.className === "test-action-card"), false);
  const ordinary = chat.appendChatBubble("KẾ HOẠCH BÀI DẠY", "ai", "Word");
  assert.equal(ordinary._msgItem.actions, null);
  const confirmedIntent = chat.appendChatBubble("Đề xuất chèn", "ai", "Word", [{ type: "replaceSelection" }],
    false, null, null, null, { officeIntent: "write" });
  assert.equal(confirmedIntent.children.some(child => child.className === "test-action-card"), true);
});

test("a partial Agent report keeps location and Undo guidance as text only", () => {
  const chat = chatHarness();
  const report = "Đã áp dụng một phần. Kế hoạch dạy học: Sheet1!D2 có lỗi #DIV/0!. Dùng Hoàn tác Excel.";
  const row = chat.appendChatBubble(report, "ai", "AI Agent (2 bước)");
  assert.equal(row._msgItem.text, report);
  assert.equal(row._msgItem.actions, null);
  assert.equal(row.children.some(child => child.className === "test-action-card"), false);
});

test("an applied write with verification errors is a warning in Agent activity", () => {
  const start = taskpane.indexOf("            var isOk = ev.result &&");
  const end = taskpane.indexOf('          } else if (ev.type === "auditor_start")', start);
  const steps = [];
  vm.runInNewContext(taskpane.slice(start, end), {
    ev: { turn: 2, name: "apply_formula_plan", result: { success: true,
      writeCheck: { verified: false, summary: "Sheet1!D2: #DIV/0!" } } },
    activity: { pushStep: (...args) => steps.push(args), setHeadline() {} },
    escapeHtml: value => value
  });
  assert.match(steps[0][1], /Sheet1!D2/);
  assert.equal(steps[0][2], "warn");
});

test("Agent checkpoint dispatches continuation only once and keeps Retry independent", () => {
  const chat = chatHarness();
  const calls = [];
  let active = "current-doc";
  chat.getDocumentStorageKey = () => active;
  chat.dispatchChatQuery = (...args) => calls.push(args);
  const row = chat.appendChatBubble("Dừng ở lượt 35.", "ai", "AI Agent (35 bước)", null, false, null, null, "cp-1");
  const button = row.children.find(child => child.textContent === "Tiếp tục phần còn lại");
  assert.ok(button);
  active = "other-doc";
  button.click();
  assert.equal(calls.length, 0);
  active = "current-doc";
  button.click();
  button.click();
  assert.equal(calls.length, 1);
  assert.equal(calls[0][2].continuationId, "cp-1");
  assert.equal(calls[0][2].skipUserBubble, true);
  assert.equal(button.disabled, true);
});

test("session chat retains 30 complete pairs plus a pending user and sends only text", () => {
  const chat = chatHarness();
  const legacy = Array.from({ length: 32 }, (_, n) => [
    { id: "q" + n, sender: "user", text: "Câu " + n, attachments: [{ base64: "OLD_IMAGE" }] },
    { id: "a" + n, sender: "ai", text: "Bản chép " + n + "\nDòng 2" }
  ]).flat();
  legacy.push({ id: "pending", sender: "user", text: "Câu mới" });
  const persisted = JSON.parse(chat.serializeChatHistory(legacy));
  assert.equal(persisted.length, 61);
  assert.equal(persisted[0].id, "q2");
  assert.equal(persisted.at(-1).id, "pending");
  assert.equal(persisted[0].attachments[0].base64, "OLD_IMAGE");
  const outgoing = chat.chatHistoryForModel(persisted, persisted.length);
  assert.equal(outgoing.length, 30);
  assert.equal(outgoing.at(-1).assistant, "Bản chép 31\nDòng 2");
  assert.doesNotMatch(JSON.stringify(outgoing), /OLD_IMAGE|pending/);
});

test("history uses the selected version and pairs delayed replies by question ID", () => {
  const chat = chatHarness();
  const first = { id: "first", sender: "user", activeVersionIndex: 1, versions: [{ text: "original" }, { text: "edited" }] };
  const second = { id: "second", sender: "user", text: "next" };
  const late = { sender: "ai", versions: [{ text: "old reply", turn: { questionId: "first", questionVersion: 0, completed: true } },
    { text: "new reply", turn: { questionId: "first", questionVersion: 1, completed: true } }], activeVersionIndex: 1 };
  const failed = { sender: "ai", versions: [{ text: "failed", turn: { questionId: "second", questionVersion: 0, completed: false } }] };
  chat.currentChatList = [first, second, failed, late];
  assert.equal(chat.chatQuestionForReply(late), first);
  assert.deepEqual(JSON.parse(JSON.stringify(chat.chatHistoryForModel(chat.currentChatList, 4))),
    [{ user: "edited", assistant: "new reply" }]);
  late.activeVersionIndex = 0;
  assert.equal(chat.chatHistoryForModel(chat.currentChatList, 4).length, 0);
});

function conversationHarness() {
  const chat = chatHarness();
  let active = "word-doc";
  const chatContainer = chat.getElement("chat-messages");
  const send = {};
  const requests = [];
  const stored = new Map();
  Object.assign(chat, {
    getDocumentStorageKey: () => active,
    setActive: key => { active = key; },
    getElement: id => id === "chat-messages" ? chatContainer : (id === "btn-send-chat" ? send : null),
    cleanupConfirmBoxes() {},
    showToast() {},
    renderChatAttachmentTray() {},
    formatFileSize: () => "1 KB",
    createInlineChatActivity: () => ({ detach() {}, dispose() {}, mount() {}, pushStep() {}, setHeadline() {} }),
    createAgentRunLog: () => ({ panel: {}, finish() {} }),
    preferences: { provider: "9router", routerModel: "gpt-test" },
    requireSessionKey: () => "fake",
    requestJson: (url, body, success) => requests.push({ url, body, success }),
    DEFAULT_CHAT_WELCOME_HTML: "welcome",
    chatRevisions: Object.create(null),
    sessionChatByDocument: Object.create(null),
    localStorage: { getItem: key => stored.get(key), setItem: (key, value) => stored.set(key, value), removeItem: key => stored.delete(key) },
  });
  chat.window.OfficeTools.ActionSchema.parseAIResponse = text => ({ message: text, hasActions: false, actions: [] });
  chat.window.crypto = require("node:crypto").webcrypto;
  chat.window.__vstoCall = (action, body) => {
    if (action === "get_shared_config") return Promise.resolve({ provider: "9router", routerModel: "gpt-test" });
    return new Promise(success => requests.push({ url: action, body, success }));
  };
  vm.runInContext(fs.readFileSync(path.join(uiRoot, "vstoAdapters.js"), "utf8"), chat);
  for (const [from, to] of [["aiPayload", "callWebLookup"], ["dispatchChatQuery", "escapeHtml"], ["resetChatUiToWelcome", "isAgentResultTag"]]) {
    vm.runInContext(taskpane.slice(taskpane.indexOf("  function " + from + "("), taskpane.indexOf("  function " + to + "(")), chat);
  }
  return { chat, requests, stored };
}

test("Chat and Agent share the transcript, and New Chat discards a stale response", async () => {
  const { chat, requests, stored } = conversationHarness();
  const wait = () => new Promise(resolve => setImmediate(resolve));
  const chatOptions = { includeContext: false, agentMode: false };
  chat.dispatchChatQuery("Chuyển text", [{ name: "source.png", type: "image", base64: "OLD_IMAGE" }], chatOptions);
  assert.equal(requests[0].body.files[0].base64, "OLD_IMAGE");
  requests[0].success({ text: "Bản chép đầy đủ\nĐiều 2." });
  chat.dispatchChatQuery("chèn vào Word cho tôi", [], { includeContext: false, agentMode: true });
  await wait();
  assert.equal(requests[1].url, "run_agent_loop");
  assert.deepEqual(JSON.parse(JSON.stringify(requests[1].body.conversationHistory)),
    [{ user: "Chuyển text", assistant: "Bản chép đầy đủ\nĐiều 2." }]);
  assert.doesNotMatch(JSON.stringify(requests[1].body), /OLD_IMAGE/);
  requests[1].success({ finalMessage: "Đã chèn.", completed: true, success: true, actionsTaken: [] });
  await wait();
  chat.dispatchChatQuery("tiếp", [], chatOptions);
  assert.equal(requests[2].body.conversationHistory[1].assistant, "Đã chèn.");
  assert.ok(chat.sessionChatByDocument["word-doc"]);
  assert.equal(stored.size, 0);
  chat.clearDocumentChat();
  assert.equal(chat.sessionChatByDocument["word-doc"], undefined);
  requests[2].success({ text: "Phản hồi cũ" });
  chat.dispatchChatQuery("cuộc chat mới", [], chatOptions);
  assert.equal(requests[3].body.conversationHistory.length, 0);
  assert.equal(stored.size, 0);
  assert.doesNotMatch(chat.sessionChatByDocument["word-doc"] || "", /Phản hồi cũ|Bản chép/);
});

test("a background reply stays with its document even if native settings are stale", () => {
  const { chat, requests } = conversationHarness();
  const opts = { includeContext: false, agentMode: false };
  chat.Office = { context: { document: { documentKey: "word-doc", settings: { get: () => "[]" } } } };
  chat.dispatchChatQuery("Văn bản A", [], opts);
  chat.setActive("other-doc");
  chat.loadChatHistory();
  requests[0].success({ text: "Bản chép A" });
  chat.dispatchChatQuery("Câu ở tài liệu B", [], opts);
  const secondDocRequest = requests.find(request => request.body.prompt === "Câu ở tài liệu B");
  assert.equal(secondDocRequest.body.conversationHistory.length, 0);
  chat.setActive("word-doc");
  chat.loadChatHistory();
  chat.dispatchChatQuery("Chèn văn bản A", [], opts);
  const firstDocRequest = requests.find(request => request.body.prompt === "Chèn văn bản A");
  assert.equal(firstDocRequest.body.conversationHistory[0].assistant, "Bản chép A");
});

test("VSTO Agent forwards extracted attachments separately and skips the eager Office read", () => {
  assert.match(taskpane, /continuationGoal: text,\s*attachmentText: attachedTextParts\.join\(/);
  assert.match(taskpane, /attachmentCount: sentAttachments\.length/);
  assert.match(taskpane, /else runAgentChat\(text, attachmentTag, filesForAI, initialActivity\)/);
  const adapter = fs.readFileSync(path.join(uiRoot, "vstoAdapters.js"), "utf8");
  assert.match(adapter, /attachmentText: options\.attachmentText/);
  assert.match(adapter, /attachmentCount: options\.attachmentCount/);
});

test("VSTO has a single native Agent and no JavaScript Agent fallback", () => {
  const html = fs.readFileSync(path.join(uiRoot, "taskpane.html"), "utf8");
  assert.doesNotMatch(html, /src\/agent\//);
  assert.equal(fs.existsSync(path.join(uiRoot, "src", "agent", "officeAgentLoop.js")), false);
  const adapter = fs.readFileSync(path.join(uiRoot, "vstoAdapters.js"), "utf8");
  assert.match(adapter, /vstoCall\("run_agent_loop"/);
});

test("Word layout metadata stays out of the visible transcript and follows its chat turn", () => {
  const { chat, requests } = conversationHarness();
  const opts = { includeContext: false, agentMode: false };
  const wordLayoutId = "9".repeat(32);
  chat.dispatchChatQuery("Chỉ đọc ảnh", [{ name: "picture.png", type: "image", base64: "OLD_IMAGE" }], opts);
  requests[0].success({ text: "QUYẾT ĐỊNH", officeIntent: "read", wordLayoutId });
  const visible = chat.currentChatList.at(-1);
  assert.equal(visible.text, "QUYẾT ĐỊNH");
  assert.equal(visible.versions[0].turn.wordLayoutId, wordLayoutId);
  chat.dispatchChatQuery("Chèn vào Word", [], opts);
  const pair = requests[1].body.conversationHistory[0];
  assert.equal(pair.assistant, "QUYẾT ĐỊNH");
  assert.equal(pair.wordLayoutId, wordLayoutId);
  assert.doesNotMatch(JSON.stringify(requests[1].body), /OLD_IMAGE/);
});

test("Excel source references follow the completed chat turn without forwarding its image", () => {
  const { chat, requests } = conversationHarness();
  const opts = { includeContext: false, agentMode: false };
  const excelSourceId = "e".repeat(32);
  chat.dispatchChatQuery("Chỉ đọc ảnh", [{ name: "bill.png", type: "image", base64: "OLD_EXCEL_IMAGE" }], opts);
  requests[0].success({ text: "Mã: 0901234567", officeIntent: "read", excelSourceId });
  const visible = chat.currentChatList.at(-1);
  assert.equal(visible.text, "Mã: 0901234567");
  assert.equal(visible.versions[0].turn.excelSourceId, excelSourceId);
  chat.dispatchChatQuery("Điền vào sheet hiện tại", [], opts);
  assert.equal(requests[1].body.conversationHistory[0].excelSourceId, excelSourceId);
  assert.doesNotMatch(JSON.stringify(requests[1].body), /OLD_EXCEL_IMAGE/);
});

test("chat transcript, attachment text and proposals stay in session memory", () => {
  const { chat, requests, stored } = conversationHarness();
  chat.dispatchChatQuery("Chỉ đọc ảnh", [{ name: "sample.png", type: "image", base64: "TEST_IMAGE", textContent: "TEST_TEXT" }],
    { includeContext: false, agentMode: false });
  requests[0].success({ text: "TEST_TRANSCRIPT", officeIntent: "read" });
  assert.match(chat.sessionChatByDocument["word-doc"], /TEST_TRANSCRIPT/);
  assert.equal(stored.size, 0);
  assert.equal(requests.some(request => request.url === "doc_settings_set"), false);
});

test("native DOCX section import does not reset the font or size of the inserted range", () => {
  const source = fs.readFileSync(path.join(uiRoot, "..", "AiOffice.WordAddin", "WordComExecutor.cs"), "utf8");
  const start = source.indexOf("public Task<HostActionResult> InsertDocxSectionAsync");
  const end = source.indexOf("public Task<HostActionResult> InsertImageWithOptionsAsync", start);
  assert.ok(start >= 0 && end > start);
  const section = source.slice(start, end);
  assert.match(section, /targetRange\.InsertFile\(sourceDocxPath/);
  assert.doesNotMatch(section, /insertedRange\.Font\.(?:Name|Size)\s*=/);
});

test("read and draft chat never turn model text, JSON, or restored drafts into a write", () => {
  const { chat, requests } = conversationHarness();
  vm.runInContext(fs.readFileSync(path.join(uiRoot, "src", "actionSchema.js"), "utf8"), chat);
  chat.window.OfficeTools.ActionSchema = chat.OfficeTools.ActionSchema;
  const opts = { includeContext: false, agentMode: false };
  const lesson = "# KẾ HOẠCH BÀI DẠY\nHoạt động của giáo viên";
  const raw = JSON.stringify({ message: "Chèn", actions: [{ type: "replaceSelection", newText: lesson }] });
  chat.dispatchChatQuery("Đọc tài liệu", [], opts);
  assert.equal(requests[0].body.chatGoal, "Đọc tài liệu");
  requests[0].success({ text: raw, officeIntent: "read" });
  assert.equal(chat.currentChatList.at(-1).actions, null);
  assert.equal(chat.currentChatList.at(-1).text, raw);
  chat.dispatchChatQuery("Soạn bản nháp", [], opts);
  requests[1].success({ text: lesson, officeIntent: "draft" });
  assert.equal(chat.currentChatList.at(-1).actions, null);
  chat.dispatchChatQuery("Chèn nội dung vào Word", [], opts);
  requests[2].success({ text: raw, officeIntent: "write" });
  assert.equal(chat.currentChatList.at(-1).actions[0].type, "replaceSelection");
  chat.dispatchChatQuery("Chèn vào Word", [], opts);
  requests[3].success({ text: JSON.stringify({ message: "Bản nháp", lessonPlan: lesson }), officeIntent: "write" });
  assert.equal(chat.currentChatList.at(-1).actions.length, 0);
});

test("Agent diagnostics omit raw tool content and keep the late error stage", () => {
  const fakeElement = () => ({ style: {}, children: [],
    appendChild(child) { this.children.push(child); }, addEventListener() {} });
  const context = { document: { createElement: fakeElement }, copyTextToClipboard() {} };
  vm.createContext(context);
  vm.runInContext(taskpane.slice(taskpane.indexOf("  function createAgentRunLog("),
    taskpane.indexOf("  function copyTextToClipboard(")), context);
  const log = context.createAgentRunLog();
  log.record({ type: "source_stage", message: "attachment_source" });
  log.record({ type: "tool_result", name: "edit_word_table", result: { success: true, message: "SECRET CONTENT" } });
  log.record({ type: "run_error", name: "edit_word_table", message: "document_check", errorType: "0x800A1098", summary: "API KEY" });
  const output = log.panel.children[1].textContent;
  assert.match(output, /Đọc nguồn đính kèm/);
  assert.match(output, /Xác định tài liệu hoạt động.*0x800A1098/);
  assert.doesNotMatch(output, /SECRET CONTENT|API KEY/);
});
