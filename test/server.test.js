const assert = require("node:assert/strict");
const fs = require("node:fs");
const path = require("node:path");
const { Readable } = require("node:stream");
const test = require("node:test");
const {
  buildChatRequest,
  buildModelsRequest,
  createConfig,
  createRequestHandler,
  extractModelIds,
  extractSources
} = require("../server");

function runRequest(handler, options) {
  return new Promise(resolve => {
    // IncomingMessage supplies Buffer chunks; mirror that behavior in the offline harness.
    const request = Readable.from([Buffer.from(options.body || "", "utf8")]);
    request.method = options.method || "POST";
    request.url = options.url;
    request.headers = options.headers || {};
    const response = {
      headers: {},
      writableEnded: false,
      setHeader(name, value) { this.headers[name.toLowerCase()] = value; },
      writeHead(statusCode, headers) {
        this.statusCode = statusCode;
        Object.assign(this.headers, Object.fromEntries(Object.entries(headers || {}).map(([name, value]) => [name.toLowerCase(), value])));
      },
      end(body) {
        this.writableEnded = true;
        resolve({ body: body || "", headers: this.headers, statusCode: this.statusCode });
      }
    };
    handler(request, response);
  });
}

test("chat proxy ignores client baseUrl and only selects an allowlisted model", () => {
  const config = createConfig({ PORT: "3000" });
  const upstream = buildChatRequest({
    provider: "google",
    apiKey: "test-key",
    baseUrl: "https://attacker.invalid/v1",
    model: "gemini-2.5-flash",
    prompt: "Kiem tra"
  }, config);

  assert.equal(upstream.url, "https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent");
  assert.doesNotMatch(upstream.url, /attacker|test-key/);
  assert.throws(() => buildChatRequest({
    provider: "google",
    apiKey: "test-key",
    model: "unapproved-model",
    prompt: "Kiem tra"
  }, config), /Model không nằm trong danh sách/);
});

test("9router accepts a safe user-selected model without accepting a client endpoint", () => {
  const config = createConfig({ PORT: "3000", NINE_ROUTER_BASE_URL: "http://127.0.0.1:20128/v1" });
  const upstream = buildChatRequest({
    provider: "9router",
    apiKey: "test-key",
    baseUrl: "https://attacker.invalid/v1",
    model: "ag/gemini-3.7-flash-high",
    prompt: "Kiem tra"
  }, config);

  assert.equal(upstream.url, "http://127.0.0.1:20128/v1/chat/completions");
  assert.equal(upstream.body.model, "ag/gemini-3.7-flash-high");
  assert.throws(() => buildChatRequest({
    provider: "9router", apiKey: "test-key", model: "https://attacker.invalid/model", prompt: "Kiem tra"
  }, config), /ký tự không hợp lệ/);
});

test("buildChatRequest supports multiple attached files for Google and 9router", () => {
  const config = createConfig({ PORT: "3000", NINE_ROUTER_BASE_URL: "http://127.0.0.1:20128/v1" });
  const sampleBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=";
  const files = [
    { name: "test1.png", mime: "image/png", base64: sampleBase64 },
    { name: "doc.pdf", mime: "application/pdf", base64: "JVBERi0xLjQKJcOkw7zDtsOfCjIgMCBvYmoK" }
  ];

  // Google provider: parts should have text and 2 inline_data objects
  const googleReq = buildChatRequest({
    provider: "google",
    apiKey: "test-key",
    model: "gemini-2.5-flash",
    prompt: "Doc file nay",
    files: files
  }, config);

  assert.equal(googleReq.body.contents[0].parts.length, 3);
  assert.equal(googleReq.body.contents[0].parts[0].text, "Doc file nay");
  assert.equal(googleReq.body.contents[0].parts[1].inline_data.mime_type, "image/png");
  assert.equal(googleReq.body.contents[0].parts[2].inline_data.mime_type, "application/pdf");

  // 9router provider: messages[0].content should have text and 2 image_url objects
  const routerReq = buildChatRequest({
    provider: "9router",
    apiKey: "test-key",
    model: "ag/gemini-3.7-flash-high",
    prompt: "Doc file nay",
    files: files
  }, config);

  const content = routerReq.body.messages[0].content;
  assert.ok(Array.isArray(content));
  assert.equal(content.length, 3);
  assert.equal(content[0].text, "Doc file nay");
  assert.equal(content[1].type, "image_url");
  assert.match(content[1].image_url.url, /^data:image\/png;base64,/);
  assert.equal(content[2].type, "image_url");
  assert.match(content[2].image_url.url, /^data:application\/pdf;base64,/);
});

test("web lookup returns Gemini grounding sources and a server timestamp without a live call", async () => {
  const requests = [];
  const fakeFetch = async (url, options) => {
    requests.push({ options, url });
    return {
      ok: true,
      status: 200,
      json: async () => ({
        candidates: [{
          content: { parts: [{ text: "Ty gia da duoc cap nhat." }] },
          groundingMetadata: {
            groundingChunks: [
              { web: { title: "Ngan hang Nha nuoc", uri: "https://sbv.gov.vn/ty-gia" } },
              { web: { title: "Ngan hang Nha nuoc", uri: "https://sbv.gov.vn/ty-gia" } }
            ]
          }
        }]
      })
    };
  };
  const handler = createRequestHandler(createConfig({ PORT: "3000" }, fakeFetch));
  const result = await runRequest(handler, {
    url: "/api/web-lookup",
    headers: { origin: "https://localhost:3000" },
    body: JSON.stringify({ apiKey: "test-key", model: "gemini-2.5-flash", query: "Ty gia hom nay" })
  });
  const data = JSON.parse(result.body);

  assert.equal(result.statusCode, 200);
  assert.equal(result.headers["access-control-allow-origin"], "https://localhost:3000");
  assert.equal(data.text, "Ty gia da duoc cap nhat.");
  assert.equal(data.sources.length, 1);
  assert.match(data.lookedUpAt, /^\d{4}-\d{2}-\d{2}T/);
  assert.equal(requests.length, 1);
  assert.doesNotMatch(requests[0].url, /test-key/);
  assert.equal(requests[0].options.headers["x-goog-api-key"], "test-key");
  assert.deepEqual(JSON.parse(requests[0].options.body).tools, [{ google_search: {} }]);
});

test("web lookup rejects a non-allowlisted origin before forwarding", async () => {
  let wasCalled = false;
  const handler = createRequestHandler(createConfig({ PORT: "3000" }, async () => {
    wasCalled = true;
    throw new Error("must not run");
  }));
  const result = await runRequest(handler, {
    url: "/api/web-lookup",
    headers: { origin: "https://untrusted.invalid" },
    body: JSON.stringify({ apiKey: "test-key", query: "Ty gia" })
  });

  assert.equal(result.statusCode, 403);
  assert.equal(wasCalled, false);
  assert.equal(result.headers["access-control-allow-origin"], undefined);
});

test("source extraction keeps only distinct HTTP(S) sources", () => {
  const sources = extractSources({
    candidates: [{
      groundingMetadata: {
        groundingChunks: [
          { web: { uri: "javascript:alert(1)", title: "Khong hop le" } },
          { web: { uri: "https://example.test/source", title: "Nguon hop le" } },
          { web: { uri: "https://example.test/source", title: "Trung lap" } }
        ]
      }
    }]
  });

  assert.deepEqual(sources, [{ title: "Nguon hop le", url: "https://example.test/source" }]);
});

test("extractModelIds parses OpenAI and array model formats and filters invalid ids", () => {
  const openAiFormat = {
    object: "list",
    data: [
      { id: "ag/gemini-3.7-flash-high", object: "model" },
      { id: "gemini-2.5-pro", object: "model" },
      { id: "ag/gemini-3.7-flash-high", object: "model" }, // duplicate
      { id: "invalid model with spaces", object: "model" },
      { id: "", object: "model" }
    ]
  };
  assert.deepEqual(extractModelIds(openAiFormat), ["ag/gemini-3.7-flash-high", "gemini-2.5-pro"]);

  const arrayFormat = ["claude-3-7-sonnet", "gpt-4o"];
  assert.deepEqual(extractModelIds(arrayFormat), ["claude-3-7-sonnet", "gpt-4o"]);
  assert.deepEqual(extractModelIds(null), []);
});

test("/api/models forwards to 9router with authorization and returns list of model ids", async () => {
  const requests = [];
  const fakeFetch = async (url, options) => {
    requests.push({ options, url });
    return {
      ok: true,
      status: 200,
      json: async () => ({
        object: "list",
        data: [
          { id: "ag/gemini-3.7-flash-high" },
          { id: "ag/claude-sonnet-4-6" }
        ]
      })
    };
  };
  const handler = createRequestHandler(createConfig({ PORT: "3000", NINE_ROUTER_BASE_URL: "http://127.0.0.1:20128/v1" }, fakeFetch));
  const result = await runRequest(handler, {
    url: "/api/models",
    headers: { origin: "https://localhost:3000" },
    body: JSON.stringify({ provider: "9router", apiKey: "test-router-key" })
  });
  const data = JSON.parse(result.body);

  assert.equal(result.statusCode, 200);
  assert.deepEqual(data.models, ["ag/gemini-3.7-flash-high", "ag/claude-sonnet-4-6"]);
  assert.equal(requests.length, 1);
  assert.equal(requests[0].url, "http://127.0.0.1:20128/v1/models");
  assert.equal(requests[0].options.method, "GET");
  assert.equal(requests[0].options.headers.Authorization, "Bearer test-router-key");

  // Also verify GET /api/models works
  const getResult = await runRequest(handler, {
    method: "GET",
    url: "/api/models",
    headers: { origin: "https://localhost:3000" }
  });
  const getData = JSON.parse(getResult.body);
  assert.equal(getResult.statusCode, 200);
  assert.deepEqual(getData.models, ["ag/gemini-3.7-flash-high", "ag/claude-sonnet-4-6"]);
});

test("/api/models returns googleModels list directly when provider is google", async () => {
  const handler = createRequestHandler(createConfig({ PORT: "3000" }));
  const result = await runRequest(handler, {
    url: "/api/models",
    headers: { origin: "https://localhost:3000" },
    body: JSON.stringify({ provider: "google" })
  });
  const data = JSON.parse(result.body);

  assert.equal(result.statusCode, 200);
  assert.deepEqual(data.models, ["gemini-2.5-flash", "gemini-2.0-flash"]);
});

test("only the explicit adapter asset path is served from src", async () => {
  const handler = createRequestHandler(createConfig({ PORT: "3000" }));
  const allowed = await runRequest(handler, { method: "GET", url: "/src/dataTools.js" });
  const allowedScanner = await runRequest(handler, { method: "GET", url: "/src/workbookScanner.js" });
  const allowedAgent = await runRequest(handler, { method: "GET", url: "/src/agent/officeAgentTools.js" });
  const denied = await runRequest(handler, { method: "GET", url: "/src/private.js" });

  assert.equal(allowed.statusCode, 200);
  assert.match(allowed.headers["content-type"], /^text\/javascript/);
  assert.equal(allowedScanner.statusCode, 200);
  assert.match(allowedScanner.headers["content-type"], /^text\/javascript/);
  assert.equal(allowedAgent.statusCode, 200);
  assert.match(allowedAgent.headers["content-type"], /^text\/javascript/);
  assert.equal(denied.statusCode, 404);
});

test("/api/shared-config supports GET and POST to unify AI settings across Word, Excel, PowerPoint and Web", async () => {
  const os = require("os");
  const tmpDir = fs.mkdtempSync(path.join(os.tmpdir(), "gemini-cfg-test-"));
  process.env.OFFICE_GEMINI_CONFIG_DIR = tmpDir;

  try {
    const handler = createRequestHandler(createConfig({ PORT: "3000" }));

    // Test GET
    const getRes = await runRequest(handler, {
      method: "GET",
      url: "/api/shared-config",
      headers: { origin: "https://localhost:3000" }
    });
    assert.equal(getRes.statusCode, 200);
    const initial = JSON.parse(getRes.body);
    assert.equal(typeof initial, "object");
    assert.ok(initial.provider);

    // Test POST update
    const postRes = await runRequest(handler, {
      method: "POST",
      url: "/api/shared-config",
      headers: { origin: "https://localhost:3000" },
      body: JSON.stringify({
        provider: "9router",
        apiKey: "sk-test-sync-key-12345",
        routerModel: "ag/gemini-3.8-flash-high"
      })
    });
    assert.equal(postRes.statusCode, 200);
    const updated = JSON.parse(postRes.body);
    assert.equal(updated.provider, "9router");
    assert.equal(updated.apiKey, "sk-test-sync-key-12345");
    assert.equal(updated.routerModel, "ag/gemini-3.8-flash-high");

    // Verify GET returns the newly updated config
    const verifyRes = await runRequest(handler, {
      method: "GET",
      url: "/api/shared-config",
      headers: { origin: "https://localhost:3000" }
    });
    const verified = JSON.parse(verifyRes.body);
    assert.equal(verified.apiKey, "sk-test-sync-key-12345");
  } finally {
    delete process.env.OFFICE_GEMINI_CONFIG_DIR;
    try { fs.rmSync(tmpDir, { recursive: true, force: true }); } catch (_) {}
  }
});

test("buildChatRequest formats tool_calls and messages correctly for both 9router and google", () => {
  const config = createConfig();
  const sampleMessages = [
    { role: "system", content: "You are an agent." },
    { role: "user", content: "Scan sheet" },
    {
      role: "assistant",
      content: "",
      tool_calls: [{ id: "call_1", name: "scan_workspace", args: { host: "excel" } }]
    },
    { role: "tool", tool_call_id: "call_1", content: JSON.stringify({ success: true }) }
  ];
  const sampleTools = [{
    type: "function",
    function: { name: "scan_workspace", description: "Scan sheet", parameters: { type: "object" } }
  }];

  // 1. Test 9router format
  const routerReq = buildChatRequest({
    provider: "9router",
    apiKey: "test-key",
    model: "ag/gemini-3.7-flash-high",
    messages: sampleMessages,
    tools: sampleTools
  }, config);

  assert.equal(routerReq.url, config.routerBaseUrl + "/chat/completions");
  assert.equal(routerReq.body.messages[2].role, "assistant");
  assert.equal(routerReq.body.messages[2].content, null);
  assert.equal(routerReq.body.messages[2].tool_calls[0].type, "function");
  assert.equal(routerReq.body.messages[2].tool_calls[0].function.name, "scan_workspace");
  assert.equal(typeof routerReq.body.messages[2].tool_calls[0].function.arguments, "string");
  assert.equal(routerReq.body.tools[0].type, "function");

  // 2. Test Google Gemini format
  const googleReq = buildChatRequest({
    provider: "google",
    apiKey: "test-google-key",
    model: "gemini-2.5-flash",
    messages: sampleMessages,
    tools: sampleTools
  }, config);

  assert.ok(googleReq.url.includes("models/gemini-2.5-flash:generateContent"));
  assert.equal(googleReq.body.systemInstruction.parts[0].text, "You are an agent.");
  assert.equal(googleReq.body.contents.length, 3); // user, model (functionCall), user (functionResponse)
  assert.equal(googleReq.body.contents[1].role, "model");
  assert.equal(googleReq.body.contents[1].parts[0].functionCall.name, "scan_workspace");
  assert.equal(googleReq.body.tools[0].functionDeclarations[0].name, "scan_workspace");
});

test("buildChatRequest injects attached files into messages for AI Agent mode (9router and google)", () => {
  const config = createConfig();
  const sampleMessages = [
    { role: "system", content: "You are an office agent." },
    { role: "user", content: "đây ảnh đây" }
  ];
  const sampleFiles = [
    { name: "photo.jpg", mime: "image/jpg", base64: "data:image/jpg;base64,SGVsbG8=" },
    { name: "doc.png", mime: "image/png", base64: "data:image/png;base64,V29ybGQ=" }
  ];

  // 1. 9router should convert user message content into multipart array with text + image_url
  const routerReq = buildChatRequest({
    provider: "9router",
    apiKey: "test-key",
    model: "ag/gemini-3.8-flash-high",
    messages: sampleMessages,
    files: sampleFiles
  }, config);

  const userMsg = routerReq.body.messages.find((m) => m.role === "user");
  assert.ok(Array.isArray(userMsg.content), "9router user content must be multipart array when files are attached");
  assert.equal(userMsg.content.length, 3);
  assert.deepEqual(userMsg.content[0], { type: "text", text: "đây ảnh đây" });
  assert.equal(userMsg.content[1].type, "image_url");
  assert.equal(userMsg.content[1].image_url.url, "data:image/jpeg;base64,SGVsbG8=");
  assert.equal(userMsg.content[2].type, "image_url");
  assert.equal(userMsg.content[2].image_url.url, "data:image/png;base64,V29ybGQ=");

  // 2. Google should inject inline_data into the first user content parts
  const googleReq = buildChatRequest({
    provider: "google",
    apiKey: "test-google-key",
    model: "gemini-2.5-flash",
    messages: sampleMessages,
    files: sampleFiles
  }, config);

  assert.equal(googleReq.body.contents.length, 1);
  assert.equal(googleReq.body.contents[0].role, "user");
  assert.equal(googleReq.body.contents[0].parts.length, 3);
  assert.deepEqual(googleReq.body.contents[0].parts[0], { text: "đây ảnh đây" });
  assert.deepEqual(googleReq.body.contents[0].parts[1], {
    inline_data: { mime_type: "image/jpeg", data: "SGVsbG8=" }
  });
  assert.deepEqual(googleReq.body.contents[0].parts[2], {
    inline_data: { mime_type: "image/png", data: "V29ybGQ=" }
  });
});

test("server API POST /api/render-docx generates Base64 DOCX from semantic blocks", async () => {
  const config = createConfig({ PORT: "3000" });
  const handler = createRequestHandler(config);

  const payload = {
    blocks: [
      { type: "header_table", quocHieu: "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", tieuNgu: "Độc lập - Tự do - Hạnh phúc" },
      { type: "title", text: "ĐƠN KHIẾU NẠI" },
      { type: "form_field", label: "Tôi là:" },
      { type: "signature_table", signerTitle: "Người làm đơn" }
    ]
  };

  const response = await runRequest(handler, {
    method: "POST",
    url: "/api/render-docx",
    headers: { origin: "https://localhost:3000" },
    body: JSON.stringify(payload)
  });

  assert.equal(response.statusCode, 200);
  const data = JSON.parse(response.body);
  assert.equal(data.ok, true);
  assert.equal(typeof data.base64, "string");
  assert.ok(data.base64.length > 5000);
  assert.equal(data.blocksCount, 4);

  // Kiểm tra lỗi 400 khi không có blocks và không có text
  const badResponse = await runRequest(handler, {
    method: "POST",
    url: "/api/render-docx",
    headers: { origin: "https://localhost:3000" },
    body: JSON.stringify({ blocks: [] })
  });
  assert.equal(badResponse.statusCode, 400);
});



