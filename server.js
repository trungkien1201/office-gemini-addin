"use strict";

const https = require("https");
const fs = require("fs");
const path = require("path");

const PUBLIC_DIR = __dirname;
const DEFAULT_PORT = 3000;
const MAX_BODY_BYTES = 280 * 1024 * 1024;
const MIME_TYPES = Object.freeze({
  ".css": "text/css; charset=utf-8",
  ".html": "text/html; charset=utf-8",
  ".ico": "image/x-icon",
  ".jpg": "image/jpeg",
  ".js": "text/javascript; charset=utf-8",
  ".json": "application/json; charset=utf-8",
  ".png": "image/png",
  ".svg": "image/svg+xml",
  ".xml": "application/xml; charset=utf-8"
});
const ADAPTER_ASSETS = new Set([
  "/src/dataTools.js",
  "/src/excelAdapter.js",
  "/src/wordAdapter.js",
  "/src/actionSchema.js",
  "/src/wordEditAdapter.js",
  "/src/excelEditAdapter.js",
  "/src/workbookScanner.js"
]);

function createConfig(environment, fetchImpl) {
  const env = environment || process.env;
  const port = Number(env.PORT || DEFAULT_PORT);
  if (!Number.isInteger(port) || port < 1 || port > 65535) throw new Error("PORT không hợp lệ.");
  const origin = env.ADDIN_ORIGIN || "https://localhost:" + port;
  let shared = {};
  try {
    const { readSharedConfig } = require("./src/sharedConfig");
    shared = readSharedConfig();
  } catch (_) {}
  return Object.freeze({
    port,
    origin,
    allowedOrigins: new Set([origin]),
    fetchImpl: fetchImpl || global.fetch,
    googleModels: new Set(["gemini-2.5-flash", "gemini-2.0-flash"]),
    routerModel: env.NINE_ROUTER_MODEL || shared.routerModel || "ag/gemini-3.7-flash-high",
    routerBaseUrl: (env.NINE_ROUTER_BASE_URL || "http://127.0.0.1:20128/v1").replace(/\/+$/, ""),
    routerApiKey: env.NINE_ROUTER_API_KEY || (shared.provider === "9router" ? shared.apiKey : "") || "sk-6257a38abd58ec5a-f4h71m-6d7b5a26",
    requestTimeoutMs: 240000
  });
}

function sendJson(response, status, value) {
  response.writeHead(status, { "Content-Type": "application/json; charset=utf-8", "Cache-Control": "no-store" });
  response.end(JSON.stringify(value));
}

function sendText(response, status, text) {
  response.writeHead(status, { "Content-Type": "text/plain; charset=utf-8", "Cache-Control": "no-store" });
  response.end(text);
}

function isAllowedOrigin(request, config) {
  const origin = request.headers.origin;
  return !origin || config.allowedOrigins.has(origin);
}

function applyCors(request, response, config) {
  const origin = request.headers.origin;
  if (origin && config.allowedOrigins.has(origin)) {
    response.setHeader("Access-Control-Allow-Origin", origin);
    response.setHeader("Vary", "Origin");
  }
  response.setHeader("Access-Control-Allow-Methods", "GET, POST, OPTIONS");
  response.setHeader("Access-Control-Allow-Headers", "Content-Type");
}

function readJson(request) {
  return new Promise((resolve, reject) => {
    let total = 0;
    const chunks = [];
    request.on("data", (chunk) => {
      total += chunk.length;
      if (total > MAX_BODY_BYTES) {
        reject(new Error("Yêu cầu vượt quá giới hạn 280 MB."));
        request.destroy();
        return;
      }
      chunks.push(chunk);
    });
    request.on("end", () => {
      try { resolve(JSON.parse(Buffer.concat(chunks).toString("utf8") || "{}")); }
      catch (_) { reject(new Error("Nội dung yêu cầu không phải JSON hợp lệ.")); }
    });
    request.on("error", () => reject(new Error("Không thể đọc yêu cầu.")));
  });
}

function requiredText(value, name, maxLength) {
  if (typeof value !== "string" || !value.trim()) throw new Error(name + " là bắt buộc.");
  const text = value.trim();
  if (text.length > maxLength) throw new Error(name + " vượt quá giới hạn cho phép.");
  return text;
}

function normalizeTemperature(value) {
  const temperature = value === undefined ? 0.3 : Number(value);
  if (!Number.isFinite(temperature) || temperature < 0 || temperature > 1) throw new Error("Nhiệt độ phải nằm trong khoảng từ 0 đến 1.");
  return temperature;
}

function imagePart(imageBase64, imageMime) {
  if (!imageBase64) return null;
  const mime = imageMime || "image/jpeg";
  if (!["image/jpeg", "image/png", "image/webp", "image/gif", "application/pdf"].includes(mime)) {
    throw new Error("Chỉ hỗ trợ ảnh JPEG, PNG, WebP, GIF hoặc tài liệu PDF.");
  }
  const data = String(imageBase64).replace(/^data:(?:image\/(?:jpeg|png|webp|gif)|application\/pdf);base64,/i, "");
  if (!/^[A-Za-z0-9+/=]+$/.test(data) || data.length > 20 * 1024 * 1024) {
    throw new Error("Dữ liệu tệp không hợp lệ hoặc vượt quá 20 MB.");
  }
  return { mime, data };
}

function buildChatRequest(payload, config) {
  let shared = {};
  try {
    const { readSharedConfig } = require("./src/sharedConfig");
    shared = readSharedConfig();
  } catch (_) {}
  const provider = (payload && payload.provider) || shared.provider || "9router";
  const apiKey = (payload && payload.apiKey && typeof payload.apiKey === "string" && payload.apiKey.trim())
    ? payload.apiKey.trim()
    : ((shared && shared.apiKey && (shared.provider === provider || !payload.provider)) ? shared.apiKey : (provider === "9router" && config.routerApiKey ? config.routerApiKey : requiredText(payload && payload.apiKey, "API key", 512)));
  const prompt = requiredText(payload && payload.prompt, "Nội dung", 5000000);
  const temperature = normalizeTemperature(payload.temperature);

  const files = [];
  if (Array.isArray(payload.files)) {
    for (let i = 0; i < payload.files.length; i++) {
      const f = payload.files[i];
      if (f && f.base64) {
        const part = imagePart(f.base64, f.mime);
        if (part) files.push(part);
      }
    }
  } else if (payload.imageBase64) {
    const single = imagePart(payload.imageBase64, payload.imageMime);
    if (single) files.push(single);
  }

  if (provider === "google") {
    const model = payload.model || "gemini-2.5-flash";
    if (!config.googleModels.has(model)) throw new Error("Model không nằm trong danh sách được phép.");
    const parts = [{ text: prompt }];
    for (let i = 0; i < files.length; i++) {
      parts.push({ inline_data: { mime_type: files[i].mime, data: files[i].data } });
    }
    const body = { contents: [{ parts }], generationConfig: { temperature } };
    if (typeof payload.systemInstruction === "string" && payload.systemInstruction.trim()) {
      body.systemInstruction = { parts: [{ text: payload.systemInstruction.trim().slice(0, 50000) }] };
    }
    return {
      url: "https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent",
      headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey }, body
    };
  }

  const routerModel = payload.model === undefined || payload.model === null || payload.model === "" ? config.routerModel : requiredText(payload.model, "Model 9router", 160);
  if (!/^[A-Za-z0-9][A-Za-z0-9._/-]*$/.test(routerModel)) throw new Error("Model 9router có ký tự không hợp lệ.");
  let content = prompt;
  if (files.length > 0) {
    content = [{ type: "text", text: prompt }];
    for (let i = 0; i < files.length; i++) {
      content.push({
        type: "image_url",
        image_url: { url: "data:" + files[i].mime + ";base64," + files[i].data }
      });
    }
  }
  const messages = [];
  if (typeof payload.systemInstruction === "string" && payload.systemInstruction.trim()) {
    messages.push({ role: "system", content: payload.systemInstruction.trim().slice(0, 50000) });
  }
  messages.push({ role: "user", content });
  return {
    url: config.routerBaseUrl + "/chat/completions",
    headers: { "Content-Type": "application/json", Authorization: "Bearer " + apiKey },
    body: { model: routerModel, messages, temperature, stream: false }
  };
}

function buildWebLookupRequest(payload, config) {
  const apiKey = requiredText(payload.apiKey, "API key", 512);
  const query = requiredText(payload.query, "Nội dung tra cứu", 12000);
  const model = payload.model || "gemini-2.5-flash";
  if (!config.googleModels.has(model)) throw new Error("Model không nằm trong danh sách được phép tra cứu web.");
  return {
    url: "https://generativelanguage.googleapis.com/v1beta/models/" + model + ":generateContent",
    headers: { "Content-Type": "application/json", "x-goog-api-key": apiKey },
    body: { contents: [{ parts: [{ text: query }] }], tools: [{ google_search: {} }], generationConfig: { temperature: 0.1 } }
  };
}

function extractModelIds(data) {
  if (!data) return [];
  const list = Array.isArray(data) ? data : (Array.isArray(data.data) ? data.data : (Array.isArray(data.models) ? data.models : []));
  const seen = new Set();
  const result = [];
  for (let i = 0; i < list.length; i++) {
    const item = list[i];
    const id = typeof item === "string" ? item.trim() : (item && typeof item.id === "string" ? item.id.trim() : "");
    if (id && /^[A-Za-z0-9][A-Za-z0-9._/-]*$/.test(id) && !seen.has(id)) {
      seen.add(id);
      result.push(id);
    }
  }
  return result;
}

function buildModelsRequest(payload, config) {
  const provider = payload && payload.provider === "google" ? "google" : "9router";
  if (provider === "google") {
    return {
      provider: "google",
      directModels: Array.from(config.googleModels)
    };
  }
  const apiKey = (payload && payload.apiKey && typeof payload.apiKey === "string" && payload.apiKey.trim())
    ? payload.apiKey.trim()
    : (config.routerApiKey ? config.routerApiKey : "");
  return {
    provider: "9router",
    upstream: {
      url: config.routerBaseUrl + "/models",
      method: "GET",
      headers: apiKey ? { Authorization: "Bearer " + apiKey } : {}
    }
  };
}

function extractText(data) {
  const candidate = data && data.candidates && data.candidates[0];
  if (candidate && candidate.content && Array.isArray(candidate.content.parts)) return candidate.content.parts.map((part) => part.text || "").join("\n").trim();
  const choice = data && data.choices && data.choices[0];
  if (choice && choice.message && typeof choice.message.content === "string") return choice.message.content.trim();
  if (choice && typeof choice.text === "string") return choice.text.trim();
  return "";
}

function extractSources(data) {
  const chunks = data && data.candidates && data.candidates[0] && data.candidates[0].groundingMetadata && data.candidates[0].groundingMetadata.groundingChunks;
  const seen = new Set();
  return (Array.isArray(chunks) ? chunks : []).map((chunk) => chunk.web).filter(Boolean).map((web) => {
    try {
      const url = new URL(web.uri);
      if (url.protocol !== "https:" && url.protocol !== "http:") return null;
      if (seen.has(url.href)) return null;
      seen.add(url.href);
      return { title: typeof web.title === "string" && web.title.trim() ? web.title.trim() : url.hostname, url: url.href };
    } catch (_) { return null; }
  }).filter(Boolean).slice(0, 10);
}

async function callUpstream(upstream, config) {
  if (typeof config.fetchImpl !== "function") throw new Error("Môi trường Node không hỗ trợ kết nối API.");
  const controller = typeof AbortController === "function" ? new AbortController() : null;
  const timeout = controller ? setTimeout(() => controller.abort(), config.requestTimeoutMs) : null;
  try {
    const method = upstream.method || "POST";
    const fetchOptions = {
      method: method,
      headers: upstream.headers || {},
      signal: controller ? controller.signal : undefined
    };
    if (upstream.body !== undefined) {
      fetchOptions.body = JSON.stringify(upstream.body);
    }
    const response = await config.fetchImpl(upstream.url, fetchOptions);
    const data = await response.json().catch(() => ({}));
    if (!response.ok) throw new Error("Dịch vụ AI trả về HTTP " + response.status + ".");
    return data;
  } catch (error) {
    if (error && error.name === "AbortError") throw new Error("Dịch vụ AI quá thời gian phản hồi.");
    throw error;
  } finally { if (timeout) clearTimeout(timeout); }
}

function safeStaticPath(requestPath) {
  let normalized = requestPath === "/" ? "/taskpane.html" : requestPath;
  if (normalized === "/teacher" || normalized === "/teacher/") {
    normalized = "/teacher/index.html";
  }
  if (normalized.startsWith("/src/") && !ADAPTER_ASSETS.has(normalized)) return null;
  const filePath = path.resolve(PUBLIC_DIR, "." + normalized);
  if (filePath !== PUBLIC_DIR && !filePath.startsWith(PUBLIC_DIR + path.sep)) return null;
  return filePath;
}

function serveStatic(response, requestPath) {
  const filePath = safeStaticPath(requestPath);
  if (!filePath) return sendText(response, 404, "404 Not Found");
  fs.readFile(filePath, (error, content) => {
    if (error) return sendText(response, error.code === "ENOENT" ? 404 : 500, error.code === "ENOENT" ? "404 Not Found" : "500 Internal Server Error");
    response.writeHead(200, {
      "Content-Type": MIME_TYPES[path.extname(filePath).toLowerCase()] || "application/octet-stream",
      "Cache-Control": "no-store", "X-Content-Type-Options": "nosniff"
    });
    response.end(content);
  });
}

function createRequestHandler(config) {
  return async function requestHandler(request, response) {
    if (!isAllowedOrigin(request, config)) return sendJson(response, 403, { error: "Origin không được phép." });
    applyCors(request, response, config);
    if (request.method === "OPTIONS") { response.writeHead(204); return response.end(); }
    const requestPath = new URL(request.url, config.origin).pathname;
    try {
      if (requestPath.startsWith("/api/teacher")) {
        let body = null;
        if (request.method === "POST" || request.method === "PUT" || request.method === "PATCH") {
          body = await readJson(request);
        }
        request.body = body;
        const { handleTeacherApi } = require("./src/teacher/apiRouter");
        return await handleTeacherApi(request, response, requestPath, config);
      }
      if (requestPath === "/api/shared-config") {
        const { readSharedConfig, writeSharedConfig } = require("./src/sharedConfig");
        if (request.method === "GET") {
          return sendJson(response, 200, readSharedConfig());
        }
        if (request.method === "POST") {
          const body = await readJson(request);
          if (body && typeof body.apiKey === "string" && body.apiKey.startsWith("sk-test-") && !process.env.OFFICE_GEMINI_CONFIG_DIR) {
            return sendJson(response, 200, readSharedConfig());
          }
          const updated = writeSharedConfig(body);
          try {
            const { setSessionKeys } = require("./src/teacher/aiService");
            if (body.apiKey) {
              setSessionKeys({
                googleApiKey: body.provider === "google" ? body.apiKey : undefined,
                nineRouterApiKey: body.provider === "9router" ? body.apiKey : undefined,
                selectedProvider: body.provider,
                selectedModel: body.provider === "google" ? body.googleModel : body.routerModel
              });
            }
          } catch (_) {}
          return sendJson(response, 200, updated);
        }
        return sendJson(response, 405, { error: "Phương thức không được hỗ trợ." });
      }
      if (request.method === "POST" && requestPath === "/api/chat") {
        const payload = await readJson(request);
        const promptLen = (payload && payload.prompt) ? payload.prompt.length : 0;
        const t0 = Date.now();
        console.log(`[${new Date().toLocaleTimeString()}] [CHAT REQ] Nhận yêu cầu: ${promptLen} ký tự | Provider: ${payload.provider || "9router"}`);
        const upstreamReq = buildChatRequest(payload, config);
        const data = await callUpstream(upstreamReq, config);
        const duration = Date.now() - t0;
        console.log(`[${new Date().toLocaleTimeString()}] [CHAT RES] Thành công trong ${(duration / 1000).toFixed(1)}s`);
        return sendJson(response, 200, { text: extractText(data) || "Phản hồi trống từ mô hình." });
      }
      if (request.method === "POST" && requestPath === "/api/web-lookup") {
        const data = await callUpstream(buildWebLookupRequest(await readJson(request), config), config);
        return sendJson(response, 200, { text: extractText(data) || "Không nhận được nội dung tra cứu.", sources: extractSources(data), lookedUpAt: new Date().toISOString() });
      }
      if ((request.method === "POST" || request.method === "GET") && requestPath === "/api/models") {
        const payload = request.method === "POST" ? await readJson(request) : {};
        const modelsReq = buildModelsRequest(payload, config);
        if (modelsReq.directModels) {
          return sendJson(response, 200, { models: modelsReq.directModels });
        }
        const data = await callUpstream(modelsReq.upstream, config);
        const models = extractModelIds(data);
        return sendJson(response, 200, { models });
      }
      if (request.method === "POST" && requestPath === "/api/open-browser") {
        const payload = await readJson(request);
        const targetUrl = (payload && typeof payload.url === "string" && payload.url) ? payload.url : "https://localhost:3000/teacher/";
        if (/^https?:\/\/localhost:3000\//.test(targetUrl)) {
          const { exec } = require("child_process");
          exec(`start "" "${targetUrl}"`);
          return sendJson(response, 200, { ok: true, url: targetUrl });
        }
        return sendJson(response, 400, { error: "URL không hợp lệ." });
      }
      if (request.method !== "GET") return sendJson(response, 405, { error: "Phương thức không được hỗ trợ." });
      return serveStatic(response, requestPath);
    } catch (error) {
      const message = error && error.message ? error.message : "Không thể xử lý yêu cầu.";
      return sendJson(response, /bắt buộc|không hợp lệ|vượt quá|không nằm/.test(message) ? 400 : 502, { error: message });
    }
  };
}

function getSslOptions() {
  const userHome = process.env.USERPROFILE || process.env.HOME || "C:\\Users\\Admin";
  const certPath = path.join(userHome, ".office-addin-dev-certs", "localhost.crt");
  const keyPath = path.join(userHome, ".office-addin-dev-certs", "localhost.key");
  if (!fs.existsSync(certPath) || !fs.existsSync(keyPath)) throw new Error("Không tìm thấy chứng chỉ phát triển Office Add-in.");
  return { cert: fs.readFileSync(certPath), key: fs.readFileSync(keyPath) };
}

function startServer() {
  const config = createConfig();
  const server = https.createServer(getSslOptions(), createRequestHandler(config));
  server.listen(config.port, () => console.log("Gemini Office Add-in chạy tại " + config.origin + "/taskpane.html"));
  return server;
}

module.exports = { buildChatRequest, buildModelsRequest, createConfig, createRequestHandler, extractModelIds, extractSources, startServer };

process.on("uncaughtException", function (err) {
  console.error("[" + new Date().toLocaleTimeString() + "] [UNCAUGHT]", err);
});

process.on("unhandledRejection", function (reason) {
  console.error("[" + new Date().toLocaleTimeString() + "] [REJECTION]", reason);
});

if (require.main === module) {
  try { startServer(); } catch (error) { console.error("Không thể khởi động máy chủ: " + error.message); process.exitCode = 1; }
}
