"use strict";

const { z } = require("zod");
const { getTeacherDatabase } = require("./db");
const { getTeacherStorage } = require("./storage");
const fs = require("fs");
const path = require("path");

// In-memory ephemeral session keys
let ephemeralKeys = {
  googleApiKey: "",
  nineRouterApiKey: "",
  selectedProvider: "9router",
  selectedModel: "ag/gemini-3.8-flash-high"
};

function setSessionKeys(keys = {}) {
  if (keys.googleApiKey !== undefined && !String(keys.googleApiKey).trim().startsWith("sk-test-")) {
    ephemeralKeys.googleApiKey = String(keys.googleApiKey).trim();
  }
  if (keys.nineRouterApiKey !== undefined && !String(keys.nineRouterApiKey).trim().startsWith("sk-test-")) {
    ephemeralKeys.nineRouterApiKey = String(keys.nineRouterApiKey).trim();
  }
  if (keys.selectedProvider) ephemeralKeys.selectedProvider = keys.selectedProvider;
  if (keys.selectedModel) ephemeralKeys.selectedModel = keys.selectedModel;
}

function getSessionKeys() {
  return {
    hasGoogleKey: Boolean(ephemeralKeys.googleApiKey),
    hasNineRouterKey: Boolean(ephemeralKeys.nineRouterApiKey),
    selectedProvider: ephemeralKeys.selectedProvider,
    selectedModel: ephemeralKeys.selectedModel
  };
}

// Zod Schema for Lesson Plan
const ActivitySchema = z.object({
  id: z.string().default(() => Math.random().toString(36).substring(2, 9)),
  name: z.string(),
  durationMinutes: z.number().min(1).max(60),
  teacherActivity: z.string(),
  studentActivity: z.string(),
  questions: z.array(z.string()).default([]),
  answers: z.array(z.string()).default([]),
  assessment: z.string().default(""),
  isAiSupplemented: z.boolean().default(false),
  isLocked: z.boolean().default(false),
  sourceReferences: z.array(z.object({
    pageNumber: z.number(),
    quote: z.string()
  })).default([])
});

const LessonPlanSchema = z.object({
  topic: z.string(),
  subject: z.string(),
  grade: z.string(),
  totalDuration: z.number(),
  objectives: z.object({
    knowledge: z.array(z.string()),
    skills: z.array(z.string()),
    qualities: z.array(z.string())
  }),
  materials: z.object({
    teacher: z.array(z.string()),
    students: z.array(z.string())
  }),
  activities: z.array(ActivitySchema).min(3).max(8),
  followUpTasks: z.array(z.string()).default([])
});

// Zod Schema for Slide Deck
const SlideElementSchema = z.object({
  id: z.string(),
  stableId: z.string().optional(), // For Morph pairing across slides
  type: z.enum(["text", "shape", "image", "table", "chart", "latex"]),
  x: z.number(),
  y: z.number(),
  w: z.number(),
  h: z.number(),
  text: z.string().optional(),
  fontSize: z.number().optional(),
  fontWeight: z.string().optional(),
  fontColor: z.string().optional(),
  align: z.enum(["left", "center", "right"]).optional(),
  shapeType: z.enum(["rect", "roundRect", "circle", "arrow"]).optional(),
  fillColor: z.string().optional(),
  strokeColor: z.string().optional(),
  strokeWidth: z.number().optional(),
  imageUrl: z.string().optional(),
  latexCode: z.string().optional(),
  tableData: z.array(z.array(z.string())).optional(),
  chartType: z.enum(["bar", "line", "pie"]).optional(),
  chartData: z.any().optional(),
  animation: z.object({
    effect: z.enum(["appear", "fade", "wipe", "flyIn", "zoom"]).default("fade"),
    trigger: z.enum(["onClick", "withPrev", "afterPrev"]).default("onClick"),
    delayMs: z.number().default(0),
    durationMs: z.number().default(500)
  }).optional()
});

const SlideSchema = z.object({
  id: z.string(),
  slideNumber: z.number(),
  layout: z.enum([
    "title", "objectives", "text_image", "comparison",
    "process", "table_chart", "question", "summary"
  ]),
  title: z.string(),
  transition: z.object({
    type: z.enum(["none", "fade", "push", "wipe", "split", "reveal", "cut", "morph"]).default("fade"),
    durationMs: z.number().default(500),
    morphOption: z.enum(["byObject", "byWord", "byChar"]).default("byObject")
  }).default({ type: "fade", durationMs: 500 }),
  notes: z.string().default(""),
  linkedActivityId: z.string().optional(),
  elements: z.array(SlideElementSchema)
});

const SlideDeckSchema = z.object({
  projectId: z.string(),
  aspectRatio: z.enum(["16:9", "4:3"]).default("16:9"),
  slides: z.array(SlideSchema).min(1)
}).passthrough();

function normalizeTrigger(val) {
  if (!val) return "onClick";
  const s = String(val).toLowerCase().replace(/[-_\s]/g, "");
  if (s.includes("after") || s.includes("auto")) return "afterPrev";
  if (s.includes("prev") || s.includes("simultaneous") || s.includes("with")) return "withPrev";
  return "onClick";
}

function normalizeEffect(val) {
  if (!val) return "fade";
  const s = String(val).toLowerCase().replace(/[-_\s]/g, "");
  if (s.includes("appear") || s.includes("show")) return "appear";
  if (s.includes("fly")) return "flyIn";
  if (s.includes("zoom")) return "zoom";
  if (s.includes("wipe")) return "wipe";
  return "fade";
}

function normalizeLayout(val) {
  if (!val) return "text_image";
  const s = String(val).toLowerCase().replace(/[-_\s]/g, "");
  if (s.includes("title") || s.includes("intro") || s.includes("header") || s.includes("tieude") || s.includes("tieu_de")) return "title";
  if (s.includes("obj") || s.includes("goal") || s.includes("muctieu") || s.includes("muc_tieu")) return "objectives";
  if (s.includes("compare") || s.includes("sosanh") || s.includes("so_sanh")) return "comparison";
  if (s.includes("process") || s.includes("step") || s.includes("quytrinh") || s.includes("quy_trinh") || s.includes("hoatdong") || s.includes("hoat_dong")) return "process";
  if (s.includes("chart") || s.includes("table") || s.includes("bang") || s.includes("bieudo") || s.includes("bieu_do")) return "table_chart";
  if (s.includes("question") || s.includes("quiz") || s.includes("cauhoi") || s.includes("cau_hoi") || s.includes("luyentap") || s.includes("luyen_tap")) return "question";
  if (s.includes("summary") || s.includes("conclu") || s.includes("tongket") || s.includes("tong_ket") || s.includes("vandung") || s.includes("van_dung")) return "summary";
  return "text_image";
}

function normalizeTransitionType(val) {
  const valid = ["none", "fade", "push", "wipe", "split", "reveal", "cut", "morph"];
  if (!val) return "fade";
  const s = String(val).toLowerCase().trim();
  if (valid.includes(s)) return s;
  return "fade";
}

function normalizeElementType(val) {
  if (!val) return "text";
  const s = String(val).toLowerCase().trim();
  if (["shape", "box", "rect"].includes(s)) return "shape";
  if (["image", "img", "picture", "photo"].includes(s)) return "image";
  if (["table"].includes(s)) return "table";
  if (["chart"].includes(s)) return "chart";
  if (["latex", "math", "formula"].includes(s)) return "latex";
  return "text";
}

function normalizeAlign(val) {
  if (!val) return undefined;
  const s = String(val).toLowerCase().trim();
  if (["center", "middle"].includes(s)) return "center";
  if (["right"].includes(s)) return "right";
  return "left";
}

function normalizeShapeType(val) {
  if (!val) return undefined;
  const s = String(val).toLowerCase().trim();
  if (s.includes("round")) return "roundRect";
  if (s.includes("circle") || s.includes("oval")) return "circle";
  if (s.includes("arrow")) return "arrow";
  return "rect";
}

function normalizeChartType(val) {
  if (!val) return undefined;
  const s = String(val).toLowerCase().trim();
  if (s.includes("line")) return "line";
  if (s.includes("pie")) return "pie";
  return "bar";
}

function sanitizeSlideDeck(raw, projectId) {
  if (!raw || typeof raw !== "object") {
    raw = {};
  }
  const deck = {
    projectId: projectId || String(raw.projectId || "p1"),
    aspectRatio: raw.aspectRatio === "4:3" ? "4:3" : "16:9",
    slides: []
  };
  if (raw.v2Model) {
    deck.v2Model = raw.v2Model;
  }

  const rawSlides = Array.isArray(raw.slides) ? raw.slides : [];
  if (rawSlides.length === 0) {
    rawSlides.push({
      id: "sld-1",
      slideNumber: 1,
      layout: "title",
      title: "Bài giảng",
      elements: []
    });
  }

  deck.slides = rawSlides.map((s, idx) => {
    const slideNumber = idx + 1;
    const slideId = s.id ? String(s.id) : `sld-${slideNumber}`;
    const layout = normalizeLayout(s.layout);
    const title = s.title ? String(s.title) : `Slide ${slideNumber}`;

    let transition = { type: "fade", durationMs: 500, morphOption: "byObject" };
    if (s.transition && typeof s.transition === "object") {
      transition.type = normalizeTransitionType(s.transition.type);
      transition.durationMs = Number(s.transition.durationMs) || 500;
      transition.morphOption = ["byWord", "byChar"].includes(s.transition.morphOption) ? s.transition.morphOption : "byObject";
    }

    const notes = s.notes ? String(s.notes) : "";
    const rawElements = Array.isArray(s.elements) ? s.elements : [];

    const elements = rawElements.map((el, elIdx) => {
      const elId = el.id ? String(el.id) : `el-${slideNumber}-${elIdx + 1}`;
      const type = normalizeElementType(el.type);
      const rawX = isNaN(Number(el.x)) ? 100 : Number(el.x);
      const rawY = isNaN(Number(el.y)) ? 100 : Number(el.y);
      const rawW = isNaN(Number(el.w)) ? 400 : Math.max(10, Number(el.w));
      const rawH = isNaN(Number(el.h)) ? 100 : Math.max(10, Number(el.h));

      // Strictly clamp coordinates inside 1280x720 canvas boundaries
      const x = Math.max(0, Math.min(1240, rawX));
      const y = Math.max(0, Math.min(690, rawY));
      const w = Math.max(20, Math.min(1280 - x, rawW));
      const h = Math.max(20, Math.min(720 - y, rawH));

      const cleanEl = {
        id: elId,
        type,
        x,
        y,
        w,
        h
      };

      if (el.stableId) cleanEl.stableId = String(el.stableId).trim();
      if (el.text !== undefined) cleanEl.text = String(el.text);
      if (el.fontSize !== undefined && !isNaN(Number(el.fontSize))) cleanEl.fontSize = Number(el.fontSize);
      if (el.fontWeight !== undefined) cleanEl.fontWeight = String(el.fontWeight);
      if (el.fontColor !== undefined) cleanEl.fontColor = String(el.fontColor);
      if (el.align !== undefined) cleanEl.align = normalizeAlign(el.align);
      if (type === "shape" || el.shapeType) cleanEl.shapeType = normalizeShapeType(el.shapeType);
      if (el.fillColor !== undefined) cleanEl.fillColor = String(el.fillColor);
      if (el.strokeColor !== undefined) cleanEl.strokeColor = String(el.strokeColor);
      if (el.strokeWidth !== undefined && !isNaN(Number(el.strokeWidth))) cleanEl.strokeWidth = Number(el.strokeWidth);
      if (el.imageUrl !== undefined) cleanEl.imageUrl = String(el.imageUrl);
      if (el.latexCode !== undefined) cleanEl.latexCode = String(el.latexCode);
      if (Array.isArray(el.tableData)) cleanEl.tableData = el.tableData.map(row => Array.isArray(row) ? row.map(cell => String(cell || "")) : []);
      if (type === "chart" || el.chartType) {
        cleanEl.chartType = normalizeChartType(el.chartType);
        cleanEl.chartData = el.chartData;
      }

      if (el.animation && typeof el.animation === "object") {
        cleanEl.animation = {
          effect: normalizeEffect(el.animation.effect),
          trigger: normalizeTrigger(el.animation.trigger),
          delayMs: isNaN(Number(el.animation.delayMs)) ? 0 : Number(el.animation.delayMs),
          durationMs: isNaN(Number(el.animation.durationMs)) ? 500 : Number(el.animation.durationMs)
        };
      }

      return cleanEl;
    });

    return {
      id: slideId,
      slideNumber,
      layout,
      title,
      transition,
      notes,
      linkedActivityId: s.linkedActivityId ? String(s.linkedActivityId) : undefined,
      elements
    };
  });

  return deck;
}

function sanitizeLessonPlan(raw, project = {}) {
  if (!raw || typeof raw !== "object") {
    raw = {};
  }
  const plan = {
    topic: raw.topic ? String(raw.topic) : (project.title || "Bài giảng"),
    subject: raw.subject ? String(raw.subject) : (project.subject || "Toán học"),
    grade: raw.grade ? String(raw.grade) : (project.grade || "Tiểu học"),
    totalDuration: isNaN(Number(raw.totalDuration)) ? (Number(project.duration_minutes) || 45) : Number(raw.totalDuration),
    objectives: {
      knowledge: Array.isArray(raw.objectives && raw.objectives.knowledge) && raw.objectives.knowledge.length > 0
        ? raw.objectives.knowledge.map(String) : ["Nắm vững kiến thức trọng tâm bài học"],
      skills: Array.isArray(raw.objectives && raw.objectives.skills) && raw.objectives.skills.length > 0
        ? raw.objectives.skills.map(String) : ["Vận dụng giải quyết các bài tập cơ bản"],
      qualities: Array.isArray(raw.objectives && raw.objectives.qualities) && raw.objectives.qualities.length > 0
        ? raw.objectives.qualities.map(String) : ["Phát triển tư duy logic và chăm chỉ học tập"]
    },
    materials: {
      teacher: Array.isArray(raw.materials && raw.materials.teacher) && raw.materials.teacher.length > 0
        ? raw.materials.teacher.map(String) : ["Giáo án, máy chiếu, bài giảng PowerPoint"],
      students: Array.isArray(raw.materials && raw.materials.students) && raw.materials.students.length > 0
        ? raw.materials.students.map(String) : ["Sách giáo khoa, vở ghi, dụng cụ học tập"]
    },
    activities: [],
    followUpTasks: Array.isArray(raw.followUpTasks) ? raw.followUpTasks.map(String) : ["Ôn lại kiến thức đã học và làm bài tập về nhà"]
  };

  const rawActs = Array.isArray(raw.activities) ? raw.activities : [];
  plan.activities = rawActs.map((a, idx) => {
    return {
      id: a.id ? String(a.id) : `act-${idx + 1}`,
      name: a.name ? String(a.name) : `Hoạt động ${idx + 1}`,
      durationMinutes: Math.max(1, Math.min(60, Number(a.durationMinutes) || 10)),
      teacherActivity: a.teacherActivity ? String(a.teacherActivity) : "Giáo viên hướng dẫn học sinh tìm hiểu bài học.",
      studentActivity: a.studentActivity ? String(a.studentActivity) : "Học sinh chú ý lắng nghe và tham gia hoạt động.",
      questions: Array.isArray(a.questions) ? a.questions.map(String) : [],
      answers: Array.isArray(a.answers) ? a.answers.map(String) : [],
      assessment: a.assessment ? String(a.assessment) : "Đánh giá qua quan sát và nhận xét.",
      isAiSupplemented: Boolean(a.isAiSupplemented),
      isLocked: Boolean(a.isLocked),
      sourceReferences: Array.isArray(a.sourceReferences)
        ? a.sourceReferences.map(ref => ({
            pageNumber: isNaN(Number(ref.pageNumber)) ? 1 : Number(ref.pageNumber),
            quote: ref.quote ? String(ref.quote) : ""
          }))
        : []
    };
  });

  while (plan.activities.length < 3) {
    const idx = plan.activities.length + 1;
    plan.activities.push({
      id: `act-${idx}`,
      name: `${idx}. Hoạt động mở rộng / Luyện tập`,
      durationMinutes: 10,
      teacherActivity: "Giáo viên hướng dẫn bài tập.",
      studentActivity: "Học sinh thực hành làm bài.",
      questions: [],
      answers: [],
      assessment: "Đánh giá kết quả làm bài.",
      isAiSupplemented: true,
      isLocked: false,
      sourceReferences: []
    });
  }
  if (plan.activities.length > 8) {
    plan.activities = plan.activities.slice(0, 8);
  }

  return plan;
}

function resolveAiRuntime(options = {}, serverConfig = null) {
  let shared = {};
  try {
    const { readSharedConfig } = require("../sharedConfig");
    shared = readSharedConfig();
  } catch (_) {}

  const cfg = serverConfig || {
    routerBaseUrl: process.env.NINE_ROUTER_BASE_URL || "http://127.0.0.1:20128/v1",
    routerApiKey: process.env.NINE_ROUTER_API_KEY || "",
    routerModel: process.env.NINE_ROUTER_MODEL || "ag/gemini-3.8-flash-high",
    fetchImpl: global.fetch
  };

  const serverEphemeral = (serverConfig && serverConfig.ephemeralKeys) || (cfg && cfg.ephemeralKeys) || {};

  // Provider precedence:
  // 1. explicit allowed internal override if intentionally supplied (options.provider)
  // 2. serverConfig.provider
  // 3. serverConfig ephemeral selectedProvider
  // 4. shared.provider
  // 5. module-level ephemeral selectedProvider (ephemeralKeys.selectedProvider)
  // 6. "9router"
  const rawProvider = options.provider
    || (serverConfig && serverConfig.provider)
    || serverEphemeral.selectedProvider
    || shared.provider
    || ephemeralKeys.selectedProvider
    || "9router";
  const provider = (rawProvider === "google" || rawProvider === "9router") ? rawProvider : "9router";

  // Model validation & resolution:
  let model = "";
  if (options.model && typeof options.model === "string" && options.model.trim()) {
    const candidateModel = options.model.trim();
    if (provider === "google") {
      if (/^[a-zA-Z0-9_.-]+$/.test(candidateModel)) {
        model = candidateModel;
      }
    } else {
      if (/^[a-zA-Z0-9_./-]+$/.test(candidateModel)) {
        model = candidateModel;
      }
    }
  }

  if (!model) {
    if (provider === "google") {
      const sessionGoogleModel = [serverEphemeral.selectedModel, ephemeralKeys.selectedModel].find(
        (m) => typeof m === "string" && /^[a-zA-Z0-9_.-]+$/.test(m.trim()) && !m.trim().startsWith("ag/")
      );
      model = (sessionGoogleModel ? sessionGoogleModel.trim() : "")
        || (serverConfig && serverConfig.googleModel)
        || (serverConfig && serverConfig.model)
        || shared.googleModel
        || (cfg && cfg.googleModel)
        || "gemini-2.5-flash";
    } else {
      const sessionRouterModel = [serverEphemeral.selectedModel, ephemeralKeys.selectedModel].find(
        (m) => typeof m === "string" && /^[a-zA-Z0-9_./-]+$/.test(m.trim())
      );
      model = (sessionRouterModel ? sessionRouterModel.trim() : "")
        || (serverConfig && serverConfig.routerModel)
        || (serverConfig && serverConfig.model)
        || shared.routerModel
        || (cfg && cfg.routerModel)
        || "ag/gemini-3.8-flash-high";
    }
  }

  return { provider, model };
}

class TeacherAiService {
  constructor(serverConfig) {
    this.serverConfig = serverConfig || {
      routerBaseUrl: process.env.NINE_ROUTER_BASE_URL || "http://127.0.0.1:20128/v1",
      routerApiKey: process.env.NINE_ROUTER_API_KEY || "",
      routerModel: process.env.NINE_ROUTER_MODEL || "ag/gemini-3.8-flash-high",
      fetchImpl: global.fetch
    };
  }

  resolveRuntime(options = {}) {
    return resolveAiRuntime(options, this.serverConfig);
  }

  resolveAiRuntime(options = {}) {
    return resolveAiRuntime(options, this.serverConfig);
  }

  async callAi(prompt, systemInstruction = "", options = {}) {
    const runtime = this.resolveRuntime(options);
    const provider = runtime.provider;
    const model = runtime.model;

    let shared = {};
    try {
      const { readSharedConfig } = require("../sharedConfig");
      shared = readSharedConfig();
    } catch (_) {}

    const cfg = this.serverConfig || {
      routerBaseUrl: process.env.NINE_ROUTER_BASE_URL || "http://127.0.0.1:20128/v1",
      routerApiKey: process.env.NINE_ROUTER_API_KEY || "",
      routerModel: process.env.NINE_ROUTER_MODEL || "ag/gemini-3.8-flash-high",
      fetchImpl: global.fetch
    };

    let apiKey = "";
    if (provider === "google") {
      apiKey = (shared.provider === "google" && shared.apiKey && !shared.apiKey.startsWith("sk-test-") ? shared.apiKey : "") || 
               (ephemeralKeys.googleApiKey && !ephemeralKeys.googleApiKey.startsWith("sk-test-") ? ephemeralKeys.googleApiKey : "") || 
               (cfg && cfg.googleApiKey);
    } else {
      apiKey = (shared.provider === "9router" && shared.apiKey && !shared.apiKey.startsWith("sk-test-") ? shared.apiKey : "") || 
               (ephemeralKeys.nineRouterApiKey && !ephemeralKeys.nineRouterApiKey.startsWith("sk-test-") ? ephemeralKeys.nineRouterApiKey : "") || 
               (cfg && cfg.routerApiKey && !cfg.routerApiKey.startsWith("sk-test-") ? cfg.routerApiKey : "") || 
               (shared.apiKey && !shared.apiKey.startsWith("sk-test-") ? shared.apiKey : "") ||
               (process.env.NINE_ROUTER_API_KEY || "");
    }

    if (!apiKey) {
      throw new Error(`Chưa thiết lập API key cho ${provider}. Vui lòng nhập API key trong mục Cài đặt.`);
    }

    const rawFiles = options.attachments || options.files;
    let files = [];
    if (Array.isArray(rawFiles)) {
      files = rawFiles.map(f => {
        if (!f) return null;
        let base64 = f.base64 || f.data;
        if (Buffer.isBuffer(base64)) {
          base64 = base64.toString("base64");
        } else if (typeof base64 === "string" && fs.existsSync(base64)) {
          base64 = fs.readFileSync(base64).toString("base64");
        }
        const mime = f.mime || f.mimeType || "image/png";
        return base64 ? { base64, mime } : null;
      }).filter(Boolean);
    }

    const payload = {
      provider,
      apiKey,
      prompt,
      systemInstruction,
      temperature: options.temperature !== undefined ? options.temperature : (shared.temperature !== undefined ? shared.temperature : 0.2),
      model,
      files: files.length > 0 ? files : undefined
    };

    const { buildChatRequest } = require("../../server");
    const reqInfo = buildChatRequest(payload, cfg);
    const fetchImpl = (cfg && cfg.fetchImpl) || global.fetch;

    const controller = new AbortController();
    const timer = setTimeout(() => controller.abort(), 120000);

    try {
      const response = await fetchImpl(reqInfo.url, {
        method: "POST",
        headers: reqInfo.headers,
        body: JSON.stringify(reqInfo.body),
        signal: controller.signal
      });
      const data = await response.json();
      if (!response.ok) {
        throw new Error(data.error ? (data.error.message || JSON.stringify(data.error)) : `Lỗi HTTP ${response.status}`);
      }

      // Extract text
      const text = (data.candidates && data.candidates[0] && data.candidates[0].content && data.candidates[0].content.parts)
        ? data.candidates[0].content.parts.map(p => p.text || "").join("\n")
        : (data.choices && data.choices[0] && data.choices[0].message && data.choices[0].message.content)
          ? data.choices[0].message.content
          : "";
      return text;
    } finally {
      clearTimeout(timer);
    }
  }

  // Parse JSON safely from markdown blocks
  parseJson(rawText) {
    let clean = rawText.trim();
    if (clean.includes("```json")) {
      clean = clean.split("```json")[1].split("```")[0].trim();
    } else if (clean.includes("```")) {
      clean = clean.split("```")[1].split("```")[0].trim();
    }
    return JSON.parse(clean);
  }

  // Step 1: Generate structured Lesson Plan
  async generateLessonPlan(projectId, options = {}) {
    const db = getTeacherDatabase();
    const project = db.getProject(projectId);
    if (!project) throw new Error("Không tìm thấy dự án bài giảng.");

    const selectedPages = db.getSourcePages(projectId, true);
    const pagesContext = selectedPages.map(p => `[Trang ${p.page_number}]: ${p.text_content}`).join("\n\n");

    const existingPlan = db.getLessonPlan(projectId);
    const lockedActivities = (existingPlan && existingPlan.content && Array.isArray(existingPlan.content.activities))
      ? existingPlan.content.activities.filter(a => a.isLocked)
      : [];

    let templateInstructions = "";
    if (project.template_id) {
      if (project.template_id === "builtin-5512") {
        templateInstructions = `
YÊU CẦU ĐẶC BIỆT THEO MẪU CÔNG VĂN 5512/BGDĐT:
- Mục tiêu cần cấu trúc rõ theo năng lực (đặc thù, chung) và phẩm chất.
- Tiến trình bài dạy gồm 4 hoạt động: 1. Khởi động; 2. Hình thành kiến thức; 3. Luyện tập; 4. Vận dụng.
- Hoạt động của GV và HS nêu rõ: Giao nhiệm vụ, Thực hiện nhiệm vụ, Báo cáo thảo luận, Kết luận nhận định.`;
      } else if (!project.template_id.startsWith("builtin-")) {
        const tpl = db.getTemplate(project.template_id);
        if (tpl && tpl.mappings && tpl.mappings.fullTextSample) {
          templateInstructions = `
YÊU CẦU BẮT BUỘC THEO MẪU GIÁO ÁN WORD DO GIÁO VIÊN TẢI LÊN ("${tpl.name}"):
Giáo viên đã cung cấp mẫu giáo án Word chuẩn. Bạn PHẢI thiết kế nội dung, các hoạt động, mục tiêu bám sát theo phong cách, cách đặt tên hoạt động và cấu trúc đề mục của mẫu Word dưới đây:
--- TRÍCH NỘI DUNG CẤU TRÚC MẪU WORD ĐÃ TẢI LÊN ---
${tpl.mappings.fullTextSample.slice(0, 4000)}
--------------------------------------------------`;
        }
      }
    }

    const prompt = `
Hãy soạn giáo án chi tiết và chuẩn hóa sư phạm cho bài học sau:
Môn học: ${project.subject || "Toán"}
Cấp học/Lớp: ${project.grade || "Tiểu học"}
Tên bài: ${project.title}
Bộ sách: ${project.textbook || "Kết nối tri thức"}
Thời lượng bài học: ${project.duration_minutes || 35} phút
Mục tiêu bổ sung từ giáo viên: ${project.additional_goals || "Không có"}
Đặc điểm học sinh: ${project.class_characteristics || "Lớp học tiêu chuẩn"}
${templateInstructions}

DỮ LIỆU NGUỒN TỪ SÁCH GIÁO KHOA (ĐÃ CHỌN):
${pagesContext.slice(0, 15000) || "[Chưa có nội dung SGK, hãy tạo mẫu chuẩn phù hợp]"}

CÁC HOẠT ĐỘNG ĐÃ ĐƯỢC GIÁO VIÊN KHÓA (BẮT BUỘC BẢO TOÀN NGUYÊN VẸN NỘI DUNG VÀ THỜI LƯỢNG):
${JSON.stringify(lockedActivities, null, 2)}

YÊU CẦU ĐẦU RA JSON TUÂN THỦ CHÍNH XÁC CẤU TRÚC:
{
  "topic": "${project.title}",
  "subject": "${project.subject}",
  "grade": "${project.grade}",
  "totalDuration": ${project.duration_minutes},
  "objectives": {
    "knowledge": ["mục tiêu 1", "mục tiêu 2"],
    "skills": ["kỹ năng 1", "kỹ năng 2"],
    "qualities": ["phẩm chất 1"]
  },
  "materials": {
    "teacher": ["dụng cụ dạy học GV"],
    "students": ["dụng cụ học tập HS"]
  },
  "activities": [
    {
      "id": "act-1",
      "name": "1. Khởi động",
      "durationMinutes": 5,
      "teacherActivity": "nội dung chi tiết",
      "studentActivity": "nội dung chi tiết",
      "questions": ["câu hỏi 1"],
      "answers": ["gợi ý đáp án 1"],
      "assessment": "cách đánh giá",
      "isAiSupplemented": false,
      "isLocked": false,
      "sourceReferences": [{ "pageNumber": 1, "quote": "trích dẫn có thật từ nguồn" }]
    },
    ... (gồm đủ 4 hoạt động: Khởi động, Hình thành kiến thức, Luyện tập, Vận dụng)
  ],
  "followUpTasks": ["nhiệm vụ về nhà"]
}
Chỉ trả về JSON thuần túy trong khối codeblock json. Không thêm văn bản giải thích.`;

    const systemInstruction = "Bạn là chuyên gia sư phạm hàng đầu Việt Nam. Bạn luôn trả về định dạng JSON hợp lệ theo đúng cấu trúc được yêu cầu, trích dẫn chính xác trang SGK.";
    const responseText = await this.callAi(prompt, systemInstruction, options);
    const parsed = this.parseJson(responseText);
    const sanitized = sanitizeLessonPlan(parsed, project);
    const validated = LessonPlanSchema.parse(sanitized);

    // Re-insert locked activities if missing
    for (const locked of lockedActivities) {
      const idx = validated.activities.findIndex(a => a.id === locked.id || a.name === locked.name);
      if (idx >= 0) {
        validated.activities[idx] = locked;
      }
    }

    db.saveLessonPlan(projectId, project.revision, validated);
    return validated;
  }

  // Step 2: Generate Slide Deck from Lesson Plan
  async generateSlideDeck(projectId, options = {}) {
    const db = getTeacherDatabase();
    const project = db.getProject(projectId);
    const plan = db.getLessonPlan(projectId);
    if (!plan || !plan.content) {
      throw new Error("Cần tạo và duyệt giáo án trước khi tạo slide trình chiếu.");
    }

    // Feature Flag: DESIGN_ENGINE_V2
    try {
      const {
        isDesignEngineV2Enabled,
        StoryboardService,
        buildPowerPointModel,
        autoFixDeck,
        powerPointModelToLegacySlideDeck
      } = require("../design-engine");

      if (isDesignEngineV2Enabled()) {
        const storyboardSvc = new StoryboardService(this);
        const deckIntent = await storyboardSvc.generateStoryboard(plan.content, project, options);
        const storage = getTeacherStorage();
        const model = await buildPowerPointModel({
          deckIntent,
          storage,
          db,
          aiService: this
        });
        const { fixedModel } = autoFixDeck(model, project.grade || 1);
        const legacyDeck = powerPointModelToLegacySlideDeck(fixedModel, projectId);
        legacyDeck.v2Model = fixedModel;

        const sanitized = sanitizeSlideDeck(legacyDeck, projectId);
        if (legacyDeck.v2Model) sanitized.v2Model = legacyDeck.v2Model;
        const validated = SlideDeckSchema.parse(sanitized);

        db.saveSlideDeck(projectId, project.revision, validated);
        return validated;
      }
    } catch (v2Err) {
      console.warn("[DesignEngineV2] aiService fallback to legacy generation:", v2Err.stack || v2Err.message);
    }

    const targetSlides = project.target_slides || 12;
    const isPrimaryGrade = /tiểu học|lớp\s*[1-5]/i.test(`${project.grade || ""} ${project.subject || ""}`);
    const prompt = `
Dựa trên giáo án sau, hãy thiết kế bộ Slide bài giảng PowerPoint (${targetSlides} slide, kích thước chuẩn 1280x720):
Giáo án:
${JSON.stringify(plan.content, null, 2)}

NGUYÊN TẮC THIẾT KẾ VÀ SƯ PHẠM QUAN TRỌNG:
1. TYPOGRAPHY CHUẨN TRÌNH CHIẾU LỚP HỌC (học sinh cuối lớp cũng đọc rõ):
   - Tiêu đề bài học / Tiêu đề Slide: fontSize 36 - 48, fontWeight "bold", căn giữa hoặc trái.
   - Tiếng khóa / Âm vần / Từ khóa chính (đặc biệt môn Tiếng Việt Lớp 1 như "n", "nh", "nơ", "nhà"): fontSize 48 - 68, fontWeight "bold".
   - Nội dung thẻ bài tập, câu hỏi, các bước: fontSize 24 - 30.
   - Ghi chú phụ trợ: fontSize 18 - 22. TUYỆT ĐỐI KHÔNG dùng font nhỏ hơn 18pt.

2. TỶ LỆ TRỰC QUAN HÓA (VISUAL STORYTELLING):
   ${isPrimaryGrade ? "- Đối với cấp Tiểu học / Lớp 1: 60-70% diện tích là trực quan (hình ảnh minh họa, thẻ từ nổi bật, icon, sơ đồ trực quan), chỉ 30-40% là văn bản. Tránh biến slide thành văn bản dài dày đặc." : "- Đảm bảo cân bằng giữa hình ảnh minh họa trực quan và nội dung tóm lược cô đọng."}
   - Khi cần tranh minh họa từ SGK hoặc đồ vật thực tế, hãy dùng cú pháp chuẩn trong thẻ text hoặc image: "[Tranh SGK Trang X: Tên hình]" (Ví dụ: "[Tranh SGK Trang 44: Quả na]", "[Tranh SGK Trang 44: Ca nô]", "[Tranh SGK Trang 45: Nhà lá]"). Hệ thống xuất bản sẽ tự động liên kết tệp ảnh từ SGK hoặc dựng khung tranh minh họa chuẩn.

3. MÀU SẮC ĐA DẠNG THEO TỪNG HOẠT ĐỘNG (DESIGN SYSTEM):
   - Không dùng lặp lại 1 màu xanh đồng nhất cho tất cả các slide. Phối màu hài hòa theo tính chất hoạt động:
     + Khởi động / Trò chơi: màu vàng/cam/hổ phách tươi vui (fillColor: "#FEF3C7", strokeColor: "#F59E0B", fontColor: "#B45309").
     + Hình thành kiến thức / Giới thiệu âm vần: màu xanh ngọc / xanh dương nhã nhặn (fillColor: "#F0F9FF", strokeColor: "#0284C7", fontColor: "#0369A1").
     + So sánh / Đối chiếu (ví dụ âm "n" vs "nh"): dùng 2 cột với 2 màu tương phản (Cột 1: xanh dương #2563EB, Cột 2: tím hồng #9333EA).
     + Luyện tập / Vận dụng: màu xanh lá cây năng động (fillColor: "#ECFDF5", strokeColor: "#10B981", fontColor: "#047857").

4. HIỆU ỨNG MORPH & ĐỒNG BỘ STABLE ID (stableId):
   - Khi 2 slide liên tiếp phát triển cùng 1 đối tượng kiến thức (ví dụ: Slide trước giới thiệu âm "n", Slide sau ghép "n" + "ơ" -> "nơ"), hãy gán cùng "stableId" (ví dụ: "kw-n") cho đối tượng chữ "n" ở cả 2 slide.
   - Ở slide tiếp theo, đặt transition: { "type": "morph", "durationMs": 700 } để tạo hiệu ứng PowerPoint Morph mượt mà tự động.

5. RÀNG BUỘC SƯ PHẠM TIỂU HỌC (PEDAGOGICAL GUARDRAILS):
   - Bám sát chương trình và sách giáo khoa: tập trung nhận biết mặt chữ, phát âm tự nhiên, đánh vần ghép tiếng, đọc từ ngữ và câu ứng dụng gần gũi.
   - TUYỆT ĐỐI KHÔNG đưa vào lý thuyết ngữ âm học chuyên sâu đại học (vị trí lưỡi, cuống họng, vòm mềm hạ xuống, luồng khí cản...) gây quá tải cho học sinh lớp 1.

YÊU CẦU BỐ CỤC SLIDE (Mỗi slide phải có layout rõ ràng, tọa độ x,y,w,h tính theo 1280x720):
Tối thiểu các layout:
1. title (Mở đầu bài giảng)
2. objectives (Mục tiêu bài học)
3. text_image (Kiến thức trọng tâm)
4. process (Quy trình thực hiện / Các bước)
5. comparison (So sánh hoặc bảng phân tích)
6. table_chart (Bảng dữ liệu hoặc biểu đồ)
7. question (Luyện tập / Câu hỏi tương tác)
8. summary (Tổng kết và bài tập vận dụng)

CÁC HIỆU ỨNG VÀ BẮT BUỘC DÙNG ĐÚNG ENUM:
- Chuyển slide (transition.type): "none", "fade", "push", "wipe", "split", "reveal", "cut", "morph".
- Xuất hiện đối tượng (animation.effect): "appear", "fade", "wipe", "flyIn", "zoom".
- Kích hoạt hiệu ứng (animation.trigger): CHỈ DÙNG 1 TRONG 3 GIÁ TRỊ: "onClick", "withPrev", "afterPrev".

YÊU CẦU ĐẦU RA JSON:
{
  "projectId": "${projectId}",
  "aspectRatio": "16:9",
  "slides": [
    {
      "id": "sld-1",
      "slideNumber": 1,
      "layout": "title",
      "title": "Tên bài học",
      "transition": { "type": "fade", "durationMs": 500 },
      "notes": "Lời chào của GV...",
      "elements": [
        {
          "id": "el-1",
          "type": "text",
          "x": 100, "y": 200, "w": 1080, "h": 120,
          "text": "${project.title}",
          "fontSize": 44, "fontWeight": "bold", "fontColor": "#1E3A8A", "align": "center",
          "animation": { "effect": "fade", "trigger": "onClick" }
        }
      ]
    }
  ]
}
Chỉ trả về JSON thuần túy trong khối codeblock json.`;

    const systemInstruction = "Bạn là chuyên gia thiết kế bài giảng trình chiếu PowerPoint giáo dục trực quan, chuẩn sư phạm tiểu học và phổ thông, giàu hình ảnh minh họa và hiệu ứng Morph chuyên nghiệp.";
    const responseText = await this.callAi(prompt, systemInstruction, options);
    const parsed = this.parseJson(responseText);
    const sanitized = sanitizeSlideDeck(parsed, projectId);
    const validated = SlideDeckSchema.parse(sanitized);

    db.saveSlideDeck(projectId, project.revision, validated);
    return validated;
  }

  // Real AI Image Generation
  async generateImage({
    projectId = "default",
    prompt = "Minh họa bài học",
    aspectRatio = "16:9",
    model,
    grade = 1,
    subject = "Tiếng Việt",
    style = "educational illustration"
  } = {}) {
    const storage = getTeacherStorage();
    const cleanPrompt = String(prompt || "").trim();

    let shared = {};
    try {
      const { readSharedConfig } = require("../sharedConfig");
      shared = readSharedConfig();
    } catch (_) {}

    const cfg = this.serverConfig || {};
    const provider = shared.provider || cfg.provider || "9router";
    let apiKey = "";
    if (provider === "google") {
      apiKey = (shared.provider === "google" && shared.apiKey && !shared.apiKey.startsWith("sk-test-") ? shared.apiKey : "") ||
               (cfg && cfg.googleApiKey);
    } else {
      apiKey = (shared.provider === "9router" && shared.apiKey && !shared.apiKey.startsWith("sk-test-") ? shared.apiKey : "") ||
               (cfg && cfg.routerApiKey && !cfg.routerApiKey.startsWith("sk-test-") ? cfg.routerApiKey : "") ||
               (process.env.NINE_ROUTER_API_KEY && !process.env.NINE_ROUTER_API_KEY.startsWith("sk-test-") ? process.env.NINE_ROUTER_API_KEY : "");
    }

    const targetModel = model || (provider === "google" ? "imagen-3.0-generate-002" : "flux-schnell");

    // 1. If API key is available, attempt real image generation from provider
    if (apiKey && (typeof cfg.fetchImpl === "function" || typeof global.fetch === "function")) {
      const fetchImpl = cfg.fetchImpl || global.fetch;
      try {
        if (provider === "google") {
          const url = `https://generativelanguage.googleapis.com/v1beta/models/${targetModel}:predict`;
          const response = await fetchImpl(url, {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "x-goog-api-key": apiKey
            },
            body: JSON.stringify({
              instances: [{ prompt: cleanPrompt }],
              parameters: {
                sampleCount: 1,
                aspectRatio: aspectRatio === "1:1" ? "1:1" : (aspectRatio === "4:3" ? "4:3" : "16:9")
              }
            })
          });
          if (response.ok) {
            const data = await response.json();
            const b64 = data && data.predictions && data.predictions[0] && data.predictions[0].bytesBase64Encoded;
            if (b64) {
              const buffer = Buffer.from(b64, "base64");
              const filename = `ai_img_${Date.now()}.png`;
              const localPath = storage.getImagePath(projectId, filename);
              fs.writeFileSync(localPath, buffer);
              return {
                realAi: true,
                fallback: false,
                buffer,
                localPath,
                filename,
                mimeType: "image/png",
                width: 1280,
                height: 720,
                model: targetModel,
                provider: "google",
                url: `/api/teacher/images/${projectId}/${filename}`
              };
            }
          }
        } else {
          // 9router / OpenAI compatible /v1/images/generations
          const url = `${cfg.routerBaseUrl || "http://127.0.0.1:20128/v1"}/images/generations`;
          const response = await fetchImpl(url, {
            method: "POST",
            headers: {
              "Content-Type": "application/json",
              "Authorization": `Bearer ${apiKey}`
            },
            body: JSON.stringify({
              model: targetModel,
              prompt: cleanPrompt,
              size: aspectRatio === "1:1" ? "1024x1024" : "1280x720",
              response_format: "b64_json"
            })
          });
          if (response.ok) {
            const data = await response.json();
            const b64 = data && data.data && data.data[0] && data.data[0].b64_json;
            if (b64) {
              const buffer = Buffer.from(b64, "base64");
              const filename = `ai_img_${Date.now()}.png`;
              const localPath = storage.getImagePath(projectId, filename);
              fs.writeFileSync(localPath, buffer);
              return {
                realAi: true,
                fallback: false,
                buffer,
                localPath,
                filename,
                mimeType: "image/png",
                width: 1280,
                height: 720,
                model: targetModel,
                provider: "9router",
                url: `/api/teacher/images/${projectId}/${filename}`
              };
            }
          }
        }
      } catch (_) {
        // Fall through to fallback
      }
    }

    // 2. Educational Vector SVG Fallback (strictly marked realAi: false, fallback: true)
    const filename = `fallback_img_${Date.now()}.svg`;
    const targetPath = storage.getImagePath(projectId, filename);
    const safePrompt = cleanPrompt.slice(0, 80).replace(/[<>&"]/g, "");
    const svg = `<svg xmlns="http://www.w3.org/2000/svg" width="1280" height="720" viewBox="0 0 1280 720">
      <defs>
        <linearGradient id="g" x1="0%" y1="0%" x2="100%" y2="100%">
          <stop offset="0%" stop-color="#1E3A8A"/>
          <stop offset="100%" stop-color="#3B82F6"/>
        </linearGradient>
      </defs>
      <rect width="1280" height="720" fill="url(#g)"/>
      <circle cx="640" cy="360" r="160" fill="rgba(255,255,255,0.12)"/>
      <text x="640" y="340" font-family="Segoe UI, Arial, sans-serif" font-size="32" fill="#FFFFFF" text-anchor="middle" font-weight="bold">
        HÌNH MINH HỌA BÀI HỌC
      </text>
      <text x="640" y="390" font-family="Segoe UI, Arial, sans-serif" font-size="22" fill="#93C5FD" text-anchor="middle">
        ${safePrompt}
      </text>
    </svg>`;
    fs.writeFileSync(targetPath, Buffer.from(svg));

    return {
      realAi: false,
      fallback: true,
      localPath: targetPath,
      filename,
      mimeType: "image/svg+xml",
      width: 1280,
      height: 720,
      model: targetModel,
      provider: "fallback_svg",
      url: `/api/teacher/images/${projectId}/${filename}`
    };
  }

  // AI Image generation helper
  async generateIllustrationImage(projectId, prompt, options = {}) {
    return this.generateImage({
      projectId,
      prompt,
      ...options
    });
  }
}

let defaultAiService = null;
function getTeacherAiService(serverConfig) {
  if (!defaultAiService) {
    defaultAiService = new TeacherAiService(serverConfig);
  }
  return defaultAiService;
}

module.exports = {
  TeacherAiService,
  getTeacherAiService,
  resolveAiRuntime,
  setSessionKeys,
  getSessionKeys,
  LessonPlanSchema,
  SlideDeckSchema,
  sanitizeSlideDeck,
  sanitizeLessonPlan
};
