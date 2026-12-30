"use strict";

const fs = require("fs");
const os = require("os");
const path = require("path");
const crypto = require("crypto");
const EventEmitter = require("events");
const { parseDocxScheduleV2 } = require("../schedule-parser/docxScheduleParserV2");
const { parseTeachingSchedule } = require("../schedule-parser/scheduleParser");
const { createScheduleItemV2 } = require("../schedule-parser/scheduleItemV2");
const { normalizeDayOfWeek } = require("../schedule-parser/scheduleRowNormalizer");
const { normalizeSubjectName, slugifyVietnamese } = require("../utils");
const { runPreflightReadiness } = require("./preflight");
const { resolveItemSourceBundle } = require("./sourceResolver");
const { createWeekBlueprint } = require("../week-blueprint/weekBlueprint");
const { generateLessonPlanV2 } = require("../generator/lessonPlanGeneratorV2");
const { renderWeekRunItemDocx, packageWeekRunZip } = require("../week-export/weekExporterV2");

// Global event bus for SSE progress broadcasting
const runEvents = new EventEmitter();
runEvents.setMaxListeners(200);

const MAX_SOURCE_EXCERPT_CHARS = 18000;

function isPdfInput(buffer, filename = "") {
  if (typeof filename === "string" && filename.toLowerCase().trim().endsWith(".pdf")) {
    return true;
  }
  if (Buffer.isBuffer(buffer) && buffer.length >= 4) {
    return buffer[0] === 0x25 && buffer[1] === 0x50 && buffer[2] === 0x44 && buffer[3] === 0x46;
  }
  return false;
}

function isFatalApiKeyError(err) {
  if (!err) return false;
  if (err.code === "MISSING_API_KEY" || err.code === "INVALID_API_KEY") return true;
  const msg = String(err.message || "");
  return /chưa thiết lập api key|missing api key|invalid api key|api key.*không hợp lệ|unauthorized|http\s*401/i.test(msg);
}

function convertV1ItemToV2(v1Item = {}, idx = 0, profile = null) {
  const rawSubject = v1Item.subject || "";
  const baseTitle = v1Item.lesson_title || v1Item.lessonTitle || "";
  const existingPart = v1Item.lesson_part || v1Item.lessonPart || "";
  const rawTitle = (existingPart && baseTitle && !baseTitle.includes(existingPart))
    ? `${baseTitle} (${existingPart})`
    : baseTitle;
  const rawAdjustment = v1Item.adjustment || "";
  const rawDay = v1Item.day_of_week || v1Item.dayOfWeek || "";
  const dayOfWeek = normalizeDayOfWeek(rawDay) || rawDay;
  const teachingDate = v1Item.date || "";
  const schedulePeriod = Number(v1Item.period_number || v1Item.periodNumber) || 1;

  const itemV2 = createScheduleItemV2({
    id: v1Item.id || null,
    sourceTable: 0,
    sourceRow: idx + 1,
    teachingDate,
    dayOfWeek,
    schedulePeriod,
    rawSubject,
    rawTitle,
    rawAdjustment,
    profile
  });

  if (existingPart && !itemV2.lessonPart) {
    itemV2.lessonPart = existingPart;
  }

  const v1IsSpecialist = v1Item.teacher_type === "specialist"
    || v1Item.teacherType === "specialist"
    || v1Item.isSpecialist === true
    || v1Item.is_specialist === true
    || v1Item.should_generate === 0
    || v1Item.shouldGenerate === false;

  if (v1IsSpecialist && itemV2.generationPolicy !== "SKIP_SPECIALIST") {
    itemV2.isSpecialist = true;
    itemV2.generationPolicy = "SKIP_SPECIALIST";
    itemV2.sourcePolicy = "none";
    itemV2.specialistReason = itemV2.specialistReason || {
      code: "V1_SPECIALIST",
      message: "Tiết học do giáo viên bộ môn phụ trách"
    };
  }

  return itemV2;
}

function buildDiagnosticsForItems(items = []) {
  const specialistCount = items.filter(i => i.generationPolicy === "SKIP_SPECIALIST" || i.isSpecialist).length;
  const processableCount = items.length - specialistCount;
  const dailyDistribution = items.reduce((acc, it) => {
    const key = it.dayOfWeek || "Khác";
    acc[key] = (acc[key] || 0) + 1;
    return acc;
  }, {});
  return {
    totalRows: items.length,
    specialistSkipped: specialistCount,
    processableCount,
    dailyDistribution
  };
}

function resolveBookConfigForSubject(profile, subject) {
  if (!profile || !profile.subjectBooks || typeof profile.subjectBooks !== "object") {
    return null;
  }
  const books = profile.subjectBooks;
  const direct = books[subject];
  if (direct) {
    return typeof direct === "string" ? { series: direct, volume: 1 } : direct;
  }
  const norm = normalizeSubjectName(subject);
  if (norm && books[norm]) {
    const val = books[norm];
    return typeof val === "string" ? { series: val, volume: 1 } : val;
  }
  const aliasMap = {
    "TNXH": "Tự nhiên và Xã hội",
    "Tự nhiên và Xã hội": "TNXH",
    "HĐTN": "Hoạt động trải nghiệm",
    "Hoạt động trải nghiệm": "HĐTN"
  };
  const alias = aliasMap[subject];
  if (alias && books[alias]) {
    const val = books[alias];
    return typeof val === "string" ? { series: val, volume: 1 } : val;
  }
  return null;
}

function matchesSeriesFlexible(tb, rawSeries, seriesById) {
  if (!rawSeries) return true;
  const target = String(rawSeries).trim();
  const targetLower = target.toLowerCase();
  const targetSlug = slugifyVietnamese(target);

  const tbId = String(tb.book_series_id || "");
  const tbIdLower = tbId.toLowerCase();
  const tbName = String(tb.book_series_name || "");
  const tbNameLower = tbName.toLowerCase();
  const tbNameSlug = tbName ? slugifyVietnamese(tbName) : "";

  if (
    tbId === target
    || tbIdLower === targetLower
    || tbIdLower === targetSlug
    || (tbName && (tbNameLower === targetLower || tbNameSlug === targetSlug))
  ) {
    return true;
  }

  const bs = seriesById && seriesById.get(tb.book_series_id);
  if (bs) {
    const bsSlug = String(bs.slug || "").toLowerCase();
    const bsName = String(bs.name || "");
    const bsNameLower = bsName.toLowerCase();
    const bsNameSlug = bsName ? slugifyVietnamese(bsName) : "";
    if (
      bs.id === target
      || bsSlug === targetLower
      || bsSlug === targetSlug
      || bsNameLower === targetLower
      || bsNameSlug === targetSlug
    ) {
      return true;
    }
    if (targetSlug.length >= 6 && bsSlug.length >= 6) {
      if (targetSlug.startsWith(bsSlug) || bsSlug.startsWith(targetSlug)) return true;
      if (bsNameSlug && (bsNameSlug.startsWith(targetSlug) || targetSlug.startsWith(bsNameSlug))) return true;
    }
  }
  return false;
}

/**
 * WeekRunOrchestrator coordinates end-to-end weekly lesson plan processing
 * with stage checkpointing, lease locks, idempotency, and recovery.
 */
class WeekRunOrchestrator {
  constructor({ db, storage, aiService = null, maxConcurrentAi = 2 } = {}) {
    this.db = db;
    this.storage = storage;
    this.aiService = aiService;
    this.maxConcurrentAi = maxConcurrentAi;
    this.activeRuns = new Map(); // runId -> AbortController
  }

  emitRunEvent(runId, type, data = {}) {
    runEvents.emit(`run:${runId}`, {
      type,
      runId,
      timestamp: new Date().toISOString(),
      ...data
    });
  }

  /**
   * Creates or retrieves an existing week run (Idempotent).
   */
  async createRun({
    fileBuffer = null,
    filename = "ke_hoach_tuan.docx",
    scheduleId = null,
    profile = null,
    idempotencyKey = null,
    options = {}
  } = {}) {
    let effectiveBuffer = fileBuffer;
    let fileHash = null;

    if (scheduleId && (!effectiveBuffer || effectiveBuffer.length === 0)) {
      const schedule = typeof this.db.getSchedule === "function" ? this.db.getSchedule(scheduleId) : null;
      if (!schedule) {
        throw new Error(`Không tìm thấy kế hoạch dạy học tuần với ID: ${scheduleId}`);
      }
      if (schedule.raw_path && fs.existsSync(schedule.raw_path)) {
        effectiveBuffer = fs.readFileSync(schedule.raw_path);
        fileHash = crypto.createHash("sha256").update(effectiveBuffer).digest("hex");
      } else {
        fileHash = crypto.createHash("sha256").update(JSON.stringify(schedule.items || [])).digest("hex");
      }
    } else if (effectiveBuffer && Buffer.isBuffer(effectiveBuffer) && effectiveBuffer.length > 0) {
      fileHash = crypto.createHash("sha256").update(effectiveBuffer).digest("hex");
    } else if (effectiveBuffer) {
      effectiveBuffer = Buffer.from(effectiveBuffer);
      fileHash = crypto.createHash("sha256").update(effectiveBuffer).digest("hex");
    } else {
      throw new Error("Cần cung cấp tệp kế hoạch dạy học tuần hoặc scheduleId.");
    }

    // 1. Idempotency check by key (unless forceNew === true)
    if (idempotencyKey && options.forceNew !== true) {
      const existingKey = this.db.findWeekRunByIdempotency(idempotencyKey);
      if (existingKey) {
        return { run: existingKey, isExisting: true };
      }
    }

    // 2. Reuse check by file hash (unless forceNew === true)
    if (options.forceNew !== true) {
      const existingFile = this.db.findWeekRunByFileHash(fileHash);
      if (existingFile) {
        return { run: existingFile, isExisting: true };
      }
    }

    const runId = crypto.randomUUID();
    const generationToken = crypto.randomUUID();

    // 3. Create run record in DB
    const initialRun = this.db.createWeekRun({
      id: runId,
      scheduleId: scheduleId || null,
      profileId: profile ? profile.profileId : null,
      profileSnapshot: profile,
      status: "queued",
      stage: "queued",
      fileHash,
      idempotencyKey: options.forceNew === true ? null : idempotencyKey,
      generationToken,
      progress: {
        total: 0,
        parsed: 0,
        skippedSpecialist: 0,
        resolved: 0,
        waitingForInput: 0,
        supplementedCount: 0,
        planned: 0,
        generated: 0,
        qaPassed: 0,
        failedCount: 0,
        rendered: 0,
        ready: 0
      }
    });

    return { run: initialRun, isExisting: false };
  }

  /**
   * Internal helper to parse schedule from DOCX buffer, PDF buffer, or persisted DB scheduleId.
   */
  async _parseScheduleInput({ fileBuffer = null, filename = "", scheduleId = null, profile = null } = {}) {
    let bufferToParse = fileBuffer;
    let effectiveFilename = filename || "";

    // If scheduleId is supplied without fileBuffer, inspect DB schedule
    if ((!bufferToParse || bufferToParse.length === 0) && scheduleId) {
      const schedule = typeof this.db.getSchedule === "function" ? this.db.getSchedule(scheduleId) : null;
      if (!schedule) {
        throw new Error(`Không tìm thấy kế hoạch dạy học tuần với ID: ${scheduleId}`);
      }
      if (schedule.raw_path && fs.existsSync(schedule.raw_path)) {
        bufferToParse = fs.readFileSync(schedule.raw_path);
        effectiveFilename = effectiveFilename || schedule.raw_filename || path.basename(schedule.raw_path);
      } else if (Array.isArray(schedule.items) && schedule.items.length > 0) {
        const itemsV2 = schedule.items.map((v1Item, idx) => convertV1ItemToV2(v1Item, idx, profile));
        return {
          schedule: {
            weekNumber: schedule.week_number || 1,
            startDate: schedule.start_date || "",
            endDate: schedule.end_date || "",
            warnings: []
          },
          items: itemsV2,
          diagnostics: buildDiagnosticsForItems(itemsV2)
        };
      } else {
        throw new Error(`Kế hoạch dạy học tuần ${scheduleId} không có tệp gốc và cũng chưa có danh sách tiết học.`);
      }
    }

    if (!bufferToParse || bufferToParse.length === 0) {
      throw new Error("Thiếu dữ liệu tệp kế hoạch dạy học tuần để phân tích.");
    }

    const buf = Buffer.isBuffer(bufferToParse) ? bufferToParse : Buffer.from(bufferToParse);

    if (isPdfInput(buf, effectiveFilename)) {
      const tempDir = (this.storage && this.storage.paths && this.storage.paths.temp) || os.tmpdir();
      try { fs.mkdirSync(tempDir, { recursive: true }); } catch (_) {}
      const tempPdfPath = path.join(tempDir, `schedule_${crypto.randomUUID()}.pdf`);
      fs.writeFileSync(tempPdfPath, buf);
      try {
        const v1Parsed = await parseTeachingSchedule(tempPdfPath);
        const itemsV2 = (v1Parsed.items || []).map((v1Item, idx) => convertV1ItemToV2(v1Item, idx, profile));
        return {
          schedule: {
            weekNumber: (v1Parsed.schedule && v1Parsed.schedule.weekNumber) || 1,
            startDate: (v1Parsed.schedule && v1Parsed.schedule.startDate) || "",
            endDate: (v1Parsed.schedule && v1Parsed.schedule.endDate) || "",
            warnings: (v1Parsed.schedule && v1Parsed.schedule.warnings) || []
          },
          items: itemsV2,
          diagnostics: buildDiagnosticsForItems(itemsV2)
        };
      } finally {
        try { if (fs.existsSync(tempPdfPath)) fs.unlinkSync(tempPdfPath); } catch (_) {}
      }
    }

    // Default: DOCX V2 parser
    return parseDocxScheduleV2(buf, { profile });
  }

  /**
   * Loads matching catalog entries for an item from DB textbooks.
   */
  _loadCatalogEntriesForItem(item, profile) {
    if (!this.db || typeof this.db.listTextbooks !== "function" || typeof this.db.getCatalogLessons !== "function") {
      return [];
    }
    const grade = profile && profile.grade;
    const subject = item.canonicalSubject;
    if (!grade || !subject) return [];

    const normSubj = normalizeSubjectName(subject).toLowerCase();
    const rawSubj = String(subject).trim().toLowerCase();
    const bookCfg = resolveBookConfigForSubject(profile, subject);
    const configuredSeries = bookCfg && bookCfg.series ? bookCfg.series : "";

    const allSeries = typeof this.db.listBookSeries === "function" ? this.db.listBookSeries() : [];
    const seriesById = new Map(allSeries.map(s => [s.id, s]));

    const gradeTextbooks = this.db.listTextbooks({ grade });
    const subjectTextbooks = gradeTextbooks.filter(tb => {
      const tbNorm = normalizeSubjectName(String(tb.subject || "")).toLowerCase();
      const tbRaw = String(tb.subject || "").trim().toLowerCase();
      return tbNorm === normSubj || tbRaw === rawSubj;
    });

    if (subjectTextbooks.length === 0) return [];

    let candidateTbs = subjectTextbooks;
    if (configuredSeries) {
      const seriesMatched = subjectTextbooks.filter(tb => matchesSeriesFlexible(tb, configuredSeries, seriesById));
      if (seriesMatched.length > 0) {
        candidateTbs = seriesMatched;
      }
    }

    // Sort preferred volume & indexed textbooks first
    const targetVolume = bookCfg && bookCfg.volume ? Number(bookCfg.volume) : null;
    candidateTbs.sort((a, b) => {
      const aScore = (a.index_status === "indexed" || a.index_status === "completed" ? 100 : 0)
        + (targetVolume && Number(a.volume) === targetVolume ? 50 : 0);
      const bScore = (b.index_status === "indexed" || b.index_status === "completed" ? 100 : 0)
        + (targetVolume && Number(b.volume) === targetVolume ? 50 : 0);
      return bScore - aScore;
    });

    const entries = [];
    for (const tb of candidateTbs) {
      try {
        const lessons = this.db.getCatalogLessons(tb.id) || [];
        for (const lesson of lessons) {
          if (lesson.status === "rejected") continue;
          entries.push({
            ...lesson,
            textbook_id: lesson.textbook_id || tb.id,
            grade: Number(tb.grade),
            subject: item.canonicalSubject,
            textbook_subject: tb.subject,
            book_series_id: tb.book_series_id,
            volume: tb.volume
          });
        }
      } catch (_) {}
    }

    return entries;
  }

  /**
   * Reads compact textbook page excerpts for matched textbook references (capped at ~18,000 chars).
   */
  _loadTextbookPageExcerpts(sourceBundle) {
    if (!sourceBundle || !Array.isArray(sourceBundle.references) || !this.db || typeof this.db.getTextbookPages !== "function") {
      return [];
    }

    const tbRef = sourceBundle.references.find(r => r && r.type === "textbook" && r.resourceId && r.pageRange);
    if (!tbRef) return [];

    try {
      const startPage = Number(tbRef.pageRange.startPage) || 1;
      const endPage = Number(tbRef.pageRange.endPage) || startPage;
      const pages = this.db.getTextbookPages(tbRef.resourceId, startPage, endPage) || [];
      const excerpts = [];
      let totalChars = 0;

      for (const p of pages) {
        if (totalChars >= MAX_SOURCE_EXCERPT_CHARS) break;
        const rawText = String(p.text_content || p.raw_text || p.searchable_text || "").trim();
        if (!rawText) continue;

        const remaining = MAX_SOURCE_EXCERPT_CHARS - totalChars;
        const snippet = rawText.length > remaining ? rawText.slice(0, remaining) : rawText;
        excerpts.push({
          pageNumber: p.page_number,
          printedPageNumber: p.printed_page_number !== undefined && p.printed_page_number !== null ? p.printed_page_number : p.page_number,
          text: snippet
        });
        totalChars += snippet.length;
      }

      return excerpts;
    } catch (_) {
      return [];
    }
  }

  /**
   * Starts or resumes processing for a week run from its last checkpoint.
   */
  async startRun(runId, {
    fileBuffer = null,
    filename = "",
    scheduleId = null,
    profile = null,
    aiClient = null,
    options = {}
  } = {}) {
    const run = this.db.getWeekRun(runId);
    if (!run) {
      throw new Error(`Không tìm thấy phiên soạn tuần với ID: ${runId}`);
    }

    const effectiveAiClient = aiClient || this.aiService || null;
    const effectiveScheduleId = scheduleId || run.scheduleId || run.schedule_id || null;
    let effectiveProfile = profile || run.profileSnapshot || null;

    // Abort controller for cancellation
    const abortController = new AbortController();
    this.activeRuns.set(runId, abortController);
    const runErrors = [];

    try {
      // Stage 1: Parsing
      if (run.stage === "queued" || run.stage === "parsing") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "parsing", "parsing");
        this.emitRunEvent(runId, "stage:parsing", { message: "Đang đọc kế hoạch dạy học tuần..." });

        const parsed = await this._parseScheduleInput({
          fileBuffer,
          filename,
          scheduleId: effectiveScheduleId,
          profile: effectiveProfile
        });
        const items = parsed.items || [];

        // Persist parsed items into DB with full metadata
        for (const item of items) {
          this.db.createWeekRunItem({
            runId,
            scheduleItemId: item.id,
            teachingDate: item.teachingDate,
            dayOfWeek: item.dayOfWeek,
            schedulePeriod: item.schedulePeriod,
            canonicalSubject: item.canonicalSubject,
            originalSubject: item.originalSubject,
            lessonTitle: item.normalizedLessonTitle,
            lessonPart: item.lessonPart,
            lessonType: item.lessonType,
            status: item.generationPolicy === "SKIP_SPECIALIST" ? "skipped_specialist" : "pending",
            blockedReason: item.specialistReason ? item.specialistReason.message : null,
            tags: item.tags || [],
            parsedAdjustments: item.parsedAdjustments || null,
            lessonNumber: item.lessonNumber !== undefined ? item.lessonNumber : null,
            sourcePolicy: item.sourcePolicy || null,
            generationPolicy: item.generationPolicy || "GENERATE",
            originalLessonTitle: item.originalLessonTitle || item.normalizedLessonTitle || "",
            rawAdjustment: item.rawAdjustments || item.rawAdjustment || ""
          });
        }

        this.db.updateWeekRun(runId, {
          stage: "resolving",
          weekNumber: parsed.schedule.weekNumber,
          startDate: parsed.schedule.startDate,
          endDate: parsed.schedule.endDate,
          diagnostics: parsed.diagnostics,
          progress: {
            total: parsed.diagnostics.totalRows,
            parsed: parsed.diagnostics.totalRows,
            skippedSpecialist: parsed.diagnostics.specialistSkipped,
            processable: parsed.diagnostics.processableCount
          }
        });

        this.emitRunEvent(runId, "stage:parsed", {
          totalRows: parsed.diagnostics.totalRows,
          specialistSkipped: parsed.diagnostics.specialistSkipped,
          processableCount: parsed.diagnostics.processableCount
        });
      }

      // Stage 2: Preflight & Source Resolving
      const currentRun = this.db.getWeekRun(runId);
      if (currentRun.stage === "resolving") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "resolving", "resolving");
        this.emitRunEvent(runId, "stage:resolving", { message: "Đang kiểm tra hồ sơ và ghép nguồn học liệu..." });

        // Sync missing grade or subjectBooks from DB TeachingProfileV2
        if (
          !effectiveProfile
          || !effectiveProfile.grade
          || !effectiveProfile.subjectBooks
          || Object.keys(effectiveProfile.subjectBooks).length === 0
        ) {
          const dbProfile = typeof this.db.getTeachingProfileV2 === "function" ? this.db.getTeachingProfileV2() : null;
          if (dbProfile) {
            effectiveProfile = {
              ...dbProfile,
              ...(effectiveProfile || {}),
              grade: (effectiveProfile && effectiveProfile.grade) ? effectiveProfile.grade : dbProfile.grade,
              subjectBooks: (effectiveProfile && effectiveProfile.subjectBooks && Object.keys(effectiveProfile.subjectBooks).length > 0)
                ? effectiveProfile.subjectBooks
                : (dbProfile.subjectBooks || {})
            };
          }
        }

        // Safety fallback: ensure grade is never null if teacher DB has default grade configured
        if (!effectiveProfile.grade) {
          const v1Profile = typeof this.db.getTeachingProfile === "function" ? this.db.getTeachingProfile() : null;
          const fallbackGrade = (v1Profile && (v1Profile.defaultGrade || v1Profile.default_grade)) || 3;
          effectiveProfile.grade = Number(fallbackGrade) || 3;
        }
        if (!effectiveProfile.subjectBooks || Object.keys(effectiveProfile.subjectBooks).length === 0) {
          const defaultSeries = (effectiveProfile && effectiveProfile.defaultBookSeriesId) || "ket-noi-tri-thuc";
          effectiveProfile.subjectBooks = {
            "Tiếng Việt": { series: defaultSeries, volume: 1 },
            "Toán": { series: defaultSeries, volume: 1 },
            "Tự nhiên và Xã hội": { series: defaultSeries, volume: 1 },
            "TNXH": { series: defaultSeries, volume: 1 },
            "Đạo đức": { series: defaultSeries, volume: 1 },
            "Công nghệ": { series: defaultSeries, volume: 1 },
            "Hoạt động trải nghiệm": { series: defaultSeries, volume: 1 },
            "HĐTN": { series: defaultSeries, volume: 1 }
          };
        }

        const items = this.db.getWeekRunItems(runId);
        const preflight = runPreflightReadiness({ profile: effectiveProfile, items, db: this.db });

        // Only pause when grade is still unconfigured
        if (!preflight.ready && preflight.blockingIssues.some(i => i.code === "GRADE_NOT_CONFIGURED" || i.code === "PROFILE_NULL")) {
          this.updateRunStatus(runId, "waiting_for_input", "resolving", {
            blockingIssues: preflight.blockingIssues
          });
          this.emitRunEvent(runId, "run:waiting_for_input", {
            blockingIssues: preflight.blockingIssues
          });
          return this.db.getWeekRun(runId);
        }

        const strictSourceGating = options.strictSourceGating === true || options.continueOnMissingSource === false;

        // Resolve source bundles for each processable item
        let waitingCount = 0;
        let resolvedCount = 0;
        let supplementedCount = 0;

        for (const item of items) {
          if (item.status === "skipped_specialist") continue;

          const catalogEntries = this._loadCatalogEntriesForItem(item, effectiveProfile);
          const res = resolveItemSourceBundle({
            item,
            profile: effectiveProfile,
            catalogEntries
          });

          // Load textbook page excerpts if matched
          const pageExcerpts = this._loadTextbookPageExcerpts(res.sourceBundle);
          if (pageExcerpts.length > 0) {
            res.sourceBundle.pageExcerpts = pageExcerpts;
          }

          if (res.requiresInput) {
            const issueMessages = (res.issues || []).map(i => i.message || i.reason).filter(Boolean);
            if (strictSourceGating) {
              waitingCount++;
              this.db.updateWeekRunItem(item.id, {
                status: "waiting_for_input",
                sourceBundle: res.sourceBundle,
                blockedReason: issueMessages.join("; ") || "Thiếu nguồn tài liệu."
              });
            } else {
              // Non-blocking curriculum AI fallback mode
              resolvedCount++;
              supplementedCount++;
              res.sourceBundle.supplementalPolicy = "curriculum_ai_fallback";
              res.sourceBundle.warnings = (res.issues || []).map(i => ({
                code: i.code || "SOURCE_SUPPLEMENTED",
                message: i.message || i.reason || "Chưa có tài liệu gốc, soạn theo chuẩn CT GDPT 2018."
              }));
              this.db.updateWeekRunItem(item.id, {
                status: "resolved",
                sourceBundle: res.sourceBundle,
                blockedReason: issueMessages.join("; ") || null
              });
            }
          } else {
            resolvedCount++;
            this.db.updateWeekRunItem(item.id, {
              status: "resolved",
              sourceBundle: res.sourceBundle,
              blockedReason: null
            });
          }
        }

        this.db.updateWeekRun(runId, {
          stage: "planning",
          progress: {
            ...currentRun.progress,
            resolved: resolvedCount,
            waitingForInput: waitingCount,
            supplementedCount
          }
        });
      }

      // Stage 3: Planning & WeekBlueprint
      const runAfterResolving = this.db.getWeekRun(runId);
      if (runAfterResolving.stage === "planning") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "planning", "planning");
        this.emitRunEvent(runId, "stage:planning", { message: "Đang lập Lesson Blueprint và sơ đồ kế thừa tuần..." });

        const items = this.db.getWeekRunItems(runId);
        const blueprint = createWeekBlueprint({
          weekId: runId,
          weekNumber: runAfterResolving.week_number || 1,
          dateRange: {
            startDate: runAfterResolving.start_date,
            endDate: runAfterResolving.end_date
          },
          profile: effectiveProfile,
          items
        });

        // Save lesson group blueprints
        for (const grp of blueprint.lessonGroups) {
          this.db.saveLessonGroupBlueprint({
            runId,
            subject: grp.subject,
            groupKey: grp.groupKey,
            title: grp.title,
            blueprint: grp
          });
        }

        // Mark resolved items as planned (lookup by item.id OR item.schedule_item_id)
        for (const item of items) {
          if (item.status === "resolved") {
            const rawDep = blueprint.dependencyGraph[item.id]
              || blueprint.dependencyGraph[item.schedule_item_id]
              || blueprint.dependencyGraph[item.scheduleItemId]
              || {};
            const dep = {
              ...rawDep,
              continuityDirective: rawDep.continuityDirective
                || ((rawDep.sequenceIndex || 1) > 1
                  ? `Kế thừa tiến trình và kiến thức từ tiết trước trong bài (${rawDep.sequenceIndex}/${rawDep.totalInGroup || rawDep.sequenceIndex})`
                  : "Khởi động tiếp cận bài mới")
            };
            this.db.updateWeekRunItem(item.id, {
              status: "planned",
              lessonBlueprint: dep
            });
          }
        }

        this.db.updateWeekRun(runId, {
          stage: "generating",
          status: (runAfterResolving.progress && runAfterResolving.progress.waitingForInput > 0) ? "partial" : "generating"
        });

        this.emitRunEvent(runId, "stage:planned", {
          totalGroups: blueprint.lessonGroups.length
        });
      }

      // Stage 4: Generation & Pedagogical QA (Sequential Mon -> Fri)
      const runAfterPlanning = this.db.getWeekRun(runId);
      if (runAfterPlanning.stage === "generating") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "generating", "generating");

        const items = this.db.getWeekRunItems(runId);
        const plannedItems = items.filter(i => i.status === "planned");

        const concurrency = Math.max(1, Math.min(8, options.concurrency || 4));

        this.emitRunEvent(runId, "stage:generating", {
          message: `Đang soạn giáo án song song (${concurrency} luồng) cho ${plannedItems.length} tiết...`,
          total: plannedItems.length,
          concurrency
        });

        let generatedCount = 0;
        let qaPassedCount = 0;
        let failedCount = 0;
        const previousSessionSummaries = {};

        // Track in-flight items per lesson group to preserve sequential dependency for same groupKey
        const inFlightGroups = new Set();
        const pendingItems = [...plannedItems];

        const processItem = async (item, itemIndex) => {
          this.checkAborted(abortController);

          this.emitRunEvent(runId, "item:generating", {
            itemId: item.id,
            index: itemIndex + 1,
            total: plannedItems.length,
            dayOfWeek: item.dayOfWeek,
            schedulePeriod: item.schedulePeriod,
            subject: item.canonicalSubject,
            title: item.lessonTitle,
            lessonPart: item.lessonPart
          });

          const groupKey = (item.lessonBlueprint && item.lessonBlueprint.groupKey) || null;
          const prevList = (groupKey && previousSessionSummaries[groupKey])
            ? [...previousSessionSummaries[groupKey]]
            : [];

          let sourcePagesText = "";
          if (item.sourceBundle && Array.isArray(item.sourceBundle.pageExcerpts) && item.sourceBundle.pageExcerpts.length > 0) {
            sourcePagesText = item.sourceBundle.pageExcerpts
              .map(p => `<SOURCE_PAGE page="${p.printedPageNumber || p.pageNumber}">\n${p.text}\n</SOURCE_PAGE>`)
              .join("\n\n");
          }

          try {
            const res = await generateLessonPlanV2({
              item,
              profile: effectiveProfile,
              sourceBundle: item.sourceBundle,
              blueprint: item.lessonBlueprint,
              aiClient: effectiveAiClient,
              options: {
                ...options,
                previousSessionSummaries: prevList,
                sourcePagesText
              }
            });

            // Save generated lesson plan into database
            const planId = crypto.randomUUID();
            let validV1ScheduleItemId = null;
            try {
              if (item.scheduleItemId && typeof this.db.getScheduleItem === "function" && this.db.getScheduleItem(item.scheduleItemId)) {
                validV1ScheduleItemId = item.scheduleItemId;
              }
            } catch (_) {}

            const planIdentity = (res.plan && res.plan.identity) || {};
            const qaStatus = res.qaResult.isValid ? "passed" : "review";

            this.db.saveGeneratedLessonPlan({
              id: planId,
              scheduleItemId: validV1ScheduleItemId,
              subject: planIdentity.subject || item.canonicalSubject || "",
              grade: planIdentity.grade || (effectiveProfile && effectiveProfile.grade) || 3,
              bookSeriesId: planIdentity.bookSeriesId || "",
              lessonTitle: planIdentity.lessonTitle || item.lessonTitle || "",
              lessonPart: planIdentity.lessonPart || item.lessonPart || "",
              plan: res.plan,
              qaStatus,
              qaWarnings: res.qaResult.warnings || []
            });

            generatedCount++;
            if (res.qaResult.isValid) qaPassedCount++;

            this.db.updateWeekRunItem(item.id, {
              status: res.qaResult.isValid ? "qa_passed" : "needs_review",
              generatedPlanId: planId
            });

            // Save short summary for downstream sessions in the same lesson group
            if (groupKey) {
              if (!previousSessionSummaries[groupKey]) {
                previousSessionSummaries[groupKey] = [];
              }
              const actNames = (res.plan && Array.isArray(res.plan.activities))
                ? res.plan.activities.map(a => a.name).filter(Boolean).join(", ")
                : "";
              previousSessionSummaries[groupKey].push({
                lessonPart: item.lessonPart || `Tiết ${prevList.length + 1}`,
                title: item.lessonTitle,
                summary: `Các hoạt động đã dạy: ${actNames}`.slice(0, 350)
              });
            }

            const groundingMode = (res.plan && res.plan.metadata && res.plan.metadata.groundingMode)
              || (sourcePagesText ? "textbook" : "curriculum_ai");
            const itemWarnings = [
              ...((item.sourceBundle && Array.isArray(item.sourceBundle.warnings)) ? item.sourceBundle.warnings : []),
              ...((res.qaResult && Array.isArray(res.qaResult.warnings)) ? res.qaResult.warnings : [])
            ];

            this.emitRunEvent(runId, "item:generated", {
              itemId: item.id,
              index: itemIndex + 1,
              total: plannedItems.length,
              dayOfWeek: item.dayOfWeek,
              schedulePeriod: item.schedulePeriod,
              subject: item.canonicalSubject,
              title: item.lessonTitle,
              lessonPart: item.lessonPart,
              planId,
              qaStatus,
              repairRounds: res.repairRounds,
              groundingMode,
              warnings: itemWarnings,
              docxBase64Url: "/api/teacher/v2/week-runs/" + runId + "/items/" + item.id + "/docx-base64"
            });
          } catch (itemErr) {
            if (itemErr && (itemErr.name === "AbortError" || itemErr.message === "RUN_CANCELLED")) {
              throw itemErr;
            }

            failedCount++;
            const errRecord = {
              stage: "generating",
              itemId: item.id,
              dayOfWeek: item.dayOfWeek,
              schedulePeriod: item.schedulePeriod,
              subject: item.canonicalSubject,
              title: item.lessonTitle,
              error: itemErr.message
            };
            runErrors.push(errRecord);

            this.db.updateWeekRunItem(item.id, {
              status: "failed",
              blockedReason: itemErr.message
            });

            this.emitRunEvent(runId, "item:error", {
              itemId: item.id,
              index: itemIndex + 1,
              total: plannedItems.length,
              dayOfWeek: item.dayOfWeek,
              schedulePeriod: item.schedulePeriod,
              subject: item.canonicalSubject,
              title: item.lessonTitle,
              error: itemErr.message
            });

            // Stop immediately on fatal API key errors to avoid repeating 20+ identical failures
            if (isFatalApiKeyError(itemErr)) {
              throw itemErr;
            }
          } finally {
            if (groupKey) {
              inFlightGroups.delete(groupKey);
            }
          }
        };

        const runWorker = async () => {
          while (pendingItems.length > 0) {
            this.checkAborted(abortController);

            // Find first pending item whose groupKey is not currently in-flight
            let pickedIdx = -1;
            for (let i = 0; i < pendingItems.length; i++) {
              const candidate = pendingItems[i];
              const gk = (candidate.lessonBlueprint && candidate.lessonBlueprint.groupKey) || null;
              if (!gk || !inFlightGroups.has(gk)) {
                pickedIdx = i;
                break;
              }
            }

            // If all pending items belong to groups currently in-flight, wait briefly for in-flight items to complete
            if (pickedIdx === -1) {
              await new Promise(resolve => setTimeout(resolve, 50));
              continue;
            }

            const [item] = pendingItems.splice(pickedIdx, 1);
            const gk = (item.lessonBlueprint && item.lessonBlueprint.groupKey) || null;
            if (gk) {
              inFlightGroups.add(gk);
            }

            const itemIndex = plannedItems.indexOf(item);
            await processItem(item, itemIndex);
          }
        };

        const workerPromises = [];
        for (let w = 0; w < Math.min(concurrency, plannedItems.length); w++) {
          workerPromises.push(runWorker());
        }

        await Promise.all(workerPromises);

        const nextStage = options.skipDiskExport === true ? "completed" : "rendering";
        this.db.updateWeekRun(runId, {
          stage: nextStage,
          progress: {
            ...runAfterPlanning.progress,
            generated: generatedCount,
            qaPassed: qaPassedCount,
            failedCount
          }
        });

        // Word direct-insert mode: skip Stage 5 (disk DOCX) & Stage 6 (ZIP)
        if (options.skipDiskExport === true) {
          const allItems = this.db.getWeekRunItems(runId);
          const totalRows = allItems.length;
          const skippedSpecialist = allItems.filter(i => i.status === "skipped_specialist").length;
          const totalGenerated = allItems.filter(i => Boolean(i.generated_plan_id)).length;
          const totalQaPassed = allItems.filter(i => i.status === "qa_passed" || i.status === "rendered").length;
          const totalFailed = allItems.filter(i => i.status === "failed").length;
          const totalWaiting = allItems.filter(i => i.status === "waiting_for_input").length;
          const totalSupplemented = allItems.filter(
            i => i.sourceBundle && i.sourceBundle.supplementalPolicy === "curriculum_ai_fallback"
          ).length;

          const finalStatus = (totalFailed > 0 || totalWaiting > 0) ? "partial" : "completed";
          const currentDiag = (this.db.getWeekRun(runId).diagnostics) || {};
          if (runErrors.length > 0) {
            currentDiag.errors = [...(Array.isArray(currentDiag.errors) ? currentDiag.errors : []), ...runErrors];
          }

          this.db.updateWeekRun(runId, {
            stage: "completed",
            status: finalStatus,
            diagnostics: currentDiag,
            progress: {
              ...runAfterPlanning.progress,
              total: totalRows,
              skippedSpecialist,
              generated: totalGenerated,
              qaPassed: totalQaPassed,
              failedCount: totalFailed,
              waitingForInput: totalWaiting,
              supplementedCount: totalSupplemented,
              rendered: 0,
              ready: totalQaPassed,
              exported: false,
              wordDirectMode: true
            }
          });

          this.emitRunEvent(runId, "run:completed", {
            status: finalStatus,
            totalRows,
            generatedCount: totalGenerated,
            failedCount: totalFailed,
            skippedSpecialist,
            supplementedCount: totalSupplemented,
            renderedCount: 0,
            wordDirectMode: true,
            zipFilename: null,
            downloadUrl: null,
            errors: runErrors
          });

          return this.db.getWeekRun(runId);
        }
      }

      // Stage 5: Rendering Word (.docx)
      const runAfterGen = this.db.getWeekRun(runId);
      if (runAfterGen.stage === "rendering") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "rendering", "rendering");
        this.emitRunEvent(runId, "stage:rendering", { message: "Đang dựng tài liệu Word (.docx) theo mẫu chuẩn..." });

        const items = this.db.getWeekRunItems(runId);
        let renderedCount = 0;
        for (const item of items) {
          this.checkAborted(abortController);
          if (item.generated_plan_id) {
            try {
              const renderResult = await renderWeekRunItemDocx({
                item,
                run: runAfterGen,
                profile: effectiveProfile,
                db: this.db,
                storage: this.storage,
                options
              });
              renderedCount++;
              this.emitRunEvent(runId, "item:rendered", {
                itemId: item.id,
                filename: renderResult.filename
              });
            } catch (renderErr) {
              runErrors.push({
                stage: "rendering",
                itemId: item.id,
                subject: item.canonicalSubject,
                title: item.lessonTitle,
                error: renderErr.message
              });
            }
          }
        }

        this.db.updateWeekRun(runId, {
          stage: "packaging",
          progress: {
            ...runAfterGen.progress,
            rendered: renderedCount
          }
        });
      }

      // Stage 6: Packaging ZIP
      const runAfterRender = this.db.getWeekRun(runId);
      if (runAfterRender.stage === "packaging") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "packaging", "packaging");
        this.emitRunEvent(runId, "stage:packaging", { message: "Đang đóng gói toàn bộ giáo án tuần thành tệp ZIP..." });

        let pkgResult = null;
        try {
          pkgResult = await packageWeekRunZip({
            runId,
            db: this.db,
            storage: this.storage,
            options: { ...options, allowPartial: true }
          });
        } catch (pkgErr) {
          runErrors.push({
            stage: "packaging",
            error: pkgErr.message
          });
        }

        const allItems = this.db.getWeekRunItems(runId);
        const totalRows = allItems.length;
        const skippedSpecialist = allItems.filter(i => i.status === "skipped_specialist").length;
        const totalGenerated = allItems.filter(i => Boolean(i.generated_plan_id)).length;
        const totalRendered = allItems.filter(i => i.status === "rendered").length;
        const totalQaPassed = allItems.filter(i => i.status === "qa_passed" || i.status === "rendered").length;
        const totalFailed = allItems.filter(i => i.status === "failed").length;
        const totalWaiting = allItems.filter(i => i.status === "waiting_for_input").length;
        const totalSupplemented = allItems.filter(
          i => i.sourceBundle && i.sourceBundle.supplementalPolicy === "curriculum_ai_fallback"
        ).length;

        const finalStatus = (totalWaiting > 0 || totalFailed > 0) ? "partial" : "completed";
        const latestRun = this.db.getWeekRun(runId);
        const updatedDiagnostics = { ...(latestRun.diagnostics || {}) };
        if (runErrors.length > 0) {
          updatedDiagnostics.errors = [
            ...(Array.isArray(updatedDiagnostics.errors) ? updatedDiagnostics.errors : []),
            ...runErrors
          ];
        }

        const downloadUrl = pkgResult ? `/api/teacher/v2/week-runs/${runId}/export/download` : null;

        this.db.updateWeekRun(runId, {
          stage: "completed",
          status: finalStatus,
          diagnostics: updatedDiagnostics,
          progress: {
            ...runAfterRender.progress,
            total: totalRows,
            skippedSpecialist,
            generated: totalGenerated,
            qaPassed: totalQaPassed,
            failedCount: totalFailed,
            waitingForInput: totalWaiting,
            supplementedCount: totalSupplemented,
            rendered: totalRendered,
            ready: totalQaPassed,
            exported: Boolean(pkgResult)
          }
        });

        this.emitRunEvent(runId, "run:completed", {
          status: finalStatus,
          totalRows,
          generatedCount: totalGenerated,
          failedCount: totalFailed,
          skippedSpecialist,
          supplementedCount: totalSupplemented,
          renderedCount: totalRendered,
          wordDirectMode: false,
          zipFilename: pkgResult ? pkgResult.zipFilename : null,
          zipArtifactPath: pkgResult ? pkgResult.zipArtifactPath : null,
          downloadUrl,
          errors: runErrors
        });
      }

      return this.db.getWeekRun(runId);
    } catch (err) {
      if (err.name === "AbortError" || err.message === "RUN_CANCELLED") {
        this.updateRunStatus(runId, "cancelled", "cancelled", { message: "Tác vụ đã được hủy bởi người dùng." });
        this.emitRunEvent(runId, "run:cancelled");
        return this.db.getWeekRun(runId);
      }
      this.updateRunStatus(runId, "failed", "error", { message: err.message, stack: err.stack });
      this.emitRunEvent(runId, "run:failed", { error: err.message });
      throw err;
    } finally {
      this.activeRuns.delete(runId);
    }
  }

  /**
   * Submits user decisions for waiting_for_input issues.
   */
  async submitDecisions(runId, { decisions = [], expectedRevision = 1 } = {}) {
    const run = this.db.getWeekRun(runId);
    if (!run) throw new Error(`Không tìm thấy run ID: ${runId}`);

    for (const dec of decisions) {
      this.db.saveGenerationDecision({
        runId,
        issueId: dec.issueId,
        expectedRevision,
        decision: dec
      });

      // Unblock matching item if decision resolves its item
      if (dec.itemId) {
        this.db.updateWeekRunItem(dec.itemId, {
          status: "resolved",
          blockedReason: null
        });
      }
    }

    // Refresh run status
    const remainingWaiting = this.db.getWeekRunItems(runId).filter(i => i.status === "waiting_for_input").length;
    if (remainingWaiting === 0 && run.status === "waiting_for_input") {
      this.db.updateWeekRun(runId, { status: "planning", stage: "planning" });
    }

    this.emitRunEvent(runId, "run:decisions_submitted", { decisionsCount: decisions.length });
    return this.db.getWeekRun(runId);
  }

  /**
   * Cancels a run in progress.
   */
  cancelRun(runId) {
    const controller = this.activeRuns.get(runId);
    if (controller) {
      controller.abort();
      this.activeRuns.delete(runId);
    }
    this.updateRunStatus(runId, "cancelled", "cancelled", { message: "Người dùng yêu cầu hủy tác vụ." });
    this.emitRunEvent(runId, "run:cancelled");
    return this.db.getWeekRun(runId);
  }

  checkAborted(controller) {
    if (controller && controller.signal.aborted) {
      const err = new Error("RUN_CANCELLED");
      err.name = "AbortError";
      throw err;
    }
  }

  updateRunStatus(runId, status, stage, error = null) {
    const now = new Date().toISOString();
    this.db.updateWeekRun(runId, {
      status,
      stage,
      heartbeatAt: now,
      error
    });
  }
}

module.exports = {
  WeekRunOrchestrator,
  runEvents
};
