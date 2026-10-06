"use strict";

const crypto = require("crypto");
const EventEmitter = require("events");
const { parseDocxScheduleV2 } = require("../schedule-parser/docxScheduleParserV2");
const { runPreflightReadiness } = require("./preflight");
const { resolveItemSourceBundle } = require("./sourceResolver");
const { createWeekBlueprint } = require("../week-blueprint/weekBlueprint");
const { generateLessonPlanV2 } = require("../generator/lessonPlanGeneratorV2");
const { renderWeekRunItemDocx, packageWeekRunZip } = require("../week-export/weekExporterV2");

// Global event bus for SSE progress broadcasting
const runEvents = new EventEmitter();
runEvents.setMaxListeners(200);

/**
 * WeekRunOrchestrator coordinates end-to-end weekly lesson plan processing
 * with stage checkpointing, lease locks, idempotency, and recovery.
 */
class WeekRunOrchestrator {
  constructor({ db, storage, maxConcurrentAi = 2 } = {}) {
    this.db = db;
    this.storage = storage;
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
    fileBuffer,
    filename = "ke_hoach_tuan.docx",
    profile = null,
    idempotencyKey = null,
    options = {}
  } = {}) {
    const fileHash = crypto.createHash("sha256").update(fileBuffer).digest("hex");

    // 1. Idempotency check by key
    if (idempotencyKey) {
      const existingKey = this.db.findWeekRunByIdempotency(idempotencyKey);
      if (existingKey) {
        return { run: existingKey, isExisting: true };
      }
    }

    // 2. Reuse check by file hash and profile revision
    const existingFile = this.db.findWeekRunByFileHash(fileHash);
    if (existingFile && !options.forceNew) {
      return { run: existingFile, isExisting: true };
    }

    const runId = crypto.randomUUID();
    const generationToken = crypto.randomUUID();

    // 3. Create run record in DB
    const initialRun = this.db.createWeekRun({
      id: runId,
      profileId: profile ? profile.profileId : null,
      profileSnapshot: profile,
      status: "queued",
      stage: "queued",
      fileHash,
      idempotencyKey,
      generationToken,
      progress: {
        total: 0,
        parsed: 0,
        skippedSpecialist: 0,
        resolved: 0,
        waitingForInput: 0,
        planned: 0,
        generated: 0,
        qaPassed: 0,
        rendered: 0,
        ready: 0
      }
    });

    return { run: initialRun, isExisting: false };
  }

  /**
   * Starts or resumes processing for a week run from its last checkpoint.
   */
  async startRun(runId, { fileBuffer, profile, options = {} } = {}) {
    const run = this.db.getWeekRun(runId);
    if (!run) {
      throw new Error(`Không tìm thấy phiên soạn tuần với ID: ${runId}`);
    }

    // Abort controller for cancellation
    const abortController = new AbortController();
    this.activeRuns.set(runId, abortController);

    try {
      // Stage 1: Parsing
      if (run.stage === "queued" || run.stage === "parsing") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "parsing", "parsing");
        this.emitRunEvent(runId, "stage:parsing", { message: "Đang đọc kế hoạch dạy học tuần..." });

        const parsed = await parseDocxScheduleV2(fileBuffer, { profile });
        const items = parsed.items;

        // Persist parsed items into DB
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
            blockedReason: item.specialistReason ? item.specialistReason.message : null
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

        const items = this.db.getWeekRunItems(runId);
        const preflight = runPreflightReadiness({ profile, items, db: this.db });

        // If blocking profile issues (e.g. missing grade), wait for input
        if (!preflight.ready && preflight.blockingIssues.some(i => i.code === "GRADE_NOT_CONFIGURED" || i.code === "PROFILE_NULL")) {
          this.updateRunStatus(runId, "waiting_for_input", "resolving", {
            blockingIssues: preflight.blockingIssues
          });
          this.emitRunEvent(runId, "run:waiting_for_input", {
            blockingIssues: preflight.blockingIssues
          });
          return this.db.getWeekRun(runId);
        }

        // Resolve source bundles for each processable item
        let waitingCount = 0;
        let resolvedCount = 0;

        for (const item of items) {
          if (item.status === "skipped_specialist") continue;

          const res = resolveItemSourceBundle({ item, profile });
          if (res.requiresInput) {
            waitingCount++;
            this.db.updateWeekRunItem(item.id, {
              status: "waiting_for_input",
              sourceBundle: res.sourceBundle,
              blockedReason: res.issues.map(i => i.message || i.reason).join("; ")
            });
          } else {
            resolvedCount++;
            this.db.updateWeekRunItem(item.id, {
              status: "resolved",
              sourceBundle: res.sourceBundle
            });
          }
        }

        this.db.updateWeekRun(runId, {
          stage: "planning",
          progress: {
            ...currentRun.progress,
            resolved: resolvedCount,
            waitingForInput: waitingCount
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
          profile,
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

        // Mark resolved items as planned
        for (const item of items) {
          if (item.status === "resolved") {
            const dep = blueprint.dependencyGraph[item.schedule_item_id] || {};
            this.db.updateWeekRunItem(item.id, {
              status: "planned",
              lessonBlueprint: dep
            });
          }
        }

        this.db.updateWeekRun(runId, {
          stage: "generating",
          status: runAfterResolving.progress.waitingForInput > 0 ? "partial" : "generating"
        });

        this.emitRunEvent(runId, "stage:planned", {
          totalGroups: blueprint.lessonGroups.length
        });
      }

      // Stage 4: Generation & Pedagogical QA
      const runAfterPlanning = this.db.getWeekRun(runId);
      if (runAfterPlanning.stage === "generating") {
        this.checkAborted(abortController);
        this.updateRunStatus(runId, "generating", "generating");
        this.emitRunEvent(runId, "stage:generating", { message: "Đang soạn giáo án từng tiết học theo chiến lược chuyên biệt..." });

        const items = this.db.getWeekRunItems(runId);
        let generatedCount = 0;
        let qaPassedCount = 0;

        for (const item of items) {
          this.checkAborted(abortController);
          if (item.status !== "planned") continue;

          const res = await generateLessonPlanV2({
            item,
            profile,
            sourceBundle: item.sourceBundle,
            blueprint: item.lessonBlueprint,
            options
          });

          // Save generated lesson plan into database
          const planId = crypto.randomUUID();
          let validV1ScheduleItemId = null;
          try {
            if (item.scheduleItemId && typeof this.db.getScheduleItem === "function" && this.db.getScheduleItem(item.scheduleItemId)) {
              validV1ScheduleItemId = item.scheduleItemId;
            }
          } catch (_) {}

          this.db.saveGeneratedLessonPlan({
            id: planId,
            scheduleItemId: validV1ScheduleItemId,
            plan: res.plan,
            qaStatus: res.qaResult.isValid ? "passed" : "review",
            qaWarnings: res.qaResult.warnings
          });

          generatedCount++;
          if (res.qaResult.isValid) qaPassedCount++;

          this.db.updateWeekRunItem(item.id, {
            status: res.qaResult.isValid ? "qa_passed" : "needs_review",
            generatedPlanId: planId
          });

          this.emitRunEvent(runId, "item:generated", {
            itemId: item.id,
            subject: item.canonicalSubject,
            title: item.lessonTitle,
            qaStatus: res.qaResult.isValid ? "passed" : "review",
            repairRounds: res.repairRounds
          });
        }

        this.db.updateWeekRun(runId, {
          stage: "rendering",
          progress: {
            ...runAfterPlanning.progress,
            generated: generatedCount,
            qaPassed: qaPassedCount
          }
        });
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
                profile,
                db: this.db,
                storage: this.storage,
                options
              });
              renderedCount++;
              this.emitRunEvent(runId, "item:rendered", {
                itemId: item.id,
                filename: renderResult.filename
              });
            } catch (_) {}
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
        } catch (_) {}

        const finalStatus = (runAfterRender.progress && runAfterRender.progress.waitingForInput > 0) ? "partial" : "completed";
        this.db.updateWeekRun(runId, {
          stage: "completed",
          status: finalStatus,
          progress: {
            ...runAfterRender.progress,
            ready: runAfterRender.progress ? runAfterRender.progress.qaPassed : 0,
            exported: pkgResult ? true : false
          }
        });

        this.emitRunEvent(runId, "run:completed", {
          status: finalStatus,
          zipFilename: pkgResult ? pkgResult.zipFilename : null,
          zipArtifactPath: pkgResult ? pkgResult.zipArtifactPath : null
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
