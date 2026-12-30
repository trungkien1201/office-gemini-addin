"use strict";

const fs = require("fs");
const path = require("path");
const crypto = require("crypto");
const JSZip = require("jszip");
const { getTeacherDatabase } = require("./db");
const { getTeacherStorage } = require("./storage");
const { getJobQueue } = require("./jobQueue");
const { processSourceFile } = require("./pdfProcessor");
const { getTeacherAiService, resolveAiRuntime, setSessionKeys, getSessionKeys } = require("./aiService");
const { exportLessonPlanDocx } = require("./docxExporter");
const { exportSlideDeckPptx } = require("./pptxExporter");
const { TextbookIndexer, activeIndexingLocks, getProductionTextbookOcrProvider } = require("./textbooks");
const reservedIndexJobs = new Set();
const activeCatalogBuildLocks = new Set();
const reservedBatchScheduleJobs = new Set();
const reservedWeekExportJobs = new Set();
const activePlanItemLocks = new Set();
const activeUnderstandingLocks = new Set();
const {
  buildWeekExportReadiness,
  checkWeekExportFreshness,
  renderMissingScheduleDocx,
  exportWeekWordZip
} = require("./week-export");
const {
  sanitizeUploadFilename,
  validateFileSignature,
  slugifyVietnamese,
  isValidSlug,
  normalizeSubjectName,
  getTemplateGradeSpecificity,
  getTemplateResolutionType,
  isPathInside
} = require("./utils");
const {
  buildLessonCatalog,
  resolveLesson,
  resolveScheduleLessons,
  resolveBookSeriesForSubject,
  validateLessonGrounding
} = require("./lesson-catalog");
const { parseTeachingSchedule } = require("./schedule-parser");
const {
  generateGroundedLessonPlan,
  generateLessonPlansForSchedule,
  checkGeneratedPlanFreshness,
  checkLessonPlanFreshness
} = require("./lesson-plan");
const {
  analyzeWordTemplate,
  isTemplateAnalysisStale,
  inventoryDocxPackage,
  WORD_TEMPLATE_ANALYZER_VERSION,
  MAX_DOCX_BUFFER_SIZE,
  validateZipMagic
} = require("./word-template");
const {
  renderGeneratedLessonPlanDocx,
  checkRenderedDocxFreshness,
  editDocumentXml,
  WORD_RENDERER_VERSION
} = require("./word-renderer");
const { generatePageUnderstanding } = require("./understanding/pageUnderstandingService");
const { evaluateVisualRouting } = require("./understanding/visualRouter");
const { buildLessonEvidencePack } = require("./evidence/lessonEvidencePackBuilder");
const { WeekRunOrchestrator, runEvents } = require("./week-orchestrator/weekRunOrchestrator");
const { runPreflightReadiness } = require("./week-orchestrator/preflight");
const { validateTeachingProfileV2 } = require("./profile/teachingProfileV2");
const { packageWeekRunZip, createBuiltinLessonPlanDocxV2 } = require("./week-export/weekExporterV2");

let defaultWeekRunOrchestrator = null;
function getWeekRunOrchestrator(db, storage, aiService) {
  if (!defaultWeekRunOrchestrator || defaultWeekRunOrchestrator.db !== db) {
    defaultWeekRunOrchestrator = new WeekRunOrchestrator({ db, storage, aiService });
  }
  if (defaultWeekRunOrchestrator.aiService !== aiService) {
    defaultWeekRunOrchestrator.aiService = aiService;
  }
  return defaultWeekRunOrchestrator;
}

function sendJson(res, status, data) {
  res.writeHead(status, {
    "Content-Type": "application/json; charset=utf-8",
    "Cache-Control": "no-store"
  });
  res.end(JSON.stringify(data));
}

function sendText(res, status, text) {
  res.writeHead(status, {
    "Content-Type": "text/plain; charset=utf-8",
    "Cache-Control": "no-store"
  });
  res.end(text);
}

async function handleTeacherApi(req, res, pathname, serverConfig, dependencies = {}) {
  const db = dependencies.db || getTeacherDatabase();
  const queue = dependencies.queue || getJobQueue();
  const storage = dependencies.storage || (dependencies.db && dependencies.db.storage) || getTeacherStorage();
  const aiService = dependencies.aiService || getTeacherAiService(serverConfig);

  if (queue && typeof queue.on === "function" && !queue._reservedBatchCancelHooked) {
    queue._reservedBatchCancelHooked = true;
    queue.on("job:cancel", (jobId) => {
      try {
        const j = db.getJob(jobId);
        const tid = j && (j.project_id || j.target_id);
        if (tid) {
          reservedIndexJobs.delete(tid);
          reservedBatchScheduleJobs.delete(tid);
        }
      } catch (_) {}
    });
  }

  const parts = pathname.replace(/^\/api\/teacher\/?/, "").split("/");
  const [resource, id, subResource, subId, subSubId, subSubSubId] = parts;


  const orchestrator = dependencies.orchestrator || getWeekRunOrchestrator(db, storage, aiService);

  // --- V2 Lesson Plan Architecture ---
  if (resource === "v2") {
    // 1. Week Runs
    if (id === "week-runs") {
      // POST or GET /api/teacher/v2/week-runs
      if (!subResource) {
        if (req.method === "GET") {
          const runs = db.listWeekRuns({ limit: 50 });
          return sendJson(res, 200, { success: true, runs });
        }
        if (req.method === "POST") {
          const body = req.body || {};
          let fileBuffer = null;
          if (body.base64) {
            fileBuffer = Buffer.from(String(body.base64).replace(/^data:[^;]+;base64,/, ""), "base64");
            const isValidDocx = validateFileSignature(fileBuffer, "docx");
            const isValidPdf = validateFileSignature(fileBuffer, "pdf");
            if (!isValidDocx && !isValidPdf) {
              return sendJson(res, 400, {
                error: "Tệp tải lên không phải là định dạng Word (.docx) hoặc PDF (.pdf) hợp lệ.",
                code: "INVALID_FILE_SIGNATURE"
              });
            }
          } else if (body.fileBuffer) {
            fileBuffer = Buffer.isBuffer(body.fileBuffer) ? body.fileBuffer : Buffer.from(body.fileBuffer);
          } else if (body.filePath && fs.existsSync(body.filePath)) {
            fileBuffer = fs.readFileSync(body.filePath);
          }

          const scheduleId = body.scheduleId ? String(body.scheduleId).trim() : null;
          const hasFile = Boolean(fileBuffer && fileBuffer.length > 0);
          if (!hasFile && !scheduleId) {
            return sendJson(res, 400, { error: "Cần cung cấp tệp kế hoạch dạy học tuần (.docx/.pdf) hoặc mã lịch tuần (scheduleId).", code: "FILE_REQUIRED" });
          }

          const profile = body.profile || db.getTeachingProfileV2();
          const idempotencyKey = (req.headers && req.headers["idempotency-key"]) || body.idempotencyKey || null;
          const options = body.options || {};
          const filename = body.filename || (hasFile && validateFileSignature(fileBuffer, "pdf") ? "ke_hoach_tuan.pdf" : "ke_hoach_tuan.docx");

          try {
            const { run, isExisting } = await orchestrator.createRun({
              fileBuffer,
              filename,
              scheduleId: scheduleId || null,
              profile,
              idempotencyKey,
              options
            });

            if (!isExisting && options.autoStart !== false) {
              orchestrator.startRun(run.id, {
                fileBuffer,
                filename,
                scheduleId: scheduleId || null,
                profile,
                aiClient: aiService,
                options
              }).catch(err => {
                console.error(`[WeekRunOrchestrator] Run ${run.id} error:`, err);
              });
            }

            return sendJson(res, isExisting ? 200 : 201, {
              success: true,
              run,
              isExisting
            });
          } catch (err) {
            return sendJson(res, 400, { error: err.message, code: err.code || "CREATE_RUN_FAILED" });
          }
        }
      }

      // /api/teacher/v2/week-runs/:runId
      if (subResource) {
        const runId = subResource;

        // GET /api/teacher/v2/week-runs/:runId
        if (!subId) {
          if (req.method === "GET") {
            const run = db.getWeekRun(runId);
            if (!run) return sendJson(res, 404, { error: "Không tìm thấy phiên soạn tuần.", code: "WEEK_RUN_NOT_FOUND" });
            const items = db.getWeekRunItems(runId);
            const decisions = db.getGenerationDecisions(runId);
            const blueprints = db.getLessonGroupBlueprints(runId);
            return sendJson(res, 200, { success: true, run, items, decisions, blueprints });
          }
        }

        // GET /api/teacher/v2/week-runs/:runId/events (SSE)
        if (subId === "events") {
          if (req.method === "GET") {
            const run = db.getWeekRun(runId);
            if (!run) return sendJson(res, 404, { error: "Không tìm thấy phiên soạn tuần.", code: "WEEK_RUN_NOT_FOUND" });

            res.writeHead(200, {
              "Content-Type": "text/event-stream",
              "Cache-Control": "no-cache",
              "Connection": "keep-alive"
            });
            res.write(`data: ${JSON.stringify({ type: "init", run })}\n\n`);

            const onEvent = (evt) => {
              try {
                res.write(`data: ${JSON.stringify(evt)}\n\n`);
              } catch (_) {}
            };

            const eventName = `run:${runId}`;
            runEvents.on(eventName, onEvent);

            req.on("close", () => {
              runEvents.off(eventName, onEvent);
            });
            return;
          }
        }

        // POST /api/teacher/v2/week-runs/:runId/decisions
        if (subId === "decisions") {
          if (req.method === "POST") {
            const body = req.body || {};
            try {
              const updatedRun = await orchestrator.submitDecisions(runId, {
                decisions: body.decisions || [],
                expectedRevision: body.expectedRevision || 1
              });
              return sendJson(res, 200, { success: true, run: updatedRun });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "DECISION_SUBMISSION_FAILED" });
            }
          }
        }

        // POST /api/teacher/v2/week-runs/:runId/resume
        if (subId === "resume") {
          if (req.method === "POST") {
            try {
              const body = req.body || {};
              const profile = body.profile || db.getTeachingProfileV2();
              orchestrator.startRun(runId, { profile, aiClient: aiService, options: body.options || {} }).catch(err => {
                console.error(`[WeekRunOrchestrator] Resume ${runId} error:`, err);
              });
              return sendJson(res, 200, { success: true, message: "Đã tiếp tục tiến trình soạn tuần." });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "RESUME_FAILED" });
            }
          }
        }

        // GET /api/teacher/v2/week-runs/:runId/items/:itemId/docx-base64
        // GET /api/teacher/v2/week-runs/:runId/items/:itemId/plan
        if (subId === "items" && subSubId) {
          const itemId = subSubId;

          if (subSubSubId === "docx-base64" && req.method === "GET") {
            const run = db.getWeekRun(runId);
            if (!run) {
              return sendJson(res, 404, { error: "Không tìm thấy phiên soạn tuần.", code: "WEEK_RUN_NOT_FOUND" });
            }
            const item = db.getWeekRunItem(itemId);
            if (!item || item.run_id !== runId) {
              return sendJson(res, 404, { error: "Không tìm thấy tiết học trong phiên soạn tuần.", code: "WEEK_RUN_ITEM_NOT_FOUND" });
            }
            const profile = (run.profileSnapshot) || db.getTeachingProfileV2();
            try {
              const { renderWeekRunItemDocxBuffer } = require("./week-export/weekExporterV2");
              const result = await renderWeekRunItemDocxBuffer({ item, run, profile, db, storage });
              return sendJson(res, 200, {
                success: true,
                itemId: item.id,
                filename: result.filename,
                usedTemplate: result.usedTemplate,
                base64: result.buffer.toString("base64")
              });
            } catch (err) {
              const status = err.code === "LESSON_PLAN_NOT_FOUND" ? 404 : 400;
              return sendJson(res, status, { error: err.message, code: err.code || "RENDER_DOCX_BASE64_FAILED" });
            }
          }

          if (subSubSubId === "plan" && req.method === "GET") {
            const run = db.getWeekRun(runId);
            if (!run) {
              return sendJson(res, 404, { error: "Không tìm thấy phiên soạn tuần.", code: "WEEK_RUN_NOT_FOUND" });
            }
            const item = db.getWeekRunItem(itemId);
            if (!item || item.run_id !== runId) {
              return sendJson(res, 404, { error: "Không tìm thấy tiết học trong phiên soạn tuần.", code: "WEEK_RUN_ITEM_NOT_FOUND" });
            }
            const glp = item.generated_plan_id ? db.getGeneratedLessonPlan(item.generated_plan_id) : null;
            if (!glp || !glp.plan) {
              return sendJson(res, 404, { error: "Tiết học này chưa có giáo án được soạn.", code: "LESSON_PLAN_NOT_FOUND" });
            }
            return sendJson(res, 200, {
              success: true,
              item,
              plan: glp.plan,
              qaStatus: glp.qa_status,
              qaWarnings: glp.qaWarnings
            });
          }
        }

        // POST /api/teacher/v2/week-runs/:runId/cancel
        if (subId === "cancel") {
          if (req.method === "POST") {
            try {
              const cancelledRun = orchestrator.cancelRun(runId);
              return sendJson(res, 200, { success: true, run: cancelledRun });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "CANCEL_FAILED" });
            }
          }
        }

        // POST/GET /api/teacher/v2/week-runs/:runId/export
        // GET /api/teacher/v2/week-runs/:runId/export/download
        if (subId === "export") {
          const run = db.getWeekRun(runId);
          if (!run) return sendJson(res, 404, { error: "Không tìm thấy phiên soạn tuần.", code: "WEEK_RUN_NOT_FOUND" });

          if (subSubId === "download") {
            let zipPath = run.diagnostics && run.diagnostics.export && run.diagnostics.export.zipArtifactPath;
            let zipFilename = run.diagnostics && run.diagnostics.export && run.diagnostics.export.zipFilename;

            if (!zipPath || !fs.existsSync(zipPath)) {
              try {
                const pkg = await packageWeekRunZip({ runId, db, storage, options: { allowPartial: true } });
                zipPath = pkg.zipArtifactPath;
                zipFilename = pkg.zipFilename;
              } catch (pkgErr) {
                return sendJson(res, 400, { error: pkgErr.message, code: pkgErr.code || "PACKAGE_FAILED" });
              }
            }

            if (!zipPath || !fs.existsSync(zipPath)) {
              return sendJson(res, 404, { error: "Không tìm thấy tệp ZIP xuất tuần.", code: "ZIP_NOT_FOUND" });
            }

            const filename = zipFilename || path.basename(zipPath);
            res.writeHead(200, {
              "Content-Type": "application/zip",
              "Content-Disposition": `attachment; filename="${encodeURIComponent(filename)}"`,
              "Cache-Control": "no-store"
            });
            const stream = fs.createReadStream(zipPath);
            return stream.pipe(res);
          }

          if (req.method === "GET") {
            const exp = run.diagnostics && run.diagnostics.export;
            return sendJson(res, 200, { success: true, export: exp || null });
          }

          if (req.method === "POST") {
            const body = req.body || {};
            try {
              const pkg = await packageWeekRunZip({
                runId,
                db,
                storage,
                options: {
                  allowPartial: body.allowPartial !== false
                }
              });
              return sendJson(res, 200, { success: true, export: pkg });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: err.code || "EXPORT_FAILED" });
            }
          }
        }
      }
    }


    // 2. Teaching Profile V2
    if (id === "teaching-profile") {
      if (req.method === "GET") {
        const profile = db.getTeachingProfileV2();
        const validation = validateTeachingProfileV2(profile);
        return sendJson(res, 200, { profile, validation });
      }
      if (req.method === "PUT") {
        const body = req.body || {};
        const saved = db.saveTeachingProfileV2(body);
        const validation = validateTeachingProfileV2(saved);
        return sendJson(res, 200, { success: true, profile: saved, validation });
      }
    }

    // 3. Preflight Readiness
    if (id === "preflight") {
      if (req.method === "POST") {
        const body = req.body || {};
        const profile = body.profile || db.getTeachingProfileV2();
        const items = body.items || [];
        const readiness = runPreflightReadiness({ profile, items, db });
        return sendJson(res, 200, { readiness });
      }
    }
  }

  // 1. Projects
  if (resource === "projects") {
    if (!id) {
      if (req.method === "GET") {
        return sendJson(res, 200, { projects: db.listProjects() });
      }
      if (req.method === "POST") {
        const body = req.body || {};
        const project = db.createProject(body);
        return sendJson(res, 201, { project });
      }
    } else {
      if (!subResource) {
        if (req.method === "GET") {
          const project = db.getProject(id);
          if (!project) return sendJson(res, 404, { error: "Không tìm thấy bài giảng.", code: "NOT_FOUND" });
          const plan = db.getLessonPlan(id);
          const slides = db.getSlideDeck(id);
          const sources = db.getSources(id);
          const artifacts = db.getArtifacts(id);
          return sendJson(res, 200, { project, plan, slides, sources, artifacts });
        }
        if (req.method === "PUT") {
          const body = req.body || {};
          const expectedRev = body.revision !== undefined ? Number(body.revision) : null;
          const updated = db.updateProject(id, expectedRev, body);
          return sendJson(res, 200, { project: updated });
        }
        if (req.method === "DELETE") {
          db.deleteProject(id);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "sources") {
        if (req.method === "GET") {
          return sendJson(res, 200, { sources: db.getSources(id) });
        }
        if (req.method === "POST") {
          const body = req.body || {};
          if (!body.filename || !body.base64) {
            return sendJson(res, 400, { error: "Cần cung cấp filename và base64.", code: "INVALID_FILE_TYPE" });
          }
          const buffer = Buffer.from(body.base64.replace(/^data:[^;]+;base64,/, ""), "base64");
          const result = await processSourceFile(id, body.filename, buffer, body.fileType);
          return sendJson(res, 201, result);
        }
      } else if (subResource === "pages") {
        if (!subId) {
          if (req.method === "GET") {
            const query = new URL(req.url, "http://localhost").searchParams;
            const selectedOnly = query.get("selected") === "1";
            return sendJson(res, 200, { pages: db.getSourcePages(id, selectedOnly) });
          }
        } else {
          if (req.method === "PATCH") {
            const body = req.body || {};
            if (body.selected !== undefined) {
              db.setPageSelection(subId, Boolean(body.selected));
            }
            return sendJson(res, 200, { success: true });
          }
        }
      } else if (subResource === "plan") {
        if (req.method === "GET") {
          return sendJson(res, 200, { plan: db.getLessonPlan(id) });
        }
        if (req.method === "PUT") {
          const body = req.body || {};
          db.saveLessonPlan(id, body.revision || 1, body.content || body);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "slides") {
        if (req.method === "GET") {
          return sendJson(res, 200, { slides: db.getSlideDeck(id) });
        }
        if (req.method === "PUT") {
          const body = req.body || {};
          db.saveSlideDeck(id, body.revision || 1, body.content || body);
          return sendJson(res, 200, { success: true });
        }
      }
    }
  }

  // 2. Jobs
  if (resource === "jobs") {
    if (!id) {
      if (req.method === "POST") {
        const body = req.body || {};
        const projectId = body.projectId;
        const jobType = body.type;
        if (!projectId || !jobType) {
          return sendJson(res, 400, { error: "Thiếu projectId hoặc type của tác vụ.", code: "INVALID_SCHEDULE_ITEM" });
        }

        const job = db.createJob(projectId, jobType);

        queue.runJob(job.id, jobType, async (progress) => {
          if (jobType === "plan_generate") {
            progress(15, "Đang phân tích SGK và trích xuất nội dung...");
            const plan = await aiService.generateLessonPlan(projectId, body.options);
            progress(90, "Đang lưu cấu trúc giáo án...");
            return { plan };
          }
          if (jobType === "slide_generate") {
            progress(20, "Đang chuyển giao giáo án sang dàn ý slide...");
            const slides = await aiService.generateSlideDeck(projectId, body.options);
            progress(90, "Đang căn chỉnh bố cục và hiệu ứng...");
            return { slides };
          }
          if (jobType === "export_docx") {
            progress(30, "Đang sinh bảng hoạt động và định dạng Word...");
            const artifact = await exportLessonPlanDocx(projectId, { ...body.options, jobId: job.id });
            return { artifact };
          }
          if (jobType === "export_pptx") {
            progress(30, "Đang tạo đối tượng PowerPoint và nhúng hiệu ứng OOXML...");
            const artifact = await exportSlideDeckPptx(projectId, { ...body.options, jobId: job.id });
            return { artifact };
          }
          if (jobType === "image_generate") {
            progress(30, "Đang tạo hình minh họa AI...");
            const img = await aiService.generateIllustrationImage(projectId, body.prompt || "Minh họa bài học", body.options);
            return { image: img };
          }
          throw new Error("Loại tác vụ không hợp lệ.");
        });

        return sendJson(res, 202, { job });
      }
    } else {
      if (!subResource) {
        if (req.method === "GET") {
          const job = db.getJob(id);
          if (!job) return sendJson(res, 404, { error: "Không tìm thấy tác vụ.", code: "NOT_FOUND" });
          return sendJson(res, 200, { job });
        }
      } else if (subResource === "cancel") {
        if (req.method === "POST") {
          const job = db.getJob(id);
          queue.cancelJob(id);
          const targetId = job && (job.project_id || job.target_id);
          if (targetId) {
            reservedIndexJobs.delete(targetId);
            reservedBatchScheduleJobs.delete(targetId);
          }
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "events") {
        res.writeHead(200, {
          "Content-Type": "text/event-stream",
          "Cache-Control": "no-cache",
          "Connection": "keep-alive"
        });
        res.write(": keep-alive\n\n");
        queue.registerSseClient(id, res);
        return;
      }
    }
  }

  // 3. Artifacts
  if (resource === "artifacts" && id) {
    const artifact = db.getArtifact(id);
    if (!artifact || !fs.existsSync(artifact.local_path)) {
      return sendJson(res, 404, { error: "Không tìm thấy tệp xuất.", code: "NOT_FOUND" });
    }

    if (subResource === "base64") {
      const buffer = fs.readFileSync(artifact.local_path);
      return sendJson(res, 200, {
        filename: artifact.filename,
        type: artifact.type,
        base64: buffer.toString("base64")
      });
    }

    const mime = artifact.type === "pptx"
      ? "application/vnd.openxmlformats-officedocument.presentationml.presentation"
      : "application/vnd.openxmlformats-officedocument.wordprocessingml.document";

    const stat = fs.statSync(artifact.local_path);
    res.writeHead(200, {
      "Content-Type": mime,
      "Content-Length": stat.size,
      "Content-Disposition": `attachment; filename="${encodeURIComponent(artifact.filename)}"`
    });
    fs.createReadStream(artifact.local_path).pipe(res);
    return;
  }

  // 4. Generated Images
  if (resource === "images" && id && subResource) {
    const imgPath = storage.getImagePath(id, subResource);
    if (!fs.existsSync(imgPath)) {
      return sendJson(res, 404, { error: "Không tìm thấy ảnh.", code: "NOT_FOUND" });
    }
    res.writeHead(200, { "Content-Type": "image/svg+xml" });
    fs.createReadStream(imgPath).pipe(res);
    return;
  }

  // 5. Capabilities & Session Keys
  if (resource === "capabilities") {
    return sendJson(res, 200, {
      googleModels: ["gemini-3.8-flash", "gemini-2.5-flash"],
      defaultTextModel: "gemini-3.8-flash",
      defaultImageModel: "gemini-3.1-flash-image",
      supportsVision: true,
      supportsMorph: true,
      maxPdfBytes: 200 * 1024 * 1024,
      maxSelectedPages: 50,
      officeHost: "PowerPoint 2019 / Word 2019"
    });
  }

  if (resource === "provider-session") {
    if (req.method === "GET") {
      return sendJson(res, 200, getSessionKeys());
    }
    if (req.method === "POST") {
      setSessionKeys(req.body || {});
      return sendJson(res, 200, { success: true, ...getSessionKeys() });
    }
  }

  // 6. Templates
  if (resource === "templates") {
    if (!id && req.method === "GET") {
      const customTemplates = db.listTemplates("docx");
      const allTemplates = [
        { id: "builtin-primary", name: "Mẫu chuẩn Tiểu học (Bảng 3 cột)", type: "docx", isBuiltin: true },
        { id: "builtin-5512", name: "Mẫu chuẩn Công văn 5512 (Bảng 4 hoạt động)", type: "docx", isBuiltin: true },
        ...customTemplates.map(t => ({ ...t, isBuiltin: false }))
      ];
      return sendJson(res, 200, { templates: allTemplates });
    }

    if (id === "sample" && req.method === "GET") {
      const { createSampleTemplateDocx } = require("./docxExporter");
      const sampleBuf = await createSampleTemplateDocx();
      res.writeHead(200, {
        "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        "Content-Length": sampleBuf.length,
        "Content-Disposition": `attachment; filename="Mau_Giao_An_Tham_Khao.docx"`
      });
      return res.end(sampleBuf);
    }

    if (id === "upload" && req.method === "POST") {
      const body = req.body || {};
      const filename = body.filename || `template_${Date.now()}.docx`;
      const base64Data = body.base64 || "";
      if (!base64Data) {
        return sendJson(res, 400, { error: "Thiếu dữ liệu tệp Word.", code: "INVALID_FILE_TYPE" });
      }

      const cleanBase64 = base64Data.replace(/^data:.*?;base64,/, "");
      const buffer = Buffer.from(cleanBase64, "base64");

      if (!validateFileSignature(buffer, "docx")) {
        return sendJson(res, 400, { error: "Tệp tải lên không phải là tệp Word .docx hợp lệ.", code: "INVALID_FILE_SIGNATURE" });
      }

      const { parseDocxTemplate } = require("./docxExporter");
      let parsed;
      try {
        parsed = parseDocxTemplate(buffer);
      } catch (err) {
        return sendJson(res, 400, { error: "Lỗi phân tích tệp Word: " + err.message, code: "INVALID_FILE_TYPE" });
      }

      const safeFilename = `${Date.now()}_${path.basename(filename).replace(/[^a-zA-Z0-9._-]/g, "_")}`;
      const targetPath = storage.getTemplatePath(safeFilename);
      fs.writeFileSync(targetPath, buffer);

      const template = db.saveTemplate({
        name: body.name || filename.replace(/\.docx$/i, ""),
        type: "docx",
        grade_level: body.grade_level || "",
        file_path: targetPath,
        mappings: parsed
      });

      if (body.projectId) {
        const p = db.getProject(body.projectId);
        if (p) {
          db.updateProject(p.id, p.revision, { template_id: template.id });
        }
      }

      return sendJson(res, 200, {
        template,
        message: "Tải lên và phân tích mẫu giáo án Word thành công."
      });
    }

    if (id && req.method === "GET") {
      const template = db.getTemplate(id);
      if (!template) return sendJson(res, 404, { error: "Không tìm thấy mẫu.", code: "NOT_FOUND" });
      return sendJson(res, 200, { template });
    }

    if (id && req.method === "DELETE") {
      db.deleteTemplate(id);
      return sendJson(res, 200, { success: true });
    }
  }

  // 7. Book Series
  if (resource === "book-series") {
    if (req.method === "GET") {
      return sendJson(res, 200, { series: db.listBookSeries() });
    }
    if (req.method === "POST") {
      try {
        const body = req.body || {};
        if (!body.name || !body.name.trim()) {
          return sendJson(res, 400, { error: "Tên bộ sách không được để trống.", code: "INVALID_BOOK_SERIES" });
        }
        let slug = "";
        if (body.slug !== undefined && body.slug !== null && String(body.slug).trim() !== "") {
          slug = String(body.slug).trim();
          if (!isValidSlug(slug)) {
            return sendJson(res, 400, { error: "Mã định danh bộ sách (slug) không hợp lệ.", code: "INVALID_SLUG" });
          }
        } else {
          slug = slugifyVietnamese(body.name);
        }
        const created = db.createBookSeries({ ...body, slug });
        return sendJson(res, 201, { series: created });
      } catch (err) {
        const errCode = err.message && err.message.includes("slug") ? "INVALID_SLUG" : "INVALID_BOOK_SERIES";
        return sendJson(res, 400, { error: err.message, code: errCode });
      }
    }
  }

  // 8. Teaching Profile
  if (resource === "profile") {
    if (req.method === "GET") {
      return sendJson(res, 200, { profile: db.getTeachingProfile() });
    }
    if (req.method === "POST") {
      try {
        const body = req.body || {};
        if (body.defaultGrade !== undefined || body.default_grade !== undefined) {
          const rawG = body.defaultGrade !== undefined ? body.defaultGrade : body.default_grade;
          const g = Number(rawG);
          if (!Number.isInteger(g) || g < 1 || g > 12) {
            return sendJson(res, 400, { error: "Khối lớp mặc định phải là số nguyên từ 1 đến 12.", code: "INVALID_GRADE" });
          }
        }
        const seriesId = body.defaultBookSeriesId || body.default_book_series_id;
        if (seriesId) {
          const s = db.getBookSeries(seriesId);
          if (!s) {
            return sendJson(res, 400, { error: `Bộ sách mặc định '${seriesId}' không tồn tại trong hệ thống.`, code: "INVALID_BOOK_SERIES" });
          }
        }
        const overrides = body.subjectOverrides || body.subject_overrides;
        const canonicalOverrides = {};
        if (overrides && typeof overrides === "object") {
          for (const [subj, sid] of Object.entries(overrides)) {
            if (sid && !db.getBookSeries(sid)) {
              return sendJson(res, 400, {
                error: `Bộ sách '${sid}' cho môn '${subj}' không tồn tại trong hệ thống.`,
                code: "INVALID_BOOK_SERIES"
              });
            }
            const canonicalSubj = normalizeSubjectName(subj) || String(subj).trim();
            canonicalOverrides[canonicalSubj] = sid;
            if (canonicalSubj !== subj) {
              canonicalOverrides[subj] = sid;
            }
          }
          body.subjectOverrides = canonicalOverrides;
        }
        const updated = db.updateTeachingProfile(body);
        return sendJson(res, 200, { profile: updated });
      } catch (err) {
        return sendJson(res, 400, { error: err.message, code: "INVALID_BOOK_SERIES" });
      }
    }
  }

  // 9. Textbooks Library
  if (resource === "textbooks") {
    if (!id) {
      if (req.method === "GET") {
        const query = new URL(req.url, "http://localhost").searchParams;
        const filter = {
          bookSeriesId: query.get("bookSeriesId") || query.get("series") || undefined,
          grade: query.get("grade") || undefined,
          subject: query.get("subject") || undefined,
          volume: query.get("volume") || undefined
        };
        return sendJson(res, 200, { textbooks: db.listTextbooks(filter) });
      }
      if (req.method === "POST") {
        try {
          const body = req.body || {};
          const subject = body.subject ? String(body.subject).trim() : "";
          if (!subject) {
            return sendJson(res, 400, { error: "Môn học không được để trống.", code: "INVALID_SUBJECT" });
          }
          const rawGrade = body.grade;
          const grade = Number(rawGrade);
          if (!Number.isInteger(grade) || grade < 1 || grade > 12) {
            return sendJson(res, 400, { error: "Khối lớp phải là số nguyên từ 1 đến 12.", code: "INVALID_GRADE" });
          }
          const seriesId = body.bookSeriesId || "ket-noi-tri-thuc";
          const s = db.getBookSeries(seriesId);
          if (!s) {
            return sendJson(res, 400, { error: `Bộ sách '${seriesId}' không tồn tại trong hệ thống.`, code: "INVALID_BOOK_SERIES" });
          }
          let volume = null;
          if (body.volume !== undefined && body.volume !== null && body.volume !== "") {
            const v = Number(body.volume);
            if (!Number.isInteger(v) || v <= 0) {
              return sendJson(res, 400, { error: "Tập phải là số nguyên dương (> 0).", code: "INVALID_VOLUME" });
            }
            volume = v;
          }
          const rawYear = body.editionYear !== undefined ? body.editionYear : body.edition_year;
          let editionYear = null;
          if (rawYear !== undefined && rawYear !== null && rawYear !== "") {
            const yr = Number(rawYear);
            if (!Number.isInteger(yr) || yr < 2018 || yr > 2030) {
              return sendJson(res, 400, { error: "Năm xuất bản phải là năm hợp lệ từ 2018 đến 2030.", code: "INVALID_EDITION_YEAR" });
            }
            editionYear = yr;
          }

          let pdfPath = body.pdfPath || "";
          let fileHash = "";
          if (body.filename) {
            if (!body.filename.toLowerCase().endsWith(".pdf")) {
              return sendJson(res, 400, { error: "Định dạng tệp không được hỗ trợ. Chỉ chấp nhận .pdf.", code: "INVALID_FILE_TYPE" });
            }
          }
          if (body.base64 && body.filename) {
            const safeName = sanitizeUploadFilename(body.filename, [".pdf"]);
            const cleanBase64 = body.base64.replace(/^data:.*?;base64,/, "");
            const buffer = Buffer.from(cleanBase64, "base64");
            if (!validateFileSignature(buffer, "pdf")) {
              return sendJson(res, 400, { error: "Tệp tải lên không phải là tệp PDF hợp lệ (thiếu chữ ký %PDF).", code: "INVALID_FILE_SIGNATURE" });
            }
            const safeFilename = `${Date.now()}_${safeName}`;
            pdfPath = storage.getTextbookPath(seriesId, grade, subject, safeFilename);
            fs.writeFileSync(pdfPath, buffer);
            fileHash = crypto.createHash("sha256").update(buffer).digest("hex");
          }

          const created = db.createTextbook({
            bookSeriesId: seriesId,
            grade,
            subject,
            volume,
            title: body.title || `${subject} Lớp ${grade}${volume ? ` - Tập ${volume}` : ""}`,
            editionYear,
            publisher: body.publisher || (s && s.publisher) || "",
            pdfPath: pdfPath,
            fileHash: fileHash,
            pageCount: Number(body.pageCount) || 0,
            indexStatus: body.indexStatus || (pdfPath ? "uploaded" : "pending")
          });
          return sendJson(res, 201, { textbook: created });
        } catch (err) {
          const errCode = err.message && err.message.includes("Định dạng tệp") ? "INVALID_FILE_TYPE" : "INVALID_BOOK_SERIES";
          return sendJson(res, 400, { error: err.message, code: errCode });
        }
      }
    } else {
      if (!subResource) {
        if (req.method === "GET") {
          const tb = db.getTextbook(id);
          if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "NOT_FOUND" });
          const pages = db.getTextbookPages(id);
          const lessons = db.getCatalogLessons(id);
          return sendJson(res, 200, { textbook: tb, pages, lessons });
        }
        if (req.method === "DELETE") {
          db.deleteTextbook(id);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "index") {
        if (req.method === "POST") {
          const tb = db.getTextbook(id);
          if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "TEXTBOOK_NOT_FOUND" });
          if (!tb.pdf_path || !fs.existsSync(tb.pdf_path)) {
            return sendJson(res, 400, { error: "Tệp PDF của sách giáo khoa không tồn tại trên ổ đĩa.", code: "TEXTBOOK_FILE_NOT_FOUND" });
          }
          if (reservedIndexJobs.has(id) || activeIndexingLocks.has(id)) {
            return sendJson(res, 409, { error: "Sách giáo khoa đang trong tiến trình lập chỉ mục.", code: "TEXTBOOK_ALREADY_INDEXING" });
          }
          if (tb.index_status === "indexing") {
            // Phục hồi trạng thái indexing mồ côi (sau restart hoặc crash khi không còn lock hoạt động)
            db.updateTextbookIndexStatus(id, "error", {
              error: "Tiến trình lập chỉ mục trước đó bị gián đoạn do khởi động lại hệ thống.",
              indexCompletedAt: new Date().toISOString()
            });
          }

          reservedIndexJobs.add(id);
          try {
            const job = db.createJob(id, "index_textbook");
            const indexer = dependencies.indexer || new TextbookIndexer({ db, storage });
            const resolvedOcr = dependencies.ocrProvider || getProductionTextbookOcrProvider({
              aiService: dependencies.aiService || getTeacherAiService(serverConfig),
              serverConfig
            });

            const runPromise = queue.runJob(job.id, "index_textbook", async (progress) => {
              try {
                return await indexer.indexTextbook(id, {
                  renderImages: req.body && req.body.renderImages,
                  ocrProvider: resolvedOcr,
                  progressCallback: (pct, msg) => progress(pct, msg),
                  isCancelled: () => queue.isCancelled(job.id)
                });
              } finally {
                reservedIndexJobs.delete(id);
              }
            });

            Promise.resolve(runPromise).finally(() => {
              reservedIndexJobs.delete(id);
            });

            return sendJson(res, 202, {
              ok: true,
              jobId: job.id,
              textbookId: id,
              status: "indexing",
              message: "Đã khởi chạy tiến trình lập chỉ mục SGK thành công."
            });
          } catch (err) {
            reservedIndexJobs.delete(id);
            throw err;
          }
        }
      } else if (subResource === "pages") {
        const tb = db.getTextbook(id);
        if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "NOT_FOUND" });

        if (!subId) {
          if (req.method === "GET") {
            const query = new URL(req.url, "http://localhost").searchParams;
            const q = query.get("q");
            if (q) {
              const limit = Math.min(50, Math.max(1, parseInt(query.get("limit"), 10) || 10));
              const results = db.searchTextbookPagesFts(id, q, limit);
              return sendJson(res, 200, { query: q, results });
            }
            const page = Math.max(1, parseInt(query.get("page"), 10) || 1);
            const pageSize = Math.min(100, Math.max(1, parseInt(query.get("pageSize") || query.get("limit"), 10) || 20));
            const paginated = db.getTextbookPagesPaginated(id, page, pageSize);
            return sendJson(res, 200, paginated);
          }
        } else {
          if (req.method === "GET") {
            const pageNum = parseInt(subId, 10);
            if (!Number.isInteger(pageNum) || pageNum < 1) {
              return sendJson(res, 400, { error: "Số trang phải là số nguyên dương (> 0).", code: "INVALID_PAGE_NUMBER" });
            }
            const page = db.getTextbookPageByNumber(id, pageNum);
            if (!page) {
              return sendJson(res, 404, { error: "Không tìm thấy trang sách yêu cầu.", code: "NOT_FOUND" });
            }
            return sendJson(res, 200, { page });
          }
        }
      } else if (subResource === "status") {
        if (req.method === "GET") {
          const tb = db.getTextbook(id);
          if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "NOT_FOUND" });
          return sendJson(res, 200, {
            textbookId: tb.id,
            indexStatus: tb.index_status,
            pageCount: tb.page_count,
            indexError: tb.index_error,
            indexStartedAt: tb.index_started_at,
            indexCompletedAt: tb.index_completed_at,
            indexerVersion: tb.indexer_version,
            isIndexing: activeIndexingLocks.has(id)
          });
        }
      } else if (subResource === "catalog") {
        const tb = db.getTextbook(id);
        if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "TEXTBOOK_NOT_FOUND" });

        if (subId === "build") {
          if (req.method === "POST") {
            if (activeCatalogBuildLocks.has(id)) {
              return sendJson(res, 409, { error: "Tiến trình bóc tách danh mục bài học đang chạy.", code: "CATALOG_ALREADY_BUILDING" });
            }
            activeCatalogBuildLocks.add(id);
            try {
              await new Promise(resolve => setImmediate(resolve));
              const result = buildLessonCatalog(db, id, req.body || {});
              const tbRev = result.revision || 0;
              const mappedLessons = (result.lessons || []).map(l => ({
                ...l,
                isStale: (tbRev > 0 && Number(l.textbook_index_revision || 0) !== tbRev)
              }));
              return sendJson(res, 200, {
                success: true,
                catalogUsable: Boolean(result.finalCatalogQa && result.finalCatalogQa.isValid),
                textbookId: id,
                revision: result.revision,
                totalLessons: result.totalLessons,
                qa: result.qa,
                detectionQa: result.detectionQa,
                finalCatalogQa: result.finalCatalogQa,
                lessons: mappedLessons
              });
            } catch (err) {
              const code = err.code || "CATALOG_BUILD_FAILED";
              return sendJson(res, 400, { error: err.message, code, details: err.details });
            } finally {
              activeCatalogBuildLocks.delete(id);
            }
          }
        } else if (!subId) {
          if (req.method === "GET") {
            const query = new URL(req.url, "http://localhost").searchParams;
            const status = query.get("status") || undefined;
            const lessons = db.getCatalogLessons(id, { status });
            const tbRev = tb.index_revision || 0;
            const mappedLessons = lessons.map(l => ({
              ...l,
              isStale: (tbRev > 0 && Number(l.textbook_index_revision || 0) !== tbRev)
            }));
            return sendJson(res, 200, {
              success: true,
              textbookId: id,
              revision: tbRev,
              total: lessons.length,
              lessons: mappedLessons
            });
          }
          if (req.method === "POST") {
            try {
              const body = req.body || {};
              const title = body.title ? String(body.title).trim() : "";
              if (!title) {
                return sendJson(res, 400, { error: "Tên bài học không được để trống.", code: "INVALID_LESSON_TITLE" });
              }
              const startPage = Number(body.startPage !== undefined ? body.startPage : body.start_page);
              const rawEnd = body.endPage !== undefined ? body.endPage : (body.end_page !== undefined ? body.end_page : startPage);
              const endPage = Number(rawEnd);
              if (!Number.isInteger(startPage) || startPage < 1) {
                return sendJson(res, 400, { error: "Trang bắt đầu phải là số nguyên dương (> 0).", code: "INVALID_PAGE_NUMBER" });
              }
              if (!Number.isInteger(endPage) || endPage < startPage) {
                return sendJson(res, 400, { error: "Trang kết thúc phải lớn hơn hoặc bằng trang bắt đầu.", code: "INVALID_PAGE_RANGE" });
              }
              if (tb.page_count > 0 && endPage > tb.page_count) {
                return sendJson(res, 400, { error: "Trang kết thúc vượt quá số trang của sách.", code: "PAGE_OUT_OF_BOUNDS" });
              }

              // Status validation (Requirement 22)
              const status = body.status || "confirmed";
              if (!["draft", "confirmed", "rejected"].includes(status)) {
                return sendJson(res, 400, { error: "Trạng thái không hợp lệ. Chỉ chấp nhận 'draft', 'confirmed', hoặc 'rejected'.", code: "INVALID_STATUS" });
              }

              // Detection method validation
              const detectionMethod = body.detectionMethod || body.detection_method || "manual";
              if (!["manual", "heading", "toc", "deterministic", "ai-assisted", "heading_toc"].includes(detectionMethod)) {
                return sendJson(res, 400, { error: "Phương pháp phát hiện không hợp lệ.", code: "INVALID_DETECTION_METHOD" });
              }

              // Confidence validation
              const rawConf = body.confidence !== undefined ? body.confidence : 1.0;
              const confidence = Number(rawConf);
              if (isNaN(confidence) || confidence < 0 || confidence > 1) {
                return sendJson(res, 400, { error: "Độ tin cậy phải là số từ 0 đến 1.", code: "INVALID_CONFIDENCE" });
              }

              const lessonId = db.addCatalogLesson({
                textbookId: id,
                textbookIndexRevision: tb.index_revision || 0,
                title,
                lessonNumber: body.lessonNumber !== undefined ? body.lessonNumber : (body.lesson_number !== undefined ? body.lesson_number : null),
                periodLabel: body.periodLabel || body.period_label || null,
                unitTitle: body.unitTitle || body.unit_title || null,
                startPage,
                endPage,
                status,
                detectionMethod,
                confidence,
                evidence: body.evidence,
                metadata: body.metadata
              });

              const created = db.getCatalogLesson(lessonId);
              return sendJson(res, 201, { success: true, lesson: created });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "INVALID_LESSON_DATA" });
            }
          }
        }
      } else if (subResource === "understandings") {
        const tb = db.getTextbook(id);
        if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "NOT_FOUND" });
        const query = new URL(req.url, "http://localhost").searchParams;
        const startPage = query.get("startPage") ? Number(query.get("startPage")) : undefined;
        const endPage = query.get("endPage") ? Number(query.get("endPage")) : undefined;
        const pageNumber = query.get("pageNumber") ? Number(query.get("pageNumber")) : undefined;

        if (pageNumber !== undefined) {
          const item = db.getPageUnderstanding(id, pageNumber);
          return sendJson(res, 200, { success: true, understanding: item });
        }
        const items = db.getPageUnderstandings(id, startPage, endPage);
        return sendJson(res, 200, { success: true, understandings: items });
      } else if (subResource === "understand") {
        if (req.method === "POST") {
          const tb = db.getTextbook(id);
          if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa.", code: "NOT_FOUND" });

          // Section 21: Understanding lock - prevent duplicate understand jobs for same textbook
          if (activeUnderstandingLocks.has(id)) {
            return sendJson(res, 409, {
              error: `Sách giáo khoa '${id}' đang trong tiến trình phân tích bóc tách (understanding).`,
              code: "TEXTBOOK_UNDERSTANDING_ALREADY_RUNNING"
            });
          }

          const body = req.body || {};
          const startPage = Number(body.startPage || 1);
          const endPage = Number(body.endPage || tb.page_count || startPage);
          const mode = body.mode || "fast";

          activeUnderstandingLocks.add(id);
          let job;
          try {
            job = db.createJob(id, "understand_textbook");
          } catch (jobErr) {
            activeUnderstandingLocks.delete(id);
            throw jobErr;
          }

          db.updateTextbookUnderstandingStatus(id, "understanding");

          const runPromise = queue.runJob(job.id, "understand_textbook", async (progress) => {
            try {
              const currentTb = db.getTextbook(id) || tb;
              const pages = db.getTextbookPages(id, startPage, endPage);
              const totalPagesToProcess = pages.length;
              let processedCount = 0;

              // Section 20: Bounded concurrency (1-2)
              const concurrency = Math.min(Math.max(Number(body.concurrency) || 2, 1), 3);

              for (let i = 0; i < pages.length; i += concurrency) {
                // Section 19: Support cancellation
                if (queue.isCancelled(job.id)) {
                  const cancelErr = new Error("Tác vụ hiểu SGK đã bị người dùng hủy.");
                  cancelErr.code = "UNDERSTAND_CANCELLED";
                  throw cancelErr;
                }

                const batch = pages.slice(i, i + concurrency);
                await Promise.all(batch.map(async (p) => {
                  if (queue.isCancelled(job.id)) return;

                  const pNum = Number(p.page_number);
                  const imageExists = Boolean(p.image_path && fs.existsSync(p.image_path));
                  const imageSourceAvailable = Boolean(
                    imageExists ||
                    (currentTb.pdf_path && fs.existsSync(currentTb.pdf_path)) ||
                    body.mockAiResponse
                  );
                  const hasImages = Boolean(
                    imageExists ||
                    (p.metadata && (p.metadata.hasImages || (typeof p.metadata.imageCount === "number" && p.metadata.imageCount > 0)))
                  );

                  const routing = evaluateVisualRouting(p.searchable_text || p.text_content || "", {
                    pageNumber: pNum,
                    mode,
                    hasImages,
                    imageAvailable: imageSourceAvailable,
                    imageSourceAvailable
                  });

                  if (routing.useVision) {
                    progress(
                      Math.round((processedCount / totalPagesToProcess) * 100),
                      `Trang ${pNum} cần Vision (Đang hiểu trang ${pNum}/${currentTb.page_count || endPage})`
                    );
                  } else {
                    progress(
                      Math.round((processedCount / totalPagesToProcess) * 100),
                      `Đang hiểu trang ${pNum}/${currentTb.page_count || endPage}...`
                    );
                  }

                  const understanding = await generatePageUnderstanding({
                    pageNumber: pNum,
                    printedPageNumber: p.printed_page_number,
                    rawText: p.searchable_text || p.text_content || "",
                    imagePath: p.image_path,
                    pdfPath: currentTb.pdf_path,
                    mode,
                    textbookId: id,
                    textbookIndexRevision: currentTb.index_revision,
                    ocrUsed: Boolean(p.metadata && p.metadata.ocrUsed),
                    mockAiResponse: body.mockAiResponse,
                    routing
                  });

                  db.upsertPageUnderstanding({
                    textbookId: id,
                    pageNumber: pNum,
                    textbookIndexRevision: currentTb.index_revision,
                    hasVisualElements: (understanding.visualElements || []).length > 0,
                    visualRoutingReason: understanding.visualRoutingReason,
                    model: understanding.model,
                    understanding
                  });

                  processedCount++;
                }));

                const pct = Math.round((processedCount / totalPagesToProcess) * 100);
                progress(pct, `Đã hoàn tất ${processedCount}/${totalPagesToProcess} trang.`);
              }

              // Section 23: Quality-aware completion status
              const allCurrent = db.getPageUnderstandings(id, 1, currentTb.page_count, {
                revision: currentTb.index_revision
              });
              const isComplete = (currentTb.page_count > 0 && allCurrent.length >= currentTb.page_count);

              const hasReviewIssues = allCurrent.some(item => {
                const u = item.understanding || item;
                if (u.needsReview) return true;
                const warnings = Array.isArray(u.warnings) ? u.warnings : [];
                return warnings.some(w => ["VISION_CALL_FAILED", "VISION_OUTPUT_INVALID", "VISION_IMAGE_UNAVAILABLE", "VISUAL_REF_NOT_FOUND"].includes(w));
              });

              let finalStatus;
              if (hasReviewIssues) {
                finalStatus = "review";
              } else if (isComplete) {
                finalStatus = "completed";
              } else {
                finalStatus = "partial";
              }
              db.updateTextbookUnderstandingStatus(id, finalStatus);

              return {
                textbookId: id,
                status: finalStatus,
                processedPages: processedCount,
                totalPages: currentTb.page_count,
                revision: currentTb.index_revision
              };
            } catch (err) {
              const isCancelled = (err && err.code === "UNDERSTAND_CANCELLED");
              db.updateTextbookUnderstandingStatus(id, isCancelled ? "pending" : "error");
              throw err;
            } finally {
              activeUnderstandingLocks.delete(id);
            }
          });

          Promise.resolve(runPromise).finally(() => {
            activeUnderstandingLocks.delete(id);
          });

          return sendJson(res, 202, {
            ok: true,
            jobId: job.id,
            textbookId: id,
            status: "understanding",
            message: "Đã khởi chạy tiến trình bóc tách hiểu SGK đa phương thức."
          });
        }
      }
    }
  }

  // 10. Subject Templates & Word Template Analyzer
  if (resource === "subject-templates") {
    if (!id || id === "upload") {
      if (req.method === "GET") {
        return sendJson(res, 200, { templates: db.listSubjectTemplates() });
      }
      if (req.method === "POST") {
        let docxPath = "";
        try {
          const body = req.body || {};
          const subject = body.subject ? String(body.subject).trim() : "";
          if (!subject) {
            return sendJson(res, 400, { error: "Môn học cho mẫu giáo án không được để trống.", code: "INVALID_SUBJECT" });
          }

          // Requirement 1: Require filename & base64. Client MUST NOT choose server path (ignore body.docxPath).
          if (!body.filename || !body.base64) {
            return sendJson(res, 400, {
              error: "Vui lòng cung cấp đầy đủ tên tệp (filename) và nội dung tệp (base64).",
              code: "INVALID_UPLOAD_PAYLOAD"
            });
          }

          if (!body.filename.toLowerCase().endsWith(".docx")) {
            return sendJson(res, 400, { error: "Định dạng tệp không được hỗ trợ. Chỉ chấp nhận .docx.", code: "INVALID_FILE_TYPE" });
          }

          const cleanBase64 = body.base64.replace(/^data:.*?;base64,/, "");
          const buffer = Buffer.from(cleanBase64, "base64");

          // Requirement 4: check MAX_DOCX_BUFFER_SIZE before writing
          if (buffer.length > MAX_DOCX_BUFFER_SIZE) {
            return sendJson(res, 400, {
              error: `Dung lượng tệp DOCX (${Math.round(buffer.length / (1024 * 1024))}MB) vượt quá giới hạn cho phép (50MB).`,
              code: "INVALID_DOCX"
            });
          }

          // Requirement 4: validate ZIP/DOCX package signature before writing
          if (!validateFileSignature(buffer, "docx") || !validateZipMagic(buffer)) {
            return sendJson(res, 400, { error: "Tệp tải lên không phải là tệp Word .docx hợp lệ.", code: "INVALID_FILE_SIGNATURE" });
          }

          // Requirement 4 & Phase 8 0.4: Pre-generate template UUID before analysis
          const templateId = crypto.randomUUID();
          let analysis;
          try {
            analysis = await analyzeWordTemplate(buffer, { templateId, filename: body.filename });
          } catch (err) {
            return sendJson(res, 400, {
              error: `Không thể phân tích cấu trúc tệp Word DOCX: ${err.message}`,
              code: err.code || "INVALID_DOCX"
            });
          }

          if (analysis.fatalErrors && analysis.fatalErrors.length > 0) {
            return sendJson(res, 400, {
              error: `Tệp mẫu Word bị lỗi cấu trúc nghiêm trọng: ${analysis.fatalErrors[0].message}`,
              code: analysis.fatalErrors[0].code || "INVALID_DOCX",
              analysis
            });
          }

          // Only write accepted file to disk
          const safeName = sanitizeUploadFilename(body.filename, [".docx"]);
          const safeFilename = `${Date.now()}_${safeName}`;
          docxPath = storage.getSubjectTemplatePath(subject, safeFilename);
          fs.writeFileSync(docxPath, buffer);

          // Requirement 5 & Phase 8 0.4: Atomic file + DB behavior with matching templateId
          let created;
          try {
            created = db.saveSubjectTemplate({
              id: templateId,
              subject,
              gradeScope: body.gradeScope || body.grade_scope || "Tiểu học",
              name: body.name || `Mẫu giáo án ${subject}`,
              docxPath: docxPath,
              isDefault: body.isDefault !== undefined ? (body.isDefault ? 1 : 0) : 1,
              analyzed: analysis
            });
          } catch (dbErr) {
            // Rollback: unlink physical file if DB save fails
            if (docxPath && fs.existsSync(docxPath)) {
              try { fs.unlinkSync(docxPath); } catch (_) {}
            }
            throw dbErr;
          }

          return sendJson(res, 201, { success: true, template: created, analysis: created.analyzed });
        } catch (err) {
          if (docxPath && fs.existsSync(docxPath)) {
            try { fs.unlinkSync(docxPath); } catch (_) {}
          }
          return sendJson(res, 400, { error: err.message, code: err.code || "INVALID_SCHEDULE_ITEM" });
        }
      }
    } else if (id === "load-samples") {
      if (req.method === "POST") {
        const body = req.body || {};
        const samplesDir = path.join(__dirname, "../../output/Mau_tung_mon_theo_KHBD_Thu_Trang");
        if (!fs.existsSync(samplesDir)) {
          return sendJson(res, 404, {
            error: "Không tìm thấy thư mục chứa 8 mẫu KHBD Thu Trang.",
            code: "SAMPLES_DIR_NOT_FOUND"
          });
        }

        const sampleMappings = [
          { filename: "01_Tieng_Viet.docx", subject: "Tiếng Việt", name: "Mẫu giáo án Tiếng Việt (Thu Trang)", isDefault: 1 },
          { filename: "02_Toan.docx", subject: "Toán", name: "Mẫu giáo án Toán (Thu Trang)", isDefault: 1 },
          { filename: "03_Tieng_Viet_TC.docx", subject: "Tiếng Việt (TC)", name: "Mẫu giáo án Tiếng Việt (TC) (Thu Trang)", isDefault: 0 },
          { filename: "04_Tu_nhien_va_Xa_hoi.docx", subject: "Tự nhiên và Xã hội", name: "Mẫu giáo án Tự nhiên và Xã hội (Thu Trang)", isDefault: 1 },
          { filename: "05_Toan_TC_AI.docx", subject: "Toán (TC-AI)", name: "Mẫu giáo án Toán (TC-AI) (Thu Trang)", isDefault: 0 },
          { filename: "06_Hoat_dong_trai_nghiem.docx", subject: "Hoạt động trải nghiệm", name: "Mẫu giáo án Hoạt động trải nghiệm (Thu Trang)", isDefault: 1 },
          { filename: "07_Cong_nghe.docx", subject: "Công nghệ", name: "Mẫu giáo án Công nghệ (Thu Trang)", isDefault: 1 },
          { filename: "08_Dao_duc.docx", subject: "Đạo đức", name: "Mẫu giáo án Đạo đức (Thu Trang)", isDefault: 1 }
        ];

        const existingTemplates = db.listSubjectTemplates();
        const existingNames = new Set(existingTemplates.map(t => String(t.name || "").trim().toLowerCase()));
        const existingHashes = new Set(
          existingTemplates
            .map(t => t && t.analyzed && t.analyzed.template && t.analyzed.template.fileHash)
            .filter(Boolean)
        );

        let loadedCount = 0;
        let skippedCount = 0;
        const errors = [];

        for (const entry of sampleMappings) {
          const fullPath = path.join(samplesDir, entry.filename);
          if (!fs.existsSync(fullPath)) {
            errors.push({ filename: entry.filename, subject: entry.subject, error: "Không tìm thấy tệp mẫu." });
            continue;
          }

          let targetPath = "";
          try {
            const buffer = fs.readFileSync(fullPath);
            const fileHash = crypto.createHash("sha256").update(buffer).digest("hex");

            if (existingNames.has(entry.name.toLowerCase()) || existingHashes.has(fileHash)) {
              skippedCount++;
              continue;
            }

            if (!validateFileSignature(buffer, "docx") || !validateZipMagic(buffer)) {
              errors.push({ filename: entry.filename, subject: entry.subject, error: "Tệp không phải định dạng Word .docx hợp lệ." });
              continue;
            }

            const templateId = crypto.randomUUID();
            const analysis = await analyzeWordTemplate(buffer, {
              templateId,
              filename: entry.filename
            });

            if (analysis.fatalErrors && analysis.fatalErrors.length > 0) {
              errors.push({
                filename: entry.filename,
                subject: entry.subject,
                error: analysis.fatalErrors[0].message || "Tệp mẫu bị lỗi cấu trúc nghiêm trọng."
              });
              continue;
            }

            const safeName = sanitizeUploadFilename(entry.filename, [".docx"]);
            const safeFilename = `${Date.now()}_${safeName}`;
            targetPath = storage.getSubjectTemplatePath(entry.subject, safeFilename);
            fs.writeFileSync(targetPath, buffer);

            try {
              db.saveSubjectTemplate({
                id: templateId,
                subject: entry.subject,
                gradeScope: body.gradeScope || body.grade_scope || "Tiểu học",
                name: entry.name,
                docxPath: targetPath,
                isDefault: entry.isDefault,
                analyzed: analysis
              });
            } catch (dbErr) {
              if (targetPath && fs.existsSync(targetPath)) {
                try { fs.unlinkSync(targetPath); } catch (_) {}
              }
              throw dbErr;
            }

            existingNames.add(entry.name.toLowerCase());
            existingHashes.add(fileHash);
            loadedCount++;
          } catch (entryErr) {
            if (targetPath && fs.existsSync(targetPath)) {
              try { fs.unlinkSync(targetPath); } catch (_) {}
            }
            errors.push({
              filename: entry.filename,
              subject: entry.subject,
              error: entryErr.message || "Không thể nạp tệp mẫu."
            });
          }
        }

        return sendJson(res, 200, {
          success: true,
          loadedCount,
          skippedCount,
          errors,
          templates: db.listSubjectTemplates()
        });
      }
    } else {
      const tpl = db.getSubjectTemplate(id);
      if (!tpl) return sendJson(res, 404, { error: "Không tìm thấy mẫu giáo án.", code: "TEMPLATE_NOT_FOUND" });

      // Requirements 2 & 3: Robust containment verification before reading/deleting
      const checkTemplateContainment = () => {
        if (!tpl.docx_path) return false;
        const candidate = path.resolve(tpl.docx_path);
        return isPathInside(storage.paths.templates, candidate);
      };

      if (subResource === "analyze" && req.method === "POST") {
        if (!checkTemplateContainment()) {
          return sendJson(res, 400, {
            error: "Đường dẫn tệp mẫu giáo án không an toàn hoặc nằm ngoài thư mục lưu trữ.",
            code: "TEMPLATE_FILE_OUTSIDE_STORAGE"
          });
        }
        if (!fs.existsSync(tpl.docx_path)) {
          return sendJson(res, 404, { error: "Không tìm thấy tệp DOCX gốc trên máy chủ.", code: "FILE_NOT_FOUND" });
        }
        const buffer = fs.readFileSync(tpl.docx_path);
        const body = req.body || {};
        try {
          const analysis = await analyzeWordTemplate(buffer, {
            templateId: id,
            filename: tpl.name,
            manualOverrides: body.manualOverrides || body.overrides
          });
          const updated = db.updateSubjectTemplate(id, { analyzed: analysis });
          return sendJson(res, 200, { success: true, template: updated, analysis });
        } catch (err) {
          return sendJson(res, 400, { error: err.message, code: err.code || "ANALYSIS_FAILED" });
        }
      }

      if (subResource === "analysis" && req.method === "GET") {
        if (tpl.docx_path && !checkTemplateContainment()) {
          return sendJson(res, 400, {
            error: "Đường dẫn tệp mẫu giáo án không an toàn hoặc nằm ngoài thư mục lưu trữ.",
            code: "TEMPLATE_FILE_OUTSIDE_STORAGE"
          });
        }
        // Phase 8 0.2: If DB row exists but physical DOCX is missing, it is stale
        let freshness = { isStale: false };
        if (!tpl.docx_path || !fs.existsSync(tpl.docx_path)) {
          freshness = { isStale: true, reason: "TEMPLATE_FILE_MISSING" };
        } else {
          const buffer = fs.readFileSync(tpl.docx_path);
          freshness = isTemplateAnalysisStale(tpl.analyzed, buffer);
        }
        return sendJson(res, 200, {
          success: true,
          analysis: tpl.analyzed,
          freshness,
          isStale: freshness.isStale
        });
      }

      if (subResource === "mapping" && req.method === "PATCH") {
        if (!checkTemplateContainment()) {
          return sendJson(res, 400, {
            error: "Đường dẫn tệp mẫu giáo án không an toàn hoặc nằm ngoài thư mục lưu trữ.",
            code: "TEMPLATE_FILE_OUTSIDE_STORAGE"
          });
        }
        if (!fs.existsSync(tpl.docx_path)) {
          return sendJson(res, 404, { error: "Không tìm thấy tệp DOCX gốc trên máy chủ.", code: "FILE_NOT_FOUND" });
        }
        const buffer = fs.readFileSync(tpl.docx_path);
        const body = req.body || {};
        const manualOverrides = body.mapping || body;
        try {
          const analysis = await analyzeWordTemplate(buffer, {
            templateId: id,
            filename: tpl.name,
            manualOverrides
          });
          const fileHash = crypto.createHash("sha256").update(buffer).digest("hex");
          analysis.mappingConfirmation = {
            confirmed: true,
            confirmedAt: new Date().toISOString(),
            templateFileHash: fileHash,
            analyzerVersion: analysis.analyzerVersion || WORD_TEMPLATE_ANALYZER_VERSION
          };
          const updated = db.updateSubjectTemplate(id, { analyzed: analysis });
          return sendJson(res, 200, { success: true, template: updated, analysis });
        } catch (err) {
          return sendJson(res, 400, {
            error: err.message,
            code: err.code || "INVALID_TEMPLATE_MAPPING",
            validationErrors: err.validationErrors
          });
        }
      }

      if (!subResource) {
        if (req.method === "GET") {
          return sendJson(res, 200, { template: tpl });
        }
        if (req.method === "DELETE") {
          if (tpl.docx_path) {
            if (!checkTemplateContainment()) {
              return sendJson(res, 400, {
                error: "Đường dẫn tệp mẫu giáo án không an toàn hoặc nằm ngoài thư mục lưu trữ.",
                code: "TEMPLATE_FILE_OUTSIDE_STORAGE"
              });
            }
            if (fs.existsSync(tpl.docx_path)) {
              try { fs.unlinkSync(tpl.docx_path); } catch (_) {}
            }
          }
          db.deleteSubjectTemplate(id);
          return sendJson(res, 200, { success: true });
        }
      }
    }
  }

  // 11. Teaching Schedules
  if (resource === "schedules") {
    if (!id || id === "upload") {
      if (req.method === "GET") {
        return sendJson(res, 200, { schedules: db.listSchedules() });
      }
      if (req.method === "POST") {
        try {
          const body = req.body || {};
          const rawWeek = body.weekNumber !== undefined ? body.weekNumber : (body.week_number !== undefined ? body.week_number : null);
          let weekNumber = null;
          if (rawWeek !== undefined && rawWeek !== null) {
            weekNumber = Number(rawWeek);
            if (!Number.isInteger(weekNumber) || weekNumber <= 0 || weekNumber > 60) {
              return sendJson(res, 400, { error: "Số thứ tự tuần phải là số nguyên từ 1 đến 60.", code: "INVALID_SCHEDULE_ITEM" });
            }
          }
          let rawFilename = body.filename || "";
          let rawPath = "";
          let fileHash = "";
          let parseStatus = "pending";
          if (body.base64 && body.filename) {
            const lowerName = body.filename.toLowerCase();
            if (!lowerName.endsWith(".docx") && !lowerName.endsWith(".pdf")) {
              return sendJson(res, 400, { error: "Định dạng tệp không được hỗ trợ. Chỉ chấp nhận .docx hoặc .pdf.", code: "INVALID_FILE_TYPE" });
            }
            const safeName = sanitizeUploadFilename(body.filename, [".docx", ".pdf"]);
            const cleanBase64 = body.base64.replace(/^data:.*?;base64,/, "");
            const buffer = Buffer.from(cleanBase64, "base64");
            const ext = safeName.endsWith(".pdf") ? "pdf" : "docx";
            if (!validateFileSignature(buffer, ext)) {
              return sendJson(res, 400, { error: `Tệp tải lên không phải là định dạng ${ext.toUpperCase()} hợp lệ.`, code: "INVALID_FILE_SIGNATURE" });
            }
            const safeFilename = `${Date.now()}_${safeName}`;
            rawPath = storage.getSchedulePath(safeFilename);
            fs.writeFileSync(rawPath, buffer);
            fileHash = crypto.createHash("sha256").update(buffer).digest("hex");
            rawFilename = body.filename;
            parseStatus = "ready";
          }
          const schedule = db.createSchedule({
            weekNumber,
            startDate: body.startDate || body.start_date || "",
            endDate: body.endDate || body.end_date || "",
            rawFilename,
            rawPath,
            fileHash,
            parseStatus
          });

          if (Array.isArray(body.items)) {
            for (const it of body.items) {
              db.addScheduleItem(schedule.id, it);
            }
          }
          return sendJson(res, 201, {
            scheduleId: schedule.id,
            filename: rawFilename,
            type: rawFilename.toLowerCase().endsWith(".pdf") ? "pdf" : "docx",
            status: parseStatus,
            schedule: db.getSchedule(schedule.id)
          });
        } catch (err) {
          return sendJson(res, 400, { error: err.message, code: "INVALID_SCHEDULE_ITEM" });
        }
      }
    } else {
      if (!subResource) {
        if (req.method === "GET") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "NOT_FOUND" });
          return sendJson(res, 200, { schedule: sch });
        }
        if (req.method === "DELETE") {
          db.deleteSchedule(id);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "availability") {
        if (req.method === "GET") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "NOT_FOUND" });

          const profile = db.getTeachingProfile() || {};
          const defaultGrade = profile.defaultGrade || 3;
          const defaultSeries = profile.defaultBookSeriesId || "ket-noi-tri-thuc";
          const overrides = profile.subjectOverrides || {};

          const allTextbooks = db.listTextbooks();
          const itemsAvailability = (sch.items || []).map((it) => {
            const normSubj = normalizeSubjectName(it.subject);
            const grade = Number(it.grade || defaultGrade);
            const targetSeries = overrides[normSubj] || overrides[it.subject] || defaultSeries;

            // Tìm TẤT CẢ các candidate match subject, grade, series
            const candidates = allTextbooks.filter((tb) => {
              const tbNormSubj = normalizeSubjectName(tb.subject);
              return (
                (tbNormSubj === normSubj || tb.subject === it.subject) &&
                Number(tb.grade) === grade &&
                tb.book_series_id === targetSeries
              );
            });

            // Ranking candidate: indexed (5) > indexing (4) > uploaded (3) > pending (2) > error (1)
            const statusRank = {
              "indexed": 5,
              "indexing": 4,
              "uploaded": 3,
              "pending": 2,
              "error": 1
            };
            candidates.sort((a, b) => (statusRank[b.index_status] || 0) - (statusRank[a.index_status] || 0));
            const bestCandidate = candidates.length > 0 ? candidates[0] : null;

            let textbookInfo;
            if (!bestCandidate) {
              textbookInfo = {
                exists: false,
                ready: false,
                status: "not_found",
                understandingStatus: "none",
                reason: "TEXTBOOK_NOT_FOUND",
                textbookId: null,
                title: null,
                bookSeriesId: targetSeries
              };
            } else {
              const st = bestCandidate.index_status || "pending";
              let uSt = bestCandidate.understanding_status || "pending";
              let ready = false;
              let reason = null;
              if (st !== "indexed") {
                if (st === "pending") {
                  reason = "TEXTBOOK_PENDING";
                } else if (st === "uploaded") {
                  reason = "TEXTBOOK_NOT_INDEXED";
                } else if (st === "indexing") {
                  reason = "TEXTBOOK_INDEXING";
                } else if (st === "error") {
                  reason = "TEXTBOOK_INDEX_ERROR";
                } else {
                  reason = "TEXTBOOK_UNKNOWN";
                }
              } else {
                if (uSt === "completed") {
                  const pCount = Number(bestCandidate.page_count || 0);
                  const rev = Number(bestCandidate.index_revision || 0);
                  let hasFullCoverage = true;
                  if (pCount > 0) {
                    const understandings = db.getPageUnderstandings(bestCandidate.id, 1, pCount, { revision: rev });
                    if (!understandings || understandings.length < pCount) {
                      hasFullCoverage = false;
                    }
                  }
                  if (hasFullCoverage) {
                    ready = true;
                    reason = null;
                  } else {
                    ready = false;
                    reason = "TEXTBOOK_UNDERSTANDING_INCONSISTENT";
                    uSt = "partial";
                    try {
                      db.updateTextbookUnderstandingStatus(bestCandidate.id, "partial");
                      bestCandidate.understanding_status = "partial";
                    } catch (_) {}
                  }
                } else if (uSt === "understanding") {
                  ready = false;
                  reason = "TEXTBOOK_UNDERSTANDING_RUNNING";
                } else if (uSt === "partial") {
                  ready = false;
                  reason = "TEXTBOOK_UNDERSTANDING_PARTIAL";
                } else if (uSt === "review") {
                  ready = false;
                  reason = "TEXTBOOK_UNDERSTANDING_REVIEW";
                } else {
                  ready = false;
                  reason = "TEXTBOOK_UNDERSTANDING_PENDING";
                }
              }

              textbookInfo = {
                exists: true,
                ready,
                status: st,
                understandingStatus: uSt,
                reason,
                textbookId: bestCandidate.id,
                title: bestCandidate.title,
                bookSeriesId: bestCandidate.book_series_id
              };
            }

            const tpl = db.getSubjectTemplateBySubject(normSubj, grade);
            let templateInfo;
            if (tpl) {
              const spec = getTemplateGradeSpecificity(tpl.grade_scope, grade);
              const resType = getTemplateResolutionType(spec, tpl);
              templateInfo = {
                available: true,
                id: tpl.id,
                name: tpl.name,
                gradeScope: tpl.grade_scope,
                resolutionType: resType
              };
            } else {
              templateInfo = {
                available: false,
                id: null,
                name: null,
                gradeScope: null,
                resolutionType: "none"
              };
            }

            const isSpecialist = Boolean(
              it.is_specialist ||
              it.teacher_type === "specialist" ||
              (it.lesson_title && it.lesson_title.toLowerCase().includes("gvbm"))
            );

            const isReadyForGeneration = Boolean(!isSpecialist && textbookInfo.ready && templateInfo.available);
            const isSkipped = isSpecialist;

            return {
              itemId: it.id,
              rawSubject: it.subject,
              subject: normSubj,
              grade,
              periodNumber: it.period_number,
              lessonTitle: it.lesson_title,
              isSpecialist,
              isSkipped,
              isReadyForGeneration,
              hasTextbook: textbookInfo.exists,
              hasTemplate: templateInfo.available,
              isReady: isReadyForGeneration,
              targetBookSeriesId: targetSeries,
              textbook: textbookInfo,
              template: templateInfo
            };
          });

          const readyForGenerationCount = itemsAvailability.filter((i) => i.isReadyForGeneration).length;
          const specialistCount = itemsAvailability.filter((i) => i.isSpecialist).length;
          const blockedCount = itemsAvailability.filter((i) => !i.isSpecialist && !i.isReadyForGeneration).length;

          return sendJson(res, 200, {
            scheduleId: sch.id,
            weekNumber: sch.week_number,
            totalItems: itemsAvailability.length,
            readyForGenerationCount,
            readyCount: readyForGenerationCount,
            specialistCount,
            blockedCount,
            items: itemsAvailability
          });
        }
      } else if (subResource === "items") {
        if (!subId) {
          if (req.method === "POST") {
            try {
              const itemId = db.addScheduleItem(id, req.body || {});
              return sendJson(res, 201, { itemId });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "INVALID_SCHEDULE_ITEM" });
            }
          }
        } else {
          if (req.method === "PATCH" || req.method === "PUT") {
            try {
              const updated = db.updateScheduleItem(subId, req.body || {});
              return sendJson(res, 200, { item: updated });
            } catch (err) {
              return sendJson(res, 400, { error: err.message, code: "INVALID_SCHEDULE_ITEM" });
            }
          }
        }
      } else if (subResource === "resolve-lessons") {
        if (req.method === "POST") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "NOT_FOUND" });

          try {
            const result = resolveScheduleLessons(db, id, req.body || {});
            return sendJson(res, 200, {
              success: true,
              scheduleId: id,
              summary: {
                total: result.total,
                eligible: result.eligible,
                matchedCount: result.matchedCount,
                reviewCount: result.reviewCount,
                unmatchedCount: result.unmatchedCount,
                specialistSkippedCount: result.specialistSkippedCount,
                reasonCounts: result.reasonCounts
              },
              results: result.results
            });
          } catch (err) {
            return sendJson(res, 500, { error: err.message, code: "RESOLVE_LESSONS_FAILED" });
          }
        }
      } else if (subResource === "parse") {
        if (req.method === "POST") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "SCHEDULE_NOT_FOUND" });

          if (!sch.raw_path) {
            return sendJson(res, 400, { error: "Kế hoạch tuần chưa có tệp nguồn để bóc tách.", code: "SCHEDULE_FILE_NOT_FOUND" });
          }

          // Section III: Path safety validation strictly within storage root
          const storageRoot = storage.baseDir || storage.root || (storage.paths && storage.paths.root);
          if (!isPathInside(storageRoot, sch.raw_path)) {
            return sendJson(res, 400, { error: "Đường dẫn tệp nằm ngoài thư mục lưu trữ an toàn.", code: "INVALID_SCHEDULE_FILE" });
          }

          if (!fs.existsSync(sch.raw_path)) {
            return sendJson(res, 404, { error: "Tệp thời khóa biểu không tồn tại trên hệ thống lưu trữ.", code: "SCHEDULE_FILE_NOT_FOUND" });
          }

          const previousParseStatus = sch.parse_status || "uploaded";
          const previousParseError = sch.parse_error || "";
          const previousParserVersion = sch.parser_version || "";

          try {
            db.updateSchedule(id, { parse_status: "parsing" });
            const parseResult = await parseTeachingSchedule(sch.raw_path, req.body || {});
            
            const savedSchedule = db.saveParsedScheduleItems(id, parseResult, { force: Boolean(req.body && req.body.force) });

            return sendJson(res, 200, {
              success: true,
              scheduleId: id,
              summary: parseResult.summary,
              qa: parseResult.qa,
              items: savedSchedule.items
            });
          } catch (err) {
            if (err.code === "SCHEDULE_HAS_MANUAL_CHANGES") {
              db.updateSchedule(id, {
                parse_status: previousParseStatus,
                parse_error: previousParseError,
                parser_version: previousParserVersion
              });
              return sendJson(res, 409, { error: err.message, code: err.code });
            }
            db.updateSchedule(id, { parse_status: "error", parse_error: err.message });
            const code = err.code || "SCHEDULE_PARSE_FAILED";
            return sendJson(res, 400, { error: err.message, code, qa: err.qa });
          }
        }
      } else if (subResource === "generate-plans") {
        if (req.method === "POST") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "SCHEDULE_NOT_FOUND" });

          const body = req.body || {};

          // Requirement 10: Strict boolean parsing
          if (body.regenerate !== undefined && typeof body.regenerate !== "boolean") {
            return sendJson(res, 400, { error: "Tham số regenerate phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          if (body.approvedLowConfidence !== undefined && typeof body.approvedLowConfidence !== "boolean") {
            return sendJson(res, 400, { error: "Tham số approvedLowConfidence phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          if (body.approvedVisualReview !== undefined && typeof body.approvedVisualReview !== "boolean") {
            return sendJson(res, 400, { error: "Tham số approvedVisualReview phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          const regenerate = body.regenerate === true;
          const approvedLowConfidence = body.approvedLowConfidence === true;
          const approvedVisualReview = body.approvedVisualReview === true;

          // Requirement 11: Duration validation
          const rawDuration = body.totalDurationMinutes !== undefined ? body.totalDurationMinutes : body.durationMinutes;
          let totalDurationMinutes;
          if (rawDuration !== undefined) {
            if (typeof rawDuration !== "number" || !Number.isInteger(rawDuration) || rawDuration < 10 || rawDuration > 240) {
              return sendJson(res, 400, { error: "Thời lượng tiết dạy phải là số nguyên từ 10 đến 240 phút.", code: "INVALID_DURATION" });
            }
            totalDurationMinutes = rawDuration;
          }

          // Requirement 19: Batch reservation lock per schedule
          if (reservedBatchScheduleJobs.has(id)) {
            return sendJson(res, 409, { error: "Kế hoạch tuần này đang trong tiến trình soạn giáo án hàng loạt.", code: "PLAN_GENERATION_ALREADY_RUNNING" });
          }
          reservedBatchScheduleJobs.add(id);

          try {
            // Requirement 1, 2, 3: Unified AI runtime resolver
            const runtime = (aiService && typeof aiService.resolveRuntime === "function")
              ? aiService.resolveRuntime({ model: body.model })
              : resolveAiRuntime({ model: body.model }, serverConfig);

            const job = db.createJob(id, "batch_generate_plans");

            const runPromise = queue.runJob(job.id, "batch_generate_plans", async (progress) => {
              try {
                const batchOptions = {
                  totalDurationMinutes,
                  approvedLowConfidence,
                  approvedVisualReview,
                  regenerate,
                  model: runtime.model,
                  provider: runtime.provider,
                  aiClient: aiService,
                  progressCallback: (pct, msg) => progress(pct, msg),
                  isCancelled: () => queue.isCancelled(job.id)
                };
                if (dependencies.mockAiResponse) batchOptions.mockAiResponse = dependencies.mockAiResponse;
                if (dependencies.repairAiResponse) batchOptions.repairAiResponse = dependencies.repairAiResponse;

                return await generateLessonPlansForSchedule(db, id, batchOptions);
              } finally {
                reservedBatchScheduleJobs.delete(id);
              }
            });

            Promise.resolve(runPromise).finally(() => {
              reservedBatchScheduleJobs.delete(id);
            });

            return sendJson(res, 202, {
              ok: true,
              success: true,
              jobId: job.id,
              status: "pending",
              message: "Đã đưa tác vụ soạn giáo án tuần vào hàng đợi."
            });
          } catch (err) {
            reservedBatchScheduleJobs.delete(id);
            throw err;
          }
        }
      } else if (subResource === "export-readiness") {
        if (req.method === "GET") {
          try {
            const readiness = await buildWeekExportReadiness(id, db, storage);
            const safeItems = (readiness.items || []).map(it => {
              const { docxArtifactPath, ...rest } = it;
              return rest;
            });
            return sendJson(res, 200, {
              success: true,
              scheduleId: readiness.scheduleId,
              readyForExport: readiness.readyForExport,
              summary: readiness.summary,
              items: safeItems
            });
          } catch (err) {
            const statusCode = err.code === "SCHEDULE_NOT_FOUND" ? 404 : 500;
            return sendJson(res, statusCode, { error: err.message, code: err.code || "READINESS_ERROR" });
          }
        }
      } else if (subResource === "render-missing-docx") {
        if (req.method === "POST") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "SCHEDULE_NOT_FOUND" });

          if (reservedWeekExportJobs.has(id)) {
            return sendJson(res, 409, {
              error: "Đang có tác vụ xuất file hoặc tạo Word hàng loạt cho thời khóa biểu này.",
              code: "WEEK_EXPORT_ALREADY_RUNNING"
            });
          }
          reservedWeekExportJobs.add(id);

          try {
            const job = db.createJob(id, "render_missing_docx");
            const runPromise = queue.runJob(job.id, "render_missing_docx", async (progress) => {
              return await renderMissingScheduleDocx(id, {
                db,
                storage,
                progressCb: (pct, msg) => progress(pct, msg),
                isCancelled: () => queue.isCancelled(job.id)
              });
            });

            Promise.resolve(runPromise).finally(() => {
              reservedWeekExportJobs.delete(id);
            });

            return sendJson(res, 202, {
              ok: true,
              success: true,
              jobId: job.id,
              status: "pending",
              message: "Đã đưa tác vụ tạo file Word còn thiếu vào hàng đợi."
            });
          } catch (err) {
            reservedWeekExportJobs.delete(id);
            throw err;
          }
        }
      } else if (subResource === "export-word-zip") {
        if (req.method === "POST") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần.", code: "SCHEDULE_NOT_FOUND" });

          const body = req.body || {};
          if (body.allowPartial !== undefined && typeof body.allowPartial !== "boolean") {
            return sendJson(res, 400, {
              error: "Tùy chọn allowPartial phải là kiểu boolean (true/false).",
              code: "INVALID_BOOLEAN_OPTION"
            });
          }
          if (body.regenerate !== undefined && typeof body.regenerate !== "boolean") {
            return sendJson(res, 400, {
              error: "Tùy chọn regenerate phải là kiểu boolean (true/false).",
              code: "INVALID_BOOLEAN_OPTION"
            });
          }
          const allowPartial = body.allowPartial === true;
          const regenerate = body.regenerate === true;

          if (reservedWeekExportJobs.has(id)) {
            return sendJson(res, 409, {
              error: "Đang có tác vụ xuất file hoặc tạo Word hàng loạt cho thời khóa biểu này.",
              code: "WEEK_EXPORT_ALREADY_RUNNING"
            });
          }
          reservedWeekExportJobs.add(id);

          try {
            const job = db.createJob(id, "export_word_zip");
            const runPromise = queue.runJob(job.id, "export_word_zip", async (progress) => {
              const exportResult = await exportWeekWordZip(id, {
                db,
                storage,
                allowPartial,
                regenerate,
                progressCb: (pct, msg) => progress(pct, msg),
                isCancelled: () => queue.isCancelled(job.id)
              });
              const { zipArtifactPath, ...safeResult } = exportResult;
              return safeResult;
            });

            Promise.resolve(runPromise).finally(() => {
              reservedWeekExportJobs.delete(id);
            });

            return sendJson(res, 202, {
              ok: true,
              success: true,
              jobId: job.id,
              status: "pending",
              message: "Đã đưa tác vụ đóng gói giáo án tuần vào hàng đợi."
            });
          } catch (err) {
            reservedWeekExportJobs.delete(id);
            throw err;
          }
        }
      } else if (subResource === "word-export") {
        if (req.method === "GET") {
          if (subId === "download") {
            const exp = db.getScheduleExport(id);
            if (!exp || !exp.zip_artifact_path) {
              return sendJson(res, 404, { error: "Chưa có file ZIP đã xuất cho kế hoạch tuần này.", code: "WEEK_EXPORT_NOT_FOUND" });
            }

            if (!isPathInside(storage.paths.weekExports, exp.zip_artifact_path)) {
              return sendJson(res, 403, { error: "Đường dẫn file ZIP không hợp lệ hoặc nằm ngoài thư mục lưu trữ.", code: "FORBIDDEN" });
            }

            if (!fs.existsSync(exp.zip_artifact_path)) {
              return sendJson(res, 404, { error: "Chưa có file ZIP đã xuất cho kế hoạch tuần này.", code: "WEEK_EXPORT_NOT_FOUND" });
            }

            const freshness = await checkWeekExportFreshness(id, db, storage, { requestedMode: null });
            if (freshness.isStale) {
              return sendJson(res, 409, {
                error: `Tệp ZIP xuất tuần đã cũ (${freshness.reason}). Vui lòng tạo lại trước khi tải xuống.`,
                code: "WEEK_EXPORT_STALE",
                reason: freshness.reason
              });
            }

            const filename = path.basename(exp.zip_artifact_path);
            res.writeHead(200, {
              "Content-Type": "application/zip",
              "Content-Disposition": `attachment; filename="${encodeURIComponent(filename)}"`,
              "Cache-Control": "no-store"
            });
            const stream = fs.createReadStream(exp.zip_artifact_path);
            stream.pipe(res);
            return;
          } else {
            const freshness = await checkWeekExportFreshness(id, db, storage, { requestedMode: null });
            const exp = freshness.exportRecord || db.getScheduleExport(id);
            const isInside = Boolean(exp && exp.zip_artifact_path && isPathInside(storage.paths.weekExports, exp.zip_artifact_path));
            const hasFile = Boolean(exp && exp.zip_artifact_path && isInside && fs.existsSync(exp.zip_artifact_path));
            const isStale = freshness.isStale || !isInside;
            const reason = (!isInside && exp && exp.zip_artifact_path)
              ? "WEEK_EXPORT_FILE_OUTSIDE_STORAGE"
              : (freshness.reason || null);

            let safeManifest = null;
            if (exp && exp.manifest) {
              safeManifest = {
                schemaVersion: exp.manifest.schemaVersion,
                exportVersion: exp.manifest.exportVersion,
                weekNumber: exp.manifest.weekNumber,
                createdAt: exp.manifest.createdAt,
                isPartial: exp.manifest.isPartial,
                summary: exp.manifest.summary,
                items: (exp.manifest.items || []).map(i => ({
                  scheduleItemId: i.scheduleItemId,
                  subject: i.subject,
                  lessonTitle: i.lessonTitle,
                  lessonPart: i.lessonPart,
                  date: i.date,
                  periodNumber: i.periodNumber,
                  zipEntryName: i.zipEntryName
                }))
              };
            }

            const isPartial = Boolean(exp && exp.manifest && exp.manifest.isPartial);
            const expSummary = (exp && exp.manifest && exp.manifest.summary) || {};
            const exportedCount = Number(expSummary.exportedCount) || 0;
            const blockedCount = Number(expSummary.blockedCount) || 0;
            const skippedCount = Number(expSummary.skippedCount) || 0;

            return sendJson(res, 200, {
              success: true,
              exists: !isStale && hasFile,
              isStale,
              reason,
              isPartial,
              exportedCount,
              blockedCount,
              skippedCount,
              summary: exp && exp.manifest ? exp.manifest.summary : null,
              manifest: safeManifest,
              downloadUrl: (!isStale && hasFile)
                ? `/api/teacher/schedules/${id}/word-export/download`
                : null
            });
          }
        }
      }
    }
  }

  // 11.1 Single Catalog Item Operations
  if (resource === "catalog") {
    if (id) {
      if (req.method === "GET") {
        const item = db.getCatalogLesson(id);
        if (!item) return sendJson(res, 404, { error: "Không tìm thấy bài học catalog.", code: "NOT_FOUND" });
        return sendJson(res, 200, { success: true, lesson: item });
      }
      if (req.method === "PATCH" || req.method === "PUT") {
        try {
          const body = req.body || {};
          const current = db.getCatalogLesson(id);
          if (!current) return sendJson(res, 404, { error: "Không tìm thấy bài học catalog.", code: "NOT_FOUND" });

          const tb = db.getTextbook(current.textbook_id);

          // Requirement 24: Title validation (no blank/whitespace)
          if (body.title !== undefined) {
            const trimmedTitle = String(body.title).trim();
            if (!trimmedTitle) {
              return sendJson(res, 400, { error: "Tên bài học không được để trống.", code: "INVALID_LESSON_TITLE" });
            }
            body.title = trimmedTitle;
          }

          // Requirement 26: Lesson number validation (positive integer or null)
          const rawLNum = body.lessonNumber !== undefined ? body.lessonNumber : body.lesson_number;
          if (rawLNum !== undefined && rawLNum !== null) {
            const lNum = Number(rawLNum);
            if (!Number.isInteger(lNum) || lNum <= 0) {
              return sendJson(res, 400, { error: "Số bài học phải là số nguyên dương hoặc null.", code: "INVALID_LESSON_NUMBER" });
            }
          }

          const rawStart = body.startPage !== undefined ? body.startPage : body.start_page;
          const finalStart = rawStart !== undefined ? Number(rawStart) : current.start_page;

          const rawEnd = body.endPage !== undefined ? body.endPage : body.end_page;
          const finalEnd = rawEnd !== undefined ? Number(rawEnd) : current.end_page;

          if (!Number.isInteger(finalStart) || finalStart < 1) {
            return sendJson(res, 400, { error: "Trang bắt đầu phải là số nguyên dương (> 0).", code: "INVALID_PAGE_NUMBER" });
          }
          if (!Number.isInteger(finalEnd) || finalEnd < finalStart) {
            return sendJson(res, 400, { error: "Trang kết thúc phải lớn hơn hoặc bằng trang bắt đầu.", code: "INVALID_PAGE_RANGE" });
          }
          if (tb && tb.page_count > 0 && finalEnd > tb.page_count) {
            return sendJson(res, 400, { error: "Trang kết thúc vượt quá số trang của sách.", code: "PAGE_OUT_OF_BOUNDS" });
          }

          if (body.status !== undefined && !["draft", "confirmed", "rejected"].includes(body.status)) {
            return sendJson(res, 400, { error: "Trạng thái không hợp lệ. Chỉ chấp nhận 'draft', 'confirmed', hoặc 'rejected'.", code: "INVALID_STATUS" });
          }

          // Requirement 25: Both detectionMethod and detection_method
          const rawMethod = body.detectionMethod !== undefined ? body.detectionMethod : body.detection_method;
          if (rawMethod !== undefined && !["manual", "heading", "toc", "deterministic", "ai-assisted", "heading_toc"].includes(rawMethod)) {
            return sendJson(res, 400, { error: "Phương pháp phát hiện không hợp lệ.", code: "INVALID_DETECTION_METHOD" });
          }

          if (body.confidence !== undefined) {
            const conf = Number(body.confidence);
            if (isNaN(conf) || conf < 0 || conf > 1) {
              return sendJson(res, 400, { error: "Độ tin cậy phải là số từ 0 đến 1.", code: "INVALID_CONFIDENCE" });
            }
          }

          const updated = db.updateCatalogLesson(id, body);
          return sendJson(res, 200, { success: true, lesson: updated });
        } catch (err) {
          return sendJson(res, 400, { error: err.message, code: "INVALID_LESSON_DATA" });
        }
      }
      if (req.method === "DELETE") {
        const deleted = db.deleteCatalogLesson(id);
        if (!deleted) return sendJson(res, 404, { error: "Không tìm thấy bài học catalog để xóa.", code: "NOT_FOUND" });
        return sendJson(res, 200, { success: true });
      }
    }
  }

  // 11.2 Schedule Items Direct Actions (e.g. manual lesson match)
  if (resource === "schedule-items") {
    if (id && subResource === "lesson-match") {
      if (req.method === "POST") {
        const body = req.body || {};
        const lessonId = body.lessonId !== undefined ? body.lessonId : (body.matched_lesson_id !== undefined ? body.matched_lesson_id : null);

        const item = db.getScheduleItem(id);
        if (!item) {
          return sendJson(res, 404, { error: "Không tìm thấy mục kế hoạch.", code: "SCHEDULE_ITEM_NOT_FOUND" });
        }

        // Requirement 27: Manual match rejected for skipped items
        const teacherType = item.teacher_type || item.teacherType || "homeroom";
        const shouldGenerate = item.should_generate !== undefined
          ? Boolean(item.should_generate)
          : (item.shouldGenerate !== undefined ? Boolean(item.shouldGenerate) : true);

        if (teacherType === "specialist" || !shouldGenerate) {
          return sendJson(res, 400, { error: "Không thể khớp bài cho tiết đã được đánh dấu bỏ qua.", code: "SCHEDULE_ITEM_SKIPPED" });
        }

        if (!lessonId) {
          return sendJson(res, 400, { error: "Thiếu lessonId để khớp.", code: "LESSON_NOT_FOUND" });
        }

        const profile = (typeof db.getTeachingProfile === "function" ? db.getTeachingProfile() : (typeof db.getActiveProfile === "function" ? db.getActiveProfile() : null)) || {};

        // Requirement 4, 5, 6: Shared Grounding Validator
        const grounding = validateLessonGrounding(db, {
          scheduleItem: item,
          lessonId,
          profile,
          explicitSeriesId: body.seriesId,
          explicitGrade: body.grade
        });

        if (!grounding.valid) {
          const status = (grounding.code === "LESSON_NOT_FOUND" || grounding.code === "TEXTBOOK_NOT_FOUND") ? 404 : 400;
          return sendJson(res, status, { error: grounding.reason, code: grounding.code });
        }

        try {
          const updated = db.updateScheduleItem(id, {
            matched_lesson_id: grounding.lesson.id,
            match_method: "manual_confirmed",
            match_confidence: 1.0
          });
          return sendJson(res, 200, {
            success: true,
            item: updated,
            lesson: grounding.lesson,
            textbook: grounding.textbook,
            pages: {
              start: grounding.lesson.start_page,
              end: grounding.lesson.end_page,
              type: "pdf"
            },
            grounding: {
              canonicalSubject: grounding.canonicalSubject,
              grade: grounding.grade,
              bookSeriesId: grounding.bookSeriesId,
              currentRevision: grounding.currentRevision
            }
          });
        } catch (err) {
          return sendJson(res, 400, { error: err.message, code: "UPDATE_MATCH_FAILED" });
        }
      }
    }

    if (id && subResource === "evidence-pack") {
      if (req.method === "GET") {
        const item = db.getScheduleItem(id);
        if (!item) {
          return sendJson(res, 404, { error: "Không tìm thấy tiết dạy.", code: "SCHEDULE_ITEM_NOT_FOUND" });
        }
        if (!item.matched_lesson_id) {
          return sendJson(res, 400, { error: "Tiết dạy chưa được đối chiếu bài học trong SGK.", code: "LESSON_NOT_MATCHED" });
        }
        const lesson = db.getCatalogLesson(item.matched_lesson_id);
        if (!lesson) {
          return sendJson(res, 404, { error: "Không tìm thấy bài học SGK đã đối chiếu.", code: "LESSON_NOT_FOUND" });
        }
        try {
          const pack = buildLessonEvidencePack(db, {
            textbookId: lesson.textbook_id,
            catalogLessonId: lesson.id,
            subject: item.subject,
            grade: lesson.grade || item.grade,
            title: lesson.title,
            lessonPart: item.lesson_part,
            startPage: lesson.start_page,
            endPage: lesson.end_page
          });
          return sendJson(res, 200, { success: true, evidencePack: pack });
        } catch (err) {
          return sendJson(res, 400, { error: err.message, code: "EVIDENCE_PACK_BUILD_FAILED" });
        }
      }
    }

    if (id && (subResource === "generate-plan" || subResource === "generated-plan" || subResource === "plan")) {
      if (req.method === "POST") {
        try {
          const body = req.body || {};

          // Requirement 10: Strict boolean parsing
          if (body.regenerate !== undefined && typeof body.regenerate !== "boolean") {
            return sendJson(res, 400, { error: "Tham số regenerate phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          if (body.approvedLowConfidence !== undefined && typeof body.approvedLowConfidence !== "boolean") {
            return sendJson(res, 400, { error: "Tham số approvedLowConfidence phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          if (body.approvedVisualReview !== undefined && typeof body.approvedVisualReview !== "boolean") {
            return sendJson(res, 400, { error: "Tham số approvedVisualReview phải là giá trị boolean.", code: "INVALID_BOOLEAN_OPTION" });
          }
          const regenerate = body.regenerate === true;
          const approvedLowConfidence = body.approvedLowConfidence === true;
          const approvedVisualReview = body.approvedVisualReview === true;

          // Requirement 11: Duration validation
          const rawDuration = body.totalDurationMinutes !== undefined ? body.totalDurationMinutes : body.durationMinutes;
          let totalDurationMinutes;
          if (rawDuration !== undefined) {
            if (typeof rawDuration !== "number" || !Number.isInteger(rawDuration) || rawDuration < 10 || rawDuration > 240) {
              return sendJson(res, 400, { error: "Thời lượng tiết dạy phải là số nguyên từ 10 đến 240 phút.", code: "INVALID_DURATION" });
            }
            totalDurationMinutes = rawDuration;
          }

          // Requirement 18: Concurrency item lock
          if (activePlanItemLocks.has(id)) {
            return sendJson(res, 409, { error: "Tiết dạy này đang trong tiến trình soạn giáo án.", code: "PLAN_GENERATION_ALREADY_RUNNING" });
          }

          // Requirement 17: Fresh plan guard (skip AI call if current plan is fresh unless regenerate=true)
          if (!regenerate) {
            const existingRecord = db.getGeneratedLessonPlanByScheduleItem(id);
            if (existingRecord && existingRecord.plan) {
              const item = db.getScheduleItem(id);
              const freshness = checkGeneratedPlanFreshness(db, existingRecord.plan, item, {
                totalDurationMinutes,
                approvedVisualReview
              });
              if (!freshness.isStale) {
                return sendJson(res, 200, {
                  success: true,
                  skipped: true,
                  reason: "PLAN_ALREADY_FRESH",
                  plan: existingRecord.plan,
                  qaStatus: existingRecord.qa_status,
                  qaWarnings: existingRecord.qaWarnings,
                  freshness
                });
              }
            }
          }

          // Requirement 1, 2, 3: Unified AI runtime resolver
          const runtime = (aiService && typeof aiService.resolveRuntime === "function")
            ? aiService.resolveRuntime({ model: body.model })
            : resolveAiRuntime({ model: body.model }, serverConfig);

          const planOptions = {
            totalDurationMinutes,
            approvedLowConfidence,
            approvedVisualReview,
            regenerate,
            model: runtime.model,
            provider: runtime.provider,
            aiClient: aiService
          };
          if (dependencies.mockAiResponse) planOptions.mockAiResponse = dependencies.mockAiResponse;
          if (dependencies.repairAiResponse) planOptions.repairAiResponse = dependencies.repairAiResponse;

          activePlanItemLocks.add(id);
          try {
            const result = await generateGroundedLessonPlan(db, id, planOptions);
            return sendJson(res, 200, result);
          } finally {
            activePlanItemLocks.delete(id);
          }
        } catch (err) {
          activePlanItemLocks.delete(id);
          const status = (err.code === "SCHEDULE_ITEM_NOT_FOUND") ? 404 : (err.code === "PLAN_GENERATION_ALREADY_RUNNING" ? 409 : 400);
          return sendJson(res, status, {
            error: err.message,
            code: err.code || "GENERATION_FAILED",
            qa: err.qa,
            fatalErrors: err.fatalErrors
          });
        }
      }

      if (req.method === "GET") {
        const item = db.getScheduleItem(id);
        if (!item) {
          return sendJson(res, 404, { error: "Không tìm thấy tiết dạy.", code: "SCHEDULE_ITEM_NOT_FOUND" });
        }
        const planRecord = db.getGeneratedLessonPlanByScheduleItem(id);
        if (!planRecord) {
          return sendJson(res, 404, { error: "Chưa có giáo án được soạn cho tiết dạy này.", code: "PLAN_NOT_FOUND" });
        }
        const freshness = checkGeneratedPlanFreshness(db, planRecord.plan, item);
        return sendJson(res, 200, {
          success: true,
          plan: planRecord.plan,
          qaStatus: planRecord.qa_status,
          qaWarnings: planRecord.qaWarnings,
          freshness,
          hasRenderedDocx: Boolean(
            planRecord.docx_artifact_path &&
            isPathInside(storage.paths.lessonPlans, planRecord.docx_artifact_path) &&
            fs.existsSync(planRecord.docx_artifact_path)
          ),
          createdAt: planRecord.created_at,
          updatedAt: planRecord.updated_at
        });
      }
    }

    if (id && subResource === "word-base64") {
      if (req.method === "POST" || req.method === "GET") {
        const body = req.body || {};
        const query = new URL(req.url, "http://localhost").searchParams;
        const approvedQaReview = body.approvedQaReview === true || query.get("approvedQaReview") === "true" || query.get("approvedQaReview") === "1";

        const item = db.getScheduleItem(id);
        if (!item) {
          return sendJson(res, 404, { error: "Không tìm thấy tiết dạy.", code: "SCHEDULE_ITEM_NOT_FOUND" });
        }

        const glp = db.getGeneratedLessonPlanByScheduleItem(id);
        if (!glp || !glp.plan) {
          return sendJson(res, 404, { error: "Chưa có giáo án được soạn cho tiết dạy này.", code: "LESSON_PLAN_NOT_FOUND" });
        }

        const rawQaStatus = glp.qa_status;
        const qaStatus = typeof rawQaStatus === "string" ? rawQaStatus.toLowerCase() : "";
        if (qaStatus === "failed" || qaStatus === "error") {
          return sendJson(res, 400, {
            error: `Giáo án có trạng thái QA '${rawQaStatus}' không được phép chèn vào Word.`,
            code: "LESSON_PLAN_QA_FAILED",
            qaStatus: rawQaStatus,
            qaWarnings: glp.qaWarnings
          });
        }
        if (qaStatus === "review" && !glp.qa_review_approved_at && !approvedQaReview) {
          return sendJson(res, 400, {
            error: "Giáo án có cảnh báo QA cần duyệt trước khi chèn vào Word.",
            code: "QA_REVIEW_REQUIRED",
            qaWarnings: glp.qaWarnings
          });
        }

        try {
          const plan = glp.plan || {};
          const profile = (typeof db.getTeachingProfileV2 === "function" ? db.getTeachingProfileV2() : null)
            || (typeof db.getTeachingProfile === "function" ? db.getTeachingProfile() : {})
            || {};
          const rawSubject = item.original_subject || item.subject || "";
          const canonicalSubj = glp.subject || (plan.identity && plan.identity.subject) || item.subject || "MonHoc";
          const subject = (rawSubject && isReinforcementSubject(rawSubject)) ? rawSubject : canonicalSubj;
          const grade = glp.grade || (plan.identity && plan.identity.grade) || profile.grade || profile.defaultGrade || 3;

          let buffer = null;
          let usedTemplate = null;

          const template = db.getSubjectTemplateBySubject ? db.getSubjectTemplateBySubject(subject, grade) : null;
          if (
            template &&
            template.docx_path &&
            isPathInside(storage.paths.templates, path.resolve(template.docx_path)) &&
            fs.existsSync(template.docx_path) &&
            (!template.grade || Number(template.grade) === Number(grade))
          ) {
            try {
              const origBuf = fs.readFileSync(template.docx_path);
              let analysis = template.analyzed;
              if (!analysis && template.analysis_json) {
                try { analysis = typeof template.analysis_json === "string" ? JSON.parse(template.analysis_json) : template.analysis_json; } catch (_) {}
              }
              if (!analysis && template.analyzed_json) {
                try { analysis = typeof template.analyzed_json === "string" ? JSON.parse(template.analyzed_json) : template.analyzed_json; } catch (_) {}
              }

              const hasValidAnalysis = Boolean(
                analysis &&
                Object.keys(analysis).length > 0 &&
                !(analysis.fatalErrors && analysis.fatalErrors.length > 0)
              );
              const freshness = hasValidAnalysis ? isTemplateAnalysisStale(analysis, origBuf) : { isStale: true };

              if (hasValidAnalysis && (!freshness || !freshness.isStale)) {
                const zip = await JSZip.loadAsync(origBuf);
                const docXmlEntry = zip.file("word/document.xml");
                if (docXmlEntry) {
                  const origDocXml = await docXmlEntry.async("string");
                  const schedule = item.schedule_id && typeof db.getSchedule === "function" ? db.getSchedule(item.schedule_id) : null;
                  const weekNumber = item.week_number || (schedule && schedule.week_number) || undefined;
                  const updatedDocXml = editDocumentXml(origDocXml, {
                    plan,
                    scheduleItem: { ...item, week_number: weekNumber },
                    analysis,
                    options: {
                      includeSourceReferences: Boolean(body.includeSourceReferences),
                      semester: body.semester || (profile && profile.semester) || "1",
                      weekNumber,
                      periodNumber: item.period_number || 1,
                      date: item.date || ""
                    }
                  });
                  zip.file("word/document.xml", updatedDocXml);
                  buffer = await zip.generateAsync({
                    type: "nodebuffer",
                    compression: "DEFLATE",
                    compressionOptions: { level: 6 }
                  });
                  usedTemplate = template.name || path.basename(template.docx_path);
                }
              }
            } catch (_) {
              buffer = null;
            }
          }

          if (!buffer) {
            buffer = await createBuiltinLessonPlanDocxV2(plan, item, profile);
            usedTemplate = "Builtin High-Fidelity Generator";
          }

          const cleanLesson = slugifyVietnamese(glp.lesson_title || item.lesson_title || "giao-an").slice(0, 30);
          const cleanSub = slugifyVietnamese(subject || "mon").slice(0, 20);
          const filename = `GiaoAn_${cleanSub}_Lop${grade}_${cleanLesson}.docx`;

          return sendJson(res, 200, {
            success: true,
            itemId: id,
            filename,
            usedTemplate,
            base64: buffer.toString("base64")
          });
        } catch (err) {
          return sendJson(res, 500, {
            error: err.message || "Không thể dựng tài liệu Word trong bộ nhớ.",
            code: err.code || "WORD_BASE64_FAILED"
          });
        }
      }
    }

    if (id && subResource === "render-docx") {
      if (req.method === "POST") {
        try {
          const body = req.body || {};
          const approvedQaReview = body.approvedQaReview === true;
          const approvedTemplateMapping = body.approvedTemplateMapping === true;
          const includeSourceReferences = body.includeSourceReferences === true;
          const regenerate = body.regenerate === true;
          const semester = body.semester;

          const result = await renderGeneratedLessonPlanDocx(id, {
            approvedQaReview,
            approvedTemplateMapping,
            includeSourceReferences,
            regenerate,
            semester,
            db,
            storage
          });

          return sendJson(res, 200, {
            success: true,
            cached: Boolean(result.cached),
            renderMetadata: result.renderMetadata,
            qa: result.qa,
            downloadUrl: `/api/teacher/schedule-items/${id}/rendered-docx/download`
          });
        } catch (err) {
          const code = err.code || "RENDER_DOCX_FAILED";
          let status = 500;
          if (code === "SCHEDULE_ITEM_NOT_FOUND" || code === "LESSON_PLAN_NOT_FOUND") {
            status = 404;
          } else if (code === "QA_REVIEW_REQUIRED" || code === "TEMPLATE_MAPPING_REVIEW_REQUIRED" || code === "LESSON_PLAN_QA_FAILED" || code === "TEMPLATE_NOT_FOUND" || code === "TEMPLATE_GRADE_MISMATCH" || code === "TEMPLATE_STALE" || code === "TEMPLATE_FILE_MISSING" || code === "TEMPLATE_FILE_OUTSIDE_STORAGE" || code === "INVALID_ARGUMENT") {
            status = 400;
          } else if (code === "PLAN_STALE") {
            status = 409;
          } else if (code === "RENDER_QA_FAILED") {
            status = 422;
          }
          return sendJson(res, status, {
            error: err.message,
            code,
            qaWarnings: err.qaWarnings,
            qaErrors: err.qaErrors,
            details: err.details
          });
        }
      }
    }

    if (id && subResource === "rendered-docx") {
      if (req.method === "GET") {
        if (subId === "download") {
          const glp = db.getGeneratedLessonPlanByScheduleItem(id);
          if (!glp || !glp.docx_artifact_path || !fs.existsSync(glp.docx_artifact_path)) {
            return sendJson(res, 404, { error: "Chưa có file Word đã xuất cho tiết dạy này.", code: "RENDERED_FILE_NOT_FOUND" });
          }

          if (!isPathInside(storage.paths.lessonPlans, glp.docx_artifact_path)) {
            return sendJson(res, 403, { error: "Đường dẫn file Word không hợp lệ hoặc nằm ngoài thư mục lưu trữ giáo án.", code: "FORBIDDEN" });
          }

          const freshness = await checkRenderedDocxFreshness(id, db, storage);
          if (freshness.isStale) {
            return sendJson(res, 409, {
              error: `Tệp giáo án đã cũ (${freshness.reason}). Vui lòng tạo lại tệp giáo án trước khi tải xuống.`,
              code: "RENDERED_DOCX_STALE",
              reason: freshness.reason
            });
          }

          const filename = (glp.renderMetadata && glp.renderMetadata.filename) || path.basename(glp.docx_artifact_path);
          res.writeHead(200, {
            "Content-Type": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "Content-Disposition": `attachment; filename="${encodeURIComponent(filename)}"`,
            "Cache-Control": "no-store"
          });
          const stream = fs.createReadStream(glp.docx_artifact_path);
          return stream.pipe(res);
        } else {
          const freshness = await checkRenderedDocxFreshness(id, db, storage);
          const glp = freshness.glp || db.getGeneratedLessonPlanByScheduleItem(id);
          const isInside = Boolean(glp && glp.docx_artifact_path && isPathInside(storage.paths.lessonPlans, glp.docx_artifact_path));
          const hasArtifact = Boolean(glp && glp.docx_artifact_path && isInside && fs.existsSync(glp.docx_artifact_path));
          const isStale = freshness.isStale || !isInside;
          const reason = (!isInside && glp && glp.docx_artifact_path)
            ? "RENDERED_FILE_OUTSIDE_STORAGE"
            : (freshness.reason || null);

          let safeMeta = freshness.renderMetadata || (glp ? glp.renderMetadata : null);
          if (safeMeta && typeof safeMeta === "object") {
            safeMeta = { ...safeMeta };
            delete safeMeta.docxArtifactPath;
          }

          return sendJson(res, 200, {
            success: true,
            exists: !isStale && hasArtifact,
            isStale,
            reason,
            renderMetadata: safeMeta,
            downloadUrl: (!isStale && hasArtifact)
              ? `/api/teacher/schedule-items/${id}/rendered-docx/download`
              : null
          });
        }
      }
    }
    if (id && subResource === "approve-qa-review") {
      if (req.method === "POST") {
        const item = db.getScheduleItem(id);
        if (!item) return sendJson(res, 404, { error: "Không tìm thấy tiết dạy.", code: "SCHEDULE_ITEM_NOT_FOUND" });
        const body = req.body || {};
        db.approveGeneratedLessonPlanQaReview(id, body.notes);
        return sendJson(res, 200, {
          success: true,
          message: "Đã phê duyệt đánh giá chất lượng giáo án cho tiết dạy."
        });
      }
    }
  }

  // 11.4 Generated Lesson Plans QA Approval
  if (resource === "generated-lesson-plans") {
    if (id && subResource === "approve-qa-review") {
      if (req.method === "POST") {
        const plan = db.getGeneratedLessonPlan(id);
        if (!plan) return sendJson(res, 404, { error: "Không tìm thấy giáo án.", code: "LESSON_PLAN_NOT_FOUND" });
        const body = req.body || {};
        db.approveGeneratedLessonPlanQaReview(id, body.notes);
        return sendJson(res, 200, {
          success: true,
          message: "Đã phê duyệt đánh giá chất lượng giáo án."
        });
      }
    }
  }

  // 12. Quick Overview Stats
  if (resource === "overview") {
    const profile = db.getTeachingProfile();
    const textbooks = db.listTextbooks({ grade: profile.defaultGrade, bookSeriesId: profile.defaultBookSeriesId });
    const templates = db.listSubjectTemplates();
    const schedules = db.listSchedules();
    const latestSchedule = schedules.length > 0 ? db.getSchedule(schedules[0].id) : null;
    return sendJson(res, 200, {
      profile,
      stats: {
        textbooksCount: textbooks.length,
        templatesCount: templates.length,
        schedulesCount: schedules.length,
        latestWeek: latestSchedule ? latestSchedule.week_number : null
      }
    });
  }

  return sendJson(res, 404, { error: "Không tìm thấy API yêu cầu.", code: "NOT_FOUND" });
}

module.exports = {
  handleTeacherApi,
  reservedIndexJobs,
  activeCatalogBuildLocks,
  reservedBatchScheduleJobs,
  reservedWeekExportJobs,
  activePlanItemLocks
};
