"use strict";

const fs = require("fs");
const path = require("path");
const { getTeacherDatabase } = require("./db");
const { getTeacherStorage } = require("./storage");
const { getJobQueue } = require("./jobQueue");
const { processSourceFile } = require("./pdfProcessor");
const { getTeacherAiService, setSessionKeys, getSessionKeys } = require("./aiService");
const { exportLessonPlanDocx } = require("./docxExporter");
const { exportSlideDeckPptx } = require("./pptxExporter");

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

async function handleTeacherApi(req, res, pathname, serverConfig) {
  const db = getTeacherDatabase();
  const queue = getJobQueue();
  const storage = getTeacherStorage();
  const aiService = getTeacherAiService(serverConfig);

  const parts = pathname.replace(/^\/api\/teacher\/?/, "").split("/");
  const [resource, id, subResource, subId] = parts;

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
          if (!project) return sendJson(res, 404, { error: "Không tìm thấy bài giảng." });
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
            return sendJson(res, 400, { error: "Cần cung cấp filename và base64." });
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
        const jobType = body.type; // 'plan_generate', 'slide_generate', 'export_docx', 'export_pptx', 'image_generate'
        if (!projectId || !jobType) {
          return sendJson(res, 400, { error: "Thiếu projectId hoặc type của tác vụ." });
        }

        const job = db.createJob(projectId, jobType);

        // Run asynchronously in JobQueue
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
          if (!job) return sendJson(res, 404, { error: "Không tìm thấy tác vụ." });
          return sendJson(res, 200, { job });
        }
      } else if (subResource === "cancel") {
        if (req.method === "POST") {
          queue.cancelJob(id);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "events") {
        // SSE connection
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

  // 3. Artifacts (Download files)
  if (resource === "artifacts" && id) {
    const artifact = db.getArtifact(id);
    if (!artifact || !fs.existsSync(artifact.local_path)) {
      return sendJson(res, 404, { error: "Không tìm thấy tệp xuất." });
    }

    if (subResource === "base64") {
      // Return base64 for PowerPoint.createPresentation(base64)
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
      return sendJson(res, 404, { error: "Không tìm thấy ảnh." });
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
        return sendJson(res, 400, { error: "Thiếu dữ liệu tệp Word." });
      }

      const cleanBase64 = base64Data.replace(/^data:.*?;base64,/, "");
      const buffer = Buffer.from(cleanBase64, "base64");

      const { parseDocxTemplate } = require("./docxExporter");
      let parsed;
      try {
        parsed = parseDocxTemplate(buffer);
      } catch (err) {
        return sendJson(res, 400, { error: "Lỗi phân tích tệp Word: " + err.message });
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
      if (!template) return sendJson(res, 404, { error: "Không tìm thấy mẫu." });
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
      const created = db.createBookSeries(req.body || {});
      return sendJson(res, 201, { series: created });
    }
  }

  // 8. Teaching Profile (Cấu hình lớp và bộ sách mặc định)
  if (resource === "profile") {
    if (req.method === "GET") {
      return sendJson(res, 200, { profile: db.getTeachingProfile() });
    }
    if (req.method === "POST") {
      const updated = db.updateTeachingProfile(req.body || {});
      return sendJson(res, 200, { profile: updated });
    }
  }

  // 9. Textbooks Library (Thư viện SGK)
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
        const body = req.body || {};
        let pdfPath = body.pdfPath || "";
        if (body.base64 && body.filename) {
          const buffer = Buffer.from(body.base64.replace(/^data:.*?;base64,/, ""), "base64");
          const safeFilename = `${Date.now()}_${path.basename(body.filename).replace(/[^a-zA-Z0-9._-]/g, "_")}`;
          pdfPath = storage.getTextbookPath(body.bookSeriesId || "common", body.grade || 1, body.subject || "general", safeFilename);
          fs.writeFileSync(pdfPath, buffer);
        }
        const created = db.createTextbook({
          bookSeriesId: body.bookSeriesId || "ket-noi-tri-thuc",
          grade: Number(body.grade) || 1,
          subject: body.subject || "Toán",
          volume: body.volume !== undefined && body.volume !== null && body.volume !== "" ? Number(body.volume) : null,
          title: body.title || `${body.subject} Lớp ${body.grade}`,
          editionYear: body.editionYear ? Number(body.editionYear) : 2023,
          publisher: body.publisher || "",
          pdfPath: pdfPath,
          pageCount: Number(body.pageCount) || 0,
          indexStatus: body.indexStatus || (pdfPath ? "uploaded" : "pending")
        });
        return sendJson(res, 201, { textbook: created });
      }
    } else {
      if (req.method === "GET") {
        const tb = db.getTextbook(id);
        if (!tb) return sendJson(res, 404, { error: "Không tìm thấy sách giáo khoa." });
        const pages = db.getTextbookPages(id);
        const lessons = db.getCatalogLessons(id);
        return sendJson(res, 200, { textbook: tb, pages, lessons });
      }
      if (req.method === "DELETE") {
        db.deleteTextbook(id);
        return sendJson(res, 200, { success: true });
      }
    }
  }

  // 10. Subject Templates (Mẫu giáo án theo môn)
  if (resource === "subject-templates") {
    if (!id) {
      if (req.method === "GET") {
        return sendJson(res, 200, { templates: db.listSubjectTemplates() });
      }
      if (req.method === "POST") {
        const body = req.body || {};
        let docxPath = body.docxPath || "";
        if (body.base64 && body.filename) {
          const buffer = Buffer.from(body.base64.replace(/^data:.*?;base64,/, ""), "base64");
          const safeFilename = `${Date.now()}_${path.basename(body.filename).replace(/[^a-zA-Z0-9._-]/g, "_")}`;
          docxPath = storage.getSubjectTemplatePath(body.subject || "general", safeFilename);
          fs.writeFileSync(docxPath, buffer);
        }
        const created = db.saveSubjectTemplate({
          subject: body.subject || "Toán",
          gradeScope: body.gradeScope || "Tiểu học",
          name: body.name || `Mẫu giáo án ${body.subject}`,
          docxPath: docxPath,
          isDefault: body.isDefault !== undefined ? (body.isDefault ? 1 : 0) : 1,
          analyzed: body.analyzed || {}
        });
        return sendJson(res, 201, { template: created });
      }
    } else {
      if (req.method === "GET") {
        const tpl = db.getSubjectTemplate(id);
        if (!tpl) return sendJson(res, 404, { error: "Không tìm thấy mẫu môn học." });
        return sendJson(res, 200, { template: tpl });
      }
      if (req.method === "DELETE") {
        db.deleteSubjectTemplate(id);
        return sendJson(res, 200, { success: true });
      }
    }
  }

  // 11. Teaching Schedules (Kế hoạch dạy học tuần)
  if (resource === "schedules") {
    if (!id) {
      if (req.method === "GET") {
        return sendJson(res, 200, { schedules: db.listSchedules() });
      }
      if (req.method === "POST") {
        const body = req.body || {};
        let rawFilename = body.filename || "";
        if (body.base64 && body.filename) {
          const buffer = Buffer.from(body.base64.replace(/^data:.*?;base64,/, ""), "base64");
          const safeFilename = `${Date.now()}_${path.basename(body.filename).replace(/[^a-zA-Z0-9._-]/g, "_")}`;
          const targetPath = storage.getSchedulePath(safeFilename);
          fs.writeFileSync(targetPath, buffer);
          rawFilename = body.filename;
        }
        const schedule = db.createSchedule({
          weekNumber: Number(body.weekNumber) || 1,
          startDate: body.startDate || "",
          endDate: body.endDate || "",
          rawFilename: rawFilename
        });

        if (Array.isArray(body.items)) {
          for (const it of body.items) {
            db.addScheduleItem(schedule.id, it);
          }
        }
        return sendJson(res, 201, { schedule: db.getSchedule(schedule.id) });
      }
    } else {
      if (!subResource) {
        if (req.method === "GET") {
          const sch = db.getSchedule(id);
          if (!sch) return sendJson(res, 404, { error: "Không tìm thấy kế hoạch tuần." });
          return sendJson(res, 200, { schedule: sch });
        }
        if (req.method === "DELETE") {
          db.deleteSchedule(id);
          return sendJson(res, 200, { success: true });
        }
      } else if (subResource === "items") {
        if (!subId) {
          if (req.method === "POST") {
            const itemId = db.addScheduleItem(id, req.body || {});
            return sendJson(res, 201, { itemId });
          }
        } else {
          if (req.method === "PATCH" || req.method === "PUT") {
            const updated = db.updateScheduleItem(subId, req.body || {});
            return sendJson(res, 200, { item: updated });
          }
        }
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

  return sendJson(res, 404, { error: "Không tìm thấy API yêu cầu." });
}

module.exports = { handleTeacherApi };
