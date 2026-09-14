"use strict";

const { DatabaseSync } = require("node:sqlite");
const { getTeacherStorage } = require("./storage");
const crypto = require("crypto");

class TeacherDatabase {
  constructor(dbPath) {
    const storage = getTeacherStorage();
    this.dbPath = dbPath || storage.paths.dbFile;
    this.db = new DatabaseSync(this.dbPath);
    this.initSchema();
  }

  initSchema() {
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS projects (
        id TEXT PRIMARY KEY,
        title TEXT NOT NULL,
        subject TEXT,
        grade TEXT,
        textbook TEXT,
        duration_minutes INTEGER DEFAULT 35,
        target_slides INTEGER DEFAULT 12,
        aspect_ratio TEXT DEFAULT '16:9',
        language TEXT DEFAULT 'vi',
        additional_goals TEXT,
        class_characteristics TEXT,
        template_id TEXT,
        revision INTEGER DEFAULT 1,
        data TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      CREATE TABLE IF NOT EXISTS sources (
        id TEXT PRIMARY KEY,
        project_id TEXT NOT NULL,
        filename TEXT NOT NULL,
        file_type TEXT NOT NULL,
        file_size INTEGER,
        total_pages INTEGER DEFAULT 0,
        local_path TEXT,
        created_at TEXT
      );

      CREATE TABLE IF NOT EXISTS source_pages (
        id TEXT PRIMARY KEY,
        source_id TEXT NOT NULL,
        project_id TEXT NOT NULL,
        page_number INTEGER NOT NULL,
        page_label TEXT,
        text_content TEXT,
        image_path TEXT,
        ocr_status TEXT DEFAULT 'done',
        needs_review INTEGER DEFAULT 0,
        selected_for_lesson INTEGER DEFAULT 1,
        created_at TEXT
      );

      CREATE VIRTUAL TABLE IF NOT EXISTS fts_source_pages USING fts5(
        page_id UNINDEXED,
        project_id UNINDEXED,
        page_number UNINDEXED,
        content
      );

      CREATE TABLE IF NOT EXISTS lesson_plans (
        id TEXT PRIMARY KEY,
        project_id TEXT NOT NULL,
        revision INTEGER DEFAULT 1,
        content_json TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      CREATE TABLE IF NOT EXISTS slide_decks (
        id TEXT PRIMARY KEY,
        project_id TEXT NOT NULL,
        revision INTEGER DEFAULT 1,
        content_json TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      CREATE TABLE IF NOT EXISTS jobs (
        id TEXT PRIMARY KEY,
        project_id TEXT,
        type TEXT NOT NULL,
        status TEXT NOT NULL,
        progress INTEGER DEFAULT 0,
        message TEXT,
        result_json TEXT,
        error TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      CREATE TABLE IF NOT EXISTS artifacts (
        id TEXT PRIMARY KEY,
        project_id TEXT NOT NULL,
        job_id TEXT,
        type TEXT NOT NULL,
        filename TEXT NOT NULL,
        local_path TEXT NOT NULL,
        revision INTEGER DEFAULT 1,
        created_at TEXT
      );

      CREATE TABLE IF NOT EXISTS templates (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        type TEXT NOT NULL,
        grade_level TEXT,
        file_path TEXT,
        mappings_json TEXT,
        created_at TEXT
      );
    `);

    // Mark any unfinished jobs as interrupted on server start
    this.db.exec(`
      UPDATE jobs 
      SET status = 'interrupted', message = 'Tác vụ bị gián đoạn do khởi động lại máy chủ.'
      WHERE status IN ('pending', 'running');
    `);
  }

  // --- Project CRUD ---
  createProject(attrs = {}) {
    const id = attrs.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const title = attrs.title || "Bài giảng mới";
    const duration = Number(attrs.duration_minutes) || (attrs.grade && attrs.grade.includes("Tiểu học") ? 35 : 45);
    const targetSlides = Number(attrs.target_slides) || (duration <= 35 ? 12 : 15);

    const stmt = this.db.prepare(`
      INSERT INTO projects (
        id, title, subject, grade, textbook, duration_minutes, target_slides, 
        aspect_ratio, language, additional_goals, class_characteristics, template_id, 
        revision, data, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 1, ?, ?, ?)
    `);

    const initialData = JSON.stringify(attrs.data || {});
    stmt.run(
      id, title, attrs.subject || "", attrs.grade || "Tiểu học", attrs.textbook || "",
      duration, targetSlides, attrs.aspect_ratio || "16:9", attrs.language || "vi",
      attrs.additional_goals || "", attrs.class_characteristics || "", attrs.template_id || "builtin-primary",
      initialData, now, now
    );

    return this.getProject(id);
  }

  getProject(id) {
    const stmt = this.db.prepare("SELECT * FROM projects WHERE id = ?");
    const row = stmt.get(id);
    if (!row) return null;
    return {
      ...row,
      data: row.data ? JSON.parse(row.data) : {}
    };
  }

  listProjects() {
    const stmt = this.db.prepare("SELECT * FROM projects ORDER BY updated_at DESC");
    const rows = stmt.all();
    return rows.map(r => ({
      ...r,
      data: r.data ? JSON.parse(r.data) : {}
    }));
  }

  updateProject(id, expectedRevision, updates) {
    const current = this.getProject(id);
    if (!current) throw new Error("Không tìm thấy bài giảng.");
    if (expectedRevision !== undefined && expectedRevision !== null && current.revision !== expectedRevision) {
      throw new Error(`Xung đột phiên bản: Dữ liệu hiện tại là phiên bản ${current.revision}, bạn đang lưu trên phiên bản ${expectedRevision}. Vui lòng tải lại.`);
    }

    const now = new Date().toISOString();
    const newRevision = current.revision + 1;
    const title = updates.title !== undefined ? updates.title : current.title;
    const subject = updates.subject !== undefined ? updates.subject : current.subject;
    const grade = updates.grade !== undefined ? updates.grade : current.grade;
    const textbook = updates.textbook !== undefined ? updates.textbook : current.textbook;
    const duration = updates.duration_minutes !== undefined ? updates.duration_minutes : current.duration_minutes;
    const targetSlides = updates.target_slides !== undefined ? updates.target_slides : current.target_slides;
    const templateId = updates.template_id !== undefined ? updates.template_id : current.template_id;
    const addGoals = updates.additional_goals !== undefined ? updates.additional_goals : current.additional_goals;
    const classChars = updates.class_characteristics !== undefined ? updates.class_characteristics : current.class_characteristics;
    const mergedData = JSON.stringify({ ...current.data, ...(updates.data || {}) });

    const stmt = this.db.prepare(`
      UPDATE projects SET
        title = ?, subject = ?, grade = ?, textbook = ?, duration_minutes = ?, target_slides = ?,
        template_id = ?, additional_goals = ?, class_characteristics = ?,
        revision = ?, data = ?, updated_at = ?
      WHERE id = ?
    `);

    stmt.run(title, subject, grade, textbook, duration, targetSlides, templateId, addGoals, classChars, newRevision, mergedData, now, id);
    return this.getProject(id);
  }

  deleteProject(id) {
    this.db.prepare("DELETE FROM projects WHERE id = ?").run(id);
    this.db.prepare("DELETE FROM sources WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM source_pages WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM fts_source_pages WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM lesson_plans WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM slide_decks WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM jobs WHERE project_id = ?").run(id);
    this.db.prepare("DELETE FROM artifacts WHERE project_id = ?").run(id);
    return true;
  }

  // --- Sources & Pages ---
  addSource(projectId, filename, fileType, fileSize, totalPages, localPath) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const stmt = this.db.prepare(`
      INSERT INTO sources (id, project_id, filename, file_type, file_size, total_pages, local_path, created_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `);
    stmt.run(id, projectId, filename, fileType, fileSize, totalPages, localPath, now);
    return id;
  }

  getSources(projectId) {
    return this.db.prepare("SELECT * FROM sources WHERE project_id = ? ORDER BY created_at ASC").all(projectId);
  }

  addSourcePage(sourceId, projectId, pageNumber, pageLabel, textContent, imagePath, ocrStatus = "done", needsReview = 0, selected = 1) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const stmt = this.db.prepare(`
      INSERT INTO source_pages (id, source_id, project_id, page_number, page_label, text_content, image_path, ocr_status, needs_review, selected_for_lesson, created_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    stmt.run(id, sourceId, projectId, pageNumber, pageLabel || `Trang ${pageNumber}`, textContent || "", imagePath || "", ocrStatus, needsReview ? 1 : 0, selected ? 1 : 0, now);

    if (textContent && textContent.trim()) {
      this.db.prepare(`
        INSERT INTO fts_source_pages (page_id, project_id, page_number, content)
        VALUES (?, ?, ?, ?)
      `).run(id, projectId, String(pageNumber), textContent);
    }
    return id;
  }

  getSourcePages(projectId, selectedOnly = false) {
    const query = selectedOnly 
      ? "SELECT * FROM source_pages WHERE project_id = ? AND selected_for_lesson = 1 ORDER BY page_number ASC"
      : "SELECT * FROM source_pages WHERE project_id = ? ORDER BY page_number ASC";
    return this.db.prepare(query).all(projectId);
  }

  setPageSelection(pageId, selected) {
    this.db.prepare("UPDATE source_pages SET selected_for_lesson = ? WHERE id = ?").run(selected ? 1 : 0, pageId);
  }

  searchPagesFts(projectId, queryText, limit = 10) {
    if (!queryText || !queryText.trim()) return [];
    try {
      const sanitized = queryText.replace(/['"*]/g, " ").trim().split(/\s+/).filter(Boolean).map(w => `"${w}"*`).join(" OR ");
      if (!sanitized) return [];
      const stmt = this.db.prepare(`
        SELECT sp.*, snippet(fts_source_pages, 3, '<b>', '</b>', '...', 20) AS match_snippet
        FROM fts_source_pages fts
        JOIN source_pages sp ON fts.page_id = sp.id
        WHERE fts.project_id = ? AND fts MATCH ?
        LIMIT ?
      `);
      return stmt.all(projectId, sanitized, limit);
    } catch (_) {
      // Fallback to LIKE
      return this.db.prepare(`
        SELECT * FROM source_pages 
        WHERE project_id = ? AND text_content LIKE ? 
        LIMIT ?
      `).all(projectId, `%${queryText.slice(0, 50)}%`, limit);
    }
  }

  // --- Lesson Plan & Slide Deck ---
  saveLessonPlan(projectId, revision, content) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const json = JSON.stringify(content);
    const existing = this.db.prepare("SELECT id FROM lesson_plans WHERE project_id = ?").get(projectId);
    if (existing) {
      this.db.prepare("UPDATE lesson_plans SET revision = ?, content_json = ?, updated_at = ? WHERE project_id = ?")
        .run(revision, json, now, projectId);
    } else {
      this.db.prepare("INSERT INTO lesson_plans (id, project_id, revision, content_json, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?)")
        .run(id, projectId, revision, json, now, now);
    }
  }

  getLessonPlan(projectId) {
    const row = this.db.prepare("SELECT * FROM lesson_plans WHERE project_id = ?").get(projectId);
    if (!row) return null;
    return {
      id: row.id,
      projectId: row.project_id,
      revision: row.revision,
      content: row.content_json ? JSON.parse(row.content_json) : null,
      updatedAt: row.updated_at
    };
  }

  saveSlideDeck(projectId, revision, content) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const json = JSON.stringify(content);
    const existing = this.db.prepare("SELECT id FROM slide_decks WHERE project_id = ?").get(projectId);
    if (existing) {
      this.db.prepare("UPDATE slide_decks SET revision = ?, content_json = ?, updated_at = ? WHERE project_id = ?")
        .run(revision, json, now, projectId);
    } else {
      this.db.prepare("INSERT INTO slide_decks (id, project_id, revision, content_json, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?)")
        .run(id, projectId, revision, json, now, now);
    }
  }

  getSlideDeck(projectId) {
    const row = this.db.prepare("SELECT * FROM slide_decks WHERE project_id = ?").get(projectId);
    if (!row) return null;
    return {
      id: row.id,
      projectId: row.project_id,
      revision: row.revision,
      content: row.content_json ? JSON.parse(row.content_json) : null,
      updatedAt: row.updated_at
    };
  }

  // --- Jobs ---
  createJob(projectId, type) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO jobs (id, project_id, type, status, progress, message, created_at, updated_at)
      VALUES (?, ?, ?, 'pending', 0, 'Đang chờ xử lý...', ?, ?)
    `).run(id, projectId, type, now, now);
    return this.getJob(id);
  }

  updateJob(id, updates = {}) {
    const current = this.getJob(id);
    if (!current) return null;
    const now = new Date().toISOString();
    const status = updates.status !== undefined ? updates.status : current.status;
    const progress = updates.progress !== undefined ? updates.progress : current.progress;
    const message = updates.message !== undefined ? updates.message : current.message;
    const resultJson = updates.result !== undefined ? JSON.stringify(updates.result) : current.result_json;
    const error = updates.error !== undefined ? updates.error : current.error;

    this.db.prepare(`
      UPDATE jobs SET status = ?, progress = ?, message = ?, result_json = ?, error = ?, updated_at = ?
      WHERE id = ?
    `).run(status, progress, message, resultJson, error, now, id);
    return this.getJob(id);
  }

  getJob(id) {
    const row = this.db.prepare("SELECT * FROM jobs WHERE id = ?").get(id);
    if (!row) return null;
    return {
      ...row,
      result: row.result_json ? JSON.parse(row.result_json) : null
    };
  }

  // --- Artifacts ---
  addArtifact(projectId, jobId, type, filename, localPath, revision = 1) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO artifacts (id, project_id, job_id, type, filename, local_path, revision, created_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(id, projectId, jobId, type, filename, localPath, revision, now);
    return id;
  }

  getArtifact(id) {
    return this.db.prepare("SELECT * FROM artifacts WHERE id = ?").get(id);
  }

  getArtifacts(projectId) {
    return this.db.prepare("SELECT * FROM artifacts WHERE project_id = ? ORDER BY created_at DESC").all(projectId);
  }

  // --- Templates ---
  saveTemplate(tpl = {}) {
    const id = tpl.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const name = tpl.name || "Mẫu giáo án tùy chỉnh";
    const type = tpl.type || "docx";
    const gradeLevel = tpl.grade_level || "";
    const filePath = tpl.file_path || "";
    const mappingsJson = typeof tpl.mappings_json === "string" 
      ? tpl.mappings_json 
      : JSON.stringify(tpl.mappings || {});
    const createdAt = tpl.created_at || now;

    this.db.prepare(`
      INSERT OR REPLACE INTO templates (id, name, type, grade_level, file_path, mappings_json, created_at)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(id, name, type, gradeLevel, filePath, mappingsJson, createdAt);

    return this.getTemplate(id);
  }

  getTemplate(id) {
    const row = this.db.prepare("SELECT * FROM templates WHERE id = ?").get(id);
    if (!row) return null;
    let mappings = {};
    try {
      if (row.mappings_json) mappings = JSON.parse(row.mappings_json);
    } catch (_) {}
    return { ...row, mappings };
  }

  listTemplates(type = "docx") {
    const rows = this.db.prepare("SELECT * FROM templates WHERE type = ? ORDER BY created_at DESC").all(type);
    return rows.map(r => {
      let mappings = {};
      try {
        if (r.mappings_json) mappings = JSON.parse(r.mappings_json);
      } catch (_) {}
      return { ...r, mappings };
    });
  }

  deleteTemplate(id) {
    this.db.prepare("DELETE FROM templates WHERE id = ?").run(id);
    return true;
  }
}

let defaultDb = null;
function getTeacherDatabase() {
  if (!defaultDb) {
    defaultDb = new TeacherDatabase();
  }
  return defaultDb;
}

module.exports = { TeacherDatabase, getTeacherDatabase };
