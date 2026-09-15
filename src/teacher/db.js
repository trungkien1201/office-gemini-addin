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

      -- Bảng Quản lý Bộ sách giáo khoa
      CREATE TABLE IF NOT EXISTS book_series (
        id TEXT PRIMARY KEY,
        name TEXT NOT NULL,
        slug TEXT UNIQUE NOT NULL,
        publisher TEXT,
        active INTEGER DEFAULT 1,
        created_at TEXT,
        updated_at TEXT
      );

      -- Bảng Sách giáo khoa
      CREATE TABLE IF NOT EXISTS textbooks (
        id TEXT PRIMARY KEY,
        book_series_id TEXT NOT NULL,
        grade INTEGER NOT NULL,
        subject TEXT NOT NULL,
        volume INTEGER,
        title TEXT NOT NULL,
        edition_year INTEGER,
        publisher TEXT,
        pdf_path TEXT NOT NULL,
        file_hash TEXT,
        page_count INTEGER DEFAULT 0,
        index_status TEXT DEFAULT 'pending',
        uploaded_at TEXT,
        FOREIGN KEY(book_series_id) REFERENCES book_series(id)
      );

      -- Bảng Trang Sách giáo khoa
      CREATE TABLE IF NOT EXISTS textbook_pages (
        id TEXT PRIMARY KEY,
        textbook_id TEXT NOT NULL,
        page_number INTEGER NOT NULL,
        printed_page_number INTEGER,
        text_content TEXT,
        image_path TEXT,
        searchable_text TEXT,
        metadata_json TEXT,
        indexed_at TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id)
      );

      CREATE VIRTUAL TABLE IF NOT EXISTS fts_textbook_pages USING fts5(
        page_id UNINDEXED,
        textbook_id UNINDEXED,
        page_number UNINDEXED,
        content
      );

      -- Bảng Mục lục bài học SGK
      CREATE TABLE IF NOT EXISTS lesson_catalog (
        id TEXT PRIMARY KEY,
        textbook_id TEXT NOT NULL,
        lesson_number INTEGER,
        title TEXT NOT NULL,
        normalized_title TEXT NOT NULL,
        period_label TEXT,
        start_page INTEGER NOT NULL,
        end_page INTEGER NOT NULL,
        keywords TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id)
      );

      -- Bảng Hồ sơ giảng dạy mặc định
      CREATE TABLE IF NOT EXISTS teaching_profiles (
        id TEXT PRIMARY KEY,
        default_grade INTEGER DEFAULT 3,
        default_book_series_id TEXT,
        subject_overrides_json TEXT,
        updated_at TEXT
      );

      -- Bảng Mẫu giáo án Word theo môn
      CREATE TABLE IF NOT EXISTS subject_templates (
        id TEXT PRIMARY KEY,
        subject TEXT NOT NULL,
        grade_scope TEXT,
        name TEXT NOT NULL,
        docx_path TEXT NOT NULL,
        is_default INTEGER DEFAULT 1,
        analyzed_json TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      -- Bảng Giáo án tham chiếu phong cách viết
      CREATE TABLE IF NOT EXISTS reference_lesson_plans (
        id TEXT PRIMARY KEY,
        subject TEXT NOT NULL,
        grade INTEGER NOT NULL,
        book_series_id TEXT,
        docx_path TEXT NOT NULL,
        parsed_content_json TEXT,
        teaching_style_profile_json TEXT,
        created_at TEXT
      );

      -- Bảng Kế hoạch dạy học tuần
      CREATE TABLE IF NOT EXISTS teaching_schedules (
        id TEXT PRIMARY KEY,
        week_number INTEGER,
        start_date TEXT,
        end_date TEXT,
        raw_filename TEXT,
        created_at TEXT,
        updated_at TEXT
      );

      -- Bảng Chi tiết từng tiết dạy trong tuần
      CREATE TABLE IF NOT EXISTS teaching_schedule_items (
        id TEXT PRIMARY KEY,
        schedule_id TEXT NOT NULL,
        date TEXT,
        day_of_week TEXT,
        period_number INTEGER,
        subject TEXT NOT NULL,
        lesson_title TEXT NOT NULL,
        lesson_part TEXT,
        adjustment TEXT,
        teacher_type TEXT DEFAULT 'homeroom',
        should_generate INTEGER DEFAULT 1,
        matched_lesson_id TEXT,
        match_confidence REAL DEFAULT 0,
        status TEXT DEFAULT 'pending',
        created_at TEXT,
        FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id)
      );

      -- Bảng Giáo án AI đã sinh
      CREATE TABLE IF NOT EXISTS generated_lesson_plans (
        id TEXT PRIMARY KEY,
        schedule_item_id TEXT,
        subject TEXT NOT NULL,
        grade INTEGER NOT NULL,
        book_series_id TEXT,
        lesson_title TEXT NOT NULL,
        lesson_part TEXT,
        plan_json TEXT NOT NULL,
        qa_status TEXT DEFAULT 'pending',
        qa_warnings_json TEXT,
        docx_artifact_path TEXT,
        created_at TEXT,
        updated_at TEXT
      );
    `);

    // Seed 3 bộ sách mặc định
    try {
      const seriesCount = this.db.prepare("SELECT COUNT(*) as count FROM book_series").get().count;
      if (seriesCount === 0) {
        const now = new Date().toISOString();
        const insertSeries = this.db.prepare(`
          INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at)
          VALUES (?, ?, ?, ?, 1, ?, ?)
        `);
        insertSeries.run("ket-noi-tri-thuc", "Kết nối tri thức với cuộc sống", "ket-noi-tri-thuc", "NXB Giáo dục Việt Nam", now, now);
        insertSeries.run("canh-dieu", "Cánh Diều", "canh-dieu", "NXB Đại học Sư phạm", now, now);
        insertSeries.run("chan-troi-sang-tao", "Chân trời sáng tạo", "chan-troi-sang-tao", "NXB Giáo dục Việt Nam", now, now);
      }
    } catch (_) {}

    // Seed hồ sơ giảng dạy mặc định
    try {
      const profileCount = this.db.prepare("SELECT COUNT(*) as count FROM teaching_profiles").get().count;
      if (profileCount === 0) {
        const now = new Date().toISOString();
        this.db.prepare(`
          INSERT INTO teaching_profiles (id, default_grade, default_book_series_id, subject_overrides_json, updated_at)
          VALUES ('default_profile', 3, 'ket-noi-tri-thuc', '{}', ?)
        `).run(now);
      }
    } catch (_) {}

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

  // --- Book Series CRUD ---
  listBookSeries() {
    return this.db.prepare("SELECT * FROM book_series WHERE active = 1 ORDER BY created_at ASC").all();
  }

  getBookSeries(idOrSlug) {
    return this.db.prepare("SELECT * FROM book_series WHERE id = ? OR slug = ?").get(idOrSlug, idOrSlug);
  }

  createBookSeries(data = {}) {
    const id = data.id || data.slug || crypto.randomUUID();
    const slug = data.slug || id;
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(id, data.name || "Bộ sách mới", slug, data.publisher || "", data.active !== undefined ? (data.active ? 1 : 0) : 1, now, now);
    return this.getBookSeries(id);
  }

  updateBookSeries(id, data = {}) {
    const current = this.getBookSeries(id);
    if (!current) throw new Error("Không tìm thấy bộ sách.");
    const now = new Date().toISOString();
    const name = data.name !== undefined ? data.name : current.name;
    const slug = data.slug !== undefined ? data.slug : current.slug;
    const publisher = data.publisher !== undefined ? data.publisher : current.publisher;
    const active = data.active !== undefined ? (data.active ? 1 : 0) : current.active;

    this.db.prepare(`
      UPDATE book_series SET name = ?, slug = ?, publisher = ?, active = ?, updated_at = ?
      WHERE id = ?
    `).run(name, slug, publisher, active, now, id);
    return this.getBookSeries(id);
  }

  deleteBookSeries(id) {
    this.db.prepare("DELETE FROM book_series WHERE id = ?").run(id);
    return true;
  }

  // --- Textbook CRUD ---
  createTextbook(attrs = {}) {
    const id = attrs.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const stmt = this.db.prepare(`
      INSERT INTO textbooks (
        id, book_series_id, grade, subject, volume, title, edition_year,
        publisher, pdf_path, file_hash, page_count, index_status, uploaded_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    stmt.run(
      id,
      attrs.book_series_id || attrs.bookSeriesId,
      Number(attrs.grade) || 1,
      attrs.subject,
      attrs.volume !== undefined && attrs.volume !== null ? Number(attrs.volume) : null,
      attrs.title || `${attrs.subject} Lớp ${attrs.grade}`,
      attrs.edition_year ? Number(attrs.edition_year) : null,
      attrs.publisher || "",
      attrs.pdf_path || attrs.pdfPath || "",
      attrs.file_hash || attrs.fileHash || "",
      Number(attrs.page_count || attrs.pageCount) || 0,
      attrs.index_status || attrs.indexStatus || "pending",
      now
    );
    return this.getTextbook(id);
  }

  getTextbook(id) {
    return this.db.prepare("SELECT * FROM textbooks WHERE id = ?").get(id);
  }

  listTextbooks(filter = {}) {
    let sql = "SELECT t.*, b.name as book_series_name FROM textbooks t LEFT JOIN book_series b ON t.book_series_id = b.id WHERE 1=1";
    const params = [];
    if (filter.book_series_id || filter.bookSeriesId) {
      sql += " AND t.book_series_id = ?";
      params.push(filter.book_series_id || filter.bookSeriesId);
    }
    if (filter.grade !== undefined && filter.grade !== null && filter.grade !== "") {
      sql += " AND t.grade = ?";
      params.push(Number(filter.grade));
    }
    if (filter.subject) {
      sql += " AND t.subject = ?";
      params.push(filter.subject);
    }
    if (filter.volume !== undefined && filter.volume !== null && filter.volume !== "") {
      sql += " AND t.volume = ?";
      params.push(Number(filter.volume));
    }
    sql += " ORDER BY t.grade ASC, t.subject ASC, t.volume ASC";
    return this.db.prepare(sql).all(...params);
  }

  updateTextbook(id, updates = {}) {
    const current = this.getTextbook(id);
    if (!current) throw new Error("Không tìm thấy sách giáo khoa.");
    const title = updates.title !== undefined ? updates.title : current.title;
    const pageCount = updates.page_count !== undefined ? Number(updates.page_count) : (updates.pageCount !== undefined ? Number(updates.pageCount) : current.page_count);
    const indexStatus = updates.index_status !== undefined ? updates.index_status : (updates.indexStatus !== undefined ? updates.indexStatus : current.index_status);
    const pdfPath = updates.pdf_path !== undefined ? updates.pdf_path : (updates.pdfPath !== undefined ? updates.pdfPath : current.pdf_path);

    this.db.prepare(`
      UPDATE textbooks SET title = ?, page_count = ?, index_status = ?, pdf_path = ?
      WHERE id = ?
    `).run(title, pageCount, indexStatus, pdfPath, id);
    return this.getTextbook(id);
  }

  deleteTextbook(id) {
    this.db.prepare("DELETE FROM textbooks WHERE id = ?").run(id);
    this.deleteTextbookPages(id);
    this.deleteCatalogLessons(id);
    return true;
  }

  // --- Textbook Pages & FTS ---
  addTextbookPage(textbookId, pageNumber, printedPageNumber, textContent, imagePath, metadata = {}) {
    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const metaJson = JSON.stringify(metadata || {});
    this.db.prepare(`
      INSERT INTO textbook_pages (
        id, textbook_id, page_number, printed_page_number, text_content,
        image_path, searchable_text, metadata_json, indexed_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, textbookId, pageNumber,
      printedPageNumber !== undefined && printedPageNumber !== null ? Number(printedPageNumber) : pageNumber,
      textContent || "", imagePath || "", textContent || "", metaJson, now
    );

    if (textContent && textContent.trim()) {
      this.db.prepare(`
        INSERT INTO fts_textbook_pages (page_id, textbook_id, page_number, content)
        VALUES (?, ?, ?, ?)
      `).run(id, String(textbookId), String(pageNumber), textContent);
    }
    return id;
  }

  getTextbookPages(textbookId, startPage, endPage) {
    if (startPage !== undefined && endPage !== undefined) {
      return this.db.prepare(`
        SELECT * FROM textbook_pages
        WHERE textbook_id = ? AND page_number >= ? AND page_number <= ?
        ORDER BY page_number ASC
      `).all(textbookId, Number(startPage), Number(endPage));
    }
    return this.db.prepare(`
      SELECT * FROM textbook_pages WHERE textbook_id = ? ORDER BY page_number ASC
    `).all(textbookId);
  }

  searchTextbookPagesFts(textbookId, queryText, limit = 10) {
    if (!queryText || !queryText.trim()) return [];
    try {
      const sanitized = queryText.replace(/['"*]/g, " ").trim().split(/\s+/).filter(Boolean).map(w => `"${w}"*`).join(" OR ");
      if (!sanitized) return [];
      const stmt = this.db.prepare(`
        SELECT tp.*, snippet(fts_textbook_pages, 3, '<b>', '</b>', '...', 20) AS match_snippet
        FROM fts_textbook_pages fts
        JOIN textbook_pages tp ON fts.page_id = tp.id
        WHERE fts.textbook_id = ? AND fts MATCH ?
        LIMIT ?
      `);
      return stmt.all(String(textbookId), sanitized, limit);
    } catch (_) {
      return this.db.prepare(`
        SELECT * FROM textbook_pages
        WHERE textbook_id = ? AND text_content LIKE ?
        LIMIT ?
      `).all(textbookId, `%${queryText.slice(0, 50)}%`, limit);
    }
  }

  deleteTextbookPages(textbookId) {
    this.db.prepare("DELETE FROM textbook_pages WHERE textbook_id = ?").run(textbookId);
    try {
      this.db.prepare("DELETE FROM fts_textbook_pages WHERE textbook_id = ?").run(String(textbookId));
    } catch (_) {}
    return true;
  }

  // --- Lesson Catalog ---
  addCatalogLesson(data = {}) {
    const id = data.id || crypto.randomUUID();
    const normalizedTitle = data.normalized_title || data.normalizedTitle || (data.title ? data.title.toLowerCase().trim() : "");
    const lessonNumber = data.lesson_number !== undefined ? Number(data.lesson_number) : (data.lessonNumber !== undefined ? Number(data.lessonNumber) : null);
    const periodLabel = data.period_label || data.periodLabel || "";
    const startPage = Number(data.start_page || data.startPage) || 1;
    const endPage = Number(data.end_page || data.endPage) || 1;
    const textbookId = data.textbook_id || data.textbookId;

    const stmt = this.db.prepare(`
      INSERT INTO lesson_catalog (
        id, textbook_id, lesson_number, title, normalized_title, period_label, start_page, end_page, keywords
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    stmt.run(
      id,
      textbookId,
      lessonNumber,
      data.title,
      normalizedTitle,
      periodLabel,
      startPage,
      endPage,
      data.keywords || ""
    );
    return id;
  }

  getCatalogLessons(textbookId) {
    return this.db.prepare("SELECT * FROM lesson_catalog WHERE textbook_id = ? ORDER BY start_page ASC").all(textbookId);
  }

  findCatalogLessons(query = {}) {
    let sql = `
      SELECT lc.*, tb.subject, tb.grade, tb.volume, bs.name as book_series_name, bs.id as book_series_id
      FROM lesson_catalog lc
      JOIN textbooks tb ON lc.textbook_id = tb.id
      JOIN book_series bs ON tb.book_series_id = bs.id
      WHERE 1=1
    `;
    const params = [];
    if (query.book_series_id || query.bookSeriesId) {
      sql += " AND (bs.id = ? OR bs.slug = ?)";
      const bId = query.book_series_id || query.bookSeriesId;
      params.push(bId, bId);
    }
    if (query.grade !== undefined && query.grade !== null && query.grade !== "") {
      sql += " AND tb.grade = ?";
      params.push(Number(query.grade));
    }
    if (query.subject) {
      sql += " AND (tb.subject LIKE ? OR ? LIKE '%' || tb.subject || '%')";
      params.push(`%${query.subject}%`, query.subject);
    }
    if (query.normalized_title || query.normalizedTitle) {
      sql += " AND (lc.normalized_title LIKE ? OR lc.title LIKE ?)";
      const t = `%${query.normalized_title || query.normalizedTitle}%`;
      params.push(t, t);
    }
    sql += " ORDER BY lc.start_page ASC";
    return this.db.prepare(sql).all(...params);
  }

  deleteCatalogLessons(textbookId) {
    this.db.prepare("DELETE FROM lesson_catalog WHERE textbook_id = ?").run(textbookId);
    return true;
  }

  // --- Teaching Profile ---
  getTeachingProfile() {
    const row = this.db.prepare("SELECT * FROM teaching_profiles WHERE id = 'default_profile'").get();
    if (!row) {
      return { default_grade: 3, default_book_series_id: "ket-noi-tri-thuc", subject_overrides: {} };
    }
    let overrides = {};
    try {
      if (row.subject_overrides_json) overrides = JSON.parse(row.subject_overrides_json);
    } catch (_) {}
    return {
      id: row.id,
      defaultGrade: row.default_grade,
      defaultBookSeriesId: row.default_book_series_id,
      subjectOverrides: overrides,
      updatedAt: row.updated_at
    };
  }

  updateTeachingProfile(data = {}) {
    const now = new Date().toISOString();
    const current = this.getTeachingProfile();
    const grade = data.defaultGrade !== undefined ? Number(data.defaultGrade) : (data.default_grade !== undefined ? Number(data.default_grade) : current.defaultGrade);
    const seriesId = data.defaultBookSeriesId || data.default_book_series_id || current.defaultBookSeriesId;
    const overrides = data.subjectOverrides || data.subject_overrides || current.subjectOverrides;
    const overridesJson = JSON.stringify(overrides);

    this.db.prepare(`
      INSERT OR REPLACE INTO teaching_profiles (id, default_grade, default_book_series_id, subject_overrides_json, updated_at)
      VALUES ('default_profile', ?, ?, ?, ?)
    `).run(grade, seriesId, overridesJson, now);
    return this.getTeachingProfile();
  }

  // --- Subject Templates ---
  saveSubjectTemplate(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const analyzedJson = typeof data.analyzed === "object" ? JSON.stringify(data.analyzed) : (data.analyzed_json || "{}");
    this.db.prepare(`
      INSERT OR REPLACE INTO subject_templates (
        id, subject, grade_scope, name, docx_path, is_default, analyzed_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, data.subject, data.grade_scope || data.gradeScope || "", data.name || `Mẫu Word môn ${data.subject}`,
      data.docx_path || data.docxPath || "", data.is_default !== undefined ? (data.is_default ? 1 : 0) : 1,
      analyzedJson, data.created_at || now, now
    );
    return this.getSubjectTemplate(id);
  }

  getSubjectTemplate(id) {
    const row = this.db.prepare("SELECT * FROM subject_templates WHERE id = ?").get(id);
    if (!row) return null;
    let analyzed = {};
    try {
      if (row.analyzed_json) analyzed = JSON.parse(row.analyzed_json);
    } catch (_) {}
    return { ...row, analyzed };
  }

  getSubjectTemplateBySubject(subject, grade) {
    const rows = this.db.prepare("SELECT * FROM subject_templates WHERE subject = ? ORDER BY is_default DESC, updated_at DESC").all(subject);
    if (rows.length === 0) {
      // Fallback: search general
      const general = this.db.prepare("SELECT * FROM subject_templates WHERE subject LIKE '%chung%' OR subject = 'general' LIMIT 1").get();
      if (general) {
        let analyzed = {};
        try { if (general.analyzed_json) analyzed = JSON.parse(general.analyzed_json); } catch (_) {}
        return { ...general, analyzed };
      }
      return null;
    }
    let analyzed = {};
    try { if (rows[0].analyzed_json) analyzed = JSON.parse(rows[0].analyzed_json); } catch (_) {}
    return { ...rows[0], analyzed };
  }

  listSubjectTemplates() {
    const rows = this.db.prepare("SELECT * FROM subject_templates ORDER BY subject ASC, created_at DESC").all();
    return rows.map(r => {
      let analyzed = {};
      try { if (r.analyzed_json) analyzed = JSON.parse(r.analyzed_json); } catch (_) {}
      return { ...r, analyzed };
    });
  }

  deleteSubjectTemplate(id) {
    this.db.prepare("DELETE FROM subject_templates WHERE id = ?").run(id);
    return true;
  }

  // --- Reference Lesson Plans ---
  saveReferenceLessonPlan(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const parsedObj = data.parsed_content || data.parsedContent;
    const parsedJson = typeof parsedObj === "object" ? JSON.stringify(parsedObj) : (data.parsed_content_json || "{}");
    const styleObj = data.teaching_style_profile || data.teachingStyleProfile;
    const styleJson = typeof styleObj === "object" ? JSON.stringify(styleObj) : (data.teaching_style_profile_json || "{}");

    this.db.prepare(`
      INSERT INTO reference_lesson_plans (
        id, subject, grade, book_series_id, docx_path, parsed_content_json, teaching_style_profile_json, created_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, data.subject, Number(data.grade) || 1, data.book_series_id || data.bookSeriesId || "",
      data.docx_path || data.docxPath || "",
      parsedJson,
      styleJson,
      now
    );
    return id;
  }

  getReferenceLessonPlans(subject, grade) {
    let sql = "SELECT * FROM reference_lesson_plans WHERE subject = ?";
    const params = [subject];
    if (grade !== undefined && grade !== null) {
      sql += " AND grade = ?";
      params.push(Number(grade));
    }
    const rows = this.db.prepare(sql).all(...params);
    return rows.map(r => {
      let parsed = {};
      let style = {};
      try { if (r.parsed_content_json) parsed = JSON.parse(r.parsed_content_json); } catch (_) {}
      try { if (r.teaching_style_profile_json) style = JSON.parse(r.teaching_style_profile_json); } catch (_) {}
      return { ...r, parsedContent: parsed, teachingStyleProfile: style };
    });
  }

  deleteReferenceLessonPlan(id) {
    this.db.prepare("DELETE FROM reference_lesson_plans WHERE id = ?").run(id);
    return true;
  }

  // --- Teaching Schedules & Items ---
  createSchedule(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO teaching_schedules (id, week_number, start_date, end_date, raw_filename, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(
      id,
      data.week_number !== undefined ? Number(data.week_number) : (data.weekNumber !== undefined ? Number(data.weekNumber) : 1),
      data.start_date || data.startDate || "",
      data.end_date || data.endDate || "",
      data.raw_filename || data.rawFilename || "",
      now, now
    );
    return this.getSchedule(id);
  }

  getSchedule(id) {
    const row = this.db.prepare("SELECT * FROM teaching_schedules WHERE id = ?").get(id);
    if (!row) return null;
    const items = this.getScheduleItems(id);
    return { ...row, items };
  }

  listSchedules() {
    return this.db.prepare("SELECT * FROM teaching_schedules ORDER BY created_at DESC").all();
  }

  deleteSchedule(id) {
    this.db.prepare("DELETE FROM teaching_schedule_items WHERE schedule_id = ?").run(id);
    this.db.prepare("DELETE FROM teaching_schedules WHERE id = ?").run(id);
    return true;
  }

  addScheduleItem(scheduleId, item = {}) {
    const id = item.id || crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO teaching_schedule_items (
        id, schedule_id, date, day_of_week, period_number, subject, lesson_title,
        lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id,
        match_confidence, status, created_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, scheduleId, item.date || "", item.day_of_week || item.dayOfWeek || "",
      item.period_number !== undefined ? Number(item.period_number) : (item.periodNumber !== undefined ? Number(item.periodNumber) : 1),
      item.subject || "", item.lesson_title || item.lessonTitle || "",
      item.lesson_part || item.lessonPart || "", item.adjustment || "",
      item.teacher_type || item.teacherType || "homeroom",
      item.should_generate !== undefined ? (item.should_generate ? 1 : 0) : (item.shouldGenerate !== undefined ? (item.shouldGenerate ? 1 : 0) : 1),
      item.matched_lesson_id || item.matchedLessonId || null,
      item.match_confidence !== undefined ? Number(item.match_confidence) : (item.matchConfidence !== undefined ? Number(item.matchConfidence) : 0),
      item.status || "pending", now
    );
    return id;
  }

  updateScheduleItem(itemId, updates = {}) {
    const current = this.db.prepare("SELECT * FROM teaching_schedule_items WHERE id = ?").get(itemId);
    if (!current) throw new Error("Không tìm thấy mục kế hoạch.");
    const subject = updates.subject !== undefined ? updates.subject : current.subject;
    const lessonTitle = updates.lesson_title !== undefined ? updates.lesson_title : (updates.lessonTitle !== undefined ? updates.lessonTitle : current.lesson_title);
    const lessonPart = updates.lesson_part !== undefined ? updates.lesson_part : (updates.lessonPart !== undefined ? updates.lessonPart : current.lesson_part);
    const shouldGen = updates.should_generate !== undefined ? (updates.should_generate ? 1 : 0) : (updates.shouldGenerate !== undefined ? (updates.shouldGenerate ? 1 : 0) : current.should_generate);
    const matchedLessonId = updates.matched_lesson_id !== undefined ? updates.matched_lesson_id : (updates.matchedLessonId !== undefined ? updates.matchedLessonId : current.matched_lesson_id);
    const matchConfidence = updates.match_confidence !== undefined ? Number(updates.match_confidence) : (updates.matchConfidence !== undefined ? Number(updates.matchConfidence) : current.match_confidence);
    const status = updates.status !== undefined ? updates.status : current.status;

    this.db.prepare(`
      UPDATE teaching_schedule_items SET
        subject = ?, lesson_title = ?, lesson_part = ?, should_generate = ?,
        matched_lesson_id = ?, match_confidence = ?, status = ?
      WHERE id = ?
    `).run(subject, lessonTitle, lessonPart, shouldGen, matchedLessonId, matchConfidence, status, itemId);

    return this.db.prepare("SELECT * FROM teaching_schedule_items WHERE id = ?").get(itemId);
  }

  getScheduleItems(scheduleId) {
    return this.db.prepare("SELECT * FROM teaching_schedule_items WHERE schedule_id = ? ORDER BY rowid ASC").all(scheduleId);
  }

  // --- Generated Lesson Plans ---
  saveGeneratedLessonPlan(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const planJson = typeof data.plan === "object" ? JSON.stringify(data.plan) : (data.plan_json || "{}");
    const warningsJson = typeof data.qa_warnings === "object" ? JSON.stringify(data.qa_warnings) : (data.qa_warnings_json || "[]");

    this.db.prepare(`
      INSERT OR REPLACE INTO generated_lesson_plans (
        id, schedule_item_id, subject, grade, book_series_id, lesson_title,
        lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, data.schedule_item_id || data.scheduleItemId || null,
      data.subject, Number(data.grade) || 1, data.book_series_id || data.bookSeriesId || "",
      data.lesson_title || data.lessonTitle, data.lesson_part || data.lessonPart || "",
      planJson, data.qa_status || data.qaStatus || "pass", warningsJson,
      data.docx_artifact_path || data.docxArtifactPath || "",
      data.created_at || now, now
    );
    return id;
  }

  getGeneratedLessonPlan(id) {
    const row = this.db.prepare("SELECT * FROM generated_lesson_plans WHERE id = ?").get(id);
    if (!row) return null;
    let plan = {};
    let qaWarnings = [];
    try { if (row.plan_json) plan = JSON.parse(row.plan_json); } catch (_) {}
    try { if (row.qa_warnings_json) qaWarnings = JSON.parse(row.qa_warnings_json); } catch (_) {}
    return { ...row, plan, qaWarnings };
  }

  getGeneratedLessonPlansBySchedule(scheduleId) {
    const rows = this.db.prepare(`
      SELECT glp.* FROM generated_lesson_plans glp
      JOIN teaching_schedule_items tsi ON glp.schedule_item_id = tsi.id
      WHERE tsi.schedule_id = ?
      ORDER BY glp.created_at ASC
    `).all(scheduleId);
    return rows.map(r => {
      let plan = {};
      let qaWarnings = [];
      try { if (r.plan_json) plan = JSON.parse(r.plan_json); } catch (_) {}
      try { if (r.qa_warnings_json) qaWarnings = JSON.parse(r.qa_warnings_json); } catch (_) {}
      return { ...r, plan, qaWarnings };
    });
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
