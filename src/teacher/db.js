"use strict";

const fs = require("fs");
const path = require("path");
const { DatabaseSync } = require("node:sqlite");
const { getTeacherStorage } = require("./storage");
const crypto = require("crypto");
const {
  normalizePeriodLabel,
  normalizeLessonTitle,
  templateAppliesToGrade,
  getTemplateGradeSpecificity,
  getTemplateResolutionType,
  normalizeSubjectName,
  isReinforcementSubject,
  slugifyVietnamese,
  isValidSlug,
  isPathInside
} = require("./utils");
const { createTeachingProfileV2, migrateTeachingProfileV1ToV2 } = require("./profile/teachingProfileV2");

const DB_SCHEMA_VERSION = 11;

function formatPageUnderstandingRow(row) {
  if (!row) return row;
  let understanding = {};
  if (row.understanding_json) {
    try {
      understanding = typeof row.understanding_json === "string" ? JSON.parse(row.understanding_json) : row.understanding_json;
    } catch (_) {
      understanding = {};
    }
  }
  row.understanding = understanding;
  row.has_visual_elements = Boolean(row.has_visual_elements);
  row.textbook_index_revision = row.textbook_index_revision !== undefined ? Number(row.textbook_index_revision) : 0;
  return row;
}

function formatTextbookPageRow(row) {
  if (!row) return row;
  let meta = {};
  if (row.metadata_json) {
    try {
      meta = typeof row.metadata_json === "string" ? JSON.parse(row.metadata_json) : row.metadata_json;
    } catch (_) {
      meta = {};
    }
  }
  if (row.raw_text === undefined) {
    row.raw_text = row.text_content !== undefined ? row.text_content : "";
  }
  if (row.extraction_method === undefined) {
    row.extraction_method = meta.extractionMethod || (row.image_path ? "ocr" : "pdfjs");
  }
  if (row.ocr_applied === undefined) {
    row.ocr_applied = (row.extraction_method === "ocr" || Boolean(meta.ocrConfidence));
  }
  if (row.needs_review === undefined) {
    row.needs_review = meta.needsReview !== undefined ? (meta.needsReview ? 1 : 0) : 0;
  }
  return row;
}

class TeacherDatabase {
  constructor(dbPath, options = {}) {
    const storage = (options && options.storage) || getTeacherStorage();
    this.storage = storage;
    this.dbPath = dbPath || storage.paths.dbFile;
    this.db = new DatabaseSync(this.dbPath);
    // Bật foreign keys cho mọi kết nối
    this.db.exec("PRAGMA foreign_keys = ON;");
    this.runMigrations();
  }

  runMigrations() {
    let currentVersion = 0;
    try {
      const verRow = this.db.prepare("PRAGMA user_version").get();
      currentVersion = verRow ? (verRow.user_version || 0) : 0;
    } catch (_) {
      currentVersion = 0;
    }

    if (currentVersion < 1) {
      this.executeAtomicMigration(1, () => {
        this.migration_0_to_1();
      });
      currentVersion = 1;
    }

    if (currentVersion < 2) {
      this.executeAtomicMigration(2, () => {
        this.migration_1_to_2();
      });
      currentVersion = 2;
    }

    if (currentVersion < 3) {
      this.executeAtomicMigration(3, () => {
        this.migration_2_to_3();
      });
      currentVersion = 3;
    }

    if (currentVersion < 4) {
      this.executeAtomicMigration(4, () => {
        this.migration_3_to_4();
      });
      currentVersion = 4;
    }

    if (currentVersion < 5) {
      this.executeAtomicMigration(5, () => {
        this.migration_4_to_5();
      });
      currentVersion = 5;
    }

    if (currentVersion < 6) {
      this.executeAtomicMigration(6, () => {
        this.migration_5_to_6();
      });
      currentVersion = 6;
    }

    if (currentVersion < 7) {
      this.executeAtomicMigration(7, () => {
        this.migration_6_to_7();
      });
      currentVersion = 7;
    }

    if (currentVersion < 8) {
      this.executeAtomicMigration(8, () => {
        this.migration_7_to_8();
      });
      currentVersion = 8;
    }

    if (currentVersion < 9) {
      this.executeAtomicMigration(9, () => {
        this.migration_8_to_9();
      });
      currentVersion = 9;
    }

    if (currentVersion < 10) {
      this.executeAtomicMigration(10, () => {
        this.migration_9_to_10();
      });
      currentVersion = 10;
    }

    if (currentVersion < 11) {
      this.executeAtomicMigration(11, () => {
        this.migration_10_to_11();
      });
      currentVersion = 11;
    }

    // Safe forward-compatible column check for existing v11 databases
    try {
      const wriCols = this.getTableColumns("week_run_items");
      if (wriCols.length > 0 && !wriCols.includes("metadata_json")) {
        this.db.exec("ALTER TABLE week_run_items ADD COLUMN metadata_json TEXT;");
      }
    } catch (_) {}
  }

  executeAtomicMigration(targetVersion, migrationFn) {
    // Tạm thời tắt FK trong quá trình migration cấu trúc bảng để cho phép rebuild
    this.db.exec("PRAGMA foreign_keys = OFF;");
    this.db.exec("BEGIN IMMEDIATE;");
    try {
      migrationFn();

      // Kiểm tra tính toàn vẹn foreign key TRƯỚC KHI COMMIT
      const violations = this.db.prepare("PRAGMA foreign_key_check;").all();
      if (violations.length > 0) {
        throw new Error(`Vi phạm foreign key sau migration lên v${targetVersion}: ${JSON.stringify(violations)}`);
      }

      this.db.exec(`PRAGMA user_version = ${targetVersion};`);
      this.db.exec("COMMIT;");
    } catch (err) {
      try { this.db.exec("ROLLBACK;"); } catch (_) {}
      throw err;
    } finally {
      this.db.exec("PRAGMA foreign_keys = ON;");
    }
  }

  migration_0_to_1() {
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
        index_error TEXT,
        index_started_at TEXT,
        index_completed_at TEXT,
        indexer_version TEXT,
        index_revision INTEGER DEFAULT 0,
        FOREIGN KEY(book_series_id) REFERENCES book_series(id) ON DELETE CASCADE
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
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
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
        textbook_index_revision INTEGER DEFAULT 0,
        lesson_number INTEGER,
        title TEXT NOT NULL,
        normalized_title TEXT NOT NULL,
        period_label TEXT,
        unit_title TEXT,
        start_page INTEGER NOT NULL,
        end_page INTEGER NOT NULL,
        keywords TEXT,
        detection_method TEXT DEFAULT 'manual',
        confidence REAL DEFAULT 1.0,
        status TEXT DEFAULT 'confirmed',
        evidence_json TEXT,
        metadata_json TEXT,
        created_at TEXT,
        updated_at TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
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
        match_method TEXT,
        match_candidates_json TEXT,
        status TEXT DEFAULT 'pending',
        created_at TEXT,
        FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id) ON DELETE CASCADE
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
        updated_at TEXT,
        FOREIGN KEY(schedule_item_id) REFERENCES teaching_schedule_items(id) ON DELETE CASCADE
      );

      CREATE UNIQUE INDEX IF NOT EXISTS idx_glp_schedule_item_id
      ON generated_lesson_plans(schedule_item_id)
      WHERE schedule_item_id IS NOT NULL;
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

  migration_1_to_2() {
    // Thêm các cột metadata nguồn cho teaching_schedules
    const scheduleCols = this.getTableColumns("teaching_schedules");
    if (!scheduleCols.includes("raw_path")) {
      this.db.exec("ALTER TABLE teaching_schedules ADD COLUMN raw_path TEXT;");
    }
    if (!scheduleCols.includes("file_hash")) {
      this.db.exec("ALTER TABLE teaching_schedules ADD COLUMN file_hash TEXT;");
    }
    if (!scheduleCols.includes("parse_status")) {
      this.db.exec("ALTER TABLE teaching_schedules ADD COLUMN parse_status TEXT DEFAULT 'pending';");
    }
    if (!scheduleCols.includes("parse_error")) {
      this.db.exec("ALTER TABLE teaching_schedules ADD COLUMN parse_error TEXT;");
    }
    if (!scheduleCols.includes("parser_version")) {
      this.db.exec("ALTER TABLE teaching_schedules ADD COLUMN parser_version TEXT;");
    }

    // Thêm các cột phân biệt parse confidence và match confidence cho teaching_schedule_items
    const itemCols = this.getTableColumns("teaching_schedule_items");
    if (!itemCols.includes("parse_confidence")) {
      this.db.exec("ALTER TABLE teaching_schedule_items ADD COLUMN parse_confidence REAL DEFAULT 0;");
    }
    if (!itemCols.includes("raw_text")) {
      this.db.exec("ALTER TABLE teaching_schedule_items ADD COLUMN raw_text TEXT;");
    }
    if (!itemCols.includes("parse_notes")) {
      this.db.exec("ALTER TABLE teaching_schedule_items ADD COLUMN parse_notes TEXT;");
    }
  }

  migration_2_to_3() {
    // 1. Rebuild textbook_pages
    const pageCols = this.getTableColumns("textbook_pages");
    const pPrinted = pageCols.includes("printed_page_number") ? "printed_page_number" : "page_number";
    const pText = pageCols.includes("text_content") ? "text_content" : (pageCols.includes("raw_text") ? "raw_text" : "''");
    const pImg = pageCols.includes("image_path") ? "image_path" : "''";
    const pSearch = pageCols.includes("searchable_text") ? "searchable_text" : (pageCols.includes("raw_text") ? "raw_text" : "''");
    const pMeta = pageCols.includes("metadata_json") ? "metadata_json" : "'{}'";
    const pIndex = pageCols.includes("indexed_at") ? "indexed_at" : "CURRENT_TIMESTAMP";

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS new_textbook_pages (
        id TEXT PRIMARY KEY,
        textbook_id TEXT NOT NULL,
        page_number INTEGER NOT NULL,
        printed_page_number INTEGER,
        text_content TEXT,
        image_path TEXT,
        searchable_text TEXT,
        metadata_json TEXT,
        indexed_at TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
      );
      INSERT INTO new_textbook_pages
      SELECT id, textbook_id, page_number, ${pPrinted}, ${pText}, ${pImg}, ${pSearch}, ${pMeta}, ${pIndex}
      FROM textbook_pages;
      DROP TABLE textbook_pages;
      ALTER TABLE new_textbook_pages RENAME TO textbook_pages;
    `);

    // 2. Rebuild lesson_catalog
    const catCols = this.getTableColumns("lesson_catalog");
    const cNum = catCols.includes("lesson_number") ? "lesson_number" : "NULL";
    const cNorm = catCols.includes("normalized_title") ? "normalized_title" : "LOWER(title)";
    const cPer = catCols.includes("period_label") ? "period_label" : "''";
    const cKey = catCols.includes("keywords") ? "keywords" : "''";

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS new_lesson_catalog (
        id TEXT PRIMARY KEY,
        textbook_id TEXT NOT NULL,
        lesson_number INTEGER,
        title TEXT NOT NULL,
        normalized_title TEXT NOT NULL,
        period_label TEXT,
        start_page INTEGER NOT NULL,
        end_page INTEGER NOT NULL,
        keywords TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
      );
      INSERT INTO new_lesson_catalog
      SELECT id, textbook_id, ${cNum}, title, ${cNorm}, ${cPer}, start_page, end_page, ${cKey}
      FROM lesson_catalog;
      DROP TABLE lesson_catalog;
      ALTER TABLE new_lesson_catalog RENAME TO lesson_catalog;
    `);

    // 3. Rebuild teaching_schedule_items
    const itCols = this.getTableColumns("teaching_schedule_items");
    const iDate = itCols.includes("date") ? "date" : "NULL";
    const iDay = itCols.includes("day_of_week") ? "day_of_week" : "NULL";
    const iPart = itCols.includes("lesson_part") ? "lesson_part" : "NULL";
    const iAdj = itCols.includes("adjustment") ? "adjustment" : "NULL";
    const iTeacher = itCols.includes("teacher_type") ? "teacher_type" : "'homeroom'";
    const iGen = itCols.includes("should_generate") ? "should_generate" : "1";
    const iMatchId = itCols.includes("matched_lesson_id") ? "matched_lesson_id" : "NULL";
    const iMatchConf = itCols.includes("match_confidence") ? "match_confidence" : "0";
    const iParseConf = itCols.includes("parse_confidence") ? "parse_confidence" : "0";
    const iRaw = itCols.includes("raw_text") ? "raw_text" : "NULL";
    const iNotes = itCols.includes("parse_notes") ? "parse_notes" : "NULL";
    const iStatus = itCols.includes("status") ? "status" : "'pending'";
    const iCreated = itCols.includes("created_at") ? "created_at" : "CURRENT_TIMESTAMP";

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS new_teaching_schedule_items (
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
        parse_confidence REAL DEFAULT 0,
        raw_text TEXT,
        parse_notes TEXT,
        status TEXT DEFAULT 'pending',
        created_at TEXT,
        FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id) ON DELETE CASCADE
      );
      INSERT INTO new_teaching_schedule_items
      SELECT id, schedule_id, ${iDate}, ${iDay}, period_number, subject, lesson_title, ${iPart}, ${iAdj}, ${iTeacher}, ${iGen}, ${iMatchId}, ${iMatchConf}, ${iParseConf}, ${iRaw}, ${iNotes}, ${iStatus}, ${iCreated}
      FROM teaching_schedule_items;
      DROP TABLE teaching_schedule_items;
      ALTER TABLE new_teaching_schedule_items RENAME TO teaching_schedule_items;
    `);

    // 4. Rebuild generated_lesson_plans
    const planCols = this.getTableColumns("generated_lesson_plans");
    const pSchItem = planCols.includes("schedule_item_id") ? "schedule_item_id" : "NULL";
    const pSeries = planCols.includes("book_series_id") ? "book_series_id" : "NULL";
    const pPart = planCols.includes("lesson_part") ? "lesson_part" : "NULL";
    const pPlanJson = planCols.includes("plan_json") ? "plan_json" : "'{}'";
    const pQa = planCols.includes("qa_status") ? "qa_status" : "'pending'";
    const pQaWarn = planCols.includes("qa_warnings_json") ? "qa_warnings_json" : "'[]'";
    const pDocx = planCols.includes("docx_artifact_path") ? "docx_artifact_path" : "NULL";
    const pCreated = planCols.includes("created_at") ? "created_at" : "CURRENT_TIMESTAMP";
    const pUpdated = planCols.includes("updated_at") ? "updated_at" : "CURRENT_TIMESTAMP";

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS new_generated_lesson_plans (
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
        updated_at TEXT,
        FOREIGN KEY(schedule_item_id) REFERENCES teaching_schedule_items(id) ON DELETE CASCADE
      );
      INSERT INTO new_generated_lesson_plans
      SELECT id, ${pSchItem}, subject, grade, ${pSeries}, lesson_title, ${pPart}, ${pPlanJson}, ${pQa}, ${pQaWarn}, ${pDocx}, ${pCreated}, ${pUpdated}
      FROM generated_lesson_plans;
      DROP TABLE generated_lesson_plans;
      ALTER TABLE new_generated_lesson_plans RENAME TO generated_lesson_plans;
    `);
  }

  migration_3_to_4() {
    const cols = this.getTableColumns("textbooks");
    if (!cols.includes("index_error")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN index_error TEXT;");
    }
    if (!cols.includes("index_started_at")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN index_started_at TEXT;");
    }
    if (!cols.includes("index_completed_at")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN index_completed_at TEXT;");
    }
    if (!cols.includes("indexer_version")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN indexer_version TEXT;");
    }
  }

  migration_4_to_5() {
    // 1. textbooks: index_revision
    const tbCols = this.getTableColumns("textbooks");
    if (!tbCols.includes("index_revision")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN index_revision INTEGER DEFAULT 0;");
    }

    // 2. lesson_catalog:
    const catCols = this.getTableColumns("lesson_catalog");
    if (!catCols.includes("textbook_index_revision")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN textbook_index_revision INTEGER DEFAULT 0;");
    }
    if (!catCols.includes("unit_title")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN unit_title TEXT;");
    }
    if (!catCols.includes("detection_method")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN detection_method TEXT DEFAULT 'manual';");
    }
    if (!catCols.includes("confidence")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN confidence REAL DEFAULT 1.0;");
    }
    if (!catCols.includes("status")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN status TEXT DEFAULT 'confirmed';");
    }
    if (!catCols.includes("evidence_json")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN evidence_json TEXT;");
    }
    if (!catCols.includes("metadata_json")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN metadata_json TEXT;");
    }
    if (!catCols.includes("created_at")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN created_at TEXT;");
    }
    if (!catCols.includes("updated_at")) {
      this.db.exec("ALTER TABLE lesson_catalog ADD COLUMN updated_at TEXT;");
    }

    // 3. teaching_schedule_items:
    const itCols = this.getTableColumns("teaching_schedule_items");
    if (!itCols.includes("match_method")) {
      this.db.exec("ALTER TABLE teaching_schedule_items ADD COLUMN match_method TEXT;");
    }
    if (!itCols.includes("match_candidates_json")) {
      this.db.exec("ALTER TABLE teaching_schedule_items ADD COLUMN match_candidates_json TEXT;");
    }
  }

  migration_5_to_6() {
    // 1. Audit and delete existing duplicates, keeping deterministic latest row
    // (prefer updated_at newest, then created_at/id tie-break)
    this.db.exec(`
      DELETE FROM generated_lesson_plans
      WHERE schedule_item_id IS NOT NULL
        AND id NOT IN (
          SELECT id FROM (
            SELECT id,
                   ROW_NUMBER() OVER (
                     PARTITION BY schedule_item_id
                     ORDER BY updated_at DESC, created_at DESC, id DESC
                   ) as rn
            FROM generated_lesson_plans
            WHERE schedule_item_id IS NOT NULL
          ) WHERE rn = 1
        );
    `);

    // 2. Create partial unique index on schedule_item_id
    this.db.exec(`
      CREATE UNIQUE INDEX IF NOT EXISTS idx_glp_schedule_item_id
      ON generated_lesson_plans(schedule_item_id)
      WHERE schedule_item_id IS NOT NULL;
    `);
  }

  migration_6_to_7() {
    const planCols = this.getTableColumns("generated_lesson_plans");
    if (!planCols.includes("docx_render_metadata_json")) {
      this.db.exec("ALTER TABLE generated_lesson_plans ADD COLUMN docx_render_metadata_json TEXT;");
    }
  }

  migration_7_to_8() {
    const planCols = this.getTableColumns("generated_lesson_plans");
    if (!planCols.includes("qa_review_approved_at")) {
      this.db.exec("ALTER TABLE generated_lesson_plans ADD COLUMN qa_review_approved_at TEXT;");
    }
    if (!planCols.includes("qa_review_notes")) {
      this.db.exec("ALTER TABLE generated_lesson_plans ADD COLUMN qa_review_notes TEXT;");
    }

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS teaching_schedule_exports (
        id TEXT PRIMARY KEY,
        schedule_id TEXT NOT NULL UNIQUE,
        status TEXT NOT NULL,
        zip_artifact_path TEXT,
        manifest_json TEXT,
        zip_sha256 TEXT,
        schedule_snapshot_hash TEXT,
        error_json TEXT,
        created_at TEXT,
        updated_at TEXT,
        FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id) ON DELETE CASCADE
      );
      CREATE INDEX IF NOT EXISTS idx_tse_schedule_id ON teaching_schedule_exports(schedule_id);
    `);
  }

  migration_8_to_9() {
    const tbCols = this.getTableColumns("textbooks");
    if (!tbCols.includes("understanding_status")) {
      this.db.exec("ALTER TABLE textbooks ADD COLUMN understanding_status TEXT DEFAULT 'pending';");
    }

    this.db.exec(`
      CREATE TABLE IF NOT EXISTS textbook_page_understandings (
        id TEXT PRIMARY KEY,
        textbook_id TEXT NOT NULL,
        page_number INTEGER NOT NULL,
        understanding_version TEXT DEFAULT 'v1',
        has_visual_elements INTEGER DEFAULT 0,
        visual_routing_reason TEXT,
        understanding_json TEXT NOT NULL,
        model TEXT,
        created_at TEXT,
        updated_at TEXT,
        FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE,
        UNIQUE(textbook_id, page_number)
      );
      CREATE INDEX IF NOT EXISTS idx_tpu_tb_page ON textbook_page_understandings(textbook_id, page_number);
    `);
  }

  migration_9_to_10() {
    const cols = this.getTableColumns("textbook_page_understandings");
    if (!cols.includes("textbook_index_revision")) {
      this.db.exec("ALTER TABLE textbook_page_understandings ADD COLUMN textbook_index_revision INTEGER NOT NULL DEFAULT 0;");
    }
    if (!cols.includes("page_content_hash")) {
      this.db.exec("ALTER TABLE textbook_page_understandings ADD COLUMN page_content_hash TEXT;");
    }
    this.db.exec("CREATE INDEX IF NOT EXISTS idx_tpu_tb_rev ON textbook_page_understandings(textbook_id, page_number, textbook_index_revision);");
  }

  migration_10_to_11() {
    this.db.exec(`
      CREATE TABLE IF NOT EXISTS week_runs (
        id TEXT PRIMARY KEY,
        schedule_id TEXT,
        profile_id TEXT,
        profile_snapshot_json TEXT,
        status TEXT NOT NULL,
        stage TEXT,
        file_hash TEXT,
        idempotency_key TEXT,
        week_number INTEGER,
        start_date TEXT,
        end_date TEXT,
        lock_token TEXT,
        lease_expires_at TEXT,
        heartbeat_at TEXT,
        generation_token TEXT,
        progress_json TEXT,
        diagnostics_json TEXT,
        error_json TEXT,
        created_at TEXT,
        updated_at TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_week_runs_status ON week_runs(status);
      CREATE INDEX IF NOT EXISTS idx_week_runs_idempotency ON week_runs(idempotency_key);
      CREATE INDEX IF NOT EXISTS idx_week_runs_file_hash ON week_runs(file_hash);

      CREATE TABLE IF NOT EXISTS week_run_items (
        id TEXT PRIMARY KEY,
        run_id TEXT NOT NULL,
        schedule_item_id TEXT,
        teaching_date TEXT,
        day_of_week TEXT,
        schedule_period INTEGER,
        canonical_subject TEXT,
        original_subject TEXT,
        lesson_title TEXT,
        lesson_part TEXT,
        lesson_type TEXT,
        status TEXT NOT NULL,
        source_bundle_json TEXT,
        lesson_blueprint_json TEXT,
        generated_plan_id TEXT,
        docx_artifact_id TEXT,
        attempts INTEGER DEFAULT 0,
        blocked_reason TEXT,
        input_signature TEXT,
        metadata_json TEXT,
        created_at TEXT,
        updated_at TEXT,
        FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
      );
      CREATE INDEX IF NOT EXISTS idx_wri_run_id ON week_run_items(run_id);
      CREATE INDEX IF NOT EXISTS idx_wri_status ON week_run_items(status);

      CREATE TABLE IF NOT EXISTS teaching_profile_versions (
        id TEXT PRIMARY KEY,
        profile_id TEXT NOT NULL,
        revision INTEGER NOT NULL,
        profile_json TEXT NOT NULL,
        created_at TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_tpv_profile_rev ON teaching_profile_versions(profile_id, revision);

      CREATE TABLE IF NOT EXISTS reference_resources (
        id TEXT PRIMARY KEY,
        type TEXT NOT NULL,
        title TEXT NOT NULL,
        subject TEXT,
        grade INTEGER,
        province TEXT,
        content_json TEXT,
        content_hash TEXT,
        trust_level TEXT DEFAULT 'approved',
        created_at TEXT,
        updated_at TEXT
      );
      CREATE INDEX IF NOT EXISTS idx_ref_res_type ON reference_resources(type);

      CREATE TABLE IF NOT EXISTS lesson_group_blueprints (
        id TEXT PRIMARY KEY,
        run_id TEXT NOT NULL,
        subject TEXT NOT NULL,
        group_key TEXT NOT NULL,
        title TEXT NOT NULL,
        blueprint_json TEXT NOT NULL,
        created_at TEXT,
        updated_at TEXT,
        FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
      );
      CREATE INDEX IF NOT EXISTS idx_lgb_run_group ON lesson_group_blueprints(run_id, group_key);

      CREATE TABLE IF NOT EXISTS generation_decisions (
        id TEXT PRIMARY KEY,
        run_id TEXT NOT NULL,
        issue_id TEXT NOT NULL,
        expected_revision INTEGER,
        decision_json TEXT NOT NULL,
        fingerprint TEXT,
        resolved_at TEXT,
        FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
      );
      CREATE INDEX IF NOT EXISTS idx_gd_run_issue ON generation_decisions(run_id, issue_id);
    `);
  }

  getTableColumns(tableName) {
    try {
      const rows = this.db.prepare(`PRAGMA table_info(${tableName})`).all();
      return rows.map(r => r.name);
    } catch (_) {
      return [];
    }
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

  close() {
    if (this.db) {
      try {
        this.db.close();
      } catch (_) {}
    }
  }

  // --- Book Series CRUD ---
  listBookSeries() {
    return this.db.prepare("SELECT * FROM book_series WHERE active = 1 ORDER BY created_at ASC").all();
  }

  getBookSeries(idOrSlug) {
    return this.db.prepare("SELECT * FROM book_series WHERE id = ? OR slug = ?").get(idOrSlug, idOrSlug);
  }

  createBookSeries(data = {}) {
    if (!data.name || !data.name.trim()) {
      throw new Error("Tên bộ sách không được để trống.");
    }
    const name = data.name.trim();
    let slug = "";
    if (data.slug && String(data.slug).trim()) {
      slug = String(data.slug).trim();
      if (!isValidSlug(slug)) {
        throw new Error(`Mã định danh bộ sách (slug) không hợp lệ: ${slug}`);
      }
    } else {
      slug = slugifyVietnamese(name);
    }
    const id = data.id || slug;
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(id, name, slug, data.publisher || "", data.active !== undefined ? (data.active ? 1 : 0) : 1, now, now);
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

    let year = null;
    const rawYear = attrs.edition_year !== undefined ? attrs.edition_year : attrs.editionYear;
    if (rawYear !== undefined && rawYear !== null && rawYear !== "") {
      const y = Number(rawYear);
      const currentYear = new Date().getFullYear();
      if (isNaN(y) || y < 1900 || y > currentYear + 2) {
        throw new Error(`Năm xuất bản không hợp lệ (${rawYear}). Phải từ 1900 đến ${currentYear + 2}.`);
      }
      year = y;
    }

    const rawUnderstandingStatus = attrs.understanding_status !== undefined
      ? attrs.understanding_status
      : attrs.understandingStatus;
    let understandingStatus = "pending";
    if (rawUnderstandingStatus !== undefined) {
      const allowed = ["pending", "understanding", "review", "completed", "partial", "error"];
      if (!allowed.includes(rawUnderstandingStatus)) {
        const err = new Error(`Trạng thái hiểu SGK không hợp lệ: ${rawUnderstandingStatus}`);
        err.code = "INVALID_UNDERSTANDING_STATUS";
        throw err;
      }
      understandingStatus = rawUnderstandingStatus;
    }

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
      attrs.volume !== undefined && attrs.volume !== null && attrs.volume !== "" ? Number(attrs.volume) : null,
      attrs.title || `${attrs.subject} Lớp ${attrs.grade}`,
      year,
      attrs.publisher || "",
      attrs.pdf_path || attrs.pdfPath || "",
      attrs.file_hash || attrs.fileHash || "",
      Number(attrs.page_count || attrs.pageCount) || 0,
      attrs.index_status || attrs.indexStatus || "pending",
      now
    );

    if (understandingStatus && understandingStatus !== "pending") {
      this.updateTextbookUnderstandingStatus(id, understandingStatus);
    }

    return this.getTextbook(id);
  }

  getTextbook(id) {
    const rawId = (id && typeof id === "object") ? id.id : id;
    const row = this.db.prepare("SELECT * FROM textbooks WHERE id = ?").get(rawId);
    return row || null;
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

  getTextbooks(filter = {}) {
    return this.listTextbooks(filter);
  }

  getTextbookByGradeSubjectSeries(grade, subject, seriesIdOrName, volume = null) {
    if (grade === undefined || grade === null || grade === "" || !subject) {
      return null;
    }
    const targetGrade = Number(grade);
    if (!Number.isFinite(targetGrade)) return null;

    const normTargetSubj = normalizeSubjectName(String(subject)).toLowerCase();
    const rawTargetSubj = String(subject).trim().toLowerCase();

    const rawSeries = seriesIdOrName !== undefined && seriesIdOrName !== null
      ? String(seriesIdOrName).trim()
      : "";
    const lowerSeries = rawSeries.toLowerCase();
    const slugSeries = rawSeries ? slugifyVietnamese(rawSeries) : "";
    const targetVolume = (volume !== undefined && volume !== null && volume !== "")
      ? Number(volume)
      : null;

    const textbooks = this.listTextbooks();
    const allSeries = this.listBookSeries();
    const seriesById = new Map(allSeries.map(s => [s.id, s]));

    const matches = textbooks.filter(tb => {
      if (Number(tb.grade) !== targetGrade) return false;

      const tbNormSubj = normalizeSubjectName(String(tb.subject || "")).toLowerCase();
      const tbRawSubj = String(tb.subject || "").trim().toLowerCase();
      if (tbNormSubj !== normTargetSubj && tbRawSubj !== rawTargetSubj) return false;

      if (!rawSeries) return true;

      const tbSeriesId = String(tb.book_series_id || "");
      const tbSeriesIdLower = tbSeriesId.toLowerCase();
      const tbSeriesName = String(tb.book_series_name || "");
      const tbSeriesNameLower = tbSeriesName.toLowerCase();
      const tbSeriesNameSlug = tbSeriesName ? slugifyVietnamese(tbSeriesName) : "";

      if (
        tbSeriesId === rawSeries
        || tbSeriesIdLower === lowerSeries
        || tbSeriesIdLower === slugSeries
        || (tbSeriesName && (tbSeriesNameLower === lowerSeries || tbSeriesNameSlug === slugSeries))
      ) {
        return true;
      }

      const bs = seriesById.get(tb.book_series_id);
      if (bs) {
        const bsSlug = String(bs.slug || "").toLowerCase();
        const bsName = String(bs.name || "");
        const bsNameLower = bsName.toLowerCase();
        const bsNameSlug = bsName ? slugifyVietnamese(bsName) : "";
        if (
          bs.id === rawSeries
          || bsSlug === lowerSeries
          || bsSlug === slugSeries
          || bsNameLower === lowerSeries
          || bsNameSlug === slugSeries
        ) {
          return true;
        }
        // Prefix match between full name slug and short series slug (e.g. "ket-noi-tri-thuc" vs "ket-noi-tri-thuc-voi-cuoc-song")
        if (slugSeries.length >= 6 && bsSlug.length >= 6) {
          if (slugSeries.startsWith(bsSlug) || bsSlug.startsWith(slugSeries)) {
            return true;
          }
          if (bsNameSlug && (bsNameSlug.startsWith(slugSeries) || slugSeries.startsWith(bsNameSlug))) {
            return true;
          }
        }
      }

      return false;
    });

    if (matches.length === 0) return null;

    const scoreCandidate = (tb) => {
      let score = 0;
      if (tb.index_status === "indexed" || tb.index_status === "completed") score += 100;
      if (targetVolume !== null && Number.isFinite(targetVolume) && Number(tb.volume) === targetVolume) score += 50;
      if ((Number(tb.page_count) || 0) > 0) score += 10;
      return score;
    };

    matches.sort((a, b) => {
      const diff = scoreCandidate(b) - scoreCandidate(a);
      if (diff !== 0) return diff;
      const volA = a.volume !== null && a.volume !== undefined ? Number(a.volume) : 999;
      const volB = b.volume !== null && b.volume !== undefined ? Number(b.volume) : 999;
      if (volA !== volB) return volA - volB;
      return String(b.uploaded_at || "").localeCompare(String(a.uploaded_at || ""));
    });

    return matches[0];
  }

  updateTextbook(id, updates = {}) {
    const rawId = (id && typeof id === "object") ? id.id : id;
    const current = this.getTextbook(rawId);
    if (!current) throw new Error("Không tìm thấy sách giáo khoa.");
    const title = updates.title !== undefined ? updates.title : current.title;
    const pageCount = updates.page_count !== undefined ? Number(updates.page_count) : (updates.pageCount !== undefined ? Number(updates.pageCount) : current.page_count);
    const indexStatus = updates.index_status !== undefined ? updates.index_status : (updates.indexStatus !== undefined ? updates.indexStatus : current.index_status);
    const pdfPath = updates.pdf_path !== undefined ? updates.pdf_path : (updates.pdfPath !== undefined ? updates.pdfPath : current.pdf_path);
    const indexError = updates.index_error !== undefined ? updates.index_error : (updates.indexError !== undefined ? updates.indexError : current.index_error);
    const indexStartedAt = updates.index_started_at !== undefined ? updates.index_started_at : (updates.indexStartedAt !== undefined ? updates.indexStartedAt : current.index_started_at);
    const indexCompletedAt = updates.index_completed_at !== undefined ? updates.index_completed_at : (updates.indexCompletedAt !== undefined ? updates.indexCompletedAt : current.index_completed_at);
    const indexerVersion = updates.indexer_version !== undefined ? updates.indexer_version : (updates.indexerVersion !== undefined ? updates.indexerVersion : current.indexer_version);
    const indexRevision = updates.index_revision !== undefined ? Number(updates.index_revision) : (updates.indexRevision !== undefined ? Number(updates.indexRevision) : (current.index_revision || 0));

    const rawUnderstandingStatus = updates.understanding_status !== undefined
      ? updates.understanding_status
      : updates.understandingStatus;
    let understandingStatus = current.understanding_status || "pending";
    if (rawUnderstandingStatus !== undefined) {
      const allowed = ["pending", "understanding", "review", "completed", "partial", "error"];
      if (!allowed.includes(rawUnderstandingStatus)) {
        const err = new Error(`Trạng thái hiểu SGK không hợp lệ: ${rawUnderstandingStatus}`);
        err.code = "INVALID_UNDERSTANDING_STATUS";
        throw err;
      }
      understandingStatus = rawUnderstandingStatus;
    }

    const tbCols = this.getTableColumns("textbooks");
    if (tbCols.includes("understanding_status")) {
      this.db.prepare(`
        UPDATE textbooks SET
          title = ?, page_count = ?, index_status = ?, pdf_path = ?,
          index_error = ?, index_started_at = ?, index_completed_at = ?, indexer_version = ?,
          index_revision = ?, understanding_status = ?
        WHERE id = ?
      `).run(title, pageCount, indexStatus, pdfPath, indexError, indexStartedAt, indexCompletedAt, indexerVersion, indexRevision, understandingStatus, rawId);
    } else {
      this.db.prepare(`
        UPDATE textbooks SET
          title = ?, page_count = ?, index_status = ?, pdf_path = ?,
          index_error = ?, index_started_at = ?, index_completed_at = ?, indexer_version = ?,
          index_revision = ?
        WHERE id = ?
      `).run(title, pageCount, indexStatus, pdfPath, indexError, indexStartedAt, indexCompletedAt, indexerVersion, indexRevision, rawId);
    }
    return this.getTextbook(rawId);
  }

  clearTextbookPages(textbookId) {
    this.db.prepare("DELETE FROM textbook_pages WHERE textbook_id = ?").run(textbookId);
    try {
      this.db.prepare("DELETE FROM fts_textbook_pages WHERE textbook_id = ?").run(String(textbookId));
    } catch (_) {}
  }

  updateTextbookIndexStatus(id, status, options = {}) {
    const pageCount = options.pageCount !== undefined
      ? options.pageCount
      : (options.page_count !== undefined ? options.page_count : undefined);
    return this.updateTextbook(id, {
      index_status: status,
      index_error: options.error !== undefined ? options.error : (options.indexError !== undefined ? options.indexError : null),
      index_started_at: options.indexStartedAt !== undefined ? options.indexStartedAt : options.index_started_at,
      index_completed_at: options.indexCompletedAt !== undefined ? options.indexCompletedAt : options.index_completed_at,
      indexer_version: options.indexerVersion !== undefined ? options.indexerVersion : options.indexer_version,
      page_count: pageCount
    });
  }

  deleteTextbook(id, options = {}) {
    const tb = this.getTextbook(id);
    // Với PRAGMA foreign_keys = ON và ON DELETE CASCADE, xóa textbook sẽ tự động xóa textbook_pages và lesson_catalog
    this.db.prepare("DELETE FROM textbooks WHERE id = ?").run(id);
    try {
      this.db.prepare("DELETE FROM fts_textbook_pages WHERE textbook_id = ?").run(String(id));
    } catch (_) {}

    // Section XVI & XVII: Safe physical cleanup strictly within TeacherStorage root
    if (tb) {
      try {
        const storage = (options && options.storage) || this.storage || getTeacherStorage();
        const root = storage.baseDir || storage.root || (storage.paths && storage.paths.root);

        if (tb.pdf_path && fs.existsSync(tb.pdf_path)) {
          if (isPathInside(root, tb.pdf_path)) {
            fs.unlinkSync(path.resolve(tb.pdf_path));
          } else {
            console.warn(`[deleteTextbook] PHYSICAL_FILE_OUTSIDE_STORAGE_ROOT: ${tb.pdf_path}`);
          }
        }
        const pagesDir = storage.getTextbookPagesDir ? storage.getTextbookPagesDir(id, false) : path.join(storage.paths.pages, "textbooks", id);
        if (fs.existsSync(pagesDir) && isPathInside(root, pagesDir)) {
          fs.rmSync(path.resolve(pagesDir), { recursive: true, force: true });
        }
      } catch (_) {
        // Physical cleanup failure does not fail DB deletion
      }
    }
    return true;
  }

  // --- Textbook Pages & FTS ---
  addTextbookPage(textbookIdOrData, pageNumber, printedPageNumber, textContent, imagePath, metadata = {}) {
    let textbookId, pNum, prNum, textContentVal, searchableTextVal, img, meta;
    if (typeof textbookIdOrData === "object" && textbookIdOrData !== null) {
      const rawTb = textbookIdOrData.textbookId !== undefined ? textbookIdOrData.textbookId : textbookIdOrData.textbook_id;
      textbookId = (rawTb && typeof rawTb === "object") ? rawTb.id : rawTb;
      pNum = Number(textbookIdOrData.pageNumber || textbookIdOrData.page_number || 1);

      // Section VIII: explicit undefined/null check. Do NOT fallback to pNum when null/undefined!
      if (textbookIdOrData.printedPageNumber !== undefined) {
        prNum = textbookIdOrData.printedPageNumber === null ? null : Number(textbookIdOrData.printedPageNumber);
      } else if (textbookIdOrData.printed_page_number !== undefined) {
        prNum = textbookIdOrData.printed_page_number === null ? null : Number(textbookIdOrData.printed_page_number);
      } else {
        prNum = null;
      }

      // Section VI & VII: Backward compatibility & rawText vs textContent vs searchableText
      const rawText = textbookIdOrData.rawText !== undefined ? textbookIdOrData.rawText : null;
      const explicitText = textbookIdOrData.textContent !== undefined ? textbookIdOrData.textContent : textbookIdOrData.text_content;
      textContentVal = explicitText !== undefined ? (explicitText || "") : (rawText !== null ? rawText : "");

      const explicitSearchable = textbookIdOrData.searchableText !== undefined ? textbookIdOrData.searchableText : textbookIdOrData.searchable_text;
      searchableTextVal = explicitSearchable !== undefined ? (explicitSearchable || "") : textContentVal;

      img = textbookIdOrData.imagePath || textbookIdOrData.image_path || "";
      meta = textbookIdOrData.metadata || {};
    } else {
      textbookId = textbookIdOrData;
      pNum = Number(pageNumber || 1);
      prNum = printedPageNumber !== undefined ? (printedPageNumber === null ? null : Number(printedPageNumber)) : null;
      textContentVal = textContent || "";
      searchableTextVal = textContentVal;
      img = imagePath || "";
      meta = metadata || {};
    }

    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    const metaJson = JSON.stringify(meta || {});
    this.db.prepare(`
      INSERT INTO textbook_pages (
        id, textbook_id, page_number, printed_page_number, text_content,
        image_path, searchable_text, metadata_json, indexed_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, textbookId, pNum, prNum,
      textContentVal, img, searchableTextVal, metaJson, now
    );

    // Section VI: FTS must index searchable_text!
    if (searchableTextVal && searchableTextVal.trim()) {
      this.db.prepare(`
        INSERT INTO fts_textbook_pages (page_id, textbook_id, page_number, content)
        VALUES (?, ?, ?, ?)
      `).run(id, String(textbookId), String(pNum), searchableTextVal);
    }
    return id;
  }

  replaceTextbookPagesAtomic(textbookId, pagesData = [], options = {}) {
    this.db.exec("BEGIN IMMEDIATE;");
    try {
      this.db.prepare("DELETE FROM textbook_pages WHERE textbook_id = ?").run(textbookId);
      try {
        this.db.prepare("DELETE FROM fts_textbook_pages WHERE textbook_id = ?").run(String(textbookId));
      } catch (_) {}

      for (const page of pagesData) {
        this.addTextbookPage({
          textbookId,
          pageNumber: page.pageNumber,
          printedPageNumber: page.printedPageNumber !== undefined ? page.printedPageNumber : null,
          textContent: page.textContent,
          searchableText: page.searchableText,
          imagePath: page.imagePath,
          metadata: page.metadata
        });
      }

      // Section IV: Final DB QA while transaction is still OPEN before COMMIT
      if (typeof options.validateBeforeCommit === "function") {
        const qaResult = options.validateBeforeCommit();
        if (qaResult && !qaResult.isValid) {
          const firstErr = (qaResult.fatalErrors && qaResult.fatalErrors[0]) || { message: "Final DB QA failed" };
          const fatalErr = new Error(`Final QA thất bại trước khi commit DB: ${firstErr.message}`);
          fatalErr.code = firstErr.code || "INDEX_QA_FAILED";
          fatalErr.fatalErrors = qaResult.fatalErrors;
          throw fatalErr;
        }
      }

      this.db.exec("COMMIT;");
    } catch (err) {
      try { this.db.exec("ROLLBACK;"); } catch (_) {}
      throw err;
    }
  }

  countTextbookFtsRows(textbookId) {
    try {
      const row = this.db.prepare("SELECT COUNT(*) as count FROM fts_textbook_pages WHERE textbook_id = ?").get(String(textbookId));
      return row ? row.count : 0;
    } catch (_) {
      return 0;
    }
  }

  getTextbookPages(textbookId, startPage, endPage) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    let rows;
    if (startPage !== undefined && endPage !== undefined) {
      rows = this.db.prepare(`
        SELECT * FROM textbook_pages
        WHERE textbook_id = ? AND page_number >= ? AND page_number <= ?
        ORDER BY page_number ASC
      `).all(rawId, Number(startPage), Number(endPage));
    } else {
      rows = this.db.prepare(`
        SELECT * FROM textbook_pages WHERE textbook_id = ? ORDER BY page_number ASC
      `).all(rawId);
    }
    return rows.map(formatTextbookPageRow);
  }

  getTextbookPagesPaginated(textbookId, page = 1, pageSize = 20) {
    const p = Math.max(1, Number(page) || 1);
    const ps = Math.max(1, Math.min(100, Number(pageSize) || 20));
    const offset = (p - 1) * ps;
    const totalRow = this.db.prepare("SELECT COUNT(*) as count FROM textbook_pages WHERE textbook_id = ?").get(textbookId);
    const total = totalRow ? totalRow.count : 0;
    const rows = this.db.prepare(`
      SELECT * FROM textbook_pages
      WHERE textbook_id = ?
      ORDER BY page_number ASC
      LIMIT ? OFFSET ?
    `).all(textbookId, ps, offset);
    return {
      total,
      page: p,
      pageSize: ps,
      totalPages: Math.ceil(total / ps),
      pages: rows.map(formatTextbookPageRow)
    };
  }

  getTextbookPageByNumber(textbookId, pageNumber) {
    const row = this.db.prepare("SELECT * FROM textbook_pages WHERE textbook_id = ? AND page_number = ?").get(textbookId, Number(pageNumber));
    return formatTextbookPageRow(row);
  }

  searchTextbookPagesFts(textbookId, queryText, limit = 10) {
    if (!queryText || !queryText.trim()) return [];
    try {
      const sanitized = queryText.replace(/['"*]/g, " ").trim().split(/\s+/).filter(Boolean).map(w => `"${w}"*`).join(" ");
      if (!sanitized) return [];
      const stmt = this.db.prepare(`
        SELECT tp.*, snippet(fts_textbook_pages, 3, '[[H]]', '[[/H]]', '...', 20) AS match_snippet
        FROM fts_textbook_pages fts
        JOIN textbook_pages tp ON fts.page_id = tp.id
        WHERE fts.textbook_id = ? AND fts_textbook_pages MATCH ?
        LIMIT ?
      `);
      return stmt.all(String(textbookId), sanitized, limit).map(formatTextbookPageRow);
    } catch (_) {
      return this.db.prepare(`
        SELECT * FROM textbook_pages
        WHERE textbook_id = ? AND (searchable_text LIKE ? OR text_content LIKE ?)
        LIMIT ?
      `).all(textbookId, `%${queryText.slice(0, 50)}%`, `%${queryText.slice(0, 50)}%`, limit).map(formatTextbookPageRow);
    }
  }

  deleteTextbookPages(textbookId) {
    this.db.prepare("DELETE FROM textbook_pages WHERE textbook_id = ?").run(textbookId);
    try {
      this.db.prepare("DELETE FROM fts_textbook_pages WHERE textbook_id = ?").run(String(textbookId));
    } catch (_) {}
    return true;
  }

  // --- Textbook Page Understandings (Multimodal V1) ---
  upsertPageUnderstanding(data = {}) {
    const rawTb = data.textbookId !== undefined ? data.textbookId : data.textbook_id;
    const textbookId = (rawTb && typeof rawTb === "object") ? rawTb.id : rawTb;
    if (!textbookId) {
      throw new Error("textbookId là bắt buộc để lưu bóc tách hiểu trang SGK.");
    }
    const pageNumber = Number(data.pageNumber || data.page_number);
    if (!Number.isInteger(pageNumber) || pageNumber < 1) {
      throw new Error(`pageNumber không hợp lệ: ${pageNumber}`);
    }

    const version = data.understandingVersion || data.understanding_version || "v1";
    const hasVisual = data.hasVisualElements !== undefined
      ? (data.hasVisualElements ? 1 : 0)
      : (data.has_visual_elements ? 1 : 0);
    const routingReason = data.visualRoutingReason || data.visual_routing_reason || "";
    const model = data.model || "";
    const pageContentHash = data.page_content_hash || data.pageContentHash || null;

    const tb = this.getTextbook(textbookId);
    const revision = data.textbook_index_revision !== undefined
      ? Number(data.textbook_index_revision)
      : (data.textbookIndexRevision !== undefined
        ? Number(data.textbookIndexRevision)
        : (tb ? Number(tb.index_revision || 0) : 0));

    const rawUnderstanding = data.understanding !== undefined ? data.understanding : data.understanding_json;
    const understandingJson = typeof rawUnderstanding === "string"
      ? rawUnderstanding
      : JSON.stringify(rawUnderstanding || {});

    const id = data.id || `tpu_${textbookId}_p${pageNumber}_rev${revision}`;
    const now = new Date().toISOString();

    const tpuCols = this.getTableColumns("textbook_page_understandings");
    if (tpuCols.includes("textbook_index_revision")) {
      this.db.prepare(`
        INSERT INTO textbook_page_understandings (
          id, textbook_id, textbook_index_revision, page_number, page_content_hash,
          understanding_version, has_visual_elements, visual_routing_reason,
          understanding_json, model, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(textbook_id, page_number) DO UPDATE SET
          textbook_index_revision = excluded.textbook_index_revision,
          page_content_hash = excluded.page_content_hash,
          understanding_version = excluded.understanding_version,
          has_visual_elements = excluded.has_visual_elements,
          visual_routing_reason = excluded.visual_routing_reason,
          understanding_json = excluded.understanding_json,
          model = excluded.model,
          updated_at = excluded.updated_at
      `).run(
        id, textbookId, revision, pageNumber, pageContentHash,
        version, hasVisual, routingReason, understandingJson, model, now, now
      );
    } else {
      this.db.prepare(`
        INSERT INTO textbook_page_understandings (
          id, textbook_id, page_number, understanding_version, has_visual_elements,
          visual_routing_reason, understanding_json, model, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(textbook_id, page_number) DO UPDATE SET
          understanding_version = excluded.understanding_version,
          has_visual_elements = excluded.has_visual_elements,
          visual_routing_reason = excluded.visual_routing_reason,
          understanding_json = excluded.understanding_json,
          model = excluded.model,
          updated_at = excluded.updated_at
      `).run(
        id, textbookId, pageNumber, version, hasVisual,
        routingReason, understandingJson, model, now, now
      );
    }

    return this.getPageUnderstanding(textbookId, pageNumber, { revision });
  }

  getPageUnderstanding(textbookId, pageNumber, options = {}) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    const tb = this.getTextbook(rawId);
    const expectedRev = options.revision !== undefined ? Number(options.revision) : (tb ? Number(tb.index_revision || 0) : 0);
    const tpuCols = this.getTableColumns("textbook_page_understandings");

    let row = null;
    if (tpuCols.includes("textbook_index_revision") && !options.anyRevision) {
      row = this.db.prepare(
        "SELECT * FROM textbook_page_understandings WHERE textbook_id = ? AND page_number = ? AND textbook_index_revision = ?"
      ).get(rawId, Number(pageNumber), expectedRev);

      if (!row) {
        const oldRow = this.db.prepare(
          "SELECT * FROM textbook_page_understandings WHERE textbook_id = ? AND page_number = ? ORDER BY textbook_index_revision DESC LIMIT 1"
        ).get(rawId, Number(pageNumber));
        if (oldRow) {
          const formatted = formatPageUnderstandingRow(oldRow);
          formatted.isStale = true;
          formatted.staleReason = "UNDERSTANDING_STALE";
          return options.includeStale ? formatted : null;
        }
        return null;
      }
    } else {
      row = this.db.prepare(
        "SELECT * FROM textbook_page_understandings WHERE textbook_id = ? AND page_number = ?"
      ).get(rawId, Number(pageNumber));
    }

    if (!row) return null;
    const formatted = formatPageUnderstandingRow(row);
    if (tb && tpuCols.includes("textbook_index_revision")) {
      formatted.isStale = Number(row.textbook_index_revision || 0) !== Number(tb.index_revision || 0);
      if (formatted.isStale) formatted.staleReason = "UNDERSTANDING_STALE";
    }
    return formatted;
  }

  getPageUnderstandings(textbookId, startPage, endPage, options = {}) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    const tb = this.getTextbook(rawId);
    const expectedRev = options.revision !== undefined ? Number(options.revision) : (tb ? Number(tb.index_revision || 0) : 0);
    const tpuCols = this.getTableColumns("textbook_page_understandings");

    let sql = "SELECT * FROM textbook_page_understandings WHERE textbook_id = ?";
    const params = [rawId];
    if (tpuCols.includes("textbook_index_revision") && !options.anyRevision) {
      sql += " AND textbook_index_revision = ?";
      params.push(expectedRev);
    }
    if (startPage !== undefined && endPage !== undefined) {
      sql += " AND page_number >= ? AND page_number <= ?";
      params.push(Number(startPage), Number(endPage));
    } else if (startPage !== undefined) {
      sql += " AND page_number >= ?";
      params.push(Number(startPage));
    }
    sql += " ORDER BY page_number ASC";
    const rows = this.db.prepare(sql).all(...params);
    return rows.map(r => {
      const formatted = formatPageUnderstandingRow(r);
      if (tb && tpuCols.includes("textbook_index_revision")) {
        formatted.isStale = Number(r.textbook_index_revision || 0) !== Number(tb.index_revision || 0);
        if (formatted.isStale) formatted.staleReason = "UNDERSTANDING_STALE";
      }
      return formatted;
    });
  }

  deletePageUnderstandings(textbookId, options = {}) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    if (options.revision !== undefined) {
      const res = this.db.prepare("DELETE FROM textbook_page_understandings WHERE textbook_id = ? AND textbook_index_revision = ?").run(rawId, Number(options.revision));
      return res.changes;
    }
    const res = this.db.prepare("DELETE FROM textbook_page_understandings WHERE textbook_id = ?").run(rawId);
    return res.changes;
  }

  updateTextbookUnderstandingStatus(id, status) {
    const rawId = (id && typeof id === "object") ? id.id : id;
    const allowed = ["pending", "understanding", "review", "completed", "partial", "error"];
    if (!allowed.includes(status)) {
      const err = new Error(`Trạng thái hiểu SGK không hợp lệ: ${status}`);
      err.code = "INVALID_UNDERSTANDING_STATUS";
      throw err;
    }
    const current = this.getTextbook(rawId);
    if (!current) throw new Error("Không tìm thấy sách giáo khoa.");
    this.db.prepare("UPDATE textbooks SET understanding_status = ? WHERE id = ?").run(status, rawId);
    return this.getTextbook(rawId);
  }

  // --- Lesson Catalog ---
  addCatalogLesson(data = {}) {
    const id = data.id || crypto.randomUUID();
    const normalizedTitle = data.normalized_title || data.normalizedTitle || normalizeLessonTitle(data.title);
    const lessonNumber = data.lesson_number !== undefined ? (data.lesson_number === null ? null : Number(data.lesson_number)) : (data.lessonNumber !== undefined ? (data.lessonNumber === null ? null : Number(data.lessonNumber)) : null);
    const rawPeriod = data.period_label !== undefined ? data.period_label : data.periodLabel;
    const periodLabel = rawPeriod ? (normalizePeriodLabel(rawPeriod) || rawPeriod) : null;
    const startPage = Number(data.start_page || data.startPage) || 1;
    const endPage = Number(data.end_page || data.endPage) || startPage;
    const rawTb = data.textbook_id !== undefined ? data.textbook_id : data.textbookId;
    const textbookId = (rawTb && typeof rawTb === "object") ? rawTb.id : rawTb;
    const textbookIndexRevision = data.textbook_index_revision !== undefined ? Number(data.textbook_index_revision) : (data.textbookIndexRevision !== undefined ? Number(data.textbookIndexRevision) : 0);
    const unitTitle = data.unit_title || data.unitTitle || null;
    const detectionMethod = data.detection_method || data.detectionMethod || "manual";
    const confidence = typeof data.confidence === "number" ? data.confidence : 1.0;
    const status = data.status || "confirmed";
    const evidenceJson = typeof data.evidence_json === "string" ? data.evidence_json : (data.evidence || data.evidence_json ? JSON.stringify(data.evidence || data.evidence_json) : null);
    const metadataJson = typeof data.metadata_json === "string" ? data.metadata_json : (data.metadata || data.metadata_json ? JSON.stringify(data.metadata || data.metadata_json) : null);
    const now = new Date().toISOString();
    const createdAt = data.created_at || data.createdAt || now;
    const updatedAt = data.updated_at || data.updatedAt || now;

    const stmt = this.db.prepare(`
      INSERT INTO lesson_catalog (
        id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title,
        period_label, unit_title, start_page, end_page, keywords,
        detection_method, confidence, status, evidence_json, metadata_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `);
    stmt.run(
      id,
      textbookId,
      textbookIndexRevision,
      lessonNumber,
      data.title,
      normalizedTitle,
      periodLabel,
      unitTitle,
      startPage,
      endPage,
      data.keywords || "",
      detectionMethod,
      confidence,
      status,
      evidenceJson,
      metadataJson,
      createdAt,
      updatedAt
    );
    return id;
  }

  getCatalogLesson(id) {
    return this.db.prepare("SELECT * FROM lesson_catalog WHERE id = ?").get(id) || null;
  }

  getCatalogLessons(textbookId, options = {}) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    let sql = "SELECT * FROM lesson_catalog WHERE textbook_id = ?";
    const params = [rawId];
    if (options.status) {
      sql += " AND status = ?";
      params.push(options.status);
    }
    sql += " ORDER BY start_page ASC, lesson_number ASC";
    return this.db.prepare(sql).all(...params);
  }

  updateCatalogLesson(id, updates = {}) {
    const current = this.getCatalogLesson(id);
    if (!current) throw new Error(`Không tìm thấy bài học catalog với id '${id}'.`);

    const title = updates.title !== undefined ? updates.title : current.title;
    const normalizedTitle = updates.normalized_title !== undefined ? updates.normalized_title : (updates.title !== undefined ? normalizeLessonTitle(title) : current.normalized_title);
    const lessonNumber = updates.lesson_number !== undefined ? (updates.lesson_number === null ? null : Number(updates.lesson_number)) : (updates.lessonNumber !== undefined ? (updates.lessonNumber === null ? null : Number(updates.lessonNumber)) : current.lesson_number);
    const rawPeriod = updates.period_label !== undefined ? updates.period_label : updates.periodLabel;
    const periodLabel = rawPeriod !== undefined ? (rawPeriod ? (normalizePeriodLabel(rawPeriod) || rawPeriod) : null) : current.period_label;
    const startPage = updates.start_page !== undefined ? Number(updates.start_page) : (updates.startPage !== undefined ? Number(updates.startPage) : current.start_page);
    const endPage = updates.end_page !== undefined ? Number(updates.end_page) : (updates.endPage !== undefined ? Number(updates.endPage) : current.end_page);
    const unitTitle = updates.unit_title !== undefined ? updates.unit_title : (updates.unitTitle !== undefined ? updates.unitTitle : current.unit_title);
    const status = updates.status !== undefined ? updates.status : current.status;
    const confidence = updates.confidence !== undefined ? Number(updates.confidence) : current.confidence;
    const detectionMethod = updates.detection_method !== undefined ? updates.detection_method : (updates.detectionMethod !== undefined ? updates.detectionMethod : current.detection_method);
    const evidenceJson = updates.evidence_json !== undefined ? (typeof updates.evidence_json === "string" ? updates.evidence_json : JSON.stringify(updates.evidence_json)) : current.evidence_json;
    const metadataJson = updates.metadata_json !== undefined ? (typeof updates.metadata_json === "string" ? updates.metadata_json : JSON.stringify(updates.metadata_json)) : current.metadata_json;
    const updatedAt = new Date().toISOString();

    this.db.prepare(`
      UPDATE lesson_catalog SET
        title = ?, normalized_title = ?, lesson_number = ?, period_label = ?,
        start_page = ?, end_page = ?, unit_title = ?, status = ?,
        confidence = ?, detection_method = ?, evidence_json = ?, metadata_json = ?, updated_at = ?
      WHERE id = ?
    `).run(
      title, normalizedTitle, lessonNumber, periodLabel,
      startPage, endPage, unitTitle, status,
      confidence, detectionMethod, evidenceJson, metadataJson, updatedAt,
      id
    );

    return this.getCatalogLesson(id);
  }

  deleteCatalogLesson(id) {
    const res = this.db.prepare("DELETE FROM lesson_catalog WHERE id = ?").run(id);
    return res.changes > 0;
  }

  deleteDraftCatalogLessons(textbookId) {
    const rawId = (textbookId && typeof textbookId === "object") ? textbookId.id : textbookId;
    const res = this.db.prepare("DELETE FROM lesson_catalog WHERE textbook_id = ? AND status = 'draft'").run(rawId);
    return res.changes;
  }

  findCatalogLessons(query = {}) {
    let sql = `
      SELECT lc.*, tb.subject, tb.grade, tb.volume, tb.index_revision, bs.name as book_series_name, bs.id as book_series_id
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
    if (query.period_label || query.periodLabel) {
      const p = query.period_label || query.periodLabel;
      const normP = normalizePeriodLabel(p);
      sql += " AND (lc.period_label = ? OR lc.period_label = ? OR lc.period_label LIKE ?)";
      params.push(p, normP, `%${normP}%`);
    }
    if (query.status) {
      sql += " AND lc.status = ?";
      params.push(query.status);
    } else if (!query.includeRejected) {
      sql += " AND (lc.status IS NULL OR lc.status != 'rejected')";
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
      return {
        id: "default_profile",
        defaultGrade: 3,
        default_grade: 3,
        defaultBookSeriesId: "ket-noi-tri-thuc",
        default_book_series_id: "ket-noi-tri-thuc",
        subjectOverrides: {},
        subject_overrides: {}
      };
    }
    let overrides = {};
    try {
      if (row.subject_overrides_json) overrides = JSON.parse(row.subject_overrides_json);
    } catch (_) {}
    return {
      id: row.id,
      defaultGrade: row.default_grade,
      default_grade: row.default_grade,
      defaultBookSeriesId: row.default_book_series_id,
      default_book_series_id: row.default_book_series_id,
      subjectOverrides: overrides,
      subject_overrides: overrides,
      updatedAt: row.updated_at,
      updated_at: row.updated_at
    };
  }

  getActiveProfile() {
    return this.getTeachingProfile();
  }

  updateTeachingProfile(data = {}) {
    const now = new Date().toISOString();
    const current = this.getTeachingProfile();
    const rawGrade = data.defaultGrade !== undefined ? data.defaultGrade : data.default_grade;
    const grade = (rawGrade === null || rawGrade === "") ? null : (rawGrade !== undefined ? Number(rawGrade) : current.defaultGrade);
    const rawSeries = data.defaultBookSeriesId !== undefined ? data.defaultBookSeriesId : data.default_book_series_id;
    const seriesId = (rawSeries === null || rawSeries === "") ? null : (rawSeries !== undefined ? rawSeries : current.defaultBookSeriesId);

    let overrides = current.subjectOverrides || {};
    const inputOverrides = data.subjectOverrides || data.subject_overrides;
    if (inputOverrides && typeof inputOverrides === "object") {
      overrides = {};
      for (const [subjKey, seriesVal] of Object.entries(inputOverrides)) {
        const canonicalKey = normalizeSubjectName(subjKey) || String(subjKey).trim();
        overrides[canonicalKey] = seriesVal;
        if (canonicalKey !== subjKey) {
          overrides[subjKey] = seriesVal;
        }
      }
    }
    const overridesJson = JSON.stringify(overrides);

    this.db.prepare(`
      INSERT OR REPLACE INTO teaching_profiles (id, default_grade, default_book_series_id, subject_overrides_json, updated_at)
      VALUES ('default_profile', ?, ?, ?, ?)
    `).run(grade, seriesId, overridesJson, now);
    return this.getTeachingProfile();
  }

  getTeachingProfileV2(profileId = "default_profile") {
    const row = this.db.prepare("SELECT * FROM teaching_profile_versions WHERE profile_id = ? ORDER BY revision DESC LIMIT 1").get(profileId);
    if (row) {
      try {
        return JSON.parse(row.profile_json);
      } catch (_) {}
    }
    const v1 = this.getTeachingProfile();
    const migrated = migrateTeachingProfileV1ToV2(v1);
    migrated.profileId = profileId;
    return migrated;
  }

  saveTeachingProfileV2(profile = {}) {
    const profileId = (profile && profile.profileId) || "default_profile";
    const current = this.getTeachingProfileV2(profileId) || {};
    const effectiveSpecTeachers = (profile && profile.specialistTeachers !== undefined)
      ? profile.specialistTeachers
      : (current.specialistTeachers || {});
    const effectiveOwnership = {
      ...(current.subjectOwnership || {}),
      ...((profile && profile.subjectOwnership) || {})
    };
    for (const k of Object.keys(effectiveSpecTeachers)) {
      effectiveOwnership[k] = "specialist";
    }

    const merged = {
      ...current,
      ...profile,
      grade: (profile.grade !== undefined && profile.grade !== null) ? profile.grade : current.grade,
      specialistTeachers: effectiveSpecTeachers,
      subjectOwnership: effectiveOwnership,
      subjectBooks: (profile.subjectBooks && Object.keys(profile.subjectBooks).length > 0)
        ? profile.subjectBooks
        : (current.subjectBooks || {})
    };
    const v2 = createTeachingProfileV2(merged);
    v2.profileId = profileId;
    const revision = (current && typeof current.revision === "number" ? current.revision : 0) + 1;
    v2.revision = revision;
    v2.updatedAt = new Date().toISOString();

    const id = crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO teaching_profile_versions (id, profile_id, revision, profile_json, created_at)
      VALUES (?, ?, ?, ?, ?)
    `).run(id, profileId, revision, JSON.stringify(v2), now);

    try {
      if (v2.grade) {
        this.updateTeachingProfile({
          defaultGrade: v2.grade,
          defaultBookSeriesId: v2.subjectBooks && v2.subjectBooks["Toán"] ? v2.subjectBooks["Toán"].series : null,
          subjectOverrides: v2.subjectBooks
        });
      }
    } catch (_) {}

    return v2;
  }

  // --- Subject Templates ---
  saveSubjectTemplate(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const rawSubject = data.subject ? String(data.subject).trim() : "";
    if (!rawSubject) {
      throw new Error("Môn học của mẫu giáo án không được để trống.");
    }
    const canonicalSubject = normalizeSubjectName(rawSubject);
    const subject = canonicalSubject || rawSubject;
    const analyzedJson = typeof data.analyzed === "object" ? JSON.stringify(data.analyzed) : (data.analyzed_json || "{}");
    this.db.prepare(`
      INSERT OR REPLACE INTO subject_templates (
        id, subject, grade_scope, name, docx_path, is_default, analyzed_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, subject, data.grade_scope || data.gradeScope || "", data.name || `Mẫu Word môn ${subject}`,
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

  updateSubjectTemplate(id, updates = {}) {
    const existing = this.getSubjectTemplate(id);
    if (!existing) return null;
    const now = new Date().toISOString();
    const name = updates.name !== undefined ? updates.name : existing.name;
    const rawSubject = updates.subject !== undefined ? updates.subject : existing.subject;
    const subject = normalizeSubjectName(rawSubject) || rawSubject;
    const grade_scope = updates.grade_scope !== undefined ? updates.grade_scope : (updates.gradeScope !== undefined ? updates.gradeScope : existing.grade_scope);
    const docx_path = updates.docx_path !== undefined ? updates.docx_path : (updates.docxPath !== undefined ? updates.docxPath : existing.docx_path);
    const is_default = updates.is_default !== undefined ? (updates.is_default ? 1 : 0) : existing.is_default;
    let analyzed_json = existing.analyzed_json;
    if (updates.analyzed !== undefined) {
      analyzed_json = typeof updates.analyzed === "object" ? JSON.stringify(updates.analyzed) : updates.analyzed;
    } else if (updates.analyzed_json !== undefined) {
      analyzed_json = updates.analyzed_json;
    }

    this.db.prepare(`
      UPDATE subject_templates
      SET name = ?, subject = ?, grade_scope = ?, docx_path = ?, is_default = ?, analyzed_json = ?, updated_at = ?
      WHERE id = ?
    `).run(name, subject, grade_scope, docx_path, is_default, analyzed_json, now, id);

    return this.getSubjectTemplate(id);
  }

  getSubjectTemplateBySubject(subject, grade) {
    if (!subject || typeof subject !== "string") return null;

    const normSubject = normalizeSubjectName(subject);
    const targetIsReinforcement = isReinforcementSubject(subject);
    const hasGrade = grade !== undefined && grade !== null && grade !== "";

    const allRows = this.db.prepare("SELECT * FROM subject_templates").all();
    if (!allRows || allRows.length === 0) return null;

    let bestMatch = null;
    let highestScore = -1;

    for (const row of allRows) {
      const rNorm = normalizeSubjectName(row.subject);
      const tplIsReinforcement = isReinforcementSubject(row.subject) || isReinforcementSubject(row.name);

      // Rule 1: If target subject is core, NEVER select a reinforcement template!
      if (!targetIsReinforcement && tplIsReinforcement) {
        continue;
      }

      // Check grade match
      let gradeScore = 1;
      if (hasGrade) {
        const spec = getTemplateGradeSpecificity(row.grade_scope, grade);
        if (spec <= 0) {
          continue;
        }
        gradeScore = spec;
      }

      // Check subject match
      let subjectScore = 0;
      const isDirectMatch = (rNorm && normSubject && rNorm.toLowerCase() === normSubject.toLowerCase()) || (row.subject === subject);
      const isTnxhMatch = (normSubject === "Tự nhiên và Xã hội") &&
        (/tnxh|tự nhiên\s*(?:và|&)?\s*xã hội/i.test(row.subject) || /tnxh|tự nhiên\s*(?:và|&)?\s*xã hội/i.test(row.name));

      if (isDirectMatch || isTnxhMatch) {
        subjectScore = 100;
        // Rule 2: If target subject is reinforcement, prioritize reinforcement template
        if (targetIsReinforcement && tplIsReinforcement) {
          subjectScore += 500;
        }
      } else {
        // General fallback template check
        const isGeneral = Boolean(
          (row.subject && (row.subject.toLowerCase().includes("chung") || row.subject.toLowerCase() === "general")) ||
          (row.name && row.name.toLowerCase().includes("chung"))
        );
        if (isGeneral && !targetIsReinforcement) {
          subjectScore = 10;
        } else {
          continue;
        }
      }

      const defaultScore = row.is_default ? 5 : 0;
      const totalScore = (subjectScore * 10) + (gradeScore * 10) + defaultScore;

      if (totalScore > highestScore) {
        highestScore = totalScore;
        bestMatch = row;
      } else if (totalScore === highestScore && bestMatch) {
        // If equal score, break tie with updated_at
        if ((row.updated_at || "").localeCompare(bestMatch.updated_at || "") > 0) {
          bestMatch = row;
        }
      }
    }

    if (!bestMatch) return null;

    let analyzed = {};
    if (bestMatch.analyzed_json) {
      try {
        analyzed = typeof bestMatch.analyzed_json === "string" ? JSON.parse(bestMatch.analyzed_json) : bestMatch.analyzed_json;
      } catch (_) {
        analyzed = {};
      }
    }

    return {
      ...bestMatch,
      analyzed
    };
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
    const rawWeek = data.week_number !== undefined ? data.week_number : data.weekNumber;
    const weekNumber = (rawWeek !== undefined && rawWeek !== null) ? Number(rawWeek) : null;

    this.db.prepare(`
      INSERT INTO teaching_schedules (
        id, week_number, start_date, end_date, raw_filename,
        raw_path, file_hash, parse_status, parse_error, parser_version,
        created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id,
      weekNumber,
      data.start_date || data.startDate || "",
      data.end_date || data.endDate || "",
      data.raw_filename || data.rawFilename || "",
      data.raw_path || data.rawPath || "",
      data.file_hash || data.fileHash || "",
      data.parse_status || data.parseStatus || "pending",
      data.parse_error || data.parseError || "",
      data.parser_version || data.parserVersion || "1.0",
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
    // Với foreign_keys = ON và ON DELETE CASCADE, xóa teaching_schedules sẽ tự động cascade xóa items
    this.db.prepare("DELETE FROM teaching_schedules WHERE id = ?").run(id);
    return true;
  }

  updateSchedule(id, updates = {}) {
    const rawId = (id && typeof id === "object") ? id.id : id;
    const current = this.db.prepare("SELECT * FROM teaching_schedules WHERE id = ?").get(rawId);
    if (!current) throw new Error("Không tìm thấy thời khóa biểu.");

    const now = new Date().toISOString();
    const rawWeek = updates.week_number !== undefined ? updates.week_number : updates.weekNumber;
    const weekNumber = rawWeek !== undefined ? (rawWeek === null ? null : Number(rawWeek)) : current.week_number;
    const startDate = updates.start_date !== undefined ? updates.start_date : (updates.startDate !== undefined ? updates.startDate : current.start_date);
    const endDate = updates.end_date !== undefined ? updates.end_date : (updates.endDate !== undefined ? updates.endDate : current.end_date);
    const rawFilename = updates.raw_filename !== undefined ? updates.raw_filename : (updates.rawFilename !== undefined ? updates.rawFilename : current.raw_filename);
    const rawPath = updates.raw_path !== undefined ? updates.raw_path : (updates.rawPath !== undefined ? updates.rawPath : current.raw_path);
    const fileHash = updates.file_hash !== undefined ? updates.file_hash : (updates.fileHash !== undefined ? updates.fileHash : current.file_hash);
    const parseStatus = updates.parse_status !== undefined ? updates.parse_status : (updates.parseStatus !== undefined ? updates.parseStatus : current.parse_status);
    const parseError = updates.parse_error !== undefined ? updates.parse_error : (updates.parseError !== undefined ? updates.parseError : current.parse_error);
    const parserVersion = updates.parser_version !== undefined ? updates.parser_version : (updates.parserVersion !== undefined ? updates.parserVersion : current.parser_version);

    this.db.prepare(`
      UPDATE teaching_schedules SET
        week_number = ?, start_date = ?, end_date = ?, raw_filename = ?,
        raw_path = ?, file_hash = ?, parse_status = ?, parse_error = ?, parser_version = ?,
        updated_at = ?
      WHERE id = ?
    `).run(weekNumber, startDate, endDate, rawFilename, rawPath, fileHash, parseStatus, parseError, parserVersion, now, rawId);

    return this.getSchedule(rawId);
  }

  saveParsedScheduleItems(scheduleId, parseResult = {}, options = {}) {
    const schedule = this.getSchedule(scheduleId);
    if (!schedule) {
      const error = new Error("Không tìm thấy thời khóa biểu.");
      error.code = "SCHEDULE_NOT_FOUND";
      throw error;
    }

    const existingItems = this.getScheduleItems(scheduleId);
    const hasManualMatch = existingItems.some(it => it.match_method === "manual_confirmed");
    const itemIds = existingItems.map(it => it.id);
    let hasGeneratedPlans = false;
    if (itemIds.length > 0) {
      const placeholders = itemIds.map(() => "?").join(",");
      const plans = this.db.prepare(`SELECT count(*) as count FROM generated_lesson_plans WHERE schedule_item_id IN (${placeholders})`).get(...itemIds);
      if (plans && plans.count > 0) hasGeneratedPlans = true;
    }

    if ((hasManualMatch || hasGeneratedPlans) && !options.force) {
      const error = new Error("Thời khóa biểu đã có bài học được xác nhận thủ công hoặc đã sinh giáo án. Sử dụng force=true để ghi đè.");
      error.code = "SCHEDULE_HAS_MANUAL_CHANGES";
      throw error;
    }

    const items = parseResult.items || [];
    const meta = parseResult.schedule || {};
    const parserVersion = parseResult.parserVersion || "schedule-parser-v1";
    const now = new Date().toISOString();

    const rawDb = this.db;
    rawDb.exec("BEGIN IMMEDIATE;");
    try {
      // 1. Delete old items
      rawDb.prepare("DELETE FROM teaching_schedule_items WHERE schedule_id = ?").run(scheduleId);

      // 2. Insert new items
      for (const item of items) {
        this.addScheduleItem(scheduleId, item);
      }

      // 3. Update schedule metadata & status
      const rawMetaWeek = meta.weekNumber !== undefined ? meta.weekNumber : meta.week_number;
      const weekNum = (rawMetaWeek !== undefined && rawMetaWeek !== null) ? Number(rawMetaWeek) : schedule.week_number;
      const startD = meta.startDate || schedule.start_date || "";
      const endD = meta.endDate || schedule.end_date || "";

      rawDb.prepare(`
        UPDATE teaching_schedules SET
          week_number = ?, start_date = ?, end_date = ?,
          parse_status = 'parsed', parse_error = '', parser_version = ?, updated_at = ?
        WHERE id = ?
      `).run(weekNum, startD, endD, parserVersion, now, scheduleId);

      rawDb.exec("COMMIT;");
    } catch (err) {
      try { rawDb.exec("ROLLBACK;"); } catch (_) {}
      this.updateSchedule(scheduleId, { parse_status: "error", parse_error: err.message });
      throw err;
    }

    return this.getSchedule(scheduleId);
  }

  addScheduleItem(scheduleId, item = {}) {
    const id = item.id || crypto.randomUUID();
    const now = new Date().toISOString();

    const subject = item.subject ? String(item.subject).trim() : "";
    if (!subject) {
      throw new Error("subject của tiết học không được để trống.");
    }

    const rawPeriod = item.period_number !== undefined ? item.period_number : item.periodNumber;
    const periodNum = rawPeriod !== undefined ? Number(rawPeriod) : 1;
    if (!Number.isInteger(periodNum) || periodNum <= 0) {
      throw new Error("Số tiết phải là số nguyên dương (> 0).");
    }

    const teacherType = item.teacher_type || item.teacherType || "homeroom";
    if (!["homeroom", "specialist"].includes(teacherType)) {
      throw new Error("teacher_type phải là 'homeroom' hoặc 'specialist'.");
    }

    const rawTitle = item.lesson_title !== undefined ? item.lesson_title : item.lessonTitle;
    if (teacherType === "homeroom") {
      if (!rawTitle || !String(rawTitle).trim()) {
        throw new Error("Tên bài dạy không được để trống đối với giáo viên chủ nhiệm (homeroom).");
      }
    } else {
      if (rawTitle === undefined || rawTitle === null) {
        throw new Error("Tên bài dạy không được là null hoặc undefined đối với giáo viên bộ môn.");
      }
    }
    const lessonTitle = rawTitle !== undefined && rawTitle !== null ? String(rawTitle).trim() : "GVBM dạy";

    const rawParseConf = item.parse_confidence !== undefined ? item.parse_confidence : item.parseConfidence;
    const parseConfidence = rawParseConf !== undefined && rawParseConf !== null ? Number(rawParseConf) : 0;
    if (typeof parseConfidence !== "number" || isNaN(parseConfidence) || parseConfidence < 0 || parseConfidence > 1) {
      throw new Error("parse_confidence phải nằm trong khoảng từ 0 đến 1.");
    }

    const rawMatchConf = item.match_confidence !== undefined ? item.match_confidence : item.matchConfidence;
    const matchConfidence = rawMatchConf !== undefined && rawMatchConf !== null ? Number(rawMatchConf) : 0;
    if (typeof matchConfidence !== "number" || isNaN(matchConfidence) || matchConfidence < 0 || matchConfidence > 1) {
      throw new Error("match_confidence phải nằm trong khoảng từ 0 đến 1.");
    }

    const rawMatchMethod = item.match_method !== undefined ? item.match_method : item.matchMethod;
    const matchMethod = rawMatchMethod || null;
    const rawMatchCandidates = item.match_candidates_json !== undefined
      ? (typeof item.match_candidates_json === "string" ? item.match_candidates_json : JSON.stringify(item.match_candidates_json))
      : (item.matchCandidates !== undefined ? JSON.stringify(item.matchCandidates) : null);

    const rawParseNotes = item.parse_notes !== undefined ? item.parse_notes : item.parseNotes;
    const parseNotes = typeof rawParseNotes === "object" && rawParseNotes !== null
      ? JSON.stringify(rawParseNotes)
      : (rawParseNotes || "");

    this.db.prepare(`
      INSERT INTO teaching_schedule_items (
        id, schedule_id, date, day_of_week, period_number, subject, lesson_title,
        lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id,
        match_confidence, match_method, match_candidates_json,
        parse_confidence, raw_text, parse_notes, status, created_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, scheduleId, item.date || "", item.day_of_week || item.dayOfWeek || "",
      periodNum,
      subject, lessonTitle,
      item.lesson_part || item.lessonPart || "", item.adjustment || "",
      teacherType,
      item.should_generate !== undefined ? (item.should_generate ? 1 : 0) : (item.shouldGenerate !== undefined ? (item.shouldGenerate ? 1 : 0) : 1),
      item.matched_lesson_id || item.matchedLessonId || null,
      matchConfidence,
      matchMethod,
      rawMatchCandidates,
      parseConfidence,
      item.raw_text || item.rawText || "",
      parseNotes,
      item.status || "pending",
      now
    );
    return id;
  }

  updateScheduleItem(itemId, updates = {}) {
    const current = this.db.prepare("SELECT * FROM teaching_schedule_items WHERE id = ?").get(itemId);
    if (!current) throw new Error("Không tìm thấy mục kế hoạch.");

    // Validate period_number > 0 nếu có cập nhật
    let periodNumber = current.period_number;
    const rawPeriod = updates.period_number !== undefined ? updates.period_number : updates.periodNumber;
    if (rawPeriod !== undefined) {
      const p = Number(rawPeriod);
      if (!Number.isInteger(p) || p <= 0) {
        throw new Error("Số tiết phải là số nguyên dương (> 0).");
      }
      periodNumber = p;
    }

    // Validate teacher_type
    let teacherType = current.teacher_type;
    const rawType = updates.teacher_type !== undefined ? updates.teacher_type : updates.teacherType;
    if (rawType !== undefined) {
      if (!["homeroom", "specialist"].includes(rawType)) {
        throw new Error("teacher_type phải là 'homeroom' hoặc 'specialist'.");
      }
      teacherType = rawType;
    }

    // Validate lesson_title
    let lessonTitle = current.lesson_title;
    const rawTitle = updates.lesson_title !== undefined ? updates.lesson_title : updates.lessonTitle;
    if (rawTitle !== undefined) {
      if (teacherType === "homeroom") {
        if (!rawTitle || !String(rawTitle).trim()) {
          throw new Error("Tên bài dạy không được để trống đối với giáo viên chủ nhiệm (homeroom).");
        }
      } else {
        if (rawTitle === null) {
          throw new Error("Tên bài dạy không được là null hoặc undefined đối với giáo viên bộ môn.");
        }
      }
      lessonTitle = String(rawTitle).trim();
    }

    // Validate subject
    let subject = current.subject;
    const rawSubject = updates.subject !== undefined ? updates.subject : updates.subject;
    if (rawSubject !== undefined) {
      if (!rawSubject || !String(rawSubject).trim()) {
        throw new Error("subject của tiết học không được để trống.");
      }
      subject = String(rawSubject).trim();
    }

    // Validate confidences (0..1)
    let matchConfidence = current.match_confidence;
    const rawMatchConf = updates.match_confidence !== undefined ? updates.match_confidence : updates.matchConfidence;
    if (rawMatchConf !== undefined) {
      const mc = Number(rawMatchConf);
      if (typeof mc !== "number" || isNaN(mc) || mc < 0 || mc > 1) {
        throw new Error("match_confidence phải nằm trong khoảng từ 0 đến 1.");
      }
      matchConfidence = mc;
    }

    let parseConfidence = current.parse_confidence !== undefined ? current.parse_confidence : 0;
    const rawParseConf = updates.parse_confidence !== undefined ? updates.parse_confidence : updates.parseConfidence;
    if (rawParseConf !== undefined) {
      const pc = Number(rawParseConf);
      if (typeof pc !== "number" || isNaN(pc) || pc < 0 || pc > 1) {
        throw new Error("parse_confidence phải nằm trong khoảng từ 0 đến 1.");
      }
      parseConfidence = pc;
    }

    const date = updates.date !== undefined ? updates.date : current.date;
    const dayOfWeek = updates.day_of_week !== undefined ? updates.day_of_week : (updates.dayOfWeek !== undefined ? updates.dayOfWeek : current.day_of_week);
    const lessonPart = updates.lesson_part !== undefined ? updates.lesson_part : (updates.lessonPart !== undefined ? updates.lessonPart : current.lesson_part);
    const adjustment = updates.adjustment !== undefined ? updates.adjustment : current.adjustment;
    const shouldGen = updates.should_generate !== undefined ? (updates.should_generate ? 1 : 0) : (updates.shouldGenerate !== undefined ? (updates.shouldGenerate ? 1 : 0) : current.should_generate);
    const matchedLessonId = updates.matched_lesson_id !== undefined ? updates.matched_lesson_id : (updates.matchedLessonId !== undefined ? updates.matchedLessonId : current.matched_lesson_id);
    const rawText = updates.raw_text !== undefined ? updates.raw_text : (updates.rawText !== undefined ? updates.rawText : current.raw_text);
    const parseNotes = updates.parse_notes !== undefined ? updates.parse_notes : (updates.parseNotes !== undefined ? updates.parseNotes : current.parse_notes);
    const status = updates.status !== undefined ? updates.status : current.status;
    const matchMethod = updates.match_method !== undefined ? updates.match_method : (updates.matchMethod !== undefined ? updates.matchMethod : current.match_method);
    const matchCandidatesJson = updates.match_candidates_json !== undefined ? (typeof updates.match_candidates_json === "string" ? updates.match_candidates_json : JSON.stringify(updates.match_candidates_json)) : (updates.matchCandidates !== undefined ? JSON.stringify(updates.matchCandidates) : current.match_candidates_json);

    this.db.prepare(`
      UPDATE teaching_schedule_items SET
        date = ?, day_of_week = ?, period_number = ?, subject = ?, lesson_title = ?,
        lesson_part = ?, adjustment = ?, teacher_type = ?, should_generate = ?,
        matched_lesson_id = ?, match_confidence = ?, match_method = ?, match_candidates_json = ?,
        parse_confidence = ?, raw_text = ?, parse_notes = ?, status = ?
      WHERE id = ?
    `).run(
      date, dayOfWeek, periodNumber, subject, lessonTitle,
      lessonPart, adjustment, teacherType, shouldGen,
      matchedLessonId, matchConfidence, matchMethod, matchCandidatesJson,
      parseConfidence, rawText, parseNotes, status, itemId
    );

    return this.db.prepare("SELECT * FROM teaching_schedule_items WHERE id = ?").get(itemId);
  }

  getScheduleItems(scheduleId) {
    return this.db.prepare("SELECT * FROM teaching_schedule_items WHERE schedule_id = ? ORDER BY rowid ASC").all(scheduleId);
  }

  getScheduleItem(id) {
    return this.db.prepare("SELECT * FROM teaching_schedule_items WHERE id = ?").get(id) || null;
  }

  // --- Generated Lesson Plans ---
  saveGeneratedLessonPlan(data = {}) {
    const scheduleItemId = data.schedule_item_id || data.scheduleItemId || null;
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const createdAt = data.created_at || now;
    const planJson = typeof data.plan === "object" ? JSON.stringify(data.plan) : (data.plan_json || "{}");
    const rawWarnings = data.qa_warnings !== undefined ? data.qa_warnings : data.qaWarnings;
    const warningsJson = rawWarnings !== undefined && rawWarnings !== null && typeof rawWarnings === "object"
      ? JSON.stringify(rawWarnings)
      : (data.qa_warnings_json || "[]");
    const qaStatus = data.qa_status !== undefined
      ? data.qa_status
      : (data.qaStatus !== undefined ? data.qaStatus : "passed");
    const docxPath = data.docx_artifact_path || data.docxArtifactPath || "";
    const renderMetadata = data.docx_render_metadata_json !== undefined
      ? (typeof data.docx_render_metadata_json === "string" ? data.docx_render_metadata_json : JSON.stringify(data.docx_render_metadata_json))
      : (data.renderMetadata !== undefined ? (typeof data.renderMetadata === "string" ? data.renderMetadata : JSON.stringify(data.renderMetadata)) : null);
    const subject = data.subject || "";
    const grade = Number(data.grade) || 1;
    const bookSeriesId = data.book_series_id || data.bookSeriesId || "";
    const lessonTitle = data.lesson_title || data.lessonTitle || "";
    const lessonPart = data.lesson_part || data.lessonPart || "";

    if (scheduleItemId) {
      this.db.prepare(`
        INSERT INTO generated_lesson_plans (
          id, schedule_item_id, subject, grade, book_series_id, lesson_title,
          lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(schedule_item_id) WHERE schedule_item_id IS NOT NULL DO UPDATE SET
          subject = excluded.subject,
          grade = excluded.grade,
          book_series_id = excluded.book_series_id,
          lesson_title = excluded.lesson_title,
          lesson_part = excluded.lesson_part,
          plan_json = excluded.plan_json,
          qa_status = excluded.qa_status,
          qa_warnings_json = excluded.qa_warnings_json,
          qa_review_approved_at = NULL,
          qa_review_notes = NULL,
          docx_artifact_path = CASE WHEN excluded.docx_artifact_path != '' THEN excluded.docx_artifact_path ELSE generated_lesson_plans.docx_artifact_path END,
          docx_render_metadata_json = CASE WHEN excluded.docx_render_metadata_json IS NOT NULL THEN excluded.docx_render_metadata_json ELSE generated_lesson_plans.docx_render_metadata_json END,
          updated_at = excluded.updated_at
      `).run(
        id, scheduleItemId,
        subject, grade, bookSeriesId,
        lessonTitle, lessonPart,
        planJson, qaStatus, warningsJson,
        docxPath, renderMetadata,
        createdAt, now
      );
      const row = this.db.prepare("SELECT id FROM generated_lesson_plans WHERE schedule_item_id = ?").get(scheduleItemId);
      return row ? row.id : id;
    } else {
      this.db.prepare(`
        INSERT INTO generated_lesson_plans (
          id, schedule_item_id, subject, grade, book_series_id, lesson_title,
          lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, created_at, updated_at
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
        ON CONFLICT(id) DO UPDATE SET
          subject = excluded.subject,
          grade = excluded.grade,
          book_series_id = excluded.book_series_id,
          lesson_title = excluded.lesson_title,
          lesson_part = excluded.lesson_part,
          plan_json = excluded.plan_json,
          qa_status = excluded.qa_status,
          qa_warnings_json = excluded.qa_warnings_json,
          qa_review_approved_at = NULL,
          qa_review_notes = NULL,
          docx_artifact_path = CASE WHEN excluded.docx_artifact_path != '' THEN excluded.docx_artifact_path ELSE generated_lesson_plans.docx_artifact_path END,
          docx_render_metadata_json = CASE WHEN excluded.docx_render_metadata_json IS NOT NULL THEN excluded.docx_render_metadata_json ELSE generated_lesson_plans.docx_render_metadata_json END,
          updated_at = excluded.updated_at
      `).run(
        id, null,
        subject, grade, bookSeriesId,
        lessonTitle, lessonPart,
        planJson, qaStatus, warningsJson,
        docxPath, renderMetadata,
        createdAt, now
      );
      return id;
    }
  }

  upsertGeneratedLessonPlan(data = {}) {
    return this.saveGeneratedLessonPlan(data);
  }

  updateGeneratedLessonPlanDocx(idOrScheduleItemId, docxArtifactPathOrOptions = {}, maybeRenderMetadata) {
    let docxArtifactPath = null;
    let renderMetadata = null;

    if (typeof docxArtifactPathOrOptions === "string" || docxArtifactPathOrOptions === null) {
      docxArtifactPath = docxArtifactPathOrOptions;
      renderMetadata = maybeRenderMetadata;
    } else if (docxArtifactPathOrOptions && typeof docxArtifactPathOrOptions === "object") {
      docxArtifactPath = docxArtifactPathOrOptions.docxArtifactPath;
      renderMetadata = docxArtifactPathOrOptions.renderMetadata;
    }

    const metaStr = renderMetadata !== undefined
      ? (typeof renderMetadata === "string" ? renderMetadata : JSON.stringify(renderMetadata))
      : null;
    return this.db.prepare(`
      UPDATE generated_lesson_plans
      SET docx_artifact_path = ?,
          docx_render_metadata_json = ?
      WHERE id = ? OR schedule_item_id = ?
    `).run(docxArtifactPath || null, metaStr, idOrScheduleItemId, idOrScheduleItemId);
  }

  approveGeneratedLessonPlanQaReview(idOrScheduleItemId, notes = null) {
    const now = new Date().toISOString();
    return this.db.prepare(`
      UPDATE generated_lesson_plans
      SET qa_review_approved_at = ?,
          qa_review_notes = ?
      WHERE id = ? OR schedule_item_id = ?
    `).run(now, notes, idOrScheduleItemId, idOrScheduleItemId);
  }

  getGeneratedLessonPlan(id) {
    const row = this.db.prepare("SELECT * FROM generated_lesson_plans WHERE id = ?").get(id);
    if (!row) return null;
    let plan = {};
    let qaWarnings = [];
    let renderMetadata = null;
    try { if (row.plan_json) plan = JSON.parse(row.plan_json); } catch (_) {}
    try { if (row.qa_warnings_json) qaWarnings = JSON.parse(row.qa_warnings_json); } catch (_) {}
    try { if (row.docx_render_metadata_json) renderMetadata = JSON.parse(row.docx_render_metadata_json); } catch (_) {}
    return {
      ...row,
      plan,
      qaWarnings,
      renderMetadata,
      qaReviewApprovedAt: row.qa_review_approved_at || null,
      qaReviewNotes: row.qa_review_notes || null,
      approvedQaReview: Boolean(row.qa_review_approved_at)
    };
  }

  getGeneratedLessonPlanByScheduleItem(scheduleItemId) {
    const row = this.db.prepare("SELECT * FROM generated_lesson_plans WHERE schedule_item_id = ?").get(scheduleItemId);
    if (!row) return null;
    let plan = {};
    let qaWarnings = [];
    let renderMetadata = null;
    try { if (row.plan_json) plan = JSON.parse(row.plan_json); } catch (_) {}
    try { if (row.qa_warnings_json) qaWarnings = JSON.parse(row.qa_warnings_json); } catch (_) {}
    try { if (row.docx_render_metadata_json) renderMetadata = JSON.parse(row.docx_render_metadata_json); } catch (_) {}
    return {
      ...row,
      plan,
      qaWarnings,
      renderMetadata,
      qaReviewApprovedAt: row.qa_review_approved_at || null,
      qaReviewNotes: row.qa_review_notes || null,
      approvedQaReview: Boolean(row.qa_review_approved_at)
    };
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
      let renderMetadata = null;
      try { if (r.plan_json) plan = JSON.parse(r.plan_json); } catch (_) {}
      try { if (r.qa_warnings_json) qaWarnings = JSON.parse(r.qa_warnings_json); } catch (_) {}
      try { if (r.docx_render_metadata_json) renderMetadata = JSON.parse(r.docx_render_metadata_json); } catch (_) {}
      return {
        ...r,
        plan,
        qaWarnings,
        renderMetadata,
        qaReviewApprovedAt: r.qa_review_approved_at || null,
        qaReviewNotes: r.qa_review_notes || null,
        approvedQaReview: Boolean(r.qa_review_approved_at)
      };
    });
  }

  // --- Teaching Schedule Export CRUD ---
  saveScheduleExport(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const scheduleId = data.schedule_id || data.scheduleId;
    const status = data.status || "completed";
    const zipPath = data.zip_artifact_path || data.zipArtifactPath || null;
    const manifestJson = data.manifest_json || (data.manifest ? JSON.stringify(data.manifest) : null);
    const zipSha256 = data.zip_sha256 || data.zipSha256 || null;
    const scheduleSnapshotHash = data.schedule_snapshot_hash || data.scheduleSnapshotHash || null;
    const errorJson = data.error_json || (data.error ? JSON.stringify(data.error) : null);

    this.db.prepare(`
      INSERT INTO teaching_schedule_exports (
        id, schedule_id, status, zip_artifact_path, manifest_json, zip_sha256,
        schedule_snapshot_hash, error_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(schedule_id) DO UPDATE SET
        status = excluded.status,
        zip_artifact_path = excluded.zip_artifact_path,
        manifest_json = excluded.manifest_json,
        zip_sha256 = excluded.zip_sha256,
        schedule_snapshot_hash = excluded.schedule_snapshot_hash,
        error_json = excluded.error_json,
        updated_at = excluded.updated_at
    `).run(
      id, scheduleId, status, zipPath, manifestJson, zipSha256,
      scheduleSnapshotHash, errorJson, now, now
    );

    return this.getScheduleExport(scheduleId);
  }

  getScheduleExport(scheduleId) {
    const row = this.db.prepare("SELECT * FROM teaching_schedule_exports WHERE schedule_id = ?").get(scheduleId);
    if (!row) return null;
    let manifest = null;
    let error = null;
    try { if (row.manifest_json) manifest = JSON.parse(row.manifest_json); } catch (_) {}
    try { if (row.error_json) error = JSON.parse(row.error_json); } catch (_) {}
    return { ...row, manifest, error };
  }

  deleteScheduleExport(scheduleId) {
    return this.db.prepare("DELETE FROM teaching_schedule_exports WHERE schedule_id = ?").run(scheduleId);
  }

  // --- Week Runs V2 CRUD ---
  createWeekRun(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    this.db.prepare(`
      INSERT INTO week_runs (
        id, schedule_id, profile_id, profile_snapshot_json, status, stage,
        file_hash, idempotency_key, week_number, start_date, end_date,
        lock_token, lease_expires_at, heartbeat_at, generation_token,
        progress_json, diagnostics_json, error_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id,
      data.scheduleId || data.schedule_id || null,
      data.profileId || data.profile_id || null,
      data.profileSnapshot ? JSON.stringify(data.profileSnapshot) : (data.profile_snapshot_json || null),
      data.status || "queued",
      data.stage || "parsing",
      data.fileHash || data.file_hash || null,
      data.idempotencyKey || data.idempotency_key || null,
      data.weekNumber || data.week_number || null,
      data.startDate || data.start_date || null,
      data.endDate || data.end_date || null,
      data.lockToken || data.lock_token || null,
      data.leaseExpiresAt || data.lease_expires_at || null,
      data.heartbeatAt || data.heartbeat_at || now,
      data.generationToken || data.generation_token || crypto.randomUUID(),
      data.progress ? JSON.stringify(data.progress) : (data.progress_json || "{}"),
      data.diagnostics ? JSON.stringify(data.diagnostics) : (data.diagnostics_json || "{}"),
      data.error ? JSON.stringify(data.error) : (data.error_json || null),
      now,
      now
    );
    return this.getWeekRun(id);
  }

  getWeekRun(id) {
    const row = this.db.prepare("SELECT * FROM week_runs WHERE id = ?").get(id);
    if (!row) return null;
    let profileSnapshot = null;
    let progress = {};
    let diagnostics = {};
    let error = null;
    try { if (row.profile_snapshot_json) profileSnapshot = JSON.parse(row.profile_snapshot_json); } catch (_) {}
    try { if (row.progress_json) progress = JSON.parse(row.progress_json); } catch (_) {}
    try { if (row.diagnostics_json) diagnostics = JSON.parse(row.diagnostics_json); } catch (_) {}
    try { if (row.error_json) error = JSON.parse(row.error_json); } catch (_) {}
    return {
      ...row,
      weekNumber: row.week_number,
      startDate: row.start_date,
      endDate: row.end_date,
      profileId: row.profile_id,
      scheduleId: row.schedule_id,
      profileSnapshot,
      progress,
      diagnostics,
      error
    };
  }

  updateWeekRun(id, updates = {}) {
    const existing = this.getWeekRun(id);
    if (!existing) return null;
    const now = new Date().toISOString();

    const status = updates.status !== undefined ? updates.status : existing.status;
    const stage = updates.stage !== undefined ? updates.stage : existing.stage;
    const weekNumber = updates.weekNumber !== undefined ? updates.weekNumber : (updates.week_number !== undefined ? updates.week_number : existing.week_number);
    const startDate = updates.startDate !== undefined ? updates.startDate : (updates.start_date !== undefined ? updates.start_date : existing.start_date);
    const endDate = updates.endDate !== undefined ? updates.endDate : (updates.end_date !== undefined ? updates.end_date : existing.end_date);
    const lockToken = updates.lockToken !== undefined ? updates.lockToken : existing.lock_token;
    const leaseExpiresAt = updates.leaseExpiresAt !== undefined ? updates.leaseExpiresAt : existing.lease_expires_at;
    const heartbeatAt = updates.heartbeatAt !== undefined ? updates.heartbeatAt : existing.heartbeat_at;
    const generationToken = updates.generationToken !== undefined ? updates.generationToken : existing.generation_token;
    const progressJson = updates.progress !== undefined ? JSON.stringify(updates.progress) : (updates.progress_json !== undefined ? updates.progress_json : existing.progress_json);
    const diagnosticsJson = updates.diagnostics !== undefined ? JSON.stringify(updates.diagnostics) : (updates.diagnostics_json !== undefined ? updates.diagnostics_json : existing.diagnostics_json);
    const errorJson = updates.error !== undefined ? (updates.error ? JSON.stringify(updates.error) : null) : (updates.error_json !== undefined ? updates.error_json : existing.error_json);

    this.db.prepare(`
      UPDATE week_runs SET
        status = ?, stage = ?, week_number = ?, start_date = ?, end_date = ?,
        lock_token = ?, lease_expires_at = ?, heartbeat_at = ?,
        generation_token = ?, progress_json = ?, diagnostics_json = ?,
        error_json = ?, updated_at = ?
      WHERE id = ?
    `).run(
      status, stage, weekNumber, startDate, endDate, lockToken,
      leaseExpiresAt, heartbeatAt, generationToken, progressJson,
      diagnosticsJson, errorJson, now, id
    );

    return this.getWeekRun(id);
  }

  findWeekRunByIdempotency(key) {
    if (!key) return null;
    const row = this.db.prepare("SELECT id FROM week_runs WHERE idempotency_key = ? ORDER BY created_at DESC LIMIT 1").get(key);
    return row ? this.getWeekRun(row.id) : null;
  }

  findWeekRunByFileHash(fileHash) {
    if (!fileHash) return null;
    const row = this.db.prepare("SELECT id FROM week_runs WHERE file_hash = ? AND status != 'failed' AND status != 'cancelled' ORDER BY created_at DESC LIMIT 1").get(fileHash);
    return row ? this.getWeekRun(row.id) : null;
  }

  listWeekRuns({ limit = 20 } = {}) {
    const rows = this.db.prepare("SELECT id FROM week_runs ORDER BY created_at DESC LIMIT ?").all(limit);
    return rows.map(r => this.getWeekRun(r.id)).filter(Boolean);
  }

  createWeekRunItem(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();

    let existingMeta = {};
    if (data.metadata && typeof data.metadata === "object") {
      existingMeta = { ...data.metadata };
    } else if (typeof data.metadata_json === "string" && data.metadata_json.trim()) {
      try { existingMeta = JSON.parse(data.metadata_json); } catch (_) {}
    }

    const status = data.status || "pending";
    const lessonTitle = data.lessonTitle || data.lesson_title || "";
    const metadataObj = {
      ...existingMeta,
      tags: Array.isArray(data.tags)
        ? [...data.tags]
        : (Array.isArray(existingMeta.tags) ? [...existingMeta.tags] : []),
      parsedAdjustments: data.parsedAdjustments !== undefined
        ? data.parsedAdjustments
        : (existingMeta.parsedAdjustments !== undefined ? existingMeta.parsedAdjustments : null),
      lessonNumber: data.lessonNumber !== undefined
        ? data.lessonNumber
        : (data.lesson_number !== undefined
            ? data.lesson_number
            : (existingMeta.lessonNumber !== undefined ? existingMeta.lessonNumber : null)),
      sourcePolicy: data.sourcePolicy !== undefined
        ? data.sourcePolicy
        : (data.source_policy !== undefined
            ? data.source_policy
            : (existingMeta.sourcePolicy !== undefined ? existingMeta.sourcePolicy : null)),
      generationPolicy: data.generationPolicy !== undefined
        ? data.generationPolicy
        : (data.generation_policy !== undefined
            ? data.generation_policy
            : (existingMeta.generationPolicy !== undefined
                ? existingMeta.generationPolicy
                : (status === "skipped_specialist" ? "SKIP_SPECIALIST" : "GENERATE"))),
      originalLessonTitle: data.originalLessonTitle !== undefined
        ? data.originalLessonTitle
        : (data.original_lesson_title !== undefined
            ? data.original_lesson_title
            : (existingMeta.originalLessonTitle !== undefined ? existingMeta.originalLessonTitle : lessonTitle)),
      rawAdjustment: data.rawAdjustment !== undefined
        ? data.rawAdjustment
        : (data.rawAdjustments !== undefined
            ? data.rawAdjustments
            : (data.raw_adjustment !== undefined
                ? data.raw_adjustment
                : (existingMeta.rawAdjustment !== undefined ? existingMeta.rawAdjustment : "")))
    };
    const metadataJson = JSON.stringify(metadataObj);

    this.db.prepare(`
      INSERT INTO week_run_items (
        id, run_id, schedule_item_id, teaching_date, day_of_week,
        schedule_period, canonical_subject, original_subject, lesson_title,
        lesson_part, lesson_type, status, source_bundle_json,
        lesson_blueprint_json, generated_plan_id, docx_artifact_id,
        attempts, blocked_reason, input_signature, metadata_json, created_at, updated_at
      ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    `).run(
      id,
      data.runId || data.run_id,
      data.scheduleItemId || data.schedule_item_id || null,
      data.teachingDate || data.teaching_date || null,
      data.dayOfWeek || data.day_of_week || null,
      data.schedulePeriod || data.schedule_period || null,
      data.canonicalSubject || data.canonical_subject || "",
      data.originalSubject || data.original_subject || "",
      lessonTitle,
      data.lessonPart || data.lesson_part || null,
      data.lessonType || data.lesson_type || "concept",
      status,
      data.sourceBundle ? JSON.stringify(data.sourceBundle) : (data.source_bundle_json || null),
      data.lessonBlueprint ? JSON.stringify(data.lessonBlueprint) : (data.lesson_blueprint_json || null),
      data.generatedPlanId || data.generated_plan_id || null,
      data.docxArtifactId || data.docx_artifact_id || null,
      data.attempts || 0,
      data.blockedReason || data.blocked_reason || null,
      data.inputSignature || data.input_signature || null,
      metadataJson,
      now,
      now
    );
    return this.getWeekRunItem(id);
  }

  _formatWeekRunItemRow(row) {
    if (!row) return null;
    let sourceBundle = null;
    let lessonBlueprint = null;
    let metadata = {};
    try { if (row.source_bundle_json) sourceBundle = JSON.parse(row.source_bundle_json); } catch (_) {}
    try { if (row.lesson_blueprint_json) lessonBlueprint = JSON.parse(row.lesson_blueprint_json); } catch (_) {}
    try { if (row.metadata_json) metadata = JSON.parse(row.metadata_json); } catch (_) {}

    const tags = Array.isArray(metadata.tags) ? metadata.tags : [];
    const parsedAdjustments = metadata.parsedAdjustments !== undefined ? metadata.parsedAdjustments : null;
    const lessonNumber = metadata.lessonNumber !== undefined ? metadata.lessonNumber : null;
    const sourcePolicy = metadata.sourcePolicy !== undefined ? metadata.sourcePolicy : null;
    const generationPolicy = metadata.generationPolicy || (row.status === "skipped_specialist" ? "SKIP_SPECIALIST" : "GENERATE");
    const originalLessonTitle = metadata.originalLessonTitle || row.lesson_title || "";
    const rawAdjustment = metadata.rawAdjustment || "";

    return {
      ...row,
      runId: row.run_id,
      scheduleItemId: row.schedule_item_id,
      teachingDate: row.teaching_date,
      dayOfWeek: row.day_of_week,
      schedulePeriod: row.schedule_period,
      canonicalSubject: row.canonical_subject,
      originalSubject: row.original_subject,
      lessonTitle: row.lesson_title,
      normalizedLessonTitle: row.lesson_title,
      originalLessonTitle,
      lessonNumber,
      lessonPart: row.lesson_part,
      lessonType: row.lesson_type,
      generatedPlanId: row.generated_plan_id,
      docxArtifactId: row.docx_artifact_id,
      blockedReason: row.blocked_reason,
      inputSignature: row.input_signature,
      tags,
      parsedAdjustments,
      sourcePolicy,
      source_policy: sourcePolicy,
      generationPolicy,
      generation_policy: generationPolicy,
      rawAdjustment,
      isSpecialist: generationPolicy === "SKIP_SPECIALIST" || row.status === "skipped_specialist",
      sourceBundle,
      lessonBlueprint
    };
  }

  getWeekRunItem(id) {
    const row = this.db.prepare("SELECT * FROM week_run_items WHERE id = ?").get(id);
    return this._formatWeekRunItemRow(row);
  }

  getWeekRunItems(runId) {
    const rows = this.db.prepare("SELECT rowid AS _rowid, * FROM week_run_items WHERE run_id = ?").all(runId);

    const getDayRank = (dayStr) => {
      if (!dayStr || typeof dayStr !== "string") return 99;
      const d = dayStr.normalize("NFC").toLowerCase().trim();
      if (/^(?:thứ\s*(?:hai|2)|t2|hai|monday)\b/.test(d)) return 1;
      if (/^(?:thứ\s*(?:ba|3)|t3|ba|tuesday)\b/.test(d)) return 2;
      if (/^(?:thứ\s*(?:tư|tu|4)|t4|tư|tu|wednesday)\b/.test(d)) return 3;
      if (/^(?:thứ\s*(?:năm|nam|5)|t5|năm|nam|thursday)\b/.test(d)) return 4;
      if (/^(?:thứ\s*(?:sáu|sau|6)|t6|sáu|sau|friday)\b/.test(d)) return 5;
      if (/^(?:thứ\s*(?:bảy|bay|7)|t7|bảy|bay|saturday)\b/.test(d)) return 6;
      if (/^(?:chủ\s*nhật|chu\s*nhat|cn|sunday)\b/.test(d)) return 7;
      return 99;
    };

    const normalizeDateKey = (dateStr) => {
      if (!dateStr || typeof dateStr !== "string") return "";
      const s = dateStr.trim();
      if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
      const m = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})$/);
      if (m) {
        return `${m[3]}-${m[2].padStart(2, "0")}-${m[1].padStart(2, "0")}`;
      }
      return "";
    };

    rows.sort((a, b) => {
      const dateA = normalizeDateKey(a.teaching_date);
      const dateB = normalizeDateKey(b.teaching_date);
      if (dateA && dateB && dateA !== dateB) {
        return dateA.localeCompare(dateB);
      }
      const rankA = getDayRank(a.day_of_week);
      const rankB = getDayRank(b.day_of_week);
      if (rankA !== rankB) {
        return rankA - rankB;
      }
      const periodA = Number(a.schedule_period) || 0;
      const periodB = Number(b.schedule_period) || 0;
      if (periodA !== periodB) {
        return periodA - periodB;
      }
      return (a._rowid || 0) - (b._rowid || 0);
    });

    return rows.map(r => {
      const { _rowid, ...cleanRow } = r;
      return this._formatWeekRunItemRow(cleanRow);
    });
  }

  updateWeekRunItem(id, updates = {}) {
    const existing = this.getWeekRunItem(id);
    if (!existing) return null;
    const now = new Date().toISOString();

    const status = updates.status !== undefined ? updates.status : existing.status;
    const sourceBundleJson = updates.sourceBundle !== undefined ? JSON.stringify(updates.sourceBundle) : (updates.source_bundle_json !== undefined ? updates.source_bundle_json : existing.source_bundle_json);
    const lessonBlueprintJson = updates.lessonBlueprint !== undefined ? JSON.stringify(updates.lessonBlueprint) : (updates.lesson_blueprint_json !== undefined ? updates.lesson_blueprint_json : existing.lesson_blueprint_json);
    const generatedPlanId = updates.generatedPlanId !== undefined ? updates.generatedPlanId : existing.generated_plan_id;
    const docxArtifactId = updates.docxArtifactId !== undefined ? updates.docxArtifactId : existing.docx_artifact_id;
    const attempts = updates.attempts !== undefined ? updates.attempts : existing.attempts;
    const blockedReason = updates.blockedReason !== undefined ? updates.blockedReason : existing.blocked_reason;
    const inputSignature = updates.inputSignature !== undefined ? updates.inputSignature : existing.input_signature;
    const metadataJson = updates.metadata !== undefined
      ? JSON.stringify(updates.metadata)
      : (updates.metadata_json !== undefined ? updates.metadata_json : existing.metadata_json);

    this.db.prepare(`
      UPDATE week_run_items SET
        status = ?, source_bundle_json = ?, lesson_blueprint_json = ?,
        generated_plan_id = ?, docx_artifact_id = ?, attempts = ?,
        blocked_reason = ?, input_signature = ?, metadata_json = ?, updated_at = ?
      WHERE id = ?
    `).run(
      status, sourceBundleJson, lessonBlueprintJson, generatedPlanId,
      docxArtifactId, attempts, blockedReason, inputSignature, metadataJson, now, id
    );

    return this.getWeekRunItem(id);
  }

  saveLessonGroupBlueprint(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const blueprintJson = data.blueprint ? JSON.stringify(data.blueprint) : (data.blueprint_json || "{}");
    this.db.prepare(`
      INSERT INTO lesson_group_blueprints (id, run_id, subject, group_key, title, blueprint_json, created_at, updated_at)
      VALUES (?, ?, ?, ?, ?, ?, ?, ?)
      ON CONFLICT(id) DO UPDATE SET
        blueprint_json = excluded.blueprint_json,
        updated_at = excluded.updated_at
    `).run(
      id, data.runId || data.run_id, data.subject, data.groupKey || data.group_key,
      data.title, blueprintJson, now, now
    );
    return id;
  }

  getLessonGroupBlueprints(runId) {
    const rows = this.db.prepare("SELECT * FROM lesson_group_blueprints WHERE run_id = ?").all(runId);
    return rows.map(r => {
      let blueprint = {};
      try { if (r.blueprint_json) blueprint = JSON.parse(r.blueprint_json); } catch (_) {}
      return { ...r, blueprint };
    });
  }

  saveGenerationDecision(data = {}) {
    const id = data.id || crypto.randomUUID();
    const now = new Date().toISOString();
    const decisionJson = data.decision ? JSON.stringify(data.decision) : (data.decision_json || "{}");
    this.db.prepare(`
      INSERT INTO generation_decisions (id, run_id, issue_id, expected_revision, decision_json, fingerprint, resolved_at)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(
      id, data.runId || data.run_id, data.issueId || data.issue_id,
      data.expectedRevision || data.expected_revision || 1,
      decisionJson, data.fingerprint || null, now
    );
    return id;
  }

  getGenerationDecisions(runId) {
    const rows = this.db.prepare("SELECT * FROM generation_decisions WHERE run_id = ? ORDER BY resolved_at ASC").all(runId);
    return rows.map(r => {
      let decision = {};
      try { if (r.decision_json) decision = JSON.parse(r.decision_json); } catch (_) {}
      return { ...r, decision };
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

module.exports = { TeacherDatabase, getTeacherDatabase, DB_SCHEMA_VERSION };
