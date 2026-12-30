using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Profile;
using Microsoft.Data.Sqlite;

namespace AiOffice.Core.Teacher.Db
{
    /// <summary>
    /// SQLite repository implementing full schema parity (user_version = 11, 38 SQLite tables including FTS5)
    /// compatible with %LOCALAPPDATA%\OfficeGemini\Teacher\db\teacher.db.
    /// </summary>
    public sealed class TeacherDbContext : IDisposable
    {
        public const int DbSchemaVersion = 11;
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
        private readonly object _syncLock = new object();
        private readonly SqliteConnection _connection;

        static TeacherDbContext()
        {
            SqliteNativeBootstrap.EnsureInitialized();
        }

        public TeacherStorage Storage { get; }
        public string DbPath { get; }

        public TeacherDbContext(string? dbPath = null, TeacherStorage? storage = null)
        {
            Storage = storage ?? new TeacherStorage();
            DbPath = string.IsNullOrWhiteSpace(dbPath) ? Storage.Paths.DbFile : dbPath!;
            var parent = Path.GetDirectoryName(DbPath);
            if (!string.IsNullOrWhiteSpace(parent)) Directory.CreateDirectory(parent!);

            var csb = new SqliteConnectionStringBuilder
            {
                DataSource = DbPath,
                Mode = SqliteOpenMode.ReadWriteCreate,
                Pooling = false
            };
            _connection = new SqliteConnection(csb.ToString());
            _connection.Open();
            ExecNonQuery("PRAGMA foreign_keys = ON;");
            RunMigrations();
        }

        public void Dispose()
        {
            lock (_syncLock)
            {
                _connection.Dispose();
            }
        }

        public int GetUserVersion()
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "PRAGMA user_version;";
                var res = cmd.ExecuteScalar();
                return res != null && res != DBNull.Value ? Convert.ToInt32(res) : 0;
            }
        }

        public List<string> ListSqliteTableNames()
        {
            lock (_syncLock)
            {
                var names = new List<string>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT name FROM sqlite_master WHERE type='table' AND name NOT LIKE 'sqlite_%' ORDER BY name;";
                using var reader = cmd.ExecuteReader();
                while (reader.Read()) names.Add(reader.GetString(0));
                return names;
            }
        }

        private void RunMigrations()
        {
            lock (_syncLock)
            {
                var current = GetUserVersion();
                if (current < 1) ExecuteAtomicMigration(1, Migration0To1);
                if (current < 2) ExecuteAtomicMigration(2, Migration1To2);
                if (current < 3) ExecuteAtomicMigration(3, Migration2To3);
                if (current < 4) ExecuteAtomicMigration(4, Migration3To4);
                if (current < 5) ExecuteAtomicMigration(5, Migration4To5);
                if (current < 6) ExecuteAtomicMigration(6, Migration5To6);
                if (current < 7) ExecuteAtomicMigration(7, Migration6To7);
                if (current < 8) ExecuteAtomicMigration(8, Migration7To8);
                if (current < 9) ExecuteAtomicMigration(9, Migration8To9);
                if (current < 10) ExecuteAtomicMigration(10, Migration9To10);
                if (current < 11) ExecuteAtomicMigration(11, Migration10To11);

                EnsureColumn("week_run_items", "metadata_json", "TEXT");
            }
        }

        private void ExecuteAtomicMigration(int targetVersion, Action migrateAction)
        {
            ExecNonQuery("PRAGMA foreign_keys = OFF;");
            ExecNonQuery("BEGIN IMMEDIATE;");
            try
            {
                migrateAction();
                using (var fkCmd = _connection.CreateCommand())
                {
                    fkCmd.CommandText = "PRAGMA foreign_key_check;";
                    using var r = fkCmd.ExecuteReader();
                    if (r.Read())
                    {
                        throw new InvalidOperationException($"Vi phạm foreign key sau migration v{targetVersion}.");
                    }
                }
                ExecNonQuery($"PRAGMA user_version = {targetVersion};");
                ExecNonQuery("COMMIT;");
            }
            catch
            {
                try { ExecNonQuery("ROLLBACK;"); } catch { }
                throw;
            }
            finally
            {
                ExecNonQuery("PRAGMA foreign_keys = ON;");
            }
        }

        private void Migration0To1()
        {
            ExecNonQuery(@"
                CREATE TABLE IF NOT EXISTS projects (
                    id TEXT PRIMARY KEY, title TEXT NOT NULL, subject TEXT, grade TEXT, textbook TEXT,
                    duration_minutes INTEGER DEFAULT 35, target_slides INTEGER DEFAULT 12, aspect_ratio TEXT DEFAULT '16:9',
                    language TEXT DEFAULT 'vi', additional_goals TEXT, class_characteristics TEXT, template_id TEXT,
                    revision INTEGER DEFAULT 1, data TEXT, created_at TEXT, updated_at TEXT
                );
                CREATE TABLE IF NOT EXISTS sources (
                    id TEXT PRIMARY KEY, project_id TEXT NOT NULL, filename TEXT NOT NULL, file_type TEXT NOT NULL,
                    file_size INTEGER, total_pages INTEGER DEFAULT 0, local_path TEXT, created_at TEXT
                );
                CREATE TABLE IF NOT EXISTS source_pages (
                    id TEXT PRIMARY KEY, source_id TEXT NOT NULL, project_id TEXT NOT NULL, page_number INTEGER NOT NULL,
                    page_label TEXT, text_content TEXT, image_path TEXT, ocr_status TEXT DEFAULT 'done',
                    needs_review INTEGER DEFAULT 0, selected_for_lesson INTEGER DEFAULT 1, created_at TEXT
                );
                CREATE VIRTUAL TABLE IF NOT EXISTS fts_source_pages USING fts5(page_id UNINDEXED, project_id UNINDEXED, page_number UNINDEXED, content);
                CREATE TABLE IF NOT EXISTS lesson_plans (id TEXT PRIMARY KEY, project_id TEXT NOT NULL, revision INTEGER DEFAULT 1, content_json TEXT, created_at TEXT, updated_at TEXT);
                CREATE TABLE IF NOT EXISTS slide_decks (id TEXT PRIMARY KEY, project_id TEXT NOT NULL, revision INTEGER DEFAULT 1, content_json TEXT, created_at TEXT, updated_at TEXT);
                CREATE TABLE IF NOT EXISTS jobs (id TEXT PRIMARY KEY, project_id TEXT, type TEXT NOT NULL, status TEXT NOT NULL, progress INTEGER DEFAULT 0, message TEXT, result_json TEXT, error TEXT, created_at TEXT, updated_at TEXT);
                CREATE TABLE IF NOT EXISTS artifacts (id TEXT PRIMARY KEY, project_id TEXT NOT NULL, job_id TEXT, type TEXT NOT NULL, filename TEXT NOT NULL, local_path TEXT NOT NULL, revision INTEGER DEFAULT 1, created_at TEXT);
                CREATE TABLE IF NOT EXISTS templates (id TEXT PRIMARY KEY, name TEXT NOT NULL, type TEXT NOT NULL, grade_level TEXT, file_path TEXT, mappings_json TEXT, created_at TEXT);
                CREATE TABLE IF NOT EXISTS book_series (id TEXT PRIMARY KEY, name TEXT NOT NULL, slug TEXT UNIQUE NOT NULL, publisher TEXT, active INTEGER DEFAULT 1, created_at TEXT, updated_at TEXT);
                CREATE TABLE IF NOT EXISTS textbooks (
                    id TEXT PRIMARY KEY, book_series_id TEXT NOT NULL, grade INTEGER NOT NULL, subject TEXT NOT NULL,
                    volume INTEGER, title TEXT NOT NULL, edition_year INTEGER, publisher TEXT, pdf_path TEXT NOT NULL,
                    file_hash TEXT, page_count INTEGER DEFAULT 0, index_status TEXT DEFAULT 'pending', uploaded_at TEXT,
                    index_error TEXT, index_started_at TEXT, index_completed_at TEXT, indexer_version TEXT, index_revision INTEGER DEFAULT 0,
                    FOREIGN KEY(book_series_id) REFERENCES book_series(id) ON DELETE CASCADE
                );
                CREATE TABLE IF NOT EXISTS textbook_pages (
                    id TEXT PRIMARY KEY, textbook_id TEXT NOT NULL, page_number INTEGER NOT NULL, printed_page_number INTEGER,
                    text_content TEXT, image_path TEXT, searchable_text TEXT, metadata_json TEXT, indexed_at TEXT,
                    FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
                );
                CREATE VIRTUAL TABLE IF NOT EXISTS fts_textbook_pages USING fts5(page_id UNINDEXED, textbook_id UNINDEXED, page_number UNINDEXED, content);
                CREATE TABLE IF NOT EXISTS lesson_catalog (
                    id TEXT PRIMARY KEY, textbook_id TEXT NOT NULL, textbook_index_revision INTEGER DEFAULT 0,
                    lesson_number INTEGER, title TEXT NOT NULL, normalized_title TEXT NOT NULL, period_label TEXT, unit_title TEXT,
                    start_page INTEGER NOT NULL, end_page INTEGER NOT NULL, keywords TEXT, detection_method TEXT DEFAULT 'manual',
                    confidence REAL DEFAULT 1.0, status TEXT DEFAULT 'confirmed', evidence_json TEXT, metadata_json TEXT,
                    created_at TEXT, updated_at TEXT, FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE
                );
                CREATE TABLE IF NOT EXISTS teaching_profiles (
                    id TEXT PRIMARY KEY, default_grade INTEGER DEFAULT 3, default_book_series_id TEXT, subject_overrides_json TEXT, updated_at TEXT
                );
                CREATE TABLE IF NOT EXISTS subject_templates (
                    id TEXT PRIMARY KEY, subject TEXT NOT NULL, grade_scope TEXT, name TEXT NOT NULL, docx_path TEXT NOT NULL,
                    is_default INTEGER DEFAULT 1, analyzed_json TEXT, created_at TEXT, updated_at TEXT
                );
                CREATE TABLE IF NOT EXISTS reference_lesson_plans (
                    id TEXT PRIMARY KEY, subject TEXT NOT NULL, grade INTEGER NOT NULL, book_series_id TEXT, docx_path TEXT NOT NULL,
                    parsed_content_json TEXT, teaching_style_profile_json TEXT, created_at TEXT
                );
                CREATE TABLE IF NOT EXISTS teaching_schedules (
                    id TEXT PRIMARY KEY, week_number INTEGER, start_date TEXT, end_date TEXT, raw_filename TEXT, created_at TEXT, updated_at TEXT
                );
                CREATE TABLE IF NOT EXISTS teaching_schedule_items (
                    id TEXT PRIMARY KEY, schedule_id TEXT NOT NULL, date TEXT, day_of_week TEXT, period_number INTEGER,
                    subject TEXT NOT NULL, lesson_title TEXT NOT NULL, lesson_part TEXT, adjustment TEXT,
                    teacher_type TEXT DEFAULT 'homeroom', should_generate INTEGER DEFAULT 1, matched_lesson_id TEXT,
                    match_confidence REAL DEFAULT 0, match_method TEXT, match_candidates_json TEXT,
                    status TEXT DEFAULT 'pending', created_at TEXT,
                    FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id) ON DELETE CASCADE
                );
                CREATE TABLE IF NOT EXISTS generated_lesson_plans (
                    id TEXT PRIMARY KEY, schedule_item_id TEXT, subject TEXT NOT NULL, grade INTEGER NOT NULL, book_series_id TEXT,
                    lesson_title TEXT NOT NULL, lesson_part TEXT, plan_json TEXT NOT NULL, qa_status TEXT DEFAULT 'pending',
                    qa_warnings_json TEXT, docx_artifact_path TEXT, created_at TEXT, updated_at TEXT,
                    FOREIGN KEY(schedule_item_id) REFERENCES teaching_schedule_items(id) ON DELETE CASCADE
                );
                CREATE UNIQUE INDEX IF NOT EXISTS idx_glp_schedule_item_id ON generated_lesson_plans(schedule_item_id) WHERE schedule_item_id IS NOT NULL;
            ");

            var now = DateTime.UtcNow.ToString("O");
            if (ExecuteScalarLong("SELECT COUNT(*) FROM book_series") == 0)
            {
                ExecuteParamNonQuery("INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at) VALUES (@id, @name, @slug, @pub, 1, @c, @u)",
                    ("@id", "ket-noi-tri-thuc"), ("@name", "Kết nối tri thức với cuộc sống"), ("@slug", "ket-noi-tri-thuc"), ("@pub", "NXB Giáo dục Việt Nam"), ("@c", now), ("@u", now));
                ExecuteParamNonQuery("INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at) VALUES (@id, @name, @slug, @pub, 1, @c, @u)",
                    ("@id", "canh-dieu"), ("@name", "Cánh Diều"), ("@slug", "canh-dieu"), ("@pub", "NXB Đại học Sư phạm"), ("@c", now), ("@u", now));
                ExecuteParamNonQuery("INSERT INTO book_series (id, name, slug, publisher, active, created_at, updated_at) VALUES (@id, @name, @slug, @pub, 1, @c, @u)",
                    ("@id", "chan-troi-sang-tao"), ("@name", "Chân trời sáng tạo"), ("@slug", "chan-troi-sang-tao"), ("@pub", "NXB Giáo dục Việt Nam"), ("@c", now), ("@u", now));
            }
            if (ExecuteScalarLong("SELECT COUNT(*) FROM teaching_profiles") == 0)
            {
                ExecuteParamNonQuery("INSERT INTO teaching_profiles (id, default_grade, default_book_series_id, subject_overrides_json, updated_at) VALUES ('default_profile', 3, 'ket-noi-tri-thuc', '{}', @u)", ("@u", now));
            }
            ExecNonQuery("UPDATE jobs SET status = 'interrupted', message = 'Tác vụ bị gián đoạn.' WHERE status IN ('pending', 'running');");
        }

        private void Migration1To2()
        {
            EnsureColumn("teaching_schedules", "raw_path", "TEXT");
            EnsureColumn("teaching_schedules", "file_hash", "TEXT");
            EnsureColumn("teaching_schedules", "parse_status", "TEXT DEFAULT 'pending'");
            EnsureColumn("teaching_schedules", "parse_error", "TEXT");
            EnsureColumn("teaching_schedules", "parser_version", "TEXT");
            EnsureColumn("teaching_schedule_items", "parse_confidence", "REAL DEFAULT 0");
            EnsureColumn("teaching_schedule_items", "raw_text", "TEXT");
            EnsureColumn("teaching_schedule_items", "parse_notes", "TEXT");
        }

        private void Migration2To3() { /* Schema columns from v1 already match final shapes for fresh DB; legacy rebuilt if needed */ }

        private void Migration3To4()
        {
            EnsureColumn("textbooks", "index_error", "TEXT");
            EnsureColumn("textbooks", "index_started_at", "TEXT");
            EnsureColumn("textbooks", "index_completed_at", "TEXT");
            EnsureColumn("textbooks", "indexer_version", "TEXT");
        }

        private void Migration4To5()
        {
            EnsureColumn("textbooks", "index_revision", "INTEGER DEFAULT 0");
            EnsureColumn("lesson_catalog", "textbook_index_revision", "INTEGER DEFAULT 0");
            EnsureColumn("lesson_catalog", "unit_title", "TEXT");
            EnsureColumn("lesson_catalog", "detection_method", "TEXT DEFAULT 'manual'");
            EnsureColumn("lesson_catalog", "confidence", "REAL DEFAULT 1.0");
            EnsureColumn("lesson_catalog", "status", "TEXT DEFAULT 'confirmed'");
            EnsureColumn("lesson_catalog", "evidence_json", "TEXT");
            EnsureColumn("lesson_catalog", "metadata_json", "TEXT");
            EnsureColumn("lesson_catalog", "created_at", "TEXT");
            EnsureColumn("lesson_catalog", "updated_at", "TEXT");
            EnsureColumn("teaching_schedule_items", "match_method", "TEXT");
            EnsureColumn("teaching_schedule_items", "match_candidates_json", "TEXT");
        }

        private void Migration5To6()
        {
            ExecNonQuery("CREATE UNIQUE INDEX IF NOT EXISTS idx_glp_schedule_item_id ON generated_lesson_plans(schedule_item_id) WHERE schedule_item_id IS NOT NULL;");
        }

        private void Migration6To7()
        {
            EnsureColumn("generated_lesson_plans", "docx_render_metadata_json", "TEXT");
        }

        private void Migration7To8()
        {
            EnsureColumn("generated_lesson_plans", "qa_review_approved_at", "TEXT");
            EnsureColumn("generated_lesson_plans", "qa_review_notes", "TEXT");
            ExecNonQuery(@"
                CREATE TABLE IF NOT EXISTS teaching_schedule_exports (
                    id TEXT PRIMARY KEY, schedule_id TEXT NOT NULL UNIQUE, status TEXT NOT NULL,
                    zip_artifact_path TEXT, manifest_json TEXT, zip_sha256 TEXT, schedule_snapshot_hash TEXT,
                    error_json TEXT, created_at TEXT, updated_at TEXT,
                    FOREIGN KEY(schedule_id) REFERENCES teaching_schedules(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_tse_schedule_id ON teaching_schedule_exports(schedule_id);
            ");
        }

        private void Migration8To9()
        {
            EnsureColumn("textbooks", "understanding_status", "TEXT DEFAULT 'pending'");
            ExecNonQuery(@"
                CREATE TABLE IF NOT EXISTS textbook_page_understandings (
                    id TEXT PRIMARY KEY, textbook_id TEXT NOT NULL, page_number INTEGER NOT NULL,
                    understanding_version TEXT DEFAULT 'v1', has_visual_elements INTEGER DEFAULT 0,
                    visual_routing_reason TEXT, understanding_json TEXT NOT NULL, model TEXT,
                    created_at TEXT, updated_at TEXT,
                    FOREIGN KEY(textbook_id) REFERENCES textbooks(id) ON DELETE CASCADE,
                    UNIQUE(textbook_id, page_number)
                );
                CREATE INDEX IF NOT EXISTS idx_tpu_tb_page ON textbook_page_understandings(textbook_id, page_number);
            ");
        }

        private void Migration9To10()
        {
            EnsureColumn("textbook_page_understandings", "textbook_index_revision", "INTEGER NOT NULL DEFAULT 0");
            EnsureColumn("textbook_page_understandings", "page_content_hash", "TEXT");
            ExecNonQuery("CREATE INDEX IF NOT EXISTS idx_tpu_tb_rev ON textbook_page_understandings(textbook_id, page_number, textbook_index_revision);");
        }

        private void Migration10To11()
        {
            ExecNonQuery(@"
                CREATE TABLE IF NOT EXISTS week_runs (
                    id TEXT PRIMARY KEY, schedule_id TEXT, profile_id TEXT, profile_snapshot_json TEXT,
                    status TEXT NOT NULL, stage TEXT, file_hash TEXT, idempotency_key TEXT,
                    week_number INTEGER, start_date TEXT, end_date TEXT, lock_token TEXT,
                    lease_expires_at TEXT, heartbeat_at TEXT, generation_token TEXT,
                    progress_json TEXT, diagnostics_json TEXT, error_json TEXT, created_at TEXT, updated_at TEXT
                );
                CREATE INDEX IF NOT EXISTS idx_week_runs_status ON week_runs(status);
                CREATE INDEX IF NOT EXISTS idx_week_runs_idempotency ON week_runs(idempotency_key);
                CREATE INDEX IF NOT EXISTS idx_week_runs_file_hash ON week_runs(file_hash);

                CREATE TABLE IF NOT EXISTS week_run_items (
                    id TEXT PRIMARY KEY, run_id TEXT NOT NULL, schedule_item_id TEXT,
                    teaching_date TEXT, day_of_week TEXT, schedule_period INTEGER,
                    canonical_subject TEXT, original_subject TEXT, lesson_title TEXT, lesson_part TEXT, lesson_type TEXT,
                    status TEXT NOT NULL, source_bundle_json TEXT, lesson_blueprint_json TEXT,
                    generated_plan_id TEXT, docx_artifact_id TEXT, attempts INTEGER DEFAULT 0,
                    blocked_reason TEXT, input_signature TEXT, metadata_json TEXT,
                    created_at TEXT, updated_at TEXT,
                    FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_wri_run_id ON week_run_items(run_id);
                CREATE INDEX IF NOT EXISTS idx_wri_status ON week_run_items(status);

                CREATE TABLE IF NOT EXISTS teaching_profile_versions (
                    id TEXT PRIMARY KEY, profile_id TEXT NOT NULL, revision INTEGER NOT NULL,
                    profile_json TEXT NOT NULL, created_at TEXT
                );
                CREATE INDEX IF NOT EXISTS idx_tpv_profile_rev ON teaching_profile_versions(profile_id, revision);

                CREATE TABLE IF NOT EXISTS reference_resources (
                    id TEXT PRIMARY KEY, type TEXT NOT NULL, title TEXT NOT NULL, subject TEXT,
                    grade INTEGER, province TEXT, content_json TEXT, content_hash TEXT,
                    trust_level TEXT DEFAULT 'approved', created_at TEXT, updated_at TEXT
                );
                CREATE INDEX IF NOT EXISTS idx_ref_res_type ON reference_resources(type);

                CREATE TABLE IF NOT EXISTS lesson_group_blueprints (
                    id TEXT PRIMARY KEY, run_id TEXT NOT NULL, subject TEXT NOT NULL, group_key TEXT NOT NULL,
                    title TEXT NOT NULL, blueprint_json TEXT NOT NULL, created_at TEXT, updated_at TEXT,
                    FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_lgb_run_group ON lesson_group_blueprints(run_id, group_key);

                CREATE TABLE IF NOT EXISTS generation_decisions (
                    id TEXT PRIMARY KEY, run_id TEXT NOT NULL, issue_id TEXT NOT NULL, expected_revision INTEGER,
                    decision_json TEXT NOT NULL, fingerprint TEXT, resolved_at TEXT,
                    FOREIGN KEY(run_id) REFERENCES week_runs(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_gd_run_issue ON generation_decisions(run_id, issue_id);
            ");
        }

        // --- Book Series ---
        public List<BookSeriesRecord> ListBookSeries()
        {
            lock (_syncLock)
            {
                var list = new List<BookSeriesRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, name, slug, publisher, active, created_at, updated_at FROM book_series ORDER BY name";
                using var r = cmd.ExecuteReader();
                while (r.Read())
                {
                    list.Add(new BookSeriesRecord
                    {
                        Id = r.GetString(0), Name = r.GetString(1), Slug = r.GetString(2),
                        Publisher = r.IsDBNull(3) ? null : r.GetString(3), Active = r.GetInt32(4),
                        CreatedAt = r.IsDBNull(5) ? null : r.GetString(5), UpdatedAt = r.IsDBNull(6) ? null : r.GetString(6)
                    });
                }
                return list;
            }
        }

        public BookSeriesRecord CreateBookSeries(string name, string? slug = null, string? publisher = null)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                var cleanSlug = !string.IsNullOrWhiteSpace(slug) ? slug!.Trim() : TeacherUtils.SlugifyVietnamese(name);
                var id = cleanSlug;
                ExecuteParamNonQuery("INSERT OR REPLACE INTO book_series (id, name, slug, publisher, active, created_at, updated_at) VALUES (@id, @name, @slug, @pub, 1, @c, @u)",
                    ("@id", id), ("@name", name), ("@slug", cleanSlug), ("@pub", publisher), ("@c", now), ("@u", now));
                return new BookSeriesRecord { Id = id, Name = name, Slug = cleanSlug, Publisher = publisher, Active = 1, CreatedAt = now, UpdatedAt = now };
            }
        }

        // --- Textbooks & Pages & FTS5 ---
        public TextbookRecord CreateTextbook(TextbookRecord tb)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(tb.Id)) tb.Id = Guid.NewGuid().ToString();
                tb.UploadedAt ??= now;
                ExecuteParamNonQuery(@"
                    INSERT INTO textbooks (id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, file_hash, page_count, index_status, uploaded_at, index_revision, understanding_status)
                    VALUES (@id, @series, @grade, @sub, @vol, @title, @yr, @pub, @pdf, @hash, @pc, @st, @up, @rev, @ust)",
                    ("@id", tb.Id), ("@series", tb.BookSeriesId), ("@grade", tb.Grade), ("@sub", tb.Subject),
                    ("@vol", tb.Volume), ("@title", tb.Title), ("@yr", tb.EditionYear), ("@pub", tb.Publisher),
                    ("@pdf", tb.PdfPath), ("@hash", tb.FileHash), ("@pc", tb.PageCount), ("@st", tb.IndexStatus),
                    ("@up", tb.UploadedAt), ("@rev", tb.IndexRevision), ("@ust", tb.UnderstandingStatus));
                return GetTextbook(tb.Id)!;
            }
        }

        public TextbookRecord? GetTextbook(string id)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, file_hash, page_count, index_status, uploaded_at, index_error, index_started_at, index_completed_at, indexer_version, index_revision, understanding_status FROM textbooks WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", id);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadTextbook(r) : null;
            }
        }

        public List<TextbookRecord> ListTextbooks(string? bookSeriesId = null, int? grade = null, string? subject = null, int? volume = null)
        {
            lock (_syncLock)
            {
                var all = new List<TextbookRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, book_series_id, grade, subject, volume, title, edition_year, publisher, pdf_path, file_hash, page_count, index_status, uploaded_at, index_error, index_started_at, index_completed_at, indexer_version, index_revision, understanding_status FROM textbooks ORDER BY uploaded_at DESC";
                using var r = cmd.ExecuteReader();
                while (r.Read()) all.Add(ReadTextbook(r));

                return all.FindAll(tb =>
                    (string.IsNullOrWhiteSpace(bookSeriesId) || string.Equals(tb.BookSeriesId, bookSeriesId, StringComparison.OrdinalIgnoreCase)) &&
                    (!grade.HasValue || tb.Grade == grade.Value) &&
                    (!volume.HasValue || tb.Volume == volume.Value) &&
                    (string.IsNullOrWhiteSpace(subject) || string.Equals(TeacherUtils.NormalizeSubjectName(tb.Subject), TeacherUtils.NormalizeSubjectName(subject), StringComparison.OrdinalIgnoreCase)));
            }
        }

        public void UpdateTextbookIndexStatus(string textbookId, string status, int? pageCount = null, string? error = null, string? indexerVersion = null, bool incrementRevision = false)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                var current = GetTextbook(textbookId);
                if (current == null) return;
                var nextRev = incrementRevision ? current.IndexRevision + 1 : current.IndexRevision;
                var started = status == "indexing" ? now : current.IndexStartedAt;
                var completed = status == "indexed" ? now : current.IndexCompletedAt;
                var pc = pageCount ?? current.PageCount;

                ExecuteParamNonQuery(@"
                    UPDATE textbooks SET index_status = @st, page_count = @pc, index_error = @err,
                        index_started_at = @start, index_completed_at = @comp, indexer_version = COALESCE(@ver, indexer_version),
                        index_revision = @rev
                    WHERE id = @id",
                    ("@st", status), ("@pc", pc), ("@err", error), ("@start", started),
                    ("@comp", completed), ("@ver", indexerVersion), ("@rev", nextRev), ("@id", textbookId));
            }
        }

        public void UpdateTextbookUnderstandingStatus(string textbookId, string status)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery("UPDATE textbooks SET understanding_status = @st WHERE id = @id", ("@st", status), ("@id", textbookId));
            }
        }

        public bool DeleteTextbook(string textbookId)
        {
            lock (_syncLock)
            {
                var tb = GetTextbook(textbookId);
                if (tb == null) return false;
                ExecuteParamNonQuery("DELETE FROM fts_textbook_pages WHERE textbook_id = @id", ("@id", textbookId));
                ExecuteParamNonQuery("DELETE FROM textbooks WHERE id = @id", ("@id", textbookId));
                if (!string.IsNullOrWhiteSpace(tb.PdfPath) && TeacherUtils.IsPathInside(Storage.Paths.Textbooks, tb.PdfPath) && File.Exists(tb.PdfPath))
                {
                    try { File.Delete(tb.PdfPath); } catch { }
                }
                return true;
            }
        }

        public int ReplaceTextbookPagesAtomic(string textbookId, IReadOnlyList<TextbookPageRecord> pages, Func<List<TextbookPageRecord>, bool>? validateBeforeCommit = null, string indexerVersion = "1.0.0")
        {
            lock (_syncLock)
            {
                var current = GetTextbook(textbookId) ?? throw new InvalidOperationException($"TEXTBOOK_NOT_FOUND: {textbookId}");
                var now = DateTime.UtcNow.ToString("O");
                var newRevision = current.IndexRevision + 1;

                ExecNonQuery("BEGIN IMMEDIATE;");
                try
                {
                    ExecuteParamNonQuery("DELETE FROM fts_textbook_pages WHERE textbook_id = @id", ("@id", textbookId));
                    ExecuteParamNonQuery("DELETE FROM textbook_pages WHERE textbook_id = @id", ("@id", textbookId));

                    var inserted = new List<TextbookPageRecord>(pages.Count);
                    foreach (var p in pages)
                    {
                        var pageId = string.IsNullOrWhiteSpace(p.Id) ? Guid.NewGuid().ToString() : p.Id;
                        var searchVal = !string.IsNullOrWhiteSpace(p.SearchableText) ? p.SearchableText : p.TextContent;
                        ExecuteParamNonQuery(@"
                            INSERT INTO textbook_pages (id, textbook_id, page_number, printed_page_number, text_content, image_path, searchable_text, metadata_json, indexed_at)
                            VALUES (@id, @tb, @pn, @ppn, @tc, @img, @st, @meta, @iat)",
                            ("@id", pageId), ("@tb", textbookId), ("@pn", p.PageNumber), ("@ppn", p.PrintedPageNumber),
                            ("@tc", p.TextContent ?? string.Empty), ("@img", p.ImagePath ?? string.Empty),
                            ("@st", searchVal ?? string.Empty), ("@meta", p.MetadataJson ?? "{}"), ("@iat", now));

                        if (!string.IsNullOrWhiteSpace(searchVal))
                        {
                            ExecuteParamNonQuery("INSERT INTO fts_textbook_pages (page_id, textbook_id, page_number, content) VALUES (@pid, @tb, @pn, @c)",
                                ("@pid", pageId), ("@tb", textbookId), ("@pn", p.PageNumber), ("@c", searchVal!));
                        }

                        inserted.Add(new TextbookPageRecord
                        {
                            Id = pageId, TextbookId = textbookId, PageNumber = p.PageNumber, PrintedPageNumber = p.PrintedPageNumber,
                            TextContent = p.TextContent ?? string.Empty, ImagePath = p.ImagePath ?? string.Empty,
                            SearchableText = searchVal ?? string.Empty, MetadataJson = p.MetadataJson ?? "{}", IndexedAt = now
                        });
                    }

                    if (validateBeforeCommit != null && !validateBeforeCommit(inserted))
                    {
                        throw new InvalidOperationException("QA_VALIDATION_FAILED_BEFORE_COMMIT");
                    }

                    ExecuteParamNonQuery(@"
                        UPDATE textbooks SET page_count = @pc, index_status = 'indexed', index_error = NULL,
                            index_completed_at = @now, indexer_version = @ver, index_revision = @rev, understanding_status = 'pending'
                        WHERE id = @id",
                        ("@pc", pages.Count), ("@now", now), ("@ver", indexerVersion), ("@rev", newRevision), ("@id", textbookId));

                    ExecuteParamNonQuery("DELETE FROM textbook_page_understandings WHERE textbook_id = @id", ("@id", textbookId));
                    ExecNonQuery("COMMIT;");
                    return newRevision;
                }
                catch
                {
                    try { ExecNonQuery("ROLLBACK;"); } catch { }
                    throw;
                }
            }
        }

        public List<TextbookPageRecord> GetTextbookPages(string textbookId)
        {
            lock (_syncLock)
            {
                var list = new List<TextbookPageRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, textbook_id, page_number, printed_page_number, text_content, image_path, searchable_text, metadata_json, indexed_at FROM textbook_pages WHERE textbook_id = @tb ORDER BY page_number ASC";
                cmd.Parameters.AddWithValue("@tb", textbookId);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadTextbookPage(r));
                return list;
            }
        }

        public TextbookPageRecord? GetTextbookPageByNumber(string textbookId, int pageNumber)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, textbook_id, page_number, printed_page_number, text_content, image_path, searchable_text, metadata_json, indexed_at FROM textbook_pages WHERE textbook_id = @tb AND page_number = @pn LIMIT 1";
                cmd.Parameters.AddWithValue("@tb", textbookId);
                cmd.Parameters.AddWithValue("@pn", pageNumber);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadTextbookPage(r) : null;
            }
        }

        public long CountTextbookFtsRows(string textbookId)
        {
            lock (_syncLock)
            {
                return ExecuteScalarLong("SELECT COUNT(*) FROM fts_textbook_pages WHERE textbook_id = @tb", ("@tb", textbookId));
            }
        }

        public List<TextbookSearchHit> SearchTextbookPagesFts(string textbookId, string queryText, int limit = 10)
        {
            lock (_syncLock)
            {
                var hits = new List<TextbookSearchHit>();
                if (string.IsNullOrWhiteSpace(queryText)) return hits;

                var cleaned = Regex.Replace(queryText, "['\"*]", " ").Trim();
                var tokens = Regex.Split(cleaned, @"\s+");
                var ftsTerms = new List<string>();
                foreach (var tok in tokens)
                {
                    var t = tok.Trim();
                    if (t.Length > 0) ftsTerms.Add($"\"{t}\"*");
                }
                if (ftsTerms.Count == 0) return hits;

                try
                {
                    using var cmd = _connection.CreateCommand();
                    cmd.CommandText = @"
                        SELECT page_id, textbook_id, CAST(page_number AS INTEGER) as pn,
                               snippet(fts_textbook_pages, 3, '[[H]]', '[[/H]]', '...', 20) as match_snippet
                        FROM fts_textbook_pages
                        WHERE textbook_id = @tb AND fts_textbook_pages MATCH @q
                        ORDER BY rank
                        LIMIT @lim";
                    cmd.Parameters.AddWithValue("@tb", textbookId);
                    cmd.Parameters.AddWithValue("@q", string.Join(" ", ftsTerms));
                    cmd.Parameters.AddWithValue("@lim", limit);
                    using var r = cmd.ExecuteReader();
                    while (r.Read())
                    {
                        var rawSnip = r.IsDBNull(3) ? string.Empty : r.GetString(3);
                        hits.Add(new TextbookSearchHit
                        {
                            PageId = r.GetString(0),
                            TextbookId = r.GetString(1),
                            PageNumber = r.GetInt32(2),
                            MatchSnippet = rawSnip,
                            SafeSnippet = TeacherUtils.FormatSafeSearchSnippet(rawSnip)
                        });
                    }
                    return hits;
                }
                catch
                {
                    using var fallback = _connection.CreateCommand();
                    fallback.CommandText = "SELECT id, textbook_id, page_number, substr(searchable_text, 1, 200) FROM textbook_pages WHERE textbook_id = @tb AND searchable_text LIKE @q ORDER BY page_number LIMIT @lim";
                    fallback.Parameters.AddWithValue("@tb", textbookId);
                    fallback.Parameters.AddWithValue("@q", "%" + cleaned + "%");
                    fallback.Parameters.AddWithValue("@lim", limit);
                    using var r = fallback.ExecuteReader();
                    while (r.Read())
                    {
                        var snip = r.IsDBNull(3) ? string.Empty : r.GetString(3);
                        hits.Add(new TextbookSearchHit
                        {
                            PageId = r.GetString(0),
                            TextbookId = r.GetString(1),
                            PageNumber = r.GetInt32(2),
                            MatchSnippet = snip,
                            SafeSnippet = TeacherUtils.FormatSafeSearchSnippet(snip)
                        });
                    }
                    return hits;
                }
            }
        }

        // --- Catalog & Page Understanding ---
        public CatalogLessonRecord AddCatalogLesson(CatalogLessonRecord lesson)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(lesson.Id)) lesson.Id = Guid.NewGuid().ToString();
                if (string.IsNullOrWhiteSpace(lesson.NormalizedTitle)) lesson.NormalizedTitle = TeacherUtils.NormalizeLessonTitle(lesson.Title);
                lesson.CreatedAt ??= now;
                lesson.UpdatedAt ??= now;

                ExecuteParamNonQuery(@"
                    INSERT INTO lesson_catalog (id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, unit_title, start_page, end_page, keywords, detection_method, confidence, status, evidence_json, metadata_json, created_at, updated_at)
                    VALUES (@id, @tb, @rev, @num, @title, @norm, @per, @unit, @sp, @ep, @kw, @dm, @conf, @st, @ev, @meta, @c, @u)",
                    ("@id", lesson.Id), ("@tb", lesson.TextbookId), ("@rev", lesson.TextbookIndexRevision),
                    ("@num", lesson.LessonNumber), ("@title", lesson.Title), ("@norm", lesson.NormalizedTitle),
                    ("@per", lesson.PeriodLabel), ("@unit", lesson.UnitTitle), ("@sp", lesson.StartPage), ("@ep", lesson.EndPage),
                    ("@kw", lesson.Keywords), ("@dm", lesson.DetectionMethod), ("@conf", lesson.Confidence),
                    ("@st", lesson.Status), ("@ev", lesson.EvidenceJson), ("@meta", lesson.MetadataJson),
                    ("@c", lesson.CreatedAt), ("@u", lesson.UpdatedAt));
                return GetCatalogLesson(lesson.Id)!;
            }
        }

        public CatalogLessonRecord? GetCatalogLesson(string id)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, unit_title, start_page, end_page, keywords, detection_method, confidence, status, evidence_json, metadata_json, created_at, updated_at FROM lesson_catalog WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", id);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadCatalogLesson(r) : null;
            }
        }

        public List<CatalogLessonRecord> GetCatalogLessons(string textbookId, string? statusFilter = null)
        {
            lock (_syncLock)
            {
                var list = new List<CatalogLessonRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = string.IsNullOrWhiteSpace(statusFilter)
                    ? "SELECT id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, unit_title, start_page, end_page, keywords, detection_method, confidence, status, evidence_json, metadata_json, created_at, updated_at FROM lesson_catalog WHERE textbook_id = @tb ORDER BY start_page ASC, lesson_number ASC"
                    : "SELECT id, textbook_id, textbook_index_revision, lesson_number, title, normalized_title, period_label, unit_title, start_page, end_page, keywords, detection_method, confidence, status, evidence_json, metadata_json, created_at, updated_at FROM lesson_catalog WHERE textbook_id = @tb AND status = @st ORDER BY start_page ASC, lesson_number ASC";
                cmd.Parameters.AddWithValue("@tb", textbookId);
                if (!string.IsNullOrWhiteSpace(statusFilter)) cmd.Parameters.AddWithValue("@st", statusFilter);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadCatalogLesson(r));
                return list;
            }
        }

        public void DeleteDraftCatalogLessons(string textbookId)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery("DELETE FROM lesson_catalog WHERE textbook_id = @tb AND status = 'draft'", ("@tb", textbookId));
            }
        }

        public CatalogLessonRecord? UpdateCatalogLesson(string id, string? title = null, int? lessonNumber = null, int? startPage = null, int? endPage = null, string? status = null, string? detectionMethod = null, double? confidence = null)
        {
            lock (_syncLock)
            {
                var cur = GetCatalogLesson(id);
                if (cur == null) return null;
                var now = DateTime.UtcNow.ToString("O");
                var newTitle = !string.IsNullOrWhiteSpace(title) ? title!.Trim() : cur.Title;
                ExecuteParamNonQuery(@"
                    UPDATE lesson_catalog SET title = @title, normalized_title = @norm, lesson_number = @num,
                        start_page = @sp, end_page = @ep, status = @st, detection_method = @dm, confidence = @conf, updated_at = @u
                    WHERE id = @id",
                    ("@title", newTitle), ("@norm", TeacherUtils.NormalizeLessonTitle(newTitle)),
                    ("@num", lessonNumber ?? cur.LessonNumber), ("@sp", startPage ?? cur.StartPage),
                    ("@ep", endPage ?? cur.EndPage), ("@st", status ?? cur.Status),
                    ("@dm", detectionMethod ?? cur.DetectionMethod), ("@conf", confidence ?? cur.Confidence),
                    ("@u", now), ("@id", id));
                return GetCatalogLesson(id);
            }
        }

        public bool DeleteCatalogLesson(string id)
        {
            lock (_syncLock)
            {
                return ExecuteParamNonQuery("DELETE FROM lesson_catalog WHERE id = @id", ("@id", id)) > 0;
            }
        }

        public void UpsertPageUnderstanding(PageUnderstandingRecord rec)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(rec.Id)) rec.Id = Guid.NewGuid().ToString();
                ExecuteParamNonQuery(@"
                    INSERT INTO textbook_page_understandings (id, textbook_id, page_number, understanding_version, has_visual_elements, visual_routing_reason, understanding_json, model, textbook_index_revision, page_content_hash, created_at, updated_at)
                    VALUES (@id, @tb, @pn, @ver, @vis, @reason, @json, @model, @rev, @hash, @c, @u)
                    ON CONFLICT(textbook_id, page_number) DO UPDATE SET
                        understanding_version = excluded.understanding_version,
                        has_visual_elements = excluded.has_visual_elements,
                        visual_routing_reason = excluded.visual_routing_reason,
                        understanding_json = excluded.understanding_json,
                        model = excluded.model,
                        textbook_index_revision = excluded.textbook_index_revision,
                        page_content_hash = excluded.page_content_hash,
                        updated_at = excluded.updated_at",
                    ("@id", rec.Id), ("@tb", rec.TextbookId), ("@pn", rec.PageNumber),
                    ("@ver", rec.UnderstandingVersion), ("@vis", rec.HasVisualElements ? 1 : 0),
                    ("@reason", rec.VisualRoutingReason), ("@json", rec.UnderstandingJson),
                    ("@model", rec.Model), ("@rev", rec.TextbookIndexRevision),
                    ("@hash", rec.PageContentHash), ("@c", rec.CreatedAt ?? now), ("@u", now));
            }
        }

        public List<PageUnderstandingRecord> GetPageUnderstandings(string textbookId, int? startPage = null, int? endPage = null)
        {
            lock (_syncLock)
            {
                var list = new List<PageUnderstandingRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = startPage.HasValue && endPage.HasValue
                    ? "SELECT id, textbook_id, page_number, understanding_version, has_visual_elements, visual_routing_reason, understanding_json, model, textbook_index_revision, page_content_hash, created_at, updated_at FROM textbook_page_understandings WHERE textbook_id = @tb AND page_number BETWEEN @sp AND @ep ORDER BY page_number ASC"
                    : "SELECT id, textbook_id, page_number, understanding_version, has_visual_elements, visual_routing_reason, understanding_json, model, textbook_index_revision, page_content_hash, created_at, updated_at FROM textbook_page_understandings WHERE textbook_id = @tb ORDER BY page_number ASC";
                cmd.Parameters.AddWithValue("@tb", textbookId);
                if (startPage.HasValue && endPage.HasValue)
                {
                    cmd.Parameters.AddWithValue("@sp", startPage.Value);
                    cmd.Parameters.AddWithValue("@ep", endPage.Value);
                }
                using var r = cmd.ExecuteReader();
                while (r.Read())
                {
                    list.Add(new PageUnderstandingRecord
                    {
                        Id = r.GetString(0), TextbookId = r.GetString(1), PageNumber = r.GetInt32(2),
                        UnderstandingVersion = r.IsDBNull(3) ? "v1" : r.GetString(3),
                        HasVisualElements = r.GetInt32(4) != 0,
                        VisualRoutingReason = r.IsDBNull(5) ? null : r.GetString(5),
                        UnderstandingJson = r.GetString(6), Model = r.IsDBNull(7) ? null : r.GetString(7),
                        TextbookIndexRevision = r.GetInt32(8), PageContentHash = r.IsDBNull(9) ? null : r.GetString(9),
                        CreatedAt = r.IsDBNull(10) ? null : r.GetString(10), UpdatedAt = r.IsDBNull(11) ? null : r.GetString(11)
                    });
                }
                return list;
            }
        }

        // --- Profiles ---
        public TeachingProfileV2 GetTeachingProfileV2(string profileId = "default_profile")
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT profile_json, revision FROM teaching_profile_versions WHERE profile_id = @pid ORDER BY revision DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@pid", profileId);
                using var r = cmd.ExecuteReader();
                if (r.Read())
                {
                    var parsed = JsonSerializer.Deserialize<TeachingProfileV2>(r.GetString(0), JsonOptions);
                    if (parsed != null)
                    {
                        parsed.Revision = r.GetInt32(1);
                        return TeachingProfileService.CreateTeachingProfileV2(parsed);
                    }
                }
            }

            // Fallback from V1 teaching_profiles table
            int? v1Grade = null;
            string? v1Series = null;
            Dictionary<string, SubjectBookMapping>? v1Overrides = null;
            lock (_syncLock)
            {
                using var cmd1 = _connection.CreateCommand();
                cmd1.CommandText = "SELECT default_grade, default_book_series_id, subject_overrides_json FROM teaching_profiles WHERE id = @pid LIMIT 1";
                cmd1.Parameters.AddWithValue("@pid", profileId);
                using var r1 = cmd1.ExecuteReader();
                if (r1.Read())
                {
                    v1Grade = r1.IsDBNull(0) ? (int?)null : r1.GetInt32(0);
                    v1Series = r1.IsDBNull(1) ? null : r1.GetString(1);
                    if (!r1.IsDBNull(2))
                    {
                        try { v1Overrides = JsonSerializer.Deserialize<Dictionary<string, SubjectBookMapping>>(r1.GetString(2), JsonOptions); } catch { }
                    }
                }
            }
            return TeachingProfileService.MigrateTeachingProfileV1ToV2(v1Grade, v1Series, v1Overrides);
        }

        public TeachingProfileV2 SaveTeachingProfileV2(TeachingProfileV2 profile)
        {
            lock (_syncLock)
            {
                var current = GetTeachingProfileV2(profile.ProfileId);
                var cloned = JsonSerializer.Deserialize<TeachingProfileV2>(JsonSerializer.Serialize(profile, JsonOptions), JsonOptions) ?? new TeachingProfileV2();
                var normalized = TeachingProfileService.CreateTeachingProfileV2(cloned);
                var now = DateTime.UtcNow.ToString("O");
                var maxRev = (int)ExecuteScalarLong("SELECT COALESCE(MAX(revision), 0) FROM teaching_profile_versions WHERE profile_id = @pid", ("@pid", normalized.ProfileId));
                normalized.Revision = Math.Max(maxRev, current.Revision) + 1;
                normalized.UpdatedAt = now;

                var json = JsonSerializer.Serialize(normalized, JsonOptions);
                ExecuteParamNonQuery("INSERT INTO teaching_profile_versions (id, profile_id, revision, profile_json, created_at) VALUES (@id, @pid, @rev, @json, @c)",
                    ("@id", Guid.NewGuid().ToString()), ("@pid", normalized.ProfileId), ("@rev", normalized.Revision), ("@json", json), ("@c", now));

                // Sync back to V1 table for backward compatibility
                var overridesJson = JsonSerializer.Serialize(normalized.SubjectBooks, JsonOptions);
                ExecuteParamNonQuery(@"
                    INSERT INTO teaching_profiles (id, default_grade, default_book_series_id, subject_overrides_json, updated_at)
                    VALUES (@id, @g, @s, @ov, @u)
                    ON CONFLICT(id) DO UPDATE SET default_grade = excluded.default_grade, default_book_series_id = excluded.default_book_series_id,
                        subject_overrides_json = excluded.subject_overrides_json, updated_at = excluded.updated_at",
                    ("@id", normalized.ProfileId), ("@g", normalized.Grade), ("@s", normalized.DefaultBookSeriesId), ("@ov", overridesJson), ("@u", now));

                return normalized;
            }
        }

        // --- Subject Templates ---
        public SubjectTemplateRecord SaveSubjectTemplate(SubjectTemplateRecord tpl)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(tpl.Id)) tpl.Id = Guid.NewGuid().ToString();
                tpl.CreatedAt ??= now;
                tpl.UpdatedAt = now;
                ExecuteParamNonQuery(@"
                    INSERT INTO subject_templates (id, subject, grade_scope, name, docx_path, is_default, analyzed_json, created_at, updated_at)
                    VALUES (@id, @sub, @gs, @name, @path, @def, @ana, @c, @u)",
                    ("@id", tpl.Id), ("@sub", tpl.Subject), ("@gs", tpl.GradeScope), ("@name", tpl.Name),
                    ("@path", tpl.DocxPath), ("@def", tpl.IsDefault), ("@ana", tpl.AnalyzedJson), ("@c", tpl.CreatedAt), ("@u", tpl.UpdatedAt));
                return GetSubjectTemplate(tpl.Id)!;
            }
        }

        public SubjectTemplateRecord? GetSubjectTemplate(string id)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, subject, grade_scope, name, docx_path, is_default, analyzed_json, created_at, updated_at FROM subject_templates WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", id);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadSubjectTemplate(r) : null;
            }
        }

        public List<SubjectTemplateRecord> ListSubjectTemplates()
        {
            lock (_syncLock)
            {
                var list = new List<SubjectTemplateRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, subject, grade_scope, name, docx_path, is_default, analyzed_json, created_at, updated_at FROM subject_templates ORDER BY subject ASC, is_default DESC, updated_at DESC";
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadSubjectTemplate(r));
                return list;
            }
        }

        public SubjectTemplateRecord? GetSubjectTemplateBySubject(string? subjectName, int? grade = null)
        {
            var all = ListSubjectTemplates();
            if (all.Count == 0) return null;
            var wantReinf = TeacherUtils.IsReinforcementSubject(subjectName);
            var normWant = TeacherUtils.NormalizeSubjectName(subjectName);

            SubjectTemplateRecord? best = null;
            var bestScore = -1;
            foreach (var t in all)
            {
                var gradeSpec = TeacherUtils.GetTemplateGradeSpecificity(t.GradeScope, grade);
                if (gradeSpec == 0) continue;

                var tIsReinf = TeacherUtils.IsReinforcementSubject(t.Subject) || TeacherUtils.IsReinforcementSubject(t.Name);
                var normT = TeacherUtils.NormalizeSubjectName(t.Subject);
                var isGeneral = t.Subject.IndexOf("chung", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                string.Equals(t.Subject, "general", StringComparison.OrdinalIgnoreCase);

                var score = 0;
                if (string.Equals(normT, normWant, StringComparison.OrdinalIgnoreCase))
                {
                    score += wantReinf == tIsReinf ? 100 : 40;
                }
                else if (isGeneral)
                {
                    score += 10;
                }
                else continue;

                score += gradeSpec * 10 + (t.IsDefault != 0 ? 5 : 0);
                if (score > bestScore)
                {
                    bestScore = score;
                    best = t;
                }
            }
            return best;
        }

        public void UpdateSubjectTemplateAnalysis(string id, string? analyzedJson)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery("UPDATE subject_templates SET analyzed_json = @ana, updated_at = @u WHERE id = @id",
                    ("@ana", analyzedJson), ("@u", DateTime.UtcNow.ToString("O")), ("@id", id));
            }
        }

        public bool DeleteSubjectTemplate(string id)
        {
            lock (_syncLock)
            {
                var tpl = GetSubjectTemplate(id);
                if (tpl == null) return false;
                ExecuteParamNonQuery("DELETE FROM subject_templates WHERE id = @id", ("@id", id));
                if (!string.IsNullOrWhiteSpace(tpl.DocxPath) && TeacherUtils.IsPathInside(Storage.Paths.Templates, tpl.DocxPath) && File.Exists(tpl.DocxPath))
                {
                    try { File.Delete(tpl.DocxPath); } catch { }
                }
                return true;
            }
        }

        // --- Schedules & Schedule Items ---
        public TeachingScheduleRecord CreateSchedule(TeachingScheduleRecord sch)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(sch.Id)) sch.Id = Guid.NewGuid().ToString();
                sch.CreatedAt ??= now;
                sch.UpdatedAt = now;
                ExecuteParamNonQuery(@"
                    INSERT INTO teaching_schedules (id, week_number, start_date, end_date, raw_filename, raw_path, file_hash, parse_status, parse_error, parser_version, created_at, updated_at)
                    VALUES (@id, @wk, @sd, @ed, @rf, @rp, @fh, @ps, @pe, @pv, @c, @u)",
                    ("@id", sch.Id), ("@wk", sch.WeekNumber), ("@sd", sch.StartDate), ("@ed", sch.EndDate),
                    ("@rf", sch.RawFilename), ("@rp", sch.RawPath), ("@fh", sch.FileHash),
                    ("@ps", sch.ParseStatus), ("@pe", sch.ParseError), ("@pv", sch.ParserVersion), ("@c", sch.CreatedAt), ("@u", sch.UpdatedAt));
                return GetSchedule(sch.Id)!;
            }
        }

        public TeachingScheduleRecord? GetSchedule(string scheduleId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, week_number, start_date, end_date, raw_filename, raw_path, file_hash, parse_status, parse_error, parser_version, created_at, updated_at FROM teaching_schedules WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", scheduleId);
                using var r = cmd.ExecuteReader();
                if (!r.Read()) return null;
                var rec = ReadSchedule(r);
                rec.Items = GetScheduleItems(scheduleId);
                return rec;
            }
        }

        public List<TeachingScheduleRecord> ListSchedules()
        {
            lock (_syncLock)
            {
                var list = new List<TeachingScheduleRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, week_number, start_date, end_date, raw_filename, raw_path, file_hash, parse_status, parse_error, parser_version, created_at, updated_at FROM teaching_schedules ORDER BY created_at DESC";
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadSchedule(r));
                return list;
            }
        }

        public TeachingScheduleItemRecord AddScheduleItem(TeachingScheduleItemRecord item)
        {
            lock (_syncLock)
            {
                if (string.IsNullOrWhiteSpace(item.Id)) item.Id = Guid.NewGuid().ToString();
                item.CreatedAt ??= DateTime.UtcNow.ToString("O");
                ExecuteParamNonQuery(@"
                    INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id, match_confidence, match_method, match_candidates_json, parse_confidence, raw_text, parse_notes, status, created_at)
                    VALUES (@id, @sid, @d, @dow, @pn, @sub, @lt, @lp, @adj, @tt, @sg, @mid, @mc, @mm, @mcands, @pc, @rt, @pnotes, @st, @c)",
                    ("@id", item.Id), ("@sid", item.ScheduleId), ("@d", item.Date), ("@dow", item.DayOfWeek),
                    ("@pn", item.PeriodNumber), ("@sub", item.Subject), ("@lt", item.LessonTitle), ("@lp", item.LessonPart),
                    ("@adj", item.Adjustment), ("@tt", item.TeacherType), ("@sg", item.ShouldGenerate),
                    ("@mid", item.MatchedLessonId), ("@mc", item.MatchConfidence), ("@mm", item.MatchMethod),
                    ("@mcands", item.MatchCandidatesJson), ("@pc", item.ParseConfidence), ("@rt", item.RawText),
                    ("@pnotes", item.ParseNotes), ("@st", item.Status), ("@c", item.CreatedAt));
                return GetScheduleItem(item.Id)!;
            }
        }

        public void UpdateScheduleItemMatch(string itemId, string? matchedLessonId, double confidence, string? method, string? candidatesJson, string status)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery(@"
                    UPDATE teaching_schedule_items SET matched_lesson_id = @mid, match_confidence = @conf, match_method = @mm,
                        match_candidates_json = @cands, status = @st
                    WHERE id = @id",
                    ("@mid", matchedLessonId), ("@conf", confidence), ("@mm", method),
                    ("@cands", candidatesJson), ("@st", status), ("@id", itemId));
            }
        }

        public TeachingScheduleRecord? FindScheduleByFileHash(string fileHash)
        {
            if (string.IsNullOrWhiteSpace(fileHash)) return null;
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, week_number, start_date, end_date, raw_filename, raw_path, file_hash, parse_status, parse_error, parser_version, created_at, updated_at FROM teaching_schedules WHERE file_hash = @fh ORDER BY created_at DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@fh", fileHash);
                using var r = cmd.ExecuteReader();
                if (!r.Read()) return null;
                var rec = ReadSchedule(r);
                rec.Items = GetScheduleItems(rec.Id);
                return rec;
            }
        }

        public void UpdateScheduleParseResult(string scheduleId, int? weekNumber, string? startDate, string? endDate, string parseStatus, string? parseError = null, string? parserVersion = null)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery(@"
                    UPDATE teaching_schedules SET week_number = COALESCE(@wk, week_number),
                        start_date = COALESCE(@sd, start_date), end_date = COALESCE(@ed, end_date),
                        parse_status = @ps, parse_error = @pe, parser_version = COALESCE(@pv, parser_version), updated_at = @u
                    WHERE id = @id",
                    ("@wk", weekNumber), ("@sd", startDate), ("@ed", endDate),
                    ("@ps", parseStatus), ("@pe", parseError), ("@pv", parserVersion),
                    ("@u", DateTime.UtcNow.ToString("O")), ("@id", scheduleId));
            }
        }

        public List<TeachingScheduleItemRecord> ReplaceScheduleItems(string scheduleId, IReadOnlyList<TeachingScheduleItemRecord> items)
        {
            lock (_syncLock)
            {
                using var tx = _connection.BeginTransaction();
                try
                {
                    using (var del = _connection.CreateCommand())
                    {
                        del.Transaction = tx;
                        del.CommandText = "DELETE FROM teaching_schedule_items WHERE schedule_id = @sid";
                        del.Parameters.AddWithValue("@sid", scheduleId);
                        del.ExecuteNonQuery();
                    }
                    var now = DateTime.UtcNow.ToString("O");
                    foreach (var item in items)
                    {
                        if (string.IsNullOrWhiteSpace(item.Id)) item.Id = Guid.NewGuid().ToString();
                        item.ScheduleId = scheduleId;
                        item.CreatedAt ??= now;
                        using var ins = _connection.CreateCommand();
                        ins.Transaction = tx;
                        ins.CommandText = @"
                            INSERT INTO teaching_schedule_items (id, schedule_id, date, day_of_week, period_number, subject, lesson_title, lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id, match_confidence, match_method, match_candidates_json, parse_confidence, raw_text, parse_notes, status, created_at)
                            VALUES (@id, @sid, @d, @dow, @pn, @sub, @lt, @lp, @adj, @tt, @sg, @mid, @mc, @mm, @mcands, @pc, @rt, @pnotes, @st, @c)";
                        ins.Parameters.AddWithValue("@id", item.Id);
                        ins.Parameters.AddWithValue("@sid", item.ScheduleId);
                        ins.Parameters.AddWithValue("@d", (object?)item.Date ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@dow", (object?)item.DayOfWeek ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@pn", (object?)item.PeriodNumber ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@sub", item.Subject);
                        ins.Parameters.AddWithValue("@lt", item.LessonTitle);
                        ins.Parameters.AddWithValue("@lp", (object?)item.LessonPart ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@adj", (object?)item.Adjustment ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@tt", item.TeacherType);
                        ins.Parameters.AddWithValue("@sg", item.ShouldGenerate);
                        ins.Parameters.AddWithValue("@mid", (object?)item.MatchedLessonId ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@mc", item.MatchConfidence);
                        ins.Parameters.AddWithValue("@mm", (object?)item.MatchMethod ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@mcands", (object?)item.MatchCandidatesJson ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@pc", item.ParseConfidence);
                        ins.Parameters.AddWithValue("@rt", (object?)item.RawText ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@pnotes", (object?)item.ParseNotes ?? DBNull.Value);
                        ins.Parameters.AddWithValue("@st", item.Status);
                        ins.Parameters.AddWithValue("@c", item.CreatedAt);
                        ins.ExecuteNonQuery();
                    }
                    tx.Commit();
                }
                catch
                {
                    tx.Rollback();
                    throw;
                }
                return GetScheduleItems(scheduleId);
            }
        }

        public void UpdateScheduleItemFields(string itemId, string? subject = null, string? lessonTitle = null, string? lessonPart = null, string? teacherType = null, int? shouldGenerate = null, string? adjustment = null, string? date = null, string? dayOfWeek = null, int? periodNumber = null)
        {
            lock (_syncLock)
            {
                var cur = GetScheduleItem(itemId);
                if (cur == null) return;
                ExecuteParamNonQuery(@"
                    UPDATE teaching_schedule_items SET subject = @sub, lesson_title = @lt, lesson_part = @lp,
                        teacher_type = @tt, should_generate = @sg, adjustment = @adj, date = @d, day_of_week = @dow, period_number = @pn
                    WHERE id = @id",
                    ("@sub", subject ?? cur.Subject), ("@lt", lessonTitle ?? cur.LessonTitle), ("@lp", lessonPart ?? cur.LessonPart),
                    ("@tt", teacherType ?? cur.TeacherType), ("@sg", shouldGenerate ?? cur.ShouldGenerate),
                    ("@adj", adjustment ?? cur.Adjustment), ("@d", date ?? cur.Date), ("@dow", dayOfWeek ?? cur.DayOfWeek),
                    ("@pn", periodNumber ?? cur.PeriodNumber), ("@id", itemId));
            }
        }

        public List<TeachingScheduleItemRecord> GetScheduleItems(string scheduleId)
        {
            lock (_syncLock)
            {
                var list = new List<TeachingScheduleItemRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, date, day_of_week, period_number, subject, lesson_title, lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id, match_confidence, match_method, match_candidates_json, parse_confidence, raw_text, parse_notes, status, created_at FROM teaching_schedule_items WHERE schedule_id = @sid ORDER BY rowid ASC";
                cmd.Parameters.AddWithValue("@sid", scheduleId);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadScheduleItem(r));
                return list;
            }
        }

        public TeachingScheduleItemRecord? GetScheduleItem(string itemId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, date, day_of_week, period_number, subject, lesson_title, lesson_part, adjustment, teacher_type, should_generate, matched_lesson_id, match_confidence, match_method, match_candidates_json, parse_confidence, raw_text, parse_notes, status, created_at FROM teaching_schedule_items WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", itemId);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadScheduleItem(r) : null;
            }
        }

        public bool DeleteSchedule(string id)
        {
            lock (_syncLock)
            {
                return ExecuteParamNonQuery("DELETE FROM teaching_schedules WHERE id = @id", ("@id", id)) > 0;
            }
        }

        // --- Generated Lesson Plans ---
        public GeneratedLessonPlanRecord SaveGeneratedLessonPlan(GeneratedLessonPlanRecord rec)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(rec.Id)) rec.Id = Guid.NewGuid().ToString();
                rec.CreatedAt ??= now;
                rec.UpdatedAt = now;

                if (!string.IsNullOrWhiteSpace(rec.ScheduleItemId))
                {
                    ExecuteParamNonQuery(@"
                        INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, created_at, updated_at)
                        VALUES (@id, @si, @sub, @gr, @bs, @lt, @lp, @pj, @qs, @qw, @dp, @dm, @c, @u)
                        ON CONFLICT(schedule_item_id) WHERE schedule_item_id IS NOT NULL DO UPDATE SET
                            subject = excluded.subject, grade = excluded.grade, book_series_id = excluded.book_series_id,
                            lesson_title = excluded.lesson_title, lesson_part = excluded.lesson_part,
                            plan_json = excluded.plan_json, qa_status = excluded.qa_status, qa_warnings_json = excluded.qa_warnings_json,
                            qa_review_approved_at = NULL, qa_review_notes = NULL, updated_at = excluded.updated_at",
                        ("@id", rec.Id), ("@si", rec.ScheduleItemId), ("@sub", rec.Subject), ("@gr", rec.Grade),
                        ("@bs", rec.BookSeriesId), ("@lt", rec.LessonTitle), ("@lp", rec.LessonPart),
                        ("@pj", rec.PlanJson), ("@qs", rec.QaStatus), ("@qw", rec.QaWarningsJson),
                        ("@dp", rec.DocxArtifactPath), ("@dm", rec.DocxRenderMetadataJson), ("@c", rec.CreatedAt), ("@u", rec.UpdatedAt));
                    return GetGeneratedLessonPlanByScheduleItem(rec.ScheduleItemId!)!;
                }

                ExecuteParamNonQuery(@"
                    INSERT INTO generated_lesson_plans (id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, created_at, updated_at)
                    VALUES (@id, NULL, @sub, @gr, @bs, @lt, @lp, @pj, @qs, @qw, @dp, @dm, @c, @u)",
                    ("@id", rec.Id), ("@sub", rec.Subject), ("@gr", rec.Grade), ("@bs", rec.BookSeriesId),
                    ("@lt", rec.LessonTitle), ("@lp", rec.LessonPart), ("@pj", rec.PlanJson),
                    ("@qs", rec.QaStatus), ("@qw", rec.QaWarningsJson), ("@dp", rec.DocxArtifactPath),
                    ("@dm", rec.DocxRenderMetadataJson), ("@c", rec.CreatedAt), ("@u", rec.UpdatedAt));
                return GetGeneratedLessonPlan(rec.Id)!;
            }
        }

        public GeneratedLessonPlanRecord? GetGeneratedLessonPlan(string id)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, qa_review_approved_at, qa_review_notes, created_at, updated_at FROM generated_lesson_plans WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", id);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadGeneratedPlan(r) : null;
            }
        }

        public GeneratedLessonPlanRecord? GetGeneratedLessonPlanByScheduleItem(string scheduleItemId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, qa_review_approved_at, qa_review_notes, created_at, updated_at FROM generated_lesson_plans WHERE schedule_item_id = @si";
                cmd.Parameters.AddWithValue("@si", scheduleItemId);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadGeneratedPlan(r) : null;
            }
        }

        public void ApproveGeneratedLessonPlanQaReview(string planId, string? notes = null)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                ExecuteParamNonQuery("UPDATE generated_lesson_plans SET qa_status = 'passed', qa_review_approved_at = @now, qa_review_notes = @n, updated_at = @now WHERE id = @id",
                    ("@now", now), ("@n", notes), ("@id", planId));
            }
        }

        // --- Week Runs V2 ---
        public WeekRunRecord CreateWeekRun(WeekRunRecord run)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(run.Id)) run.Id = Guid.NewGuid().ToString();
                run.CreatedAt ??= now;
                run.UpdatedAt = now;
                ExecuteParamNonQuery(@"
                    INSERT INTO week_runs (id, schedule_id, profile_id, profile_snapshot_json, status, stage, file_hash, idempotency_key, week_number, start_date, end_date, progress_json, diagnostics_json, error_json, created_at, updated_at)
                    VALUES (@id, @sid, @pid, @psnap, @st, @stg, @fh, @ik, @wk, @sd, @ed, @prog, @diag, @err, @c, @u)",
                    ("@id", run.Id), ("@sid", run.ScheduleId), ("@pid", run.ProfileId), ("@psnap", run.ProfileSnapshotJson),
                    ("@st", run.Status), ("@stg", run.Stage), ("@fh", run.FileHash), ("@ik", run.IdempotencyKey),
                    ("@wk", run.WeekNumber), ("@sd", run.StartDate), ("@ed", run.EndDate),
                    ("@prog", run.ProgressJson), ("@diag", run.DiagnosticsJson), ("@err", run.ErrorJson),
                    ("@c", run.CreatedAt), ("@u", run.UpdatedAt));
                return GetWeekRun(run.Id)!;
            }
        }

        public WeekRunRecord? GetWeekRun(string runId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, profile_id, profile_snapshot_json, status, stage, file_hash, idempotency_key, week_number, start_date, end_date, progress_json, diagnostics_json, error_json, created_at, updated_at FROM week_runs WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", runId);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadWeekRun(r) : null;
            }
        }

        public WeekRunRecord? FindWeekRunByIdempotency(string idempotencyKey)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, profile_id, profile_snapshot_json, status, stage, file_hash, idempotency_key, week_number, start_date, end_date, progress_json, diagnostics_json, error_json, created_at, updated_at FROM week_runs WHERE idempotency_key = @ik ORDER BY created_at DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@ik", idempotencyKey);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadWeekRun(r) : null;
            }
        }

        public WeekRunRecord? FindWeekRunByFileHash(string fileHash)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, profile_id, profile_snapshot_json, status, stage, file_hash, idempotency_key, week_number, start_date, end_date, progress_json, diagnostics_json, error_json, created_at, updated_at FROM week_runs WHERE file_hash = @fh AND status NOT IN ('failed','cancelled') ORDER BY created_at DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@fh", fileHash);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadWeekRun(r) : null;
            }
        }

        public List<WeekRunRecord> ListWeekRuns(int limit = 50)
        {
            lock (_syncLock)
            {
                var list = new List<WeekRunRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_id, profile_id, profile_snapshot_json, status, stage, file_hash, idempotency_key, week_number, start_date, end_date, progress_json, diagnostics_json, error_json, created_at, updated_at FROM week_runs ORDER BY created_at DESC LIMIT @lim";
                cmd.Parameters.AddWithValue("@lim", limit);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadWeekRun(r));
                return list;
            }
        }

        public void UpdateWeekRun(string runId, string? status = null, string? stage = null, string? scheduleId = null, int? weekNumber = null, string? startDate = null, string? endDate = null, string? progressJson = null, string? diagnosticsJson = null, string? errorJson = null, string? profileSnapshotJson = null)
        {
            lock (_syncLock)
            {
                var cur = GetWeekRun(runId);
                if (cur == null) return;
                ExecuteParamNonQuery(@"
                    UPDATE week_runs SET status = @st, stage = @stg, schedule_id = @sid, week_number = @wk,
                        start_date = @sd, end_date = @ed, progress_json = @prog, diagnostics_json = @diag,
                        error_json = @err, profile_snapshot_json = @ps, updated_at = @u
                    WHERE id = @id",
                    ("@st", status ?? cur.Status), ("@stg", stage ?? cur.Stage), ("@sid", scheduleId ?? cur.ScheduleId),
                    ("@wk", weekNumber ?? cur.WeekNumber), ("@sd", startDate ?? cur.StartDate), ("@ed", endDate ?? cur.EndDate),
                    ("@prog", progressJson ?? cur.ProgressJson), ("@diag", diagnosticsJson ?? cur.DiagnosticsJson),
                    ("@err", errorJson ?? cur.ErrorJson), ("@ps", profileSnapshotJson ?? cur.ProfileSnapshotJson),
                    ("@u", DateTime.UtcNow.ToString("O")), ("@id", runId));
            }
        }

        public WeekRunItemRecord CreateWeekRunItem(WeekRunItemRecord item)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(item.Id)) item.Id = Guid.NewGuid().ToString();
                item.CreatedAt ??= now;
                item.UpdatedAt = now;
                ExecuteParamNonQuery(@"
                    INSERT INTO week_run_items (id, run_id, schedule_item_id, teaching_date, day_of_week, schedule_period, canonical_subject, original_subject, lesson_title, lesson_part, lesson_type, status, source_bundle_json, lesson_blueprint_json, generated_plan_id, docx_artifact_id, attempts, blocked_reason, input_signature, metadata_json, created_at, updated_at)
                    VALUES (@id, @rid, @si, @td, @dow, @sp, @cs, @os, @lt, @lp, @lty, @st, @sb, @lb, @gp, @da, @att, @br, @sig, @meta, @c, @u)",
                    ("@id", item.Id), ("@rid", item.RunId), ("@si", item.ScheduleItemId),
                    ("@td", item.TeachingDate), ("@dow", item.DayOfWeek), ("@sp", item.SchedulePeriod),
                    ("@cs", item.CanonicalSubject), ("@os", item.OriginalSubject), ("@lt", item.LessonTitle),
                    ("@lp", item.LessonPart), ("@lty", item.LessonType), ("@st", item.Status),
                    ("@sb", item.SourceBundleJson), ("@lb", item.LessonBlueprintJson), ("@gp", item.GeneratedPlanId),
                    ("@da", item.DocxArtifactId), ("@att", item.Attempts), ("@br", item.BlockedReason),
                    ("@sig", item.InputSignature), ("@meta", item.MetadataJson), ("@c", item.CreatedAt), ("@u", item.UpdatedAt));
                return GetWeekRunItem(item.Id)!;
            }
        }

        public WeekRunItemRecord? GetWeekRunItem(string itemId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, run_id, schedule_item_id, teaching_date, day_of_week, schedule_period, canonical_subject, original_subject, lesson_title, lesson_part, lesson_type, status, source_bundle_json, lesson_blueprint_json, generated_plan_id, docx_artifact_id, attempts, blocked_reason, input_signature, metadata_json, created_at, updated_at FROM week_run_items WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", itemId);
                using var r = cmd.ExecuteReader();
                return r.Read() ? ReadWeekRunItem(r) : null;
            }
        }

        public List<WeekRunItemRecord> GetWeekRunItems(string runId)
        {
            lock (_syncLock)
            {
                var list = new List<WeekRunItemRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, run_id, schedule_item_id, teaching_date, day_of_week, schedule_period, canonical_subject, original_subject, lesson_title, lesson_part, lesson_type, status, source_bundle_json, lesson_blueprint_json, generated_plan_id, docx_artifact_id, attempts, blocked_reason, input_signature, metadata_json, created_at, updated_at FROM week_run_items WHERE run_id = @rid ORDER BY teaching_date ASC, schedule_period ASC, rowid ASC";
                cmd.Parameters.AddWithValue("@rid", runId);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadWeekRunItem(r));
                return list;
            }
        }

        public void UpdateWeekRunItem(string itemId, string? status = null, string? sourceBundleJson = null, string? blueprintJson = null, string? generatedPlanId = null, string? blockedReason = null, string? metadataJson = null, int? attempts = null, string? docxArtifactId = null, string? inputSignature = null)
        {
            lock (_syncLock)
            {
                var cur = GetWeekRunItem(itemId);
                if (cur == null) return;
                ExecuteParamNonQuery(@"
                    UPDATE week_run_items SET status = @st, source_bundle_json = @sb, lesson_blueprint_json = @lb,
                        generated_plan_id = @gp, docx_artifact_id = @da, blocked_reason = @br, metadata_json = @meta,
                        attempts = @att, input_signature = @sig, updated_at = @u
                    WHERE id = @id",
                    ("@st", status ?? cur.Status), ("@sb", sourceBundleJson ?? cur.SourceBundleJson),
                    ("@lb", blueprintJson ?? cur.LessonBlueprintJson), ("@gp", generatedPlanId ?? cur.GeneratedPlanId),
                    ("@da", docxArtifactId ?? cur.DocxArtifactId), ("@br", blockedReason ?? cur.BlockedReason),
                    ("@meta", metadataJson ?? cur.MetadataJson), ("@att", attempts ?? cur.Attempts),
                    ("@sig", inputSignature ?? cur.InputSignature), ("@u", DateTime.UtcNow.ToString("O")), ("@id", itemId));
            }
        }

        public void SaveScheduleExport(string scheduleId, string zipPath, string status = "completed", string? manifestJson = null, string? zipSha256 = null)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                ExecuteParamNonQuery(@"
                    INSERT INTO teaching_schedule_exports (id, schedule_id, status, zip_artifact_path, manifest_json, zip_sha256, created_at, updated_at)
                    VALUES (@id, @sid, @st, @zp, @man, @sha, @c, @u)",
                    ("@id", Guid.NewGuid().ToString()), ("@sid", scheduleId), ("@st", status),
                    ("@zp", zipPath), ("@man", manifestJson), ("@sha", zipSha256), ("@c", now), ("@u", now));
            }
        }

        public string? GetLatestScheduleExportZipPath(string scheduleId)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT zip_artifact_path FROM teaching_schedule_exports WHERE schedule_id = @sid ORDER BY created_at DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@sid", scheduleId);
                var res = cmd.ExecuteScalar();
                return res != null && res != DBNull.Value ? Convert.ToString(res) : null;
            }
        }

        public bool HasSavedTeachingProfileV2(string profileId = "default_profile")
        {
            lock (_syncLock)
            {
                return ExecuteScalarLong("SELECT COUNT(*) FROM teaching_profile_versions WHERE profile_id = @pid", ("@pid", profileId)) > 0;
            }
        }

        public List<GeneratedLessonPlanRecord> ListGeneratedLessonPlans(int limit = 200)
        {
            lock (_syncLock)
            {
                var list = new List<GeneratedLessonPlanRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, schedule_item_id, subject, grade, book_series_id, lesson_title, lesson_part, plan_json, qa_status, qa_warnings_json, docx_artifact_path, docx_render_metadata_json, qa_review_approved_at, qa_review_notes, created_at, updated_at FROM generated_lesson_plans ORDER BY updated_at DESC LIMIT @lim";
                cmd.Parameters.AddWithValue("@lim", limit);
                using var r = cmd.ExecuteReader();
                while (r.Read()) list.Add(ReadGeneratedPlan(r));
                return list;
            }
        }

        public void SaveLessonGroupBlueprint(LessonGroupBlueprintRecord bp)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                if (string.IsNullOrWhiteSpace(bp.Id)) bp.Id = Guid.NewGuid().ToString();
                ExecuteParamNonQuery(@"
                    INSERT INTO lesson_group_blueprints (id, run_id, subject, group_key, title, blueprint_json, created_at, updated_at)
                    VALUES (@id, @rid, @sub, @gk, @title, @json, @c, @u)",
                    ("@id", bp.Id), ("@rid", bp.RunId), ("@sub", bp.Subject), ("@gk", bp.GroupKey),
                    ("@title", bp.Title), ("@json", bp.BlueprintJson), ("@c", bp.CreatedAt ?? now), ("@u", now));
            }
        }

        public List<LessonGroupBlueprintRecord> GetLessonGroupBlueprints(string runId)
        {
            lock (_syncLock)
            {
                var list = new List<LessonGroupBlueprintRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, run_id, subject, group_key, title, blueprint_json, created_at, updated_at FROM lesson_group_blueprints WHERE run_id = @rid ORDER BY rowid ASC";
                cmd.Parameters.AddWithValue("@rid", runId);
                using var r = cmd.ExecuteReader();
                while (r.Read())
                {
                    list.Add(new LessonGroupBlueprintRecord
                    {
                        Id = r.GetString(0), RunId = r.GetString(1), Subject = r.GetString(2), GroupKey = r.GetString(3),
                        Title = r.GetString(4), BlueprintJson = r.GetString(5),
                        CreatedAt = r.IsDBNull(6) ? null : r.GetString(6), UpdatedAt = r.IsDBNull(7) ? null : r.GetString(7)
                    });
                }
                return list;
            }
        }

        public void SaveGenerationDecision(GenerationDecisionRecord dec)
        {
            lock (_syncLock)
            {
                if (string.IsNullOrWhiteSpace(dec.Id)) dec.Id = Guid.NewGuid().ToString();
                dec.ResolvedAt ??= DateTime.UtcNow.ToString("O");
                ExecuteParamNonQuery(@"
                    INSERT INTO generation_decisions (id, run_id, issue_id, expected_revision, decision_json, fingerprint, resolved_at)
                    VALUES (@id, @rid, @iid, @rev, @json, @fp, @rat)",
                    ("@id", dec.Id), ("@rid", dec.RunId), ("@iid", dec.IssueId), ("@rev", dec.ExpectedRevision),
                    ("@json", dec.DecisionJson), ("@fp", dec.Fingerprint), ("@rat", dec.ResolvedAt));
            }
        }

        public List<GenerationDecisionRecord> GetGenerationDecisions(string runId)
        {
            lock (_syncLock)
            {
                var list = new List<GenerationDecisionRecord>();
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, run_id, issue_id, expected_revision, decision_json, fingerprint, resolved_at FROM generation_decisions WHERE run_id = @rid ORDER BY resolved_at ASC";
                cmd.Parameters.AddWithValue("@rid", runId);
                using var r = cmd.ExecuteReader();
                while (r.Read())
                {
                    list.Add(new GenerationDecisionRecord
                    {
                        Id = r.GetString(0), RunId = r.GetString(1), IssueId = r.GetString(2),
                        ExpectedRevision = r.IsDBNull(3) ? (int?)null : r.GetInt32(3),
                        DecisionJson = r.GetString(4), Fingerprint = r.IsDBNull(5) ? null : r.GetString(5),
                        ResolvedAt = r.IsDBNull(6) ? null : r.GetString(6)
                    });
                }
                return list;
            }
        }

        // --- Jobs ---
        public TeacherJobRecord CreateJob(string type, string? projectId = null)
        {
            lock (_syncLock)
            {
                var now = DateTime.UtcNow.ToString("O");
                var id = Guid.NewGuid().ToString();
                ExecuteParamNonQuery("INSERT INTO jobs (id, project_id, type, status, progress, message, created_at, updated_at) VALUES (@id, @pid, @t, 'pending', 0, '', @c, @u)",
                    ("@id", id), ("@pid", projectId), ("@t", type), ("@c", now), ("@u", now));
                return GetJob(id)!;
            }
        }

        public TeacherJobRecord? GetJob(string id)
        {
            lock (_syncLock)
            {
                using var cmd = _connection.CreateCommand();
                cmd.CommandText = "SELECT id, project_id, type, status, progress, message, result_json, error, created_at, updated_at FROM jobs WHERE id = @id";
                cmd.Parameters.AddWithValue("@id", id);
                using var r = cmd.ExecuteReader();
                if (!r.Read()) return null;
                return new TeacherJobRecord
                {
                    Id = r.GetString(0), ProjectId = r.IsDBNull(1) ? null : r.GetString(1), Type = r.GetString(2),
                    Status = r.GetString(3), Progress = r.GetInt32(4), Message = r.IsDBNull(5) ? null : r.GetString(5),
                    ResultJson = r.IsDBNull(6) ? null : r.GetString(6), Error = r.IsDBNull(7) ? null : r.GetString(7),
                    CreatedAt = r.IsDBNull(8) ? null : r.GetString(8), UpdatedAt = r.IsDBNull(9) ? null : r.GetString(9)
                };
            }
        }

        public void UpdateJob(string id, string status, int progress, string? message = null, string? resultJson = null, string? error = null)
        {
            lock (_syncLock)
            {
                ExecuteParamNonQuery("UPDATE jobs SET status = @st, progress = @pr, message = @msg, result_json = @rj, error = @err, updated_at = @u WHERE id = @id",
                    ("@st", status), ("@pr", progress), ("@msg", message), ("@rj", resultJson), ("@err", error), ("@u", DateTime.UtcNow.ToString("O")), ("@id", id));
            }
        }

        // --- Low-level SQL helpers ---
        private void EnsureColumn(string tableName, string colName, string colDef)
        {
            var cols = GetTableColumns(tableName);
            if (!cols.Contains(colName))
            {
                ExecNonQuery($"ALTER TABLE {tableName} ADD COLUMN {colName} {colDef};");
            }
        }

        private HashSet<string> GetTableColumns(string tableName)
        {
            var cols = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            using var cmd = _connection.CreateCommand();
            cmd.CommandText = $"PRAGMA table_info({tableName});";
            using var r = cmd.ExecuteReader();
            while (r.Read()) cols.Add(r.GetString(1));
            return cols;
        }

        private void ExecNonQuery(string sql)
        {
            using var cmd = _connection.CreateCommand();
            cmd.CommandText = sql;
            cmd.ExecuteNonQuery();
        }

        private int ExecuteParamNonQuery(string sql, params (string Name, object? Value)[] parameters)
        {
            using var cmd = _connection.CreateCommand();
            cmd.CommandText = sql;
            foreach (var p in parameters) cmd.Parameters.AddWithValue(p.Name, p.Value ?? DBNull.Value);
            return cmd.ExecuteNonQuery();
        }

        private long ExecuteScalarLong(string sql, params (string Name, object? Value)[] parameters)
        {
            using var cmd = _connection.CreateCommand();
            cmd.CommandText = sql;
            foreach (var p in parameters) cmd.Parameters.AddWithValue(p.Name, p.Value ?? DBNull.Value);
            var res = cmd.ExecuteScalar();
            return res != null && res != DBNull.Value ? Convert.ToInt64(res) : 0;
        }

        private static TextbookRecord ReadTextbook(SqliteDataReader r) => new TextbookRecord
        {
            Id = r.GetString(0), BookSeriesId = r.GetString(1), Grade = r.GetInt32(2), Subject = r.GetString(3),
            Volume = r.IsDBNull(4) ? (int?)null : r.GetInt32(4), Title = r.GetString(5),
            EditionYear = r.IsDBNull(6) ? (int?)null : r.GetInt32(6), Publisher = r.IsDBNull(7) ? null : r.GetString(7),
            PdfPath = r.GetString(8), FileHash = r.IsDBNull(9) ? null : r.GetString(9), PageCount = r.GetInt32(10),
            IndexStatus = r.IsDBNull(11) ? "pending" : r.GetString(11), UploadedAt = r.IsDBNull(12) ? null : r.GetString(12),
            IndexError = r.IsDBNull(13) ? null : r.GetString(13), IndexStartedAt = r.IsDBNull(14) ? null : r.GetString(14),
            IndexCompletedAt = r.IsDBNull(15) ? null : r.GetString(15), IndexerVersion = r.IsDBNull(16) ? null : r.GetString(16),
            IndexRevision = r.GetInt32(17), UnderstandingStatus = r.IsDBNull(18) ? "pending" : r.GetString(18)
        };

        private static TextbookPageRecord ReadTextbookPage(SqliteDataReader r) => new TextbookPageRecord
        {
            Id = r.GetString(0), TextbookId = r.GetString(1), PageNumber = r.GetInt32(2),
            PrintedPageNumber = r.IsDBNull(3) ? (int?)null : r.GetInt32(3),
            TextContent = r.IsDBNull(4) ? string.Empty : r.GetString(4),
            ImagePath = r.IsDBNull(5) ? string.Empty : r.GetString(5),
            SearchableText = r.IsDBNull(6) ? string.Empty : r.GetString(6),
            MetadataJson = r.IsDBNull(7) ? "{}" : r.GetString(7),
            IndexedAt = r.IsDBNull(8) ? null : r.GetString(8)
        };

        private static CatalogLessonRecord ReadCatalogLesson(SqliteDataReader r) => new CatalogLessonRecord
        {
            Id = r.GetString(0), TextbookId = r.GetString(1), TextbookIndexRevision = r.GetInt32(2),
            LessonNumber = r.IsDBNull(3) ? (int?)null : r.GetInt32(3), Title = r.GetString(4),
            NormalizedTitle = r.GetString(5), PeriodLabel = r.IsDBNull(6) ? null : r.GetString(6),
            UnitTitle = r.IsDBNull(7) ? null : r.GetString(7), StartPage = r.GetInt32(8), EndPage = r.GetInt32(9),
            Keywords = r.IsDBNull(10) ? null : r.GetString(10),
            DetectionMethod = r.IsDBNull(11) ? "manual" : r.GetString(11),
            Confidence = r.IsDBNull(12) ? 1.0 : r.GetDouble(12),
            Status = r.IsDBNull(13) ? "confirmed" : r.GetString(13),
            EvidenceJson = r.IsDBNull(14) ? null : r.GetString(14),
            MetadataJson = r.IsDBNull(15) ? null : r.GetString(15),
            CreatedAt = r.IsDBNull(16) ? null : r.GetString(16),
            UpdatedAt = r.IsDBNull(17) ? null : r.GetString(17)
        };

        private static SubjectTemplateRecord ReadSubjectTemplate(SqliteDataReader r) => new SubjectTemplateRecord
        {
            Id = r.GetString(0), Subject = r.GetString(1), GradeScope = r.IsDBNull(2) ? null : r.GetString(2),
            Name = r.GetString(3), DocxPath = r.GetString(4), IsDefault = r.GetInt32(5),
            AnalyzedJson = r.IsDBNull(6) ? null : r.GetString(6),
            CreatedAt = r.IsDBNull(7) ? null : r.GetString(7), UpdatedAt = r.IsDBNull(8) ? null : r.GetString(8)
        };

        private static TeachingScheduleRecord ReadSchedule(SqliteDataReader r) => new TeachingScheduleRecord
        {
            Id = r.GetString(0), WeekNumber = r.IsDBNull(1) ? (int?)null : r.GetInt32(1),
            StartDate = r.IsDBNull(2) ? null : r.GetString(2), EndDate = r.IsDBNull(3) ? null : r.GetString(3),
            RawFilename = r.IsDBNull(4) ? null : r.GetString(4), RawPath = r.IsDBNull(5) ? null : r.GetString(5),
            FileHash = r.IsDBNull(6) ? null : r.GetString(6), ParseStatus = r.IsDBNull(7) ? "pending" : r.GetString(7),
            ParseError = r.IsDBNull(8) ? null : r.GetString(8), ParserVersion = r.IsDBNull(9) ? null : r.GetString(9),
            CreatedAt = r.IsDBNull(10) ? null : r.GetString(10), UpdatedAt = r.IsDBNull(11) ? null : r.GetString(11)
        };

        private static TeachingScheduleItemRecord ReadScheduleItem(SqliteDataReader r) => new TeachingScheduleItemRecord
        {
            Id = r.GetString(0), ScheduleId = r.GetString(1), Date = r.IsDBNull(2) ? null : r.GetString(2),
            DayOfWeek = r.IsDBNull(3) ? null : r.GetString(3), PeriodNumber = r.IsDBNull(4) ? (int?)null : r.GetInt32(4),
            Subject = r.GetString(5), LessonTitle = r.GetString(6), LessonPart = r.IsDBNull(7) ? null : r.GetString(7),
            Adjustment = r.IsDBNull(8) ? null : r.GetString(8), TeacherType = r.IsDBNull(9) ? "homeroom" : r.GetString(9),
            ShouldGenerate = r.GetInt32(10), MatchedLessonId = r.IsDBNull(11) ? null : r.GetString(11),
            MatchConfidence = r.IsDBNull(12) ? 0 : r.GetDouble(12), MatchMethod = r.IsDBNull(13) ? null : r.GetString(13),
            MatchCandidatesJson = r.IsDBNull(14) ? null : r.GetString(14),
            ParseConfidence = r.IsDBNull(15) ? 0 : r.GetDouble(15), RawText = r.IsDBNull(16) ? null : r.GetString(16),
            ParseNotes = r.IsDBNull(17) ? null : r.GetString(17), Status = r.IsDBNull(18) ? "pending" : r.GetString(18),
            CreatedAt = r.IsDBNull(19) ? null : r.GetString(19)
        };

        private static GeneratedLessonPlanRecord ReadGeneratedPlan(SqliteDataReader r) => new GeneratedLessonPlanRecord
        {
            Id = r.GetString(0), ScheduleItemId = r.IsDBNull(1) ? null : r.GetString(1),
            Subject = r.GetString(2), Grade = r.GetInt32(3), BookSeriesId = r.IsDBNull(4) ? null : r.GetString(4),
            LessonTitle = r.GetString(5), LessonPart = r.IsDBNull(6) ? null : r.GetString(6),
            PlanJson = r.GetString(7), QaStatus = r.IsDBNull(8) ? "pending" : r.GetString(8),
            QaWarningsJson = r.IsDBNull(9) ? "[]" : r.GetString(9),
            DocxArtifactPath = r.IsDBNull(10) ? null : r.GetString(10),
            DocxRenderMetadataJson = r.IsDBNull(11) ? null : r.GetString(11),
            QaReviewApprovedAt = r.IsDBNull(12) ? null : r.GetString(12),
            QaReviewNotes = r.IsDBNull(13) ? null : r.GetString(13),
            CreatedAt = r.IsDBNull(14) ? null : r.GetString(14), UpdatedAt = r.IsDBNull(15) ? null : r.GetString(15)
        };

        private static WeekRunRecord ReadWeekRun(SqliteDataReader r) => new WeekRunRecord
        {
            Id = r.GetString(0), ScheduleId = r.IsDBNull(1) ? null : r.GetString(1),
            ProfileId = r.IsDBNull(2) ? null : r.GetString(2),
            ProfileSnapshotJson = r.IsDBNull(3) ? null : r.GetString(3),
            Status = r.GetString(4), Stage = r.IsDBNull(5) ? null : r.GetString(5),
            FileHash = r.IsDBNull(6) ? null : r.GetString(6), IdempotencyKey = r.IsDBNull(7) ? null : r.GetString(7),
            WeekNumber = r.IsDBNull(8) ? (int?)null : r.GetInt32(8), StartDate = r.IsDBNull(9) ? null : r.GetString(9),
            EndDate = r.IsDBNull(10) ? null : r.GetString(10), ProgressJson = r.IsDBNull(11) ? null : r.GetString(11),
            DiagnosticsJson = r.IsDBNull(12) ? null : r.GetString(12), ErrorJson = r.IsDBNull(13) ? null : r.GetString(13),
            CreatedAt = r.IsDBNull(14) ? null : r.GetString(14), UpdatedAt = r.IsDBNull(15) ? null : r.GetString(15)
        };

        private static WeekRunItemRecord ReadWeekRunItem(SqliteDataReader r) => new WeekRunItemRecord
        {
            Id = r.GetString(0), RunId = r.GetString(1), ScheduleItemId = r.IsDBNull(2) ? null : r.GetString(2),
            TeachingDate = r.IsDBNull(3) ? null : r.GetString(3), DayOfWeek = r.IsDBNull(4) ? null : r.GetString(4),
            SchedulePeriod = r.IsDBNull(5) ? (int?)null : r.GetInt32(5),
            CanonicalSubject = r.IsDBNull(6) ? null : r.GetString(6), OriginalSubject = r.IsDBNull(7) ? null : r.GetString(7),
            LessonTitle = r.IsDBNull(8) ? null : r.GetString(8), LessonPart = r.IsDBNull(9) ? null : r.GetString(9),
            LessonType = r.IsDBNull(10) ? null : r.GetString(10), Status = r.GetString(11),
            SourceBundleJson = r.IsDBNull(12) ? null : r.GetString(12),
            LessonBlueprintJson = r.IsDBNull(13) ? null : r.GetString(13),
            GeneratedPlanId = r.IsDBNull(14) ? null : r.GetString(14),
            DocxArtifactId = r.IsDBNull(15) ? null : r.GetString(15), Attempts = r.GetInt32(16),
            BlockedReason = r.IsDBNull(17) ? null : r.GetString(17),
            InputSignature = r.IsDBNull(18) ? null : r.GetString(18),
            MetadataJson = r.IsDBNull(19) ? null : r.GetString(19),
            CreatedAt = r.IsDBNull(20) ? null : r.GetString(20), UpdatedAt = r.IsDBNull(21) ? null : r.GetString(21)
        };
    }
}
