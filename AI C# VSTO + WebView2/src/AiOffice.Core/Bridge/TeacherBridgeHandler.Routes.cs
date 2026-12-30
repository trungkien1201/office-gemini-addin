using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Catalog;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Evidence;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Orchestrator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Qa;
using AiOffice.Core.Teacher.Schedule;
using AiOffice.Core.Teacher.Templates;
using AiOffice.Core.Teacher.Textbooks;
using AiOffice.Core.Teacher.Understanding;
using AiOffice.Core.Teacher.WeekExport;
using Microsoft.Data.Sqlite;

namespace AiOffice.Core.Bridge
{
    public sealed partial class TeacherBridgeHandler
    {
        // =========================================================================
        // TEXTBOOKS & CATALOG ROUTES (/api/teacher/textbooks*, /api/teacher/catalog*)
        // =========================================================================

        private TeacherHttpResponse HandleTextbooks(
            string method,
            string id,
            string sub1,
            string sub2,
            Dictionary<string, string> query,
            JsonElement body)
        {
            if (string.IsNullOrEmpty(id))
            {
                if (method == "GET")
                {
                    query.TryGetValue("series", out var s1);
                    query.TryGetValue("bookSeriesId", out var s2);
                    var seriesFilter = !string.IsNullOrWhiteSpace(s2) ? s2 : s1;
                    int? gradeFilter = query.TryGetValue("grade", out var gStr) && int.TryParse(gStr, out var gVal) ? gVal : (int?)null;
                    query.TryGetValue("subject", out var subjFilter);
                    int? volFilter = query.TryGetValue("volume", out var vStr) && int.TryParse(vStr, out var vVal) ? vVal : (int?)null;

                    var books = _db.ListTextbooks(seriesFilter, gradeFilter, subjFilter, volFilter);
                    return JsonOk(new { textbooks = books });
                }

                if (method == "POST")
                {
                    var subject = GetString(body, "subject")?.Trim();
                    if (string.IsNullOrWhiteSpace(subject))
                    {
                        return JsonError(400, "INVALID_SUBJECT", "Môn học không được để trống.");
                    }

                    var grade = GetInt(body, "grade");
                    if (!grade.HasValue || grade.Value < 1 || grade.Value > 12)
                    {
                        return JsonError(400, "INVALID_GRADE", "Khối lớp phải là số nguyên từ 1 đến 12.");
                    }

                    var seriesId = GetString(body, "bookSeriesId") ?? "ket-noi-tri-thuc";
                    var allSeries = _db.ListBookSeries();
                    if (!allSeries.Any(s => string.Equals(s.Id, seriesId, StringComparison.OrdinalIgnoreCase)))
                    {
                        return JsonError(400, "INVALID_BOOK_SERIES", $"Bộ sách '{seriesId}' không tồn tại.");
                    }

                    var vol = GetInt(body, "volume");
                    var pdfPath = string.Empty;
                    var fileHash = string.Empty;
                    var filename = GetString(body, "filename");
                    var b64 = GetString(body, "base64");

                    if (!string.IsNullOrWhiteSpace(filename) && !filename!.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
                    {
                        return JsonError(400, "INVALID_FILE_TYPE", "Chỉ chấp nhận tệp định dạng .pdf.");
                    }

                    if (!string.IsNullOrWhiteSpace(b64) && !string.IsNullOrWhiteSpace(filename))
                    {
                        var bytes = DecodeBase64Payload(b64!);
                        if (!TeacherUtils.ValidateFileSignature(bytes, "pdf"))
                        {
                            return JsonError(400, "INVALID_FILE_SIGNATURE", "Tệp PDF không hợp lệ (%PDF).");
                        }
                        var safeName = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".pdf" });
                        pdfPath = _storage.GetTextbookPath(seriesId, grade.Value, subject, $"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{safeName}");
                        File.WriteAllBytes(pdfPath, bytes);
                        fileHash = TeacherStorage.ComputeSha256Hex(bytes);
                    }

                    var created = _db.CreateTextbook(new TextbookRecord
                    {
                        BookSeriesId = seriesId,
                        Grade = grade.Value,
                        Subject = subject!,
                        Volume = vol,
                        Title = GetString(body, "title") ?? $"{subject} Lớp {grade}{(vol.HasValue ? $" - Tập {vol}" : string.Empty)}",
                        EditionYear = GetInt(body, "editionYear") ?? GetInt(body, "edition_year"),
                        Publisher = GetString(body, "publisher"),
                        PdfPath = pdfPath,
                        FileHash = fileHash,
                        PageCount = GetInt(body, "pageCount") ?? 0,
                        IndexStatus = string.IsNullOrWhiteSpace(pdfPath) ? "pending" : "uploaded"
                    });
                    return JsonOk(new { textbook = created }, 201);
                }
            }

            var tb = _db.GetTextbook(id);
            if (tb == null)
            {
                return JsonError(404, "NOT_FOUND", "Không tìm thấy sách giáo khoa.");
            }

            if (string.IsNullOrEmpty(sub1))
            {
                if (method == "GET")
                {
                    return JsonOk(new
                    {
                        textbook = tb,
                        pages = _db.GetTextbookPages(id),
                        lessons = _db.GetCatalogLessons(id)
                    });
                }
                if (method == "DELETE")
                {
                    _db.DeleteTextbook(id);
                    return JsonOk(new { success = true });
                }
            }

            if (sub1 == "index" && method == "POST")
            {
                if (string.IsNullOrWhiteSpace(tb.PdfPath) || !File.Exists(tb.PdfPath))
                {
                    return JsonError(400, "TEXTBOOK_FILE_NOT_FOUND", "Tệp PDF sách giáo khoa không tồn tại.");
                }
                if (!_runningIndexJobs.TryAdd(id, true))
                {
                    return JsonError(409, "TEXTBOOK_ALREADY_INDEXING", "Sách giáo khoa đang được lập chỉ mục.");
                }

                var job = _db.CreateJob("index_textbook", id);
                _ = Task.Run(async () =>
                {
                    try
                    {
                        var indexer = new TextbookIndexer(_db, _storage);
                        var cfg = _configService.Load();
                        IOcrProvider? ocrProvider = !string.IsNullOrWhiteSpace(cfg.ApiKey)
                            ? new GeminiVisionOcrProvider(
                                _gatewayClient,
                                cfg.Provider,
                                cfg.ApiKey,
                                cfg.Provider == "google" ? cfg.GoogleModel : cfg.RouterModel,
                                cfg.RouterBaseUrl)
                            : null;

                        var idxResult = await indexer.IndexTextbookAsync(id, new TextbookIndexOptions
                        {
                            OcrProvider = ocrProvider,
                            ProgressCallback = (pct, msg) =>
                            {
                                _db.UpdateJob(job.Id, "running", pct, msg);
                                _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "running", progress = pct, message = msg });
                            }
                        }).ConfigureAwait(false);

                        var resJson = JsonSerializer.Serialize(idxResult);
                        _db.UpdateJob(job.Id, "completed", 100, "Hoàn tất lập chỉ mục SGK.", resJson);
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "completed", progress = 100 });
                    }
                    catch (Exception ex)
                    {
                        _db.UpdateJob(job.Id, "failed", 0, ex.Message, error: ex.Message);
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "failed", error = ex.Message });
                    }
                    finally
                    {
                        _runningIndexJobs.TryRemove(id, out _);
                    }
                });

                return JsonOk(new { ok = true, jobId = job.Id, textbookId = id, status = "indexing" }, 202);
            }

            if (sub1 == "understand" && method == "POST")
            {
                if (!_runningUnderstandJobs.TryAdd(id, true))
                {
                    return JsonError(409, "TEXTBOOK_UNDERSTANDING_ALREADY_RUNNING", "Sách giáo khoa đang được phân tích nội dung.");
                }

                var job = _db.CreateJob("understand_textbook", id);
                _db.UpdateTextbookUnderstandingStatus(id, "understanding");
                _ = Task.Run(async () =>
                {
                    try
                    {
                        var cfg = _configService.Load();
                        var startPage = GetInt(body, "startPage") ?? 1;
                        var endPage = GetInt(body, "endPage") ?? Math.Max(1, tb.PageCount);
                        var understandingSvc = new PageUnderstandingService(_db, !string.IsNullOrWhiteSpace(cfg.ApiKey) ? _gatewayClient : null);
                        var res = await understandingSvc.UnderstandPagesAsync(
                            id,
                            startPage,
                            endPage,
                            new UnderstandPagesOptions
                            {
                                Mode = GetString(body, "mode") ?? "fast",
                                Provider = cfg.Provider,
                                ApiKey = cfg.ApiKey,
                                Model = cfg.Provider == "google" ? cfg.GoogleModel : cfg.RouterModel,
                                RouterBaseUrl = cfg.RouterBaseUrl
                            }).ConfigureAwait(false);

                        _db.UpdateTextbookUnderstandingStatus(id, "completed");
                        _db.UpdateJob(job.Id, "completed", 100, "Hoàn tất phân tích nội dung SGK.", JsonSerializer.Serialize(res));
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "completed", progress = 100 });
                    }
                    catch (Exception ex)
                    {
                        _db.UpdateTextbookUnderstandingStatus(id, "partial");
                        _db.UpdateJob(job.Id, "failed", 0, ex.Message, error: ex.Message);
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "failed", error = ex.Message });
                    }
                    finally
                    {
                        _runningUnderstandJobs.TryRemove(id, out _);
                    }
                });

                return JsonOk(new { ok = true, jobId = job.Id, textbookId = id, status = "understanding" }, 202);
            }

            if (sub1 == "pages" && method == "GET")
            {
                if (!string.IsNullOrEmpty(sub2) && int.TryParse(sub2, out var singlePage))
                {
                    var p = _db.GetTextbookPageByNumber(id, singlePage);
                    return p != null ? JsonOk(new { page = p }) : JsonError(404, "NOT_FOUND", "Không tìm thấy trang.");
                }

                if (query.TryGetValue("q", out var q) && !string.IsNullOrWhiteSpace(q))
                {
                    var hits = _db.SearchTextbookPagesFts(id, q, 20);
                    return JsonOk(new { query = q, results = hits });
                }

                var pageNum = query.TryGetValue("page", out var pStr) && int.TryParse(pStr, out var pv) ? Math.Max(1, pv) : 1;
                var pageSize = query.TryGetValue("pageSize", out var psStr) && int.TryParse(psStr, out var psv) ? Math.Min(100, Math.Max(1, psv)) : 20;
                var allPages = _db.GetTextbookPages(id);
                var slice = allPages.Skip((pageNum - 1) * pageSize).Take(pageSize).ToList();
                return JsonOk(new
                {
                    textbookId = id,
                    page = pageNum,
                    pageSize,
                    total = allPages.Count,
                    totalPages = (int)Math.Ceiling(allPages.Count / (double)pageSize),
                    pages = slice
                });
            }

            if (sub1 == "catalog")
            {
                if (sub2 == "build" && method == "POST")
                {
                    var built = LessonCatalogBuilder.BuildLessonCatalog(_db, id);
                    return JsonOk(new
                    {
                        success = true,
                        total = built.Lessons.Count,
                        totalLessons = built.Lessons.Count,
                        lessons = built.Lessons,
                        qa = built.Qa
                    });
                }

                if (method == "GET")
                {
                    var lessons = _db.GetCatalogLessons(id);
                    return JsonOk(new
                    {
                        success = true,
                        textbookId = id,
                        revision = tb.IndexRevision,
                        total = lessons.Count,
                        lessons
                    });
                }

                if (method == "POST")
                {
                    var title = GetString(body, "title")?.Trim();
                    var startPage = GetInt(body, "startPage") ?? GetInt(body, "start_page") ?? 0;
                    var endPage = GetInt(body, "endPage") ?? GetInt(body, "end_page") ?? startPage;
                    if (string.IsNullOrWhiteSpace(title) || startPage < 1 || endPage < startPage)
                    {
                        return JsonError(400, "INVALID_LESSON_DATA", "Tên bài hoặc khoảng trang không hợp lệ.");
                    }

                    var lesson = _db.AddCatalogLesson(new CatalogLessonRecord
                    {
                        TextbookId = id,
                        TextbookIndexRevision = tb.IndexRevision,
                        LessonNumber = GetInt(body, "lessonNumber") ?? GetInt(body, "lesson_number"),
                        Title = title!,
                        NormalizedTitle = TeacherUtils.NormalizeLessonTitle(title),
                        PeriodLabel = GetString(body, "periodLabel") ?? GetString(body, "period_label"),
                        UnitTitle = GetString(body, "unitTitle") ?? GetString(body, "unit_title"),
                        StartPage = startPage,
                        EndPage = endPage,
                        Status = GetString(body, "status") ?? "confirmed",
                        DetectionMethod = GetString(body, "detectionMethod") ?? "manual",
                        Confidence = GetDouble(body, "confidence") ?? 1.0
                    });
                    return JsonOk(new { success = true, lesson }, 201);
                }
            }

            return JsonError(404, "NOT_FOUND", $"Route textbooks/{sub1} không tồn tại.");
        }

        private TeacherHttpResponse HandleCatalogItem(string method, string id, JsonElement body)
        {
            if (string.IsNullOrWhiteSpace(id)) return JsonError(400, "INVALID_ID", "Thiếu mã bài học catalog.");
            if (method == "PATCH" || method == "PUT")
            {
                var updated = _db.UpdateCatalogLesson(
                    id,
                    title: GetString(body, "title"),
                    lessonNumber: GetInt(body, "lessonNumber") ?? GetInt(body, "lesson_number"),
                    startPage: GetInt(body, "startPage") ?? GetInt(body, "start_page"),
                    endPage: GetInt(body, "endPage") ?? GetInt(body, "end_page"),
                    status: GetString(body, "status"),
                    detectionMethod: GetString(body, "detectionMethod") ?? GetString(body, "detection_method"),
                    confidence: GetDouble(body, "confidence"));
                if (updated == null) return JsonError(404, "NOT_FOUND", "Không tìm thấy bài học catalog.");
                return JsonOk(new { success = true, lesson = updated });
            }
            if (method == "DELETE")
            {
                return _db.DeleteCatalogLesson(id)
                    ? JsonOk(new { success = true })
                    : JsonError(404, "NOT_FOUND", "Không tìm thấy bài học catalog.");
            }
            return JsonError(405, "METHOD_NOT_ALLOWED", "Phương thức không được hỗ trợ.");
        }

        // =========================================================================
        // SUBJECT TEMPLATES (/api/teacher/subject-templates*)
        // =========================================================================

        private TeacherHttpResponse HandleSubjectTemplates(string method, string id, string sub1, JsonElement body)
        {
            if (string.IsNullOrEmpty(id))
            {
                if (method == "GET")
                {
                    var list = _db.ListSubjectTemplates().Select(FormatTemplatePayload).ToList();
                    return JsonOk(new { templates = list });
                }

                if (method == "POST")
                {
                    var subject = GetString(body, "subject")?.Trim() ?? "Tiếng Việt";
                    var filename = GetString(body, "filename");
                    var b64 = GetString(body, "base64");
                    if (string.IsNullOrWhiteSpace(filename) || string.IsNullOrWhiteSpace(b64))
                    {
                        return JsonError(400, "INVALID_UPLOAD_PAYLOAD", "Thiếu filename hoặc base64.");
                    }
                    if (!filename!.EndsWith(".docx", StringComparison.OrdinalIgnoreCase))
                    {
                        return JsonError(400, "INVALID_FILE_TYPE", "Chỉ chấp nhận mẫu .docx.");
                    }

                    var buffer = DecodeBase64Payload(b64!);
                    if (buffer.Length > MaxUploadBytes)
                    {
                        return JsonError(400, "INVALID_DOCX", "Mẫu giáo án vượt quá 50MB.");
                    }
                    if (!TeacherUtils.ValidateFileSignature(buffer, "docx"))
                    {
                        return JsonError(400, "INVALID_FILE_SIGNATURE", "Tệp không phải .docx hợp lệ.");
                    }

                    var templateId = Guid.NewGuid().ToString();
                    var analysis = WordTemplateAnalyzer.Analyze(buffer, new TemplateAnalyzeOptions
                    {
                        TemplateId = templateId,
                        Filename = filename
                    });
                    if (analysis.FatalErrors.Count > 0)
                    {
                        return JsonError(400, "INVALID_DOCX", analysis.FatalErrors[0].Message);
                    }

                    var safeName = TeacherUtils.SanitizeUploadFilename(filename, new[] { ".docx" });
                    var docxPath = _storage.SaveSubjectTemplateFile(subject, $"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{safeName}", buffer);
                    var created = _db.SaveSubjectTemplate(new SubjectTemplateRecord
                    {
                        Id = templateId,
                        Subject = subject,
                        GradeScope = GetString(body, "gradeScope") ?? GetString(body, "grade_scope") ?? "Tiểu học",
                        Name = GetString(body, "name") ?? $"Mẫu giáo án {subject}",
                        DocxPath = docxPath,
                        IsDefault = (GetBool(body, "isDefault") ?? true) ? 1 : 0,
                        AnalyzedJson = JsonSerializer.Serialize(analysis)
                    });

                    return JsonOk(new
                    {
                        success = true,
                        template = FormatTemplatePayload(created),
                        analysis
                    }, 201);
                }
            }

            if (id == "load-samples" && method == "POST")
            {
                var samplesDir = LocateSampleTemplatesDirectory();
                if (string.IsNullOrWhiteSpace(samplesDir))
                {
                    return JsonError(404, "SAMPLES_DIR_NOT_FOUND", "Không tìm thấy thư mục mẫu Thu Trang.");
                }

                var mappings = new (string File, string Subject, string Name, int IsDefault)[]
                {
                    ("01_Tieng_Viet.docx", "Tiếng Việt", "Mẫu giáo án Tiếng Việt (Thu Trang)", 1),
                    ("02_Toan.docx", "Toán", "Mẫu giáo án Toán (Thu Trang)", 1),
                    ("03_Tieng_Viet_TC.docx", "Tiếng Việt (TC)", "Mẫu giáo án Tiếng Việt (TC) (Thu Trang)", 0),
                    ("04_Tu_nhien_va_Xa_hoi.docx", "Tự nhiên và Xã hội", "Mẫu giáo án Tự nhiên và Xã hội (Thu Trang)", 1),
                    ("05_Toan_TC_AI.docx", "Toán (TC-AI)", "Mẫu giáo án Toán (TC-AI) (Thu Trang)", 0),
                    ("06_Hoat_dong_trai_nghiem.docx", "Hoạt động trải nghiệm", "Mẫu giáo án Hoạt động trải nghiệm (Thu Trang)", 1),
                    ("07_Cong_nghe.docx", "Công nghệ", "Mẫu giáo án Công nghệ (Thu Trang)", 1),
                    ("08_Dao_duc.docx", "Đạo đức", "Mẫu giáo án Đạo đức (Thu Trang)", 1)
                };

                var existing = _db.ListSubjectTemplates();
                var loaded = 0;
                var skipped = 0;
                var errors = new List<object>();

                foreach (var entry in mappings)
                {
                    var fullPath = Path.Combine(samplesDir!, entry.File);
                    if (!File.Exists(fullPath))
                    {
                        errors.Add(new { filename = entry.File, subject = entry.Subject, error = "Không tìm thấy tệp mẫu." });
                        continue;
                    }
                    if (existing.Any(t => string.Equals(t.Name?.Trim(), entry.Name, StringComparison.OrdinalIgnoreCase)))
                    {
                        skipped++;
                        continue;
                    }

                    try
                    {
                        var buf = File.ReadAllBytes(fullPath);
                        var tid = Guid.NewGuid().ToString();
                        var analysis = WordTemplateAnalyzer.Analyze(buf, new TemplateAnalyzeOptions { TemplateId = tid, Filename = entry.File });
                        var savedPath = _storage.SaveSubjectTemplateFile(entry.Subject, $"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{entry.File}", buf);
                        _db.SaveSubjectTemplate(new SubjectTemplateRecord
                        {
                            Id = tid,
                            Subject = entry.Subject,
                            GradeScope = "Tiểu học",
                            Name = entry.Name,
                            DocxPath = savedPath,
                            IsDefault = entry.IsDefault,
                            AnalyzedJson = JsonSerializer.Serialize(analysis)
                        });
                        loaded++;
                    }
                    catch (Exception ex)
                    {
                        errors.Add(new { filename = entry.File, subject = entry.Subject, error = ex.Message });
                    }
                }

                return JsonOk(new
                {
                    success = true,
                    loadedCount = loaded,
                    skippedCount = skipped,
                    errors,
                    templates = _db.ListSubjectTemplates().Select(FormatTemplatePayload).ToList()
                });
            }

            var tpl = _db.GetSubjectTemplate(id);
            if (tpl == null) return JsonError(404, "TEMPLATE_NOT_FOUND", "Không tìm thấy mẫu giáo án.");

            if (string.IsNullOrEmpty(sub1))
            {
                if (method == "GET") return JsonOk(new { template = FormatTemplatePayload(tpl) });
                if (method == "DELETE")
                {
                    if (!string.IsNullOrWhiteSpace(tpl.DocxPath) &&
                        TeacherUtils.IsPathInside(_storage.Paths.Templates, tpl.DocxPath) &&
                        File.Exists(tpl.DocxPath))
                    {
                        try { File.Delete(tpl.DocxPath); } catch { }
                    }
                    _db.DeleteSubjectTemplate(id);
                    return JsonOk(new { success = true });
                }
            }

            if ((sub1 == "analyze" && method == "POST") || (sub1 == "mapping" && method == "PATCH"))
            {
                if (!TeacherUtils.IsPathInside(_storage.Paths.Templates, tpl.DocxPath) || !File.Exists(tpl.DocxPath))
                {
                    return JsonError(400, "TEMPLATE_FILE_MISSING", "Không tìm thấy tệp DOCX gốc trong kho mẫu.");
                }

                var buf = File.ReadAllBytes(tpl.DocxPath);
                ManualMappingOverrides? overrides = null;
                if (body.ValueKind == JsonValueKind.Object)
                {
                    if (body.TryGetProperty("manualOverrides", out var mo) && mo.ValueKind == JsonValueKind.Object)
                        overrides = JsonSerializer.Deserialize<ManualMappingOverrides>(mo.GetRawText(), JsonOptions);
                    else if (body.TryGetProperty("mapping", out var mp) && mp.ValueKind == JsonValueKind.Object)
                        overrides = JsonSerializer.Deserialize<ManualMappingOverrides>(mp.GetRawText(), JsonOptions);
                    else if (body.TryGetProperty("overrides", out var ov) && ov.ValueKind == JsonValueKind.Object)
                        overrides = JsonSerializer.Deserialize<ManualMappingOverrides>(ov.GetRawText(), JsonOptions);
                    else
                    {
                        var direct = JsonSerializer.Deserialize<ManualMappingOverrides>(body.GetRawText(), JsonOptions);
                        if (direct != null && direct.HasAnyOverride())
                        {
                            overrides = direct;
                        }
                    }
                }

                var analysis = WordTemplateAnalyzer.Analyze(buf, new TemplateAnalyzeOptions
                {
                    TemplateId = tpl.Id,
                    Filename = tpl.Name,
                    ManualOverrides = overrides
                });
                var anaJson = JsonSerializer.Serialize(analysis);
                _db.UpdateSubjectTemplateAnalysis(tpl.Id, anaJson);
                var updated = _db.GetSubjectTemplate(tpl.Id)!;
                return JsonOk(new { success = true, template = FormatTemplatePayload(updated), analysis });
            }

            if (sub1 == "analysis" && method == "GET")
            {
                var analyzedObj = TryParseJsonElement(tpl.AnalyzedJson);
                var isStale = string.IsNullOrWhiteSpace(tpl.DocxPath) || !File.Exists(tpl.DocxPath);
                if (!isStale && !string.IsNullOrWhiteSpace(tpl.AnalyzedJson))
                {
                    var profile = JsonSerializer.Deserialize<WordTemplateAnalysis>(tpl.AnalyzedJson!, JsonOptions);
                    if (profile != null)
                    {
                        isStale = WordTemplateAnalyzer.IsTemplateAnalysisStale(profile, File.ReadAllBytes(tpl.DocxPath)).IsStale;
                    }
                }
                return JsonOk(new { success = true, analysis = analyzedObj, isStale, freshness = new { isStale } });
            }

            return JsonError(404, "NOT_FOUND", $"Route subject-templates/{sub1} không tồn tại.");
        }

        // =========================================================================
        // SCHEDULES & SCHEDULE ITEMS (/api/teacher/schedules*, /schedule-items*)
        // =========================================================================

        private async Task<TeacherHttpResponse> HandleSchedulesAsync(
            string method,
            string id,
            string sub1,
            string sub2,
            JsonElement body,
            CancellationToken ct)
        {
            if (string.IsNullOrEmpty(id) || id == "upload")
            {
                if (method == "GET")
                {
                    return JsonOk(new { schedules = _db.ListSchedules() });
                }

                if (method == "POST")
                {
                    var filename = GetString(body, "filename") ?? string.Empty;
                    var b64 = GetString(body, "base64");
                    var rawPath = string.Empty;
                    var fileHash = string.Empty;
                    var parseStatus = "pending";

                    if (!string.IsNullOrWhiteSpace(b64) && !string.IsNullOrWhiteSpace(filename))
                    {
                        var bytes = DecodeBase64Payload(b64!);
                        var isPdf = filename.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase);
                        var isDocx = filename.EndsWith(".docx", StringComparison.OrdinalIgnoreCase);
                        if (!isPdf && !isDocx)
                        {
                            return JsonError(400, "INVALID_FILE_TYPE", "Chỉ chấp nhận .docx hoặc .pdf.");
                        }
                        if (!TeacherUtils.ValidateFileSignature(bytes, isPdf ? "pdf" : "docx"))
                        {
                            return JsonError(400, "INVALID_FILE_SIGNATURE", "Chữ ký tệp không khớp định dạng.");
                        }
                        rawPath = _storage.SaveScheduleFile($"{DateTimeOffset.UtcNow.ToUnixTimeMilliseconds()}_{filename}", bytes);
                        fileHash = TeacherStorage.ComputeSha256Hex(bytes);
                        parseStatus = "ready";
                    }

                    var sch = _db.CreateSchedule(new TeachingScheduleRecord
                    {
                        WeekNumber = GetInt(body, "weekNumber") ?? GetInt(body, "week_number"),
                        StartDate = GetString(body, "startDate") ?? GetString(body, "start_date") ?? string.Empty,
                        EndDate = GetString(body, "endDate") ?? GetString(body, "end_date") ?? string.Empty,
                        RawFilename = filename,
                        RawPath = rawPath,
                        FileHash = fileHash,
                        ParseStatus = parseStatus
                    });

                    if (body.ValueKind == JsonValueKind.Object && body.TryGetProperty("items", out var itEl) && itEl.ValueKind == JsonValueKind.Array)
                    {
                        var list = DeserializeScheduleItems(itEl);
                        foreach (var it in list)
                        {
                            it.ScheduleId = sch.Id;
                            _db.AddScheduleItem(it);
                        }
                    }

                    var full = _db.GetSchedule(sch.Id)!;
                    return JsonOk(new
                    {
                        scheduleId = full.Id,
                        filename,
                        type = filename.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? "pdf" : "docx",
                        status = full.ParseStatus,
                        schedule = full
                    }, 201);
                }
            }

            var schedule = _db.GetSchedule(id);
            if (schedule == null) return JsonError(404, "SCHEDULE_NOT_FOUND", "Không tìm thấy kế hoạch tuần.");

            if (string.IsNullOrEmpty(sub1))
            {
                if (method == "GET") return JsonOk(new { schedule });
                if (method == "DELETE")
                {
                    _db.DeleteSchedule(id);
                    return JsonOk(new { success = true });
                }
            }

            if (sub1 == "parse" && method == "POST")
            {
                if (string.IsNullOrWhiteSpace(schedule.RawPath) ||
                    !TeacherUtils.IsPathInside(_storage.Paths.Schedules, schedule.RawPath) ||
                    !File.Exists(schedule.RawPath))
                {
                    return JsonError(400, "SCHEDULE_FILE_NOT_FOUND", "Kế hoạch tuần chưa có tệp nguồn hợp lệ.");
                }

                var profile = _db.GetTeachingProfileV2();
                var bytes = File.ReadAllBytes(schedule.RawPath!);
                var isPdf = schedule.RawPath!.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase);

                var parsed = isPdf
                    ? await PdfScheduleParser.ParseAsync(bytes, new ScheduleParseOptions { Profile = profile }, ct).ConfigureAwait(false)
                    : DocxScheduleParserV2.Parse(bytes, new ScheduleParseOptions { Profile = profile });

                var records = parsed.Items.Select(v2 => new TeachingScheduleItemRecord
                {
                    ScheduleId = schedule.Id,
                    Date = v2.TeachingDate,
                    DayOfWeek = v2.DayOfWeek,
                    PeriodNumber = v2.SchedulePeriod,
                    Subject = !string.IsNullOrWhiteSpace(v2.OriginalSubject) ? v2.OriginalSubject : v2.CanonicalSubject,
                    LessonTitle = !string.IsNullOrWhiteSpace(v2.NormalizedLessonTitle) ? v2.NormalizedLessonTitle : v2.OriginalLessonTitle,
                    LessonPart = v2.LessonPart,
                    Adjustment = v2.RawAdjustments,
                    TeacherType = v2.IsSpecialist ? "specialist" : "homeroom",
                    ShouldGenerate = v2.ShouldGenerate ? 1 : 0,
                    ParseConfidence = v2.ParseConfidence,
                    RawText = v2.RawText,
                    ParseNotes = string.Join("; ", v2.Issues.Select(i => i.Message)),
                    Status = "pending"
                }).ToList();

                _db.ReplaceScheduleItems(schedule.Id, records);
                _db.UpdateScheduleParseResult(
                    schedule.Id,
                    parsed.Schedule.WeekNumber,
                    parsed.Schedule.StartDate,
                    parsed.Schedule.EndDate,
                    "parsed",
                    null,
                    parsed.ParserVersion);

                return JsonOk(new
                {
                    success = true,
                    schedule = _db.GetSchedule(schedule.Id),
                    parseResult = parsed,
                    summary = new
                    {
                        weekNumber = parsed.Schedule.WeekNumber,
                        startDate = parsed.Schedule.StartDate,
                        endDate = parsed.Schedule.EndDate,
                        totalItems = records.Count
                    }
                });
            }

            if (sub1 == "resolve-lessons" && method == "POST")
            {
                var resolveOpts = new ScheduleResolveOptions
                {
                    Grade = GetInt(body, "grade"),
                    SeriesId = GetString(body, "seriesId") ?? GetString(body, "bookSeriesId"),
                    Force = GetBool(body, "force") ?? false
                };
                var summary = LessonResolver.ResolveScheduleLessons(_db, id, resolveOpts);
                return JsonOk(new { success = true, scheduleId = id, summary });
            }

            if (sub1 == "availability" && method == "GET")
            {
                var profile = _db.GetTeachingProfileV2();
                var grade = profile.Grade ?? 3;
                var items = schedule.Items.Select(it =>
                {
                    var canonical = TeacherUtils.NormalizeSubjectName(it.Subject);
                    var seriesId = TeachingProfileService.ResolveBookSeriesForSubject(profile, canonical);
                    var tb = LessonGroundingValidator.FindGroundedTextbooks(_db, seriesId, grade, canonical, requireIndexed: false).FirstOrDefault();
                    var tpl = _db.GetSubjectTemplateBySubject(it.Subject, grade) ?? _db.GetSubjectTemplateBySubject(canonical, grade);
                    var isSpec = it.ShouldGenerate == 0 || string.Equals(it.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase);
                    var tbIndexed = tb != null && string.Equals(tb.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase);
                    var ready = !isSpec && tbIndexed;

                    return new
                    {
                        itemId = it.Id,
                        rawSubject = it.Subject,
                        subject = canonical,
                        grade,
                        periodNumber = it.PeriodNumber,
                        lessonTitle = it.LessonTitle,
                        isSpecialist = isSpec,
                        isSkipped = isSpec,
                        isReadyForGeneration = ready,
                        hasTextbook = tb != null,
                        hasTemplate = tpl != null,
                        isReady = ready,
                        targetBookSeriesId = seriesId,
                        textbook = new
                        {
                            exists = tb != null,
                            status = tb?.IndexStatus,
                            understandingStatus = tb?.UnderstandingStatus,
                            ready = tbIndexed,
                            title = tb?.Title
                        },
                        template = new
                        {
                            available = tpl != null,
                            name = tpl?.Name
                        }
                    };
                }).ToList();

                return JsonOk(new
                {
                    scheduleId = schedule.Id,
                    weekNumber = schedule.WeekNumber,
                    totalItems = items.Count,
                    readyForGenerationCount = items.Count(i => i.isReadyForGeneration),
                    readyCount = items.Count(i => i.isReadyForGeneration),
                    specialistCount = items.Count(i => i.isSpecialist),
                    blockedCount = items.Count(i => !i.isSpecialist && !i.isReadyForGeneration),
                    items
                });
            }

            if (sub1 == "items")
            {
                if (string.IsNullOrEmpty(sub2) && method == "POST")
                {
                    var added = _db.AddScheduleItem(new TeachingScheduleItemRecord
                    {
                        ScheduleId = id,
                        Date = GetString(body, "date") ?? string.Empty,
                        DayOfWeek = GetString(body, "dayOfWeek") ?? GetString(body, "day_of_week") ?? string.Empty,
                        PeriodNumber = GetInt(body, "periodNumber") ?? GetInt(body, "period_number") ?? 1,
                        Subject = GetString(body, "subject") ?? string.Empty,
                        LessonTitle = GetString(body, "lessonTitle") ?? GetString(body, "lesson_title") ?? string.Empty,
                        LessonPart = GetString(body, "lessonPart") ?? GetString(body, "lesson_part"),
                        Adjustment = GetString(body, "adjustment")
                    });
                    return JsonOk(new { itemId = added.Id, item = added }, 201);
                }

                if (!string.IsNullOrEmpty(sub2) && (method == "PATCH" || method == "PUT"))
                {
                    var sg = GetBool(body, "shouldGenerate") ?? GetBool(body, "should_generate");
                    _db.UpdateScheduleItemFields(
                        sub2,
                        subject: GetString(body, "subject"),
                        lessonTitle: GetString(body, "lessonTitle") ?? GetString(body, "lesson_title"),
                        lessonPart: GetString(body, "lessonPart") ?? GetString(body, "lesson_part"),
                        teacherType: GetString(body, "teacherType") ?? GetString(body, "teacher_type"),
                        shouldGenerate: sg.HasValue ? (sg.Value ? 1 : 0) : (int?)null,
                        adjustment: GetString(body, "adjustment"),
                        date: GetString(body, "date"),
                        dayOfWeek: GetString(body, "dayOfWeek") ?? GetString(body, "day_of_week"),
                        periodNumber: GetInt(body, "periodNumber") ?? GetInt(body, "period_number"));
                    return JsonOk(new { item = _db.GetScheduleItem(sub2) });
                }
            }

            if (sub1 == "export-readiness" && method == "GET")
            {
                var processable = schedule.Items.Where(i => i.ShouldGenerate != 0 && !string.Equals(i.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase)).ToList();
                var skippedItems = schedule.Items.Count - processable.Count;
                var rendered = 0;
                var readinessItems = new List<object>();
                foreach (var it in schedule.Items)
                {
                    var isSpec = it.ShouldGenerate == 0 || string.Equals(it.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase);
                    if (isSpec)
                    {
                        readinessItems.Add(new
                        {
                            itemId = it.Id,
                            scheduleItemId = it.Id,
                            dayOfWeek = it.DayOfWeek,
                            periodNumber = it.PeriodNumber,
                            lessonTitle = it.LessonTitle,
                            lessonPart = it.LessonPart,
                            subject = it.Subject,
                            hasPlan = false,
                            hasDocx = false,
                            qaStatus = "skipped",
                            lessonPlanStatus = "SKIPPED",
                            wordStatus = "SKIPPED",
                            status = "SKIPPED_SPECIALIST"
                        });
                        continue;
                    }

                    var glp = _db.GetGeneratedLessonPlanByScheduleItem(it.Id);
                    var hasDocx = glp != null && !string.IsNullOrWhiteSpace(glp.DocxArtifactPath) && File.Exists(glp.DocxArtifactPath);
                    if (hasDocx) rendered++;
                    var qaPassed = glp != null && string.Equals(glp.QaStatus, "passed", StringComparison.OrdinalIgnoreCase);
                    var planStatus = glp == null ? "MISSING" : (qaPassed ? "READY" : "REVIEW");
                    var wordStatus = hasDocx ? "READY" : "MISSING";
                    var overallStatus = glp == null
                        ? "PLAN_MISSING"
                        : (!qaPassed ? "PLAN_QA_REVIEW_REQUIRED" : (hasDocx ? "READY" : "WORD_MISSING"));

                    readinessItems.Add(new
                    {
                        itemId = it.Id,
                        scheduleItemId = it.Id,
                        dayOfWeek = it.DayOfWeek,
                        periodNumber = it.PeriodNumber,
                        lessonTitle = it.LessonTitle,
                        lessonPart = it.LessonPart,
                        subject = it.Subject,
                        hasPlan = glp != null,
                        hasDocx,
                        qaStatus = glp?.QaStatus ?? "missing",
                        lessonPlanStatus = planStatus,
                        wordStatus,
                        status = overallStatus
                    });
                }
                var blockedItems = processable.Count - rendered;
                return JsonOk(new
                {
                    success = true,
                    scheduleId = id,
                    readyForExport = processable.Count > 0 && rendered == processable.Count,
                    summary = new
                    {
                        total = processable.Count,
                        rendered,
                        missing = blockedItems,
                        totalItems = schedule.Items.Count,
                        readyItems = rendered,
                        skippedItems,
                        blockedItems
                    },
                    items = readinessItems
                });
            }

            if (sub1 == "word-export")
            {
                var zipPath = _db.GetLatestScheduleExportZipPath(id);
                var exists = !string.IsNullOrWhiteSpace(zipPath) && File.Exists(zipPath);
                if (sub2 == "download" && method == "GET")
                {
                    if (!exists) return JsonError(404, "EXPORT_NOT_FOUND", "Chưa có tệp ZIP giáo án tuần.");
                    if (!TeacherUtils.IsPathInside(_storage.Paths.WeekExports, zipPath) &&
                        !TeacherUtils.IsPathInside(_storage.BaseDir, zipPath))
                    {
                        return JsonError(403, "FORBIDDEN", "Đường dẫn tệp ZIP không hợp lệ.");
                    }
                    return FileDownloadResponse(File.ReadAllBytes(zipPath!), "application/zip", Path.GetFileName(zipPath!));
                }
                var processable = schedule.Items.Where(i => i.ShouldGenerate != 0 && !string.Equals(i.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase)).ToList();
                var skippedCount = schedule.Items.Count - processable.Count;
                var exported = processable.Count(i =>
                {
                    var g = _db.GetGeneratedLessonPlanByScheduleItem(i.Id);
                    return g != null && !string.IsNullOrWhiteSpace(g.DocxArtifactPath) && File.Exists(g.DocxArtifactPath);
                });
                var blockedCount = processable.Count - exported;
                return JsonOk(new
                {
                    success = true,
                    exists,
                    exportedCount = exported,
                    totalCount = processable.Count,
                    blockedCount,
                    skippedCount,
                    isPartial = blockedCount > 0,
                    downloadUrl = exists ? $"/api/teacher/schedules/{id}/word-export/download" : null
                });
            }

            if ((sub1 == "render-missing-docx" || sub1 == "export-word-zip") && method == "POST")
            {
                var job = _db.CreateJob(sub1, id);
                _ = Task.Run(() =>
                {
                    try
                    {
                        var profile = _db.GetTeachingProfileV2();
                        var processable = schedule.Items.Where(i => i.ShouldGenerate != 0 && !string.Equals(i.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase)).ToList();
                        var files = new List<(string ScheduleItemId, string Name, byte[] Bytes)>();
                        for (var idx = 0; idx < processable.Count; idx++)
                        {
                            var item = processable[idx];
                            var glp = _db.GetGeneratedLessonPlanByScheduleItem(item.Id);
                            if (glp != null)
                            {
                                var (bytes, name, _) = EnsurePlanDocxBytes(glp, item, profile);
                                files.Add((item.Id, $"{idx + 1:D2}_{name}", bytes));
                            }
                            var pct = (int)((idx + 1) * 90.0 / Math.Max(1, processable.Count));
                            var msg = $"Đã xử lý {idx + 1}/{processable.Count}";
                            _db.UpdateJob(job.Id, "running", pct, msg);
                            _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "running", progress = pct, message = msg });
                        }

                        string? zipFilename = null;
                        if (sub1 == "export-word-zip" && files.Count > 0)
                        {
                            zipFilename = $"GiaoAn_Tuan_{schedule.WeekNumber ?? 1}_{DateTimeOffset.UtcNow.ToUnixTimeSeconds()}.zip";
                            var zipPath = _storage.GetWeekExportPath(zipFilename);
                            if (!TeacherUtils.IsPathInside(_storage.Paths.WeekExports, zipPath))
                            {
                                throw new InvalidOperationException("UNSAFE_PATH: Đường dẫn tệp ZIP vượt ngoài thư mục cho phép.");
                            }

                            var expectedManifest = new WeekExportExpectedManifest
                            {
                                ExpectedDocxCount = files.Count,
                                ExpectedTotalItems = schedule.Items.Count,
                                StrictEntries = true
                            };
                            var manifestItems = new List<object>();
                            foreach (var f in files)
                            {
                                expectedManifest.Items.Add(new WeekExportExpectedItem
                                {
                                    ScheduleItemId = f.ScheduleItemId,
                                    ZipEntryName = f.Name
                                });
                                manifestItems.Add(new
                                {
                                    scheduleItemId = f.ScheduleItemId,
                                    zipEntryName = f.Name,
                                    sha256 = TeacherStorage.ComputeSha256Hex(f.Bytes),
                                    sizeBytes = f.Bytes.Length
                                });
                            }

                            var manifestJson = JsonSerializer.Serialize(new
                            {
                                version = WeekExporterV2.Version,
                                scheduleId = schedule.Id,
                                weekNumber = schedule.WeekNumber ?? 1,
                                stats = new
                                {
                                    total = schedule.Items.Count,
                                    exported = files.Count
                                },
                                items = manifestItems,
                                generatedAt = DateTime.UtcNow.ToString("O")
                            });

                            var tempZipPath = Path.Combine(_storage.Paths.Temp, $"{Guid.NewGuid():N}.zip.tmp");
                            try
                            {
                                using (var fs = new FileStream(tempZipPath, FileMode.Create, FileAccess.Write, FileShare.None))
                                using (var zip = new ZipArchive(fs, ZipArchiveMode.Create))
                                {
                                    foreach (var f in files)
                                    {
                                        var entry = zip.CreateEntry(f.Name, CompressionLevel.Optimal);
                                        using var es = entry.Open();
                                        es.Write(f.Bytes, 0, f.Bytes.Length);
                                    }

                                    var manEntry = zip.CreateEntry("MANIFEST.json", CompressionLevel.Optimal);
                                    using (var ms = manEntry.Open())
                                    {
                                        var manBytes = Encoding.UTF8.GetBytes(manifestJson);
                                        ms.Write(manBytes, 0, manBytes.Length);
                                    }
                                }

                                var zipBytes = File.ReadAllBytes(tempZipPath);
                                var qaResult = WeekExporterV2.ValidateWeekExportZip(zipBytes, expectedManifest);
                                if (!qaResult.Passed)
                                {
                                    throw new InvalidOperationException("EXPORT_QA_FAILED: " + string.Join("; ", qaResult.Errors));
                                }

                                if (File.Exists(zipPath)) File.Delete(zipPath);
                                File.Move(tempZipPath, zipPath);

                                var zipSha256 = TeacherStorage.ComputeSha256Hex(zipBytes);
                                _db.SaveScheduleExport(schedule.Id, zipPath, "completed", manifestJson, zipSha256);
                            }
                            finally
                            {
                                if (File.Exists(tempZipPath))
                                {
                                    try { File.Delete(tempZipPath); } catch { }
                                }
                            }
                        }
                        var resultPayload = new { count = files.Count, zipFilename };
                        _db.UpdateJob(job.Id, "completed", 100, "Hoàn tất xuất giáo án Word.", JsonSerializer.Serialize(resultPayload));
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "completed", progress = 100, result = resultPayload });
                    }
                    catch (Exception ex)
                    {
                        _db.UpdateJob(job.Id, "failed", 0, ex.Message, error: ex.Message);
                        _eventPublisher?.Invoke("teacher_job_event", new { jobId = job.Id, status = "failed", error = ex.Message });
                    }
                });

                return JsonOk(new { ok = true, success = true, jobId = job.Id, status = "pending" }, 202);
            }

            return JsonError(404, "NOT_FOUND", $"Route schedules/{sub1} không tồn tại.");
        }

        private async Task<TeacherHttpResponse> HandleScheduleItemsAsync(
            string method,
            string id,
            string sub1,
            string sub2,
            JsonElement body,
            CancellationToken ct)
        {
            var item = _db.GetScheduleItem(id);
            if (item == null)
            {
                return JsonError(404, "SCHEDULE_ITEM_NOT_FOUND", "Không tìm thấy tiết học trong kế hoạch.");
            }

            if (sub1 == "lesson-match" && method == "POST")
            {
                if (item.ShouldGenerate == 0 || string.Equals(item.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase))
                {
                    return JsonError(400, "SCHEDULE_ITEM_SKIPPED", "Không thể khớp bài cho tiết chuyên biệt.");
                }
                var lessonId = GetString(body, "lessonId") ?? GetString(body, "matched_lesson_id");
                if (string.IsNullOrWhiteSpace(lessonId))
                {
                    return JsonError(400, "LESSON_NOT_FOUND", "Thiếu lessonId.");
                }

                var profile = _db.GetTeachingProfileV2();
                var grounding = LessonGroundingValidator.ValidateLessonGrounding(_db, new LessonGroundingRequest
                {
                    ScheduleItem = item,
                    LessonId = lessonId!,
                    Profile = profile,
                    ExplicitSeriesId = GetString(body, "seriesId"),
                    ExplicitGrade = GetInt(body, "grade")
                });
                if (!grounding.Valid)
                {
                    return JsonError(400, grounding.Code ?? "GROUNDING_ERROR", grounding.Reason ?? "Không đạt điều kiện ngữ liệu.");
                }

                _db.UpdateScheduleItemMatch(id, grounding.Lesson!.Id, 1.0, "manual_confirmed", null, "matched");
                return JsonOk(new
                {
                    success = true,
                    item = _db.GetScheduleItem(id),
                    lesson = grounding.Lesson,
                    textbook = grounding.Textbook
                });
            }

            if (sub1 == "evidence-pack" && method == "GET")
            {
                var profile = _db.GetTeachingProfileV2();
                var resolved = SourceResolverService.ResolveItemSource(_db, profile, item);
                return JsonOk(new { success = true, evidencePack = resolved.SourceBundle.EvidencePack, bundle = resolved.SourceBundle });
            }

            if (sub1 == "generate-plan" && method == "POST")
            {
                var profile = _db.GetTeachingProfileV2();
                var totalDuration = GetInt(body, "totalDurationMinutes");
                if (totalDuration.HasValue && totalDuration.Value > 0)
                {
                    profile.DefaultDuration = totalDuration.Value;
                }
                var resolved = SourceResolverService.ResolveItemSource(_db, profile, item);
                var bpInput = new BlueprintScheduleItemInput
                {
                    Id = item.Id,
                    ScheduleItemId = item.Id,
                    SchedulePeriod = item.PeriodNumber ?? 1,
                    DayOfWeek = item.DayOfWeek ?? "Thứ Hai",
                    TeachingDate = item.Date ?? string.Empty,
                    OriginalSubject = item.Subject,
                    CanonicalSubject = TeacherUtils.NormalizeSubjectName(item.Subject),
                    OriginalLessonTitle = item.LessonTitle,
                    NormalizedLessonTitle = item.LessonTitle,
                    LessonPart = item.LessonPart,
                    RawAdjustment = item.Adjustment,
                    IsSpecialist = item.ShouldGenerate == 0 || string.Equals(item.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase)
                };
                var aiCfg = _configService.Load();
                var gen = new LessonPlanGeneratorV2(_effectiveAiClient);
                var result = await gen.GenerateAsync(
                    bpInput,
                    profile,
                    resolved.SourceBundle.ToGeneratorSourceBundleInput(),
                    null,
                    new LessonGenerationOptions
                    {
                        Provider = aiCfg.Provider,
                        Model = string.Equals(aiCfg.Provider, "google", StringComparison.OrdinalIgnoreCase)
                            ? aiCfg.GoogleModel
                            : aiCfg.RouterModel,
                        ApiKey = aiCfg.ApiKey,
                        RouterBaseUrl = aiCfg.RouterBaseUrl
                    },
                    ct).ConfigureAwait(false);

                if (totalDuration.HasValue && totalDuration.Value > 0)
                {
                    result.Plan.DurationMinutes = totalDuration.Value;
                }

                var planJson = JsonSerializer.Serialize(result.Plan);
                var existingGlp = _db.GetGeneratedLessonPlanByScheduleItem(item.Id);
                var saved = _db.SaveGeneratedLessonPlan(new GeneratedLessonPlanRecord
                {
                    Id = existingGlp?.Id ?? string.Empty,
                    ScheduleItemId = item.Id,
                    Subject = bpInput.CanonicalSubject,
                    Grade = profile.Grade ?? 3,
                    BookSeriesId = resolved.SourceBundle.BookSeriesId,
                    LessonTitle = item.LessonTitle,
                    LessonPart = item.LessonPart,
                    PlanJson = planJson,
                    QaStatus = result.QaReport.Passed ? "passed" : "review",
                    QaWarningsJson = JsonSerializer.Serialize(result.QaReport.Warnings)
                });

                return JsonOk(new { success = true, plan = result.Plan, record = saved, qa = result.QaReport });
            }

            if (sub1 == "generated-plan" && method == "GET")
            {
                var glp = _db.GetGeneratedLessonPlanByScheduleItem(id);
                if (glp == null) return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Chưa có giáo án cho tiết dạy này.");
                return JsonOk(new
                {
                    success = true,
                    record = glp,
                    plan = TryParseJsonElement(glp.PlanJson),
                    qaStatus = glp.QaStatus,
                    qaWarnings = TryParseJsonElement(glp.QaWarningsJson),
                    freshness = new { isStale = false }
                });
            }

            if (sub1 == "approve-qa-review" && method == "POST")
            {
                var glp = _db.GetGeneratedLessonPlanByScheduleItem(id);
                if (glp == null) return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Chưa có giáo án cho tiết dạy này.");
                _db.ApproveGeneratedLessonPlanQaReview(glp.Id, GetString(body, "notes"));
                return JsonOk(new { success = true, planId = glp.Id });
            }

            if (sub1 == "word-base64" && method == "POST")
            {
                var glp = _db.GetGeneratedLessonPlanByScheduleItem(id);
                if (glp == null) return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Chưa có giáo án cho tiết dạy này.");
                var profile = _db.GetTeachingProfileV2();
                var (bytes, filename, usedTemplate) = EnsurePlanDocxBytes(glp, item, profile);
                return JsonOk(new { success = true, itemId = id, filename, usedTemplate, base64 = Convert.ToBase64String(bytes) });
            }

            if (sub1 == "render-docx" && method == "POST")
            {
                var glp = _db.GetGeneratedLessonPlanByScheduleItem(id);
                if (glp == null) return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Chưa có giáo án cho tiết dạy này.");
                var profile = _db.GetTeachingProfileV2();
                var (bytes, filename, usedTemplate) = EnsurePlanDocxBytes(glp, item, profile);
                return JsonOk(new
                {
                    success = true,
                    cached = false,
                    renderMetadata = new { filename, usedTemplate },
                    downloadUrl = $"/api/teacher/schedule-items/{id}/rendered-docx/download"
                });
            }

            if (sub1 == "rendered-docx" && method == "GET")
            {
                var glp = _db.GetGeneratedLessonPlanByScheduleItem(id);
                if (sub2 == "download")
                {
                    if (glp == null || string.IsNullOrWhiteSpace(glp.DocxArtifactPath) || !File.Exists(glp.DocxArtifactPath))
                    {
                        return JsonError(404, "RENDERED_FILE_NOT_FOUND", "Chưa có file Word đã xuất.");
                    }
                    if (!TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, glp.DocxArtifactPath))
                    {
                        return JsonError(403, "FORBIDDEN", "Đường dẫn tệp không hợp lệ.");
                    }
                    return FileDownloadResponse(File.ReadAllBytes(glp.DocxArtifactPath!), "application/vnd.openxmlformats-officedocument.wordprocessingml.document", Path.GetFileName(glp.DocxArtifactPath!));
                }

                var exists = glp != null && !string.IsNullOrWhiteSpace(glp.DocxArtifactPath) && File.Exists(glp.DocxArtifactPath);
                return JsonOk(new
                {
                    exists,
                    downloadUrl = exists ? $"/api/teacher/schedule-items/{id}/rendered-docx/download" : null,
                    renderMetadata = glp != null ? TryParseJsonElement(glp.DocxRenderMetadataJson) : null
                });
            }

            return JsonError(404, "NOT_FOUND", $"Route schedule-items/{sub1} không tồn tại.");
        }

        // =========================================================================
        // SHARED HELPERS
        // =========================================================================

        private (byte[] Bytes, string Filename, string UsedTemplate) EnsurePlanDocxBytes(
            GeneratedLessonPlanRecord glp,
            TeachingScheduleItemRecord? item,
            TeachingProfileV2 profile)
        {
            var tpl = _db.GetSubjectTemplateBySubject(item?.Subject ?? glp.Subject, glp.Grade);
            if (WeekExporterV2.IsDocxArtifactFresh(glp, _storage, tpl))
            {
                return (File.ReadAllBytes(glp.DocxArtifactPath!), Path.GetFileName(glp.DocxArtifactPath!), "SavedArtifact");
            }

            var renderInput = LessonPlanRenderInput.FromJson(glp.PlanJson);
            TemplateAnalysisProfile? tplProfile = null;
            string? tplDocxPath = null;
            string? tplId = null;
            string? tplFileHash = null;
            var usedTemplate = "Builtin Standard A4";

            if (tpl != null &&
                !string.IsNullOrWhiteSpace(tpl.DocxPath) &&
                TeacherUtils.IsPathInside(_storage.Paths.Templates, tpl.DocxPath) &&
                File.Exists(tpl.DocxPath))
            {
                tplDocxPath = tpl.DocxPath;
                tplId = tpl.Id;
                tplFileHash = TeacherStorage.ComputeSha256Hex(File.ReadAllBytes(tpl.DocxPath));
                usedTemplate = tpl.Name;
                if (!string.IsNullOrWhiteSpace(tpl.AnalyzedJson))
                {
                    try { tplProfile = PreflightService.DeserializeTemplateProfile(tpl.AnalyzedJson); } catch { }
                }
            }

            renderInput.Schedule = new ScheduleRenderContext
            {
                PeriodNumber = item?.PeriodNumber ?? 1,
                Date = item?.Date ?? string.Empty,
                DayOfWeek = item?.DayOfWeek ?? string.Empty,
                LessonPart = item?.LessonPart
            };

            var bytes = TemplateMappingEngine.RenderLessonPlanUsingTemplate(tplProfile, tplDocxPath, renderInput);
            var safeSub = TeacherUtils.SlugifyVietnamese(glp.Subject);
            var safeTitle = TeacherUtils.SlugifyVietnamese(glp.LessonTitle);
            if (safeTitle.Length > 30) safeTitle = safeTitle.Substring(0, 30);
            var filename = $"GiaoAn_{safeSub}_Lop{glp.Grade}_{safeTitle}_{glp.Id.Substring(0, Math.Min(6, glp.Id.Length))}.docx";
            var outPath = _storage.GetGeneratedLessonPlanPath(filename);
            if (!TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, outPath))
            {
                throw new InvalidOperationException("UNSAFE_PATH: Đường dẫn tệp giáo án vượt ngoài thư mục cho phép.");
            }

            var tempOut = Path.Combine(_storage.Paths.Temp, $"{Guid.NewGuid():N}.docx.tmp");
            File.WriteAllBytes(tempOut, bytes);
            if (File.Exists(outPath)) File.Delete(outPath);
            File.Move(tempOut, outPath);

            var metadataJson = JsonSerializer.Serialize(new
            {
                filename,
                usedTemplate,
                rendererVersion = WeekExporterV2.WordRendererVersion,
                planHash = WeekExporterV2.ComputePlanHash(glp.PlanJson),
                generatedPlanId = glp.Id,
                templateId = tplId ?? "builtin_a4",
                templateFileHash = tplFileHash ?? "builtin_a4_v1",
                renderedAt = DateTime.UtcNow.ToString("O")
            });

            glp.DocxArtifactPath = outPath;
            glp.DocxRenderMetadataJson = metadataJson;
            if (string.IsNullOrWhiteSpace(glp.Id))
            {
                glp = _db.SaveGeneratedLessonPlan(glp);
            }
            PersistGeneratedPlanDocxMetadata(glp.Id, outPath, metadataJson);

            return (bytes, filename, usedTemplate);
        }

        private void PersistGeneratedPlanDocxMetadata(string planId, string docxPath, string renderMetadataJson)
        {
            if (string.IsNullOrWhiteSpace(planId)) return;
            var csb = new SqliteConnectionStringBuilder
            {
                DataSource = _db.DbPath,
                Mode = SqliteOpenMode.ReadWrite,
                Pooling = false,
                DefaultTimeout = 5
            };
            using var conn = new SqliteConnection(csb.ToString());
            conn.Open();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = @"
                UPDATE generated_lesson_plans
                SET docx_artifact_path = @dp,
                    docx_render_metadata_json = @dm,
                    updated_at = @u
                WHERE id = @id";
            cmd.Parameters.AddWithValue("@dp", docxPath);
            cmd.Parameters.AddWithValue("@dm", renderMetadataJson);
            cmd.Parameters.AddWithValue("@u", DateTime.UtcNow.ToString("O"));
            cmd.Parameters.AddWithValue("@id", planId);
            cmd.ExecuteNonQuery();
        }

        private static string? LocateSampleTemplatesDirectory()
        {
            var dir = AppDomain.CurrentDomain.BaseDirectory;
            for (var i = 0; i < 8 && !string.IsNullOrWhiteSpace(dir); i++)
            {
                var candidate = Path.Combine(dir!, "output", "Mau_tung_mon_theo_KHBD_Thu_Trang");
                if (Directory.Exists(candidate)) return candidate;
                var parent = Directory.GetParent(dir!);
                dir = parent?.FullName;
            }
            return null;
        }

        private static object FormatTemplatePayload(SubjectTemplateRecord tpl) => new
        {
            id = tpl.Id,
            subject = tpl.Subject,
            grade_scope = tpl.GradeScope,
            name = tpl.Name,
            docx_path = tpl.DocxPath,
            is_default = tpl.IsDefault,
            analyzed_json = tpl.AnalyzedJson,
            analyzed = TryParseJsonElement(tpl.AnalyzedJson),
            created_at = tpl.CreatedAt,
            updated_at = tpl.UpdatedAt
        };

        private static TeachingProfileV2 MergeProfilePatch(TeachingProfileV2 existing, JsonElement body)
        {
            if (body.ValueKind != JsonValueKind.Object) return TeachingProfileService.CreateTeachingProfileV2(existing);

            var patch = JsonSerializer.Deserialize<TeachingProfileV2>(body.GetRawText(), JsonOptions);
            if (patch == null) return TeachingProfileService.CreateTeachingProfileV2(existing);

            if (!string.IsNullOrWhiteSpace(patch.TeacherName)) existing.TeacherName = existing.Teacher = patch.TeacherName;
            if (!string.IsNullOrWhiteSpace(patch.Teacher)) existing.Teacher = existing.TeacherName = patch.Teacher;
            if (!string.IsNullOrWhiteSpace(patch.SchoolName)) existing.SchoolName = existing.School = patch.SchoolName;
            if (!string.IsNullOrWhiteSpace(patch.School)) existing.School = existing.SchoolName = patch.School;
            if (!string.IsNullOrWhiteSpace(patch.ClassName)) existing.ClassName = patch.ClassName;
            if (!string.IsNullOrWhiteSpace(patch.Province)) existing.Province = existing.Locality = patch.Province;
            if (!string.IsNullOrWhiteSpace(patch.Locality)) existing.Locality = existing.Province = patch.Locality;

            var patchGrade = GetInt(body, "grade") ?? GetInt(body, "defaultGrade");
            if (patchGrade.HasValue)
            {
                existing.Grade = patchGrade.Value;
            }
            else if (patch.Grade.HasValue)
            {
                existing.Grade = patch.Grade;
            }

            if (!string.IsNullOrWhiteSpace(patch.DefaultBookSeriesId)) existing.DefaultBookSeriesId = patch.DefaultBookSeriesId;
            else
            {
                var dbs = GetString(body, "defaultBookSeriesId");
                if (!string.IsNullOrWhiteSpace(dbs)) existing.DefaultBookSeriesId = dbs;
            }

            if (!string.IsNullOrWhiteSpace(patch.LibraryPolicy)) existing.LibraryPolicy = patch.LibraryPolicy;
            if (patch.SpecialistTeachers != null && body.TryGetProperty("specialistTeachers", out _))
            {
                existing.SpecialistTeachers = new Dictionary<string, string>(patch.SpecialistTeachers, StringComparer.OrdinalIgnoreCase);
            }
            if (patch.SubjectBooks != null && patch.SubjectBooks.Count > 0)
            {
                foreach (var kv in patch.SubjectBooks) existing.SubjectBooks[kv.Key] = kv.Value;
            }
            if (body.TryGetProperty("subjectOverrides", out var soEl) && soEl.ValueKind == JsonValueKind.Object)
            {
                existing.SubjectBooks ??= new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase);
                foreach (var prop in soEl.EnumerateObject())
                {
                    if (string.IsNullOrWhiteSpace(prop.Name)) continue;
                    if (prop.Value.ValueKind == JsonValueKind.String)
                    {
                        var seriesVal = prop.Value.GetString();
                        if (!string.IsNullOrWhiteSpace(seriesVal))
                        {
                            existing.SubjectBooks[prop.Name] = new SubjectBookMapping
                            {
                                Series = seriesVal,
                                Volume = existing.TextbookVolume > 0 ? existing.TextbookVolume : 1
                            };
                        }
                    }
                    else if (prop.Value.ValueKind == JsonValueKind.Object)
                    {
                        var mapping = JsonSerializer.Deserialize<SubjectBookMapping>(prop.Value.GetRawText(), JsonOptions);
                        if (mapping != null)
                        {
                            existing.SubjectBooks[prop.Name] = mapping;
                        }
                    }
                }
            }
            if (patch.SubjectOwnership != null && body.TryGetProperty("subjectOwnership", out _))
            {
                existing.SubjectOwnership = new Dictionary<string, string>(patch.SubjectOwnership, StringComparer.OrdinalIgnoreCase);
            }

            return TeachingProfileService.CreateTeachingProfileV2(existing);
        }

        private static List<TeachingScheduleItemRecord> DeserializeScheduleItems(JsonElement arrayEl)
        {
            var result = new List<TeachingScheduleItemRecord>();
            if (arrayEl.ValueKind != JsonValueKind.Array) return result;

            foreach (var el in arrayEl.EnumerateArray())
            {
                if (el.ValueKind != JsonValueKind.Object) continue;

                var teacherType = GetStringAny(el, "teacherType", "teacher_type") ?? "homeroom";
                var shouldGenerateBool = GetBoolAny(el, "shouldGenerate", "should_generate");
                var shouldGenerateInt = GetIntAny(el, "shouldGenerate", "should_generate");
                var shouldGenerate = shouldGenerateBool.HasValue
                    ? (shouldGenerateBool.Value ? 1 : 0)
                    : (shouldGenerateInt.HasValue
                        ? (shouldGenerateInt.Value != 0 ? 1 : 0)
                        : (string.Equals(teacherType, "specialist", StringComparison.OrdinalIgnoreCase) ? 0 : 1));

                result.Add(new TeachingScheduleItemRecord
                {
                    Id = GetStringAny(el, "id") ?? string.Empty,
                    ScheduleId = GetStringAny(el, "scheduleId", "schedule_id") ?? string.Empty,
                    Date = GetStringAny(el, "date", "teachingDate", "teaching_date"),
                    DayOfWeek = GetStringAny(el, "dayOfWeek", "day_of_week"),
                    PeriodNumber = GetIntAny(el, "periodNumber", "period_number", "schedulePeriod", "schedule_period"),
                    Subject = GetStringAny(el, "subject", "originalSubject", "original_subject") ?? string.Empty,
                    LessonTitle = GetStringAny(el, "lessonTitle", "lesson_title") ?? string.Empty,
                    LessonPart = GetStringAny(el, "lessonPart", "lesson_part"),
                    Adjustment = GetStringAny(el, "adjustment", "rawAdjustment", "raw_adjustment"),
                    TeacherType = teacherType,
                    ShouldGenerate = shouldGenerate,
                    MatchedLessonId = GetStringAny(el, "matchedLessonId", "matched_lesson_id"),
                    MatchConfidence = GetDoubleAny(el, "matchConfidence", "match_confidence") ?? 0,
                    MatchMethod = GetStringAny(el, "matchMethod", "match_method"),
                    MatchCandidatesJson = GetStringAny(el, "matchCandidatesJson", "match_candidates_json"),
                    ParseConfidence = GetDoubleAny(el, "parseConfidence", "parse_confidence") ?? 0,
                    RawText = GetStringAny(el, "rawText", "raw_text"),
                    ParseNotes = GetStringAny(el, "parseNotes", "parse_notes"),
                    Status = GetStringAny(el, "status") ?? (shouldGenerate == 0 ? "skipped" : "pending")
                });
            }

            return result;
        }

        private static string? GetStringAny(JsonElement obj, params string[] propNames)
        {
            foreach (var name in propNames)
            {
                var v = GetString(obj, name);
                if (v != null) return v;
            }
            return null;
        }

        private static int? GetIntAny(JsonElement obj, params string[] propNames)
        {
            foreach (var name in propNames)
            {
                var v = GetInt(obj, name);
                if (v.HasValue) return v.Value;
            }
            return null;
        }

        private static double? GetDoubleAny(JsonElement obj, params string[] propNames)
        {
            foreach (var name in propNames)
            {
                var v = GetDouble(obj, name);
                if (v.HasValue) return v.Value;
            }
            return null;
        }

        private static bool? GetBoolAny(JsonElement obj, params string[] propNames)
        {
            if (obj.ValueKind != JsonValueKind.Object) return null;
            foreach (var name in propNames)
            {
                if (!obj.TryGetProperty(name, out var el)) continue;
                if (el.ValueKind == JsonValueKind.True) return true;
                if (el.ValueKind == JsonValueKind.False) return false;
                if (el.ValueKind == JsonValueKind.Number && el.TryGetInt32(out var iv)) return iv != 0;
                if (el.ValueKind == JsonValueKind.String)
                {
                    var s = el.GetString()?.Trim();
                    if (string.Equals(s, "true", StringComparison.OrdinalIgnoreCase) || s == "1") return true;
                    if (string.Equals(s, "false", StringComparison.OrdinalIgnoreCase) || s == "0") return false;
                }
            }
            return null;
        }

        private static TeacherHttpResponse JsonOk(object data, int statusCode = 200) => new TeacherHttpResponse
        {
            StatusCode = statusCode,
            ContentType = "application/json; charset=utf-8",
            Data = data
        };

        private static TeacherHttpResponse JsonError(int statusCode, string code, string message) => new TeacherHttpResponse
        {
            StatusCode = statusCode,
            ContentType = "application/json; charset=utf-8",
            Data = new { error = message, code }
        };

        private static TeacherHttpResponse FileDownloadResponse(byte[] bytes, string contentType, string filename) => new TeacherHttpResponse
        {
            StatusCode = 200,
            ContentType = contentType,
            IsBase64 = true,
            Filename = filename,
            BodyBase64 = Convert.ToBase64String(bytes)
        };

        private static byte[] DecodeBase64Payload(string b64)
        {
            var commaIdx = b64.IndexOf(',');
            var clean = commaIdx >= 0 ? b64.Substring(commaIdx + 1) : b64;
            return Convert.FromBase64String(clean);
        }

        private static JsonElement ParseBodyJson(string? rawBody)
        {
            if (string.IsNullOrWhiteSpace(rawBody)) return default;
            try
            {
                using var doc = JsonDocument.Parse(rawBody!);
                return doc.RootElement.Clone();
            }
            catch
            {
                return default;
            }
        }

        private static JsonElement? TryParseJsonElement(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            try
            {
                using var doc = JsonDocument.Parse(raw!);
                return doc.RootElement.Clone();
            }
            catch
            {
                return null;
            }
        }

        private static Dictionary<string, string> ParseQueryString(string queryString)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (string.IsNullOrWhiteSpace(queryString)) return dict;
            foreach (var pair in queryString.Split(new[] { '&' }, StringSplitOptions.RemoveEmptyEntries))
            {
                var eq = pair.IndexOf('=');
                if (eq < 0) dict[Uri.UnescapeDataString(pair)] = string.Empty;
                else dict[Uri.UnescapeDataString(pair.Substring(0, eq))] = Uri.UnescapeDataString(pair.Substring(eq + 1).Replace('+', ' '));
            }
            return dict;
        }

        private static string? GetString(JsonElement obj, string propName) =>
            obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.ValueKind == JsonValueKind.String
                ? el.GetString()
                : null;

        private static int? GetInt(JsonElement obj, string propName)
        {
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(propName, out var el)) return null;
            if (el.ValueKind == JsonValueKind.Number && el.TryGetInt32(out var val)) return val;
            if (el.ValueKind == JsonValueKind.String && int.TryParse(el.GetString(), out var sval)) return sval;
            return null;
        }

        private static double? GetDouble(JsonElement obj, string propName) =>
            obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(propName, out var el) && el.TryGetDouble(out var val)
                ? val
                : (double?)null;

        private static bool? GetBool(JsonElement obj, string propName)
        {
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(propName, out var el)) return null;
            if (el.ValueKind == JsonValueKind.True) return true;
            if (el.ValueKind == JsonValueKind.False) return false;
            return null;
        }
    }
}
