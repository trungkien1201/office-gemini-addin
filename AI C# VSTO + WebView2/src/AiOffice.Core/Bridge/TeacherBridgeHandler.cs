using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher;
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

namespace AiOffice.Core.Bridge
{
    public sealed class TeacherHttpResponse
    {
        [JsonPropertyName("statusCode")]
        public int StatusCode { get; set; } = 200;

        [JsonPropertyName("contentType")]
        public string ContentType { get; set; } = "application/json; charset=utf-8";

        [JsonPropertyName("isBase64")]
        public bool IsBase64 { get; set; }

        [JsonPropertyName("filename")]
        public string? Filename { get; set; }

        [JsonPropertyName("bodyBase64")]
        public string? BodyBase64 { get; set; }

        [JsonPropertyName("data")]
        public object? Data { get; set; }
    }

    /// <summary>
    /// Handles all /api/teacher/* JSON and binary routes inside WebView2 without Node.js HTTP servers.
    /// Maps REST routes to TeacherDbContext, WeekRunOrchestrator, parsers, template analyzer, and indexer.
    /// </summary>
    public sealed partial class TeacherBridgeHandler : IDisposable
    {
        private const int MaxUploadBytes = 50 * 1024 * 1024;
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };
        private static readonly Regex ValidSlugRegex = new Regex(@"^[a-z0-9]+(?:-[a-z0-9]+)*$", RegexOptions.Compiled);

        private readonly SharedConfigService _configService;
        private readonly AiGatewayClient _gatewayClient;
        private readonly Action<string, object>? _eventPublisher;
        private readonly TeacherStorage _storage;
        private readonly TeacherDbContext _db;
        private readonly bool _ownsDb;
        private readonly ILessonAiClient _effectiveAiClient;
        private readonly WeekRunOrchestrator _orchestrator;
        private readonly ConcurrentDictionary<string, bool> _runningIndexJobs = new ConcurrentDictionary<string, bool>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, bool> _runningUnderstandJobs = new ConcurrentDictionary<string, bool>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, bool> _runningBatchScheduleJobs = new ConcurrentDictionary<string, bool>(StringComparer.Ordinal);

        public TeacherDbContext Db => _db;
        public TeacherStorage Storage => _storage;
        public WeekRunOrchestrator Orchestrator => _orchestrator;

        public TeacherBridgeHandler(
            SharedConfigService configService,
            AiGatewayClient gatewayClient,
            Action<string, object>? eventPublisher = null,
            TeacherDbContext? db = null,
            TeacherStorage? storage = null,
            ILessonAiClient? aiClient = null)
        {
            _configService = configService ?? throw new ArgumentNullException(nameof(configService));
            _gatewayClient = gatewayClient ?? throw new ArgumentNullException(nameof(gatewayClient));
            _eventPublisher = eventPublisher;
            _storage = storage ?? db?.Storage ?? new TeacherStorage();
            _db = db ?? new TeacherDbContext(_storage.Paths.DbFile, _storage);
            _ownsDb = db == null;
            _effectiveAiClient = aiClient ?? new SharedConfigGatewayLessonClient(_configService, _gatewayClient);

            _orchestrator = new WeekRunOrchestrator(_db, _storage, _effectiveAiClient);
            _orchestrator.ProgressPublished += evt =>
            {
                _eventPublisher?.Invoke("teacher_week_run_event", evt);
            };
        }

        public void Dispose()
        {
            if (_ownsDb)
            {
                _db.Dispose();
            }
        }

        public async Task<TeacherHttpResponse> HandleHttpRequestAsync(
            string? method,
            string? rawUrl,
            string? rawBody,
            CancellationToken ct = default)
        {
            var httpMethod = string.IsNullOrWhiteSpace(method) ? "GET" : method!.Trim().ToUpperInvariant();
            var fullUrl = string.IsNullOrWhiteSpace(rawUrl) ? "/" : rawUrl!.Trim();
            var qIdx = fullUrl.IndexOf('?');
            var pathname = qIdx >= 0 ? fullUrl.Substring(0, qIdx) : fullUrl;
            var queryString = qIdx >= 0 ? fullUrl.Substring(qIdx + 1) : string.Empty;
            var query = ParseQueryString(queryString);
            var body = ParseBodyJson(rawBody);

            const string prefix = "/api/teacher/";
            var rel = pathname.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                ? pathname.Substring(prefix.Length)
                : pathname.TrimStart('/');
            rel = rel.Trim('/');
            var parts = rel.Length == 0
                ? Array.Empty<string>()
                : rel.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries).Select(Uri.UnescapeDataString).ToArray();

            var resource = parts.Length > 0 ? parts[0] : string.Empty;
            var id = parts.Length > 1 ? parts[1] : string.Empty;
            var sub1 = parts.Length > 2 ? parts[2] : string.Empty;
            var sub2 = parts.Length > 3 ? parts[3] : string.Empty;

            try
            {
                switch (resource)
                {
                    case "v2":
                        return await HandleV2RoutesAsync(httpMethod, parts, body, ct).ConfigureAwait(false);
                    case "overview":
                        return JsonOk(BuildOverviewResponse());
                    case "capabilities":
                        return JsonOk(new
                        {
                            googleModels = new[] { "gemini-2.5-flash", "gemini-3.8-flash" },
                            defaultTextModel = "gemini-2.5-flash",
                            defaultImageModel = "gemini-3.1-flash-image",
                            supportsVision = true,
                            supportsMorph = false,
                            maxPdfBytes = 200 * 1024 * 1024,
                            officeHost = "Word VSTO + WebView2"
                        });
                    case "provider-session":
                        return HandleProviderSession(httpMethod, body);
                    case "book-series":
                        return HandleBookSeries(httpMethod, body);
                    case "profile":
                        return HandleV1Profile(httpMethod, body);
                    case "textbooks":
                        return HandleTextbooks(httpMethod, id, sub1, sub2, query, body);
                    case "catalog":
                        return HandleCatalogItem(httpMethod, id, body);
                    case "subject-templates":
                        return HandleSubjectTemplates(httpMethod, id, sub1, body);
                    case "schedules":
                        return await HandleSchedulesAsync(httpMethod, id, sub1, sub2, body, ct).ConfigureAwait(false);
                    case "schedule-items":
                        return await HandleScheduleItemsAsync(httpMethod, id, sub1, sub2, body, ct).ConfigureAwait(false);
                    case "jobs":
                        return HandleJobs(id);
                    default:
                        return JsonError(404, "NOT_FOUND", $"Route không tồn tại: {pathname}");
                }
            }
            catch (WeekRunException wex)
            {
                var status = wex.Code == "WEEK_RUN_NOT_FOUND" ? 404 : (wex.Code == "REVISION_CONFLICT" ? 409 : 400);
                return JsonError(status, wex.Code, wex.Message);
            }
            catch (ScheduleException sex)
            {
                return JsonError(400, sex.Code, sex.Message);
            }
            catch (DocxPackageException dex)
            {
                return JsonError(400, dex.Code, dex.Message);
            }
            catch (TextbookException tex)
            {
                return JsonError(400, tex.Code, tex.Message);
            }
            catch (CatalogException cex)
            {
                return JsonError(400, cex.Code, cex.Message);
            }
            catch (EvidenceException eex)
            {
                return JsonError(400, eex.Code, eex.Message);
            }
            catch (Exception ex)
            {
                return JsonError(500, "INTERNAL_ERROR", ex.Message);
            }
        }

        // =========================================================================
        // V2 ROUTES (/api/teacher/v2/*)
        // =========================================================================

        private async Task<TeacherHttpResponse> HandleV2RoutesAsync(
            string method,
            string[] parts,
            JsonElement body,
            CancellationToken ct)
        {
            var group = parts.Length > 1 ? parts[1] : string.Empty;
            var runId = parts.Length > 2 ? parts[2] : string.Empty;
            var sub1 = parts.Length > 3 ? parts[3] : string.Empty;
            var sub2 = parts.Length > 4 ? parts[4] : string.Empty;
            var sub3 = parts.Length > 5 ? parts[5] : string.Empty;

            if (group == "teaching-profile")
            {
                if (method == "GET")
                {
                    var profile = _db.GetTeachingProfileV2();
                    var validation = TeachingProfileService.ValidateTeachingProfileV2(profile);
                    return JsonOk(new { profile, validation });
                }
                if (method == "PUT" || method == "POST")
                {
                    var existing = _db.GetTeachingProfileV2();
                    var updated = MergeProfilePatch(existing, body);
                    var saved = _db.SaveTeachingProfileV2(updated);
                    var validation = TeachingProfileService.ValidateTeachingProfileV2(saved);
                    return JsonOk(new { success = true, profile = saved, validation });
                }
                return JsonError(405, "METHOD_NOT_ALLOWED", "Phương thức không được hỗ trợ.");
            }

            if (group == "preflight" && method == "POST")
            {
                var profile = body.ValueKind == JsonValueKind.Object && body.TryGetProperty("profile", out var pEl) && pEl.ValueKind == JsonValueKind.Object
                    ? MergeProfilePatch(_db.GetTeachingProfileV2(), pEl)
                    : _db.GetTeachingProfileV2();

                var scheduleId = GetString(body, "scheduleId");
                if (!string.IsNullOrWhiteSpace(scheduleId))
                {
                    var eval = PreflightService.Evaluate(_db, scheduleId!, profile);
                    return JsonOk(new { readiness = eval, preflight = eval });
                }

                var items = body.ValueKind == JsonValueKind.Object && body.TryGetProperty("items", out var itEl) && itEl.ValueKind == JsonValueKind.Array
                    ? DeserializeScheduleItems(itEl)
                    : new List<TeachingScheduleItemRecord>();
                var res = PreflightService.Evaluate(profile, null, items, _db);
                return JsonOk(new { readiness = res, preflight = res });
            }

            if (group == "week-runs")
            {
                if (string.IsNullOrEmpty(runId))
                {
                    if (method == "GET")
                    {
                        var runs = _db.ListWeekRuns(50);
                        return JsonOk(new { success = true, runs });
                    }
                    if (method == "POST")
                    {
                        return await StartWeekRunRouteAsync(body, ct).ConfigureAwait(false);
                    }
                }

                // GET /api/teacher/v2/week-runs/:runId
                if (string.IsNullOrEmpty(sub1) && method == "GET")
                {
                    var detail = _orchestrator.GetRunDetail(runId);
                    return JsonOk(BuildWeekRunDetailPayload(detail));
                }

                if (sub1 == "decisions" && method == "POST")
                {
                    var decisions = body.ValueKind == JsonValueKind.Object && body.TryGetProperty("decisions", out var dEl) && dEl.ValueKind == JsonValueKind.Array
                        ? JsonSerializer.Deserialize<List<WeekRunDecisionInput>>(dEl.GetRawText(), JsonOptions) ?? new List<WeekRunDecisionInput>()
                        : new List<WeekRunDecisionInput>();
                    var expectedRev = GetInt(body, "expectedRevision") ?? 1;
                    var updated = await _orchestrator.SubmitDecisionsAsync(runId, decisions, expectedRev, ct).ConfigureAwait(false);
                    return JsonOk(BuildWeekRunDetailPayload(updated));
                }

                if (sub1 == "resume" && method == "POST")
                {
                    var resumeOpts = new WeekRunOptions();
                    if (body.ValueKind == JsonValueKind.Object && body.TryGetProperty("options", out var oEl) && oEl.ValueKind == JsonValueKind.Object)
                    {
                        resumeOpts = JsonSerializer.Deserialize<WeekRunOptions>(oEl.GetRawText(), JsonOptions) ?? new WeekRunOptions();
                    }
                    PopulateSharedAiDefaults(resumeOpts);
                    var detail = await _orchestrator.ResumeWeekRunAsync(runId, resumeOpts, null, ct).ConfigureAwait(false);
                    var payload = BuildWeekRunDetailPayload(detail);
                    payload["message"] = "Đã tiếp tục tiến trình soạn tuần.";
                    return JsonOk(payload);
                }

                if (sub1 == "cancel" && method == "POST")
                {
                    var cancelled = await _orchestrator.CancelRunAsync(runId, ct).ConfigureAwait(false);
                    return JsonOk(BuildWeekRunDetailPayload(cancelled));
                }

                if (sub1 == "items" && !string.IsNullOrEmpty(sub2))
                {
                    var item = _db.GetWeekRunItem(sub2);
                    if (item == null || !string.Equals(item.RunId, runId, StringComparison.OrdinalIgnoreCase))
                    {
                        return JsonError(404, "WEEK_RUN_ITEM_NOT_FOUND", "Không tìm thấy tiết học trong phiên soạn tuần.");
                    }

                    if (sub3 == "plan" && method == "GET")
                    {
                        var glp = !string.IsNullOrWhiteSpace(item.GeneratedPlanId)
                            ? _db.GetGeneratedLessonPlan(item.GeneratedPlanId!)
                            : null;
                        if (glp == null)
                        {
                            return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Tiết học này chưa có giáo án được soạn.");
                        }
                        return JsonOk(new
                        {
                            success = true,
                            item,
                            plan = TryParseJsonElement(glp.PlanJson),
                            qaStatus = glp.QaStatus,
                            qaWarnings = TryParseJsonElement(glp.QaWarningsJson)
                        });
                    }

                    if (sub3 == "docx-base64" && method == "GET")
                    {
                        var profile = _db.GetTeachingProfileV2();
                        var glp = !string.IsNullOrWhiteSpace(item.GeneratedPlanId)
                            ? _db.GetGeneratedLessonPlan(item.GeneratedPlanId!)
                            : null;

                        if (glp == null)
                        {
                            if (IsSpecialistOrSkippedRunItem(item))
                            {
                                var specSchedItem = !string.IsNullOrWhiteSpace(item.ScheduleItemId)
                                    ? _db.GetScheduleItem(item.ScheduleItemId!)
                                    : null;
                                var specBytes = BuildSpecialistHeaderDocxBytes(
                                    item,
                                    profile,
                                    specSchedItem?.LessonTitle,
                                    specSchedItem?.Adjustment);
                                var specSubjectSlug = TeacherUtils.SlugifyVietnamese(item.OriginalSubject ?? item.CanonicalSubject ?? "gvbm");
                                if (string.IsNullOrWhiteSpace(specSubjectSlug)) specSubjectSlug = "gvbm";
                                var specFilename = $"Tiet_{(item.SchedulePeriod ?? 1):00}_{specSubjectSlug}_GVBM.docx";
                                return JsonOk(new
                                {
                                    success = true,
                                    itemId = item.Id,
                                    filename = specFilename,
                                    usedTemplate = "SpecialistHeader",
                                    isSpecialist = true,
                                    base64 = Convert.ToBase64String(specBytes)
                                });
                            }

                            return JsonError(404, "LESSON_PLAN_NOT_FOUND", "Tiết học này chưa có giáo án được soạn.");
                        }

                        var schedItem = (!string.IsNullOrWhiteSpace(item.ScheduleItemId) ? _db.GetScheduleItem(item.ScheduleItemId!) : null)
                            ?? new TeachingScheduleItemRecord
                            {
                                Id = item.ScheduleItemId ?? item.Id,
                                Date = item.TeachingDate,
                                DayOfWeek = item.DayOfWeek,
                                PeriodNumber = item.SchedulePeriod,
                                Subject = item.OriginalSubject ?? item.CanonicalSubject ?? glp.Subject,
                                LessonTitle = item.LessonTitle ?? glp.LessonTitle,
                                LessonPart = item.LessonPart ?? glp.LessonPart
                            };

                        var (docxBytes, filename, usedTemplate) = EnsurePlanDocxBytes(glp, schedItem, profile);
                        return JsonOk(new
                        {
                            success = true,
                            itemId = item.Id,
                            filename,
                            usedTemplate,
                            base64 = Convert.ToBase64String(docxBytes)
                        });
                    }
                }

                if (sub1 == "export")
                {
                    var detail = _orchestrator.GetRunDetail(runId);
                    var zipPath = detail.ExportZipPath;
                    if (sub2 == "download")
                    {
                        if (string.IsNullOrWhiteSpace(zipPath) || !File.Exists(zipPath))
                        {
                            return JsonError(404, "EXPORT_NOT_FOUND", "Chưa có tệp ZIP giáo án tuần.");
                        }
                        if (!TeacherUtils.IsPathInside(_storage.Paths.WeekExports, zipPath) &&
                            !TeacherUtils.IsPathInside(_storage.BaseDir, zipPath))
                        {
                            return JsonError(403, "FORBIDDEN", "Đường dẫn tệp ZIP không hợp lệ.");
                        }
                        var zipBytes = File.ReadAllBytes(zipPath!);
                        return FileDownloadResponse(zipBytes, "application/zip", Path.GetFileName(zipPath!));
                    }

                    return JsonOk(new
                    {
                        success = true,
                        exportZipPath = zipPath,
                        downloadUrl = detail.ExportDownloadUrl ?? $"/api/teacher/v2/week-runs/{runId}/export/download"
                    });
                }
            }

            return JsonError(404, "NOT_FOUND", $"Route V2 không tồn tại: /api/teacher/v2/{group}");
        }

        private async Task<TeacherHttpResponse> StartWeekRunRouteAsync(JsonElement body, CancellationToken ct)
        {
            byte[]? fileBytes = null;
            var b64 = GetString(body, "base64");
            var filename = GetString(body, "filename") ?? "ke_hoach_tuan.docx";

            if (!string.IsNullOrWhiteSpace(b64))
            {
                fileBytes = DecodeBase64Payload(b64!);
                if (fileBytes.Length > MaxUploadBytes)
                {
                    return JsonError(400, "FILE_TOO_LARGE", "Tệp tải lên vượt quá 50MB.");
                }
                if (!TeacherUtils.ValidateFileSignature(fileBytes, "docx") &&
                    !TeacherUtils.ValidateFileSignature(fileBytes, "pdf"))
                {
                    return JsonError(400, "INVALID_FILE_SIGNATURE", "Tệp tải lên không phải .docx hoặc .pdf hợp lệ.");
                }
            }

            var scheduleId = GetString(body, "scheduleId");
            if ((fileBytes == null || fileBytes.Length == 0) && string.IsNullOrWhiteSpace(scheduleId))
            {
                return JsonError(400, "FILE_REQUIRED", "Cần cung cấp tệp kế hoạch dạy học tuần hoặc scheduleId.");
            }

            TeachingProfileV2? profile = null;
            if (body.ValueKind == JsonValueKind.Object && body.TryGetProperty("profile", out var pEl) && pEl.ValueKind == JsonValueKind.Object)
            {
                profile = MergeProfilePatch(_db.GetTeachingProfileV2(), pEl);
            }
            else if (_db.HasSavedTeachingProfileV2())
            {
                profile = _db.GetTeachingProfileV2();
            }

            var opts = new WeekRunOptions();
            if (body.ValueKind == JsonValueKind.Object && body.TryGetProperty("options", out var oEl) && oEl.ValueKind == JsonValueKind.Object)
            {
                opts = JsonSerializer.Deserialize<WeekRunOptions>(oEl.GetRawText(), JsonOptions) ?? new WeekRunOptions();
                if (opts.ContinueOnMissingSource && !oEl.TryGetProperty("strictSourceGating", out _))
                {
                    opts.StrictSourceGating = false;
                }
            }
            PopulateSharedAiDefaults(opts);

            var req = new WeekRunRequest
            {
                FileBytes = fileBytes,
                FileName = filename,
                ScheduleId = scheduleId,
                Profile = profile,
                UseSavedProfileFromDb = profile == null,
                IdempotencyKey = GetString(body, "idempotencyKey"),
                ForceNew = GetBool(body, "forceNew") ?? opts.ForceNew,
                Options = opts
            };

            var waitForCompletion = GetBool(body, "waitForCompletion") ?? false;
            if (waitForCompletion)
            {
                var detail = await _orchestrator.StartWeekRunAsync(req, null, ct).ConfigureAwait(false);
                var status = detail.IsExisting ? 200 : 201;
                var payload = BuildWeekRunDetailPayload(detail);
                payload["isExisting"] = detail.IsExisting;
                return new TeacherHttpResponse { StatusCode = status, Data = payload };
            }

            // Fire in background and resolve HTTP 201 as soon as initial run row/event exists
            var initialReady = new TaskCompletionSource<WeekRunDetailDto>(TaskCreationOptions.RunContinuationsAsynchronously);
            _ = Task.Run(async () =>
            {
                try
                {
                    var detail = await _orchestrator.StartWeekRunAsync(
                        req,
                        evt =>
                        {
                            if (!initialReady.Task.IsCompleted && !string.IsNullOrWhiteSpace(evt.RunId))
                            {
                                try
                                {
                                    initialReady.TrySetResult(_orchestrator.GetRunDetail(evt.RunId));
                                }
                                catch
                                {
                                    // Will finalize at completion
                                }
                            }
                        },
                        CancellationToken.None).ConfigureAwait(false);
                    initialReady.TrySetResult(detail);
                }
                catch (Exception ex)
                {
                    initialReady.TrySetException(ex);
                }
            });

            var initialDetail = await initialReady.Task.ConfigureAwait(false);
            var initPayload = BuildWeekRunDetailPayload(initialDetail);
            initPayload["isExisting"] = initialDetail.IsExisting;
            return new TeacherHttpResponse
            {
                StatusCode = initialDetail.IsExisting ? 200 : 201,
                Data = initPayload
            };
        }

        private static Dictionary<string, object?> BuildWeekRunDetailPayload(WeekRunDetailDto detail)
        {
            var runObj = new Dictionary<string, object?>
            {
                ["id"] = detail.Run.Id,
                ["schedule_id"] = detail.Run.ScheduleId,
                ["profile_id"] = detail.Run.ProfileId,
                ["profile_snapshot_json"] = detail.Run.ProfileSnapshotJson,
                ["status"] = detail.Run.Status,
                ["stage"] = detail.Run.Stage,
                ["file_hash"] = detail.Run.FileHash,
                ["idempotency_key"] = detail.Run.IdempotencyKey,
                ["week_number"] = detail.Run.WeekNumber,
                ["start_date"] = detail.Run.StartDate,
                ["end_date"] = detail.Run.EndDate,
                ["progress_json"] = detail.Run.ProgressJson,
                ["diagnostics_json"] = detail.Run.DiagnosticsJson,
                ["error_json"] = detail.Run.ErrorJson,
                ["created_at"] = detail.Run.CreatedAt,
                ["updated_at"] = detail.Run.UpdatedAt,
                ["revision"] = detail.Revision,
                ["progress"] = detail.Progress,
                ["preflight"] = detail.Preflight,
                ["diagnostics"] = TryParseJsonElement(detail.Run.DiagnosticsJson),
                ["error"] = TryParseJsonElement(detail.Run.ErrorJson)
            };

            var downloadUrl = detail.ExportDownloadUrl ??
                              (!string.IsNullOrWhiteSpace(detail.ExportZipPath)
                                  ? $"/api/teacher/v2/week-runs/{detail.Run.Id}/export/download"
                                  : null);

            return new Dictionary<string, object?>
            {
                ["success"] = true,
                ["run"] = runObj,
                ["status"] = detail.Status,
                ["stage"] = detail.Stage,
                ["revision"] = detail.Revision,
                ["items"] = detail.Items,
                ["decisions"] = detail.Decisions,
                ["blueprints"] = detail.Blueprints,
                ["progress"] = detail.Progress,
                ["preflight"] = detail.Preflight,
                ["events"] = detail.Events,
                ["exportZipPath"] = detail.ExportZipPath,
                ["exportDownloadUrl"] = downloadUrl,
                ["isExisting"] = detail.IsExisting
            };
        }

        // =========================================================================
        // OVERVIEW / PROFILE / BOOK SERIES / PROVIDER / JOBS
        // =========================================================================

        private object BuildOverviewResponse()
        {
            var textbooks = _db.ListTextbooks();
            var templates = _db.ListSubjectTemplates();
            var schedules = _db.ListSchedules();
            var runs = _db.ListWeekRuns(10);
            var profile = _db.GetTeachingProfileV2();
            var plans = _db.ListGeneratedLessonPlans(200);

            var profileDict = JsonSerializer.Deserialize<Dictionary<string, object?>>(JsonSerializer.Serialize(profile))
                              ?? new Dictionary<string, object?>();
            profileDict["defaultGrade"] = profile.Grade ?? 3;
            profileDict["defaultBookSeriesId"] = profile.DefaultBookSeriesId ?? "ket-noi-tri-thuc";

            return new
            {
                success = true,
                overview = new
                {
                    textbookCount = textbooks.Count,
                    indexedCount = textbooks.Count(t => string.Equals(t.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase)),
                    templateCount = templates.Count,
                    scheduleCount = schedules.Count,
                    planCount = plans.Count,
                    runCount = runs.Count
                },
                stats = new
                {
                    textbooksCount = textbooks.Count,
                    templatesCount = templates.Count,
                    latestWeek = schedules.FirstOrDefault()?.WeekNumber
                },
                profile = profileDict,
                activeRun = runs.FirstOrDefault()
            };
        }

        private TeacherHttpResponse HandleProviderSession(string method, JsonElement body)
        {
            var cfg = _configService.Load();
            if (method == "GET")
            {
                return JsonOk(new
                {
                    provider = cfg.Provider,
                    googleModel = cfg.GoogleModel,
                    routerModel = cfg.RouterModel,
                    routerBaseUrl = cfg.RouterBaseUrl,
                    hasApiKey = !string.IsNullOrWhiteSpace(cfg.ApiKey)
                });
            }

            if (method == "POST")
            {
                var saved = _configService.Save(new SharedConfigPatch
                {
                    Provider = GetString(body, "provider"),
                    ApiKey = GetString(body, "apiKey"),
                    GoogleModel = GetString(body, "googleModel"),
                    RouterModel = GetString(body, "routerModel"),
                    RouterBaseUrl = GetString(body, "routerBaseUrl")
                });
                return JsonOk(new
                {
                    success = true,
                    provider = saved.Provider,
                    googleModel = saved.GoogleModel,
                    routerModel = saved.RouterModel,
                    routerBaseUrl = saved.RouterBaseUrl
                });
            }

            return JsonError(405, "METHOD_NOT_ALLOWED", "Phương thức không được hỗ trợ.");
        }

        private TeacherHttpResponse HandleBookSeries(string method, JsonElement body)
        {
            if (method == "GET")
            {
                return JsonOk(new { series = _db.ListBookSeries() });
            }

            if (method == "POST")
            {
                var name = GetString(body, "name")?.Trim();
                if (string.IsNullOrWhiteSpace(name))
                {
                    return JsonError(400, "INVALID_BOOK_SERIES", "Tên bộ sách không được để trống.");
                }

                var rawSlug = GetString(body, "slug")?.Trim();
                var slug = !string.IsNullOrWhiteSpace(rawSlug) ? rawSlug! : TeacherUtils.SlugifyVietnamese(name);
                if (!ValidSlugRegex.IsMatch(slug))
                {
                    return JsonError(400, "INVALID_SLUG", "Mã định danh bộ sách (slug) không hợp lệ.");
                }

                var created = _db.CreateBookSeries(name!, slug, GetString(body, "publisher"));
                return JsonOk(new { series = created }, 201);
            }

            return JsonError(405, "METHOD_NOT_ALLOWED", "Phương thức không được hỗ trợ.");
        }

        private TeacherHttpResponse HandleV1Profile(string method, JsonElement body)
        {
            if (method == "GET")
            {
                var p = _db.GetTeachingProfileV2();
                return JsonOk(new
                {
                    profile = new
                    {
                        id = p.ProfileId,
                        defaultGrade = p.Grade ?? 3,
                        defaultBookSeriesId = p.DefaultBookSeriesId ?? "ket-noi-tri-thuc",
                        subjectBooks = p.SubjectBooks,
                        teacherName = p.TeacherName,
                        schoolName = p.SchoolName,
                        className = p.ClassName,
                        v2 = p
                    }
                });
            }

            if (method == "POST" || method == "PUT")
            {
                var existing = _db.GetTeachingProfileV2();
                var updated = MergeProfilePatch(existing, body);
                if (updated.Grade.HasValue && (updated.Grade.Value < 1 || updated.Grade.Value > 12))
                {
                    return JsonError(400, "INVALID_GRADE", "Khối lớp mặc định phải là số nguyên từ 1 đến 12.");
                }

                var allSeries = _db.ListBookSeries();
                if (!string.IsNullOrWhiteSpace(updated.DefaultBookSeriesId) &&
                    !allSeries.Any(s => string.Equals(s.Id, updated.DefaultBookSeriesId, StringComparison.OrdinalIgnoreCase)))
                {
                    return JsonError(400, "INVALID_BOOK_SERIES", $"Bộ sách '{updated.DefaultBookSeriesId}' không tồn tại.");
                }

                var saved = _db.SaveTeachingProfileV2(updated);
                return JsonOk(new { success = true, profile = saved });
            }

            return JsonError(405, "METHOD_NOT_ALLOWED", "Phương thức không được hỗ trợ.");
        }

        private TeacherHttpResponse HandleJobs(string id)
        {
            if (string.IsNullOrWhiteSpace(id))
            {
                return JsonError(400, "INVALID_JOB_ID", "Thiếu jobId.");
            }
            var job = _db.GetJob(id);
            if (job == null)
            {
                return JsonError(404, "JOB_NOT_FOUND", "Không tìm thấy tác vụ.");
            }
            var parsedResult = TryParseJsonElement(job.ResultJson);
            var jobDict = new Dictionary<string, object?>
            {
                ["id"] = job.Id,
                ["project_id"] = job.ProjectId,
                ["type"] = job.Type,
                ["status"] = job.Status,
                ["progress"] = job.Progress,
                ["message"] = job.Message,
                ["result_json"] = job.ResultJson,
                ["result"] = parsedResult,
                ["error"] = job.Error,
                ["created_at"] = job.CreatedAt,
                ["updated_at"] = job.UpdatedAt
            };
            return JsonOk(new { success = true, job = jobDict, result = parsedResult });
        }

        private static bool IsSpecialistOrSkippedRunItem(WeekRunItemRecord item)
        {
            if (string.Equals(item.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase) ||
                string.Equals(item.Status, "skipped_specialist", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
            var subj = !string.IsNullOrWhiteSpace(item.OriginalSubject) ? item.OriginalSubject : item.CanonicalSubject;
            if (LessonResolver.IsSpecialistSubject(subj)) return true;
            if (!string.IsNullOrWhiteSpace(item.MetadataJson))
            {
                try
                {
                    var meta = JsonSerializer.Deserialize<WeekRunItemMetadata>(item.MetadataJson!, JsonOptions);
                    if (string.Equals(meta?.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
                catch { }
            }
            return false;
        }

        private static byte[] BuildSpecialistHeaderDocxBytes(
            WeekRunItemRecord item,
            TeachingProfileV2? profile,
            string? scheduleLessonTitle = null,
            string? scheduleAdjustment = null)
        {
            return WeekExporterV2.CreateSpecialistHeaderDocxBytes(item, profile, scheduleLessonTitle, scheduleAdjustment);
        }

        private void PopulateSharedAiDefaults(WeekRunOptions opts)
        {
            var cfg = _configService.Load();
            if (string.IsNullOrWhiteSpace(opts.Provider))
            {
                opts.Provider = cfg.Provider;
            }
            if (string.IsNullOrWhiteSpace(opts.Model))
            {
                opts.Model = string.Equals(opts.Provider, "google", StringComparison.OrdinalIgnoreCase)
                    ? cfg.GoogleModel
                    : cfg.RouterModel;
            }
            if (string.IsNullOrWhiteSpace(opts.ApiKey))
            {
                opts.ApiKey = cfg.ApiKey;
            }
            if (string.IsNullOrWhiteSpace(opts.RouterBaseUrl))
            {
                opts.RouterBaseUrl = cfg.RouterBaseUrl;
            }
        }

        private sealed class SharedConfigGatewayLessonClient : ILessonAiClient
        {
            private readonly SharedConfigService _cfgSvc;
            private readonly AiGatewayClient _client;

            public SharedConfigGatewayLessonClient(SharedConfigService cfgSvc, AiGatewayClient client)
            {
                _cfgSvc = cfgSvc;
                _client = client;
            }

            public async Task<string> GenerateAsync(
                string prompt,
                string systemInstruction,
                LessonAiCallOptions? options = null,
                CancellationToken cancellationToken = default)
            {
                var cfg = _cfgSvc.Load();
                var provider = !string.IsNullOrWhiteSpace(options?.Provider) ? options!.Provider! : cfg.Provider;
                var model = !string.IsNullOrWhiteSpace(options?.Model)
                    ? options!.Model!
                    : (string.Equals(provider, "google", StringComparison.OrdinalIgnoreCase) ? cfg.GoogleModel : cfg.RouterModel);
                var apiKey = !string.IsNullOrWhiteSpace(options?.ApiKey) ? options!.ApiKey : cfg.ApiKey;
                var routerBaseUrl = !string.IsNullOrWhiteSpace(options?.RouterBaseUrl) ? options!.RouterBaseUrl : cfg.RouterBaseUrl;

                var resp = await _client.ChatAsync(new AiChatRequest
                {
                    Provider = provider,
                    ApiKey = apiKey,
                    Model = model,
                    RouterBaseUrl = routerBaseUrl,
                    Temperature = options?.Temperature ?? 0.25,
                    SystemInstruction = systemInstruction,
                    Prompt = prompt
                }, cancellationToken).ConfigureAwait(false);

                return resp.Text ?? string.Empty;
            }
        }
    }
}
