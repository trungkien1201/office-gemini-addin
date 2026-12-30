using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Evidence;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Qa;
using AiOffice.Core.Teacher.Schedule;
using AiOffice.Core.Teacher.Templates;
using AiOffice.Core.Teacher.WeekExport;
using Microsoft.Data.Sqlite;

namespace AiOffice.Core.Teacher.Orchestrator
{
    /// <summary>
    /// Thread-safe end-to-end weekly lesson plan orchestrator implementing the 6-stage state machine:
    /// parsing -> preflight -> source_resolving -> blueprinting -> generating -> exporting.
    /// Supports idempotent runs, optimistic decision submission/resume, artifact reuse, and cancellation.
    /// </summary>
    public sealed class WeekRunOrchestrator
    {
        private sealed class GatewayAiClientAdapter : ILessonAiClient
        {
            private readonly AiGatewayClient _gateway;

            public GatewayAiClientAdapter(AiGatewayClient gateway)
            {
                _gateway = gateway ?? throw new ArgumentNullException(nameof(gateway));
            }

            public async Task<string> GenerateAsync(
                string prompt,
                string systemInstruction,
                LessonAiCallOptions? options = null,
                CancellationToken cancellationToken = default)
            {
                var opts = options ?? new LessonAiCallOptions();
                var provider = !string.IsNullOrWhiteSpace(opts.Provider) ? opts.Provider! : "9router";
                var model = !string.IsNullOrWhiteSpace(opts.Model) ? opts.Model : null;
                var resp = await _gateway.ChatAsync(new AiChatRequest
                {
                    Provider = provider,
                    Model = model,
                    ApiKey = opts.ApiKey,
                    RouterBaseUrl = opts.RouterBaseUrl,
                    Temperature = opts.Temperature,
                    SystemInstruction = systemInstruction,
                    Prompt = prompt
                }, cancellationToken).ConfigureAwait(false);
                return resp.Text ?? string.Empty;
            }
        }

        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        private static readonly JsonSerializerOptions PrettyJsonOptions = new JsonSerializerOptions
        {
            WriteIndented = true
        };

        private static readonly string[] DateFormats = { "yyyy-MM-dd", "dd/MM/yyyy", "dd-MM-yyyy", "yyyy/MM/dd", "d/M/yyyy", "d-M-yyyy" };

        private readonly TeacherDbContext _db;
        private readonly TeacherStorage _storage;
        private readonly ILessonAiClient? _defaultAiClient;
        private readonly ConcurrentDictionary<string, CancellationTokenSource> _activeRuns =
            new ConcurrentDictionary<string, CancellationTokenSource>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, SemaphoreSlim> _runLocks =
            new ConcurrentDictionary<string, SemaphoreSlim>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, WeekRunOptions> _runOptionsCache =
            new ConcurrentDictionary<string, WeekRunOptions>(StringComparer.Ordinal);
        private readonly ConcurrentDictionary<string, List<WeekRunEvent>> _runEvents =
            new ConcurrentDictionary<string, List<WeekRunEvent>>(StringComparer.Ordinal);

        public event Action<WeekRunEvent>? ProgressPublished;

        public WeekRunOrchestrator(TeacherDbContext db, TeacherStorage storage, ILessonAiClient? aiClient = null)
        {
            _db = db ?? throw new ArgumentNullException(nameof(db));
            _storage = storage ?? throw new ArgumentNullException(nameof(storage));
            _defaultAiClient = aiClient;
        }

        public WeekRunOrchestrator(TeacherDbContext db, TeacherStorage storage, AiGatewayClient gatewayClient)
        {
            _db = db ?? throw new ArgumentNullException(nameof(db));
            _storage = storage ?? throw new ArgumentNullException(nameof(storage));
            if (gatewayClient == null) throw new ArgumentNullException(nameof(gatewayClient));
            _defaultAiClient = new GatewayAiClientAdapter(gatewayClient);
        }

        public Task<WeekRunDetailDto> StartWeekRunAsync(
            byte[] fileBytes,
            string fileName = "ke_hoach_tuan.docx",
            TeachingProfileV2? profile = null,
            string? idempotencyKey = null,
            WeekRunOptions? options = null,
            Action<WeekRunEvent>? onProgress = null,
            CancellationToken cancellationToken = default)
        {
            return StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = fileBytes,
                FileName = fileName,
                Profile = profile,
                IdempotencyKey = idempotencyKey,
                Options = options
            }, onProgress, cancellationToken);
        }

        public async Task<WeekRunDetailDto> StartWeekRunAsync(
            WeekRunRequest request,
            Action<WeekRunEvent>? onProgress = null,
            CancellationToken cancellationToken = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));

            var options = request.Options ?? new WeekRunOptions();
            var (effectiveBytes, effectiveFileName, effectiveScheduleId, fileHash) = ResolveInputBytesAndHash(request);

            // 1. Idempotency lookup unless ForceNew is requested
            if (!request.ForceNew)
            {
                if (!string.IsNullOrWhiteSpace(request.IdempotencyKey))
                {
                    var existingByKey = _db.FindWeekRunByIdempotency(request.IdempotencyKey!.Trim());
                    if (existingByKey != null && !IsFailedOrCancelled(existingByKey.Status))
                    {
                        return BuildRunDetail(existingByKey, isExisting: true);
                    }
                }

                var existingByHash = _db.FindWeekRunByFileHash(fileHash);
                if (existingByHash != null && !IsFailedOrCancelled(existingByHash.Status))
                {
                    return BuildRunDetail(existingByHash, isExisting: true);
                }
            }

            // 2. Resolve effective profile (do not mask missing V2 profile with V1 migration seed unless saved V2 exists)
            TeachingProfileV2? effectiveProfile = request.Profile;
            if (effectiveProfile == null && request.UseSavedProfileFromDb)
            {
                var profileId = string.IsNullOrWhiteSpace(request.ProfileId) ? "default_profile" : request.ProfileId!;
                if (HasSavedV2ProfileInDb(profileId))
                {
                    effectiveProfile = _db.GetTeachingProfileV2(profileId);
                }
            }

            // 3. Create new run record
            var runId = Guid.NewGuid().ToString();
            var diagState = new WeekRunDiagnosticsState { Revision = 1 };
            var progress = new WeekRunProgressDto
            {
                Stage = WeekRunStages.Queued,
                Status = WeekRunStatuses.Queued,
                Percent = 0
            };

            var run = _db.CreateWeekRun(new WeekRunRecord
            {
                Id = runId,
                ScheduleId = effectiveScheduleId,
                ProfileId = effectiveProfile?.ProfileId,
                ProfileSnapshotJson = effectiveProfile != null ? JsonSerializer.Serialize(effectiveProfile) : null,
                Status = WeekRunStatuses.Queued,
                Stage = WeekRunStages.Queued,
                FileHash = fileHash,
                IdempotencyKey = request.ForceNew ? null : (string.IsNullOrWhiteSpace(request.IdempotencyKey) ? null : request.IdempotencyKey!.Trim()),
                ProgressJson = JsonSerializer.Serialize(progress),
                DiagnosticsJson = JsonSerializer.Serialize(diagState)
            });

            _runOptionsCache[run.Id] = options;

            return await ExecutePipelineLockedAsync(
                run.Id,
                effectiveBytes,
                effectiveFileName,
                effectiveScheduleId,
                effectiveProfile,
                options,
                onProgress,
                cancellationToken).ConfigureAwait(false);
        }

        public Task<WeekRunDetailDto> SubmitDecisionsAsync(
            string runId,
            IReadOnlyList<WeekRunDecisionInput> decisions,
            int expectedRevision,
            CancellationToken cancellationToken = default)
        {
            return SubmitDecisionsAsync(runId, decisions, expectedRevision, options: null, onProgress: null, cancellationToken);
        }

        public async Task<WeekRunDetailDto> SubmitDecisionsAsync(
            string runId,
            IReadOnlyList<WeekRunDecisionInput> decisions,
            int expectedRevision,
            WeekRunOptions? options,
            Action<WeekRunEvent>? onProgress = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(runId)) throw new ArgumentException("runId không được để trống.", nameof(runId));
            if (decisions == null) throw new ArgumentNullException(nameof(decisions));

            var sem = _runLocks.GetOrAdd(runId, _ => new SemaphoreSlim(1, 1));
            await sem.WaitAsync(cancellationToken).ConfigureAwait(false);
            TeachingProfileV2? updatedProfile;
            WeekRunOptions effectiveOptions;
            int newRevision;
            try
            {
                var run = _db.GetWeekRun(runId);
                if (run == null)
                {
                    throw new WeekRunException("WEEK_RUN_NOT_FOUND", $"Không tìm thấy phiên soạn tuần: {runId}");
                }

                if (string.Equals(run.Status, WeekRunStatuses.Cancelled, StringComparison.OrdinalIgnoreCase))
                {
                    throw new WeekRunException("RUN_CANCELLED", $"Phiên soạn tuần {runId} đã bị hủy.");
                }

                var diag = ParseDiagnostics(run.DiagnosticsJson);
                var currentRevision = diag.Revision > 0 ? diag.Revision : 1;
                if (expectedRevision != currentRevision)
                {
                    throw new WeekRunException(
                        "REVISION_CONFLICT",
                        $"Xung đột phiên bản lạc quan (expectedRevision={expectedRevision}, currentRevision={currentRevision}).");
                }

                updatedProfile = DeserializeProfile(run.ProfileSnapshotJson);
                var bookSeriesList = _db.ListBookSeries();
                var saveToProfileDb = false;

                foreach (var dec in decisions)
                {
                    if (dec == null) continue;
                    var actLower = (dec.Action ?? dec.DecisionType ?? dec.Decision ?? string.Empty).Trim().ToLowerInvariant();
                    if (string.IsNullOrWhiteSpace(dec.ItemId) &&
                        !string.IsNullOrWhiteSpace(dec.IssueId) &&
                        dec.IssueId.StartsWith("item_", StringComparison.OrdinalIgnoreCase))
                    {
                        dec.ItemId = dec.IssueId.Substring("item_".Length);
                    }
                    if (actLower == "continue_without_source" && string.IsNullOrWhiteSpace(dec.SourceMode))
                    {
                        dec.SourceMode = "missing_source";
                    }
                    if (string.IsNullOrWhiteSpace(dec.DecisionType) && !string.IsNullOrWhiteSpace(dec.Action))
                    {
                        dec.DecisionType = dec.Action!;
                    }

                    var issueId = !string.IsNullOrWhiteSpace(dec.IssueId)
                        ? dec.IssueId!
                        : (!string.IsNullOrWhiteSpace(dec.ItemId) ? dec.ItemId! : (string.IsNullOrWhiteSpace(dec.DecisionType) ? "decision" : dec.DecisionType!));

                    var decJson = JsonSerializer.Serialize(dec);
                    var fingerprint = TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes($"{issueId}|{decJson}"));

                    _db.SaveGenerationDecision(new GenerationDecisionRecord
                    {
                        RunId = runId,
                        IssueId = issueId,
                        ExpectedRevision = expectedRevision,
                        DecisionJson = decJson,
                        Fingerprint = fingerprint,
                        ResolvedAt = DateTime.UtcNow.ToString("O")
                    });

                    if (dec.SaveToProfile) saveToProfileDb = true;
                    updatedProfile = ApplyDecisionToProfile(updatedProfile, dec, bookSeriesList);
                    ApplyDecisionToRunItems(runId, dec);
                }

                if (updatedProfile != null)
                {
                    updatedProfile = TeachingProfileService.CreateTeachingProfileV2(updatedProfile);
                    if (saveToProfileDb)
                    {
                        updatedProfile = _db.SaveTeachingProfileV2(updatedProfile);
                    }
                }

                newRevision = currentRevision + 1;
                diag.Revision = newRevision;

                var targetStage = string.IsNullOrWhiteSpace(run.Stage) || run.Stage == WeekRunStages.Queued
                    ? WeekRunStages.Preflight
                    : run.Stage!;

                _db.UpdateWeekRun(
                    runId,
                    status: targetStage,
                    stage: targetStage,
                    diagnosticsJson: JsonSerializer.Serialize(diag),
                    profileSnapshotJson: updatedProfile != null ? JsonSerializer.Serialize(updatedProfile) : run.ProfileSnapshotJson);

                EmitEvent(runId, new WeekRunEvent
                {
                    Type = "run:decisions_submitted",
                    RunId = runId,
                    Stage = targetStage,
                    Status = targetStage,
                    Revision = newRevision,
                    Message = $"Đã ghi nhận {decisions.Count} quyết định xử lý."
                }, onProgress);

                effectiveOptions = options ?? (_runOptionsCache.TryGetValue(runId, out var cached) ? cached : new WeekRunOptions());
                _runOptionsCache[runId] = effectiveOptions;
            }
            finally
            {
                sem.Release();
            }

            return await ExecutePipelineLockedAsync(
                runId,
                fileBytes: null,
                fileName: null,
                scheduleId: null,
                profileOverride: updatedProfile,
                options: effectiveOptions,
                onProgress: onProgress,
                cancellationToken: cancellationToken).ConfigureAwait(false);
        }

        public Task<WeekRunDetailDto> ResumeWeekRunAsync(
            string runId,
            WeekRunOptions? options = null,
            Action<WeekRunEvent>? onProgress = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(runId)) throw new ArgumentException("runId không được để trống.", nameof(runId));

            var existing = _db.GetWeekRun(runId)
                ?? throw new WeekRunException("WEEK_RUN_NOT_FOUND", $"Không tìm thấy phiên soạn tuần: {runId}");
            if (IsTerminalSuccessOrCancelled(existing.Status))
            {
                return Task.FromResult(BuildRunDetail(existing, isExisting: false));
            }

            WeekRunOptions effectiveOptions;
            if (options != null)
            {
                if (_runOptionsCache.TryGetValue(runId, out var cached))
                {
                    options.AiClient ??= cached.AiClient;
                    options.GatewayClient ??= cached.GatewayClient;
                }
                effectiveOptions = options;
                _runOptionsCache[runId] = effectiveOptions;
            }
            else
            {
                effectiveOptions = _runOptionsCache.TryGetValue(runId, out var cached) ? cached : new WeekRunOptions();
            }

            return ExecutePipelineLockedAsync(
                runId,
                fileBytes: null,
                fileName: null,
                scheduleId: null,
                profileOverride: null,
                options: effectiveOptions,
                onProgress: onProgress,
                cancellationToken: cancellationToken);
        }

        public async Task<WeekRunDetailDto> CancelRunAsync(string runId, CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(runId)) throw new ArgumentException("runId không được để trống.", nameof(runId));

            var run = _db.GetWeekRun(runId);
            if (run == null)
            {
                throw new WeekRunException("WEEK_RUN_NOT_FOUND", $"Không tìm thấy phiên soạn tuần: {runId}");
            }

            // Signal active token FIRST without waiting for the pipeline semaphore to avoid deadlock
            if (_activeRuns.TryRemove(runId, out var cts))
            {
                try { cts.Cancel(); } catch { }
            }

            var sem = _runLocks.GetOrAdd(runId, _ => new SemaphoreSlim(1, 1));
            await sem.WaitAsync(cancellationToken).ConfigureAwait(false);
            try
            {
                MarkRunCancelledInDb(runId, "Người dùng yêu cầu hủy tác vụ.");
                EmitEvent(runId, new WeekRunEvent
                {
                    Type = "run:cancelled",
                    RunId = runId,
                    Stage = WeekRunStages.Cancelled,
                    Status = WeekRunStatuses.Cancelled,
                    Message = "Phiên soạn tuần đã được hủy."
                }, null);

                return GetRunDetail(runId);
            }
            finally
            {
                sem.Release();
            }
        }

        public WeekRunDetailDto GetRunDetail(string runId)
        {
            if (string.IsNullOrWhiteSpace(runId)) throw new ArgumentException("runId không được để trống.", nameof(runId));
            var run = _db.GetWeekRun(runId)
                ?? throw new WeekRunException("WEEK_RUN_NOT_FOUND", $"Không tìm thấy phiên soạn tuần: {runId}");
            return BuildRunDetail(run, isExisting: false);
        }

        private async Task<WeekRunDetailDto> ExecutePipelineLockedAsync(
            string runId,
            byte[]? fileBytes,
            string? fileName,
            string? scheduleId,
            TeachingProfileV2? profileOverride,
            WeekRunOptions options,
            Action<WeekRunEvent>? onProgress,
            CancellationToken cancellationToken)
        {
            var sem = _runLocks.GetOrAdd(runId, _ => new SemaphoreSlim(1, 1));
            await sem.WaitAsync(cancellationToken).ConfigureAwait(false);

            using var internalCts = new CancellationTokenSource();
            using var linkedCts = CancellationTokenSource.CreateLinkedTokenSource(cancellationToken, internalCts.Token);
            _activeRuns[runId] = internalCts;

            try
            {
                var ct = linkedCts.Token;
                var run = _db.GetWeekRun(runId)
                    ?? throw new WeekRunException("WEEK_RUN_NOT_FOUND", $"Không tìm thấy phiên soạn tuần: {runId}");

                if (IsTerminalSuccessOrCancelled(run.Status))
                {
                    return BuildRunDetail(run, isExisting: false);
                }

                var effectiveProfile = profileOverride ?? DeserializeProfile(run.ProfileSnapshotJson);
                var effectiveScheduleId = !string.IsNullOrWhiteSpace(scheduleId) ? scheduleId : run.ScheduleId;
                var diag = ParseDiagnostics(run.DiagnosticsJson);
                var progress = ParseProgress(run.ProgressJson);

                // =========================================================================
                // STAGE 1: PARSING
                // =========================================================================
                if (string.IsNullOrWhiteSpace(run.Stage) ||
                    string.Equals(run.Stage, WeekRunStages.Queued, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(run.Stage, WeekRunStages.Parsing, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.Parsing;
                    progress.Status = WeekRunStatuses.Parsing;
                    progress.Percent = 8;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.Parsing, stage: WeekRunStages.Parsing, progressJson: JsonSerializer.Serialize(progress));
                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:parsing",
                        RunId = runId,
                        Stage = WeekRunStages.Parsing,
                        Status = WeekRunStatuses.Parsing,
                        Message = "Đang đọc và phân tích kế hoạch dạy học tuần..."
                    }, onProgress);

                    var parsed = await ParseScheduleForRunAsync(fileBytes, fileName, effectiveScheduleId, effectiveProfile, options, ct).ConfigureAwait(false);
                    var scheduleRec = PersistParsedSchedule(parsed.Result, fileBytes, fileName, run.FileHash, effectiveScheduleId, runId);
                    effectiveScheduleId = scheduleRec.Id;

                    // Create week_run_items only if not already created
                    var existingRunItems = _db.GetWeekRunItems(runId);
                    if (existingRunItems.Count == 0)
                    {
                        for (var i = 0; i < parsed.Result.Items.Count; i++)
                        {
                            var v2Item = parsed.Result.Items[i];
                            var dbItem = i < scheduleRec.Items.Count ? scheduleRec.Items[i] : null;
                            var isSkipped = v2Item.IsSpecialist ||
                                            !v2Item.ShouldGenerate ||
                                            string.Equals(v2Item.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase) ||
                                            string.Equals(v2Item.GenerationPolicy, "SKIP_HOLIDAY", StringComparison.OrdinalIgnoreCase);

                            var itemMeta = new WeekRunItemMetadata
                            {
                                Tags = v2Item.Tags ?? new List<string>(),
                                ParsedAdjustments = ToBlueprintAdjustment(v2Item.ParsedAdjustments),
                                LessonNumber = v2Item.LessonNumber,
                                SourcePolicy = v2Item.SourcePolicy,
                                GenerationPolicy = v2Item.GenerationPolicy,
                                OriginalLessonTitle = v2Item.OriginalLessonTitle,
                                RawAdjustment = v2Item.RawAdjustments,
                                ComponentType = v2Item.ComponentType,
                                ParseNotes = dbItem?.ParseNotes
                            };

                            _db.CreateWeekRunItem(new WeekRunItemRecord
                            {
                                Id = Guid.NewGuid().ToString(),
                                RunId = runId,
                                ScheduleItemId = dbItem?.Id,
                                TeachingDate = v2Item.TeachingDate,
                                DayOfWeek = v2Item.DayOfWeek,
                                SchedulePeriod = v2Item.SchedulePeriod,
                                CanonicalSubject = v2Item.CanonicalSubject,
                                OriginalSubject = v2Item.OriginalSubject,
                                LessonTitle = v2Item.NormalizedLessonTitle,
                                LessonPart = v2Item.LessonPart,
                                LessonType = v2Item.LessonType,
                                Status = isSkipped ? WeekRunItemStatuses.Skipped : WeekRunItemStatuses.Pending,
                                BlockedReason = isSkipped
                                    ? (v2Item.SpecialistReason?.Message ?? "Tiết học do giáo viên bộ môn phụ trách")
                                    : null,
                                MetadataJson = JsonSerializer.Serialize(itemMeta)
                            });
                        }
                    }

                    progress.Total = parsed.Result.TotalItems;
                    progress.Parsed = parsed.Result.TotalItems;
                    progress.SkippedSpecialist = parsed.Result.SpecialistItems;
                    progress.Processable = parsed.Result.ProcessableItems;
                    progress.Stage = WeekRunStages.Preflight;
                    progress.Status = WeekRunStatuses.Preflight;
                    progress.Percent = 16;

                    diag.ScheduleDiagnostics = parsed.Result.Diagnostics;
                    diag.ScheduleQaReport = parsed.Result.QaReport;

                    _db.UpdateWeekRun(
                        runId,
                        status: WeekRunStatuses.Preflight,
                        stage: WeekRunStages.Preflight,
                        scheduleId: effectiveScheduleId,
                        weekNumber: parsed.Result.Schedule.WeekNumber ?? 1,
                        startDate: parsed.Result.Schedule.StartDate,
                        endDate: parsed.Result.Schedule.EndDate,
                        progressJson: JsonSerializer.Serialize(progress),
                        diagnosticsJson: JsonSerializer.Serialize(diag));

                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:parsed",
                        RunId = runId,
                        Stage = WeekRunStages.Parsing,
                        Status = WeekRunStatuses.Preflight,
                        TotalRows = parsed.Result.TotalItems,
                        SpecialistSkipped = parsed.Result.SpecialistItems,
                        ProcessableCount = parsed.Result.ProcessableItems,
                        Message = $"Đã đọc {parsed.Result.TotalItems} tiết ({parsed.Result.ProcessableItems} tiết chủ nhiệm, {parsed.Result.SpecialistItems} tiết GVBM)."
                    }, onProgress);

                    run = _db.GetWeekRun(runId)!;
                }

                // =========================================================================
                // STAGE 2: PREFLIGHT
                // =========================================================================
                if (string.Equals(run.Stage, WeekRunStages.Preflight, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.Preflight;
                    progress.Status = WeekRunStatuses.Preflight;
                    progress.Percent = 22;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.Preflight, stage: WeekRunStages.Preflight, progressJson: JsonSerializer.Serialize(progress));
                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:preflight",
                        RunId = runId,
                        Stage = WeekRunStages.Preflight,
                        Status = WeekRunStatuses.Preflight,
                        Message = "Đang kiểm tra điều kiện sẵn sàng hồ sơ, SGK và mẫu Word..."
                    }, onProgress);

                    var schedule = !string.IsNullOrWhiteSpace(effectiveScheduleId) ? _db.GetSchedule(effectiveScheduleId!) : null;
                    var scheduleItems = !string.IsNullOrWhiteSpace(effectiveScheduleId)
                        ? _db.GetScheduleItems(effectiveScheduleId!)
                        : new List<TeachingScheduleItemRecord>();
                    var existingDecisions = _db.GetGenerationDecisions(runId);

                    var preflight = PreflightService.Evaluate(
                        effectiveProfile,
                        schedule,
                        scheduleItems,
                        _db,
                        new PreflightOptions
                        {
                            StrictSourceGating = options.StrictSourceGating,
                            AutoResolveSafeDefaults = options.AutoResolveSafeDefaults,
                            ExistingDecisions = existingDecisions
                        });

                    if (options.AutoResolveSafeDefaults && (!preflight.CanProceedAutomatically || preflight.RequiresDecisions))
                    {
                        effectiveProfile = ApplySafeDefaultsToProfile(effectiveProfile, schedule);
                        preflight = PreflightService.Evaluate(
                            effectiveProfile,
                            schedule,
                            scheduleItems,
                            _db,
                            new PreflightOptions
                            {
                                StrictSourceGating = false,
                                AutoResolveSafeDefaults = true,
                                ExistingDecisions = existingDecisions
                            });
                    }

                    diag.Preflight = preflight;

                    if (!options.AutoResolveSafeDefaults && (!preflight.CanProceedAutomatically || preflight.RequiresDecisions))
                    {
                        progress.Stage = WeekRunStages.Preflight;
                        progress.Status = WeekRunStatuses.AwaitingDecisions;
                        progress.WaitingForInput = preflight.BlockingIssues.Count;

                        _db.UpdateWeekRun(
                            runId,
                            status: WeekRunStatuses.AwaitingDecisions,
                            stage: WeekRunStages.Preflight,
                            progressJson: JsonSerializer.Serialize(progress),
                            diagnosticsJson: JsonSerializer.Serialize(diag),
                            profileSnapshotJson: effectiveProfile != null ? JsonSerializer.Serialize(effectiveProfile) : run.ProfileSnapshotJson);

                        EmitEvent(runId, new WeekRunEvent
                        {
                            Type = "decision_required",
                            RunId = runId,
                            Stage = WeekRunStages.Preflight,
                            Status = WeekRunStatuses.AwaitingDecisions,
                            Revision = diag.Revision,
                            Preflight = preflight,
                            BlockingIssues = preflight.BlockingIssues,
                            SuggestedDecisions = preflight.SuggestedDecisions,
                            Message = $"Cần xác nhận {preflight.BlockingIssues.Count} vấn đề trước khi tiếp tục soạn giáo án."
                        }, onProgress);

                        return BuildRunDetail(_db.GetWeekRun(runId)!, isExisting: false);
                    }

                    progress.WaitingForInput = 0;
                    progress.Stage = WeekRunStages.SourceResolving;
                    progress.Status = WeekRunStatuses.SourceResolving;
                    progress.Percent = 30;

                    _db.UpdateWeekRun(
                        runId,
                        status: WeekRunStatuses.SourceResolving,
                        stage: WeekRunStages.SourceResolving,
                        progressJson: JsonSerializer.Serialize(progress),
                        diagnosticsJson: JsonSerializer.Serialize(diag),
                        profileSnapshotJson: effectiveProfile != null ? JsonSerializer.Serialize(effectiveProfile) : run.ProfileSnapshotJson);

                    run = _db.GetWeekRun(runId)!;
                }

                // =========================================================================
                // STAGE 3: SOURCE RESOLVING
                // =========================================================================
                if (string.Equals(run.Stage, WeekRunStages.SourceResolving, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.SourceResolving;
                    progress.Status = WeekRunStatuses.SourceResolving;
                    progress.Percent = 35;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.SourceResolving, stage: WeekRunStages.SourceResolving, progressJson: JsonSerializer.Serialize(progress));
                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:source_resolving",
                        RunId = runId,
                        Stage = WeekRunStages.SourceResolving,
                        Status = WeekRunStatuses.SourceResolving,
                        Message = "Đang khớp bài học SGK và đóng gói ngữ liệu bằng chứng..."
                    }, onProgress);

                    var profileForResolve = effectiveProfile ?? TeachingProfileService.CreateTeachingProfileV2();
                    var runItems = _db.GetWeekRunItems(runId);
                    var scheduleItemsById = (!string.IsNullOrWhiteSpace(effectiveScheduleId) ? _db.GetScheduleItems(effectiveScheduleId!) : new List<TeachingScheduleItemRecord>())
                        .ToDictionary(s => s.Id, StringComparer.OrdinalIgnoreCase);
                    var decisions = _db.GetGenerationDecisions(runId);

                    var sourceOpts = new SourceResolveOptions
                    {
                        StrictSourceGating = options.StrictSourceGating,
                        AutoResolveSafeDefaults = options.AutoResolveSafeDefaults,
                        RequireUnderstandingReady = options.RequireUnderstandingReady,
                        AllowLegacyTextGrounding = true
                    };

                    var resolvedCount = 0;
                    var supplementedCount = 0;
                    var decisionIssues = new List<PreflightIssue>();
                    var suggested = new List<SuggestedDecision>();

                    foreach (var ri in runItems)
                    {
                        ct.ThrowIfCancellationRequested();
                        if (string.Equals(ri.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        var schedItem = (!string.IsNullOrWhiteSpace(ri.ScheduleItemId) && scheduleItemsById.TryGetValue(ri.ScheduleItemId!, out var found))
                            ? found
                            : BuildSyntheticScheduleItemFromRunItem(ri);

                        var res = SourceResolverService.ResolveItemSource(
                            _db,
                            profileForResolve,
                            schedItem,
                            ri,
                            decisions,
                            sourceOpts);

                        var bundleJson = JsonSerializer.Serialize(res.SourceBundle);

                        if (res.RequiresDecision && !options.AutoResolveSafeDefaults)
                        {
                            _db.UpdateWeekRunItem(
                                ri.Id,
                                status: WeekRunItemStatuses.AwaitingDecisions,
                                sourceBundleJson: bundleJson,
                                blockedReason: res.BlockedReason ?? "Cần giáo viên xác nhận nguồn học liệu.",
                                inputSignature: res.InputSignature);

                            if (res.DecisionIssue != null)
                            {
                                decisionIssues.Add(res.DecisionIssue);
                                if (res.DecisionIssue.Candidates.Count > 0)
                                {
                                    var top = res.DecisionIssue.Candidates[0];
                                    suggested.Add(new SuggestedDecision
                                    {
                                        IssueId = res.DecisionIssue.Id,
                                        ItemId = ri.Id,
                                        Subject = res.SourceBundle.CanonicalSubject,
                                        DecisionType = "select_catalog_lesson",
                                        RecommendedAction = "accept_candidate",
                                        Label = $"Chọn bài '{top.Title}'",
                                        SelectedLessonId = top.LessonId,
                                        SelectedTextbookId = top.TextbookId
                                    });
                                }
                                suggested.Add(new SuggestedDecision
                                {
                                    IssueId = res.DecisionIssue.Id,
                                    ItemId = ri.Id,
                                    Subject = res.SourceBundle.CanonicalSubject,
                                    DecisionType = "set_source_mode",
                                    RecommendedAction = "missing_source",
                                    Label = "Soạn theo chuẩn CT GDPT 2018",
                                    SourceMode = "missing_source"
                                });
                            }
                        }
                        else
                        {
                            resolvedCount++;
                            if (string.Equals(res.SourceBundle.SupplementalPolicy, "curriculum_ai_fallback", StringComparison.OrdinalIgnoreCase))
                            {
                                supplementedCount++;
                            }

                            if (!string.Equals(ri.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase))
                            {
                                _db.UpdateWeekRunItem(
                                    ri.Id,
                                    status: WeekRunItemStatuses.Resolved,
                                    sourceBundleJson: bundleJson,
                                    blockedReason: res.WarningSummary ?? string.Empty,
                                    inputSignature: res.InputSignature);
                            }
                            else
                            {
                                _db.UpdateWeekRunItem(
                                    ri.Id,
                                    sourceBundleJson: bundleJson,
                                    inputSignature: res.InputSignature);
                            }
                        }
                    }

                    if (decisionIssues.Count > 0)
                    {
                        progress.Resolved = resolvedCount;
                        progress.WaitingForInput = decisionIssues.Count;
                        progress.SupplementedCount = supplementedCount;
                        progress.Status = WeekRunStatuses.AwaitingDecisions;
                        progress.Stage = WeekRunStages.SourceResolving;

                        _db.UpdateWeekRun(
                            runId,
                            status: WeekRunStatuses.AwaitingDecisions,
                            stage: WeekRunStages.SourceResolving,
                            progressJson: JsonSerializer.Serialize(progress),
                            diagnosticsJson: JsonSerializer.Serialize(diag));

                        EmitEvent(runId, new WeekRunEvent
                        {
                            Type = "decision_required",
                            RunId = runId,
                            Stage = WeekRunStages.SourceResolving,
                            Status = WeekRunStatuses.AwaitingDecisions,
                            Revision = diag.Revision,
                            BlockingIssues = decisionIssues,
                            SuggestedDecisions = suggested,
                            Message = $"Cần xác nhận nguồn học liệu cho {decisionIssues.Count} tiết học."
                        }, onProgress);

                        return BuildRunDetail(_db.GetWeekRun(runId)!, isExisting: false);
                    }

                    progress.Resolved = resolvedCount;
                    progress.WaitingForInput = 0;
                    progress.SupplementedCount = supplementedCount;
                    progress.Stage = WeekRunStages.Blueprinting;
                    progress.Status = WeekRunStatuses.Blueprinting;
                    progress.Percent = 42;

                    _db.UpdateWeekRun(
                        runId,
                        status: WeekRunStatuses.Blueprinting,
                        stage: WeekRunStages.Blueprinting,
                        progressJson: JsonSerializer.Serialize(progress));

                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:source_resolved",
                        RunId = runId,
                        Stage = WeekRunStages.SourceResolving,
                        Status = WeekRunStatuses.Blueprinting,
                        ProcessableCount = resolvedCount,
                        Message = $"Đã đối chiếu nguồn cho {resolvedCount} tiết học."
                    }, onProgress);

                    run = _db.GetWeekRun(runId)!;
                }

                // =========================================================================
                // STAGE 4: BLUEPRINTING
                // =========================================================================
                if (string.Equals(run.Stage, WeekRunStages.Blueprinting, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.Blueprinting;
                    progress.Status = WeekRunStatuses.Blueprinting;
                    progress.Percent = 48;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.Blueprinting, stage: WeekRunStages.Blueprinting, progressJson: JsonSerializer.Serialize(progress));
                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:blueprinting",
                        RunId = runId,
                        Stage = WeekRunStages.Blueprinting,
                        Status = WeekRunStatuses.Blueprinting,
                        Message = "Đang lập sơ đồ nhóm bài học và chuỗi kế thừa tuần..."
                    }, onProgress);

                    var runItems = _db.GetWeekRunItems(runId);
                    var bpInputs = new List<BlueprintScheduleItemInput>(runItems.Count);
                    foreach (var ri in runItems)
                    {
                        bpInputs.Add(ToBlueprintInput(ri));
                    }

                    var weekBlueprint = WeekBlueprintBuilder.CreateWeekBlueprint(
                        bpInputs,
                        effectiveProfile,
                        weekId: runId,
                        weekNumber: run.WeekNumber ?? 1,
                        startDate: run.StartDate,
                        endDate: run.EndDate);

                    DeleteLessonGroupBlueprintsForRun(runId);
                    foreach (var grp in weekBlueprint.LessonGroups)
                    {
                        _db.SaveLessonGroupBlueprint(new LessonGroupBlueprintRecord
                        {
                            Id = Guid.NewGuid().ToString(),
                            RunId = runId,
                            Subject = grp.CanonicalSubject,
                            GroupKey = grp.GroupKey,
                            Title = grp.Title,
                            BlueprintJson = JsonSerializer.Serialize(grp)
                        });
                    }

                    var plannedCount = 0;
                    foreach (var ri in runItems)
                    {
                        if (string.Equals(ri.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                        {
                            continue;
                        }

                        weekBlueprint.DependencyGraph.TryGetValue(ri.Id, out var depNode);
                        depNode ??= new LessonDependencyNode
                        {
                            GroupKey = $"single_{ri.Id}",
                            SequenceIndex = 1,
                            TotalInGroup = 1,
                            PartKey = !string.IsNullOrWhiteSpace(ri.LessonPart) ? ri.LessonPart! : "T1",
                            ContinuityDirective = "Khởi động tiếp cận bài học mới"
                        };

                        var depJson = JsonSerializer.Serialize(depNode);
                        if (string.Equals(ri.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase))
                        {
                            _db.UpdateWeekRunItem(ri.Id, blueprintJson: depJson);
                        }
                        else
                        {
                            _db.UpdateWeekRunItem(ri.Id, status: WeekRunItemStatuses.Planned, blueprintJson: depJson);
                        }
                        plannedCount++;
                    }

                    progress.Planned = plannedCount;
                    progress.Stage = WeekRunStages.Generating;
                    progress.Status = WeekRunStatuses.Generating;
                    progress.Percent = 52;

                    _db.UpdateWeekRun(
                        runId,
                        status: WeekRunStatuses.Generating,
                        stage: WeekRunStages.Generating,
                        progressJson: JsonSerializer.Serialize(progress));

                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:planned",
                        RunId = runId,
                        Stage = WeekRunStages.Blueprinting,
                        Status = WeekRunStatuses.Generating,
                        TotalGroups = weekBlueprint.LessonGroups.Count,
                        Message = $"Đã phân nhóm {weekBlueprint.LessonGroups.Count} chuỗi bài học."
                    }, onProgress);

                    run = _db.GetWeekRun(runId)!;
                }

                // =========================================================================
                // STAGE 5: GENERATING (Serial dependency execution + QA + Grounding + DOCX)
                // =========================================================================
                if (string.Equals(run.Stage, WeekRunStages.Generating, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.Generating;
                    progress.Status = WeekRunStatuses.Generating;
                    progress.Percent = 55;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.Generating, stage: WeekRunStages.Generating, progressJson: JsonSerializer.Serialize(progress));

                    var effectiveAiClient = ResolveEffectiveAiClient(options);
                    var allRunItems = _db.GetWeekRunItems(runId);

                    var orderedWorkItems = allRunItems
                        .Select((ri, idx) => new
                        {
                            Item = ri,
                            OriginalIndex = idx,
                            Node = ParseDependencyNode(ri.LessonBlueprintJson)
                        })
                        .OrderBy(x => ParseDateKey(x.Item.TeachingDate))
                        .ThenBy(x => string.IsNullOrWhiteSpace(x.Item.TeachingDate) ? ParseDayRank(x.Item.DayOfWeek) : 0)
                        .ThenBy(x => x.Item.TeachingDate ?? string.Empty, StringComparer.Ordinal)
                        .ThenBy(x => x.Item.SchedulePeriod ?? 1)
                        .ThenBy(x => x.Node?.SequenceIndex ?? 1)
                        .ThenBy(x => x.OriginalIndex)
                        .ToList();

                    var totalProcessable = orderedWorkItems.Count(x => !string.Equals(x.Item.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase));

                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:generating",
                        RunId = runId,
                        Stage = WeekRunStages.Generating,
                        Status = WeekRunStatuses.Generating,
                        Total = totalProcessable,
                        Message = $"Đang soạn giáo án và xuất DOCX cho {totalProcessable} tiết..."
                    }, onProgress);

                    var schedulerLock = new object();
                    var completedOrTerminalIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var inFlightGroups = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    var previousByGroup = new Dictionary<string, List<PreviousPartContext>>(StringComparer.OrdinalIgnoreCase);
                    var summaryByItemId = new Dictionary<string, PreviousPartContext>(StringComparer.OrdinalIgnoreCase);
                    var remaining = new List<(WeekRunItemRecord Item, LessonDependencyNode Node)>();

                    var generatedCount = 0;
                    var qaPassedCount = 0;
                    var failedCount = 0;
                    var renderedCount = 0;

                    foreach (var entry in orderedWorkItems)
                    {
                        var ri = entry.Item;
                        var node = entry.Node ?? new LessonDependencyNode { GroupKey = $"single_{ri.Id}", SequenceIndex = 1, TotalInGroup = 1, PartKey = "T1" };

                        if (string.Equals(ri.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                        {
                            completedOrTerminalIds.Add(ri.Id);
                            continue;
                        }

                        if (options.ReuseMatchingArtifacts &&
                            string.Equals(ri.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase) &&
                            !string.IsNullOrWhiteSpace(ri.GeneratedPlanId) &&
                            HasValidDocxArtifact(ri))
                        {
                            completedOrTerminalIds.Add(ri.Id);
                            generatedCount++;
                            renderedCount++;
                            qaPassedCount++;
                            var existingCtx = BuildPreviousContextFromSavedPlan(ri);
                            if (existingCtx != null)
                            {
                                summaryByItemId[ri.Id] = existingCtx;
                                if (!string.IsNullOrWhiteSpace(node.GroupKey))
                                {
                                    if (!previousByGroup.TryGetValue(node.GroupKey, out var list))
                                    {
                                        list = new List<PreviousPartContext>();
                                        previousByGroup[node.GroupKey] = list;
                                    }
                                    list.Add(existingCtx);
                                }
                            }
                            continue;
                        }

                        remaining.Add((ri, node));
                    }

                    var maxConcurrency = Math.Max(1, Math.Min(4, options.MaxConcurrency));
                    var processedIndex = completedOrTerminalIds.Count(id =>
                        orderedWorkItems.Any(x => x.Item.Id == id && !string.Equals(x.Item.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase)));
                    var activeWorkers = 0;

                    async Task RunWorkerAsync()
                    {
                        while (true)
                        {
                            ct.ThrowIfCancellationRequested();
                            (WeekRunItemRecord Item, LessonDependencyNode Node)? picked = null;
                            var currentDisplayIndex = 0;

                            lock (schedulerLock)
                            {
                                if (remaining.Count == 0) return;

                                var pickedIdx = -1;
                                for (var i = 0; i < remaining.Count; i++)
                                {
                                    var cand = remaining[i];
                                    var gk = cand.Node.GroupKey;
                                    var groupBusy = !string.IsNullOrWhiteSpace(gk) && inFlightGroups.Contains(gk);
                                    if (groupBusy) continue;

                                    var hasEarlierInGroup = !string.IsNullOrWhiteSpace(gk) && remaining.Any(other =>
                                        !string.Equals(other.Item.Id, cand.Item.Id, StringComparison.OrdinalIgnoreCase) &&
                                        string.Equals(other.Node.GroupKey, gk, StringComparison.OrdinalIgnoreCase) &&
                                        other.Node.SequenceIndex < cand.Node.SequenceIndex);
                                    if (hasEarlierInGroup) continue;

                                    var depsReady = cand.Node.DependsOn == null ||
                                                    cand.Node.DependsOn.All(depId =>
                                                        completedOrTerminalIds.Contains(depId) ||
                                                        !orderedWorkItems.Any(x => string.Equals(x.Item.Id, depId, StringComparison.OrdinalIgnoreCase)));
                                    if (!depsReady) continue;

                                    pickedIdx = i;
                                    break;
                                }

                                if (pickedIdx == -1 && activeWorkers == 0)
                                {
                                    // Break any pathological cyclic dependency while preserving chronological order
                                    pickedIdx = 0;
                                }

                                if (pickedIdx >= 0)
                                {
                                    picked = remaining[pickedIdx];
                                    remaining.RemoveAt(pickedIdx);
                                    if (!string.IsNullOrWhiteSpace(picked.Value.Node.GroupKey))
                                    {
                                        inFlightGroups.Add(picked.Value.Node.GroupKey);
                                    }
                                    activeWorkers++;
                                    processedIndex++;
                                    currentDisplayIndex = processedIndex;
                                }
                            }

                            if (!picked.HasValue)
                            {
                                await Task.Delay(25, ct).ConfigureAwait(false);
                                continue;
                            }

                            var (item, node) = picked.Value;
                            var groupKey = node.GroupKey;

                            try
                            {
                                ct.ThrowIfCancellationRequested();

                                // Check cross-run reusable artifact when ReuseMatchingArtifacts is enabled
                                if (options.ReuseMatchingArtifacts && !string.IsNullOrWhiteSpace(item.InputSignature))
                                {
                                    var reusable = TryFindReusableArtifact(item.Id, item.InputSignature!);
                                    if (reusable.HasValue)
                                    {
                                        var (reusablePlan, reusableFilename, reusablePath) = reusable.Value;
                                        var meta = DeserializeItemMetadata(item.MetadataJson);
                                        meta.QaStatus = reusablePlan.QaStatus;
                                        meta.DocxArtifactPath = reusablePath;
                                        meta.ReusedArtifact = true;

                                        _db.UpdateWeekRunItem(
                                            item.Id,
                                            status: WeekRunItemStatuses.Completed,
                                            generatedPlanId: reusablePlan.Id,
                                            docxArtifactId: reusableFilename,
                                            blockedReason: string.Empty,
                                            metadataJson: JsonSerializer.Serialize(meta),
                                            inputSignature: item.InputSignature);

                                        var reusedCtx = BuildPreviousContextFromSavedPlanJson(item, reusablePlan.PlanJson);
                                        lock (schedulerLock)
                                        {
                                            generatedCount++;
                                            renderedCount++;
                                            if (string.Equals(reusablePlan.QaStatus, "passed", StringComparison.OrdinalIgnoreCase)) qaPassedCount++;
                                            completedOrTerminalIds.Add(item.Id);
                                            if (reusedCtx != null)
                                            {
                                                summaryByItemId[item.Id] = reusedCtx;
                                                if (!string.IsNullOrWhiteSpace(groupKey))
                                                {
                                                    if (!previousByGroup.TryGetValue(groupKey, out var grpList))
                                                    {
                                                        grpList = new List<PreviousPartContext>();
                                                        previousByGroup[groupKey] = grpList;
                                                    }
                                                    grpList.Add(reusedCtx);
                                                }
                                            }
                                        }

                                        EmitEvent(runId, new WeekRunEvent
                                        {
                                            Type = "item:generated",
                                            RunId = runId,
                                            Stage = WeekRunStages.Generating,
                                            Status = WeekRunItemStatuses.Completed,
                                            ItemId = item.Id,
                                            Index = currentDisplayIndex,
                                            Total = totalProcessable,
                                            Subject = item.CanonicalSubject,
                                            Title = item.LessonTitle,
                                            LessonPart = item.LessonPart,
                                            DayOfWeek = item.DayOfWeek,
                                            SchedulePeriod = item.SchedulePeriod,
                                            PlanId = reusablePlan.Id,
                                            DocxArtifactPath = reusablePath,
                                            QaStatus = reusablePlan.QaStatus,
                                            Reused = true,
                                            Message = $"Tái sử dụng giáo án đã soạn cho {item.CanonicalSubject}: {item.LessonTitle}."
                                        }, onProgress);
                                        continue;
                                    }
                                }

                                _db.UpdateWeekRunItem(item.Id, status: WeekRunItemStatuses.Generating);
                                EmitEvent(runId, new WeekRunEvent
                                {
                                    Type = "item:generating",
                                    RunId = runId,
                                    Stage = WeekRunStages.Generating,
                                    Status = WeekRunItemStatuses.Generating,
                                    ItemId = item.Id,
                                    Index = currentDisplayIndex,
                                    Total = totalProcessable,
                                    Subject = item.CanonicalSubject,
                                    Title = item.LessonTitle,
                                    LessonPart = item.LessonPart,
                                    DayOfWeek = item.DayOfWeek,
                                    SchedulePeriod = item.SchedulePeriod
                                }, onProgress);

                                List<PreviousPartContext> prevContexts;
                                lock (schedulerLock)
                                {
                                    prevContexts = CollectPreviousContexts(groupKey, node, previousByGroup, summaryByItemId);
                                }

                                var sourceBundle = DeserializeSourceBundle(item.SourceBundleJson);
                                var bpItem = ToBlueprintInput(item);
                                var generator = effectiveAiClient != null
                                    ? new LessonPlanGeneratorV2(effectiveAiClient)
                                    : new LessonPlanGeneratorV2();

                                var genOpts = new LessonGenerationOptions
                                {
                                    Provider = options.Provider,
                                    Model = options.Model,
                                    ApiKey = options.ApiKey,
                                    RouterBaseUrl = options.RouterBaseUrl,
                                    UseSynthetic = effectiveAiClient == null && options.AllowSyntheticFallback,
                                    AllowSyntheticFallback = options.AllowSyntheticFallback,
                                    PreviousSessionSummaries = prevContexts,
                                    GenerateDocxBytes = false
                                };

                                var dto = await generator.GenerateAsync(
                                    bpItem,
                                    effectiveProfile,
                                    sourceBundle.ToGeneratorSourceBundleInput(),
                                    node,
                                    effectiveAiClient,
                                    genOpts,
                                    ct).ConfigureAwait(false);

                                // Run explicit PedagogicalQaV2 check + Deterministic Grounding Verification
                                var qaReport = dto.QaReport;
                                var groundingResult = VerifyPlanGrounding(dto.Plan, sourceBundle.EvidencePack);

                                var combinedWarnings = new List<string>();
                                foreach (var w in qaReport.Warnings) combinedWarnings.Add($"[{w.Code}] {w.Message}");
                                foreach (var e in qaReport.Errors) combinedWarnings.Add($"[{e.Code}] {e.Message}");
                                foreach (var gw in groundingResult.Warnings) combinedWarnings.Add($"[{gw.Code}] {gw.Message}");
                                foreach (var ge in groundingResult.FatalErrors) combinedWarnings.Add($"[{ge.Code}] {ge.Message}");

                                var qaPassed = qaReport.Passed && groundingResult.IsValid;
                                var qaStatus = qaPassed ? "passed" : "review";

                                // Render DOCX via TemplateMappingEngine (falling back cleanly to template default/A4)
                                var docxBytes = RenderPlanToDocxBytes(dto.Plan, bpItem, sourceBundle, run, effectiveProfile);
                                var docxFilename = BuildLessonPlanDocxFilename(
                                    item.SchedulePeriod ?? 1,
                                    item.CanonicalSubject ?? item.OriginalSubject,
                                    item.LessonTitle,
                                    item.LessonPart);
                                var docxPath = WriteBytesAtomicToLessonPlans(docxFilename, docxBytes);

                                // Save generated lesson plan to DB (check FK schedule_item_id existence)
                                string? validScheduleItemId = null;
                                if (!string.IsNullOrWhiteSpace(item.ScheduleItemId) && _db.GetScheduleItem(item.ScheduleItemId!) != null)
                                {
                                    validScheduleItemId = item.ScheduleItemId;
                                }

                                var planJson = JsonSerializer.Serialize(dto.Plan);
                                var planId = Guid.NewGuid().ToString();
                                var tplForMeta = _db.GetSubjectTemplateBySubject(bpItem.OriginalSubject, dto.Plan.Grade)
                                                 ?? _db.GetSubjectTemplateBySubject(dto.Plan.Subject, dto.Plan.Grade);
                                var tplFileHash = (tplForMeta != null && !string.IsNullOrWhiteSpace(tplForMeta.DocxPath) && File.Exists(tplForMeta.DocxPath))
                                    ? TeacherStorage.ComputeSha256Hex(File.ReadAllBytes(tplForMeta.DocxPath))
                                    : sourceBundle.TemplateHash;
                                var renderMetadataJson = JsonSerializer.Serialize(new
                                {
                                    filename = docxFilename,
                                    rendererVersion = WeekExporterV2.WordRendererVersion,
                                    planHash = WeekExporterV2.ComputePlanHash(planJson),
                                    generatedPlanId = planId,
                                    templateId = tplForMeta?.Id ?? sourceBundle.TemplateId ?? "builtin_a4",
                                    templateFileHash = tplFileHash,
                                    groundingMode = dto.Plan.Metadata.GroundingMode,
                                    renderedAt = DateTime.UtcNow.ToString("O")
                                });

                                var savedPlan = _db.SaveGeneratedLessonPlan(new GeneratedLessonPlanRecord
                                {
                                    Id = planId,
                                    ScheduleItemId = validScheduleItemId,
                                    Subject = !string.IsNullOrWhiteSpace(dto.Plan.Subject) ? dto.Plan.Subject : (item.CanonicalSubject ?? string.Empty),
                                    Grade = dto.Plan.Grade > 0 ? dto.Plan.Grade : (effectiveProfile?.Grade ?? 3),
                                    BookSeriesId = dto.Plan.BookSeriesId,
                                    LessonTitle = !string.IsNullOrWhiteSpace(dto.Plan.LessonTitle) ? dto.Plan.LessonTitle : (item.LessonTitle ?? string.Empty),
                                    LessonPart = dto.Plan.LessonPart ?? item.LessonPart,
                                    PlanJson = planJson,
                                    QaStatus = qaStatus,
                                    QaWarningsJson = JsonSerializer.Serialize(combinedWarnings),
                                    DocxArtifactPath = docxPath,
                                    DocxRenderMetadataJson = renderMetadataJson
                                });

                                // Ensure docx_artifact_path and docx_render_metadata_json are updated even if ON CONFLICT(schedule_item_id) fired
                                if (!string.Equals(savedPlan.DocxArtifactPath, docxPath, StringComparison.OrdinalIgnoreCase) ||
                                    !string.Equals(savedPlan.DocxRenderMetadataJson, renderMetadataJson, StringComparison.Ordinal))
                                {
                                    UpdateGeneratedPlanDocxPath(savedPlan.Id, docxPath, renderMetadataJson);
                                }

                                var itemMeta = DeserializeItemMetadata(item.MetadataJson);
                                itemMeta.QaStatus = qaStatus;
                                itemMeta.DocxArtifactPath = docxPath;
                                itemMeta.GroundingMode = dto.Plan.Metadata.GroundingMode;
                                itemMeta.ReusedArtifact = false;

                                _db.UpdateWeekRunItem(
                                    item.Id,
                                    status: WeekRunItemStatuses.Completed,
                                    generatedPlanId: savedPlan.Id,
                                    docxArtifactId: docxFilename,
                                    blockedReason: string.Empty,
                                    metadataJson: JsonSerializer.Serialize(itemMeta),
                                    attempts: item.Attempts + 1,
                                    inputSignature: sourceBundle.InputSignature);

                                var partContext = BuildPreviousContextFromPlan(item, node, dto.Plan);
                                lock (schedulerLock)
                                {
                                    generatedCount++;
                                    renderedCount++;
                                    if (qaPassed) qaPassedCount++;
                                    completedOrTerminalIds.Add(item.Id);

                                    summaryByItemId[item.Id] = partContext;
                                    if (!string.IsNullOrWhiteSpace(groupKey))
                                    {
                                        if (!previousByGroup.TryGetValue(groupKey, out var grpList))
                                        {
                                            grpList = new List<PreviousPartContext>();
                                            previousByGroup[groupKey] = grpList;
                                        }
                                        grpList.Add(partContext);
                                    }
                                }

                                EmitEvent(runId, new WeekRunEvent
                                {
                                    Type = "item:generated",
                                    RunId = runId,
                                    Stage = WeekRunStages.Generating,
                                    Status = WeekRunItemStatuses.Completed,
                                    ItemId = item.Id,
                                    Index = currentDisplayIndex,
                                    Total = totalProcessable,
                                    Subject = item.CanonicalSubject,
                                    Title = item.LessonTitle,
                                    LessonPart = item.LessonPart,
                                    DayOfWeek = item.DayOfWeek,
                                    SchedulePeriod = item.SchedulePeriod,
                                    PlanId = savedPlan.Id,
                                    DocxArtifactPath = docxPath,
                                    QaStatus = qaStatus,
                                    GroundingMode = dto.Plan.Metadata.GroundingMode,
                                    Reused = false
                                }, onProgress);
                            }
                            catch (OperationCanceledException)
                            {
                                throw;
                            }
                            catch (Exception itemEx)
                            {
                                _db.UpdateWeekRunItem(
                                    item.Id,
                                    status: WeekRunItemStatuses.Failed,
                                    blockedReason: itemEx.Message,
                                    attempts: item.Attempts + 1);

                                lock (schedulerLock)
                                {
                                    failedCount++;
                                    completedOrTerminalIds.Add(item.Id);
                                    diag.Errors.Add(new WeekRunErrorEntry
                                    {
                                        Stage = WeekRunStages.Generating,
                                        ItemId = item.Id,
                                        Subject = item.CanonicalSubject,
                                        Title = item.LessonTitle,
                                        Error = itemEx.Message
                                    });
                                }

                                EmitEvent(runId, new WeekRunEvent
                                {
                                    Type = "item:error",
                                    RunId = runId,
                                    Stage = WeekRunStages.Generating,
                                    Status = WeekRunItemStatuses.Failed,
                                    ItemId = item.Id,
                                    Index = currentDisplayIndex,
                                    Total = totalProcessable,
                                    Subject = item.CanonicalSubject,
                                    Title = item.LessonTitle,
                                    Error = itemEx.Message
                                }, onProgress);
                            }
                            finally
                            {
                                lock (schedulerLock)
                                {
                                    if (!string.IsNullOrWhiteSpace(groupKey))
                                    {
                                        inFlightGroups.Remove(groupKey);
                                    }
                                    activeWorkers--;
                                }
                            }
                        }
                    }

                    var workerCount = Math.Min(maxConcurrency, Math.Max(1, remaining.Count));
                    var workerTasks = new List<Task>(workerCount);
                    for (var w = 0; w < workerCount; w++)
                    {
                        workerTasks.Add(RunWorkerAsync());
                    }
                    await Task.WhenAll(workerTasks).ConfigureAwait(false);

                    progress.Generated = generatedCount;
                    progress.QaPassed = qaPassedCount;
                    progress.FailedCount = failedCount;
                    progress.Rendered = renderedCount;
                    progress.Ready = generatedCount;
                    progress.Stage = WeekRunStages.Exporting;
                    progress.Status = WeekRunStatuses.Exporting;
                    progress.Percent = 90;

                    _db.UpdateWeekRun(
                        runId,
                        status: WeekRunStatuses.Exporting,
                        stage: WeekRunStages.Exporting,
                        progressJson: JsonSerializer.Serialize(progress),
                        diagnosticsJson: JsonSerializer.Serialize(diag));

                    run = _db.GetWeekRun(runId)!;
                }

                // =========================================================================
                // STAGE 6: EXPORTING (Package DOCX files into ZIP + save teaching_schedule_exports)
                // =========================================================================
                if (string.Equals(run.Stage, WeekRunStages.Exporting, StringComparison.OrdinalIgnoreCase))
                {
                    ct.ThrowIfCancellationRequested();
                    progress.Stage = WeekRunStages.Exporting;
                    progress.Status = WeekRunStatuses.Exporting;
                    progress.Percent = 95;
                    _db.UpdateWeekRun(runId, status: WeekRunStatuses.Exporting, stage: WeekRunStages.Exporting, progressJson: JsonSerializer.Serialize(progress));
                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "stage:exporting",
                        RunId = runId,
                        Stage = WeekRunStages.Exporting,
                        Status = WeekRunStatuses.Exporting,
                        Message = options.SkipDiskExport
                            ? "Đang hoàn tất tổng hợp giáo án tuần..."
                            : "Đang đóng gói toàn bộ giáo án tuần thành tệp ZIP..."
                    }, onProgress);

                    var allItems = _db.GetWeekRunItems(runId);
                    WeekRunExportInfo? exportInfo = null;
                    if (!options.SkipDiskExport)
                    {
                        var packaged = PackageWeekRunZip(run, allItems, effectiveProfile);
                        exportInfo = packaged.ExportInfo;
                        if (!string.IsNullOrWhiteSpace(run.ScheduleId) && _db.GetSchedule(run.ScheduleId!) != null)
                        {
                            UpsertTeachingScheduleExport(
                                run.ScheduleId!,
                                exportInfo,
                                packaged.ScheduleSnapshotHash,
                                packaged.ManifestJson);
                        }
                    }

                    var totalRows = allItems.Count;
                    var skippedCount = allItems.Count(i => string.Equals(i.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase));
                    var completedCount = allItems.Count(i => string.Equals(i.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase));
                    var failedCount = allItems.Count(i => string.Equals(i.Status, WeekRunItemStatuses.Failed, StringComparison.OrdinalIgnoreCase));
                    var finalStatus = failedCount > 0 ? WeekRunStatuses.Partial : WeekRunStatuses.Completed;

                    diag.Export = exportInfo;
                    progress.Total = totalRows;
                    progress.SkippedSpecialist = skippedCount;
                    progress.Processable = totalRows - skippedCount;
                    progress.Generated = completedCount;
                    progress.Rendered = completedCount;
                    progress.Ready = completedCount;
                    progress.FailedCount = failedCount;
                    progress.Exported = !options.SkipDiskExport && exportInfo != null;
                    progress.Stage = WeekRunStages.Completed;
                    progress.Status = finalStatus;
                    progress.Percent = 100;

                    _db.UpdateWeekRun(
                        runId,
                        status: finalStatus,
                        stage: WeekRunStages.Completed,
                        progressJson: JsonSerializer.Serialize(progress),
                        diagnosticsJson: JsonSerializer.Serialize(diag));

                    EmitEvent(runId, new WeekRunEvent
                    {
                        Type = "run:completed",
                        RunId = runId,
                        Stage = WeekRunStages.Completed,
                        Status = finalStatus,
                        TotalRows = totalRows,
                        SpecialistSkipped = skippedCount,
                        ProcessableCount = totalRows - skippedCount,
                        GeneratedCount = completedCount,
                        FailedCount = failedCount,
                        ExportZipPath = exportInfo?.ZipArtifactPath,
                        ExportDownloadUrl = exportInfo?.ExportDownloadUrl,
                        ZipFilename = exportInfo?.ZipFilename,
                        DownloadUrl = exportInfo?.ExportDownloadUrl,
                        Message = options.SkipDiskExport
                            ? $"Hoàn tất soạn tuần {run.WeekNumber ?? 1}: {completedCount} giáo án (chế độ Word trực tiếp), {skippedCount} tiết GVBM bỏ qua."
                            : $"Hoàn tất soạn tuần {run.WeekNumber ?? 1}: {completedCount} giáo án DOCX, {skippedCount} tiết GVBM bỏ qua."
                    }, onProgress);
                }

                return BuildRunDetail(_db.GetWeekRun(runId)!, isExisting: false);
            }
            catch (OperationCanceledException)
            {
                MarkRunCancelledInDb(runId, "Tác vụ soạn tuần đã bị hủy.");
                EmitEvent(runId, new WeekRunEvent
                {
                    Type = "run:cancelled",
                    RunId = runId,
                    Stage = WeekRunStages.Cancelled,
                    Status = WeekRunStatuses.Cancelled,
                    Message = "Tác vụ đã bị hủy."
                }, onProgress);

                if (cancellationToken.IsCancellationRequested && !internalCts.IsCancellationRequested)
                {
                    throw;
                }

                return BuildRunDetail(_db.GetWeekRun(runId)!, isExisting: false);
            }
            catch (Exception ex)
            {
                _db.UpdateWeekRun(
                    runId,
                    status: WeekRunStatuses.Failed,
                    stage: WeekRunStages.Error,
                    errorJson: JsonSerializer.Serialize(new { message = ex.Message, type = ex.GetType().Name }));

                EmitEvent(runId, new WeekRunEvent
                {
                    Type = "run:failed",
                    RunId = runId,
                    Stage = WeekRunStages.Error,
                    Status = WeekRunStatuses.Failed,
                    Error = ex.Message
                }, onProgress);
                throw;
            }
            finally
            {
                _activeRuns.TryRemove(runId, out _);
                sem.Release();
            }
        }

        private (byte[]? Bytes, string FileName, string? ScheduleId, string FileHash) ResolveInputBytesAndHash(WeekRunRequest request)
        {
            byte[]? bytes = request.FileBytes;
            var fileName = !string.IsNullOrWhiteSpace(request.FileName) ? request.FileName!.Trim() : "ke_hoach_tuan.docx";

            if ((bytes == null || bytes.Length == 0) && !string.IsNullOrWhiteSpace(request.FilePath))
            {
                if (!File.Exists(request.FilePath))
                {
                    throw new WeekRunException("SCHEDULE_FILE_NOT_FOUND", $"Không tìm thấy tệp kế hoạch tuần: {request.FilePath}");
                }
                bytes = File.ReadAllBytes(request.FilePath!);
                if (string.IsNullOrWhiteSpace(request.FileName))
                {
                    fileName = Path.GetFileName(request.FilePath!);
                }
            }

            if ((bytes == null || bytes.Length == 0) && !string.IsNullOrWhiteSpace(request.ScheduleId))
            {
                var sched = _db.GetSchedule(request.ScheduleId!)
                    ?? throw new WeekRunException("SCHEDULE_NOT_FOUND", $"Không tìm thấy kế hoạch dạy học tuần với ID: {request.ScheduleId}");

                if (!string.IsNullOrWhiteSpace(sched.RawPath) && File.Exists(sched.RawPath))
                {
                    bytes = File.ReadAllBytes(sched.RawPath!);
                    fileName = !string.IsNullOrWhiteSpace(sched.RawFilename) ? sched.RawFilename! : Path.GetFileName(sched.RawPath!);
                    var hashFromFile = TeacherStorage.ComputeSha256Hex(bytes);
                    return (bytes, fileName, sched.Id, hashFromFile);
                }

                if (sched.Items.Count > 0)
                {
                    var itemsHash = TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(JsonSerializer.Serialize(sched.Items)));
                    return (null, sched.RawFilename ?? fileName, sched.Id, itemsHash);
                }

                throw new WeekRunException("SCHEDULE_EMPTY", $"Kế hoạch dạy học {request.ScheduleId} không có tệp gốc hoặc danh sách tiết.");
            }

            if (bytes == null || bytes.Length == 0)
            {
                throw new WeekRunException("FILE_REQUIRED", "Cần cung cấp dữ liệu tệp kế hoạch dạy học tuần (.docx/.pdf) hoặc scheduleId.");
            }

            var hash = TeacherStorage.ComputeSha256Hex(bytes);
            return (bytes, fileName, request.ScheduleId, hash);
        }

        private async Task<(ScheduleParseResult Result, string SourceFormat)> ParseScheduleForRunAsync(
            byte[]? fileBytes,
            string? fileName,
            string? scheduleId,
            TeachingProfileV2? profile,
            WeekRunOptions options,
            CancellationToken ct)
        {
            var effectiveBytes = fileBytes;
            var effectiveName = fileName ?? "ke_hoach_tuan.docx";

            if ((effectiveBytes == null || effectiveBytes.Length == 0) && !string.IsNullOrWhiteSpace(scheduleId))
            {
                var sched = _db.GetSchedule(scheduleId!)
                    ?? throw new WeekRunException("SCHEDULE_NOT_FOUND", $"Không tìm thấy lịch dạy học: {scheduleId}");
                if (!string.IsNullOrWhiteSpace(sched.RawPath) && File.Exists(sched.RawPath))
                {
                    effectiveBytes = File.ReadAllBytes(sched.RawPath!);
                    effectiveName = sched.RawFilename ?? Path.GetFileName(sched.RawPath!);
                }
                else
                {
                    var itemsV2 = new List<ScheduleItemV2>(sched.Items.Count);
                    foreach (var it in sched.Items)
                    {
                        var v2 = ScheduleRowNormalizer.CreateScheduleItemV2(
                            id: it.Id,
                            teachingDate: it.Date,
                            dayOfWeek: it.DayOfWeek,
                            schedulePeriod: it.PeriodNumber ?? 1,
                            rawSubject: it.Subject,
                            rawTitle: it.LessonTitle,
                            rawAdjustment: it.Adjustment,
                            profile: profile,
                            parseConfidence: it.ParseConfidence > 0 ? it.ParseConfidence : 0.95);
                        if (!string.IsNullOrWhiteSpace(it.LessonPart)) v2.LessonPart = it.LessonPart;
                        if (it.ShouldGenerate == 0 || string.Equals(it.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase))
                        {
                            v2.IsSpecialist = true;
                            v2.ShouldGenerate = false;
                            v2.GenerationPolicy = "SKIP_SPECIALIST";
                            v2.SourcePolicy = "none";
                        }
                        itemsV2.Add(v2);
                    }

                    var diag = new ScheduleDiagnostics
                    {
                        TotalRows = itemsV2.Count,
                        SpecialistSkipped = itemsV2.Count(i => i.IsSpecialist || !i.ShouldGenerate),
                        ProcessableCount = itemsV2.Count(i => !i.IsSpecialist && i.ShouldGenerate),
                        DailyDistribution = ScheduleParserQa.BuildDailyCounts(itemsV2),
                        SourceFormat = "db"
                    };

                    var parsedFromDb = new ScheduleParseResult
                    {
                        Success = true,
                        Schedule = new ScheduleMetadata
                        {
                            WeekNumber = sched.WeekNumber,
                            StartDate = sched.StartDate ?? string.Empty,
                            EndDate = sched.EndDate ?? string.Empty
                        },
                        Items = itemsV2,
                        Diagnostics = diag,
                        TotalItems = itemsV2.Count,
                        SpecialistItems = diag.SpecialistSkipped,
                        ProcessableItems = diag.ProcessableCount,
                        DailyCounts = diag.DailyDistribution
                    };
                    ScheduleParserQa.Validate(parsedFromDb);
                    return (parsedFromDb, "db");
                }
            }

            if (effectiveBytes == null || effectiveBytes.Length == 0)
            {
                throw new WeekRunException("FILE_REQUIRED", "Thiếu dữ liệu tệp kế hoạch dạy học để phân tích.");
            }

            var isPdf = effectiveName.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ||
                        TeacherUtils.ValidateFileSignature(effectiveBytes, "pdf");

            var parseOpts = new ScheduleParseOptions
            {
                Profile = profile,
                RunQa = true,
                EnableAiFallback = options.GatewayClient != null,
                AiClient = options.GatewayClient
            };

            if (isPdf)
            {
                var pdfResult = await PdfScheduleParser.ParseAsync(effectiveBytes, parseOpts, ct).ConfigureAwait(false);
                return (pdfResult, "pdf");
            }

            var docxResult = DocxScheduleParserV2.Parse(effectiveBytes, parseOpts);
            return (docxResult, "docx");
        }

        private TeachingScheduleRecord PersistParsedSchedule(
            ScheduleParseResult parsed,
            byte[]? fileBytes,
            string? fileName,
            string? fileHash,
            string? existingScheduleId,
            string runId)
        {
            string? savedRawPath = null;
            var safeFilename = !string.IsNullOrWhiteSpace(fileName) ? fileName! : "ke_hoach_tuan.docx";
            if (fileBytes != null && fileBytes.Length > 0)
            {
                var ext = safeFilename.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase) ? ".pdf" : ".docx";
                var baseName = Path.GetFileNameWithoutExtension(safeFilename);
                var uniqueName = $"{baseName}_{runId.Substring(0, Math.Min(8, runId.Length))}{ext}";
                savedRawPath = _storage.SaveScheduleFile(uniqueName, fileBytes);
            }

            TeachingScheduleRecord schedule;
            if (!string.IsNullOrWhiteSpace(existingScheduleId) && _db.GetSchedule(existingScheduleId!) != null)
            {
                _db.UpdateScheduleParseResult(
                    existingScheduleId!,
                    parsed.Schedule.WeekNumber,
                    parsed.Schedule.StartDate,
                    parsed.Schedule.EndDate,
                    "parsed",
                    parseError: null,
                    parserVersion: parsed.ParserVersion);
                schedule = _db.GetSchedule(existingScheduleId!)!;
            }
            else
            {
                schedule = _db.CreateSchedule(new TeachingScheduleRecord
                {
                    Id = Guid.NewGuid().ToString(),
                    WeekNumber = parsed.Schedule.WeekNumber,
                    StartDate = parsed.Schedule.StartDate,
                    EndDate = parsed.Schedule.EndDate,
                    RawFilename = safeFilename,
                    RawPath = savedRawPath,
                    FileHash = fileHash,
                    ParseStatus = "parsed",
                    ParserVersion = parsed.ParserVersion
                });
            }

            var itemRecords = new List<TeachingScheduleItemRecord>(parsed.Items.Count);
            foreach (var v2 in parsed.Items)
            {
                var isSkipped = v2.IsSpecialist ||
                                !v2.ShouldGenerate ||
                                string.Equals(v2.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(v2.GenerationPolicy, "SKIP_HOLIDAY", StringComparison.OrdinalIgnoreCase);

                itemRecords.Add(new TeachingScheduleItemRecord
                {
                    Id = Guid.NewGuid().ToString(),
                    ScheduleId = schedule.Id,
                    Date = v2.TeachingDate,
                    DayOfWeek = v2.DayOfWeek,
                    PeriodNumber = v2.SchedulePeriod,
                    Subject = !string.IsNullOrWhiteSpace(v2.OriginalSubject) ? v2.OriginalSubject : v2.CanonicalSubject,
                    LessonTitle = !string.IsNullOrWhiteSpace(v2.NormalizedLessonTitle) ? v2.NormalizedLessonTitle : v2.OriginalLessonTitle,
                    LessonPart = v2.LessonPart,
                    Adjustment = v2.RawAdjustments,
                    TeacherType = isSkipped ? "specialist" : "homeroom",
                    ShouldGenerate = isSkipped ? 0 : 1,
                    ParseConfidence = v2.ParseConfidence,
                    RawText = v2.RawText,
                    ParseNotes = JsonSerializer.Serialize(new
                    {
                        canonicalSubject = v2.CanonicalSubject,
                        lessonType = v2.LessonType,
                        tags = v2.Tags,
                        warnings = v2.Warnings
                    }),
                    Status = isSkipped ? "skipped" : "pending"
                });
            }

            var persistedItems = _db.ReplaceScheduleItems(schedule.Id, itemRecords);
            schedule.Items = persistedItems;
            return schedule;
        }

        private (WeekRunExportInfo ExportInfo, string ScheduleSnapshotHash, string ManifestJson) PackageWeekRunZip(
            WeekRunRecord run,
            IReadOnlyList<WeekRunItemRecord> allItems,
            TeachingProfileV2? profile)
        {
            var weekNumber = run.WeekNumber ?? 1;
            var weekStr = weekNumber.ToString("00", CultureInfo.InvariantCulture);
            var folderName = $"Giao_an_Tuan_{weekStr}";

            var completedItems = allItems
                .Where(i => string.Equals(i.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase) &&
                            !string.IsNullOrWhiteSpace(i.DocxArtifactId))
                .ToList();
            var skippedItems = allItems
                .Where(i => string.Equals(i.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                .ToList();
            var blockedItems = allItems
                .Where(i => !string.Equals(i.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(i.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase))
                .ToList();

            var schedule = !string.IsNullOrWhiteSpace(run.ScheduleId) ? _db.GetSchedule(run.ScheduleId!) : null;
            var scheduleItems = schedule?.Items ?? (!string.IsNullOrWhiteSpace(run.ScheduleId)
                ? _db.GetScheduleItems(run.ScheduleId!)
                : new List<TeachingScheduleItemRecord>());
            var scheduleSnapshotHash = WeekExporterV2.ComputeScheduleSnapshotHash(schedule, scheduleItems, profile?.Grade);

            var isPartial = blockedItems.Count > 0;
            var dateStr = !string.IsNullOrWhiteSpace(run.StartDate) ? run.StartDate! : DateTime.UtcNow.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture);
            var safeDateSlug = Regex.Replace(dateStr, "[^0-9A-Za-z_-]", string.Empty);
            var shortId = run.Id.Substring(0, Math.Min(8, run.Id.Length));
            var zipSuffix = isPartial ? "_MOT_PHAN" : string.Empty;
            var zipFilename = $"Giao_an_Tuan_{weekStr}_{safeDateSlug}_{shortId}{zipSuffix}.zip";
            var finalZipPath = _storage.GetWeekExportPath(zipFilename);
            if (!TeacherUtils.IsPathInside(_storage.Paths.WeekExports, finalZipPath))
            {
                throw new WeekRunException("UNSAFE_PATH", "Đường dẫn tệp ZIP vượt ra ngoài thư mục cho phép.");
            }

            var tempZipPath = Path.Combine(_storage.Paths.Temp, $"{Guid.NewGuid():N}.zip.tmp");
            var manifestFiles = new List<object>();
            var expectedManifest = new WeekExportExpectedManifest
            {
                ExpectedTotalItems = allItems.Count,
                StrictEntries = true
            };

            string manifestJson;
            try
            {
                using (var fs = new FileStream(tempZipPath, FileMode.Create, FileAccess.Write, FileShare.None))
                using (var archive = new ZipArchive(fs, ZipArchiveMode.Create, leaveOpen: false))
                {
                    foreach (var it in completedItems)
                    {
                        var docxPath = ResolveExistingDocxPath(it);
                        if (string.IsNullOrWhiteSpace(docxPath) || !File.Exists(docxPath)) continue;

                        var docxBytes = File.ReadAllBytes(docxPath!);
                        var daySlug = GetDaySlug(it.DayOfWeek);
                        var entryName = $"{folderName}/{daySlug}/{Path.GetFileName(docxPath)}";
                        var entry = archive.CreateEntry(entryName, CompressionLevel.Optimal);
                        using (var es = entry.Open())
                        {
                            es.Write(docxBytes, 0, docxBytes.Length);
                        }

                        var schedItemId = it.ScheduleItemId ?? it.Id;
                        expectedManifest.Items.Add(new WeekExportExpectedItem
                        {
                            ScheduleItemId = schedItemId,
                            ZipEntryName = entryName
                        });

                        manifestFiles.Add(new
                        {
                            itemId = it.Id,
                            scheduleItemId = schedItemId,
                            subject = it.CanonicalSubject ?? it.OriginalSubject ?? string.Empty,
                            lessonTitle = it.LessonTitle ?? string.Empty,
                            lessonPart = it.LessonPart,
                            dayOfWeek = it.DayOfWeek,
                            period = it.SchedulePeriod,
                            zipEntry = entryName,
                            zipEntryName = entryName,
                            sha256 = TeacherStorage.ComputeSha256Hex(docxBytes),
                            sizeBytes = docxBytes.Length
                        });
                    }

                    var summaryEntryName = $"{folderName}/Tong_hop_tuan_{weekStr}.docx";
                    var summaryBytes = WeekExporterV2.BuildWeekSummaryDocxBytes(run, allItems, profile);
                    var summaryEntry = archive.CreateEntry(summaryEntryName, CompressionLevel.Optimal);
                    using (var ss = summaryEntry.Open())
                    {
                        ss.Write(summaryBytes, 0, summaryBytes.Length);
                    }

                    var reportEntryName = $"{folderName}/Bao_cao_kiem_tra.html";
                    var reportHtmlBytes = Encoding.UTF8.GetBytes(WeekExporterV2.BuildInspectionReportHtml(run, allItems, profile));
                    var reportEntry = archive.CreateEntry(reportEntryName, CompressionLevel.Optimal);
                    using (var rs = reportEntry.Open())
                    {
                        rs.Write(reportHtmlBytes, 0, reportHtmlBytes.Length);
                    }

                    expectedManifest.ExpectedDocxCount = expectedManifest.Items.Count + 1; // + Tong_hop_tuan_XX.docx
                    expectedManifest.AdditionalAllowedEntries.Add(summaryEntryName);
                    expectedManifest.AdditionalAllowedEntries.Add(reportEntryName);

                    var manifestObj = new
                    {
                        version = WeekExporterV2.Version,
                        runId = run.Id,
                        scheduleId = run.ScheduleId,
                        scheduleSnapshotHash,
                        weekNumber,
                        schoolYear = profile?.SchoolYear ?? "2026-2027",
                        scope = isPartial ? "partial" : "complete",
                        summaryEntry = summaryEntryName,
                        reportEntry = reportEntryName,
                        stats = new
                        {
                            total = allItems.Count,
                            completed = completedItems.Count,
                            skipped = skippedItems.Count,
                            blocked = blockedItems.Count
                        },
                        files = manifestFiles,
                        generatedAt = DateTime.UtcNow.ToString("O")
                    };

                    manifestJson = JsonSerializer.Serialize(manifestObj, PrettyJsonOptions);
                    var manifestBytes = Encoding.UTF8.GetBytes(manifestJson);
                    var manifestEntry = archive.CreateEntry("MANIFEST.json", CompressionLevel.Optimal);
                    using (var ms = manifestEntry.Open())
                    {
                        ms.Write(manifestBytes, 0, manifestBytes.Length);
                    }
                }

                var tempZipBytes = File.ReadAllBytes(tempZipPath);
                var qaResult = WeekExporterV2.ValidateWeekExportZip(tempZipBytes, expectedManifest);
                if (!qaResult.Passed)
                {
                    throw new WeekRunException(
                        "EXPORT_QA_FAILED",
                        "Kiểm định gói ZIP giáo án tuần thất bại: " + string.Join("; ", qaResult.Errors));
                }

                if (File.Exists(finalZipPath))
                {
                    File.Delete(finalZipPath);
                }
                File.Move(tempZipPath, finalZipPath);

                var zipSha256 = TeacherStorage.ComputeSha256Hex(tempZipBytes);
                var info = new WeekRunExportInfo
                {
                    ZipArtifactPath = finalZipPath,
                    ZipFilename = zipFilename,
                    ZipSha256 = zipSha256,
                    ExportDownloadUrl = $"/api/teacher/v2/week-runs/{run.Id}/export/download",
                    CompletedCount = completedItems.Count,
                    SkippedCount = skippedItems.Count,
                    FailedCount = blockedItems.Count,
                    IsPartial = isPartial,
                    ExportedAt = DateTime.UtcNow.ToString("O")
                };

                return (info, scheduleSnapshotHash, manifestJson);
            }
            finally
            {
                if (File.Exists(tempZipPath))
                {
                    try { File.Delete(tempZipPath); } catch { }
                }
            }
        }

        private byte[] RenderPlanToDocxBytes(
            LessonPlanDocument plan,
            BlueprintScheduleItemInput bpItem,
            ResolvedSourceBundle sourceBundle,
            WeekRunRecord run,
            TeachingProfileV2? profile)
        {
            var renderInput = ConvertToRenderInput(plan, bpItem, sourceBundle, run);
            var tplRecord = _db.GetSubjectTemplateBySubject(bpItem.OriginalSubject, plan.Grade)
                            ?? _db.GetSubjectTemplateBySubject(plan.Subject, plan.Grade);

            if (tplRecord != null && !string.IsNullOrWhiteSpace(tplRecord.DocxPath) && File.Exists(tplRecord.DocxPath))
            {
                try
                {
                    var tplBytes = File.ReadAllBytes(tplRecord.DocxPath);
                    var tplProfile = PreflightService.DeserializeTemplateProfile(tplRecord.AnalyzedJson);
                    if (tplProfile == null || WordTemplateAnalyzer.IsTemplateAnalysisStale(tplProfile, tplBytes).IsStale)
                    {
                        var reanalyzed = WordTemplateAnalyzer.Analyze(tplBytes, new TemplateAnalyzeOptions
                        {
                            TemplateId = tplRecord.Id,
                            Filename = Path.GetFileName(tplRecord.DocxPath)
                        });
                        tplProfile = reanalyzed.ToProfile();
                        _db.UpdateSubjectTemplateAnalysis(tplRecord.Id, JsonSerializer.Serialize(reanalyzed));
                    }

                    return TemplateMappingEngine.RenderLessonPlanUsingTemplate(tplProfile, tplBytes, renderInput);
                }
                catch
                {
                    // Fall back cleanly to built-in standard A4 template if custom template rendering fails.
                }
            }

            return TemplateMappingEngine.RenderLessonPlanUsingTemplate(null, (byte[]?)null, renderInput);
        }

        private static LessonPlanRenderInput ConvertToRenderInput(
            LessonPlanDocument plan,
            BlueprintScheduleItemInput bpItem,
            ResolvedSourceBundle sourceBundle,
            WeekRunRecord run)
        {
            var reqs = new LessonPlanRequirements
            {
                Qualities = plan.Objectives?.Qualities != null ? new List<string>(plan.Objectives.Qualities) : new List<string>()
            };

            if (plan.Objectives?.Competencies != null && plan.Objectives.Competencies.Count > 0)
            {
                foreach (var c in plan.Objectives.Competencies)
                {
                    reqs.Competencies.Add(new LessonPlanCompetency
                    {
                        Id = c.Id,
                        Category = c.Category,
                        Description = c.Description
                    });
                }
            }
            else
            {
                var idx = 1;
                if (plan.Objectives?.SpecificCompetencies != null)
                {
                    foreach (var s in plan.Objectives.SpecificCompetencies)
                    {
                        reqs.Competencies.Add(new LessonPlanCompetency { Id = $"OBJ-{idx++}", Category = "specific", Description = s });
                    }
                }
                if (plan.Objectives?.GeneralCompetencies != null)
                {
                    foreach (var g in plan.Objectives.GeneralCompetencies)
                    {
                        reqs.Competencies.Add(new LessonPlanCompetency { Id = $"OBJ-{idx++}", Category = "general", Description = g });
                    }
                }
            }

            var activities = new List<LessonPlanActivity>();
            if (plan.Activities != null)
            {
                for (var i = 0; i < plan.Activities.Count; i++)
                {
                    var a = plan.Activities[i];
                    if (a == null) continue;
                    activities.Add(new LessonPlanActivity
                    {
                        Id = a.Id,
                        ActivityNumber = i + 1,
                        Name = a.Title,
                        Title = a.Title,
                        Phase = a.Phase,
                        DurationMinutes = a.DurationMinutes,
                        ObjectiveIds = a.ObjectiveIds != null ? new List<string>(a.ObjectiveIds) : new List<string>(),
                        Objectives = a.Objective,
                        TeacherActions = a.TeacherActions,
                        StudentActions = a.StudentActions,
                        Questions = a.Questions != null ? new List<string>(a.Questions) : new List<string>(),
                        ExpectedProducts = a.Product,
                        Assessment = a.Assessment,
                        DifferentiationActions = a.DifferentiationActions,
                        IsAiSupplemented = a.IsAiSupplemented
                    });
                }
            }

            return new LessonPlanRenderInput
            {
                SchemaVersion = plan.SchemaVersion,
                Identity = new LessonPlanIdentity
                {
                    Subject = plan.Subject,
                    Grade = plan.Grade,
                    BookSeriesId = plan.BookSeriesId,
                    LessonTitle = plan.LessonTitle,
                    LessonPart = plan.LessonPart,
                    LessonNumber = bpItem.LessonNumber?.ToString(CultureInfo.InvariantCulture),
                    ClassName = plan.ClassName,
                    SchoolYear = plan.SchoolYear,
                    SchoolName = plan.Metadata?.SchoolName,
                    TeacherName = plan.Metadata?.TeacherName,
                    TotalDurationMinutes = plan.DurationMinutes
                },
                Source = !string.IsNullOrWhiteSpace(sourceBundle.TextbookId)
                    ? new LessonPlanSourceMetadata
                    {
                        TextbookId = sourceBundle.TextbookId,
                        CatalogLessonId = sourceBundle.CatalogLessonId,
                        StartPage = sourceBundle.StartPage,
                        EndPage = sourceBundle.EndPage
                    }
                    : null,
                Requirements = reqs,
                Materials = new LessonPlanMaterials
                {
                    Teacher = plan.Materials?.Teacher != null ? new List<string>(plan.Materials.Teacher) : new List<string>(),
                    Students = plan.Materials?.Students != null ? new List<string>(plan.Materials.Students) : new List<string>()
                },
                Activities = activities,
                AdjustmentsAfterLesson = plan.PostLessonAdjustment,
                Schedule = new ScheduleRenderContext
                {
                    WeekNumber = run.WeekNumber,
                    Date = plan.TeachingDate,
                    DayOfWeek = plan.DayOfWeek,
                    PeriodNumber = plan.SchedulePeriod,
                    LessonPart = plan.LessonPart,
                    LessonNumber = bpItem.LessonNumber?.ToString(CultureInfo.InvariantCulture)
                },
                Options = new LessonPlanRenderOptions
                {
                    WeekNumber = run.WeekNumber,
                    PeriodNumber = plan.SchedulePeriod,
                    Date = plan.TeachingDate,
                    SchoolName = plan.Metadata?.SchoolName,
                    TeacherName = plan.Metadata?.TeacherName
                }
            };
        }

        private static DeterministicGroundingResult VerifyPlanGrounding(LessonPlanDocument plan, LessonEvidencePack evidencePack)
        {
            var sbRaw = new StringBuilder();
            var activitiesInput = new List<LessonActivityInput>();
            if (plan.Activities != null)
            {
                foreach (var act in plan.Activities)
                {
                    if (act == null) continue;
                    sbRaw.AppendLine(act.TeacherActions);
                    sbRaw.AppendLine(act.StudentActions);
                    sbRaw.AppendLine(act.Product);

                    var actInput = new LessonActivityInput
                    {
                        Id = act.Id,
                        Name = act.Title,
                        TeacherActions = act.TeacherActions,
                        StudentActions = act.StudentActions,
                        Questions = act.Questions != null ? new List<string>(act.Questions) : new List<string>(),
                        ExpectedProducts = act.Product,
                        IsAiSupplemented = act.IsAiSupplemented
                    };

                    // When GroundedPages mode is active, attach matching verified reading/exercise references if available
                    if (evidencePack.EvidenceMode == EvidenceSourceMode.GroundedPages && !act.IsAiSupplemented)
                    {
                        var normBody = GroundingVerifier.NormalizeForMatching($"{act.TeacherActions} {act.StudentActions} {act.Product}");
                        foreach (var ex in evidencePack.VerifiedExercises)
                        {
                            var normLabel = GroundingVerifier.NormalizeForMatching(ex.Label);
                            if (!string.IsNullOrEmpty(normLabel) && normBody.IndexOf(normLabel, StringComparison.Ordinal) >= 0)
                            {
                                actInput.SourceReferences.Add(new SourceReferenceInput
                                {
                                    PdfPage = ex.PageNumber,
                                    SourceType = "exercise",
                                    EvidenceId = ex.Id,
                                    Evidence = ex.Label
                                });
                                break;
                            }
                        }

                        if (actInput.SourceReferences.Count == 0 && evidencePack.VerifiedReadings.Count > 0)
                        {
                            var firstReading = evidencePack.VerifiedReadings[0];
                            if (!string.IsNullOrWhiteSpace(firstReading.Text))
                            {
                                var snippet = firstReading.Text.Length > 40 ? firstReading.Text.Substring(0, 40) : firstReading.Text;
                                actInput.SourceReferences.Add(new SourceReferenceInput
                                {
                                    PdfPage = firstReading.PageNumber,
                                    SourceType = "text",
                                    EvidenceId = firstReading.Id,
                                    Evidence = snippet
                                });
                            }
                        }
                    }

                    activitiesInput.Add(actInput);
                }
            }

            var verificationInput = new LessonPlanVerificationInput
            {
                Identity = new LessonIdentityInput
                {
                    Subject = plan.Subject,
                    Grade = plan.Grade,
                    BookSeriesId = plan.BookSeriesId,
                    LessonTitle = plan.LessonTitle
                },
                Activities = activitiesInput,
                RawPlanText = sbRaw.ToString()
            };

            return GroundingVerifier.VerifyDeterministicGrounding(verificationInput, evidencePack, new GroundingVerificationOptions
            {
                CheckProsePageCitations = true,
                CheckIdentityConsistency = true,
                CheckUnsupportedNumbersAndEntities = true,
                StrictUnsupportedEntities = false
            });
        }

        private string WriteBytesAtomicToLessonPlans(string filename, byte[] bytes)
        {
            var finalPath = _storage.GetGeneratedLessonPlanPath(filename);
            if (!TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, finalPath))
            {
                throw new WeekRunException("UNSAFE_PATH", "Đường dẫn tệp giáo án vượt ra ngoài thư mục cho phép.");
            }

            var tempPath = Path.Combine(_storage.Paths.Temp, $"{Guid.NewGuid():N}.docx.tmp");
            File.WriteAllBytes(tempPath, bytes);
            if (File.Exists(finalPath))
            {
                File.Delete(finalPath);
            }
            File.Move(tempPath, finalPath);
            return finalPath;
        }

        private static string BuildLessonPlanDocxFilename(int period, string? subject, string? title, string? part)
        {
            var cleanSub = Regex.Replace(TeacherUtils.SlugifyVietnamese(subject ?? "mon"), "[^a-zA-Z0-9-]", string.Empty);
            if (string.IsNullOrEmpty(cleanSub)) cleanSub = "mon";
            var cleanTitle = Regex.Replace(TeacherUtils.SlugifyVietnamese(title ?? "bai"), "[^a-zA-Z0-9-]", string.Empty);
            if (cleanTitle.Length > 28) cleanTitle = cleanTitle.Substring(0, 28).TrimEnd('-');
            if (string.IsNullOrEmpty(cleanTitle)) cleanTitle = "bai";
            var partStr = !string.IsNullOrWhiteSpace(part)
                ? "_" + Regex.Replace(TeacherUtils.SlugifyVietnamese(part!), "[^a-zA-Z0-9]", string.Empty)
                : string.Empty;
            var shortId = Guid.NewGuid().ToString("N").Substring(0, 8);
            var raw = $"Tiet_{period:00}_{cleanSub}_{cleanTitle}{partStr}_{shortId}.docx";
            return TeacherUtils.SanitizeUploadFilename(raw, new[] { ".docx" });
        }

        private ILessonAiClient? ResolveEffectiveAiClient(WeekRunOptions options)
        {
            if (options.AiClient != null) return options.AiClient;
            if (options.GatewayClient != null) return new GatewayAiClientAdapter(options.GatewayClient);
            return _defaultAiClient;
        }

        private bool HasSavedV2ProfileInDb(string profileId)
        {
            try
            {
                using var conn = OpenDbConnection();
                using var cmd = conn.CreateCommand();
                cmd.CommandText = "SELECT COUNT(*) FROM teaching_profile_versions WHERE profile_id = @pid";
                cmd.Parameters.AddWithValue("@pid", profileId);
                var count = Convert.ToInt64(cmd.ExecuteScalar() ?? 0L);
                return count > 0;
            }
            catch
            {
                return false;
            }
        }

        private void DeleteLessonGroupBlueprintsForRun(string runId)
        {
            using var conn = OpenDbConnection();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = "DELETE FROM lesson_group_blueprints WHERE run_id = @rid";
            cmd.Parameters.AddWithValue("@rid", runId);
            cmd.ExecuteNonQuery();
        }

        private void UpdateGeneratedPlanDocxPath(string planId, string docxPath, string? renderMetadataJson = null)
        {
            using var conn = OpenDbConnection();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = renderMetadataJson != null
                ? "UPDATE generated_lesson_plans SET docx_artifact_path = @dp, docx_render_metadata_json = @dm, updated_at = @u WHERE id = @id"
                : "UPDATE generated_lesson_plans SET docx_artifact_path = @dp, updated_at = @u WHERE id = @id";
            cmd.Parameters.AddWithValue("@dp", docxPath);
            if (renderMetadataJson != null)
            {
                cmd.Parameters.AddWithValue("@dm", renderMetadataJson);
            }
            cmd.Parameters.AddWithValue("@u", DateTime.UtcNow.ToString("O"));
            cmd.Parameters.AddWithValue("@id", planId);
            cmd.ExecuteNonQuery();
        }

        private (GeneratedLessonPlanRecord Plan, string DocxFilename, string DocxPath)? TryFindReusableArtifact(string currentRunItemId, string inputSignature)
        {
            try
            {
                string? planId = null;
                string? docxArtifactId = null;
                string? metadataJson = null;

                using (var conn = OpenDbConnection())
                using (var cmd = conn.CreateCommand())
                {
                    cmd.CommandText = @"
                        SELECT generated_plan_id, docx_artifact_id, metadata_json
                        FROM week_run_items
                        WHERE input_signature = @sig
                          AND id <> @id
                          AND status = 'completed'
                          AND generated_plan_id IS NOT NULL
                          AND docx_artifact_id IS NOT NULL
                        ORDER BY updated_at DESC
                        LIMIT 1";
                    cmd.Parameters.AddWithValue("@sig", inputSignature);
                    cmd.Parameters.AddWithValue("@id", currentRunItemId);
                    using var r = cmd.ExecuteReader();
                    if (r.Read())
                    {
                        planId = r.IsDBNull(0) ? null : r.GetString(0);
                        docxArtifactId = r.IsDBNull(1) ? null : r.GetString(1);
                        metadataJson = r.IsDBNull(2) ? null : r.GetString(2);
                    }
                }

                if (string.IsNullOrWhiteSpace(planId) || string.IsNullOrWhiteSpace(docxArtifactId)) return null;
                var plan = _db.GetGeneratedLessonPlan(planId!);
                if (plan == null) return null;

                var candidatePath = !string.IsNullOrWhiteSpace(plan.DocxArtifactPath)
                    ? plan.DocxArtifactPath!
                    : _storage.GetGeneratedLessonPlanPath(docxArtifactId!);
                if (!File.Exists(candidatePath))
                {
                    var meta = DeserializeItemMetadata(metadataJson);
                    if (!string.IsNullOrWhiteSpace(meta.DocxArtifactPath) && File.Exists(meta.DocxArtifactPath))
                    {
                        candidatePath = meta.DocxArtifactPath!;
                    }
                    else
                    {
                        return null;
                    }
                }

                if (!TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, candidatePath) ||
                    !WeekExporterV2.IsValidOpenXmlDocxFile(candidatePath))
                {
                    return null;
                }

                return (plan, Path.GetFileName(candidatePath), candidatePath);
            }
            catch
            {
                return null;
            }
        }

        private void UpsertTeachingScheduleExport(
            string scheduleId,
            WeekRunExportInfo exportInfo,
            string? scheduleSnapshotHash = null,
            string? manifestJsonOverride = null)
        {
            var now = DateTime.UtcNow.ToString("O");
            var manifestJson = !string.IsNullOrWhiteSpace(manifestJsonOverride)
                ? manifestJsonOverride!
                : JsonSerializer.Serialize(new
                {
                    zipFilename = exportInfo.ZipFilename,
                    completedCount = exportInfo.CompletedCount,
                    skippedCount = exportInfo.SkippedCount,
                    failedCount = exportInfo.FailedCount,
                    isPartial = exportInfo.IsPartial,
                    exportedAt = exportInfo.ExportedAt
                });

            using var conn = OpenDbConnection();
            using var cmd = conn.CreateCommand();
            cmd.CommandText = @"
                INSERT INTO teaching_schedule_exports
                    (id, schedule_id, status, zip_artifact_path, manifest_json, zip_sha256, schedule_snapshot_hash, created_at, updated_at)
                VALUES
                    (@id, @sid, @st, @zp, @mj, @sha, @sh, @c, @u)
                ON CONFLICT(schedule_id) DO UPDATE SET
                    status = excluded.status,
                    zip_artifact_path = excluded.zip_artifact_path,
                    manifest_json = excluded.manifest_json,
                    zip_sha256 = excluded.zip_sha256,
                    schedule_snapshot_hash = excluded.schedule_snapshot_hash,
                    updated_at = excluded.updated_at";
            cmd.Parameters.AddWithValue("@id", Guid.NewGuid().ToString());
            cmd.Parameters.AddWithValue("@sid", scheduleId);
            cmd.Parameters.AddWithValue("@st", exportInfo.IsPartial ? "partial" : "completed");
            cmd.Parameters.AddWithValue("@zp", (object?)exportInfo.ZipArtifactPath ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@mj", manifestJson);
            cmd.Parameters.AddWithValue("@sha", (object?)exportInfo.ZipSha256 ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@sh", (object?)scheduleSnapshotHash ?? DBNull.Value);
            cmd.Parameters.AddWithValue("@c", now);
            cmd.Parameters.AddWithValue("@u", now);
            cmd.ExecuteNonQuery();
        }

        private string? QueryLatestScheduleExportZipPath(string? scheduleId)
        {
            if (string.IsNullOrWhiteSpace(scheduleId)) return null;
            try
            {
                using var conn = OpenDbConnection();
                using var cmd = conn.CreateCommand();
                cmd.CommandText = "SELECT zip_artifact_path FROM teaching_schedule_exports WHERE schedule_id = @sid ORDER BY updated_at DESC LIMIT 1";
                cmd.Parameters.AddWithValue("@sid", scheduleId!);
                var res = cmd.ExecuteScalar();
                return res != null && res != DBNull.Value ? Convert.ToString(res) : null;
            }
            catch
            {
                return null;
            }
        }

        private SqliteConnection OpenDbConnection()
        {
            var csb = new SqliteConnectionStringBuilder
            {
                DataSource = _db.DbPath,
                Mode = SqliteOpenMode.ReadWrite,
                Pooling = false,
                DefaultTimeout = 5
            };
            var conn = new SqliteConnection(csb.ToString());
            conn.Open();
            return conn;
        }

        private void MarkRunCancelledInDb(string runId, string reason)
        {
            var items = _db.GetWeekRunItems(runId);
            foreach (var it in items)
            {
                if (!string.Equals(it.Status, WeekRunItemStatuses.Completed, StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(it.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(it.Status, WeekRunItemStatuses.Failed, StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(it.Status, WeekRunItemStatuses.Cancelled, StringComparison.OrdinalIgnoreCase))
                {
                    _db.UpdateWeekRunItem(it.Id, status: WeekRunItemStatuses.Cancelled, blockedReason: reason);
                }
            }

            var run = _db.GetWeekRun(runId);
            var prog = ParseProgress(run?.ProgressJson);
            prog.Status = WeekRunStatuses.Cancelled;
            prog.Stage = WeekRunStages.Cancelled;

            _db.UpdateWeekRun(
                runId,
                status: WeekRunStatuses.Cancelled,
                stage: WeekRunStages.Cancelled,
                progressJson: JsonSerializer.Serialize(prog),
                errorJson: JsonSerializer.Serialize(new { message = reason }));
        }

        private WeekRunDetailDto BuildRunDetail(WeekRunRecord run, bool isExisting)
        {
            var items = _db.GetWeekRunItems(run.Id);
            var blueprints = _db.GetLessonGroupBlueprints(run.Id);
            var decisions = _db.GetGenerationDecisions(run.Id);
            var diag = ParseDiagnostics(run.DiagnosticsJson);
            var progress = ParseProgress(run.ProgressJson);
            progress.Status = run.Status;
            if (!string.IsNullOrWhiteSpace(run.Stage)) progress.Stage = run.Stage!;

            var exportZipPath = diag.Export?.ZipArtifactPath ?? QueryLatestScheduleExportZipPath(run.ScheduleId);
            var exportDownloadUrl = !string.IsNullOrWhiteSpace(exportZipPath)
                ? (diag.Export?.ExportDownloadUrl ?? $"/api/teacher/v2/week-runs/{run.Id}/export/download")
                : null;

            List<WeekRunEvent> eventsCopy;
            if (_runEvents.TryGetValue(run.Id, out var evList))
            {
                lock (evList)
                {
                    eventsCopy = new List<WeekRunEvent>(evList);
                }
            }
            else
            {
                eventsCopy = new List<WeekRunEvent>();
            }

            return new WeekRunDetailDto
            {
                Success = true,
                Run = run,
                Revision = diag.Revision > 0 ? diag.Revision : 1,
                IsExisting = isExisting,
                Preflight = diag.Preflight,
                Items = items,
                Blueprints = blueprints,
                Decisions = decisions,
                Progress = progress,
                Events = eventsCopy,
                ExportZipPath = exportZipPath,
                ExportDownloadUrl = exportDownloadUrl
            };
        }

        private void EmitEvent(string runId, WeekRunEvent evt, Action<WeekRunEvent>? onProgress)
        {
            if (string.IsNullOrWhiteSpace(evt.RunId)) evt.RunId = runId;
            if (string.IsNullOrWhiteSpace(evt.Timestamp)) evt.Timestamp = DateTime.UtcNow.ToString("O");

            var list = _runEvents.GetOrAdd(runId, _ => new List<WeekRunEvent>());
            lock (list)
            {
                list.Add(evt);
            }

            try { onProgress?.Invoke(evt); } catch { }
            try { ProgressPublished?.Invoke(evt); } catch { }
        }

        private static TeachingProfileV2? ApplyDecisionToProfile(
            TeachingProfileV2? profile,
            WeekRunDecisionInput dec,
            IReadOnlyList<BookSeriesRecord> bookSeriesList)
        {
            var act = (dec.Action ?? dec.DecisionType ?? dec.Decision ?? string.Empty).Trim().ToLowerInvariant();
            var issueLower = (dec.IssueId ?? string.Empty).Trim().ToLowerInvariant();
            var isProfileLevelContinue = string.IsNullOrWhiteSpace(dec.ItemId) &&
                                         (act == "continue_without_source" ||
                                          issueLower == "profile_null" ||
                                          issueLower.StartsWith("profile_grade_not_configured", StringComparison.Ordinal) ||
                                          issueLower.StartsWith("profile_book_series_missing", StringComparison.Ordinal));

            var touchesProfile =
                isProfileLevelContinue ||
                dec.Grade.HasValue ||
                !string.IsNullOrWhiteSpace(dec.BookSeriesId) ||
                !string.IsNullOrWhiteSpace(dec.LibraryPolicy) ||
                !string.IsNullOrWhiteSpace(dec.ClassName) ||
                act == "set_grade" ||
                act == "set_grade_and_series" ||
                act == "confirm_book_series" ||
                act == "set_book_series" ||
                act == "set_library_policy";

            if (!touchesProfile) return profile;

            profile ??= new TeachingProfileV2();

            if (dec.Grade.HasValue && dec.Grade.Value >= 1 && dec.Grade.Value <= 5)
            {
                profile.Grade = dec.Grade.Value;
            }
            else if (isProfileLevelContinue || act == "set_grade" || act == "set_grade_and_series")
            {
                if (!profile.Grade.HasValue || profile.Grade.Value < 1 || profile.Grade.Value > 5)
                {
                    profile.Grade = 3;
                }
            }

            if (!string.IsNullOrWhiteSpace(dec.ClassName))
            {
                profile.ClassName = dec.ClassName!.Trim();
            }

            if (!string.IsNullOrWhiteSpace(dec.LibraryPolicy))
            {
                profile.LibraryPolicy = dec.LibraryPolicy!.Trim();
                profile.SpecialLessonRules ??= new SpecialLessonRules();
                profile.SpecialLessonRules.LibraryPolicy = profile.LibraryPolicy;
            }

            var requestedSeries = dec.BookSeriesId;
            if (string.IsNullOrWhiteSpace(requestedSeries) &&
                (isProfileLevelContinue || act == "confirm_book_series" || act == "set_book_series" || act == "set_grade_and_series"))
            {
                requestedSeries = !string.IsNullOrWhiteSpace(profile.DefaultBookSeriesId)
                    ? profile.DefaultBookSeriesId
                    : "ket-noi-tri-thuc";
            }

            if (!string.IsNullOrWhiteSpace(requestedSeries))
            {
                var resolvedSeries = PreflightService.ResolveBookSeriesId(requestedSeries, bookSeriesList) ?? requestedSeries!.Trim();
                var vol = dec.Volume ?? (profile.TextbookVolume > 0 ? profile.TextbookVolume : 1);
                profile.SubjectBooks ??= new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase);

                var targetSubject = !string.IsNullOrWhiteSpace(dec.Subject)
                    ? dec.Subject
                    : ExtractSubjectFromProfileIssueId(dec.IssueId);

                if (!string.IsNullOrWhiteSpace(targetSubject) && !dec.ApplyToAllSubjects)
                {
                    var normSubj = TeacherUtils.NormalizeSubjectName(targetSubject);
                    var key = !string.IsNullOrWhiteSpace(normSubj) ? normSubj : targetSubject!.Trim();
                    var mapping = new SubjectBookMapping { Series = resolvedSeries, Volume = vol };
                    profile.SubjectBooks[key] = mapping;

                    if (string.Equals(key, "Tự nhiên và Xã hội", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["TNXH"] = mapping;
                    else if (string.Equals(key, "TNXH", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["Tự nhiên và Xã hội"] = mapping;
                    else if (string.Equals(key, "Hoạt động trải nghiệm", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["HĐTN"] = mapping;
                    else if (string.Equals(key, "HĐTN", StringComparison.OrdinalIgnoreCase))
                        profile.SubjectBooks["Hoạt động trải nghiệm"] = mapping;
                }
                else
                {
                    profile.DefaultBookSeriesId = resolvedSeries;
                    foreach (var subj in TeachingProfileService.DefaultBookSubjects)
                    {
                        if (!profile.SubjectBooks.TryGetValue(subj, out var cur) || string.IsNullOrWhiteSpace(cur?.Series))
                        {
                            profile.SubjectBooks[subj] = new SubjectBookMapping { Series = resolvedSeries, Volume = vol };
                        }
                    }
                }
            }

            return profile;
        }

        private static string? ExtractSubjectFromProfileIssueId(string? issueId)
        {
            if (string.IsNullOrWhiteSpace(issueId)) return null;
            const string prefix = "profile_book_series_missing_";
            var idx = issueId!.IndexOf(prefix, StringComparison.OrdinalIgnoreCase);
            if (idx < 0) return null;
            var slug = issueId.Substring(idx + prefix.Length).Trim().ToLowerInvariant();
            return slug switch
            {
                "tieng-viet" => "Tiếng Việt",
                "toan" => "Toán",
                "tu-nhien-va-xa-hoi" or "tnxh" => "Tự nhiên và Xã hội",
                "dao-duc" => "Đạo đức",
                "cong-nghe" => "Công nghệ",
                "hoat-dong-trai-nghiem" or "hdtn" => "Hoạt động trải nghiệm",
                _ => null
            };
        }

        private void ApplyDecisionToRunItems(string runId, WeekRunDecisionInput dec)
        {
            var act = (dec.Action ?? dec.DecisionType ?? dec.Decision ?? string.Empty).Trim().ToLowerInvariant();
            var items = _db.GetWeekRunItems(runId);
            foreach (var ri in items)
            {
                var matchesItem =
                    (!string.IsNullOrWhiteSpace(dec.ItemId) &&
                     (string.Equals(ri.Id, dec.ItemId, StringComparison.OrdinalIgnoreCase) ||
                      string.Equals(ri.ScheduleItemId, dec.ItemId, StringComparison.OrdinalIgnoreCase))) ||
                    (!string.IsNullOrWhiteSpace(dec.IssueId) &&
                     (dec.IssueId.IndexOf(ri.Id, StringComparison.OrdinalIgnoreCase) >= 0 ||
                      (!string.IsNullOrWhiteSpace(ri.ScheduleItemId) && dec.IssueId.IndexOf(ri.ScheduleItemId!, StringComparison.OrdinalIgnoreCase) >= 0)));

                if (!matchesItem) continue;

                if (act == "skip")
                {
                    if (!string.IsNullOrWhiteSpace(ri.ScheduleItemId))
                    {
                        _db.UpdateScheduleItemFields(ri.ScheduleItemId!, shouldGenerate: 0);
                    }
                    _db.UpdateWeekRunItem(
                        ri.Id,
                        status: WeekRunItemStatuses.Skipped,
                        blockedReason: !string.IsNullOrWhiteSpace(dec.Reason) ? dec.Reason : "Giáo viên chọn bỏ qua");
                    continue;
                }

                if (!string.IsNullOrWhiteSpace(dec.SelectedLessonId) && !string.IsNullOrWhiteSpace(ri.ScheduleItemId))
                {
                    _db.UpdateScheduleItemMatch(
                        ri.ScheduleItemId!,
                        dec.SelectedLessonId,
                        confidence: 1.0,
                        method: "manual_confirmed",
                        candidatesJson: null,
                        status: "confirmed");
                }
                else if ((act == "continue_without_source" ||
                          string.Equals(dec.SourceMode, "manual_only", StringComparison.OrdinalIgnoreCase) ||
                          string.Equals(dec.SourceMode, "missing_source", StringComparison.OrdinalIgnoreCase)) &&
                         !string.IsNullOrWhiteSpace(ri.ScheduleItemId))
                {
                    _db.UpdateScheduleItemMatch(
                        ri.ScheduleItemId!,
                        matchedLessonId: null,
                        confidence: 1.0,
                        method: "manual_confirmed",
                        candidatesJson: null,
                        status: "confirmed");
                }

                if (string.Equals(ri.Status, WeekRunItemStatuses.AwaitingDecisions, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(ri.Status, WeekRunItemStatuses.Failed, StringComparison.OrdinalIgnoreCase))
                {
                    _db.UpdateWeekRunItem(ri.Id, status: WeekRunItemStatuses.Pending, blockedReason: string.Empty);
                }
            }
        }

        private static TeachingProfileV2 ApplySafeDefaultsToProfile(TeachingProfileV2? profile, TeachingScheduleRecord? schedule)
        {
            var p = profile ?? new TeachingProfileV2();
            if (!p.Grade.HasValue || p.Grade.Value < 1 || p.Grade.Value > 5)
            {
                p.Grade = 3;
            }
            if (string.IsNullOrWhiteSpace(p.DefaultBookSeriesId))
            {
                p.DefaultBookSeriesId = "ket-noi-tri-thuc";
            }
            p.SubjectBooks ??= new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase);
            foreach (var subj in TeachingProfileService.DefaultBookSubjects)
            {
                if (!p.SubjectBooks.TryGetValue(subj, out var m) || string.IsNullOrWhiteSpace(m?.Series))
                {
                    p.SubjectBooks[subj] = new SubjectBookMapping { Series = p.DefaultBookSeriesId, Volume = p.TextbookVolume > 0 ? p.TextbookVolume : 1 };
                }
            }
            if (string.IsNullOrWhiteSpace(p.LibraryPolicy))
            {
                p.LibraryPolicy = "library_activity";
            }
            return TeachingProfileService.CreateTeachingProfileV2(p);
        }

        private bool HasValidDocxArtifact(WeekRunItemRecord item)
        {
            var path = ResolveExistingDocxPath(item);
            if (string.IsNullOrWhiteSpace(path) ||
                !TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, path) ||
                !WeekExporterV2.IsValidOpenXmlDocxFile(path))
            {
                return false;
            }

            if (!string.IsNullOrWhiteSpace(item.GeneratedPlanId))
            {
                var glp = _db.GetGeneratedLessonPlan(item.GeneratedPlanId!);
                if (glp != null)
                {
                    var tpl = _db.GetSubjectTemplateBySubject(item.OriginalSubject ?? glp.Subject, glp.Grade)
                              ?? _db.GetSubjectTemplateBySubject(glp.Subject, glp.Grade);
                    return WeekExporterV2.IsDocxArtifactFresh(glp, _storage, tpl);
                }
            }

            return true;
        }

        private string? ResolveExistingDocxPath(WeekRunItemRecord item)
        {
            if (!string.IsNullOrWhiteSpace(item.DocxArtifactId))
            {
                var p = _storage.GetGeneratedLessonPlanPath(item.DocxArtifactId!);
                if (File.Exists(p)) return p;
            }

            var meta = DeserializeItemMetadata(item.MetadataJson);
            if (!string.IsNullOrWhiteSpace(meta.DocxArtifactPath) && File.Exists(meta.DocxArtifactPath))
            {
                return meta.DocxArtifactPath;
            }

            if (!string.IsNullOrWhiteSpace(item.GeneratedPlanId))
            {
                var glp = _db.GetGeneratedLessonPlan(item.GeneratedPlanId!);
                if (glp != null && !string.IsNullOrWhiteSpace(glp.DocxArtifactPath) && File.Exists(glp.DocxArtifactPath))
                {
                    return glp.DocxArtifactPath;
                }
            }

            return null;
        }

        private PreviousPartContext? BuildPreviousContextFromSavedPlan(WeekRunItemRecord item)
        {
            if (string.IsNullOrWhiteSpace(item.GeneratedPlanId)) return null;
            var glp = _db.GetGeneratedLessonPlan(item.GeneratedPlanId!);
            if (glp == null || string.IsNullOrWhiteSpace(glp.PlanJson)) return null;
            return BuildPreviousContextFromSavedPlanJson(item, glp.PlanJson);
        }

        private static PreviousPartContext? BuildPreviousContextFromSavedPlanJson(WeekRunItemRecord item, string planJson)
        {
            try
            {
                var doc = JsonSerializer.Deserialize<LessonPlanDocument>(planJson, JsonOptions);
                if (doc == null) return null;
                return BuildPreviousContextFromPlan(item, ParseDependencyNode(item.LessonBlueprintJson), doc);
            }
            catch
            {
                return null;
            }
        }

        private static PreviousPartContext BuildPreviousContextFromPlan(
            WeekRunItemRecord item,
            LessonDependencyNode? node,
            LessonPlanDocument plan)
        {
            var partLabel = !string.IsNullOrWhiteSpace(item.LessonPart)
                ? item.LessonPart!
                : (!string.IsNullOrWhiteSpace(node?.PartKey) ? node!.PartKey : "T1");
            var actTitles = plan.Activities != null
                ? plan.Activities.Select(a => a.Title).Where(t => !string.IsNullOrWhiteSpace(t)).ToList()
                : new List<string>();
            var corpus = plan.Activities != null
                ? string.Join(" ", plan.Activities.Select(a => $"{a.Title} {a.TeacherActions} {a.StudentActions}"))
                : string.Empty;

            return new PreviousPartContext
            {
                LessonPart = partLabel,
                Title = !string.IsNullOrWhiteSpace(item.LessonTitle) ? item.LessonTitle! : plan.LessonTitle,
                Summary = $"Các hoạt động đã dạy ở {partLabel}: {string.Join(", ", actTitles)}",
                ActivityTitles = actTitles,
                ActivityBodyCorpus = corpus
            };
        }

        private static List<PreviousPartContext> CollectPreviousContexts(
            string? groupKey,
            LessonDependencyNode node,
            Dictionary<string, List<PreviousPartContext>> previousByGroup,
            Dictionary<string, PreviousPartContext> summaryByItemId)
        {
            var list = new List<PreviousPartContext>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (!string.IsNullOrWhiteSpace(groupKey) && previousByGroup.TryGetValue(groupKey!, out var grpList))
            {
                foreach (var ctx in grpList)
                {
                    var sig = $"{ctx.LessonPart}|{ctx.Title}";
                    if (seen.Add(sig)) list.Add(ctx);
                }
            }

            if (node.DependsOn != null)
            {
                foreach (var depId in node.DependsOn)
                {
                    if (summaryByItemId.TryGetValue(depId, out var depCtx))
                    {
                        var sig = $"{depCtx.LessonPart}|{depCtx.Title}";
                        if (seen.Add(sig)) list.Add(depCtx);
                    }
                }
            }

            return list;
        }

        private static BlueprintScheduleItemInput ToBlueprintInput(WeekRunItemRecord ri)
        {
            var meta = DeserializeItemMetadata(ri.MetadataJson);
            var isSkipped = string.Equals(ri.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase);

            return new BlueprintScheduleItemInput
            {
                Id = ri.Id,
                ScheduleItemId = ri.ScheduleItemId,
                TeachingDate = ri.TeachingDate,
                DayOfWeek = ri.DayOfWeek,
                SchedulePeriod = ri.SchedulePeriod ?? 1,
                OriginalSubject = ri.OriginalSubject ?? ri.CanonicalSubject ?? string.Empty,
                CanonicalSubject = ri.CanonicalSubject ?? ri.OriginalSubject ?? string.Empty,
                OriginalLessonTitle = meta.OriginalLessonTitle ?? ri.LessonTitle ?? string.Empty,
                NormalizedLessonTitle = ri.LessonTitle ?? meta.OriginalLessonTitle ?? string.Empty,
                LessonNumber = meta.LessonNumber,
                LessonPart = ri.LessonPart,
                LessonType = ri.LessonType,
                ComponentType = meta.ComponentType,
                Tags = meta.Tags ?? new List<string>(),
                RawAdjustment = meta.RawAdjustment,
                ParsedAdjustments = meta.ParsedAdjustments,
                GenerationPolicy = isSkipped ? "SKIP_SPECIALIST" : (string.IsNullOrWhiteSpace(meta.GenerationPolicy) ? "GENERATE" : meta.GenerationPolicy),
                SourcePolicy = isSkipped ? "none" : (string.IsNullOrWhiteSpace(meta.SourcePolicy) ? "textbook" : meta.SourcePolicy!),
                IsSpecialist = isSkipped
            };
        }

        private static TeachingScheduleItemRecord BuildSyntheticScheduleItemFromRunItem(WeekRunItemRecord ri)
        {
            var meta = DeserializeItemMetadata(ri.MetadataJson);
            var isSkipped = string.Equals(ri.Status, WeekRunItemStatuses.Skipped, StringComparison.OrdinalIgnoreCase);

            return new TeachingScheduleItemRecord
            {
                Id = ri.ScheduleItemId ?? ri.Id,
                Date = ri.TeachingDate,
                DayOfWeek = ri.DayOfWeek,
                PeriodNumber = ri.SchedulePeriod,
                Subject = ri.OriginalSubject ?? ri.CanonicalSubject ?? string.Empty,
                LessonTitle = ri.LessonTitle ?? string.Empty,
                LessonPart = ri.LessonPart,
                Adjustment = meta.RawAdjustment,
                TeacherType = isSkipped ? "specialist" : "homeroom",
                ShouldGenerate = isSkipped ? 0 : 1,
                ParseNotes = meta.ParseNotes
            };
        }

        private static string BuildInspectionHtml(WeekRunRecord run, IReadOnlyList<WeekRunItemRecord> items, TeachingProfileV2? profile)
        {
            return WeekExporterV2.BuildInspectionReportHtml(run, items, profile);
        }

        private static string GetDaySlug(string? dayOfWeek)
        {
            if (string.IsNullOrWhiteSpace(dayOfWeek)) return "Ngay";
            var lower = dayOfWeek!.ToLowerInvariant();
            if (lower.IndexOf("hai", StringComparison.Ordinal) >= 0) return "ThuHai";
            if (lower.IndexOf("ba", StringComparison.Ordinal) >= 0) return "ThuBa";
            if (lower.IndexOf("tư", StringComparison.Ordinal) >= 0 || lower.IndexOf("tu", StringComparison.Ordinal) >= 0) return "ThuTu";
            if (lower.IndexOf("năm", StringComparison.Ordinal) >= 0 || lower.IndexOf("nam", StringComparison.Ordinal) >= 0) return "ThuNam";
            if (lower.IndexOf("sáu", StringComparison.Ordinal) >= 0 || lower.IndexOf("sau", StringComparison.Ordinal) >= 0) return "ThuSau";
            if (lower.IndexOf("bảy", StringComparison.Ordinal) >= 0 || lower.IndexOf("bay", StringComparison.Ordinal) >= 0) return "ThuBay";
            if (lower.IndexOf("chủ nhật", StringComparison.Ordinal) >= 0 || lower.IndexOf("chu nhat", StringComparison.Ordinal) >= 0) return "ChuNhat";
            var slug = Regex.Replace(TeacherUtils.SlugifyVietnamese(dayOfWeek), "[^a-zA-Z0-9]", string.Empty);
            return string.IsNullOrEmpty(slug) ? "Ngay" : slug;
        }

        private static ParsedAdjustmentInfo? ToBlueprintAdjustment(ParsedAdjustment? adj)
        {
            if (adj == null || string.IsNullOrWhiteSpace(adj.Type)) return null;
            return new ParsedAdjustmentInfo
            {
                Type = adj.Type,
                Topic = adj.Topic,
                IntegrationPart = adj.IntegrationPart,
                Province = adj.Province,
                SourceRequired = adj.SourceRequired
            };
        }

        private static bool IsFailedOrCancelled(string? status)
        {
            return string.Equals(status, WeekRunStatuses.Failed, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, WeekRunStatuses.Cancelled, StringComparison.OrdinalIgnoreCase);
        }

        private static bool IsTerminalSuccessOrCancelled(string? status)
        {
            return string.Equals(status, WeekRunStatuses.Completed, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, WeekRunStatuses.Partial, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, WeekRunStatuses.Cancelled, StringComparison.OrdinalIgnoreCase);
        }

        private static TeachingProfileV2? DeserializeProfile(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try { return JsonSerializer.Deserialize<TeachingProfileV2>(json!, JsonOptions); }
            catch { return null; }
        }

        private static WeekRunDiagnosticsState ParseDiagnostics(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return new WeekRunDiagnosticsState();
            try { return JsonSerializer.Deserialize<WeekRunDiagnosticsState>(json!, JsonOptions) ?? new WeekRunDiagnosticsState(); }
            catch { return new WeekRunDiagnosticsState(); }
        }

        private static WeekRunProgressDto ParseProgress(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return new WeekRunProgressDto();
            try { return JsonSerializer.Deserialize<WeekRunProgressDto>(json!, JsonOptions) ?? new WeekRunProgressDto(); }
            catch { return new WeekRunProgressDto(); }
        }

        private static WeekRunItemMetadata DeserializeItemMetadata(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return new WeekRunItemMetadata();
            try { return JsonSerializer.Deserialize<WeekRunItemMetadata>(json!, JsonOptions) ?? new WeekRunItemMetadata(); }
            catch { return new WeekRunItemMetadata(); }
        }

        private static ResolvedSourceBundle DeserializeSourceBundle(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return new ResolvedSourceBundle();
            try { return JsonSerializer.Deserialize<ResolvedSourceBundle>(json!, JsonOptions) ?? new ResolvedSourceBundle(); }
            catch { return new ResolvedSourceBundle(); }
        }

        private static LessonDependencyNode? ParseDependencyNode(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try { return JsonSerializer.Deserialize<LessonDependencyNode>(json!, JsonOptions); }
            catch { return null; }
        }

        private static DateTime ParseDateKey(string? teachingDate)
        {
            if (string.IsNullOrWhiteSpace(teachingDate)) return DateTime.MaxValue;
            if (DateTime.TryParseExact(teachingDate!.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
            {
                return parsed.Date;
            }
            return DateTime.MaxValue;
        }

        private static int ParseDayRank(string? dayOfWeek)
        {
            if (string.IsNullOrWhiteSpace(dayOfWeek)) return 99;
            var norm = TeacherUtils.RemoveVietnameseDiacritics(dayOfWeek).ToLowerInvariant().Trim();
            if (norm.IndexOf("hai", StringComparison.Ordinal) >= 0) return 2;
            if (norm.IndexOf("ba", StringComparison.Ordinal) >= 0) return 3;
            if (norm.IndexOf("tu", StringComparison.Ordinal) >= 0) return 4;
            if (norm.IndexOf("nam", StringComparison.Ordinal) >= 0) return 5;
            if (norm.IndexOf("sau", StringComparison.Ordinal) >= 0) return 6;
            if (norm.IndexOf("bay", StringComparison.Ordinal) >= 0) return 7;
            if (norm.IndexOf("chu nhat", StringComparison.Ordinal) >= 0) return 8;
            return 99;
        }
    }
}
