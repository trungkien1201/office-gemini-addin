using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace AiOffice.Tests.Teacher;

public sealed class TeacherBridgeTests : IDisposable
{
    private readonly string _sandboxDir;
    private readonly TeacherStorage _storage;
    private readonly TeacherDbContext _db;
    private readonly SharedConfigService _configService;
    private readonly AiGatewayClient _gatewayClient;

    public TeacherBridgeTests()
    {
        _sandboxDir = Path.Combine(Path.GetTempPath(), "AiOfficeTeacherBridgeTest_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_sandboxDir);
        _storage = new TeacherStorage(Path.Combine(_sandboxDir, "teacher_storage"));
        _db = new TeacherDbContext(_storage.Paths.DbFile, _storage);
        _configService = new SharedConfigService(Path.Combine(_sandboxDir, "config"));
        _gatewayClient = new AiGatewayClient();
    }

    public void Dispose()
    {
        _gatewayClient.Dispose();
        _db.Dispose();
        try
        {
            if (Directory.Exists(_sandboxDir))
            {
                Directory.Delete(_sandboxDir, recursive: true);
            }
        }
        catch
        {
            // Ignore temp cleanup locks
        }
    }

    private sealed class StubWordInsertHost : IWordHostAdapter
    {
        public readonly List<WordInsertDocxSectionRequest> CapturedSections = new List<WordInsertDocxSectionRequest>();

        public Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default)
        {
            CapturedSections.Add(request);
            return Task.FromResult(new HostActionResult
            {
                Success = true,
                Host = "word",
                Action = "word_insert_docx_section",
                Message = "OK"
            });
        }

        public Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default) => Task.FromResult(new WordWorkspaceScanResult { Success = true });
        public Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default) => Task.FromResult(new WordInspectResult { Success = true });
        public Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default) => Task.FromResult(new WordInspectResult { Success = true });
        public Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceExactMatchAsync(string f, string r, int o = 0, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertImageAsync(string b, string? a = null, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertTableAsync(List<string> h, List<List<string>> r, string? t = null, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertProcessDiagramAsync(string? t, List<ProcessDiagramStep> s, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<WordLayoutAuditResult> AuditWordLayoutAsync(string f = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string f = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? o, string f = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordInspectAuditResult { IsClean = true });
        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetPageOrRange = null, CancellationToken ct = default) =>
            Task.FromResult(new VisualPreviewResult { Success = true, Host = "word", MimeType = "image/png", Base64Image = "AAEC", WidthPx = 100, HeightPx = 100 });
        public Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_mail_merge" });
    }

    [Fact]
    public async Task Bridge_HandlesWordInsertDocxSection_AndOpenTeacherWindow()
    {
        var fakeWord = new StubWordInsertHost();
        var windowOpened = false;
        using var dispatcher = new WebViewBridgeDispatcher(
            _configService,
            _gatewayClient,
            hostContext: null,
            wordAdapter: fakeWord,
            excelAdapter: null,
            eventPublisher: null,
            openExternalUrl: null,
            teacherHandler: new TeacherBridgeHandler(_configService, _gatewayClient, null, _db, _storage),
            openTeacherWindow: () => windowOpened = true);

        var insertReq = JsonSerializer.Serialize(new
        {
            id = "req_1",
            action = "word_insert_docx_section",
            payload = new
            {
                base64 = Convert.ToBase64String(new byte[] { 0x50, 0x4B, 0x03, 0x04 }),
                insertLocation = "End",
                addPageBreak = true,
                dividerType = "day",
                dayHeader = "THỨ HAI - 07/09/2026"
            }
        });
        var insertRespJson = await dispatcher.DispatchJsonAsync(insertReq);
        using var insertDoc = JsonDocument.Parse(insertRespJson);
        Assert.True(insertDoc.RootElement.GetProperty("ok").GetBoolean());
        Assert.Single(fakeWord.CapturedSections);
        Assert.Equal("THỨ HAI - 07/09/2026", fakeWord.CapturedSections[0].DayHeader);
        Assert.True(fakeWord.CapturedSections[0].AddPageBreak);

        var openRespJson = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new { id = "req_2", action = "open_teacher_window", payload = new { } }));
        using var openDoc = JsonDocument.Parse(openRespJson);
        Assert.True(openDoc.RootElement.GetProperty("ok").GetBoolean());
        Assert.True(openDoc.RootElement.GetProperty("data").GetProperty("opened").GetBoolean());
        Assert.True(windowOpened);
    }

    [Fact]
    public async Task TeacherBridge_EndToEndHttpRpc_HandlesProfileTemplatesScheduleWeekRunAndZipDownload()
    {
        var events = new ConcurrentQueue<(string EventName, object Data)>();
        var seq = 0;
        var mockAi = new DelegateLessonAiClient((prompt, _, _, _) =>
        {
            var idx = Interlocked.Increment(ref seq);
            var json = BuildUniqueMockPlan(idx);
            return Task.FromResult(json);
        });

        using var handler = new TeacherBridgeHandler(
            _configService,
            _gatewayClient,
            (evName, payload) => events.Enqueue((evName, payload)),
            _db,
            _storage,
            mockAi);

        using var dispatcher = new WebViewBridgeDispatcher(
            _configService,
            _gatewayClient,
            teacherHandler: handler);

        // 1. Overview & Book Series
        var overview = await CallTeacherRouteAsync(dispatcher, "GET", "/api/teacher/overview");
        Assert.Equal(200, overview.GetProperty("statusCode").GetInt32());
        Assert.True(overview.GetProperty("data").GetProperty("success").GetBoolean());

        // 2. Save V2 Profile
        var profileSave = await CallTeacherRouteAsync(dispatcher, "PUT", "/api/teacher/v2/teaching-profile", new
        {
            grade = 3,
            className = "3A1",
            teacherName = "Cô Thu Trang",
            schoolName = "Tiểu học Sao Mai",
            defaultBookSeriesId = "ket-noi-tri-thuc"
        });
        Assert.Equal(200, profileSave.GetProperty("statusCode").GetInt32());
        Assert.True(profileSave.GetProperty("data").GetProperty("validation").GetProperty("ready").GetBoolean());

        // 3. Reject invalid template signature, accept valid DOCX template
        var badTpl = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/subject-templates", new
        {
            subject = "Toán",
            filename = "fake.docx",
            base64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("not a zip"))
        });
        Assert.Equal(400, badTpl.GetProperty("statusCode").GetInt32());
        Assert.Equal("INVALID_FILE_SIGNATURE", badTpl.GetProperty("data").GetProperty("code").GetString());

        var validTpl = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/subject-templates", new
        {
            subject = "Tiếng Việt",
            gradeScope = "3",
            filename = "mau_tv.docx",
            base64 = Convert.ToBase64String(CreateMinimalTemplateDocx())
        });
        Assert.Equal(201, validTpl.GetProperty("statusCode").GetInt32());
        var tplId = validTpl.GetProperty("data").GetProperty("template").GetProperty("id").GetString();
        Assert.False(string.IsNullOrWhiteSpace(tplId));

        // 4. Upload and parse real KE_HOACH_DAY_HOC_TUAN_1.docx
        var fixtureBytes = File.ReadAllBytes(LocateRepoPath(Path.Combine("test", "fixtures", "lesson-plan", "KE_HOACH_DAY_HOC_TUAN_1.docx")));
        var uploadedSchedule = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/schedules", new
        {
            filename = "KE_HOACH_DAY_HOC_TUAN_1.docx",
            base64 = Convert.ToBase64String(fixtureBytes)
        });
        Assert.Equal(201, uploadedSchedule.GetProperty("statusCode").GetInt32());
        var scheduleId = uploadedSchedule.GetProperty("data").GetProperty("scheduleId").GetString()!;

        var parsedResp = await CallTeacherRouteAsync(dispatcher, "POST", $"/api/teacher/schedules/{scheduleId}/parse", new { });
        Assert.Equal(200, parsedResp.GetProperty("statusCode").GetInt32());
        Assert.Equal(32, parsedResp.GetProperty("data").GetProperty("parseResult").GetProperty("totalItems").GetInt32());

        // 5. Run WeekRun V2 synchronously through all 6 stages
        var runStart = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/v2/week-runs", new
        {
            filename = "KE_HOACH_DAY_HOC_TUAN_1.docx",
            base64 = Convert.ToBase64String(fixtureBytes),
            waitForCompletion = true,
            idempotencyKey = "bridge-e2e-week1"
        });
        Assert.Equal(201, runStart.GetProperty("statusCode").GetInt32());
        var runData = runStart.GetProperty("data");
        var runId = runData.GetProperty("run").GetProperty("id").GetString()!;
        Assert.Equal("completed", runData.GetProperty("run").GetProperty("status").GetString());
        Assert.Equal(32, runData.GetProperty("items").GetArrayLength());

        Assert.Contains(events, e => e.EventName == "teacher_week_run_event");

        var firstCompletedItemId = runData.GetProperty("items").EnumerateArray()
            .First(x => x.GetProperty("status").GetString() == "completed")
            .GetProperty("id").GetString()!;

        // 6. Export item DOCX base64 + week ZIP binary download
        var itemDocxResp = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/v2/week-runs/{runId}/items/{firstCompletedItemId}/docx-base64");
        Assert.Equal(200, itemDocxResp.GetProperty("statusCode").GetInt32());
        var itemDocxBytes = Convert.FromBase64String(itemDocxResp.GetProperty("data").GetProperty("base64").GetString()!);
        Assert.True(TeacherUtils.ValidateFileSignature(itemDocxBytes, "docx"));

        var zipDownload = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/v2/week-runs/{runId}/export/download");
        Assert.Equal(200, zipDownload.GetProperty("statusCode").GetInt32());
        Assert.True(zipDownload.GetProperty("isBase64").GetBoolean());
        var zipBytes = Convert.FromBase64String(zipDownload.GetProperty("bodyBase64").GetString()!);
        using var zipMs = new MemoryStream(zipBytes);
        using var zipArc = new ZipArchive(zipMs, ZipArchiveMode.Read);
        Assert.Equal(24, zipArc.Entries.Count(e => e.FullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)));
        Assert.Contains(zipArc.Entries, e => string.Equals(e.FullName, "MANIFEST.json", StringComparison.Ordinal));
        Assert.Contains(zipArc.Entries, e => e.FullName.EndsWith("Tong_hop_tuan_01.docx", StringComparison.OrdinalIgnoreCase));

        // 7. Skipped specialist item returns valid 2-line Specialist Header DOCX
        var firstSkippedItemId = runData.GetProperty("items").EnumerateArray()
            .First(x => x.GetProperty("status").GetString() == "skipped")
            .GetProperty("id").GetString()!;
        var skippedDocxResp = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/v2/week-runs/{runId}/items/{firstSkippedItemId}/docx-base64");
        Assert.Equal(200, skippedDocxResp.GetProperty("statusCode").GetInt32());
        var skippedBytes = Convert.FromBase64String(skippedDocxResp.GetProperty("data").GetProperty("base64").GetString()!);
        Assert.True(TeacherUtils.ValidateFileSignature(skippedBytes, "docx"));
        using (var msSpec = new MemoryStream(skippedBytes))
        using (var wordSpec = WordprocessingDocument.Open(msSpec, false))
        {
            var specText = wordSpec.MainDocumentPart?.Document?.Body?.InnerText ?? string.Empty;
            Assert.Contains("TIẾT", specText);
            Assert.Contains("soạn giảng", specText);
        }
    }

    [Fact]
    public async Task TeacherBridge_PartialUiProfile_WithLegacyDb_AndSkipDiskExport_CompletesAndExposesRichPayload()
    {
        // Save legacy V1-only profile via DB migration path (via POST /api/teacher/profile which syncs V1 & V2,
        // or directly test partial UI profile merge preserving defaultBookSeriesId + subjectBooks)
        var seq = 0;
        var mockAi = new DelegateLessonAiClient((_, _, _, _) =>
        {
            var idx = Interlocked.Increment(ref seq);
            return Task.FromResult(BuildUniqueMockPlan(idx));
        });

        using var handler = new TeacherBridgeHandler(_configService, _gatewayClient, null, _db, _storage, mockAi);
        using var dispatcher = new WebViewBridgeDispatcher(_configService, _gatewayClient, teacherHandler: handler);

        await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/profile", new
        {
            defaultGrade = 3,
            defaultBookSeriesId = "ket-noi-tri-thuc"
        });

        var fixtureBytes = File.ReadAllBytes(LocateRepoPath(Path.Combine("test", "fixtures", "lesson-plan", "KE_HOACH_DAY_HOC_TUAN_1.docx")));
        var runStart = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/v2/week-runs", new
        {
            filename = "KE_HOACH_DAY_HOC_TUAN_1.docx",
            base64 = Convert.ToBase64String(fixtureBytes),
            forceNew = true,
            waitForCompletion = true,
            profile = new
            {
                grade = 3,
                specialistTeachers = new Dictionary<string, string> { ["Tiếng Anh"] = "ĐC Hoài" }
            },
            options = new
            {
                wordDirectMode = true,
                skipDiskExport = true,
                continueOnMissingSource = true
            }
        });

        Assert.Equal(201, runStart.GetProperty("statusCode").GetInt32());
        var data = runStart.GetProperty("data");
        Assert.Equal("completed", data.GetProperty("run").GetProperty("status").GetString());
        Assert.True(data.GetProperty("revision").GetInt32() >= 1);
        Assert.Equal(data.GetProperty("revision").GetInt32(), data.GetProperty("run").GetProperty("revision").GetInt32());
        Assert.False(data.GetProperty("progress").GetProperty("exported").GetBoolean());
        Assert.Equal(100, data.GetProperty("progress").GetProperty("percent").GetInt32());
        Assert.Equal(23, data.GetProperty("run").GetProperty("progress").GetProperty("generated").GetInt32());
        Assert.True(data.GetProperty("events").GetArrayLength() > 0);
    }

    [Fact]
    public async Task TeacherBridge_ContinueWithoutSourceAction_AndSupportingUiContracts_WorkEndToEnd()
    {
        var seq = 0;
        var mockAi = new DelegateLessonAiClient((_, _, _, _) =>
        {
            var idx = Interlocked.Increment(ref seq);
            return Task.FromResult(BuildUniqueMockPlan(idx));
        });

        using var handler = new TeacherBridgeHandler(_configService, _gatewayClient, null, _db, _storage, mockAi);
        using var dispatcher = new WebViewBridgeDispatcher(_configService, _gatewayClient, teacherHandler: handler);

        // 1. Verify camelCase schedule items (handleQuickLoadThuTrangSample contract) & overview & availability
        var sampleResp = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/schedules", new
        {
            weekNumber = 1,
            startDate = "07/09/2026",
            endDate = "11/09/2026",
            filename = "demo.docx",
            items = new[]
            {
                new { dayOfWeek = "Hai", periodNumber = 1, subject = "Tiếng Việt", lessonTitle = "Bài 1: Ngày gặp lại", lessonPart = "T1", teacherType = "homeroom", shouldGenerate = true },
                new { dayOfWeek = "Hai", periodNumber = 2, subject = "Tiếng Anh", lessonTitle = "GVBM dạy", lessonPart = "", teacherType = "specialist", shouldGenerate = false }
            }
        });
        Assert.Equal(201, sampleResp.GetProperty("statusCode").GetInt32());
        var sampleSch = sampleResp.GetProperty("data").GetProperty("schedule");
        var sampleId = sampleSch.GetProperty("id").GetString()!;
        Assert.Equal(2, sampleSch.GetProperty("items").GetArrayLength());
        Assert.Equal("Tiếng Việt", sampleSch.GetProperty("items")[0].GetProperty("subject").GetString());
        Assert.Equal(1, sampleSch.GetProperty("items")[0].GetProperty("should_generate").GetInt32());
        Assert.Equal(0, sampleSch.GetProperty("items")[1].GetProperty("should_generate").GetInt32());

        var avail = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/schedules/{sampleId}/availability");
        Assert.Equal(200, avail.GetProperty("statusCode").GetInt32());
        Assert.True(avail.GetProperty("data").GetProperty("items")[0].TryGetProperty("textbook", out _));
        Assert.True(avail.GetProperty("data").GetProperty("items")[0].TryGetProperty("template", out _));

        var overview = await CallTeacherRouteAsync(dispatcher, "GET", "/api/teacher/overview");
        Assert.Equal(200, overview.GetProperty("statusCode").GetInt32());
        Assert.True(overview.GetProperty("data").GetProperty("stats").TryGetProperty("textbooksCount", out _));
        Assert.True(overview.GetProperty("data").GetProperty("profile").TryGetProperty("defaultGrade", out _));

        // 2. Verify awaiting_decisions -> submit action: continue_without_source completes cleanly
        var pausedStart = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/v2/week-runs", new
        {
            scheduleId = sampleId,
            filename = "demo.docx",
            waitForCompletion = true,
            forceNew = true
        });
        var pData = pausedStart.GetProperty("data");
        Assert.Equal("awaiting_decisions", pData.GetProperty("run").GetProperty("status").GetString());
        var pRunId = pData.GetProperty("run").GetProperty("id").GetString()!;
        var pRev = pData.GetProperty("revision").GetInt32();

        var decResp = await CallTeacherRouteAsync(dispatcher, "POST", $"/api/teacher/v2/week-runs/{pRunId}/decisions", new
        {
            expectedRevision = pRev,
            decisions = new[]
            {
                new { issueId = "profile_null", action = "continue_without_source", saveToProfile = true }
            }
        });
        Assert.Equal(200, decResp.GetProperty("statusCode").GetInt32());
        Assert.Equal("completed", decResp.GetProperty("data").GetProperty("run").GetProperty("status").GetString());
    }

    private sealed class CapturingRouterHandler : HttpMessageHandler
    {
        private readonly Func<string, string> _respond;
        public readonly List<string> CapturedModels = new List<string>();
        public readonly List<string> CapturedUris = new List<string>();

        public CapturingRouterHandler(Func<string, string> respond) => _respond = respond;

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            CapturedUris.Add(request.RequestUri?.ToString() ?? string.Empty);
            var reqText = request.Content != null
                ? await request.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false)
                : "{}";
            using (var doc = JsonDocument.Parse(reqText))
            {
                if (doc.RootElement.TryGetProperty("model", out var m))
                {
                    CapturedModels.Add(m.GetString() ?? string.Empty);
                }
            }
            var content = _respond(reqText);
            var openaiResp = JsonSerializer.Serialize(new
            {
                choices = new[]
                {
                    new { message = new { content } }
                }
            });
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(openaiResp, Encoding.UTF8, "application/json")
            };
        }
    }

    [Fact]
    public async Task TeacherBridge_DefaultAiClient_UsesConfigured9RouterModel_AndGeneratesMainPlusSpecialistDocx()
    {
        _configService.Save(new SharedConfigPatch
        {
            Provider = "9router",
            RouterModel = "ag/gemini-4-hydrogen-high",
            GoogleModel = "gemini-2.5-flash",
            ApiKey = "router-test-key",
            RouterBaseUrl = "http://127.0.0.1:20128/v1"
        });

        var callSeq = 0;
        using var httpStub = new CapturingRouterHandler(_ => BuildUniqueMockPlan(Interlocked.Increment(ref callSeq)));
        using var routerGateway = new AiGatewayClient(httpStub);
        using var handler = new TeacherBridgeHandler(_configService, routerGateway, null, _db, _storage, aiClient: null);
        using var dispatcher = new WebViewBridgeDispatcher(_configService, routerGateway, teacherHandler: handler);

        await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/profile", new
        {
            defaultGrade = 3,
            defaultBookSeriesId = "ket-noi-tri-thuc"
        });

        var createSch = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/schedules", new
        {
            filename = "mixed_week.docx",
            weekNumber = 13,
            items = new object[]
            {
                new { dayOfWeek = "Hai", periodNumber = 1, subject = "Tiếng Việt", lessonTitle = "Bài 1: Tôi yêu em tôi", teacherType = "homeroom", shouldGenerate = true },
                new { dayOfWeek = "Hai", periodNumber = 2, subject = "Tiếng Anh", lessonTitle = "Unit 1", teacherType = "specialist", shouldGenerate = false }
            }
        });
        var schId = createSch.GetProperty("data").GetProperty("scheduleId").GetString()!;

        var runResp = await CallTeacherRouteAsync(dispatcher, "POST", "/api/teacher/v2/week-runs", new
        {
            scheduleId = schId,
            filename = "mixed_week.docx",
            forceNew = true,
            waitForCompletion = true,
            options = new
            {
                wordDirectMode = true,
                skipDiskExport = true,
                continueOnMissingSource = true
            }
        });

        var runData = runResp.GetProperty("data");
        Assert.Equal("completed", runData.GetProperty("run").GetProperty("status").GetString());
        Assert.Equal(1, runData.GetProperty("progress").GetProperty("generated").GetInt32());
        Assert.Equal(1, runData.GetProperty("progress").GetProperty("skippedSpecialist").GetInt32());
        Assert.NotEmpty(httpStub.CapturedModels);
        Assert.All(httpStub.CapturedModels, m => Assert.Equal("ag/gemini-4-hydrogen-high", m));
        Assert.All(httpStub.CapturedUris, u => Assert.Equal("http://127.0.0.1:20128/v1/chat/completions", u));

        var items = runData.GetProperty("items").EnumerateArray().ToList();
        var runId = runData.GetProperty("run").GetProperty("id").GetString()!;
        var mainItem = items.First(i => i.GetProperty("canonical_subject").GetString() == "Tiếng Việt");
        var specItem = items.First(i => i.GetProperty("canonical_subject").GetString() == "Tiếng Anh");

        var mainDocx = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/v2/week-runs/{runId}/items/{mainItem.GetProperty("id").GetString()}/docx-base64");
        var specDocx = await CallTeacherRouteAsync(dispatcher, "GET", $"/api/teacher/v2/week-runs/{runId}/items/{specItem.GetProperty("id").GetString()}/docx-base64");
        Assert.Equal(200, mainDocx.GetProperty("statusCode").GetInt32());
        Assert.Equal(200, specDocx.GetProperty("statusCode").GetInt32());
        Assert.True(TeacherUtils.ValidateFileSignature(Convert.FromBase64String(mainDocx.GetProperty("data").GetProperty("base64").GetString()!), "docx"));
        Assert.True(TeacherUtils.ValidateFileSignature(Convert.FromBase64String(specDocx.GetProperty("data").GetProperty("base64").GetString()!), "docx"));
    }

    [Fact]
    public void TeacherWebViewUiAssets_AreStagedCleanlyWithoutLocalhostHardcodes()
    {
        var uiRoot = LocateRepoPath(Path.Combine("AI C# VSTO + WebView2", "src", "AiOffice.UI"));
        var taskpaneHtml = File.ReadAllText(Path.Combine(uiRoot, "taskpane.html"));
        Assert.Contains("/teacher/index.html?v=3.0", taskpaneHtml);
        Assert.Contains("open_teacher_window", taskpaneHtml);
        Assert.DoesNotContain("localhost:3000", taskpaneHtml);

        var teacherDir = Path.Combine(uiRoot, "teacher");
        Assert.True(File.Exists(Path.Combine(teacherDir, "index.html")));
        Assert.True(File.Exists(Path.Combine(teacherDir, "teacher.js")));
        Assert.True(File.Exists(Path.Combine(teacherDir, "teacher.css")));
        Assert.True(File.Exists(Path.Combine(teacherDir, "vstoTeacherBridge.js")));

        var teacherHtml = File.ReadAllText(Path.Combine(teacherDir, "index.html"));
        Assert.Contains("vstoTeacherBridge.js", teacherHtml);
        Assert.DoesNotContain("appsforoffice.microsoft.com", teacherHtml);
    }

    private static async Task<JsonElement> CallTeacherRouteAsync(
        WebViewBridgeDispatcher dispatcher,
        string method,
        string url,
        object? body = null)
    {
        var reqJson = JsonSerializer.Serialize(new
        {
            id = "t_" + Guid.NewGuid().ToString("N"),
            action = "teacher_http_request",
            payload = new
            {
                method,
                url,
                body = body != null ? JsonSerializer.Serialize(body) : null
            }
        });
        var respJson = await dispatcher.DispatchJsonAsync(reqJson);
        using var doc = JsonDocument.Parse(respJson);
        var root = doc.RootElement;
        Assert.True(root.GetProperty("ok").GetBoolean(), respJson);
        return root.GetProperty("data").Clone();
    }

    private static byte[] CreateMinimalTemplateDocx()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
        {
            var main = doc.AddMainDocumentPart();
            main.Document = new Document(
                new Body(
                    new Paragraph(new Run(new Text("KẾ HOẠCH BÀI DẠY {{LESSON_TITLE}}"))),
                    new Paragraph(new Run(new Text("I. YÊU CẦU CẦN ĐẠT"))),
                    new Paragraph(new Run(new Text("{{OBJECTIVES}}"))),
                    new Paragraph(new Run(new Text("II. ĐỒ DÙNG DẠY HỌC"))),
                    new Paragraph(new Run(new Text("{{MATERIALS}}"))),
                    new Paragraph(new Run(new Text("III. CÁC HOẠT ĐỘNG DẠY HỌC CHỦ YẾU"))),
                    new Paragraph(new Run(new Text("{{ACTIVITIES}}"))),
                    new Paragraph(new Run(new Text("IV. ĐIỀU CHỈNH SAU BÀI DẠY")))));
            main.Document.Save();
        }
        return ms.ToArray();
    }

    private static string BuildUniqueMockPlan(int idx)
    {
        var payload = new
        {
            subject = "Tiếng Việt",
            grade = 3,
            bookSeriesId = "ket-noi-tri-thuc",
            lessonTitle = $"Bài học {idx}",
            lessonPart = $"T{((idx - 1) % 2) + 1}",
            objectives = new
            {
                generalCompetencies = new[] { $"Giao tiếp hợp tác nhóm trong hoạt động số {idx}." },
                specificCompetencies = new[] { $"Thực hiện nhiệm vụ học tập trọng tâm chặng {idx}." },
                qualities = new[] { $"Chăm chỉ hoàn thành nhiệm vụ học tập số {idx}." },
                differentiation = new
                {
                    strugglingStudents = $"Gợi ý từng bước cho nhiệm vụ {idx}.",
                    advancedStudents = $"Mở rộng bài tập vận dụng mức {idx}."
                }
            },
            materials = new
            {
                teacher = new[] { $"Phiếu học tập số {idx}" },
                students = new[] { "Sách giáo khoa", "Vở ghi" }
            },
            activities = new[]
            {
                new
                {
                    id = "ACT-1",
                    title = $"Khởi động trò chơi số {idx}",
                    phase = "Khởi động",
                    durationMinutes = 5,
                    objective = $"Tạo hứng thú cho chặng {idx}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cả lớp",
                    teacherActions = $"Đưa hình ảnh dẫn nhập số {idx} và đặt câu hỏi gợi mở.",
                    studentActions = $"Quan sát hình minh họa số {idx} và nêu câu trả lời nhanh.",
                    questions = new[] { $"Em thấy điều gì nổi bật ở hình {idx}?" },
                    product = $"Câu trả lời miệng mở đầu số {idx}.",
                    assessment = $"Nhận xét nhanh câu trả lời chặng {idx}.",
                    differentiationActions = $"Hỗ trợ gợi ý từ khóa số {idx}."
                },
                new
                {
                    id = "ACT-2",
                    title = $"Khám phá kiến thức mới phần {idx}",
                    phase = "Hình thành kiến thức mới",
                    durationMinutes = 12,
                    objective = $"Nắm vững kiến thức chặng {idx}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Nhóm đôi",
                    teacherActions = $"Phát phiếu khám phá nhiệm vụ {idx} hướng dẫn cặp đôi thảo luận.",
                    studentActions = $"Đọc ngữ liệu chặng {idx} và hoàn thiện phiếu cặp đôi.",
                    questions = new[] { $"Nội dung chính của phần {idx} là gì?" },
                    product = $"Phiếu khám phá hoàn chỉnh chặng {idx}.",
                    assessment = $"Mời đại diện hai nhóm nhận xét chéo phần {idx}.",
                    differentiationActions = $"Bổ sung câu hỏi nâng cao chặng {idx}."
                },
                new
                {
                    id = "ACT-3",
                    title = $"Luyện tập thực hành bài {idx}",
                    phase = "Luyện tập",
                    durationMinutes = 12,
                    objective = $"Củng cố kĩ năng qua bài tập {idx}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cá nhân",
                    teacherActions = $"Tổ chức học sinh giải bài thực hành số {idx} trên bảng con.",
                    studentActions = $"Thực hiện bài làm cá nhân số {idx} và kiểm tra đối chiếu với bạn.",
                    questions = new[] { $"Cách làm bài tập {idx} nào nhanh nhất?" },
                    product = $"Kết quả thực hành trên bảng con số {idx}.",
                    assessment = $"Chấm nhanh ba bảng con tiêu biểu phần {idx}.",
                    differentiationActions = $"Hướng dẫn riêng học sinh còn lúng túng bước {idx}."
                },
                new
                {
                    id = "ACT-4",
                    title = $"Vận dụng trải nghiệm chặng {idx}",
                    phase = "Vận dụng",
                    durationMinutes = 6,
                    objective = $"Liên hệ thực tế gia đình sau chặng {idx}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cả lớp",
                    teacherActions = $"Định hướng tình huống áp dụng thực tế ngoài lớp cho chặng {idx}.",
                    studentActions = $"Chia sẻ dự định thực hiện ở nhà gắn nội dung {idx}.",
                    questions = new[] { $"Tối nay em sẽ áp dụng bài {idx} ra sao?" },
                    product = $"Cam kết hành động cá nhân số {idx}.",
                    assessment = $"Tổng kết biểu dương tinh thần học tập chặng {idx}.",
                    differentiationActions = $"Khuyến khích em viết thêm một câu nhật kí chặng {idx}."
                }
            },
            postLessonAdjustment = $"Điều chỉnh thời lượng thảo luận cặp chặng {idx}."
        };
        return JsonSerializer.Serialize(payload);
    }

    private static string LocateRepoPath(string relPath)
    {
        var dir = AppContext.BaseDirectory;
        for (var i = 0; i < 8; i++)
        {
            var candidate = Path.Combine(dir, relPath);
            if (File.Exists(candidate) || Directory.Exists(candidate)) return candidate;
            var parent = Directory.GetParent(dir);
            if (parent == null) break;
            dir = parent.FullName;
        }
        throw new FileNotFoundException("Not found: " + relPath);
    }
}
