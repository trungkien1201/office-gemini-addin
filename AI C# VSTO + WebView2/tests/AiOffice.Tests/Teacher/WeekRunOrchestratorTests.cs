using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Orchestrator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Templates;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Microsoft.Data.Sqlite;
using Xunit;

namespace AiOffice.Tests.Teacher
{
    [CollectionDefinition("Teacher default storage", DisableParallelization = true)]
    public sealed class TeacherDefaultStorageCollection { }

    [Collection("Teacher default storage")]
    public sealed class WeekRunOrchestratorTests : IDisposable
    {
        private readonly string _sandboxRoot;
        private readonly TeacherStorage _storage;
        private readonly TeacherDbContext _db;

        public WeekRunOrchestratorTests()
        {
            _sandboxRoot = Path.Combine(
                Path.GetTempPath(),
                "AiOfficeWeekOrchTest_" + Guid.NewGuid().ToString("N"));
            _storage = new TeacherStorage(_sandboxRoot);
            _db = new TeacherDbContext(_storage.Paths.DbFile, _storage);
        }

        public void Dispose()
        {
            try { _db.Dispose(); } catch { }
            try { SqliteConnection.ClearAllPools(); } catch { }
            try
            {
                if (Directory.Exists(_sandboxRoot))
                {
                    Directory.Delete(_sandboxRoot, recursive: true);
                }
            }
            catch
            {
                // Ignore transient file handle cleanup on Windows CI.
            }
        }

        [Fact]
        public async Task EndToEnd_RealFixture_MissingProfilePausesAtPreflight_RejectsRevisionConflict_ThenExports23DocxAndZip()
        {
            // Check for accidental use of the default Teacher store, without watching unrelated live Office caches.
            var unusedDefaultRoot = Path.Combine(_sandboxRoot, "unexpected-default-store");
            using var defaultStorage = new DefaultStorageScope(unusedDefaultRoot);
            Assert.Equal(unusedDefaultRoot, TeacherStorage.GetDefaultStorageRoot());
            Assert.False(Directory.Exists(unusedDefaultRoot));

            var fixtureBytes = File.ReadAllBytes(LocateRepoFixture("KE_HOACH_DAY_HOC_TUAN_1.docx"));
            var aiCalls = new ConcurrentQueue<(string Prompt, string System)>();
            var callSeq = 0;

            var aiClient = new DelegateLessonAiClient((prompt, sys, _, _) =>
            {
                var idx = Interlocked.Increment(ref callSeq);
                aiCalls.Enqueue((prompt, sys));
                return Task.FromResult(BuildSchemaValidMockPlanJson(prompt, idx));
            });

            var orchestrator = new WeekRunOrchestrator(_db, _storage, aiClient);
            var publishedEvents = new ConcurrentQueue<WeekRunEvent>();
            orchestrator.ProgressPublished += evt => publishedEvents.Enqueue(evt);

            // 1. Fresh DB without profile pauses in awaiting_decisions at preflight
            var paused = await orchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = fixtureBytes,
                FileName = "KE_HOACH_DAY_HOC_TUAN_1.docx",
                Profile = null,
                UseSavedProfileFromDb = true,
                IdempotencyKey = "real-week-1-e2e"
            });

            Assert.Equal(WeekRunStatuses.AwaitingDecisions, paused.Status);
            Assert.Equal(WeekRunStages.Preflight, paused.Stage);
            Assert.Equal(32, paused.Items.Count);
            Assert.NotNull(paused.Preflight);
            Assert.True(paused.Preflight!.RequiresDecisions);
            Assert.Contains(paused.Preflight.BlockingIssues, i => i.Code == "PROFILE_NULL");

            var specialistPaused = paused.Items.Where(i => i.Status == WeekRunItemStatuses.Skipped).ToList();
            Assert.Equal(9, specialistPaused.Count);
            Assert.Contains(publishedEvents, e => e.Type == "decision_required" && e.Stage == WeekRunStages.Preflight);

            // 2. Optimistic concurrency check: wrong expectedRevision must be rejected
            var conflictDecisions = new List<WeekRunDecisionInput>
            {
                new WeekRunDecisionInput
                {
                    IssueId = "profile_null",
                    DecisionType = "set_grade",
                    Grade = 3,
                    BookSeriesId = "ket-noi-tri-thuc",
                    ApplyToAllSubjects = true
                }
            };

            var conflictEx = await Assert.ThrowsAsync<WeekRunException>(() =>
                orchestrator.SubmitDecisionsAsync(paused.Run.Id, conflictDecisions, expectedRevision: paused.Revision + 99));
            Assert.Equal("REVISION_CONFLICT", conflictEx.Code);

            // 3. Submit valid decisions at expectedRevision -> resumes through all 6 stages
            var validDecisions = new List<WeekRunDecisionInput>
            {
                new WeekRunDecisionInput
                {
                    IssueId = "profile_null",
                    DecisionType = "set_grade",
                    Grade = 3,
                    BookSeriesId = "ket-noi-tri-thuc",
                    Volume = 1,
                    ApplyToAllSubjects = true,
                    ClassName = "3A1",
                    SaveToProfile = true
                }
            };

            var completed = await orchestrator.SubmitDecisionsAsync(paused.Run.Id, validDecisions, expectedRevision: paused.Revision);

            Assert.Equal(WeekRunStatuses.Completed, completed.Status);
            Assert.Equal(WeekRunStages.Completed, completed.Stage);
            Assert.True(completed.Revision > paused.Revision);
            Assert.True(completed.Progress.Exported);
            Assert.Equal(100, completed.Progress.Percent);
            Assert.Equal(32, completed.Items.Count);

            var completedHomeroom = completed.Items.Where(i => i.Status == WeekRunItemStatuses.Completed).ToList();
            var skippedSpecialist = completed.Items.Where(i => i.Status == WeekRunItemStatuses.Skipped).ToList();
            Assert.Equal(23, completedHomeroom.Count);
            Assert.Equal(9, skippedSpecialist.Count);

            // Every homeroom item has generated DB record, InputSignature, and readable DOCX inside sandbox
            foreach (var item in completedHomeroom)
            {
                Assert.False(string.IsNullOrWhiteSpace(item.GeneratedPlanId));
                Assert.False(string.IsNullOrWhiteSpace(item.InputSignature));
                Assert.False(string.IsNullOrWhiteSpace(item.DocxArtifactId));

                var docxPath = _storage.GetGeneratedLessonPlanPath(item.DocxArtifactId!);
                Assert.True(TeacherUtils.IsPathInside(_storage.Paths.LessonPlans, docxPath));
                Assert.True(File.Exists(docxPath), $"Missing generated DOCX at {docxPath}");

                using var wordDoc = WordprocessingDocument.Open(docxPath, false);
                var bodyText = wordDoc.MainDocumentPart?.Document?.Body?.InnerText ?? string.Empty;
                Assert.False(string.IsNullOrWhiteSpace(bodyText));

                var planRecord = _db.GetGeneratedLessonPlan(item.GeneratedPlanId!);
                Assert.NotNull(planRecord);
                Assert.Equal(docxPath, planRecord!.DocxArtifactPath);
            }

            // Verify authentic Vietnamese titles from KE_HOACH_DAY_HOC_TUAN_1.docx are preserved intact
            var readingItems = completedHomeroom
                .Where(i => (i.LessonTitle ?? string.Empty).IndexOf("Ngày gặp lại", StringComparison.OrdinalIgnoreCase) >= 0)
                .ToList();
            Assert.NotEmpty(readingItems);

            // Verify serial group ordering and previous summary propagation across multi-part groups in real schedule
            var aiLogList = aiCalls.ToList();
            Assert.Equal(23, aiLogList.Count);
            var multiPartGroups = completed.Items
                .Where(i => i.Status == WeekRunItemStatuses.Completed && !string.IsNullOrWhiteSpace(i.LessonBlueprintJson))
                .Select(i => new
                {
                    Item = i,
                    GroupKey = ExtractJsonString(i.LessonBlueprintJson!, "groupKey"),
                    Seq = ExtractJsonInt(i.LessonBlueprintJson!, "sequenceIndex"),
                    Total = ExtractJsonInt(i.LessonBlueprintJson!, "totalInGroup")
                })
                .Where(x => x.Total >= 2 && !string.IsNullOrWhiteSpace(x.GroupKey))
                .GroupBy(x => x.GroupKey!, StringComparer.OrdinalIgnoreCase)
                .ToList();

            Assert.NotEmpty(multiPartGroups);
            var eventList = publishedEvents.ToList();
            foreach (var grp in multiPartGroups)
            {
                var orderedParts = grp.OrderBy(x => x.Seq).ToList();
                var t1 = orderedParts[0];
                var t2 = orderedParts[1];

                var t1DoneEventIdx = eventList.FindIndex(e =>
                    e.Type == "item:generated" && string.Equals(e.ItemId, t1.Item.Id, StringComparison.OrdinalIgnoreCase));
                var t2StartEventIdx = eventList.FindIndex(e =>
                    e.Type == "item:generating" && string.Equals(e.ItemId, t2.Item.Id, StringComparison.OrdinalIgnoreCase));
                Assert.True(t1DoneEventIdx >= 0 && t2StartEventIdx > t1DoneEventIdx,
                    $"Expected T1 item:generated ({t1DoneEventIdx}) strictly before T2 item:generating ({t2StartEventIdx}) for group {grp.Key}");

                if (!string.IsNullOrWhiteSpace(t2.Item.LessonTitle))
                {
                    Assert.Contains(aiLogList, c =>
                        c.Prompt.IndexOf("Tóm tắt các tiết trước", StringComparison.Ordinal) >= 0 &&
                        PromptContainsLessonTitle(c.Prompt, t2.Item.LessonTitle));
                }
            }

            // Verify ZIP export exists inside sandbox, contains 23 DOCXs + manifest.json + HTML report, and DB row matches
            Assert.False(string.IsNullOrWhiteSpace(completed.ExportZipPath));
            Assert.True(TeacherUtils.IsPathInside(_storage.Paths.WeekExports, completed.ExportZipPath!));
            Assert.True(File.Exists(completed.ExportZipPath!));
            Assert.Equal($"/api/teacher/v2/week-runs/{completed.Run.Id}/export/download", completed.ExportDownloadUrl);

            using (var zip = ZipFile.OpenRead(completed.ExportZipPath!))
            {
                var docxEntries = zip.Entries.Where(e => e.FullName.EndsWith(".docx", StringComparison.OrdinalIgnoreCase)).ToList();
                Assert.Equal(24, docxEntries.Count); // 23 completed lessons + Tong_hop_tuan_01.docx
                Assert.Contains(docxEntries, e => e.FullName.EndsWith("Tong_hop_tuan_01.docx", StringComparison.OrdinalIgnoreCase));

                var manifestEntry = zip.GetEntry("MANIFEST.json") ?? zip.GetEntry("manifest.json");
                Assert.NotNull(manifestEntry);
                using var ms = new StreamReader(manifestEntry!.Open());
                using var manifestDoc = JsonDocument.Parse(ms.ReadToEnd());
                Assert.Equal(23, manifestDoc.RootElement.GetProperty("stats").GetProperty("completed").GetInt32());
                Assert.Equal(9, manifestDoc.RootElement.GetProperty("stats").GetProperty("skipped").GetInt32());

                Assert.Contains(zip.Entries, e => e.FullName.EndsWith("Bao_cao_kiem_tra.html", StringComparison.OrdinalIgnoreCase));
            }

            // Verify teaching_schedule_exports table record via SQLite
            using (var conn = new SqliteConnection(new SqliteConnectionStringBuilder { DataSource = _db.DbPath, Pooling = false }.ToString()))
            {
                conn.Open();
                using var cmd = conn.CreateCommand();
                cmd.CommandText = "SELECT status, zip_artifact_path FROM teaching_schedule_exports WHERE schedule_id = @sid";
                cmd.Parameters.AddWithValue("@sid", completed.Run.ScheduleId!);
                using var reader = cmd.ExecuteReader();
                Assert.True(reader.Read());
                Assert.Equal("completed", reader.GetString(0));
                Assert.Equal(completed.ExportZipPath, reader.GetString(1));
            }

            // Verify GetRunDetail matches persisted run state
            var fetched = orchestrator.GetRunDetail(completed.Run.Id);
            Assert.Equal(completed.Run.Id, fetched.Run.Id);
            Assert.Equal(completed.ExportZipPath, fetched.ExportZipPath);

            Assert.False(Directory.Exists(unusedDefaultRoot), "The run used the default store instead of its injected sandbox.");
        }

        private sealed class DefaultStorageScope : IDisposable
        {
            private readonly string? _previous = Environment.GetEnvironmentVariable(TeacherStorage.EnvTeacherDir);

            public DefaultStorageScope(string testRoot) =>
                Environment.SetEnvironmentVariable(TeacherStorage.EnvTeacherDir, testRoot);

            public void Dispose() => Environment.SetEnvironmentVariable(TeacherStorage.EnvTeacherDir, _previous);
        }

        [Fact]
        public async Task Idempotency_ReturnsExistingRun_AndForceNewWithReuseMatchingArtifacts_SkipsAiRegeneration()
        {
            var fixtureBytes = File.ReadAllBytes(LocateRepoFixture("KE_HOACH_DAY_HOC_TUAN_1.docx"));
            var profile = CreateCompleteGrade3Profile();

            var aiCallCount = 0;
            var aiClient = new DelegateLessonAiClient((prompt, _, _, _) =>
            {
                var idx = Interlocked.Increment(ref aiCallCount);
                return Task.FromResult(BuildSchemaValidMockPlanJson(prompt, idx));
            });

            var orchestrator = new WeekRunOrchestrator(_db, _storage, aiClient);

            var run1 = await orchestrator.StartWeekRunAsync(
                fixtureBytes,
                "KE_HOACH_DAY_HOC_TUAN_1.docx",
                profile,
                idempotencyKey: "idem-key-1");

            Assert.Equal(WeekRunStatuses.Completed, run1.Status);
            Assert.False(run1.IsExisting);
            Assert.Equal(23, aiCallCount);

            // Duplicate idempotencyKey returns existing run without AI calls or duplicate week_runs row
            var dupByKey = await orchestrator.StartWeekRunAsync(
                fixtureBytes,
                "KE_HOACH_DAY_HOC_TUAN_1.docx",
                profile,
                idempotencyKey: "idem-key-1");

            Assert.True(dupByKey.IsExisting);
            Assert.Equal(run1.Run.Id, dupByKey.Run.Id);
            Assert.Equal(23, aiCallCount);
            Assert.Single(_db.ListWeekRuns());

            // Different idempotencyKey with identical file bytes returns existing run via fileHash lookup
            var dupByHash = await orchestrator.StartWeekRunAsync(
                fixtureBytes,
                "COPY_TUAN_1.docx",
                profile,
                idempotencyKey: "idem-key-2");

            Assert.True(dupByHash.IsExisting);
            Assert.Equal(run1.Run.Id, dupByHash.Run.Id);
            Assert.Equal(23, aiCallCount);
            Assert.Single(_db.ListWeekRuns());

            // ForceNew + ReuseMatchingArtifacts creates a new run but reuses all 23 DOCX artifacts via InputSignature
            var reusedEvents = new List<WeekRunEvent>();
            var run2 = await orchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = fixtureBytes,
                FileName = "KE_HOACH_DAY_HOC_TUAN_1.docx",
                Profile = profile,
                ForceNew = true,
                Options = new WeekRunOptions
                {
                    ReuseMatchingArtifacts = true
                }
            }, evt => reusedEvents.Add(evt));

            Assert.False(run2.IsExisting);
            Assert.NotEqual(run1.Run.Id, run2.Run.Id);
            Assert.Equal(WeekRunStatuses.Completed, run2.Status);
            Assert.Equal(23, aiCallCount);
            Assert.Equal(2, _db.ListWeekRuns().Count);
            Assert.Equal(23, reusedEvents.Count(e => e.Type == "item:generated" && e.Reused));
            Assert.Equal(23, run2.Items.Count(i => i.Status == WeekRunItemStatuses.Completed));
        }

        [Fact]
        public async Task MultiPartGroup_CoGiaoDayEmDieuHay_GroundedTextbookAndCustomTemplate_T1RunsStrictlyBeforeT2WithSummary()
        {
            var profile = CreateCompleteGrade3Profile();
            SeedGroundedVietnameseTextbook(
                "tb-tv3-kntt",
                lessonId: "cat-co-giao-day-em",
                lessonTitle: "Cô giáo dạy em điều hay",
                startPage: 12,
                endPage: 14,
                pageContent: "Cô giáo dạy em điều hay mỗi sáng đến trường. Đọc bài thơ và trả lời câu hỏi về tình cảm thầy trò.");

            SeedCustomVietnameseTemplate();

            var scheduleBytes = BuildSyntheticScheduleDocx(new[]
            {
                ("Thứ Hai (07/09/2026)", "1", "Tiếng Việt", "Cô giáo dạy em điều hay (T1)", string.Empty),
                ("Thứ Hai (07/09/2026)", "2", "Tiếng Việt", "Cô giáo dạy em điều hay (T2)", string.Empty),
                ("Thứ Ba (08/09/2026)", "1", "Toán", "Ôn tập các số đến 1000", string.Empty),
                ("Thứ Tư (09/09/2026)", "3", "Tiếng Anh", "Unit 1: Hello", string.Empty)
            });

            var callOrder = new List<(string Prompt, int Seq)>();
            var seq = 0;
            var aiClient = new DelegateLessonAiClient((prompt, _, _, _) =>
            {
                var current = Interlocked.Increment(ref seq);
                lock (callOrder)
                {
                    callOrder.Add((prompt, current));
                }
                return Task.FromResult(BuildSchemaValidMockPlanJson(prompt, current, pageRefHint: 12));
            });

            var orchestrator = new WeekRunOrchestrator(_db, _storage, aiClient);
            var detail = await orchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = scheduleBytes,
                FileName = "tuan_co_giao.docx",
                Profile = profile,
                Options = new WeekRunOptions
                {
                    MaxConcurrency = 2
                }
            });

            Assert.Equal(WeekRunStatuses.Completed, detail.Status);
            Assert.Equal(4, detail.Items.Count);
            Assert.Equal(3, detail.Items.Count(i => i.Status == WeekRunItemStatuses.Completed));
            Assert.Single(detail.Items, i =>
                i.Status == WeekRunItemStatuses.Skipped &&
                (i.OriginalSubject ?? string.Empty).IndexOf("Anh", StringComparison.OrdinalIgnoreCase) >= 0);

            var t1CallIdx = callOrder.FindIndex(c =>
                c.Prompt.IndexOf("Cô giáo dạy em điều hay", StringComparison.OrdinalIgnoreCase) >= 0 &&
                c.Prompt.IndexOf("Tóm tắt các tiết trước", StringComparison.Ordinal) < 0);
            var t2CallIdx = callOrder.FindIndex(c =>
                c.Prompt.IndexOf("Cô giáo dạy em điều hay", StringComparison.OrdinalIgnoreCase) >= 0 &&
                c.Prompt.IndexOf("Tóm tắt các tiết trước", StringComparison.Ordinal) >= 0);

            Assert.True(t1CallIdx >= 0, "Expected T1 AI call for Cô giáo dạy em điều hay");
            Assert.True(t2CallIdx > t1CallIdx, $"Expected T1 ({t1CallIdx}) before T2 ({t2CallIdx}) even with MaxConcurrency=2");

            // Check grounded source bundle + preserved title on generated DOCX
            var tv1 = detail.Items.First(i =>
                i.CanonicalSubject == "Tiếng Việt" &&
                string.Equals(i.LessonPart, "T1", StringComparison.OrdinalIgnoreCase));
            Assert.Contains("Cô giáo dạy em điều hay", tv1.LessonTitle ?? string.Empty, StringComparison.OrdinalIgnoreCase);
            Assert.False(string.IsNullOrWhiteSpace(tv1.SourceBundleJson));

            using var bundleJson = JsonDocument.Parse(tv1.SourceBundleJson!);
            Assert.Equal("grounded_pages", bundleJson.RootElement.GetProperty("sourceMode").GetString());
            Assert.Equal("cat-co-giao-day-em", bundleJson.RootElement.GetProperty("catalogLessonId").GetString());
            Assert.True(bundleJson.RootElement.GetProperty("pageExcerpts").GetArrayLength() > 0);
            Assert.NotEqual("builtin_a4_v1", bundleJson.RootElement.GetProperty("templateHash").GetString());

            var docxPath = _storage.GetGeneratedLessonPlanPath(tv1.DocxArtifactId!);
            using var wordDoc = WordprocessingDocument.Open(docxPath, false);
            var docText = wordDoc.MainDocumentPart?.Document?.Body?.InnerText ?? string.Empty;
            Assert.Contains("Cô giáo dạy em điều hay", docText, StringComparison.OrdinalIgnoreCase);
        }

        [Fact]
        public async Task AmbiguousMatch_PausesAndResumesOnCandidateOrManualDecision()
        {
            var profile = CreateCompleteGrade3Profile();
            var tb = _db.CreateTextbook(new TextbookRecord
            {
                Id = "tb-toan3-ambig",
                BookSeriesId = "ket-noi-tri-thuc",
                Grade = 3,
                Subject = "Toán",
                Volume = 1,
                Title = "Toán 3 Tập 1",
                PdfPath = Path.Combine(_storage.Paths.Textbooks, "toan3.pdf"),
                PageCount = 30,
                IndexStatus = "indexed",
                IndexRevision = 1,
                UnderstandingStatus = "completed"
            });

            var ambigPages = new List<TextbookPageRecord>();
            for (var p = 1; p <= 22; p++)
            {
                var content = p == 10
                    ? "Ôn tập hình học và đo lường tiết mở đầu."
                    : (p == 20 ? "Ôn tập hình học và đo lường phần thực hành." : $"Nội dung trang {p} sách Toán 3.");
                ambigPages.Add(new TextbookPageRecord
                {
                    Id = $"ambig-p{p}",
                    TextbookId = tb.Id,
                    PageNumber = p,
                    PrintedPageNumber = p,
                    TextContent = content,
                    SearchableText = TeacherUtils.RemoveVietnameseDiacritics(content).ToLowerInvariant(),
                    ImagePath = string.Empty
                });
            }
            _db.ReplaceTextbookPagesAtomic(tb.Id, ambigPages);
            var currentRev = _db.GetTextbook(tb.Id)!.IndexRevision;

            _db.AddCatalogLesson(new CatalogLessonRecord
            {
                Id = "cat-ambig-1",
                TextbookId = tb.Id,
                TextbookIndexRevision = currentRev,
                LessonNumber = 4,
                Title = "Ôn tập hình học",
                NormalizedTitle = "on tap hinh hoc",
                UnitTitle = "Chủ đề 1",
                StartPage = 10,
                EndPage = 10,
                Status = "confirmed"
            });
            _db.AddCatalogLesson(new CatalogLessonRecord
            {
                Id = "cat-ambig-2",
                TextbookId = tb.Id,
                TextbookIndexRevision = currentRev,
                LessonNumber = 9,
                Title = "Ôn tập hình học",
                NormalizedTitle = "on tap hinh hoc",
                UnitTitle = "Chủ đề 2",
                StartPage = 20,
                EndPage = 20,
                Status = "confirmed"
            });

            var scheduleBytes = BuildSyntheticScheduleDocx(new[]
            {
                ("Thứ Hai (07/09/2026)", "1", "Toán", "Ôn tập hình học", string.Empty)
            });

            var callSeq = 0;
            var aiClient = new DelegateLessonAiClient((prompt, _, _, _) =>
                Task.FromResult(BuildSchemaValidMockPlanJson(prompt, Interlocked.Increment(ref callSeq))));
            var orchestrator = new WeekRunOrchestrator(_db, _storage, aiClient);

            var paused = await orchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = scheduleBytes,
                FileName = "tuan_ambig.docx",
                Profile = profile
            });

            Assert.Equal(WeekRunStatuses.AwaitingDecisions, paused.Status);
            Assert.NotNull(paused.Preflight);
            var ambigIssue = paused.Preflight!.BlockingIssues.FirstOrDefault(i => i.Code == "AMBIGUOUS_MATCH");
            Assert.NotNull(ambigIssue);
            Assert.True(ambigIssue!.Candidates.Count >= 2);

            var completed = await orchestrator.SubmitDecisionsAsync(
                paused.Run.Id,
                new List<WeekRunDecisionInput>
                {
                    new WeekRunDecisionInput
                    {
                        IssueId = ambigIssue.Id,
                        ItemId = ambigIssue.ItemId,
                        Subject = "Toán",
                        DecisionType = "select_catalog_lesson",
                        SelectedLessonId = "cat-ambig-2",
                        SelectedTextbookId = tb.Id
                    }
                },
                expectedRevision: paused.Revision);

            Assert.Equal(WeekRunStatuses.Completed, completed.Status);
            var item = Assert.Single(completed.Items);
            Assert.Equal(WeekRunItemStatuses.Completed, item.Status);
            using var bundleJson = JsonDocument.Parse(item.SourceBundleJson!);
            Assert.Equal("cat-ambig-2", bundleJson.RootElement.GetProperty("catalogLessonId").GetString());
            Assert.Equal("grounded_pages", bundleJson.RootElement.GetProperty("sourceMode").GetString());
        }

        [Fact]
        public async Task CancelRunAsync_CancelsPausedRunAndActiveInFlightRunCleanly()
        {
            // Part A: Cancel a run paused in awaiting_decisions
            var fixtureBytes = File.ReadAllBytes(LocateRepoFixture("KE_HOACH_DAY_HOC_TUAN_1.docx"));
            var orchestrator = new WeekRunOrchestrator(_db, _storage);

            var paused = await orchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = fixtureBytes,
                FileName = "KE_HOACH_DAY_HOC_TUAN_1.docx",
                Profile = null,
                ForceNew = true
            });
            Assert.Equal(WeekRunStatuses.AwaitingDecisions, paused.Status);

            var cancelledPaused = await orchestrator.CancelRunAsync(paused.Run.Id);
            Assert.Equal(WeekRunStatuses.Cancelled, cancelledPaused.Status);
            Assert.Equal(WeekRunStages.Cancelled, cancelledPaused.Stage);
            Assert.Equal(23, cancelledPaused.Items.Count(i => i.Status == WeekRunItemStatuses.Cancelled));
            Assert.Equal(9, cancelledPaused.Items.Count(i => i.Status == WeekRunItemStatuses.Skipped));

            // Part B: Cancel an active in-flight run mid-generation
            var scheduleBytes = BuildSyntheticScheduleDocx(new[]
            {
                ("Thứ Hai (07/09/2026)", "1", "Toán", "Bài học số 1", string.Empty),
                ("Thứ Ba (08/09/2026)", "2", "Đạo đức", "Bài học số 2", string.Empty)
            });

            var firstCallStarted = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            var seq = 0;
            var blockingAi = new DelegateLessonAiClient(async (prompt, _, _, ct) =>
            {
                var n = Interlocked.Increment(ref seq);
                firstCallStarted.TrySetResult(true);
                if (n == 1)
                {
                    await Task.Delay(TimeSpan.FromSeconds(30), ct).ConfigureAwait(false);
                }
                return BuildSchemaValidMockPlanJson(prompt, n);
            });

            var activeOrchestrator = new WeekRunOrchestrator(_db, _storage, blockingAi);
            var activeTask = activeOrchestrator.StartWeekRunAsync(new WeekRunRequest
            {
                FileBytes = scheduleBytes,
                FileName = "cancel_inflight.docx",
                Profile = CreateCompleteGrade3Profile(),
                ForceNew = true
            });

            await firstCallStarted.Task.WaitAsync(TimeSpan.FromSeconds(15));
            var activeRuns = _db.ListWeekRuns();
            var inFlightRun = activeRuns.First(r => r.Id != paused.Run.Id);

            var cancelResult = await activeOrchestrator.CancelRunAsync(inFlightRun.Id);
            var finalDetail = await activeTask;

            Assert.Equal(WeekRunStatuses.Cancelled, cancelResult.Status);
            Assert.Equal(WeekRunStatuses.Cancelled, finalDetail.Status);
            Assert.All(finalDetail.Items, it => Assert.Equal(WeekRunItemStatuses.Cancelled, it.Status));
        }

        private static TeachingProfileV2 CreateCompleteGrade3Profile()
        {
            var profile = TeachingProfileService.CreateTeachingProfileV2(new TeachingProfileV2
            {
                ProfileId = "test_grade3",
                TeacherName = "Nguyễn Thị Lan",
                SchoolName = "Tiểu học Chu Văn An",
                ClassName = "3A1",
                Grade = 3,
                SchoolYear = "2026-2027",
                DefaultBookSeriesId = "ket-noi-tri-thuc",
                TextbookVolume = 1,
                LibraryPolicy = "library_activity"
            });

            foreach (var subj in TeachingProfileService.DefaultBookSubjects)
            {
                profile.SubjectBooks[subj] = new SubjectBookMapping { Series = "ket-noi-tri-thuc", Volume = 1 };
            }
            profile.SubjectBooks["TNXH"] = new SubjectBookMapping { Series = "ket-noi-tri-thuc", Volume = 1 };
            profile.SubjectBooks["HĐTN"] = new SubjectBookMapping { Series = "ket-noi-tri-thuc", Volume = 1 };
            return profile;
        }

        private void SeedGroundedVietnameseTextbook(
            string textbookId,
            string lessonId,
            string lessonTitle,
            int startPage,
            int endPage,
            string pageContent)
        {
            var tb = _db.CreateTextbook(new TextbookRecord
            {
                Id = textbookId,
                BookSeriesId = "ket-noi-tri-thuc",
                Grade = 3,
                Subject = "Tiếng Việt",
                Volume = 1,
                Title = "Tiếng Việt 3 Tập 1 (Kết nối tri thức)",
                PdfPath = Path.Combine(_storage.Paths.Textbooks, $"{textbookId}.pdf"),
                PageCount = 40,
                IndexStatus = "indexed",
                IndexRevision = 1,
                UnderstandingStatus = "completed"
            });

            var pages = new List<TextbookPageRecord>();
            for (var p = 1; p <= endPage; p++)
            {
                var txt = p >= startPage
                    ? $"{pageContent} (Ngữ liệu mở rộng phần {p - startPage + 1})."
                    : $"Trang giới thiệu chương {p} Tiếng Việt 3.";
                pages.Add(new TextbookPageRecord
                {
                    Id = $"{textbookId}_p{p}",
                    TextbookId = tb.Id,
                    PageNumber = p,
                    PrintedPageNumber = p,
                    TextContent = txt,
                    SearchableText = TeacherUtils.RemoveVietnameseDiacritics(txt).ToLowerInvariant(),
                    ImagePath = string.Empty
                });
            }
            _db.ReplaceTextbookPagesAtomic(tb.Id, pages);
            var currentRev = _db.GetTextbook(tb.Id)!.IndexRevision;

            _db.AddCatalogLesson(new CatalogLessonRecord
            {
                Id = lessonId,
                TextbookId = tb.Id,
                TextbookIndexRevision = currentRev,
                LessonNumber = 3,
                Title = lessonTitle,
                NormalizedTitle = TeacherUtils.RemoveVietnameseDiacritics(lessonTitle).ToLowerInvariant(),
                UnitTitle = "Mái trường mến yêu",
                StartPage = startPage,
                EndPage = endPage,
                Status = "confirmed"
            });
        }

        private void SeedCustomVietnameseTemplate()
        {
            var tplDir = Path.Combine(_sandboxRoot, "custom_templates");
            Directory.CreateDirectory(tplDir);
            var tplPath = Path.Combine(tplDir, "mau_tieng_viet_lop3.docx");

            using (var ms = new MemoryStream())
            {
                using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
                {
                    var main = doc.AddMainDocumentPart();
                    main.Document = new Document(
                        new Body(
                            new Paragraph(new Run(new Text("KẾ HOẠCH BÀI DẠY MÔN {{SUBJECT}}"))),
                            new Paragraph(new Run(new Text("Tên bài học: {{LESSON_TITLE}} ({{LESSON_PART}})"))),
                            new Paragraph(new Run(new Text("I. YÊU CẦU CẦN ĐẠT"))),
                            new Paragraph(new Run(new Text("{{OBJECTIVES}}"))),
                            new Paragraph(new Run(new Text("II. ĐỒ DÙNG DẠY HỌC"))),
                            new Paragraph(new Run(new Text("{{MATERIALS}}"))),
                            new Paragraph(new Run(new Text("III. CÁC HOẠT ĐỘNG DẠY HỌC"))),
                            new Paragraph(new Run(new Text("{{ACTIVITIES}}"))),
                            new Paragraph(new Run(new Text("IV. ĐIỀU CHỈNH SAU BÀI DẠY"))),
                            new Paragraph(new Run(new Text("{{ADJUSTMENTS}}")))));
                    main.Document.Save();
                }
                File.WriteAllBytes(tplPath, ms.ToArray());
            }

            var analyzed = WordTemplateAnalyzer.Analyze(File.ReadAllBytes(tplPath), new TemplateAnalyzeOptions
            {
                TemplateId = "tpl-tv3",
                Filename = "mau_tieng_viet_lop3.docx"
            });

            _db.SaveSubjectTemplate(new SubjectTemplateRecord
            {
                Id = "tpl-tv3",
                Subject = "Tiếng Việt",
                GradeScope = "3",
                Name = "Mẫu Tiếng Việt Lớp 3 chuẩn",
                DocxPath = tplPath,
                IsDefault = 1,
                AnalyzedJson = JsonSerializer.Serialize(analyzed)
            });
        }

        private static byte[] BuildSyntheticScheduleDocx((string Day, string Period, string Subject, string Title, string Adjustment)[] rows)
        {
            using var ms = new MemoryStream();
            using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
            {
                var main = doc.AddMainDocumentPart();
                var body = new Body();
                body.AppendChild(new Paragraph(new Run(new Text("KẾ HOẠCH DẠY HỌC TUẦN 1 (Từ 07/09/2026 đến 11/09/2026)"))));

                var table = new Table();
                table.AppendChild(CreateRow("Thứ / Ngày", "Tiết", "Môn học", "Tên bài dạy", "Điều chỉnh"));
                foreach (var r in rows)
                {
                    table.AppendChild(CreateRow(r.Day, r.Period, r.Subject, r.Title, r.Adjustment));
                }

                body.AppendChild(table);
                main.Document = new Document(body);
                main.Document.Save();
            }
            return ms.ToArray();
        }

        private static TableRow CreateRow(params string[] cells)
        {
            var row = new TableRow();
            foreach (var cellText in cells)
            {
                row.AppendChild(new TableCell(new Paragraph(new Run(new Text(cellText)))));
            }
            return row;
        }

        private static string BuildSchemaValidMockPlanJson(string prompt, int callIndex, int? pageRefHint = null)
        {
            var rawSubject = MatchFirstGroup(prompt, @"(?im)(?:Môn(?:\s+học|\s+dạy)?)\*{0,2}\s*:\s*([^\r\n|;]+)") ?? "Tiếng Việt";
            var rawTitle = MatchFirstGroup(prompt, @"(?im)(?:Tên\s+bài(?:\s+học|\s+dạy)?|Bài\s+học)\*{0,2}\s*:\s*([^\r\n|;]+)") ?? $"Bài học số {callIndex}";
            var subject = rawSubject.Trim('*', ' ', '\t');
            var title = rawTitle.Trim('*', ' ', '\t');
            var isPartTwo = prompt.IndexOf("Tóm tắt các tiết trước", StringComparison.OrdinalIgnoreCase) >= 0 ||
                            Regex.IsMatch(prompt, @"(?i)(?:Phần|Tiết|LessonPart)\*{0,2}\s*[:\-]?\s*T2\b");
            var lessonPart = isPartTwo ? "T2" : "T1";
            var pageSuffix = pageRefHint.HasValue ? $" theo ngữ liệu trang {pageRefHint.Value}" : string.Empty;

            // Keep vocabulary distinctly structured between calls and between T1 vs T2 so PedagogicalQaV2 anti-duplication passes cleanly.
            var phaseTag = isPartTwo ? $"phanMoRongP{callIndex}" : $"phanKhoiTaoP{callIndex}";

            var payload = new
            {
                subject,
                grade = 3,
                bookSeriesId = "ket-noi-tri-thuc",
                lessonTitle = title,
                lessonPart,
                objectives = new
                {
                    generalCompetencies = new[]
                    {
                        $"Giao tiếp hợp tác nhóm đôi khi phân tích nội dung {title} ({phaseTag})."
                    },
                    specificCompetencies = new[]
                    {
                        isPartTwo
                            ? $"Vận dụng kiến thức vừa hình thành từ mạch bài trước để thực hành sáng tạo {title} ({phaseTag})."
                            : $"Nhận biết và diễn đạt rõ trọng tâm mở đầu của bài {title}{pageSuffix} ({phaseTag})."
                    },
                    qualities = new[]
                    {
                        $"Chăm chỉ hoàn thành nhiệm vụ học tập cá nhân trong tiết {lessonPart} ({phaseTag})."
                    },
                    differentiation = new
                    {
                        strugglingStudents = $"Giáo viên gợi mở bằng câu hỏi dẫn từng bước giúp học sinh nắm ý cốt lõi ({phaseTag}).",
                        advancedStudents = $"Khuyến khích học sinh mở rộng liên hệ thực tế lớp học và giải thích lí do lựa chọn ({phaseTag})."
                    }
                },
                materials = new
                {
                    teacher = new[] { $"Phiếu nhiệm vụ học tập mã {phaseTag}", "Bảng phụ minh họa trực quan" },
                    students = new[] { "Vở ghi cá nhân", "Bộ thẻ thảo luận nhóm" }
                },
                activities = BuildUniqueActivitiesForCall(title, phaseTag, pageSuffix, callIndex, isPartTwo),
                postLessonAdjustment = $"Theo dõi mức độ tương tác cặp đôi sau tiết {lessonPart} ({phaseTag})."
            };

            return JsonSerializer.Serialize(payload);
        }

        private static object[] BuildUniqueActivitiesForCall(string title, string tag, string pageSuffix, int callIndex, bool isPartTwo)
        {
            var formats = new[] { "trò chơi thẻ chữ", "trạm học tập", "sơ đồ tư duy", "đóng vai xử lí tình huống", "thiết kế sản phẩm nhỏ", "hỏi đáp tiếp sức" };
            var tools = new[] { "bảng con", "phiếu khảo sát", "bút màu", "thẻ số", "bộ đồ dùng trực quan", "bảng phụ nhóm" };
            var verbs = new[] { "phân tích", "khảo sát", "so sánh", "lắp ghép", "diễn đạt", "mô phỏng" };
            var endings = new[] { "gắn trải nghiệm gia đình", "áp dụng tại góc học tập", "chia sẻ trước tổ trưởng", "tự đánh giá bằng bảng tiêu chí", "trình bày qua mô hình giấy", "kết nối tình huống thực tiễn" };

            var f1 = formats[callIndex % formats.Length];
            var f2 = formats[(callIndex + 2) % formats.Length];
            var tool = tools[(callIndex + 1) % tools.Length];
            var verb = verbs[(callIndex + 3) % verbs.Length];
            var end = endings[(callIndex + 4) % endings.Length];
            var ctxNote = isPartTwo ? $"nối tiếp kết quả lượt {callIndex}" : $"tiếp cận mạch đầu tiên lượt {callIndex}";

            return new object[]
            {
                new
                {
                    id = "ACT-1",
                    title = $"Mở đầu qua {f1} số {callIndex}",
                    phase = "Khởi động",
                    durationMinutes = 5,
                    objective = $"Khơi gợi vốn sống {ctxNote} cho nội dung {title}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cả lớp",
                    teacherActions = $"Đưa bức tranh gợi mở kết hợp {f1} để cả lớp {verb} hiện tượng quen thuộc ({tag}).",
                    studentActions = $"Dùng {tool} ghi nhanh cảm nhận cá nhân trong lượt {callIndex} rồi trao đổi ngang hàng ({tag}).",
                    questions = new[] { $"Ở lượt {callIndex}, em phát hiện điểm mới nào qua {f1}?" },
                    product = $"Ghi chú mở đầu ngắn trên {tool} tại chặng {callIndex}.",
                    assessment = $"Nhận diện tốc độ phản hồi của từng dãy bàn ở bước {callIndex}.",
                    differentiationActions = $"Gợi ý riêng bằng hình ảnh minh họa số {callIndex} cho học sinh trầm."
                },
                new
                {
                    id = "ACT-2",
                    title = $"Khám phá trọng tâm qua {f2} số {callIndex}",
                    phase = "Hình thành kiến thức mới",
                    durationMinutes = 10,
                    objective = $"Rút ra đơn vị tri thức thứ {callIndex} của bài {title}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Nhóm đôi",
                    teacherActions = $"Phát bộ ngữ liệu chặng {callIndex}{pageSuffix} yêu cầu các cặp cùng {verb} và gạch dưới chi tiết chính ({ctxNote}).",
                    studentActions = $"Đọc thầm, đối chiếu từng mục với bạn bên cạnh bằng {tool} và hoàn thành sơ đồ số {callIndex}.",
                    questions = new[] { $"Theo nhiệm vụ {callIndex}, chi tiết cốt lõi nằm ở đoạn nào?" },
                    product = $"Bản tổng hợp phát hiện số {callIndex} theo cấu trúc riêng.",
                    assessment = $"Mời hai cặp đại diện đọc kết quả chặng {callIndex} để kiểm chứng chéo.",
                    differentiationActions = $"Bổ sung câu hỏi suy luận mức {callIndex} cho cặp làm nhanh."
                },
                new
                {
                    id = "ACT-3",
                    title = $"Thực hành chuyên sâu chặng {callIndex}",
                    phase = "Luyện tập",
                    durationMinutes = 12,
                    objective = $"Củng cố thao tác giải quyết nhiệm vụ {callIndex}",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cá nhân và nhóm bốn",
                    teacherActions = $"Điều phối thử thách thứ {callIndex} sử dụng {f2}, nhấn mạnh cách kiểm tra kết quả trên {tool}.",
                    studentActions = $"Tự thực hiện nhiệm vụ {callIndex}, ghi chép rõ cách làm và góp ý cho bạn cùng tổ ({tag}).",
                    questions = new[] { $"Bước nào trong nhiệm vụ {callIndex} giúp em làm chính xác nhất?" },
                    product = $"Bài hoàn thiện mẫu số {callIndex} trên {tool}.",
                    assessment = $"Kiểm tra xác suất hoàn thành đúng yêu cầu ở trạm {callIndex}.",
                    differentiationActions = $"Đến trực tiếp hướng dẫn thao tác tay với em còn lúng túng ở bước {callIndex}."
                },
                new
                {
                    id = "ACT-4",
                    title = $"Mở rộng và {end} số {callIndex}",
                    phase = "Vận dụng",
                    durationMinutes = 8,
                    objective = $"Áp dụng mạch kiến thức chặng {callIndex} vào đời sống",
                    objectiveIds = new[] { "OBJ-1" },
                    organization = "Cả lớp",
                    teacherActions = $"Tổ chức cho học sinh liên hệ thực tiễn lớp học thông qua {end} kết thúc chặng {callIndex}.",
                    studentActions = $"Nêu một ví dụ cụ thể theo hướng {end} và lắng nghe bạn khác nhận xét bổ sung.",
                    questions = new[] { $"Sau chặng {callIndex}, em sẽ thực hiện điều gì ngay tối nay?" },
                    product = $"Thông điệp ứng dụng số {callIndex} của từng cá nhân.",
                    assessment = $"Ghi nhận thái độ chủ động qua sản phẩm {callIndex}.",
                    differentiationActions = $"Khuyến khích viết thêm hai câu minh họa thực tế tại nhà số {callIndex}."
                }
            };
        }

        private static string? MatchFirstGroup(string input, string pattern)
        {
            var m = Regex.Match(input ?? string.Empty, pattern);
            return m.Success && m.Groups.Count > 1 ? m.Groups[1].Value : null;
        }

        private static bool PromptContainsLessonTitle(string prompt, string? lessonTitle)
        {
            if (string.IsNullOrWhiteSpace(prompt) || string.IsNullOrWhiteSpace(lessonTitle)) return false;
            return prompt.IndexOf(lessonTitle!, StringComparison.OrdinalIgnoreCase) >= 0;
        }

        private static string? ExtractJsonString(string json, string propName)
        {
            using var doc = JsonDocument.Parse(json);
            return doc.RootElement.TryGetProperty(propName, out var p) && p.ValueKind == JsonValueKind.String
                ? p.GetString()
                : null;
        }

        private static int ExtractJsonInt(string json, string propName)
        {
            using var doc = JsonDocument.Parse(json);
            return doc.RootElement.TryGetProperty(propName, out var p) && p.ValueKind == JsonValueKind.Number
                ? p.GetInt32()
                : 0;
        }

        private static string LocateRepoFixture(string fileName)
        {
            var dir = AppContext.BaseDirectory;
            for (var i = 0; i < 8; i++)
            {
                var candidate = Path.Combine(dir, "test", "fixtures", "lesson-plan", fileName);
                if (File.Exists(candidate))
                {
                    return candidate;
                }
                var parent = Directory.GetParent(dir);
                if (parent == null) break;
                dir = parent.FullName;
            }
            throw new FileNotFoundException($"Could not locate fixture: {fileName}");
        }
    }
}
