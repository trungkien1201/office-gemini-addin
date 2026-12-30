using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Qa;
using AiOffice.Core.Teacher.Strategies;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace AiOffice.Tests.Teacher;

public sealed class GeneratorQaTests
{
    private static TeachingProfileV2 CreateSampleProfile()
    {
        var profile = TeachingProfileService.MigrateTeachingProfileV1ToV2(3, "ket-noi-tri-thuc");
        profile.TeacherName = "Cô Nguyễn Thu Trang";
        profile.Teacher = "Cô Nguyễn Thu Trang";
        profile.SchoolName = "Trường Tiểu học Lê Văn Tám";
        profile.School = "Trường Tiểu học Lê Văn Tám";
        profile.ClassName = "3A1";
        profile.Locality = "Bắc Ninh";
        profile.Province = "Bắc Ninh";
        profile.DefaultDuration = 35;
        return TeachingProfileService.CreateTeachingProfileV2(profile);
    }

    [Fact]
    public void BuildLessonGroups_GroupsMultiPeriodSameTitle_SiblingReinforcement_AndLibraryLessons()
    {
        var profile = CreateSampleProfile();

        var items = new List<BlueprintScheduleItemInput>
        {
            new BlueprintScheduleItemInput
            {
                Id = "tv-t2",
                CanonicalSubject = "Tiếng Việt",
                OriginalSubject = "Tiếng Việt",
                NormalizedLessonTitle = "Ngày gặp lại",
                LessonNumber = 1,
                LessonPart = "T2",
                LessonType = "reading",
                DayOfWeek = "Thứ Hai",
                TeachingDate = "2026-09-07",
                SchedulePeriod = 2
            },
            new BlueprintScheduleItemInput
            {
                Id = "tv-t1",
                CanonicalSubject = "Tiếng Việt",
                OriginalSubject = "Tiếng Việt",
                NormalizedLessonTitle = "Ngày gặp lại",
                LessonNumber = 1,
                LessonPart = "T1",
                LessonType = "reading",
                DayOfWeek = "Thứ Hai",
                TeachingDate = "2026-09-07",
                SchedulePeriod = 1
            },
            new BlueprintScheduleItemInput
            {
                Id = "tv-tc",
                CanonicalSubject = "Tiếng Việt",
                OriginalSubject = "Tiếng Việt (TC)",
                NormalizedLessonTitle = "Luyện đọc: Ngày gặp lại",
                LessonPart = "T3",
                LessonType = "reading_practice",
                Tags = new List<string> { "TC" },
                DayOfWeek = "Thứ Tư",
                TeachingDate = "2026-09-09",
                SchedulePeriod = 4
            },
            new BlueprintScheduleItemInput
            {
                Id = "toan-1",
                CanonicalSubject = "Toán",
                OriginalSubject = "Toán",
                NormalizedLessonTitle = "Ôn tập các số đến 1000",
                LessonNumber = 1,
                LessonPart = "T1",
                LessonType = "concept",
                DayOfWeek = "Thứ Hai",
                TeachingDate = "2026-09-07",
                SchedulePeriod = 3
            },
            new BlueprintScheduleItemInput
            {
                Id = "toan-tc",
                CanonicalSubject = "Toán",
                OriginalSubject = "Toán (TC)",
                NormalizedLessonTitle = "Luyện tập chung",
                LessonType = "reinforcement",
                Tags = new List<string> { "TC" },
                DayOfWeek = "Thứ Tư",
                TeachingDate = "2026-09-09",
                SchedulePeriod = 5
            },
            new BlueprintScheduleItemInput
            {
                Id = "toan-future",
                CanonicalSubject = "Toán",
                OriginalSubject = "Toán",
                NormalizedLessonTitle = "Ôn tập phép cộng",
                LessonNumber = 2,
                LessonPart = "T1",
                LessonType = "concept",
                DayOfWeek = "Thứ Sáu",
                TeachingDate = "2026-09-11",
                SchedulePeriod = 1
            },
            new BlueprintScheduleItemInput
            {
                Id = "lib-1",
                CanonicalSubject = "Thư viện",
                OriginalSubject = "Thư viện",
                NormalizedLessonTitle = "Đọc sách thư viện",
                LessonPart = "T1",
                LessonType = "library_activity",
                DayOfWeek = "Thứ Ba",
                TeachingDate = "2026-09-08",
                SchedulePeriod = 4
            },
            new BlueprintScheduleItemInput
            {
                Id = "lib-2",
                CanonicalSubject = "Thư viện",
                OriginalSubject = "Thư viện",
                NormalizedLessonTitle = "Đọc sách thư viện",
                LessonPart = "T2",
                LessonType = "library_activity",
                DayOfWeek = "Thứ Năm",
                TeachingDate = "2026-09-10",
                SchedulePeriod = 4
            },
            new BlueprintScheduleItemInput
            {
                Id = "en-skip",
                CanonicalSubject = "Tiếng Anh",
                OriginalSubject = "Tiếng Anh",
                NormalizedLessonTitle = "Unit 1",
                IsSpecialist = true,
                GenerationPolicy = "SKIP_SPECIALIST",
                DayOfWeek = "Thứ Hai",
                TeachingDate = "2026-09-07",
                SchedulePeriod = 4
            }
        };

        var built = WeekBlueprintBuilder.BuildLessonGroups(items, profile);

        Assert.False(built.DependencyGraph.ContainsKey("en-skip"));

        var tvGroup = built.LessonGroups.FirstOrDefault(g => g.CanonicalSubject == "Tiếng Việt");
        Assert.NotNull(tvGroup);
        Assert.Equal(3, tvGroup!.Items.Count);
        Assert.Equal(new[] { "tv-t1", "tv-t2", "tv-tc" }, tvGroup.Items.Select(i => i.Id).ToArray());
        Assert.Equal(3, tvGroup.PartAllocations.Count);
        Assert.Null(tvGroup.PartAllocations[0].PreviousPartKey);
        Assert.Equal("T1", tvGroup.PartAllocations[1].PreviousPartKey);
        Assert.Equal("T2", tvGroup.PartAllocations[2].PreviousPartKey);
        Assert.Equal("T2", tvGroup.PreviousPartKey);
        Assert.Contains("Ngày gặp lại", tvGroup.SharedContentSummary);
        Assert.Contains("tv-t1", built.DependencyGraph["tv-t2"].DependsOn);
        Assert.Equal(2, built.DependencyGraph["tv-tc"].ContentNotToRepeat.Count);

        var toanTcNode = built.DependencyGraph["toan-tc"];
        Assert.Contains("toan-1", toanTcNode.DependsOn);
        Assert.DoesNotContain("toan-future", toanTcNode.DependsOn);
        Assert.Equal("T1", toanTcNode.PreviousPartKey);

        var libGroup = built.LessonGroups.FirstOrDefault(g => g.CanonicalSubject == "Thư viện");
        Assert.NotNull(libGroup);
        Assert.Equal(2, libGroup!.PartAllocations.Count);
        Assert.Equal("T1", libGroup.PartAllocations[1].PreviousPartKey);

        var weekBp = WeekBlueprintBuilder.CreateWeekBlueprint(items, profile, weekId: "week-1", weekNumber: 1, startDate: "2026-09-07", endDate: "2026-09-11");
        Assert.Equal("week-blueprint-v2", weekBp.SchemaVersion);
        Assert.Single(weekBp.ExcludedItems);
        Assert.Equal("en-skip", weekBp.ExcludedItems[0].Id);
        Assert.Equal(3, weekBp.KnowledgeMap["Tiếng Việt"].TotalPeriods);
    }

    [Fact]
    public void LessonStrategyRegistry_ResolvesAll11Strategies_AndMatchesDurationByType()
    {
        Assert.Equal(11, LessonStrategyRegistry.CoreStrategies.Count);

        var profile = CreateSampleProfile();
        profile.DurationByType["reading"] = 40;
        profile.DurationByType["review"] = 45;

        var cases = new (BlueprintScheduleItemInput Item, string ExpectedType)[]
        {
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "reading", NormalizedLessonTitle = "Ngày gặp lại" }, "reading"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "spelling_listen_write", NormalizedLessonTitle = "Nghe-viết: Em yêu mùa hè" }, "spelling_listen_write"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "vocabulary_grammar", NormalizedLessonTitle = "Luyện từ và câu: Từ chỉ sự vật" }, "vocabulary_grammar"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "writing", NormalizedLessonTitle = "Viết đoạn văn" }, "writing"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "speaking_listening", NormalizedLessonTitle = "Nói và nghe: Kể về kỳ nghỉ" }, "speaking_listening"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tiếng Việt", LessonType = "storytelling", NormalizedLessonTitle = "Kể chuyện: Sự tích hoa cúc" }, "storytelling"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Toán", LessonType = "concept", NormalizedLessonTitle = "Bảng nhân 6" }, "concept"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Toán", LessonType = "practice", NormalizedLessonTitle = "Luyện tập" }, "practice"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Toán", LessonType = "review", NormalizedLessonTitle = "Ôn tập học kì" }, "practice"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Toán", OriginalSubject = "Toán (TC)", LessonType = "reinforcement", Tags = new List<string> { "TC" } }, "reinforcement"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "TNXH", LessonType = "discovery", NormalizedLessonTitle = "Họ hàng nội ngoại" }, "discovery"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Đạo đức", LessonType = "moral_discovery", NormalizedLessonTitle = "Ham học hỏi" }, "moral_discovery"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Công nghệ", LessonType = "technology_discovery", NormalizedLessonTitle = "Tự nhiên và công nghệ" }, "technology_discovery"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "HĐTN", LessonType = "flag_ceremony", NormalizedLessonTitle = "Sinh hoạt dưới cờ" }, "thematic_activity"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Thư viện", LessonType = "library_activity", NormalizedLessonTitle = "Đọc sách thư viện" }, "library_activity"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "TNXH", LessonType = "integrated_stem", ParsedAdjustments = new ParsedAdjustmentInfo { Type = "stem", Topic = "Cây gia đình" } }, "integrated_stem"),
            (new BlueprintScheduleItemInput { CanonicalSubject = "Tin học", NormalizedLessonTitle = "Làm quen máy tính" }, "concept")
        };

        foreach (var (item, expectedType) in cases)
        {
            var strategy = LessonStrategyRegistry.ResolveStrategy(item, profile);
            Assert.Equal(expectedType, strategy.Type);
            Assert.Contains("Yêu cầu cần đạt", strategy.ExpectedSections);
            Assert.Contains("Đồ dùng", strategy.ExpectedSections);
            Assert.Contains("Điều chỉnh sau bài dạy", strategy.ExpectedSections);

            var phases = strategy.ResolvePhases(item.LessonType, profile);
            Assert.True(phases.Count >= 3);
            var expectedDuration = item.LessonType == "reading" ? 40 : (item.LessonType == "review" ? 45 : 35);
            Assert.Equal(expectedDuration, phases.Sum(p => p.SuggestedDuration));

            var instructions = strategy.BuildPedagogicalInstructions(new StrategyPromptContext { Item = item, Profile = profile });
            Assert.False(string.IsNullOrWhiteSpace(instructions));
        }
    }

    [Fact]
    public void PedagogicalQaV2_CatchesWrongArithmetic_IncludingCommaDecimals_AndIgnoresValidEquations()
    {
        var plan = LessonPlanGeneratorV2.BuildSyntheticPlan(
            new BlueprintScheduleItemInput
            {
                Id = "math-1",
                CanonicalSubject = "Toán",
                NormalizedLessonTitle = "Phép tính lớp 3",
                LessonType = "concept"
            },
            CreateSampleProfile());

        plan.Activities[0].TeacherActions = "Giáo viên đưa phép tính 7 + 5 = 13 và phép tính thập phân 5,5 + 2,5 = 9.";
        plan.Activities[1].StudentActions = "Học sinh tính 4 x 7 = 26 và chia 24 ÷ 4 = 7.";
        plan.Activities[2].Product = "Phép tính đúng: 120 + 350 = 470, 5,5 + 2,5 = 8, 17 : 3 = 5 (dư 2), và Bài 1: 5 = 2 + 3.";

        var report = PedagogicalQaV2.Validate(plan, new QaContext { ExpectedDurationMinutes = 35 });

        Assert.False(report.Passed);
        var mathErrors = report.Errors.Where(e => e.Code == PedagogicalQaV2.ErrorArithmeticMismatch).ToList();
        Assert.Equal(4, mathErrors.Count);
        Assert.Contains(mathErrors, e => e.Expression == "7 + 5 = 13" && e.ExpectedResult == "12");
        Assert.Contains(mathErrors, e => e.Expression == "5,5 + 2,5 = 9" && e.ExpectedResult == "8");
        Assert.Contains(mathErrors, e => e.Expression == "4 x 7 = 26" && e.ExpectedResult == "28");
        Assert.Contains(mathErrors, e => e.Expression == "24 ÷ 4 = 7" && e.ExpectedResult == "6");
    }

    [Fact]
    public void PedagogicalQaV2_CatchesBlacklistedGenericFillerPhrases_AndAllowsSpecificListening()
    {
        var plan = LessonPlanGeneratorV2.BuildSyntheticPlan(
            new BlueprintScheduleItemInput
            {
                Id = "tv-1",
                CanonicalSubject = "Tiếng Việt",
                NormalizedLessonTitle = "Ngày gặp lại",
                LessonType = "reading"
            },
            CreateSampleProfile());

        plan.Objectives.SpecificCompetencies.Add("Phát triển toàn diện nhân cách cho học sinh.");
        plan.Activities[0].TeacherActions = "GV hướng dẫn, HS thực hiện và giáo viên giảng giải lý thuyết.";
        plan.Activities[0].StudentActions = "Học sinh lắng nghe và ghi chép thụ động vào vở.";
        plan.Activities[1].TeacherActions = "GV nhận xét chung rồi GV gọi một số HS trả lời.";
        plan.Activities[1].StudentActions = "HS làm theo hướng dẫn của GV và cả lớp lắng nghe.";
        plan.Activities[2].StudentActions = "Cả lớp lắng nghe bạn Lan đọc đoạn 1 và nêu nhận xét.";

        var report = PedagogicalQaV2.Validate(plan, new QaContext { ExpectedDurationMinutes = 35 });

        Assert.False(report.Passed);
        var genericErrors = report.Errors.Where(e => e.Code == PedagogicalQaV2.ErrorGenericPhrase).ToList();
        Assert.Contains(genericErrors, e => e.Phrase == "GV hướng dẫn, HS thực hiện");
        Assert.Contains(genericErrors, e => e.Phrase == "HS làm theo hướng dẫn của GV");
        Assert.Contains(genericErrors, e => e.Phrase == "GV nhận xét chung");
        Assert.Contains(genericErrors, e => e.Phrase == "GV gọi một số HS trả lời");
        Assert.Contains(genericErrors, e => e.Phrase == "Cả lớp lắng nghe");
        Assert.Contains(genericErrors, e => e.Phrase == "giáo viên giảng giải");
        Assert.Contains(genericErrors, e => e.Phrase == "học sinh lắng nghe và ghi chép thụ động");
        Assert.Contains(genericErrors, e => e.Phrase == "phát triển toàn diện nhân cách");
        Assert.DoesNotContain(genericErrors, e => e.ActivityId == plan.Activities[2].Id);
    }

    [Fact]
    public void PedagogicalQaV2_NormalizesMathOperatorSpacing_AndRepairsDeterministicErrorsInTwoRoundsOrLess()
    {
        var plan = LessonPlanGeneratorV2.BuildSyntheticPlan(
            new BlueprintScheduleItemInput
            {
                Id = "math-repair",
                CanonicalSubject = "Toán",
                NormalizedLessonTitle = "Phép cộng trong phạm vi 100",
                LessonType = "concept"
            },
            CreateSampleProfile());

        plan.Activities[0].DurationMinutes = 12; // Break duration sum (35 -> 42)
        plan.Activities[0].TeacherActions = "GV hướng dẫn, HS thực hiện tính 6+4=10 trong khoảng 10-15 phút và kiểm tra 7+5=13.";
        plan.Activities[1].StudentActions = "HS làm theo yêu cầu của GV với phép tính 5,5+2,5=9.";

        var report = PedagogicalQaV2.ValidateAndRepair(plan, new QaContext { ExpectedDurationMinutes = 35 }, maxRounds: 2);

        Assert.True(report.Passed);
        Assert.False(report.NeedsAiRepair);
        Assert.True(report.RepairRoundsExecuted >= 1 && report.RepairRoundsExecuted <= 2);
        Assert.NotEmpty(report.AppliedAutoFixes);

        Assert.Contains("6 + 4 = 10", plan.Activities[0].TeacherActions);
        Assert.Contains("10-15", plan.Activities[0].TeacherActions);
        Assert.Contains("7 + 5 = 12", plan.Activities[0].TeacherActions);
        Assert.DoesNotContain("GV hướng dẫn, HS thực hiện", plan.Activities[0].TeacherActions);
        Assert.Contains("5,5 + 2,5 = 8", plan.Activities[1].StudentActions);
        Assert.DoesNotContain("HS làm theo yêu cầu của GV", plan.Activities[1].StudentActions);
        Assert.Equal(35, plan.Activities.Sum(a => a.DurationMinutes));
    }

    [Fact]
    public void PedagogicalQaV2_FlagsPlaceholders_MissingColumns_AndPreviousPartDuplication_AsNeedsAiRepair()
    {
        var plan = LessonPlanGeneratorV2.BuildSyntheticPlan(
            new BlueprintScheduleItemInput
            {
                Id = "tv-t2",
                CanonicalSubject = "Tiếng Việt",
                NormalizedLessonTitle = "Ngày gặp lại",
                LessonPart = "T2",
                LessonType = "reading"
            },
            CreateSampleProfile(),
            blueprintNode: new LessonDependencyNode
            {
                GroupKey = "tieng-viet_ngay-gap-lai",
                SequenceIndex = 2,
                TotalInGroup = 2,
                PreviousPartKey = "T1",
                ContinuityDirective = "Kế thừa phần T1"
            });

        plan.Activities[0].TeacherActions = "TODO: bổ sung hoạt động {{ten_bai}} tại [Điền nội dung].";
        plan.Activities[1].StudentActions = string.Empty;
        plan.Activities[2].TeacherActions = "Giáo viên đọc mẫu toàn bộ bài thơ Ngày gặp lại và chia đoạn luyện đọc từ khó cho học sinh.";

        var qaContext = new QaContext
        {
            ExpectedDurationMinutes = 35,
            BlueprintNode = new LessonDependencyNode { SequenceIndex = 2, TotalInGroup = 2, PreviousPartKey = "T1" },
            PreviousParts = new List<PreviousPartContext>
            {
                new PreviousPartContext
                {
                    LessonPart = "T1",
                    Title = "Ngày gặp lại",
                    ActivityBodyCorpus = "Giáo viên đọc mẫu toàn bộ bài thơ Ngày gặp lại và chia đoạn luyện đọc từ khó cho học sinh."
                }
            }
        };

        var report = PedagogicalQaV2.ValidateAndRepair(plan, qaContext, maxRounds: 2);

        Assert.False(report.Passed);
        Assert.True(report.NeedsAiRepair);
        Assert.Contains(report.Errors, e => e.Code == PedagogicalQaV2.ErrorPlaceholderLeakage);
        Assert.Contains(report.Errors, e => e.Code == PedagogicalQaV2.ErrorMissingStudentColumn);
        Assert.Contains(report.Errors, e => e.Code == PedagogicalQaV2.ErrorPreviousPartDuplication);
    }

    [Fact]
    public async Task LessonPlanGeneratorV2_EndToEndMockAi_RunsAtMostOneAiRepairRound_AndRendersValidDocxBytes()
    {
        var profile = CreateSampleProfile();
        var item = new BlueprintScheduleItemInput
        {
            Id = "sched-math-1",
            CanonicalSubject = "Toán",
            OriginalSubject = "Toán",
            NormalizedLessonTitle = "Ôn tập các số đến 1000",
            LessonNumber = 1,
            LessonPart = "T1",
            LessonType = "concept",
            DayOfWeek = "Thứ Hai",
            TeachingDate = "2026-09-07",
            SchedulePeriod = 2
        };

        var sourceBundle = new GeneratorSourceBundleInput
        {
            Subject = "Toán",
            TextbookId = "tb-toan-3",
            CatalogLessonId = "cat-1",
            StartPage = 6,
            EndPage = 7,
            PageExcerpts = new List<SourcePageExcerpt>
            {
                new SourcePageExcerpt
                {
                    PageNumber = 6,
                    PrintedPageNumber = 6,
                    Text = "Bài 1: Đọc, viết các số có ba chữ số. Ví dụ: 300 + 20 + 5 = 325."
                }
            }
        };

        var blueprintNode = new LessonDependencyNode
        {
            GroupKey = "toan_bai_1_on-tap-cac-so-den-1000",
            SequenceIndex = 1,
            TotalInGroup = 2,
            ContinuityDirective = "Khởi động tiếp cận bài mới"
        };

        var calls = 0;
        var capturedPrompts = new List<string>();
        var aiClient = new DelegateLessonAiClient((prompt, _, _) =>
        {
            calls++;
            capturedPrompts.Add(prompt);

            if (calls == 1)
            {
                // First AI output has placeholder leakage + wrong arithmetic + unnormalized spacing + generic phrase + bad duration
                var flawedJson = JsonSerializer.Serialize(new
                {
                    subject = "Toán",
                    grade = 3,
                    bookSeriesId = "ket-noi-tri-thuc",
                    lessonTitle = "Ôn tập các số đến 1000",
                    lessonPart = "T1",
                    durationMinutes = 35,
                    objectives = new
                    {
                        generalCompetencies = new[] { "Năng lực tự chủ, tự học và hợp tác." },
                        specificCompetencies = new[] { "Đọc, viết và so sánh được các số đến 1000." },
                        qualities = new[] { "Chăm chỉ", "Trung thực" },
                        differentiation = new
                        {
                            strugglingStudents = "Hỗ trợ bảng trăm trực quan cho học sinh đọc chậm.",
                            advancedStudents = "Thử thách tìm số lớn nhất có ba chữ số khác nhau."
                        }
                    },
                    materials = new
                    {
                        teacher = new[] { "SGK Toán 3", "Thẻ số trăm, chục, đơn vị" },
                        students = new[] { "SGK Toán 3", "Bảng con" }
                    },
                    activities = new[]
                    {
                        new
                        {
                            id = "ACT-1",
                            title = "Khởi động",
                            phase = "khoi_dong",
                            durationMinutes = 10,
                            objective = "Ôn lại số tròn trăm.",
                            objectiveIds = new[] { "OBJ-1" },
                            organization = "Cả lớp",
                            teacherActions = "GV hướng dẫn, HS thực hiện phép tính 6+4=10.",
                            studentActions = "Học sinh viết kết quả vào bảng con.",
                            questions = new[] { "Số 325 gồm mấy trăm, mấy chục, mấy đơn vị?" },
                            product = "Kết quả 7 + 5 = 13 và [Điền đáp án].",
                            assessment = "Nhận xét qua bảng con.",
                            differentiationActions = "Hỗ trợ học sinh đọc số."
                        },
                        new
                        {
                            id = "ACT-2",
                            title = "Khám phá và Luyện tập",
                            phase = "kham_pha",
                            durationMinutes = 15,
                            objective = "Củng cố cấu tạo số.",
                            objectiveIds = new[] { "OBJ-1", "OBJ-2" },
                            organization = "Nhóm đôi",
                            teacherActions = "Giáo viên giao phiếu bài tập số 1 trong SGK.",
                            studentActions = "Học sinh thảo luận nhóm đôi hoàn thành bảng cấu tạo số.",
                            questions = new[] { "300 + 20 + 5 bằng bao nhiêu?" },
                            product = "300 + 20 + 5 = 325.",
                            assessment = "Kiểm tra chéo giữa hai bàn.",
                            differentiationActions = "Giao thêm câu đố mở rộng cho học sinh khá."
                        }
                    }
                });

                return Task.FromResult("```json\n" + flawedJson + "\n```");
            }

            // Second call = 1-round AI repair returns clean JSON without placeholders
            var repairedJson = JsonSerializer.Serialize(new
            {
                subject = "Toán",
                grade = 3,
                bookSeriesId = "ket-noi-tri-thuc",
                lessonTitle = "Ôn tập các số đến 1000",
                lessonPart = "T1",
                durationMinutes = 35,
                objectives = new
                {
                    generalCompetencies = new[] { "Năng lực tự chủ, tự học và hợp tác nhóm." },
                    specificCompetencies = new[] { "Đọc, viết và phân tích cấu tạo các số đến 1000." },
                    qualities = new[] { "Chăm chỉ", "Trung thực" },
                    differentiation = new
                    {
                        strugglingStudents = "Hỗ trợ mô hình khối lập phương trực quan cho học sinh đọc chậm.",
                        advancedStudents = "Thử thách tìm số lớn nhất có ba chữ số khác nhau."
                    }
                },
                materials = new
                {
                    teacher = new[] { "SGK Toán 3", "Thẻ số trăm, chục, đơn vị" },
                    students = new[] { "SGK Toán 3", "Bảng con" }
                },
                activities = new[]
                {
                    new
                    {
                        id = "ACT-1",
                        title = "Khởi động",
                        phase = "khoi_dong",
                        durationMinutes = 5,
                        objective = "Ôn lại số tròn trăm và phép cộng nhẩm.",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Cả lớp",
                        teacherActions = "Giáo viên tổ chức trò chơi 'Truyền điện' với phép tính 6+4=10.",
                        studentActions = "Học sinh đọc nối tiếp kết quả 6 + 4 = 10 và viết vào bảng con.",
                        questions = new[] { "Số 325 gồm mấy trăm, mấy chục, mấy đơn vị?" },
                        product = "Học sinh tính đúng 7 + 5 = 12 và 6 + 4 = 10.",
                        assessment = "Quan sát tốc độ giơ bảng con của học sinh.",
                        differentiationActions = "Gợi ý hàng chục trước cho học sinh còn chậm."
                    },
                    new
                    {
                        id = "ACT-2",
                        title = "Khám phá",
                        phase = "kham_pha",
                        durationMinutes = 15,
                        objective = "Nhận biết cấu tạo thập phân số có ba chữ số.",
                        objectiveIds = new[] { "OBJ-1" },
                        organization = "Nhóm đôi",
                        teacherActions = "Giáo viên gắn bảng trăm, chục, đơn vị và yêu cầu phân tích số 325.",
                        studentActions = "Học sinh thao tác thẻ số theo cặp và nêu cấu tạo 325 = 300 + 20 + 5.",
                        questions = new[] { "Chữ số 3 ở hàng nào và có giá trị bằng bao nhiêu?" },
                        product = "Bảng phân tích số 325 = 300 + 20 + 5.",
                        assessment = "Nhận xét phần trình bày của đại diện hai nhóm.",
                        differentiationActions = "Cho học sinh khá tự nêu thêm 2 ví dụ số ba chữ số."
                    },
                    new
                    {
                        id = "ACT-3",
                        title = "Luyện tập và Vận dụng",
                        phase = "luyen_tap",
                        durationMinutes = 15,
                        objective = "Thực hành đọc viết số qua bài tập SGK.",
                        objectiveIds = new[] { "OBJ-2" },
                        organization = "Cá nhân",
                        teacherActions = "Giáo viên yêu cầu làm Bài 1 SGK và đổi vở kiểm tra chéo.",
                        studentActions = "Học sinh làm bài vào vở ô li và nhận xét bài làm của bạn.",
                        questions = new[] { "Khi đọc số có ba chữ số ta đọc từ hàng nào trước?" },
                        product = "Hoàn thành chính xác bảng đọc, viết số trong vở.",
                        assessment = "Chấm nhanh 5 vở đại diện và chốt lại quy tắc đọc số.",
                        differentiationActions = "Hỗ trợ học sinh chưa nhớ thứ tự hàng trăm, chục, đơn vị."
                    }
                }
            });

            return Task.FromResult(repairedJson);
        });

        var generator = new LessonPlanGeneratorV2(aiClient);
        var dto = await generator.GenerateAsync(
            item,
            profile,
            sourceBundle,
            blueprintNode,
            new LessonGenerationOptions
            {
                GenerateDocxBytes = true,
                PreviousSessionSummaries = new List<PreviousPartContext>
                {
                    new PreviousPartContext { LessonPart = "T0", Title = "Chuẩn bị", Summary = "Ôn số có hai chữ số." }
                }
            });

        Assert.Equal(2, calls);
        Assert.Contains("<SOURCE_PAGE page=\"6\">", capturedPrompts[0]);
        Assert.Contains("Cô Nguyễn Thu Trang", capturedPrompts[0]);
        Assert.Contains("Trường Tiểu học Lê Văn Tám", capturedPrompts[0]);
        Assert.Contains("3A1", capturedPrompts[0]);
        Assert.Contains("Bắc Ninh", capturedPrompts[0]);
        Assert.Contains("PLACEHOLDER_LEAKAGE", capturedPrompts[1]);

        Assert.True(dto.QaReport.Passed);
        Assert.True(dto.AiRepairUsed);
        Assert.True(dto.Plan.Metadata.AiRepairAttempted);
        Assert.True(dto.Plan.Metadata.QaSummary.MathVerified);
        Assert.True(dto.Plan.Metadata.QaSummary.GenericPhrasesClean);
        Assert.True(dto.Plan.Metadata.QaSummary.DurationVerified);
        Assert.True(dto.Plan.Metadata.QaSummary.PlaceholdersClean);
        Assert.Equal(35, dto.Plan.Activities.Sum(a => a.DurationMinutes));
        Assert.Contains("6 + 4 = 10", dto.Plan.Activities[0].TeacherActions);
        Assert.Equal("textbook", dto.Plan.Metadata.GroundingMode);

        // Verify valid OpenXML DOCX bytes
        Assert.NotNull(dto.DocxBytes);
        Assert.True(dto.DocxBytes!.Length > 500);
        Assert.Equal((byte)'P', dto.DocxBytes[0]);
        Assert.Equal((byte)'K', dto.DocxBytes[1]);

        using var ms = new MemoryStream(dto.DocxBytes);
        using var doc = WordprocessingDocument.Open(ms, false);
        var body = doc.MainDocumentPart!.Document!.Body!;
        var fullText = string.Join(" ", body.Descendants<Text>().Select(t => t.Text));
        Assert.Contains("KẾ HOẠCH BÀI DẠY", fullText);
        Assert.Contains("Ôn tập các số đến 1000", fullText);
        Assert.Contains("Cô Nguyễn Thu Trang", fullText);
        Assert.Contains("I. YÊU CẦU CẦN ĐẠT", fullText);
        Assert.Contains("IV. ĐIỀU CHỈNH SAU BÀI DẠY", fullText);
    }

    [Fact]
    public async Task LessonPlanGeneratorV2_EnforcesStrictMaxOneAiRepairRound_EvenWhenRepairStillFails()
    {
        var profile = CreateSampleProfile();
        var item = new BlueprintScheduleItemInput
        {
            Id = "sched-cap",
            CanonicalSubject = "Tiếng Việt",
            NormalizedLessonTitle = "Ngày gặp lại",
            LessonType = "reading"
        };

        var calls = 0;
        var aiClient = new DelegateLessonAiClient((_, _, _) =>
        {
            calls++;
            var alwaysBroken = JsonSerializer.Serialize(new
            {
                subject = "Tiếng Việt",
                grade = 3,
                lessonTitle = "Ngày gặp lại",
                durationMinutes = 35,
                objectives = new { specificCompetencies = new[] { "Đọc bài" } },
                materials = new { teacher = new[] { "SGK" }, students = new[] { "SGK" } },
                activities = new[]
                {
                    new
                    {
                        id = "ACT-1",
                        title = "Khởi động",
                        durationMinutes = 35,
                        teacherActions = "TODO: chưa viết nội dung",
                        studentActions = "Học sinh đọc bài theo nhóm."
                    }
                }
            });
            return Task.FromResult(alwaysBroken);
        });

        var generator = new LessonPlanGeneratorV2(aiClient);
        var dto = await generator.GenerateAsync(item, profile);

        Assert.Equal(2, calls); // 1 initial + 1 repair max
        Assert.True(dto.AiRepairUsed);
        Assert.False(dto.QaReport.Passed);
        Assert.Contains(dto.QaReport.Errors, e => e.Code == PedagogicalQaV2.ErrorPlaceholderLeakage);
    }
}
