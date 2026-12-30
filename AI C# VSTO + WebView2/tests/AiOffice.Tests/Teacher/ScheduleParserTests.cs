using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Schedule;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;
using Xunit;

namespace AiOffice.Tests.Teacher;

public sealed class ScheduleParserTests
{
    private sealed class StubHttpMessageHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, string?, HttpResponseMessage> _responder;

        public StubHttpMessageHandler(Func<HttpRequestMessage, string?, HttpResponseMessage> responder)
        {
            _responder = responder;
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var body = request.Content != null ? await request.Content.ReadAsStringAsync(cancellationToken) : null;
            return _responder(request, body);
        }
    }

    private static string LocateRepoFixture(string relativeFixturePath)
    {
        var dir = new DirectoryInfo(AppContext.BaseDirectory);
        while (dir != null)
        {
            var candidate = Path.Combine(dir.FullName, relativeFixturePath);
            if (File.Exists(candidate))
            {
                return candidate;
            }
            dir = dir.Parent;
        }

        throw new FileNotFoundException($"Could not locate fixture '{relativeFixturePath}' walking up from '{AppContext.BaseDirectory}'.");
    }

    private static byte[] BuildDocxBytes(Action<Body> buildBody)
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document, true))
        {
            var mainPart = doc.AddMainDocumentPart();
            var body = new Body();
            buildBody(body);
            mainPart.Document = new Document(body);
            mainPart.Document.Save();
        }
        return ms.ToArray();
    }

    private static TableCell MakeCell(string text, int gridSpan = 1, string? vMerge = null)
    {
        var tcPr = new TableCellProperties();
        if (gridSpan > 1)
        {
            tcPr.Append(new GridSpan { Val = gridSpan });
        }
        if (vMerge == "restart")
        {
            tcPr.Append(new VerticalMerge { Val = MergedCellValues.Restart });
        }
        else if (vMerge == "continue")
        {
            tcPr.Append(new VerticalMerge());
        }

        var cell = new TableCell();
        if (tcPr.HasChildren)
        {
            cell.Append(tcPr);
        }
        cell.Append(new Paragraph(new Run(new Text(text) { Space = SpaceProcessingModeValues.Preserve })));
        return cell;
    }

    [Fact]
    public void GoldenFixture_KeHoachDayHocTuan1_ParsesExact32Items_9Specialist_23Processable_And_7_7_4_7_7Distribution()
    {
        var fixturePath = LocateRepoFixture(Path.Combine("test", "fixtures", "lesson-plan", "KE_HOACH_DAY_HOC_TUAN_1.docx"));
        var profile = TeachingProfileService.CreateTeachingProfileV2(new TeachingProfileV2
        {
            Grade = 3,
            ClassName = "3A",
            SubjectBooks = new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase)
            {
                ["Tiếng Việt"] = new SubjectBookMapping { Series = "Kết nối tri thức với cuộc sống", Volume = 1 },
                ["Toán"] = new SubjectBookMapping { Series = "Kết nối tri thức với cuộc sống", Volume = 1 }
            }
        });

        var result = DocxScheduleParserV2.ParseFile(fixturePath, new ScheduleParseOptions { Profile = profile });

        Assert.True(result.Success);
        Assert.Equal(32, result.TotalItems);
        Assert.Equal(32, result.Items.Count);
        Assert.Equal(32, result.Diagnostics.TotalRows);

        Assert.Equal(9, result.SpecialistItems);
        Assert.Equal(9, result.Diagnostics.SpecialistSkipped);

        Assert.Equal(23, result.ProcessableItems);
        Assert.Equal(23, result.Diagnostics.ProcessableCount);

        Assert.Equal(7, result.DailyCounts["Thứ Hai"]);
        Assert.Equal(7, result.DailyCounts["Thứ Ba"]);
        Assert.Equal(4, result.DailyCounts["Thứ Tư"]);
        Assert.Equal(7, result.DailyCounts["Thứ Năm"]);
        Assert.Equal(7, result.DailyCounts["Thứ Sáu"]);

        Assert.Equal(1, result.Schedule.WeekNumber);
        Assert.Equal("2026-09-07", result.Schedule.StartDate);
        Assert.Equal("2026-09-11", result.Schedule.EndDate);
        Assert.Equal(2026, result.Schedule.HeadingYear);

        Assert.NotNull(result.QaReport);
        Assert.True(result.QaReport!.IsValid);
        Assert.Empty(result.QaReport.FatalErrors);
        Assert.Empty(result.QaReport.DailyPeriodGaps);
        Assert.True(result.QaReport.ConfidenceScore >= 0.85);

        // Verify vMerge propagation for all 5 days & period numbers
        for (var i = 0; i < 7; i++)
        {
            Assert.Equal("Thứ Hai", result.Items[i].DayOfWeek);
            Assert.Equal("2026-09-07", result.Items[i].TeachingDate);
            Assert.Equal(i + 1, result.Items[i].SchedulePeriod);
        }
        for (var i = 7; i < 14; i++)
        {
            Assert.Equal("Thứ Ba", result.Items[i].DayOfWeek);
            Assert.Equal("2026-09-08", result.Items[i].TeachingDate);
            Assert.Equal(i - 7 + 1, result.Items[i].SchedulePeriod);
        }
        for (var i = 14; i < 18; i++)
        {
            Assert.Equal("Thứ Tư", result.Items[i].DayOfWeek);
            Assert.Equal("2026-09-09", result.Items[i].TeachingDate);
            Assert.Equal(i - 14 + 1, result.Items[i].SchedulePeriod);
        }
        for (var i = 18; i < 25; i++)
        {
            Assert.Equal("Thứ Năm", result.Items[i].DayOfWeek);
            Assert.Equal("2026-09-10", result.Items[i].TeachingDate);
            Assert.Equal(i - 18 + 1, result.Items[i].SchedulePeriod);
        }
        for (var i = 25; i < 32; i++)
        {
            Assert.Equal("Thứ Sáu", result.Items[i].DayOfWeek);
            Assert.Equal("2026-09-11", result.Items[i].TeachingDate);
            Assert.Equal(i - 25 + 1, result.Items[i].SchedulePeriod);
        }

        // Verify key pedagogical classifications inside fixture
        Assert.Equal("flag_ceremony", result.Items[0].LessonType);
        Assert.Equal("reading", result.Items[1].LessonType);
        Assert.Equal("library_preparation", result.Items[2].LessonType);
        Assert.Equal("spelling_listen_write", result.Items[9].LessonType);
        Assert.Equal("Nghe-viết: Em yêu mùa hè", result.Items[9].NormalizedLessonTitle);

        // Toán (TC-AI)
        var mathTcAi = result.Items[11];
        Assert.Equal("Toán", mathTcAi.CanonicalSubject);
        Assert.Contains("TC", mathTcAi.Tags);
        Assert.Contains("AI", mathTcAi.Tags);
        Assert.Equal("reinforcement", mathTcAi.LessonType);

        // GDĐP adjustment on Wednesday period 3
        var gddpItem = result.Items[16];
        Assert.Equal("local_education", gddpItem.ParsedAdjustments.Type);
        Assert.Equal("Bắc Ninh", gddpItem.ParsedAdjustments.Province);
        Assert.Equal("local_resource", gddpItem.SourcePolicy);

        // STEM adjustment on Friday period 5 (index 29)
        var stemItem = result.Items[29];
        Assert.Equal("T2", stemItem.LessonPart);
        Assert.Equal("T1", stemItem.ParsedAdjustments.IntegrationPart);
        Assert.Equal("integrated_stem", stemItem.LessonType);
        Assert.Contains("STEM", stemItem.Tags);
    }

    [Fact]
    public void SampleFixture_KhbdTuan1Sample_Rejects20ActivityTables_AndParsesScheduleTable()
    {
        var samplePath = LocateRepoFixture(Path.Combine("test", "fixtures", "lesson-plan", "KHBD_TUAN_1_SAMPLE.docx"));
        var result = DocxScheduleParserV2.ParseFile(samplePath);

        Assert.Equal(21, result.Diagnostics.TotalTables);
        Assert.Equal(0, result.Diagnostics.SelectedTableIndex);
        Assert.Equal(32, result.TotalItems);
        Assert.Equal(9, result.SpecialistItems);
        Assert.Equal(23, result.ProcessableItems);
        Assert.True(result.QaReport!.IsValid);
    }

    [Fact]
    public void LessonTitlePreservation_CoGiaoDayEmDieuHay_AppearsIntactInBothNormalizerAndDocxParse()
    {
        // 1. Specialist marker must NEVER false-trigger on "Cô giáo..." / "Thầy cô..."
        Assert.False(ScheduleRowNormalizer.DetectSpecialistMarker("Cô giáo dạy em điều hay"));
        Assert.False(ScheduleRowNormalizer.DetectSpecialistMarker("Bài 1: Cô giáo dạy em điều hay (T2)"));
        Assert.False(ScheduleRowNormalizer.DetectSpecialistMarker("Thầy cô và mái trường"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("Cô Hương dạy"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("Thầy Nam dạy"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("Tin học (Cô Mai dạy)"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("GVBM"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("Giáo viên bộ môn dạy"));
        Assert.True(ScheduleRowNormalizer.DetectSpecialistMarker("Tiếng Anh (ĐC Hoài soạn giảng)"));

        // 2. Lesson number/part extraction preserves "Cô giáo dạy em điều hay" intact
        var extracted = ScheduleRowNormalizer.ExtractLessonNumberAndPart("Bài 1: Cô giáo dạy em điều hay (T2)");
        Assert.Equal(1, extracted.LessonNumber);
        Assert.Equal("T2", extracted.LessonPart);
        Assert.Equal("Cô giáo dạy em điều hay", extracted.NormalizedTitle);

        // 3. Full DOCX round-trip with "Cô giáo dạy em điều hay"
        var docxBytes = BuildDocxBytes(body =>
        {
            body.Append(new Paragraph(new Run(new Text("KẾ HOẠCH DẠY HỌC TUẦN 3"))));
            body.Append(new Paragraph(new Run(new Text("(Từ ngày 21/09/2026 đến 25/09/2026)"))));
            var table = new Table(
                new TableRow(
                    MakeCell("Thứ - Ngày"),
                    MakeCell("Tiết"),
                    MakeCell("Môn"),
                    MakeCell("Tên bài dạy"),
                    MakeCell("ND điều chỉnh")),
                new TableRow(
                    MakeCell("Thứ Hai (21/09/2026)"),
                    MakeCell("1"),
                    MakeCell("Tiếng Việt"),
                    MakeCell("Bài 1: Cô giáo dạy em điều hay (T1)"),
                    MakeCell("")),
                new TableRow(
                    MakeCell("", vMerge: "continue"),
                    MakeCell("2"),
                    MakeCell("Tiếng Việt"),
                    MakeCell("Cô giáo dạy em điều hay"),
                    MakeCell("")));
            body.Append(table);
        });

        var parsed = DocxScheduleParserV2.Parse(docxBytes);
        Assert.Equal(2, parsed.TotalItems);

        Assert.Equal("Cô giáo dạy em điều hay", parsed.Items[0].NormalizedLessonTitle);
        Assert.Equal("T1", parsed.Items[0].LessonPart);
        Assert.False(parsed.Items[0].IsSpecialist);
        Assert.True(parsed.Items[0].ShouldGenerate);
        Assert.Equal("reading", parsed.Items[0].LessonType);

        Assert.Equal("Cô giáo dạy em điều hay", parsed.Items[1].OriginalLessonTitle);
        Assert.Equal("Cô giáo dạy em điều hay", parsed.Items[1].NormalizedLessonTitle);
        Assert.False(parsed.Items[1].IsSpecialist);
        Assert.True(parsed.Items[1].ShouldGenerate);
    }

    [Fact]
    public void CustomSpecialistTeachers_ThuVienCoLan_MarksDocThuVienAsSpecialist_AndShouldGenerateFalse()
    {
        var profile = TeachingProfileService.CreateTeachingProfileV2(new TeachingProfileV2
        {
            Grade = 3,
            ClassName = "3A",
            SpecialistTeachers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["Thư viện"] = "Cô Lan"
            }
        });

        // Direct item test with alias "Đọc thư viện"
        var docThuVienItem = ScheduleRowNormalizer.CreateScheduleItemV2(
            dayOfWeek: "Thứ Hai",
            teachingDate: "2026-09-07",
            schedulePeriod: 3,
            rawSubject: "Đọc thư viện",
            rawTitle: "Đọc sách theo chủ điểm",
            profile: profile);

        Assert.Equal("Thư viện", docThuVienItem.CanonicalSubject);
        Assert.True(docThuVienItem.IsSpecialist);
        Assert.Equal("specialist", docThuVienItem.TeacherOwnership);
        Assert.False(docThuVienItem.ShouldGenerate);
        Assert.Equal("SKIP_SPECIALIST", docThuVienItem.GenerationPolicy);
        Assert.Equal("PROFILE_SPECIALIST_TEACHER_LIST", docThuVienItem.SpecialistReason!.Code);
        Assert.Contains("Cô Lan", docThuVienItem.SpecialistReason.Message);

        // Full DOCX parse with custom profile on golden fixture (Row 3 is Thư viện -> shifts 9->10 specialist, 23->22 processable)
        var fixturePath = LocateRepoFixture(Path.Combine("test", "fixtures", "lesson-plan", "KE_HOACH_DAY_HOC_TUAN_1.docx"));
        var fixtureRes = DocxScheduleParserV2.ParseFile(fixturePath, new ScheduleParseOptions { Profile = profile });
        Assert.Equal(32, fixtureRes.TotalItems);
        Assert.Equal(10, fixtureRes.SpecialistItems);
        Assert.Equal(22, fixtureRes.ProcessableItems);
        Assert.True(fixtureRes.Items[2].IsSpecialist);
        Assert.False(fixtureRes.Items[2].ShouldGenerate);

        // GDTC* without GVBM marker is homeroom if profile explicitly sets GDTC = homeroom
        var gdtcHomeroomProfile = new TeachingProfileV2
        {
            SubjectOwnership = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                ["GDTC"] = "homeroom"
            }
        };
        var gdtcHomeroom = ScheduleRowNormalizer.CreateScheduleItemV2(
            rawSubject: "GDTC*",
            rawTitle: "Bài 1: Đội hình đội ngũ",
            profile: gdtcHomeroomProfile);
        Assert.False(gdtcHomeroom.IsSpecialist);
        Assert.True(gdtcHomeroom.ShouldGenerate);
        Assert.Equal("GENERATE", gdtcHomeroom.GenerationPolicy);
    }

    [Fact]
    public void DocxMultiRowHeader_GridSpan_VMerge_AndMetadata_GradeTeacherExtraction()
    {
        var docxBytes = BuildDocxBytes(body =>
        {
            body.Append(new Paragraph(new Run(new Text("KẾ HOẠCH DẠY HỌC TUẦN 5"))));
            body.Append(new Paragraph(new Run(new Text("Lớp 3A - Giáo viên: Cô Nguyễn Thị Hoa"))));
            body.Append(new Paragraph(new Run(new Text("(Từ ngày 05/10 đến 09/10/2026)"))));

            var table = new Table(
                // Multi-row header: Row 0 has gridSpan=2 for Thời gian and Nội dung
                new TableRow(
                    MakeCell("Thời gian", gridSpan: 2),
                    MakeCell("Tiết", vMerge: "restart"),
                    MakeCell("Nội dung giảng dạy", gridSpan: 2),
                    MakeCell("Ghi chú", vMerge: "restart")),
                new TableRow(
                    MakeCell("Thứ"),
                    MakeCell("Ngày"),
                    MakeCell("", vMerge: "continue"),
                    MakeCell("Môn học"),
                    MakeCell("Tên bài dạy"),
                    MakeCell("", vMerge: "continue")),
                // Decorative subheader row
                new TableRow(MakeCell("BUỔI SÁNG", gridSpan: 6)),
                // Merged day & date rows (Thứ 2 + 05/10)
                new TableRow(
                    MakeCell("Thứ 2", vMerge: "restart"),
                    MakeCell("05/10", vMerge: "restart"),
                    MakeCell("1"),
                    MakeCell("HĐTN"),
                    MakeCell("Sinh hoạt dưới cờ"),
                    MakeCell("")),
                new TableRow(
                    MakeCell("", vMerge: "continue"),
                    MakeCell("", vMerge: "continue"),
                    MakeCell("2"),
                    MakeCell("Toán"),
                    MakeCell("Bài 1: Bảng nhân 6 (T1)"),
                    MakeCell("")),
                new TableRow(
                    MakeCell("", vMerge: "continue"),
                    MakeCell("", vMerge: "continue"),
                    MakeCell("3"),
                    MakeCell("Đạo đức (QCN)"),
                    MakeCell("Nghỉ lễ Quốc khánh"),
                    MakeCell("")));
            body.Append(table);
        });

        var result = DocxScheduleParserV2.Parse(docxBytes);

        Assert.Equal(5, result.Schedule.WeekNumber);
        Assert.Equal("2026-10-05", result.Schedule.StartDate);
        Assert.Equal("2026-10-09", result.Schedule.EndDate);
        Assert.Equal(2026, result.Schedule.HeadingYear);
        Assert.Equal(3, result.Schedule.GradeHint);
        Assert.Equal("3A", result.Schedule.ClassName);
        Assert.Equal("Cô Nguyễn Thị Hoa", result.Schedule.TeacherName);

        Assert.Equal(3, result.TotalItems);
        Assert.All(result.Items, item =>
        {
            Assert.Equal("Thứ Hai", item.DayOfWeek);
            Assert.Equal("2026-10-05", item.TeachingDate);
        });

        Assert.Equal("flag_ceremony", result.Items[0].LessonType);
        Assert.Equal("concept", result.Items[1].LessonType);
        Assert.Equal("T1", result.Items[1].LessonPart);

        // Holiday row preserves ownership=homeroom, tag=QCN, shouldGenerate=false
        Assert.Contains("QCN", result.Items[2].Tags);
        Assert.Equal("homeroom", result.Items[2].TeacherOwnership);
        Assert.False(result.Items[2].ShouldGenerate);
        Assert.Equal("SKIP_HOLIDAY", result.Items[2].GenerationPolicy);
    }

    [Fact]
    public void SubjectNormalization_And_LessonTypeResolver_HandleTagsAndPedagogicalTypes()
    {
        var tvTc = ScheduleRowNormalizer.NormalizeSubjectV2("Tiếng Việt(TC)");
        Assert.Equal("Tiếng Việt", tvTc.CanonicalSubject);
        Assert.Contains("TC", tvTc.Tags);

        var mathTcAi = ScheduleRowNormalizer.NormalizeSubjectV2("Toán (TC-AI)");
        Assert.Equal("Toán", mathTcAi.CanonicalSubject);
        Assert.Contains("TC", mathTcAi.Tags);
        Assert.Contains("AI", mathTcAi.Tags);

        var gdtcQpan = ScheduleRowNormalizer.NormalizeSubjectV2("GDTC (QPAN)");
        Assert.Equal("GDTC", gdtcQpan.CanonicalSubject);
        Assert.Contains("QPAN", gdtcQpan.Tags);

        var hdtnKns = ScheduleRowNormalizer.NormalizeSubjectV2("HĐTN (KNS)");
        Assert.Equal("HĐTN", hdtnKns.CanonicalSubject);
        Assert.Contains("KNS", hdtnKns.Tags);

        var mathTh = ScheduleRowNormalizer.NormalizeSubjectV2("Toán (TH)");
        Assert.Equal("Toán", mathTh.CanonicalSubject);
        Assert.Contains("TH", mathTh.Tags);

        // "Thư viện" must NOT false-match "TH" tag
        var libSubj = ScheduleRowNormalizer.NormalizeSubjectV2("Thư viện");
        Assert.Equal("Thư viện", libSubj.CanonicalSubject);
        Assert.DoesNotContain("TH", libSubj.Tags);

        Assert.Equal("reading", LessonTypeResolver.ResolveLessonType("Tiếng Việt", lessonTitle: "Ngày gặp lại", lessonPart: "T1").LessonType);
        Assert.Equal("reading_practice", LessonTypeResolver.ResolveLessonType("Tiếng Việt", lessonTitle: "Luyện đọc: Ngày gặp lại", tags: new[] { "TC" }).LessonType);
        Assert.Equal("spelling_listen_write", LessonTypeResolver.ResolveLessonType("Tiếng Việt", lessonTitle: "Nghe-viết: Em yêu mùa hè", lessonPart: "T3").LessonType);
        Assert.Equal("vocabulary_grammar", LessonTypeResolver.ResolveLessonType("Tiếng Việt", lessonTitle: "Từ ngữ chỉ sự vật, hoạt động", lessonPart: "T3").LessonType);
        Assert.Equal("writing", LessonTypeResolver.ResolveLessonType("Tiếng Việt", lessonTitle: "LT: Viết tin nhắn", lessonPart: "T4").LessonType);
        Assert.Equal("practice", LessonTypeResolver.ResolveLessonType("Toán", lessonTitle: "Ôn tập các số đến 1000", lessonPart: "T1").LessonType);
        Assert.Equal("reinforcement", LessonTypeResolver.ResolveLessonType("Toán", lessonTitle: "Luyện tập chung", tags: new[] { "TC", "AI" }).LessonType);
        Assert.Equal("concept", LessonTypeResolver.ResolveLessonType("Toán", lessonTitle: "Tìm số hạng trong một tổng").LessonType);
        Assert.Equal("flag_ceremony", LessonTypeResolver.ResolveLessonType("HĐTN", lessonTitle: "Sinh hoạt dưới cờ").LessonType);
        Assert.Equal("thematic_activity", LessonTypeResolver.ResolveLessonType("HĐTN", lessonTitle: "HĐTCĐ: Chân dung em").LessonType);
        Assert.Equal("class_meeting", LessonTypeResolver.ResolveLessonType("HĐTN", lessonTitle: "Sinh hoạt lớp: Nét riêng của mỗi người").LessonType);
        Assert.Equal("library_preparation", LessonTypeResolver.ResolveLessonType("Thư viện", lessonTitle: "Chuẩn bị thư viện").LessonType);
        Assert.Equal("library_activity", LessonTypeResolver.ResolveLessonType("Thư viện", lessonTitle: "Đọc sách thư viện").LessonType);
        Assert.Equal("moral_practice", LessonTypeResolver.ResolveLessonType("Đạo đức", lessonTitle: "Thực hành chào cờ", lessonPart: "T2").LessonType);
        Assert.Equal("technology_discovery", LessonTypeResolver.ResolveLessonType("Công nghệ", lessonTitle: "Tự nhiên và công nghệ", lessonPart: "T1").LessonType);
        Assert.Equal("specialist_skip", LessonTypeResolver.ResolveLessonType("Tiếng Anh", isSpecialist: true).LessonType);
    }

    [Fact]
    public void ScheduleTableDetector_And_DocxSafetyGuards_ValidateHeadersAndZipSecurity()
    {
        var activityTable = new[]
        {
            new[] { "Tiến trình dạy học", "Hoạt động của giáo viên", "Hoạt động của học sinh" },
            new[] { "1. Khởi động", "Bật nhạc", "Học sinh hát" }
        };
        var actScore = ScheduleTableDetector.ScoreScheduleTable(activityTable);
        Assert.False(actScore.IsScheduleTable);
        Assert.Equal(-100, actScore.Score);

        var deepHeaderTable = new[]
        {
            new[] { "TRƯỜNG TIỂU HỌC ABC" },
            new[] { "TỔ CHUYÊN MÔN KHỐI 3" },
            new[] { "NĂM HỌC 2026-2027" },
            new[] { "KẾ HOẠCH TUẦN 1" },
            new[] { "" },
            new[] { "Thứ", "Tiết", "Môn", "Tên bài dạy" },
            new[] { "Hai", "1", "Toán", "Luyện tập chung (Tiết 1)" }
        };
        var deepScore = ScheduleTableDetector.ScoreScheduleTable(deepHeaderTable, 8);
        Assert.True(deepScore.IsScheduleTable);
        Assert.Equal(5, deepScore.HeaderRowIndex);
        Assert.Equal(1, deepScore.ColumnMap!.PeriodCol);

        // Size limit check
        var exTooLarge = Assert.Throws<ScheduleException>(() =>
            DocxScheduleParserV2.Parse(new byte[1024], new ScheduleParseOptions { MaxInputBufferSize = 512 }));
        Assert.Equal("FILE_TOO_LARGE", exTooLarge.Code);

        // Zip Slip check
        using var zipMs = new MemoryStream();
        using (var archive = new ZipArchive(zipMs, ZipArchiveMode.Create, true))
        {
            var entry = archive.CreateEntry("../evil.xml");
            using var writer = new StreamWriter(entry.Open());
            writer.Write("<evil/>");
        }
        var exZipSlip = Assert.Throws<ScheduleException>(() => DocxScheduleParserV2.Parse(zipMs.ToArray()));
        Assert.Equal("INVALID_SCHEDULE_FILE", exZipSlip.Code);

        // XML entities
        Assert.Equal("Toán & Tiếng Việt", DocxScheduleParserV2.DecodeXmlText("Toán &amp; Tiếng Việt"));
        Assert.Equal("Bài A B", DocxScheduleParserV2.DecodeXmlText("Bài &#65; &#x42;"));
    }

    [Fact]
    public void RowNormalizer_ValidatesDates_LeapYears_AndDayDateMismatch()
    {
        Assert.True(ScheduleRowNormalizer.IsLeapYear(2024));
        Assert.False(ScheduleRowNormalizer.IsLeapYear(2025));
        Assert.True(ScheduleRowNormalizer.IsLeapYear(2000));
        Assert.False(ScheduleRowNormalizer.IsLeapYear(1900));
        Assert.False(ScheduleRowNormalizer.IsValidCalendarDate(2026, 2, 31));
        Assert.True(ScheduleRowNormalizer.IsValidCalendarDate(2028, 2, 29));

        var partial = ScheduleRowNormalizer.NormalizeDate("15/09");
        Assert.Equal(string.Empty, partial.Date);
        Assert.False(partial.YearKnown);
        Assert.Equal("15/09", partial.RawDate);

        // 2026-09-08 is Tuesday (Thứ Ba); pairing with "Thứ Hai" must emit DAY_DATE_MISMATCH
        var mismatchRow = ScheduleRowNormalizer.NormalizeScheduleRow(
            rawDay: "Thứ Hai",
            rawDate: "08/09/2026",
            rawPeriod: "1",
            rawSubject: "Toán",
            rawTitle: "Bài 1");
        Assert.Equal("Thứ Hai", mismatchRow.DayOfWeek);
        Assert.Contains("DAY_DATE_MISMATCH", mismatchRow.Warnings);
    }

    [Fact]
    public async Task PdfScheduleParser_ExtractsStructuredLines_DetectsOcrRequired_AndSupportsAiFallback()
    {
        // 1. Real text PDF heuristic extraction
        var builder = new PdfDocumentBuilder();
        var font = builder.AddStandard14Font(Standard14Font.Helvetica);
        var page = builder.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var y = 780.0;
        foreach (var line in new[]
        {
            "KE HOACH DAY HOC TUAN 2 - Lop 3A",
            "Thu Hai (14/09/2026)",
            "Tiet 1 - Tieng Viet - Co giao day em dieu hay",
            "Thu Ba (15/09/2026)",
            "Tiet 2 - Toan - Phep nhan trong pham vi 1000",
            "KE HOACH BAI DAY",
            "Tiet 3 - Hoat dong day hoc - Khoi dong va kham pha"
        })
        {
            page.AddText(line, 12, new PdfPoint(50, y), font);
            y -= 28;
        }

        var textPdfBytes = builder.Build();
        var parsed = await PdfScheduleParser.ParseAsync(textPdfBytes);

        Assert.Equal(2, parsed.Schedule.WeekNumber);
        Assert.Equal(3, parsed.Schedule.GradeHint);
        Assert.Equal("3A", parsed.Schedule.ClassName);
        Assert.Equal(2, parsed.TotalItems);
        Assert.Equal("Co giao day em dieu hay", parsed.Items[0].NormalizedLessonTitle);
        Assert.Equal("Toan", parsed.Items[1].OriginalSubject);
        Assert.True(parsed.Items[0].ParseConfidence <= 0.70);
        Assert.False(parsed.Diagnostics.UsedAiFallback);

        // 2. Scanned/empty PDF (< 50 chars) throws SCHEDULE_OCR_REQUIRED
        var emptyBuilder = new PdfDocumentBuilder();
        emptyBuilder.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var emptyPdfBytes = emptyBuilder.Build();
        var ocrEx = await Assert.ThrowsAsync<ScheduleException>(() => PdfScheduleParser.ParseAsync(emptyPdfBytes));
        Assert.Equal("SCHEDULE_OCR_REQUIRED", ocrEx.Code);

        // 3. Unstructured PDF triggers AiGatewayClient fallback cleanly
        var unstructuredBuilder = new PdfDocumentBuilder();
        var uFont = unstructuredBuilder.AddStandard14Font(Standard14Font.Helvetica);
        var uPage = unstructuredBuilder.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        uPage.AddText("Thoi khoa bieu tuan 4 nam hoc 2026-2027 cua lop 3B", 12, new PdfPoint(50, 760), uFont);
        uPage.AddText("Sang thu hai co tiet chao co va tieng viet bai ngay gap lai", 12, new PdfPoint(50, 730), uFont);
        var unstructuredPdfBytes = unstructuredBuilder.Build();

        var handler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(
                "{\"candidates\":[{\"content\":{\"parts\":[{\"text\":\"```json\\n{\\\"weekNumber\\\":4,\\\"startDate\\\":\\\"2026-09-28\\\",\\\"endDate\\\":\\\"2026-10-02\\\",\\\"items\\\":[{\\\"dayOfWeek\\\":\\\"Thứ Hai\\\",\\\"teachingDate\\\":\\\"2026-09-28\\\",\\\"period\\\":1,\\\"subject\\\":\\\"Tiếng Việt\\\",\\\"lessonTitle\\\":\\\"Cô giáo dạy em điều hay\\\"}]}\\n```\"}]}}]}",
                Encoding.UTF8,
                "application/json")
        });

        using var aiClient = new AiGatewayClient(handler);
        var aiParsed = await PdfScheduleParser.ParseAsync(unstructuredPdfBytes, new ScheduleParseOptions
        {
            AiClient = aiClient,
            AiRequestTemplate = new AiChatRequest { Provider = "google", ApiKey = "test-key", Model = "gemini-2.5-flash" }
        });

        Assert.True(aiParsed.Diagnostics.UsedAiFallback);
        Assert.Equal(4, aiParsed.Schedule.WeekNumber);
        Assert.Single(aiParsed.Items);
        Assert.Equal("Cô giáo dạy em điều hay", aiParsed.Items[0].NormalizedLessonTitle);
        Assert.Equal(0.65, aiParsed.Items[0].ParseConfidence);
    }

    [Fact]
    public void ScheduleParserQa_DetectsPeriodContinuityGaps_Duplicates_EmptyTitles_SuspiciousRows_AndFatalErrors()
    {
        var items = new List<ScheduleItemV2>
        {
            ScheduleRowNormalizer.CreateScheduleItemV2(
                dayOfWeek: "Thứ Hai",
                teachingDate: "2026-09-07",
                schedulePeriod: 1,
                rawSubject: "Toán",
                rawTitle: "Bài 1: Ôn tập"),
            // Gap: period 2 missing; duplicate period 3; empty title on period 3b; outside range on period 4
            ScheduleRowNormalizer.CreateScheduleItemV2(
                dayOfWeek: "Thứ Hai",
                teachingDate: "2026-09-07",
                schedulePeriod: 3,
                rawSubject: "Tiếng Việt",
                rawTitle: "Cô giáo dạy em điều hay"),
            ScheduleRowNormalizer.CreateScheduleItemV2(
                dayOfWeek: "Thứ Hai",
                teachingDate: "2026-09-07",
                schedulePeriod: 3,
                rawSubject: "Đạo đức",
                rawTitle: ""),
            ScheduleRowNormalizer.CreateScheduleItemV2(
                dayOfWeek: "Thứ Ba",
                teachingDate: "2026-09-20",
                schedulePeriod: 12,
                rawSubject: "Hoạt động của giáo viên",
                rawTitle: "...")
        };

        var schedule = new ScheduleMetadata
        {
            WeekNumber = 1,
            StartDate = "2026-09-07",
            EndDate = "2026-09-11"
        };

        var qa = ScheduleParserQa.Validate(items, schedule);

        Assert.True(qa.IsValid); // warnings only, no fatal period<=0 or empty subject
        Assert.Contains(qa.Warnings, w => w.Code == "PERIOD_CONTINUITY_GAP");
        Assert.True(qa.DailyPeriodGaps.ContainsKey("Thứ Hai"));
        Assert.Equal(new[] { 2 }, qa.DailyPeriodGaps["Thứ Hai"]);
        Assert.Contains(qa.Warnings, w => w.Code == "DUPLICATE_PERIOD");
        Assert.Contains(qa.Warnings, w => w.Code == "LESSON_TITLE_MISSING");
        Assert.Contains(qa.Warnings, w => w.Code == "SUSPICIOUS_ROW");
        Assert.Contains(qa.Warnings, w => w.Code == "DATE_OUTSIDE_SCHEDULE_RANGE");
        Assert.True(qa.ConfidenceScore < 0.85);

        // Fatal errors: period <= 0 and empty subject
        var fatalItems = new List<ScheduleItemV2>
        {
            new ScheduleItemV2 { DayOfWeek = "Thứ Hai", SchedulePeriod = 0, CanonicalSubject = "", OriginalSubject = "" }
        };
        var fatalQa = ScheduleParserQa.Validate(fatalItems, schedule);
        Assert.False(fatalQa.IsValid);
        Assert.Contains(fatalQa.FatalErrors, e => e.Code == "INVALID_PERIOD_NUMBER");
        Assert.Contains(fatalQa.FatalErrors, e => e.Code == "EMPTY_SUBJECT");
        Assert.True(fatalQa.ConfidenceScore <= 0.40);
    }
}
