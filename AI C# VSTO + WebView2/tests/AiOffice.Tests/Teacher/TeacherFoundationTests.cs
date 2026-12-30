using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Profile;
using Microsoft.Data.Sqlite;
using Xunit;

namespace AiOffice.Tests.Teacher;

public sealed class TeacherFoundationTests : IDisposable
{
    private readonly string _sandboxRoot;

    public TeacherFoundationTests()
    {
        _sandboxRoot = Path.Combine(Path.GetTempPath(), "AiOfficeTeacherSandbox_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_sandboxRoot);
    }

    public void Dispose()
    {
        try
        {
            if (Directory.Exists(_sandboxRoot))
            {
                Directory.Delete(_sandboxRoot, recursive: true);
            }
        }
        catch
        {
            // Ignore cleanup lock in temp folder.
        }
    }

    [Fact]
    public void TeacherDbContext_CreatesExact38Tables_AndSchemaVersion11_InSandboxOnly()
    {
        var dbFile = Path.Combine(_sandboxRoot, "db", "teacher.db");
        var storage = new TeacherStorage(_sandboxRoot);
        using var db = new TeacherDbContext(dbFile, storage);

        Assert.Equal(11, db.GetUserVersion());
        Assert.StartsWith(_sandboxRoot, db.DbPath, StringComparison.OrdinalIgnoreCase);

        var tables = db.ListSqliteTableNames();
        Assert.Equal(38, tables.Count);
        Assert.Contains("book_series", tables);
        Assert.Contains("textbooks", tables);
        Assert.Contains("textbook_pages", tables);
        Assert.Contains("fts_textbook_pages", tables);
        Assert.Contains("fts_source_pages", tables);
        Assert.Contains("week_runs", tables);
        Assert.Contains("week_run_items", tables);
        Assert.Contains("lesson_group_blueprints", tables);
        Assert.Contains("generation_decisions", tables);

        var series = db.ListBookSeries();
        Assert.Contains(series, s => s.Id == "ket-noi-tri-thuc");
        Assert.Contains(series, s => s.Id == "canh-dieu");
        Assert.Contains(series, s => s.Id == "chan-troi-sang-tao");
    }

    [Fact]
    public void ReplaceTextbookPagesAtomic_SupportsRollbackAndFts5SafeSnippets()
    {
        var storage = new TeacherStorage(_sandboxRoot);
        using var db = new TeacherDbContext(storage.Paths.DbFile, storage);

        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Tiếng Việt",
            Volume = 1,
            Title = "Tiếng Việt 3 Tập 1",
            PdfPath = Path.Combine(_sandboxRoot, "tv3.pdf")
        });

        var samplePages = new List<TextbookPageRecord>
        {
            new TextbookPageRecord
            {
                TextbookId = tb.Id,
                PageNumber = 12,
                PrintedPageNumber = 12,
                TextContent = "Bài 1: Cô giáo dạy em <script>alert(1)</script> điều hay.",
                ImagePath = storage.GetTextbookPageImagePath(tb.Id, 12),
                SearchableText = TeacherUtils.NormalizeTextbookPageText("Bài 1: Cô giáo dạy em <script>alert(1)</script> điều hay.")
            }
        };

        Assert.ThrowsAny<Exception>(() =>
            db.ReplaceTextbookPagesAtomic(tb.Id, samplePages, _ => false));
        Assert.Empty(db.GetTextbookPages(tb.Id));

        var count = db.ReplaceTextbookPagesAtomic(tb.Id, samplePages, _ => true, "v2.0.0");
        Assert.Equal(1, count);
        Assert.Equal(1, db.CountTextbookFtsRows(tb.Id));

        var hits = db.SearchTextbookPagesFts(tb.Id, "Cô giáo", 5);
        Assert.Single(hits);
        Assert.Equal(12, hits[0].PageNumber);
        Assert.DoesNotContain("<script>", hits[0].SafeSnippet, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("&lt;script&gt;", hits[0].SafeSnippet, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("<mark>", hits[0].SafeSnippet, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void TeacherStorage_RejectsPathTraversal_AndComputesSha256()
    {
        var storage = new TeacherStorage(_sandboxRoot);
        var saved = storage.SaveScheduleFile("..\\outside.docx", new byte[] { 0x50, 0x4B, 0x03, 0x04 });
        Assert.True(TeacherUtils.IsPathInside(storage.Paths.Schedules, saved));
        Assert.Equal("outside.docx", Path.GetFileName(saved));

        Assert.ThrowsAny<Exception>(() => TeacherUtils.SanitizeUploadFilename("evil.exe", new[] { ".docx", ".pdf" }));
        Assert.ThrowsAny<Exception>(() => TeacherUtils.SanitizeUploadFilename("..", new[] { ".docx" }));

        var hash = TeacherStorage.ComputeSha256Hex(System.Text.Encoding.UTF8.GetBytes("hello-teacher"));
        Assert.Equal(64, hash.Length);
        Assert.True(TeacherUtils.IsPathInside(_sandboxRoot, storage.GetSchedulePath("tuan1.docx")));
        Assert.False(TeacherUtils.IsPathInside(_sandboxRoot, Path.Combine(_sandboxRoot, "..", "escape.docx")));
    }

    [Fact]
    public void TeacherUtils_HandlesMathSpacing_SpecialistAlias_AndUploadSanitization()
    {
        Assert.Equal("6 + 4 = 10", TeacherUtils.NormalizeMathOperatorSpacing("6+4=10"));
        Assert.Equal("5,5 + 2,5 = 8", TeacherUtils.NormalizeMathOperatorSpacing("5,5+2,5=8"));
        Assert.Equal("50 - 20 = 30", TeacherUtils.NormalizeMathOperatorSpacing("50-20=30"));
        Assert.Equal("Khoảng 10-15 phút", TeacherUtils.NormalizeMathOperatorSpacing("Khoảng 10-15 phút"));
        Assert.True(TeacherUtils.MatchesSpecialistSubject("Đọc thư viện", "Thư viện"));
        Assert.True(TeacherUtils.MatchesSpecialistSubject("GDTC", "Giáo dục thể chất"));

        var part = TeacherUtils.ExtractLessonPartAndTitle("Cô giáo dạy em điều hay (Tiết 2)");
        Assert.Equal("Cô giáo dạy em điều hay", part.Title);
        Assert.Equal("T2", part.LessonPart);

        var safe = TeacherUtils.SanitizeUploadFilename("../../evil name?.docx", new[] { ".docx" });
        Assert.EndsWith(".docx", safe, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("..", safe);
        Assert.DoesNotContain("/", safe);
    }

    [Fact]
    public void TeachingProfileService_ValidatesGrade_SyncsSpecialistTeachers_AndIncrementsRevisionInDb()
    {
        var invalidProfile = TeachingProfileService.CreateTeachingProfileV2(new TeachingProfileV2 { Grade = null });
        var invalidRes = TeachingProfileService.ValidateTeachingProfileV2(invalidProfile);
        Assert.False(invalidRes.Ready);
        Assert.Contains(invalidRes.BlockingIssues, i => i.Code == "GRADE_NOT_CONFIGURED");

        var storage = new TeacherStorage(_sandboxRoot);
        using var db = new TeacherDbContext(storage.Paths.DbFile, storage);

        var migrated = TeachingProfileService.MigrateTeachingProfileV1ToV2(3, "ket-noi-tri-thuc");
        migrated.ClassName = "3A1";
        migrated.SpecialistTeachers["Thư viện"] = "Cô Lan";
        var synced = TeachingProfileService.CreateTeachingProfileV2(migrated);

        Assert.Equal("specialist", synced.SubjectOwnership["Thư viện"]);
        Assert.Equal("ket-noi-tri-thuc", synced.SubjectBooks["Tự nhiên và Xã hội"].Series);
        Assert.Equal("ket-noi-tri-thuc", synced.SubjectBooks["TNXH"].Series);
        Assert.True(TeachingProfileService.ValidateTeachingProfileV2(synced).Ready);

        var saved1 = db.SaveTeachingProfileV2(synced);
        var saved2 = db.SaveTeachingProfileV2(saved1);
        Assert.True(saved2.Revision > saved1.Revision);
    }

    [Fact]
    public void TeacherDbContext_OpensSandboxCopyOfLiveTeacherDb_CleanlyReadsAllSchemaData()
    {
        var liveDbPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "OfficeGemini", "Teacher", "db", "teacher.db");
        if (!File.Exists(liveDbPath))
        {
            return; // Graceful skip on CI without local data
        }

        var preInfo = new FileInfo(liveDbPath);
        var preWriteUtc = preInfo.LastWriteTimeUtc;
        var preLength = preInfo.Length;

        var sandboxCopyPath = Path.Combine(_sandboxRoot, "live_copy_teacher.db");
        using (var srcConn = new SqliteConnection(new SqliteConnectionStringBuilder
        {
            DataSource = liveDbPath,
            Mode = SqliteOpenMode.ReadOnly,
            Pooling = false
        }.ToString()))
        using (var dstConn = new SqliteConnection(new SqliteConnectionStringBuilder
        {
            DataSource = sandboxCopyPath,
            Mode = SqliteOpenMode.ReadWriteCreate,
            Pooling = false
        }.ToString()))
        {
            srcConn.Open();
            dstConn.Open();
            srcConn.BackupDatabase(dstConn);
        }

        var storage = new TeacherStorage(_sandboxRoot);
        using var db = new TeacherDbContext(sandboxCopyPath, storage);

        Assert.Equal(11, db.GetUserVersion());
        Assert.Equal(38, db.ListSqliteTableNames().Count);

        var series = db.ListBookSeries();
        Assert.NotEmpty(series);

        var profile = db.GetTeachingProfileV2();
        Assert.NotNull(profile);

        var textbooks = db.ListTextbooks();
        foreach (var tb in textbooks)
        {
            var pages = db.GetTextbookPages(tb.Id);
            var catalog = db.GetCatalogLessons(tb.Id);
            var understandings = db.GetPageUnderstandings(tb.Id);
            if (pages.Count > 0)
            {
                _ = db.SearchTextbookPagesFts(tb.Id, "bài", 3);
            }
            Assert.NotNull(catalog);
            Assert.NotNull(understandings);
        }

        var templates = db.ListSubjectTemplates();
        Assert.NotNull(templates);

        var schedules = db.ListSchedules();
        foreach (var sch in schedules)
        {
            var items = db.GetScheduleItems(sch.Id);
            Assert.NotNull(items);
            foreach (var it in items)
            {
                _ = db.GetGeneratedLessonPlanByScheduleItem(it.Id);
            }
        }

        var runs = db.ListWeekRuns(20);
        foreach (var r in runs)
        {
            _ = db.GetWeekRunItems(r.Id);
            _ = db.GetLessonGroupBlueprints(r.Id);
            _ = db.GetGenerationDecisions(r.Id);
        }

        // Verify live teacher.db was strictly untouched
        var postInfo = new FileInfo(liveDbPath);
        Assert.Equal(preWriteUtc, postInfo.LastWriteTimeUtc);
        Assert.Equal(preLength, postInfo.Length);
    }
}
