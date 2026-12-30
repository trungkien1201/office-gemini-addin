using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher;
using AiOffice.Core.Teacher.Catalog;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Evidence;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Textbooks;
using AiOffice.Core.Teacher.Understanding;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.Core;
using UglyToad.PdfPig.Fonts.Standard14Fonts;
using UglyToad.PdfPig.Writer;
using Xunit;

namespace AiOffice.Tests.Teacher;

public sealed class TextbookCatalogEvidenceTests : IDisposable
{
    private readonly string _sandboxRoot;

    public TextbookCatalogEvidenceTests()
    {
        _sandboxRoot = Path.Combine(Path.GetTempPath(), "AiOfficeTeacherCatalog_" + Guid.NewGuid().ToString("N"));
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
            // Ignore cleanup locks in temp folder.
        }
    }

    private (TeacherStorage Storage, TeacherDbContext Db) CreateSandboxDb()
    {
        var storage = new TeacherStorage(_sandboxRoot);
        var db = new TeacherDbContext(storage.Paths.DbFile, storage);
        return (storage, db);
    }

    private static string WriteSyntheticPdf(string path, params string[] pageTexts)
    {
        var builder = new PdfDocumentBuilder();
        var font = builder.AddStandard14Font(Standard14Font.Helvetica);

        foreach (var pageText in pageTexts)
        {
            var page = builder.AddPage(PageSize.A4, true);
            if (!string.IsNullOrWhiteSpace(pageText))
            {
                var lines = pageText.Split(new[] { "\r\n", "\n", "\r" }, StringSplitOptions.RemoveEmptyEntries);
                var y = 780.0;
                foreach (var line in lines)
                {
                    page.AddText(line, 12, new PdfPoint(50, y), font);
                    y -= 18;
                }
            }
        }

        var bytes = builder.Build();
        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrWhiteSpace(dir)) Directory.CreateDirectory(dir);
        File.WriteAllBytes(path, bytes);
        return path;
    }

    private sealed class StubHttpMessageHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, string?, HttpResponseMessage> _responder;
        public int CallCount { get; private set; }
        public string? LastBody { get; private set; }

        public StubHttpMessageHandler(Func<HttpRequestMessage, string?, HttpResponseMessage> responder)
        {
            _responder = responder;
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            CallCount++;
            LastBody = request.Content != null ? await request.Content.ReadAsStringAsync(cancellationToken) : null;
            return _responder(request, LastBody);
        }
    }

    private sealed class StubOcrProvider : IOcrProvider
    {
        private readonly Func<OcrInput, OcrResult> _fn;
        private readonly bool _available;

        public string Name => "StubOcr";
        public int CallCount { get; private set; }

        public StubOcrProvider(Func<OcrInput, OcrResult> fn, bool available = true)
        {
            _fn = fn;
            _available = available;
        }

        public bool IsAvailable() => _available;

        public Task<OcrResult> RecognizeAsync(OcrInput input, OcrOptions? options = null, CancellationToken cancellationToken = default)
        {
            CallCount++;
            return Task.FromResult(_fn(input));
        }
    }

    // =========================================================================
    // 1. TEXTBOOKS, PDF EXTRACTOR, OCR & ATOMIC FTS5 INDEXING
    // =========================================================================

    [Fact]
    public void TextbookIndexStatus_EnforcesValidTransitions_AndBlocksSkippingToIndexed()
    {
        Assert.True(TextbookIndexStatus.CanTransition("pending", "uploaded"));
        Assert.True(TextbookIndexStatus.CanTransition("uploaded", "indexing"));
        Assert.True(TextbookIndexStatus.CanTransition("indexing", "indexed"));
        Assert.True(TextbookIndexStatus.CanTransition("indexing", "error"));
        Assert.True(TextbookIndexStatus.CanTransition("error", "indexing"));
        Assert.True(TextbookIndexStatus.CanTransition("indexed", "indexing"));

        Assert.False(TextbookIndexStatus.CanTransition("uploaded", "indexed"));
        Assert.False(TextbookIndexStatus.CanTransition("pending", "indexed"));
        Assert.False(TextbookIndexStatus.CanTransition("error", "indexed"));

        var ex = Assert.Throws<TextbookException>(() => TextbookIndexStatus.AssertTransition("uploaded", "indexed"));
        Assert.Equal("INVALID_STATUS_TRANSITION", ex.Code);
    }

    [Fact]
    public void TextbookPdfExtractor_ValidatesCorruptMissingAndValidPdfPages()
    {
        var exMissing = Assert.Throws<TextbookException>(() =>
            TextbookPdfExtractor.ValidatePdf(Path.Combine(_sandboxRoot, "missing.pdf")));
        Assert.Equal("TEXTBOOK_FILE_NOT_FOUND", exMissing.Code);

        var corruptPath = Path.Combine(_sandboxRoot, "corrupt.pdf");
        File.WriteAllText(corruptPath, "NOT A PDF FILE");
        var exCorrupt = Assert.Throws<TextbookException>(() => TextbookPdfExtractor.ValidatePdf(corruptPath));
        Assert.Equal("PDF_CORRUPT", exCorrupt.Code);

        var validPath = WriteSyntheticPdf(
            Path.Combine(_sandboxRoot, "valid.pdf"),
            "Trang 1: Bai hoc mo dau toan hoc",
            "Trang 2: Phep tinh cong va phep tru");

        using var doc = TextbookPdfExtractor.ValidatePdf(validPath);
        Assert.Equal(2, doc.PageCount);

        var p1 = TextbookPdfExtractor.ExtractPageText(doc, 1);
        Assert.True(p1.HasText);
        Assert.Contains("Bai hoc mo dau", p1.NormalizedText);
    }

    [Fact]
    public async Task TextbookOcrService_DetectsSparseAndGarbledPages_AndCallsGeminiVisionOcr()
    {
        Assert.False(TextbookOcrService.ShouldUseOcr(
            "Day la mot trang sach giao khoa chua rat nhieu noi dung bai giang va cau hoi huong dan hoc sinh."));
        Assert.True(TextbookOcrService.ShouldUseOcr(string.Empty));
        Assert.True(TextbookOcrService.ShouldUseOcr("cid:12 cid:45 cid:78 cid:99"));

        var noProviderSvc = new TextbookOcrService();
        var unavail = await noProviderSvc.OcrPageAsync(new OcrInput { PageNumber = 1 });
        Assert.Equal("none", unavail.Method);
        Assert.Contains("OCR_UNAVAILABLE", unavail.Warnings);

        var imgPath = Path.Combine(_sandboxRoot, "scan_page_1.png");
        File.WriteAllBytes(imgPath, new byte[] { 0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A });

        var handler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(JsonSerializer.Serialize(new
            {
                candidates = new[]
                {
                    new
                    {
                        content = new
                        {
                            parts = new[] { new { text = "Bài 1: Đọc văn bản từ ảnh trang sách." } }
                        }
                    }
                }
            }), Encoding.UTF8, "application/json")
        });

        using var aiClient = new AiGatewayClient(handler);
        var geminiOcr = new GeminiVisionOcrProvider(aiClient, provider: "google", apiKey: "test-google-key");
        Assert.True(geminiOcr.IsAvailable());

        var ocrSvc = new TextbookOcrService(geminiOcr);
        var res = await ocrSvc.OcrPageAsync(new OcrInput { PageNumber = 1, ImagePath = imgPath });
        Assert.Equal("ocr", res.Method);
        Assert.Contains("Đọc văn bản từ ảnh", res.Text);
        Assert.Contains("inline_data", handler.LastBody);
    }

    [Fact]
    public async Task TextbookIndexer_IndexesPdfWithSparseOcrPage_EnforcesFtsParity_AndRollsBackOnQaFailure()
    {
        var (storage, db) = CreateSandboxDb();
        using var _ = db;

        var pdfPath = WriteSyntheticPdf(
            Path.Combine(_sandboxRoot, "toan3.pdf"),
            "Bai 1: Lam quen voi toan hoc lop 3. So hoc co ban va chu so.",
            "",
            "Bai 2: Luyen tap chung va thuc hanh hinh hoc co ban.");

        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Toán",
            Volume = 1,
            Title = "Toán 3 Tập 1",
            PdfPath = pdfPath,
            IndexStatus = "uploaded"
        });

        var mockOcr = new StubOcrProvider(input => new OcrResult
        {
            Text = $"Noi dung OCR trang {input.PageNumber} voi do tin cay thap can kiem tra lai.",
            Confidence = 0.55
        });

        var indexer = new TextbookIndexer(db, storage);
        var idx1 = await indexer.IndexTextbookAsync(tb.Id, new TextbookIndexOptions
        {
            OcrProvider = mockOcr,
            RenderImages = true,
            PageImageBytesProvider = p => p == 2 ? new byte[] { 0x89, 0x50, 0x4E, 0x47, 1, 2, 3, 4 } : null
        });

        Assert.Equal("indexed", idx1.Status);
        Assert.Equal(3, idx1.PageCount);
        Assert.Equal(1, idx1.OcrPages);
        Assert.Equal(1, idx1.IndexRevision);
        Assert.Equal(1, mockOcr.CallCount);
        Assert.Equal(3, db.CountTextbookFtsRows(tb.Id));

        var p2 = db.GetTextbookPageByNumber(tb.Id, 2)!;
        Assert.Contains("Noi dung OCR trang 2", p2.SearchableText);
        var p2Meta = JsonSerializer.Deserialize<TextbookPageMetadata>(p2.MetadataJson)!;
        Assert.True(p2Meta.OcrUsed);
        Assert.True(p2Meta.NeedsReview);
        Assert.Contains("LOW_OCR_CONFIDENCE", p2Meta.Warnings);
        Assert.True(File.Exists(storage.GetTextbookPageImagePath(tb.Id, 2)));

        var ftsHits = db.SearchTextbookPagesFts(tb.Id, "Lam quen", 5);
        Assert.Single(ftsHits);
        Assert.Equal(1, ftsHits[0].PageNumber);

        // Simulate reindex failing QA inside transaction -> prior pages & FTS5 must remain intact!
        WriteSyntheticPdf(
            pdfPath,
            "NEW_BAD_PAGE_1: Noi dung moi chua kiem chung du ky tu.",
            "NEW_BAD_PAGE_2: Noi dung moi chua kiem chung du ky tu.");

        var exFail = await Assert.ThrowsAsync<TextbookException>(() =>
            indexer.IndexTextbookAsync(tb.Id, new TextbookIndexOptions
            {
                CustomFinalQaValidator = (_, _) => new TextbookQaResult
                {
                    IsValid = false,
                    FatalErrors = { new TextbookQaIssue { Code = "SIMULATED_FINAL_QA_FAIL", Message = "Simulated fail" } }
                }
            }));
        Assert.Equal("SIMULATED_FINAL_QA_FAIL", exFail.Code);

        var tbAfter = db.GetTextbook(tb.Id)!;
        Assert.Equal("indexed", tbAfter.IndexStatus);
        Assert.Contains("REINDEX_FAILED", tbAfter.IndexError);

        var pagesAfter = db.GetTextbookPages(tb.Id);
        Assert.Equal(3, pagesAfter.Count);
        Assert.Contains("Lam quen voi toan hoc", pagesAfter[0].SearchableText);
        Assert.Empty(db.SearchTextbookPagesFts(tb.Id, "NEW_BAD_PAGE_1", 5));
        Assert.Single(db.SearchTextbookPagesFts(tb.Id, "Lam quen", 5));
    }

    [Fact]
    public async Task TextbookIndexer_RejectsAllEmptyScannedPdfWithoutOcrProvider()
    {
        var (storage, db) = CreateSandboxDb();
        using var _ = db;

        var emptyPdf = WriteSyntheticPdf(Path.Combine(_sandboxRoot, "scan_empty.pdf"), "", "");
        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Tiếng Việt",
            Title = "TV 3 Scan",
            PdfPath = emptyPdf,
            IndexStatus = "uploaded"
        });

        var indexer = new TextbookIndexer(db, storage);
        var ex = await Assert.ThrowsAsync<TextbookException>(() => indexer.IndexTextbookAsync(tb.Id));
        Assert.Equal("NO_USABLE_TEXT", ex.Code);
        Assert.NotNull(ex.FatalErrors);
        Assert.Contains(ex.FatalErrors!, e => e.Code == "SCANNED_PDF_OCR_UNAVAILABLE");

        var tbAfter = db.GetTextbook(tb.Id)!;
        Assert.Equal("error", tbAfter.IndexStatus);
    }

    // =========================================================================
    // 2. VISUAL ROUTER & PAGE UNDERSTANDING CACHE
    // =========================================================================

    [Fact]
    public void VisualRouter_RoutesVisualPagesAndBypassesDensePlainText()
    {
        Assert.True(VisualRouter.ShouldAnalyzeWithVision(string.Empty, hasImage: true, out var rImg));
        Assert.Equal("image_only_page", rImg);

        Assert.True(VisualRouter.ShouldAnalyzeWithVision("Quan sát tranh và nối các số trên tia số.", hasImage: false, out var rKw));
        Assert.Contains("visual_observation", rKw);
        Assert.Contains("mathematical_visual", rKw);

        Assert.True(VisualRouter.ShouldAnalyzeWithVision("Tính chu vi hình tam giác ABC có ba cạnh bằng nhau.", hasImage: false, out var rGeo));
        Assert.Contains("geometry_visual", rGeo);

        var denseProse = string.Join(" ", Enumerable.Repeat("Đây là đoạn văn bản đọc hiểu dài không chứa từ khóa trực quan.", 12));
        Assert.False(VisualRouter.ShouldAnalyzeWithVision(denseProse, hasImage: false, out var rDense));
        Assert.Equal("dense_text_bypass", rDense);

        Assert.False(VisualRouter.ShouldAnalyzeWithVision("Quan sát tranh", hasImage: true, out var rTextOnly, mode: "text_only"));
        Assert.Equal("mode_text_only", rTextOnly);
    }

    [Fact]
    public async Task PageUnderstandingService_CachesByPageContentHash_AndParsesStructuredJson()
    {
        var (storage, db) = CreateSandboxDb();
        using var _ = db;

        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Toán",
            Title = "Toán 3",
            PdfPath = Path.Combine(_sandboxRoot, "dummy.pdf"),
            IndexStatus = "uploaded"
        });

        var page1 = new TextbookPageRecord
        {
            TextbookId = tb.Id,
            PageNumber = 1,
            TextContent = "Bài 1: Quan sát tranh và tính 6 + 4 = 10",
            SearchableText = "Bài 1: Quan sát tranh và tính 6 + 4 = 10",
            MetadataJson = JsonSerializer.Serialize(new TextbookPageMetadata { ExtractionMethod = "pdf-text", HasImages = true, ImageCount = 1 })
        };
        var page2 = new TextbookPageRecord
        {
            TextbookId = tb.Id,
            PageNumber = 2,
            TextContent = string.Join(" ", Enumerable.Repeat("Nội dung bài đọc văn bản thuần túy về tình bạn tuổi thơ trong sáng.", 14)),
            SearchableText = string.Join(" ", Enumerable.Repeat("Nội dung bài đọc văn bản thuần túy về tình bạn tuổi thơ trong sáng.", 14)),
            MetadataJson = JsonSerializer.Serialize(new TextbookPageMetadata { ExtractionMethod = "pdf-text" })
        };

        db.ReplaceTextbookPagesAtomic(tb.Id, new[] { page1, page2 }, _ => true);

        var visionJson = JsonSerializer.Serialize(new
        {
            schemaVersion = "v1",
            pageNumber = 1,
            visualSummary = "Tranh vẽ 6 quả táo và 4 quả lê.",
            headings = new[] { new { text = "Bài 1: Phép cộng", level = 1, sectionType = "lesson_title" } },
            contentBlocks = new[] { new { id = "b1", type = "paragraph", text = "6 + 4 = 10" } },
            exercises = new[]
            {
                new
                {
                    id = "ex_p1_1",
                    label = "Bài 1",
                    prompt = "Quan sát tranh và tính 6 + 4",
                    subQuestions = Array.Empty<string>(),
                    visualDependency = true,
                    visualRefs = new[] { "vis_p1_1" }
                }
            },
            concepts = new[] { "Phép cộng trong phạm vi 10" },
            mathExpressions = new[] { "6 + 4 = 10" },
            diagrams = new[] { "Sơ đồ tách gộp số" },
            visualElements = new[]
            {
                new
                {
                    id = "vis_p1_1",
                    type = "illustration",
                    description = "Hình vẽ 6 quả táo và 4 quả lê",
                    labels = new[] { "6", "4" },
                    pedagogicalRole = "exercise_target"
                }
            }
        });

        var handler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(JsonSerializer.Serialize(new
            {
                choices = new[] { new { message = new { content = $"```json\n{visionJson}\n```" } } }
            }), Encoding.UTF8, "application/json")
        });

        using var aiClient = new AiGatewayClient(handler);
        var svc = new PageUnderstandingService(db, aiClient);

        var run1 = await svc.UnderstandPagesAsync(tb.Id, 1, 2, new UnderstandPagesOptions
        {
            Provider = "9router",
            ApiKey = "router-key",
            PageImageBytesProvider = p => p == 1 ? new byte[] { 1, 2, 3, 4 } : null
        });

        Assert.Equal("completed", run1.FinalStatus);
        Assert.Equal(2, run1.ProcessedPages);
        Assert.Equal(0, run1.CacheHits);
        Assert.Equal(1, run1.AiCalls);
        Assert.Equal(1, handler.CallCount);

        var stored1 = db.GetPageUnderstandings(tb.Id, 1, 1).Single();
        Assert.False(string.IsNullOrWhiteSpace(stored1.PageContentHash));
        var parsed1 = PageUnderstandingService.DeserializeUnderstanding(stored1.UnderstandingJson)!;
        Assert.Equal("Tranh vẽ 6 quả táo và 4 quả lê.", parsed1.VisualSummary);
        Assert.Contains("6 + 4 = 10", parsed1.MathExpressions);
        Assert.Contains("Phép cộng trong phạm vi 10", parsed1.Concepts);
        Assert.Single(parsed1.VisualElements);

        // Run 2 with identical content -> MUST hit cache and make ZERO new AI calls!
        var run2 = await svc.UnderstandPagesAsync(tb.Id, 1, 2, new UnderstandPagesOptions
        {
            Provider = "9router",
            ApiKey = "router-key",
            PageImageBytesProvider = p => p == 1 ? new byte[] { 1, 2, 3, 4 } : null
        });

        Assert.Equal("completed", run2.FinalStatus);
        Assert.Equal(2, run2.CacheHits);
        Assert.Equal(0, run2.AiCalls);
        Assert.Equal(1, handler.CallCount);
    }

    // =========================================================================
    // 3. CATALOG DETECTION, QA, BUILDER, SCORER & GROUNDING INVARIANTS
    // =========================================================================

    [Fact]
    public void LessonHeadingParser_AndCandidateDetector_HandleTocCorroborationAndFalsePositives()
    {
        var h1 = LessonHeadingParser.ParseLessonHeading("BÀI 1: NGÀY GẶP LẠI");
        Assert.NotNull(h1);
        Assert.Equal(1, h1!.LessonNumber);
        Assert.Equal("NGÀY GẶP LẠI", h1.Title);

        var hRoman = LessonHeadingParser.ParseLessonHeading("Bài IV. Ôn tập giữa học kì I");
        Assert.NotNull(hRoman);
        Assert.Equal(4, hRoman!.LessonNumber);

        var hMulti = LessonHeadingParser.ParseLessonHeading("Bài 5", "Đọc: Cậu bé thông minh");
        Assert.NotNull(hMulti);
        Assert.Equal("Bài 5", hMulti!.Title);

        Assert.Null(LessonHeadingParser.ParseLessonHeading("Ở Bài 1 chúng ta đã làm quen với bảng cộng."));
        Assert.Null(LessonHeadingParser.ParseLessonHeading("Đọc: Cậu bé thông minh"));
        Assert.Null(LessonHeadingParser.ParseLessonHeading("NHÀ XUẤT BẢN GIÁO DỤC VIỆT NAM"));

        // Different lesson numbers between TOC and heading must NEVER corroborate (Invariant 19)
        var pages = new List<TextbookPageRecord>
        {
            new TextbookPageRecord { PageNumber = 1, SearchableText = "MỤC LỤC\nBài 3: Phép cộng ..... 20" },
            new TextbookPageRecord { PageNumber = 15, SearchableText = "BÀI 3: BÀI TẬP MỞ RỘNG" },
            new TextbookPageRecord { PageNumber = 20, SearchableText = "BÀI 3: PHÉP CỘNG" }
        };
        var cands = LessonCandidateDetector.DetectLessonCandidates(pages, 30);
        Assert.Single(cands);
        Assert.Equal(20, cands[0].StartPage);
        Assert.True(cands[0].CorroboratedByToc);
        Assert.Equal(0.95, cands[0].Confidence);

        var pagesMismatch = new List<TextbookPageRecord>
        {
            new TextbookPageRecord { PageNumber = 10, TextContent = "BÀI 4: ÔN TẬP" }
        };
        var tocMismatch = new List<TocEntry>
        {
            new TocEntry { LessonNumber = 3, Title = "Bài 3: Ôn tập", NormalizedTitle = "ôn tập", PrintedPage = 8 }
        };
        var candsMismatch = LessonCandidateDetector.DetectLessonCandidates(pagesMismatch, tocMismatch, 20);
        Assert.Single(candsMismatch);
        Assert.False(candsMismatch[0].CorroboratedByToc);
        Assert.Equal(0.85, candsMismatch[0].Confidence);
    }

    [Fact]
    public void LessonCatalogQa_AndBuilder_EnforceBoundsOverlapAndConfirmedPreservation()
    {
        // Decimal pages rejected + inclusive overlap warning + bad evidence page
        var qa = LessonCatalogQa.ValidateEntries(new[]
        {
            new LessonQaEntry { Title = "Bài 1", StartPage = 3.5, EndPage = 7.2, Confidence = 0.9, HasEvidence = true, EvidencePageNumber = 99 },
            new LessonQaEntry { Title = "Bài 2", StartPage = 5, EndPage = 8, Confidence = 0.9 }
        }, pageCount: 10);

        Assert.False(qa.IsValid);
        Assert.Contains(qa.FatalErrors, e => e.Code == "INVALID_PAGE_RANGE");
        Assert.Contains(qa.FatalErrors, e => e.Code == "INVALID_EVIDENCE_PAGE");
        Assert.Contains(qa.Warnings, w => w.Code == "OVERLAPPING_LESSONS");

        var (_, db) = CreateSandboxDb();
        using var _ = db;

        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Tiếng Việt",
            Volume = 1,
            Title = "Tiếng Việt 3 Tập 1",
            PdfPath = Path.Combine(_sandboxRoot, "tv3.pdf"),
            IndexStatus = "uploaded"
        });

        db.ReplaceTextbookPagesAtomic(tb.Id, new[]
        {
            new TextbookPageRecord { PageNumber = 1, TextContent = "MỤC LỤC\nBài 1: Ngày gặp lại ..... 3\nBài 2: Đi học ..... 6" },
            new TextbookPageRecord { PageNumber = 2, TextContent = "Lời nói đầu sách tiếng Việt" },
            new TextbookPageRecord { PageNumber = 3, TextContent = "BÀI 1: NGÀY GẶP LẠI" },
            new TextbookPageRecord { PageNumber = 4, TextContent = "Nội dung bài 1 trang 4" },
            new TextbookPageRecord { PageNumber = 5, TextContent = "Luyện tập bài 1 trang 5" },
            new TextbookPageRecord { PageNumber = 6, TextContent = "BÀI 2: ĐI HỌC" }
        }, _ => true);

        var build1 = LessonCatalogBuilder.BuildLessonCatalog(db, tb.Id);
        Assert.True(build1.Success);
        Assert.True(build1.CatalogUsable);
        Assert.Equal(2, build1.TotalLessons);

        var b1 = build1.Lessons[0];
        db.UpdateCatalogLesson(b1.Id, title: "Bài 1: Ngày gặp lại (Đã duyệt)", endPage: 4, status: "confirmed");

        var build2 = LessonCatalogBuilder.BuildLessonCatalog(db, tb.Id);
        Assert.True(build2.Success);
        var confirmedB1 = build2.Lessons.Single(l => l.Id == b1.Id);
        Assert.Equal("confirmed", confirmedB1.Status);
        Assert.Equal(4, confirmedB1.EndPage);
    }

    [Fact]
    public void LessonResolver_EnforcesGroundingInvariants_Aliases_Stale_Ambiguity_AndManualPreservation()
    {
        var (_, db) = CreateSandboxDb();
        using var _ = db;

        // Invariant 1 & 2: Missing grade / missing book series never silently fallback to grade 3 or KNTT
        var unconfiguredProfile = new TeachingProfileV2 { Grade = null, DefaultBookSeriesId = null };
        var resNoSeries = LessonResolver.ResolveLesson(
            db,
            new TeachingScheduleItemRecord { Subject = "Toán", LessonTitle = "Bài 1: Phép cộng" },
            new LessonResolveContext { Profile = unconfiguredProfile });
        Assert.False(resNoSeries.Matched);
        Assert.Equal("BOOK_SERIES_NOT_CONFIGURED", resNoSeries.Reason);

        var noGradeProfile = new TeachingProfileV2 { Grade = null, DefaultBookSeriesId = "ket-noi-tri-thuc" };
        var resNoGrade = LessonResolver.ResolveLesson(
            db,
            new TeachingScheduleItemRecord { Subject = "Toán", LessonTitle = "Bài 1: Phép cộng" },
            new LessonResolveContext { Profile = noGradeProfile });
        Assert.False(resNoGrade.Matched);
        Assert.Equal("GRADE_NOT_CONFIGURED", resNoGrade.Reason);

        // Invariant 6, 7 & 18: Legacy alias ("TNXH") + SubjectBooks override ("canh-dieu")
        var tbTnxh = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "canh-dieu",
            Grade = 3,
            Subject = "TNXH",
            Title = "TNXH 3 Cánh Diều",
            PdfPath = Path.Combine(_sandboxRoot, "tnxh3.pdf"),
            IndexStatus = "indexed",
            IndexRevision = 1,
            PageCount = 20
        });
        var lTnxh = db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbTnxh.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 1,
            Title = "Bài 1: Họ hàng nội ngoại",
            StartPage = 5,
            EndPage = 8,
            Status = "confirmed"
        });

        var overrideProfile = new TeachingProfileV2
        {
            Grade = 3,
            DefaultBookSeriesId = "ket-noi-tri-thuc",
            SubjectBooks = new Dictionary<string, SubjectBookMapping>(StringComparer.OrdinalIgnoreCase)
            {
                ["TNXH"] = new SubjectBookMapping { Series = "canh-dieu", Volume = 1 }
            }
        };

        var resAlias = LessonResolver.ResolveLesson(
            db,
            new TeachingScheduleItemRecord { Subject = "Tự nhiên và Xã hội", LessonTitle = "Bài 1: Họ hàng nội ngoại" },
            new LessonResolveContext { Profile = overrideProfile, Grade = "Lớp 3" });
        Assert.True(resAlias.Matched);
        Assert.Equal(lTnxh.Id, resAlias.LessonId);

        // Multi-volume ambiguity (Tập 1 vs Tập 2 with identical lesson title -> AMBIGUOUS_MATCH)
        var tbVol1 = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Tiếng Việt",
            Volume = 1,
            Title = "Tiếng Việt 3 Tập 1",
            PdfPath = Path.Combine(_sandboxRoot, "tv1.pdf"),
            IndexStatus = "indexed",
            IndexRevision = 1,
            PageCount = 20
        });
        db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbVol1.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 1,
            Title = "Bài ôn tập",
            StartPage = 5,
            EndPage = 8,
            Status = "confirmed"
        });

        var tbVol2 = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Tiếng Việt",
            Volume = 2,
            Title = "Tiếng Việt 3 Tập 2",
            PdfPath = Path.Combine(_sandboxRoot, "tv2.pdf"),
            IndexStatus = "indexed",
            IndexRevision = 1,
            PageCount = 20
        });
        db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbVol2.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 1,
            Title = "Bài ôn tập",
            StartPage = 5,
            EndPage = 8,
            Status = "confirmed"
        });

        var resAmb = LessonResolver.ResolveLesson(
            db,
            new TeachingScheduleItemRecord { Subject = "Tiếng Việt", LessonTitle = "Bài 1: Bài ôn tập" },
            new LessonResolveContext { SeriesId = "ket-noi-tri-thuc", Grade = 3 });
        Assert.False(resAmb.Matched);
        Assert.True(resAmb.IsAmbiguous);
        Assert.True(resAmb.RequiresConfirmation);
        Assert.Equal("AMBIGUOUS_MATCH", resAmb.Reason);
        Assert.Equal(2, resAmb.Candidates.Count);

        // Stale manual match invalidated on reindex, while valid manual_confirmed is preserved
        var tbToan = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Toán",
            Volume = 1,
            Title = "Toán 3",
            PdfPath = Path.Combine(_sandboxRoot, "toan3.pdf"),
            IndexStatus = "indexed",
            IndexRevision = 1,
            PageCount = 20
        });
        var lToanRev1 = db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbToan.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 1,
            Title = "Bài 1: Ôn tập các số",
            StartPage = 5,
            EndPage = 8,
            Status = "confirmed"
        });
        var lToan2Rev1 = db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbToan.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 2,
            Title = "Bài 2: Phép cộng",
            StartPage = 9,
            EndPage = 12,
            Status = "confirmed"
        });

        var sch = db.CreateSchedule(new TeachingScheduleRecord { WeekNumber = 1 });
        var itManualValid = db.AddScheduleItem(new TeachingScheduleItemRecord
        {
            ScheduleId = sch.Id,
            Subject = "Toán",
            PeriodNumber = 1,
            LessonTitle = "Bài 2: Phép cộng",
            MatchedLessonId = lToanRev1.Id,
            MatchMethod = "manual_confirmed",
            MatchConfidence = 1.0
        });
        var itSpecialist = db.AddScheduleItem(new TeachingScheduleItemRecord
        {
            ScheduleId = sch.Id,
            Subject = "Tiếng Anh",
            PeriodNumber = 2,
            LessonTitle = "Unit 1",
            TeacherType = "specialist",
            ShouldGenerate = 0
        });

        var bulkValid = LessonResolver.ResolveScheduleLessons(db, sch.Id, new ScheduleResolveOptions
        {
            SeriesId = "ket-noi-tri-thuc",
            Grade = 3
        });
        Assert.Equal(2, bulkValid.Total);
        Assert.Equal(1, bulkValid.Skipped);
        Assert.Equal(1, bulkValid.Eligible);
        Assert.Equal(1, bulkValid.MatchedCount);
        Assert.Equal(lToanRev1.Id, db.GetScheduleItem(itManualValid.Id)!.MatchedLessonId);
        Assert.Equal("specialist_skip", db.GetScheduleItem(itSpecialist.Id)!.MatchMethod);

        // Bump textbook revision -> old manual match becomes stale -> invalidated and re-resolved to rev 2!
        db.UpdateTextbookIndexStatus(tbToan.Id, "indexed", incrementRevision: true);
        var lToan2Rev2 = db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbToan.Id,
            TextbookIndexRevision = 2,
            LessonNumber = 2,
            Title = "Bài 2: Phép cộng",
            StartPage = 10,
            EndPage = 13,
            Status = "confirmed"
        });

        LessonResolver.ResolveScheduleLessons(db, sch.Id, new ScheduleResolveOptions
        {
            SeriesId = "ket-noi-tri-thuc",
            Grade = 3
        });
        var itemAfterReindex = db.GetScheduleItem(itManualValid.Id)!;
        Assert.NotEqual(lToanRev1.Id, itemAfterReindex.MatchedLessonId);
        Assert.Equal(lToan2Rev2.Id, itemAfterReindex.MatchedLessonId);
        Assert.Equal("auto", itemAfterReindex.MatchMethod);

        // Fatal QA blocks resolution (CATALOG_QA_FAILED)
        db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tbToan.Id,
            TextbookIndexRevision = 2,
            LessonNumber = 3,
            Title = "Bài 3: Vượt trang",
            StartPage = 90,
            EndPage = 95,
            Status = "confirmed"
        });
        var resQaFail = LessonResolver.ResolveLesson(
            db,
            new TeachingScheduleItemRecord { Subject = "Toán", LessonTitle = "Bài 2: Phép cộng" },
            new LessonResolveContext { SeriesId = "ket-noi-tri-thuc", Grade = 3 });
        Assert.False(resQaFail.Matched);
        Assert.Equal("CATALOG_QA_FAILED", resQaFail.Reason);

        var anomalies = LessonGroundingValidator.DetectCatalogAnomalies(db, db.GetTextbook(tbToan.Id));
        Assert.Contains(anomalies, a => a.Code == "PAGE_OUT_OF_BOUNDS");
    }

    // =========================================================================
    // 4. EVIDENCE PACK BUILDER & GROUNDING VERIFIER
    // =========================================================================

    [Fact]
    public async Task EvidencePackBuilder_AndGroundingVerifier_VerifyCitationsPagesVolumeEntitiesAndFailClosedLlm()
    {
        var (_, db) = CreateSandboxDb();
        using var _ = db;

        var tb = db.CreateTextbook(new TextbookRecord
        {
            BookSeriesId = "ket-noi-tri-thuc",
            Grade = 3,
            Subject = "Toán",
            Volume = 1,
            Title = "Toán 3 Tập 1",
            PdfPath = Path.Combine(_sandboxRoot, "toan3.pdf"),
            IndexStatus = "uploaded"
        });

        db.ReplaceTextbookPagesAtomic(tb.Id, new[]
        {
            new TextbookPageRecord
            {
                PageNumber = 10,
                PrintedPageNumber = 10,
                TextContent = "Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12.",
                SearchableText = "Bài 5: Bảng nhân 6. Khám phá: 6 nhân 1 bằng 6. 6 nhân 2 bằng 12."
            },
            new TextbookPageRecord
            {
                PageNumber = 11,
                PrintedPageNumber = 11,
                TextContent = "Luyện tập: Bài 1 Tính nhẩm 6 x 3 = 18. Bài 2 Mỗi túi có 6 quả cam.",
                SearchableText = "Luyện tập: Bài 1 Tính nhẩm 6 x 3 = 18. Bài 2 Mỗi túi có 6 quả cam."
            }
        }, _ => true);

        // Seed stale rev 0 understanding, then build current rev 1 understanding
        db.UpsertPageUnderstanding(new PageUnderstandingRecord
        {
            Id = "stale_10",
            TextbookId = tb.Id,
            PageNumber = 10,
            TextbookIndexRevision = 0,
            UnderstandingJson = JsonSerializer.Serialize(new PageUnderstandingV1
            {
                PageNumber = 10,
                ContentBlocks = { new PageContentBlock { Id = "old_b1", Type = "paragraph", Text = "Nội dung cũ rev 0" } }
            })
        });

        var cat = db.AddCatalogLesson(new CatalogLessonRecord
        {
            TextbookId = tb.Id,
            TextbookIndexRevision = 1,
            LessonNumber = 5,
            Title = "Bảng nhân 6",
            StartPage = 10,
            EndPage = 11,
            Status = "confirmed"
        });

        // RequireUnderstandingReady must throw UNDERSTANDING_STALE when rev 0 is stale
        var exStale = Assert.Throws<EvidenceException>(() =>
            LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
            {
                CatalogLesson = cat,
                Textbook = db.GetTextbook(tb.Id),
                RequireUnderstandingReady = true
            }));
        Assert.Equal("UNDERSTANDING_STALE", exStale.Code);

        // Legacy text grounding skips stale rev 0 and falls back to fresh indexed textbook_pages + FTS5 hits
        var pack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
        {
            CatalogLesson = cat,
            Textbook = db.GetTextbook(tb.Id),
            AllowLegacyTextGrounding = true,
            FtsQuery = "Bảng nhân 6"
        });

        Assert.Equal(EvidenceSourceMode.GroundedPages, pack.EvidenceMode);
        Assert.Equal(10, pack.PageRange.StartPage);
        Assert.Equal(11, pack.PageRange.EndPage);
        Assert.Contains(pack.VerifiedReadings, r => r.Text.Contains("6 nhân 1 bằng 6"));
        Assert.DoesNotContain(pack.VerifiedReadings, r => r.Text.Contains("Nội dung cũ rev 0"));
        Assert.NotEmpty(pack.FtsHits);
        Assert.Equal(LessonEvidencePackBuilder.ComputeCorpusHash(pack), pack.CorpusHash);

        // Manual-only and Missing-source modes
        var manualPack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
        {
            Mode = EvidenceSourceMode.ManualOnly,
            Subject = "Hoạt động trải nghiệm",
            Grade = 3,
            Title = "Sinh hoạt dưới cờ tuần 1",
            ManualNotes = "Tổ chức trò chơi tập thể."
        });
        Assert.Equal("manual_only", manualPack.EvidenceModeCode);
        Assert.Contains("MANUAL_ONLY_SOURCE", manualPack.Warnings);

        var missingPack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
        {
            Mode = EvidenceSourceMode.MissingSource,
            Subject = "Toán",
            Grade = 3,
            Title = "Bài chưa có SGK"
        });
        Assert.Equal("missing_source", missingPack.EvidenceModeCode);
        Assert.Contains("MISSING_SOURCE", missingPack.Warnings);

        // Valid grounded plan passes deterministic verification
        var validPlan = new LessonPlanVerificationInput
        {
            Identity = new LessonIdentityInput { Subject = "Toán", Grade = 3, Volume = 1 },
            Activities =
            {
                new LessonActivityInput
                {
                    Id = "act-1",
                    Name = "Khám phá",
                    TeacherActions = "Giáo viên hướng dẫn HS đọc SGK trang 10 về 6 nhân 1 bằng 6.",
                    StudentActions = "Học sinh thực hành Bài 1 ở trang 11.",
                    SourceReferences = { new SourceReferenceInput { PdfPage = 10, SourceType = "text", Evidence = "6 nhân 1 bằng 6" } }
                }
            }
        };
        var validRes = GroundingVerifier.VerifyDeterministicGrounding(validPlan, pack);
        Assert.True(validRes.IsValid);

        // Hallucinated page number, volume mismatch, and unsupported invented number/entity caught
        var badPlan = new LessonPlanVerificationInput
        {
            Identity = new LessonIdentityInput { Subject = "Toán", Grade = 3, Volume = 2 },
            Activities =
            {
                new LessonActivityInput
                {
                    Id = "act-1",
                    Name = "Luyện tập",
                    TeacherActions = "Học sinh mở Tập 2 SGK trang 99 làm Bài 99 tính 789 + 456.",
                    StudentActions = "Làm bài vào vở.",
                    SourceReferences = { new SourceReferenceInput { PdfPage = 10, SourceType = "text", Evidence = "6 nhân 1 bằng 6" } }
                }
            }
        };
        var badRes = GroundingVerifier.VerifyDeterministicGrounding(badPlan, pack, new GroundingVerificationOptions
        {
            StrictUnsupportedEntities = true
        });
        Assert.False(badRes.IsValid);
        Assert.Contains(badRes.FatalErrors, e => e.Code == "VOLUME_MISMATCH");
        Assert.Contains(badRes.FatalErrors, e => e.Code == "HALLUCINATED_PAGE_NUMBER");
        Assert.Contains(badRes.FatalErrors, e => e.Code == "UNSUPPORTED_ENTITY_OR_NUMBER");

        // LLM verifier fails closed on malformed JSON
        var malformedHandler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(JsonSerializer.Serialize(new
            {
                choices = new[] { new { message = new { content = "NOT_VALID_JSON" } } }
            }), Encoding.UTF8, "application/json")
        });
        using var malformedClient = new AiGatewayClient(malformedHandler);
        var llmFail = await GroundingVerifier.VerifyLlmGroundingAsync(
            validPlan,
            pack,
            malformedClient,
            new LlmGroundingOptions { Provider = "9router", ApiKey = "rk" });
        Assert.False(llmFail.IsGrounded);
        Assert.True(llmFail.VerificationFailed);
        Assert.Equal("REVIEW", llmFail.Recommendation);
        Assert.Equal("GROUNDING_VERIFIER_INVALID_RESPONSE", llmFail.Code);
    }
}
