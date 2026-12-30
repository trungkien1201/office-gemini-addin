using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace AiOffice.Tests;

public class WordMailMergeEngineTests
{
    internal class StubMailMergeWordHost : IWordHostAdapter
    {
        public WordMailMergeRequest? LastMailMergeRequest { get; private set; }
        public int MailMergeCalls { get; private set; }

        public Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default)
        {
            MailMergeCalls++;
            LastMailMergeRequest = request;
            return Task.FromResult(new HostActionResult
            {
                Success = true,
                Host = "word",
                Action = "word_mail_merge",
                Message = $"MailMerge {request.OutputMode} OK"
            });
        }

        public Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default) => Task.FromResult(new WordWorkspaceScanResult { Success = true });
        public Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default) => Task.FromResult(new WordInspectResult { Success = true });
        public Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default) => Task.FromResult(new WordInspectResult { Success = true });
        public Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceExactMatchAsync(string findText, string replaceText, int occurrenceIndex = 0, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertImageAsync(string base64Image, string? altTextTitle = null, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertTableAsync(List<string> headers, List<List<string>> rows, string? title = null, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertProcessDiagramAsync(string? title, List<ProcessDiagramStep> steps, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<WordLayoutAuditResult> AuditWordLayoutAsync(string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? originalText, string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordInspectAuditResult { IsClean = true });
        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetPageOrRange = null, CancellationToken ct = default) => Task.FromResult(new VisualPreviewResult { Success = true, Host = "word" });
    }

    private static byte[] CreateMailMergeTemplateDocx()
    {
        using var ms = new MemoryStream();
        using (var doc = WordprocessingDocument.Create(ms, WordprocessingDocumentType.Document))
        {
            var mainPart = doc.AddMainDocumentPart();
            var headerPart = mainPart.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(
                new Paragraph(
                    new Run(new Text("Hợp đồng số: «So")),
                    new Run(new Text("HopDong»"))));
            headerPart.Header.Save();

            var footerPart = mainPart.AddNewPart<FooterPart>();
            footerPart.Footer = new Footer(
                new Paragraph(
                    new Run(new Text("Kính gửi: {{HoTen}}"))));
            footerPart.Footer.Save();

            var headerId = mainPart.GetIdOfPart(headerPart);
            var footerId = mainPart.GetIdOfPart(footerPart);

            // Split {{HoTen}} across 3 runs with bold on first run
            var p1 = new Paragraph(
                new Run(new Text("Ông/Bà: ")),
                new Run(new RunProperties(new Bold()), new Text("{{Ho")),
                new Run(new Text("T")),
                new Run(new Text("en}}")),
                new Run(new Text(" - Số HĐ: «SoHopDong»")));

            var p2 = new Paragraph(
                new Run(new Text("Ngày ký: <<NgayKy>>")),
                new SimpleField(new Run(new RunProperties(new Italic()), new Text("«ChucVu»")))
                {
                    Instruction = " MERGEFIELD ChucVu "
                });

            var sectPr = new SectionProperties(
                new HeaderReference { Type = HeaderFooterValues.Default, Id = headerId },
                new FooterReference { Type = HeaderFooterValues.Default, Id = footerId },
                new PageSize { Width = 11906, Height = 16838 });

            mainPart.Document = new Document(new Body(p1, p2, sectPr));
            mainPart.Document.Save();
        }
        return ms.ToArray();
    }

    private static JsonElement ParseArgs(object obj)
    {
        using var doc = JsonDocument.Parse(JsonSerializer.Serialize(obj));
        return doc.RootElement.Clone();
    }

    [Fact]
    public void RenderSingleRecordDocx_ReplacesTokensAcrossBodySplitRunsHeaderFooterAndMergeField()
    {
        var templateBytes = CreateMailMergeTemplateDocx();
        var record = new Dictionary<string, string>
        {
            ["hoten"] = "Nguyễn Văn An",
            ["SoHopDong"] = "HD-2026/01",
            ["NgayKy"] = "01/12/2026",
            ["ChucVu"] = "Trưởng phòng"
        };

        var mergedBytes = WordMailMergeEngine.RenderSingleRecordDocx(templateBytes, record);
        using var ms = new MemoryStream(mergedBytes, writable: false);
        using var doc = WordprocessingDocument.Open(ms, false);

        var mainPart = doc.MainDocumentPart!;
        var body = mainPart.Document!.Body!;
        var bodyText = body.InnerText;

        Assert.Contains("Nguyễn Văn An", bodyText);
        Assert.Contains("HD-2026/01", bodyText);
        Assert.Contains("01/12/2026", bodyText);
        Assert.Contains("Trưởng phòng", bodyText);
        Assert.DoesNotContain("{{HoTen}}", bodyText);
        Assert.DoesNotContain("«SoHopDong»", bodyText);
        Assert.DoesNotContain("<<NgayKy>>", bodyText);

        // Verify bold formatting preserved on the first run of split token {{HoTen}}
        var boldMergedRun = body.Descendants<Run>()
            .FirstOrDefault(r => r.InnerText.Contains("Nguyễn Văn An", StringComparison.Ordinal));
        Assert.NotNull(boldMergedRun);
        Assert.NotNull(boldMergedRun!.RunProperties?.Bold);

        // Verify italic formatting preserved on SimpleField MERGEFIELD ChucVu
        var italicFieldRun = body.Descendants<Run>()
            .FirstOrDefault(r => r.InnerText.Contains("Trưởng phòng", StringComparison.Ordinal));
        Assert.NotNull(italicFieldRun);
        Assert.NotNull(italicFieldRun!.RunProperties?.Italic);

        // Verify Header & Footer replacement (including split run in Header)
        var headerText = mainPart.HeaderParts.Single().Header!.InnerText;
        Assert.Equal("Hợp đồng số: HD-2026/01", headerText);
        var footerText = mainPart.FooterParts.Single().Footer!.InnerText;
        Assert.Equal("Kính gửi: Nguyễn Văn An", footerText);
    }

    [Fact]
    public void RenderCombinedRecordsDocx_CreatesAllRecordsWithSectionOrPageBreaks()
    {
        var templateBytes = CreateMailMergeTemplateDocx();
        var records = new List<IDictionary<string, string>>
        {
            new Dictionary<string, string> { ["HoTen"] = "Trần Thị Bình", ["SoHopDong"] = "HD-01", ["NgayKy"] = "01/12/2026", ["ChucVu"] = "Chuyên viên" },
            new Dictionary<string, string> { ["HoTen"] = "Lê Văn Cường", ["SoHopDong"] = "HD-02", ["NgayKy"] = "02/12/2026", ["ChucVu"] = "Kế toán" },
            new Dictionary<string, string> { ["HoTen"] = "Phạm Thị Dung", ["SoHopDong"] = "HD-03", ["NgayKy"] = "03/12/2026", ["ChucVu"] = "Giám đốc" }
        };

        var sectionCombined = WordMailMergeEngine.RenderCombinedRecordsDocx(templateBytes, records, "sectionBreak");
        using (var ms = new MemoryStream(sectionCombined, writable: false))
        using (var doc = WordprocessingDocument.Open(ms, false))
        {
            var body = doc.MainDocumentPart!.Document!.Body!;
            var text = body.InnerText;
            Assert.Contains("Trần Thị Bình", text);
            Assert.Contains("Lê Văn Cường", text);
            Assert.Contains("Phạm Thị Dung", text);
            Assert.Contains("HD-01", text);
            Assert.Contains("HD-02", text);
            Assert.Contains("HD-03", text);

            var inlineSectPrCount = body.Elements<Paragraph>()
                .Count(p => p.ParagraphProperties?.GetFirstChild<SectionProperties>() != null);
            Assert.Equal(2, inlineSectPrCount);
        }

        var pageCombined = WordMailMergeEngine.RenderCombinedRecordsDocx(templateBytes, records, "pageBreak");
        using (var ms2 = new MemoryStream(pageCombined, writable: false))
        using (var doc2 = WordprocessingDocument.Open(ms2, false))
        {
            var body2 = doc2.MainDocumentPart!.Document!.Body!;
            Assert.Contains("Trần Thị Bình", body2.InnerText);
            Assert.Contains("Phạm Thị Dung", body2.InnerText);

            var pageBreakCount = body2.Descendants<Break>()
                .Count(b => b.Type != null && b.Type.Value == BreakValues.Page);
            Assert.Equal(2, pageBreakCount);
        }
    }

    [Fact]
    public void WordPathGuard_ValidateSafeOutputDirectory_EnforcesAllowedRoots()
    {
        var validDir = Path.Combine(Path.GetTempPath(), "aioffice_merge_out_" + Guid.NewGuid().ToString("N"));
        var ok = WordPathGuard.ValidateSafeOutputDirectory(validDir, null, null);
        Assert.True(ok.IsValid);
        Assert.Equal(Path.GetFullPath(validDir), ok.FullPath);

        Assert.False(WordPathGuard.ValidateSafeOutputDirectory(null, null, null).IsValid);
        Assert.False(WordPathGuard.ValidateSafeOutputDirectory(@"C:\Windows\System32\merge", null, null).IsValid);
        Assert.False(WordPathGuard.ValidateSafeOutputDirectory(@"\\fileserver\share\merge", null, null).IsValid);
    }

    [Fact]
    public async Task ExecuteToolAsync_WordMailMerge_EnforcesPathGuardAndConfirmationGates()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_mailmerge_tool_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        try
        {
            var templateFile = Path.Combine(tempDir, "template.docx");
            File.WriteAllBytes(templateFile, CreateMailMergeTemplateDocx());
            var existingOutFile = Path.Combine(tempDir, "existing_merged.docx");
            File.WriteAllBytes(existingOutFile, new byte[] { 1, 2, 3 });
            var newOutFile = Path.Combine(tempDir, "merged_output.docx");
            var separateDir = Path.Combine(tempDir, "separate_out");

            var host = new StubMailMergeWordHost();
            var prompts = new List<AgentConfirmationRequest>();
            var allowConfirm = false;
            var opts = new AgentExecutionOptions
            {
                Host = "word",
                WordAdapter = host,
                Confirmed = true,
                RequestUserConfirmation = req =>
                {
                    prompts.Add(req);
                    return Task.FromResult(allowConfirm);
                }
            };

            // 1. Path guard blocks unsafe templatePath, outputPath, outputDirectory, and invalid extension
            var badTpl = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = @"C:\Windows\win.ini",
                records = new[] { new { HoTen = "A" } },
                outputMode = "combinedDocx",
                outputPath = newOutFile
            }), opts);
            Assert.False(badTpl.Success);
            Assert.True(badTpl.SelfCorrectionNeeded);

            var badOutDir = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "A" } },
                outputMode = "separateDocx",
                outputDirectory = @"\\fileserver\share\out"
            }), opts);
            Assert.False(badOutDir.Success);
            Assert.True(badOutDir.SelfCorrectionNeeded);

            var badExt = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "A" } },
                outputMode = "combinedDocx",
                outputPath = Path.Combine(tempDir, "out.exe")
            }), opts);
            Assert.False(badExt.Success);
            Assert.True(badExt.SelfCorrectionNeeded);
            Assert.Equal(0, host.MailMergeCalls);

            // 2. Confirmation gate blocks separateDocx, insertIntoActive, and existing overwrite when declined
            var sepDeclined = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "A" } },
                outputMode = "separateDocx",
                outputDirectory = separateDir
            }), opts);
            Assert.False(sepDeclined.Success);
            Assert.True(sepDeclined.Cancelled);

            var insertDeclined = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "A" } },
                outputMode = "insertIntoActive"
            }), opts);
            Assert.False(insertDeclined.Success);
            Assert.True(insertDeclined.Cancelled);

            var overwriteDeclined = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "A" } },
                outputMode = "combinedDocx",
                outputPath = existingOutFile
            }), opts);
            Assert.False(overwriteDeclined.Success);
            Assert.True(overwriteDeclined.Cancelled);
            Assert.Equal(3, prompts.Count);
            Assert.Equal(0, host.MailMergeCalls);

            // 3. Valid new combinedDocx succeeds without confirmation prompt
            var okCombined = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "Nguyễn Văn An" } },
                outputMode = "combinedDocx",
                outputPath = newOutFile
            }), opts);
            Assert.True(okCombined.Success);
            Assert.Equal(1, host.MailMergeCalls);
            Assert.Equal(newOutFile, host.LastMailMergeRequest!.OutputPath);

            // 4. separateDocx succeeds when user confirms
            allowConfirm = true;
            var okSeparate = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = templateFile,
                records = new[] { new { HoTen = "Nguyễn Văn An" } },
                outputMode = "separateDocx",
                outputDirectory = separateDir,
                fileNamePattern = "HD_{HoTen}.docx"
            }), opts);
            Assert.True(okSeparate.Success);
            Assert.Equal(2, host.MailMergeCalls);
            Assert.Equal("separateDocx", host.LastMailMergeRequest!.OutputMode);
            Assert.Equal("HD_{HoTen}.docx", host.LastMailMergeRequest.FileNamePattern);

            // 5. Relative paths pass Level-1 Core validation so COM Level-2 resolves them against activeDocDir
            var relCombined = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = "template.docx",
                dataFilePath = "data.xlsx",
                outputMode = "combinedPdf",
                outputPath = "out\\merged.pdf"
            }), opts);
            Assert.True(relCombined.Success);
            Assert.Equal("template.docx", host.LastMailMergeRequest!.TemplatePath);
            Assert.Equal("data.xlsx", host.LastMailMergeRequest.DataFilePath);
            Assert.Equal("out\\merged.pdf", host.LastMailMergeRequest.OutputPath);

            var relSeparate = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                dataFilePath = "data.csv",
                outputMode = "separateDocx",
                outputDirectory = "merged_out"
            }), opts);
            Assert.True(relSeparate.Success);
            Assert.Equal("merged_out", host.LastMailMergeRequest!.OutputDirectory);

            var badTraversal = await OfficeAgentTools.ExecuteToolAsync("word_mail_merge", ParseArgs(new
            {
                templatePath = "..\\secret.docx",
                records = new[] { new { HoTen = "A" } },
                outputMode = "combinedDocx",
                outputPath = "out.docx"
            }), opts);
            Assert.False(badTraversal.Success);
            Assert.True(badTraversal.SelfCorrectionNeeded);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, recursive: true); } catch { }
        }
    }
}
