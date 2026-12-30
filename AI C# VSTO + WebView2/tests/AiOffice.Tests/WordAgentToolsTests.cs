using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class WordAgentToolsTests
{
    private sealed class CapturingWordHostAdapter : IWordHostAdapter
    {
        public WordInspectRequest? LastInspectRequest { get; private set; }
        public WordParagraphEditRequest? LastParagraphRequest { get; private set; }
        public WordTableEditRequest? LastTableRequest { get; private set; }
        public WordLayoutActionRequest? LastLayoutRequest { get; private set; }
        public WordReviewActionRequest? LastReviewRequest { get; private set; }
        public WordInsertDocxSectionRequest? LastDocxSectionRequest { get; private set; }
        public (string Base64, string? Alt)? LastImageCall { get; private set; }
        public WordInsertImageRequest? LastImageOptionsRequest { get; private set; }
        public WordChartRequest? LastChartRequest { get; private set; }
        public WordSmartArtRequest? LastSmartArtRequest { get; private set; }
        public WordShapeRequest? LastShapeRequest { get; private set; }
        public WordManageShapesRequest? LastManageShapesRequest { get; private set; }
        public WordInsertUtilityRequest? LastInsertUtilityRequest { get; private set; }
        public string? LastPreviewTarget { get; private set; }
        public VisualPreviewResult? NextPreviewResult { get; set; }
        public WordMailMergeRequest? LastMailMergeRequest { get; private set; }

        public Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default) =>
            Task.FromResult(new WordWorkspaceScanResult
            {
                Success = true,
                ParagraphCount = 30,
                TableCount = 2,
                SectionCount = 1,
                Summary = "30 đoạn, 2 bảng"
            });

        public Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default) =>
            Task.FromResult(new WordInspectResult { Success = true, DocumentLength = 500, Message = "Legacy inspect OK" });

        public Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default)
        {
            LastInspectRequest = request;
            return Task.FromResult(new WordInspectResult
            {
                Success = true,
                ParagraphCount = 30,
                StartParagraph = request.StartParagraph,
                ReturnedParagraphCount = 10,
                HasMore = true,
                TableCount = 2,
                BodyText = "[P21] Đoạn mẫu 21",
                Message = "Đã đọc phân đoạn 21..30."
            });
        }

        public Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default)
        {
            LastParagraphRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "edit_word_paragraphs", Message = $"Paragraph {request.Action} OK" });
        }

        public Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default)
        {
            LastTableRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "edit_word_table", Message = $"Table {request.Action} OK" });
        }

        public Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default)
        {
            LastLayoutRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "format_word_layout", Message = $"Layout {request.Action} OK" });
        }

        public Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default)
        {
            LastReviewRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_review_and_export", Message = $"Review {request.Action} OK" });
        }

        public Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default)
        {
            LastDocxSectionRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_insert_docx_section", Message = "Docx section OK" });
        }

        public Task<HostActionResult> InsertImageAsync(string base64Image, string? altTextTitle = null, CancellationToken ct = default)
        {
            LastImageCall = (base64Image, altTextTitle);
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insertImage", Message = "Image OK" });
        }

        public Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default)
        {
            LastImageOptionsRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insertImage", Message = "Image options OK" });
        }

        public Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default)
        {
            LastChartRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insert_word_chart", Message = "Chart OK" });
        }

        public Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default)
        {
            LastSmartArtRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insert_word_smartart", Message = "SmartArt OK" });
        }

        public Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default)
        {
            LastShapeRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insert_word_shape", Message = "Shape OK" });
        }

        public Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default)
        {
            LastManageShapesRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "manage_word_shapes", Message = $"ManageShapes {request.Action} OK" });
        }

        public Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default)
        {
            LastInsertUtilityRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "insert_word_element", Message = $"Element {request.Action} OK" });
        }

        public Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> ReplaceExactMatchAsync(string findText, string replaceText, int occurrenceIndex = 0, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertTableAsync(List<string> headers, List<List<string>> rows, string? title = null, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> InsertProcessDiagramAsync(string? title, List<ProcessDiagramStep> steps, CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default) => Task.FromResult(new HostActionResult { Success = true });
        public Task<WordLayoutAuditResult> AuditWordLayoutAsync(string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordLayoutAuditResult { IsClean = true });
        public Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? originalText, string fontName = "Times New Roman", CancellationToken ct = default) => Task.FromResult(new WordInspectAuditResult { IsClean = true });

        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetPageOrRange = null, CancellationToken ct = default)
        {
            LastPreviewTarget = targetPageOrRange;
            return Task.FromResult(NextPreviewResult ?? new VisualPreviewResult
            {
                Success = true,
                Host = "word",
                MimeType = "image/png",
                Base64Image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
                WidthPx = 800,
                HeightPx = 1131,
                PageNumber = 1,
                ScopeDescription = targetPageOrRange ?? "Trang 1"
            });
        }

        public Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default)
        {
            LastMailMergeRequest = request;
            return Task.FromResult(new HostActionResult
            {
                Success = true,
                Host = "word",
                Action = "word_mail_merge",
                Message = $"MailMerge {request.OutputMode} OK"
            });
        }
    }

    private static JsonElement ParseArgs(object obj)
    {
        var json = JsonSerializer.Serialize(obj);
        using var doc = JsonDocument.Parse(json);
        return doc.RootElement.Clone();
    }

    [Fact]
    public void ToolSchemas_IncludeAllNewWordToolsAndStructureActions()
    {
        var tools = OfficeAgentTools.GetOpenAiToolsDeclaration();
        var names = tools.Select(t => t.Function.Name).ToHashSet(StringComparer.Ordinal);

        Assert.Contains("scan_workspace", names);
        Assert.Contains("inspect_range", names);
        Assert.Contains("edit_word_paragraphs", names);
        Assert.Contains("edit_word_table", names);
        Assert.Contains("format_word_layout", names);
        Assert.Contains("word_review_and_export", names);
        Assert.Contains("manage_structure", names);

        var prompt = OfficeAgentLoop.BuildAgentSystemPrompt("word");
        Assert.Contains("edit_word_paragraphs", prompt);
        Assert.Contains("edit_word_table", prompt);
        Assert.Contains("format_word_layout", prompt);
        Assert.Contains("word_review_and_export", prompt);
        Assert.Contains("insertImage", prompt);
    }

    [Fact]
    public async Task ExecuteToolAsync_InspectRangePagination_DispatchesToInspectDocumentRangeAsync()
    {
        var host = new CapturingWordHostAdapter();
        var res = await OfficeAgentTools.ExecuteToolAsync(
            "inspect_range",
            ParseArgs(new
            {
                host = "word",
                startParagraph = 21,
                paragraphCount = 15,
                tableIndex = 2,
                includeTables = true,
                includeHeadersFooters = true
            }),
            new AgentExecutionOptions { Host = "word", WordAdapter = host });

        Assert.True(res.Success);
        Assert.NotNull(host.LastInspectRequest);
        Assert.Equal(21, host.LastInspectRequest!.StartParagraph);
        Assert.Equal(15, host.LastInspectRequest.ParagraphCount);
        Assert.Equal(2, host.LastInspectRequest.TableIndex);
        Assert.True(host.LastInspectRequest.IncludeTables);
        Assert.True(host.LastInspectRequest.IncludeHeadersFooters);
    }

    [Fact]
    public async Task ExecuteToolAsync_NewWordTools_DispatchCleanly()
    {
        var host = new CapturingWordHostAdapter();
        var opts = new AgentExecutionOptions { Host = "word", WordAdapter = host, Confirmed = true };

        var pRes = await OfficeAgentTools.ExecuteToolAsync("edit_word_paragraphs", ParseArgs(new
        {
            action = "replace",
            paragraphIndex = 5,
            text = "Đoạn văn mới",
            styleName = "Heading 2",
            align = "left"
        }), opts);
        Assert.True(pRes.Success);
        Assert.Equal("replace", host.LastParagraphRequest!.Action);
        Assert.Equal(5, host.LastParagraphRequest.ParagraphIndex);

        var tRes = await OfficeAgentTools.ExecuteToolAsync("edit_word_table", ParseArgs(new
        {
            action = "setCell",
            tableIndex = 1,
            row = 2,
            column = 3,
            text = "150.000",
            shadingHex = "#F2F4F7"
        }), opts);
        Assert.True(tRes.Success);
        Assert.Equal("setCell", host.LastTableRequest!.Action);
        Assert.Equal(2, host.LastTableRequest.Row);
        Assert.Equal(3, host.LastTableRequest.Column);

        var lRes = await OfficeAgentTools.ExecuteToolAsync("format_word_layout", ParseArgs(new
        {
            action = "pageSetup",
            paperSize = "A4",
            orientation = "landscape",
            marginLeftCm = 3.0
        }), opts);
        Assert.True(lRes.Success);
        Assert.Equal("pageSetup", host.LastLayoutRequest!.Action);
        Assert.Equal("landscape", host.LastLayoutRequest.Orientation);

        var imgRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "word",
            actionType = "insertImage",
            imageBase64 = "AAEC",
            altTextTitle = "Biểu đồ"
        }), opts);
        Assert.True(imgRes.Success);
        Assert.Equal("AAEC", host.LastImageCall!.Value.Base64);

        var secRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "word",
            actionType = "insertDocxSection",
            insertSignatureOnly = true,
            insertLocation = "End"
        }), opts);
        Assert.True(secRes.Success);
        Assert.True(host.LastDocxSectionRequest!.InsertSignatureOnly);
    }

    [Fact]
    public async Task ExecuteToolAsync_DestructiveWordActions_RequireInteractiveConfirmationEvenIfConfirmedTrue()
    {
        var host = new CapturingWordHostAdapter();
        var prompts = new List<AgentConfirmationRequest>();
        var opts = new AgentExecutionOptions
        {
            Host = "word",
            WordAdapter = host,
            Confirmed = true, // mimics WebView default
            RequestUserConfirmation = req =>
            {
                prompts.Add(req);
                return Task.FromResult(false); // user declines
            }
        };

        // Multi-paragraph delete must prompt and abort when rejected
        var delRes = await OfficeAgentTools.ExecuteToolAsync("edit_word_paragraphs", ParseArgs(new
        {
            action = "delete",
            paragraphIndex = 2,
            endParagraphIndex = 6
        }), opts);
        Assert.False(delRes.Success);
        Assert.True(delRes.Cancelled);
        Assert.Null(host.LastParagraphRequest);

        // Bulk resolveRevision must prompt and abort when rejected
        var revRes = await OfficeAgentTools.ExecuteToolAsync("word_review_and_export", ParseArgs(new
        {
            action = "resolveRevision",
            decision = "accept"
        }), opts);
        Assert.False(revRes.Success);
        Assert.True(revRes.Cancelled);
        Assert.Null(host.LastReviewRequest);

        Assert.Equal(2, prompts.Count);
    }

    [Theory]
    [InlineData("apply")]
    [InlineData("read")]
    [InlineData("remove")]
    public async Task BorderLayoutPassesScopeAndStyleToWord(string operation)
    {
        var host = new CapturingWordHostAdapter();
        var result = await OfficeAgentTools.ExecuteToolAsync("format_word_layout", ParseArgs(new
        {
            action = "border",
            sectionIndex = 2,
            border = new { target = "page", operation, scope = "firstPage",
                style = "double", color = "#000000", edges = new[] { "top", "right" }, distanceTopPt = 18 }
        }), new AgentExecutionOptions { Host = "word", WordAdapter = host });

        Assert.True(result.Success);
        Assert.Equal(2, host.LastLayoutRequest!.SectionIndex);
        var border = Assert.IsType<WordBorderRequest>(host.LastLayoutRequest.Border);
        Assert.Equal(operation, border.Operation);
        Assert.Equal("firstPage", border.Scope);
        Assert.Equal("double", border.Style);
        Assert.Equal(new[] { "top", "right" }, border.Edges);
        Assert.Equal(18, border.DistanceTopPt);
    }

    [Fact]
    public async Task BorderForSelectedCellUsesCapturedRangeAndRejectsAnotherCell()
    {
        var host = new CapturingWordHostAdapter();
        var captured = new AgentSelection { DocumentKey = "doc", Start = 22, End = 25 };
        var options = new AgentExecutionOptions
        {
            Host = "word", WordAdapter = host, UserGoal = "Xóa viền ô đang chọn", Selection = captured
        };

        var blocked = await OfficeAgentTools.ExecuteToolAsync("format_word_layout", ParseArgs(new
        {
            action = "border",
            border = new { target = "cell", operation = "remove", tableIndex = 1, row = 2, column = 3 }
        }), options);
        Assert.False(blocked.Success);
        Assert.Null(host.LastLayoutRequest);

        var result = await OfficeAgentTools.ExecuteToolAsync("format_word_layout", ParseArgs(new
        {
            action = "border", border = new { target = "cell", operation = "remove" }
        }), options);
        Assert.True(result.Success);
        Assert.Same(captured, host.LastLayoutRequest!.BorderSelection);
    }

    [Fact]
    public async Task ExportPdf_PathGuardAndOverwriteSafety_WorksAsExpected()
    {
        var host = new CapturingWordHostAdapter();
        var opts = new AgentExecutionOptions { Host = "word", WordAdapter = host, Confirmed = true };

        // Missing outputPath triggers self-correction
        var missingRes = await OfficeAgentTools.ExecuteToolAsync("word_review_and_export", ParseArgs(new
        {
            action = "exportPdf"
        }), opts);
        Assert.False(missingRes.Success);
        Assert.True(missingRes.SelfCorrectionNeeded);

        // System / UNC paths rejected
        var sysCheck = WordPathGuard.ValidateSafeOutputPath(@"C:\Windows\System32\bad.pdf", null, null, ".pdf");
        Assert.False(sysCheck.IsValid);
        var uncCheck = WordPathGuard.ValidateSafeOutputPath(@"\\fileserver\share\out.pdf", null, null, ".pdf");
        Assert.False(uncCheck.IsValid);

        // Valid temp path succeeds
        var tempPdf = Path.Combine(Path.GetTempPath(), $"aioffice_test_{Guid.NewGuid():N}.pdf");
        var okRes = await OfficeAgentTools.ExecuteToolAsync("word_review_and_export", ParseArgs(new
        {
            action = "exportPdf",
            outputPath = tempPdf
        }), opts);
        Assert.True(okRes.Success);
        Assert.Equal(Path.GetFullPath(tempPdf), host.LastReviewRequest!.OutputPath);
    }

    [Fact]
    public async Task WebViewBridgeDispatcher_RoutesNewWordActionsCleanly()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_word_bridge_" + Guid.NewGuid().ToString("N"));
        using var gateway = new AiGatewayClient();
        var wordHost = new CapturingWordHostAdapter();
        using var dispatcher = new WebViewBridgeDispatcher(
            new SharedConfigService(tempDir),
            gateway,
            hostContext: null,
            wordAdapter: wordHost);

        try
        {
            var r1 = await dispatcher.DispatchJsonAsync(@"{""id"":""1"",""action"":""word_inspect_range"",""payload"":{""startParagraph"":11,""paragraphCount"":20}}");
            var r2 = await dispatcher.DispatchJsonAsync(@"{""id"":""2"",""action"":""word_edit_paragraphs"",""payload"":{""action"":""read"",""paragraphIndex"":1}}");
            var r3 = await dispatcher.DispatchJsonAsync(@"{""id"":""3"",""action"":""word_edit_table"",""payload"":{""action"":""addRow"",""tableIndex"":1}}");
            var r4 = await dispatcher.DispatchJsonAsync(@"{""id"":""4"",""action"":""word_layout_action"",""payload"":{""action"":""insertBreak"",""breakType"":""page""}}");
            var r5 = await dispatcher.DispatchJsonAsync(@"{""id"":""5"",""action"":""word_review_export"",""payload"":{""action"":""listComments""}}");

            foreach (var raw in new[] { r1, r2, r3, r4, r5 })
            {
                using var doc = JsonDocument.Parse(raw);
                Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), raw);
            }

            Assert.Equal(11, wordHost.LastInspectRequest!.StartParagraph);
            Assert.Equal("read", wordHost.LastParagraphRequest!.Action);
            Assert.Equal("addRow", wordHost.LastTableRequest!.Action);
            Assert.Equal("insertBreak", wordHost.LastLayoutRequest!.Action);
            Assert.Equal("listComments", wordHost.LastReviewRequest!.Action);

            var r6 = await dispatcher.DispatchJsonAsync(@"{""id"":""6"",""action"":""word_insert_chart"",""payload"":{""chartType"":""column"",""title"":""Doanh thu""}}");
            var r7 = await dispatcher.DispatchJsonAsync(@"{""id"":""7"",""action"":""word_insert_smartart"",""payload"":{""layout"":""hierarchy"",""nodes"":[{""id"":""1"",""label"":""Giam doc""}]}}");
            var r8 = await dispatcher.DispatchJsonAsync(@"{""id"":""8"",""action"":""word_insert_shape"",""payload"":{""shapeType"":""textbox"",""text"":""Ghi chu""}}");
            var r9 = await dispatcher.DispatchJsonAsync(@"{""id"":""9"",""action"":""word_insert_utility"",""payload"":{""action"":""equation"",""text"":""a^2+b^2=c^2""}}");
            var r10 = await dispatcher.DispatchJsonAsync(@"{""id"":""10"",""action"":""word_insert_image"",""payload"":{""imageBase64"":""AAEC"",""widthCm"":8.5,""wrapType"":""square""}}");

            foreach (var raw in new[] { r6, r7, r8, r9, r10 })
            {
                using var doc = JsonDocument.Parse(raw);
                Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), raw);
            }
            Assert.Equal("column", wordHost.LastChartRequest!.ChartType);
            Assert.Equal("hierarchy", wordHost.LastSmartArtRequest!.Layout);
            Assert.Equal("textbox", wordHost.LastShapeRequest!.ShapeType);
            Assert.Equal("equation", wordHost.LastInsertUtilityRequest!.Action);
            Assert.Equal(8.5, wordHost.LastImageOptionsRequest!.WidthCm);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }

    [Fact]
    public async Task InsertTabTools_ChartSmartArtShapeElementAndMermaidBridge_WorkEndToEnd()
    {
        var tools = OfficeAgentTools.GetOpenAiToolsDeclaration().Select(t => t.Function.Name).ToHashSet(StringComparer.Ordinal);
        Assert.Contains("insert_word_chart", tools);
        Assert.Contains("insert_word_smartart", tools);
        Assert.Contains("insert_word_shape", tools);
        Assert.Contains("insert_word_element", tools);

        var prompt = OfficeAgentLoop.BuildAgentSystemPrompt("word");
        Assert.Contains("insert_word_chart", prompt);
        Assert.Contains("insert_word_smartart", prompt);

        var host = new CapturingWordHostAdapter();
        var renderedMermaidCalls = 0;
        var opts = new AgentExecutionOptions
        {
            Host = "word",
            WordAdapter = host,
            Confirmed = true,
            RenderMermaidToPngAsync = (code, _) =>
            {
                renderedMermaidCalls++;
                return Task.FromResult<string?>("data:image/png;base64,AAEC");
            }
        };

        // Chart
        var chartRes = await OfficeAgentTools.ExecuteToolAsync("insert_word_chart", ParseArgs(new
        {
            chartType = "column",
            title = "Bieu do 2026",
            categories = new[] { "Q1", "Q2" },
            series = new[] { new { name = "Doanh thu", values = new[] { 100.0, 200.0 } } },
            showDataLabels = true
        }), opts);
        Assert.True(chartRes.Success);
        Assert.Equal("Bieu do 2026", host.LastChartRequest!.Title);
        Assert.Single(host.LastChartRequest.Series);

        // SmartArt Tree
        var saRes = await OfficeAgentTools.ExecuteToolAsync("insert_word_smartart", ParseArgs(new
        {
            layout = "hierarchy",
            nodes = new[]
            {
                new { id = "1", label = "Tong giam doc", parentId = "" },
                new { id = "2", label = "Khoi Ky thuat", parentId = "1" }
            }
        }), opts);
        Assert.True(saRes.Success);
        Assert.Equal(2, host.LastSmartArtRequest!.Nodes.Count);

        // Shape
        var shRes = await OfficeAgentTools.ExecuteToolAsync("insert_word_shape", ParseArgs(new
        {
            shapeType = "roundedRectangle",
            text = "Hop quy trinh",
            fillHex = "#1E40AF",
            wrapType = "square"
        }), opts);
        Assert.True(shRes.Success);
        Assert.Equal("roundedRectangle", host.LastShapeRequest!.ShapeType);

        // Insert utility: equation
        var eqRes = await OfficeAgentTools.ExecuteToolAsync("insert_word_element", ParseArgs(new
        {
            action = "equation",
            text = "E = mc^2"
        }), opts);
        Assert.True(eqRes.Success);
        Assert.Equal("equation", host.LastInsertUtilityRequest!.Action);

        // Mermaid auto-render PNG -> Word document insert
        var mRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "word",
            actionType = "insertMermaidDiagram",
            diagramTitle = "Cay thu muc",
            mermaidCode = "graph TD\nA[Giam doc]-->B[Phong KT]",
            widthCm = 14.0
        }), opts);
        Assert.True(mRes.Success);
        Assert.Equal(1, renderedMermaidCalls);
        Assert.NotNull(host.LastImageOptionsRequest);
        Assert.Equal("Cay thu muc", host.LastImageOptionsRequest!.AltTextTitle);

        // Input path guard blocks system / UNC paths
        var badImg = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "word",
            actionType = "insertImage",
            imagePath = @"C:\Windows\win.ini"
        }), opts);
        Assert.False(badImg.Success);
        Assert.True(badImg.SelfCorrectionNeeded);
        Assert.False(WordPathGuard.ValidateSafeInputPath(@"\\server\share\a.png", null, null, ".png").IsValid);
    }

    [Fact]
    public async Task InspectShapesAndManageWordShapes_SchemaDispatchAndBridge_WorkEndToEnd()
    {
        var tools = OfficeAgentTools.GetOpenAiToolsDeclaration();
        var manageTool = tools.FirstOrDefault(t => t.Function.Name == "manage_word_shapes");
        Assert.NotNull(manageTool);

        var inspectTool = tools.First(t => t.Function.Name == "inspect_range");
        var inspectParamsJson = JsonSerializer.Serialize(inspectTool.Function.Parameters);
        Assert.Contains("includeShapes", inspectParamsJson);

        var prompt = OfficeAgentLoop.BuildAgentSystemPrompt("word");
        Assert.Contains("includeShapes=true", prompt);
        Assert.Contains("manage_word_shapes", prompt);
        Assert.Contains("write_vba_module", prompt);

        var host = new CapturingWordHostAdapter();
        var prompts = new List<AgentConfirmationRequest>();
        var approveDelete = false;
        var opts = new AgentExecutionOptions
        {
            Host = "word",
            WordAdapter = host,
            Confirmed = true,
            RequestUserConfirmation = req =>
            {
                prompts.Add(req);
                return Task.FromResult(approveDelete);
            }
        };

        // 1. inspect_range with only includeShapes = true must route to InspectDocumentRangeAsync
        var inspectRes = await OfficeAgentTools.ExecuteToolAsync("inspect_range", ParseArgs(new
        {
            host = "word",
            includeShapes = true
        }), opts);
        Assert.True(inspectRes.Success);
        Assert.NotNull(host.LastInspectRequest);
        Assert.True(host.LastInspectRequest!.IncludeShapes);

        // 2. manage_word_shapes: list
        var listRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "list"
        }), opts);
        Assert.True(listRes.Success);
        Assert.Equal("list", host.LastManageShapesRequest!.Action);

        // 3. manage_word_shapes: update
        var updateRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "update",
            shapeIndex = 2,
            text = "Khối mới",
            leftCm = 3.5,
            topCm = 4.0,
            fillHex = "#DBEAFE",
            fontSize = 12.0
        }), opts);
        Assert.True(updateRes.Success);
        Assert.Equal("update", host.LastManageShapesRequest!.Action);
        Assert.Equal(2, host.LastManageShapesRequest.ShapeIndex);
        Assert.Equal("Khối mới", host.LastManageShapesRequest.Text);
        Assert.Equal(3.5, host.LastManageShapesRequest.LeftCm);
        Assert.Equal("#DBEAFE", host.LastManageShapesRequest.FillHex);

        // 4. manage_word_shapes: repositionBatch with Updates list
        var batchRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "repositionBatch",
            shapeIndices = new[] { 1, 2 },
            deltaXCm = 1.5,
            deltaYCm = -0.5,
            updates = new object[]
            {
                new { shapeIndex = 1, text = "A", leftCm = 2.0 },
                new { shapeIndex = 2, text = "B", topCm = 5.0 }
            }
        }), opts);
        Assert.True(batchRes.Success);
        Assert.Equal("repositionBatch", host.LastManageShapesRequest!.Action);
        Assert.Equal(new[] { 1, 2 }, host.LastManageShapesRequest.ShapeIndices);
        Assert.Equal(1.5, host.LastManageShapesRequest.DeltaXCm);
        Assert.NotNull(host.LastManageShapesRequest.Updates);
        Assert.Equal(2, host.LastManageShapesRequest.Updates!.Count);
        Assert.Equal("A", host.LastManageShapesRequest.Updates[0].Text);

        // 5. manage_word_shapes: reflowToPage
        var reflowRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "reflowToPage",
            shapeIndices = new[] { 1, 2, 3 },
            targetPage = 2,
            anchorParagraphIndex = 15
        }), opts);
        Assert.True(reflowRes.Success);
        Assert.Equal("reflowToPage", host.LastManageShapesRequest!.Action);
        Assert.Equal(2, host.LastManageShapesRequest.TargetPage);
        Assert.Equal(15, host.LastManageShapesRequest.AnchorParagraphIndex);

        // 6. manage_word_shapes: delete single shape skips bulk confirmation gate
        var delSingleRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "delete",
            shapeIndex = 1
        }), opts);
        Assert.True(delSingleRes.Success);
        Assert.Empty(prompts);

        // 7. manage_word_shapes: bulk delete (>=2) and delete-all require confirmation
        var delMultiRejected = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "delete",
            shapeIndices = new[] { 1, 2 }
        }), opts);
        Assert.False(delMultiRejected.Success);
        Assert.True(delMultiRejected.Cancelled);

        var delAllRejected = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "delete"
        }), opts);
        Assert.False(delAllRejected.Success);
        Assert.True(delAllRejected.Cancelled);
        Assert.Equal(2, prompts.Count);

        approveDelete = true;
        var delAllApproved = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "delete"
        }), opts);
        Assert.True(delAllApproved.Success);
        Assert.Equal("delete", host.LastManageShapesRequest!.Action);

        // 8. Bridge action word_manage_shapes
        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_shapes_bridge_" + Guid.NewGuid().ToString("N"));
        using var gateway = new AiGatewayClient();
        using var dispatcher = new WebViewBridgeDispatcher(
            new SharedConfigService(tempDir),
            gateway,
            hostContext: null,
            wordAdapter: host);
        try
        {
            var bridgeResp = await dispatcher.DispatchJsonAsync(
                @"{""id"":""s1"",""action"":""word_manage_shapes"",""payload"":{""action"":""update"",""shapeName"":""Box1"",""text"":""Updated via bridge"",""leftCm"":4.2}}");
            using var doc = JsonDocument.Parse(bridgeResp);
            Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), bridgeResp);
            Assert.Equal("update", host.LastManageShapesRequest!.Action);
            Assert.Equal("Box1", host.LastManageShapesRequest.ShapeName);
            Assert.Equal("Updated via bridge", host.LastManageShapesRequest.Text);
            Assert.Equal(4.2, host.LastManageShapesRequest.LeftCm);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }

    [Fact]
    public void GetOpenAiToolsDeclaration_FiltersWordToolsAndVbaByGoal()
    {
        var wordOnly = OfficeAgentTools.GetOpenAiToolsDeclaration("word", "sửa bảng")
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);

        Assert.Contains("scan_workspace", wordOnly);
        Assert.Contains("inspect_range", wordOnly);
        Assert.Contains("capture_visual_preview", wordOnly);
        Assert.Contains("edit_word_paragraphs", wordOnly);
        Assert.Contains("edit_word_table", wordOnly);
        Assert.DoesNotContain("manage_word_shapes", wordOnly);
        Assert.DoesNotContain("word_mail_merge", wordOnly);

        var specialized = OfficeAgentTools.GetOpenAiToolsDeclaration("word", "Chỉnh SmartArt và trộn thư")
            .Select(t => t.Function.Name);
        Assert.Contains("manage_word_shapes", specialized);
        Assert.Contains("word_mail_merge", specialized);

        Assert.DoesNotContain("insert_excel_chart", wordOnly);
        Assert.DoesNotContain("edit_excel_structure", wordOnly);
        Assert.DoesNotContain("apply_formula_plan", wordOnly);
        Assert.DoesNotContain("write_vba_module", wordOnly);
        Assert.DoesNotContain("list_vba_modules", wordOnly);
        Assert.DoesNotContain("read_vba_module", wordOnly);

        var wordWithVba = OfficeAgentTools.GetOpenAiToolsDeclaration("word", "viết macro VBA kiểm tra")
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);
        Assert.Contains("write_vba_module", wordWithVba);
        Assert.Contains("edit_word_paragraphs", wordWithVba);
        Assert.DoesNotContain("insert_excel_chart", wordWithVba);

        var allTools = OfficeAgentTools.GetOpenAiToolsDeclaration()
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);
        Assert.Contains("edit_word_paragraphs", allTools);
        Assert.Contains("insert_excel_chart", allTools);
        Assert.Contains("write_vba_module", allTools);
        Assert.Contains("capture_visual_preview", allTools);
    }

    [Fact]
    public async Task ManageWordShapes_ConnectAndSmartArtActions_DispatchAndValidateCleanly()
    {
        var host = new CapturingWordHostAdapter();
        var opts = new AgentExecutionOptions { Host = "word", WordAdapter = host, Confirmed = true };

        var connectRes = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "connect",
            beginShapeIndex = 1,
            endShapeIndex = 2,
            beginShapeName = "StartBox",
            endShapeName = "EndBox",
            beginSite = 3,
            endSite = 1,
            lineHex = "#1E40AF"
        }), opts);
        Assert.True(connectRes.Success);
        Assert.Equal("connect", host.LastManageShapesRequest!.Action);
        Assert.Equal(1, host.LastManageShapesRequest.BeginShapeIndex);
        Assert.Equal(2, host.LastManageShapesRequest.EndShapeIndex);
        Assert.Equal("StartBox", host.LastManageShapesRequest.BeginShapeName);
        Assert.Equal("EndBox", host.LastManageShapesRequest.EndShapeName);
        Assert.Equal(3, host.LastManageShapesRequest.BeginSite);
        Assert.Equal(1, host.LastManageShapesRequest.EndSite);

        var readSa = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "readSmartArt",
            inlineShapeIndex = 1
        }), opts);
        Assert.True(readSa.Success);
        Assert.Equal("readSmartArt", host.LastManageShapesRequest!.Action);
        Assert.Equal(1, host.LastManageShapesRequest.InlineShapeIndex);

        var updateSa = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "updateSmartArtNode",
            inlineShapeIndex = 1,
            nodeIndex = 2,
            nodeText = "Phòng Kỹ thuật"
        }), opts);
        Assert.True(updateSa.Success);
        Assert.Equal("updateSmartArtNode", host.LastManageShapesRequest!.Action);
        Assert.Equal(2, host.LastManageShapesRequest.NodeIndex);
        Assert.Equal("Phòng Kỹ thuật", host.LastManageShapesRequest.NodeText);

        var addSa = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "addSmartArtNode",
            inlineShapeIndex = 1,
            nodeIndex = 2,
            nodeText = "Tổ QA",
            position = "below"
        }), opts);
        Assert.True(addSa.Success);
        Assert.Equal("addSmartArtNode", host.LastManageShapesRequest!.Action);
        Assert.Equal("below", host.LastManageShapesRequest.Position);

        var delSa = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "deleteSmartArtNode",
            inlineShapeIndex = 1,
            nodeIndex = 3
        }), opts);
        Assert.True(delSa.Success);
        Assert.Equal("deleteSmartArtNode", host.LastManageShapesRequest!.Action);
        Assert.Equal(3, host.LastManageShapesRequest.NodeIndex);

        var invalidIdx = await OfficeAgentTools.ExecuteToolAsync("manage_word_shapes", ParseArgs(new
        {
            action = "updateSmartArtNode",
            inlineShapeIndex = 0,
            nodeIndex = 1,
            nodeText = "Invalid"
        }), opts);
        Assert.False(invalidIdx.Success);
        Assert.True(invalidIdx.SelfCorrectionNeeded);
    }

    [Fact]
    public async Task CaptureVisualPreviewAndWordMailMerge_ToolAndBridgeDispatchCleanly()
    {
        var host = new CapturingWordHostAdapter
        {
            NextPreviewResult = new VisualPreviewResult
            {
                Success = true,
                Host = "word",
                MimeType = "image/png",
                Base64Image = "AQIDBA==",
                WidthPx = 800,
                HeightPx = 1131,
                PageNumber = 2,
                ScopeDescription = "Trang 2"
            }
        };
        var opts = new AgentExecutionOptions { Host = "word", WordAdapter = host, Confirmed = true };

        var previewRes = await OfficeAgentTools.ExecuteToolAsync("capture_visual_preview", ParseArgs(new
        {
            host = "word",
            target = "2"
        }), opts);
        Assert.True(previewRes.Success);
        Assert.Equal("2", host.LastPreviewTarget);
        Assert.Equal("AQIDBA==", previewRes.TransientImageBase64);
        Assert.Equal("image/png", previewRes.TransientImageMimeType);

        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_word_bridge2_" + Guid.NewGuid().ToString("N"));
        using var gateway = new AiGatewayClient();
        using var dispatcher = new WebViewBridgeDispatcher(
            new SharedConfigService(tempDir),
            gateway,
            hostContext: null,
            wordAdapter: host);
        try
        {
            var mmResp = await dispatcher.DispatchJsonAsync(
                @"{""id"":""mm1"",""action"":""word_mail_merge"",""payload"":{""outputMode"":""combinedDocx"",""records"":[{""HoTen"":""An""}]}}");
            using (var doc = JsonDocument.Parse(mmResp))
            {
                Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), mmResp);
            }
            Assert.NotNull(host.LastMailMergeRequest);
            Assert.Equal("combinedDocx", host.LastMailMergeRequest!.OutputMode);

            var vpResp = await dispatcher.DispatchJsonAsync(
                @"{""id"":""vp1"",""action"":""capture_visual_preview"",""payload"":{""host"":""word"",""target"":""selection""}}");
            using (var doc2 = JsonDocument.Parse(vpResp))
            {
                Assert.True(doc2.RootElement.GetProperty("ok").GetBoolean(), vpResp);
            }
            Assert.Equal("selection", host.LastPreviewTarget);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }
}
