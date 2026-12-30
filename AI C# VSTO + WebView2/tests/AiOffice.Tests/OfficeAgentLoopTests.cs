using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Excel;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class OfficeAgentLoopTests
{
    private class FakeWordHost : IWordHostAdapter, IOfficeHostContext, IAgentSelectionHost
    {
        public string DocumentText { get; set; } = string.Empty;
        public int ShapeCount { get; set; }
        public int RebuildCalls { get; private set; }
        public int ReplaceCalls { get; private set; }
        public string? LastInsertedText { get; private set; }
        public string? LastPreviewTarget { get; private set; }
        public VisualPreviewResult? NextPreviewResult { get; set; }
        public AppliedWriteCheck? TableCheck { get; set; }
        public Func<WordTableEditRequest, HostActionResult>? TableHandler { get; set; }
        public string ActiveKey { get; set; } = "word-1";
        public string HostName => "Word";
        public Task<string> GetAgentDocumentKeyAsync(CancellationToken ct) => Task.FromResult(ActiveKey);
        public List<string>? SourceEvents { get; set; }
        public Task<AgentSelection> CaptureAgentSelectionAsync(CancellationToken ct)
        {
            SourceEvents?.Add("destination-selection");
            return Task.FromResult(new AgentSelection { DocumentKey = ActiveKey, TableIndex = 1 });
        }
        public Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default) =>
            Task.FromResult(new OfficeDocumentIdentity { DocumentKey = ActiveKey });
        public Task<string> GetSelectedTextAsync(CancellationToken ct = default) => Task.FromResult("");
        public Task<string> GetFullDocumentTextAsync(CancellationToken ct = default)
        {
            SourceEvents?.Add("destination-document");
            return Task.FromResult(DocumentText);
        }
        public Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default) => Task.FromResult(false);
        public Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default) => Task.FromResult<string?>(null);
        public Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default) => Task.CompletedTask;
        public Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default) => Task.CompletedTask;

        public Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default) =>
            Task.FromResult(new WordWorkspaceScanResult { Success = true, ParagraphCount = 3, ShapeCount = ShapeCount, Summary = "3 đoạn", SampleText = DocumentText });

        public Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default) =>
            Task.FromResult(new WordInspectResult { Success = true, DocumentLength = DocumentText.Length });

        public Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default) =>
            Task.FromResult(new WordInspectResult
            {
                Success = true,
                DocumentLength = DocumentText.Length,
                BodyText = DocumentText,
                StartParagraph = request?.StartParagraph ?? 1
            });

        public Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "edit_word_paragraphs" });

        public Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default) =>
            Task.FromResult(TableHandler?.Invoke(request) ?? new HostActionResult
                { Success = true, Host = "word", Action = "edit_word_table", WriteCheck = TableCheck });

        public Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "format_word_layout" });

        public Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_review_and_export" });

        public Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default)
        {
            ReplaceCalls++;
            DocumentText = text;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "replaceSelection" });
        }

        public Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default)
        {
            LastInsertedText = text;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word" });
        }

        public Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default)
        {
            ReplaceCalls++;
            DocumentText = text;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "replaceDocument" });
        }

        public Task<HostActionResult> ReplaceExactMatchAsync(string findText, string replaceText, int occurrenceIndex = 0, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default)
        {
            RebuildCalls++;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "rebuild_formatted_document" });
        }

        public Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default)
        {
            RebuildCalls++;
            return Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_insert_docx_section" });
        }

        public Task<HostActionResult> InsertImageAsync(string base64Image, string? altTextTitle = null, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "manage_word_shapes" });

        public Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertTableAsync(List<string> headers, List<List<string>> rows, string? title = null, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> InsertProcessDiagramAsync(string? title, List<ProcessDiagramStep> steps, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word" });

        public Task<WordLayoutAuditResult> AuditWordLayoutAsync(string fontName = "Times New Roman", CancellationToken ct = default) =>
            Task.FromResult(new WordLayoutAuditResult { IsClean = true, ActualText = DocumentText });

        public Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string fontName = "Times New Roman", CancellationToken ct = default) =>
            Task.FromResult(new WordLayoutAuditResult { IsClean = true, ActualText = DocumentText });

        public Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? originalText, string fontName = "Times New Roman", CancellationToken ct = default) =>
            Task.FromResult(new WordInspectAuditResult { IsClean = true, CurrentText = DocumentText });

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

        public Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "word", Action = "word_mail_merge" });
    }

    private sealed class FakeExcelHost : IExcelHostAdapter
    {
        public string? LastFormula { get; private set; }
        public AppliedWriteCheck? FormulaCheck { get; set; }

        public Task<WorkbookScanResult> ScanWorkbookAsync(int sampleRows = 5, CancellationToken ct = default) =>
            Task.FromResult(new WorkbookScanResult
            {
                Summary = new WorkbookScanSummary { TotalSheets = 1 },
                Digest = "Sheet1: A1:C5"
            });

        public Task<HostActionResult> InspectRangeAsync(string? targetAddress, string? sheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> InspectRangeWithOptionsAsync(ExcelInspectRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> UpdateRangeAsync(List<List<string>> values, string? expectedFingerprint, bool preserveFormulas, string? targetAddress, string? sheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> PreflightFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ApplyFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default)
        {
            LastFormula = actions[0].FormulasR1C1;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Message = "Applied " + LastFormula, WriteCheck = FormulaCheck, Details = new { snapshot = "saved" } });
        }

        public Task<HostActionResult> RestoreSnapshotAsync(string snapshotJson, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> StandardFormatExcelAsync(ExcelFormatOptions options, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> CreateTableAsync(List<string> headers, List<List<object?>> rows, string? tableName, string? sheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ManageWorksheetAsync(string actionType, string? sheetName, string? newSheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ExecuteExcelStructureAsync(ExcelStructureRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> InsertExcelChartAsync(ExcelChartRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> InsertExcelPivotAsync(ExcelPivotRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ManageExcelShapesAsync(ExcelManageShapesRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ExecuteExcelReviewOrExportAsync(ExcelReviewExportRequest request, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetAddress = null, string? sheetName = null, CancellationToken ct = default) =>
            Task.FromResult(new VisualPreviewResult
            {
                Success = true,
                Host = "excel",
                MimeType = "image/png",
                Base64Image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
                WidthPx = 1024,
                HeightPx = 640
            });
    }

    [Fact]
    public async Task RunAgentLoopAsync_ExcelSelfCorrectionOnUnsafeFormula_RecoversWithIndexMatch()
    {
        var fakeExcel = new FakeExcelHost();
        var stepTypes = new List<string>();
        var callCount = 0;

        Task<AiChatResponse> MockAi(List<AiChatMessage> msgs, List<AiToolDefinition> tools)
        {
            callCount++;
            return callCount switch
            {
                1 => Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall { Id = "c1", Function = new AiToolFunctionCall { Name = "apply_formula_plan", Arguments = "{\"sheetName\":\"Sheet1\",\"targetAddress\":\"D2:D5\",\"formula\":\"=XLOOKUP(A2,B:B,C:C)\"}" } }
                    }
                }),
                2 => Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall { Id = "c2", Function = new AiToolFunctionCall { Name = "apply_formula_plan", Arguments = "{\"sheetName\":\"Sheet1\",\"targetAddress\":\"D2:D5\",\"formula\":\"=IFERROR(INDEX(C:C,MATCH(A2,B:B,0)),0)\"}" } }
                    }
                }),
                _ => Task.FromResult(new AiChatResponse { Text = "Đã sửa xong công thức bằng INDEX/MATCH." })
            };
        }

        var result = await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Tính cột D ở Sheet1",
                Host = "excel",
                ContextOptions = new AgentExecutionOptions { Host = "excel", ExcelAdapter = fakeExcel }
            },
            MockAi,
            ev => stepTypes.Add(ev.Type));

        Assert.True(result.Success);
        Assert.True(result.Completed);
        Assert.Equal("=IFERROR(INDEX(C:C,MATCH(A2,B:B,0)),0)", fakeExcel.LastFormula);
        Assert.Contains("self_correction", stepTypes);
        Assert.Contains("finish", stepTypes);
    }

    [Fact]
    public async Task RunAgentLoopAsync_WordAntiHallucinationAndDualAgentAudit_WorksEndToEnd()
    {
        var fakeWord = new FakeWordHost
        {
            DocumentText = "ĐƠN XIN NGHỈ PHÉP\nTôi tên là: Nguyễn Văn A"
        };
        var stepTypes = new List<string>();
        var callCount = 0;
        var confirmations = 0;

        Task<AiChatResponse> MockAi(List<AiChatMessage> msgs, List<AiToolDefinition> tools)
        {
            callCount++;
            // Turn 1: writer lies about finishing without calling any write tool -> triggers Anti-Hallucination Guard
            if (callCount == 1)
            {
                return Task.FromResult(new AiChatResponse { Text = "Đã cập nhật xong file Word." });
            }
            // Turn 2: writer writes document with hallucinated phone field
            if (callCount == 2)
            {
                return Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall
                        {
                            Id = "w1",
                            Function = new AiToolFunctionCall
                            {
                                Name = "write_range_data",
                                Arguments = "{\"host\":\"word\",\"mode\":\"replaceDocument\",\"text\":\"ĐƠN XIN NGHỈ PHÉP\\nTôi tên là: Nguyễn Văn A\\nSố điện thoại: ....\"}"
                            }
                        }
                    }
                });
            }
            // Turn 3: writer finishes -> triggers Dual-Agent Auditor
            if (callCount == 3)
            {
                return Task.FromResult(new AiChatResponse { Text = "Hoàn thành." });
            }
            // Turn 4: Auditor LLM call (rejects due to hallucinated phone)
            if (callCount == 4)
            {
                return Task.FromResult(new AiChatResponse { Text = "{\"approved\":false,\"score\":4,\"issues\":[\"Tự ý thêm Số điện thoại\"]}" });
            }
            // Turn 5: Writer fixes document cleanly removing hallucinated field
            if (callCount == 5)
            {
                return Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall
                        {
                            Id = "w2",
                            Function = new AiToolFunctionCall
                            {
                                Name = "write_range_data",
                                Arguments = "{\"host\":\"word\",\"mode\":\"replaceDocument\",\"text\":\"ĐƠN XIN NGHỈ PHÉP\\nTôi tên là: Nguyễn Văn A\"}"
                            }
                        }
                    }
                });
            }
            // Turn 6: Writer finishes again -> triggers Auditor cycle 2
            if (callCount == 6)
            {
                return Task.FromResult(new AiChatResponse { Text = "Đã sửa chuẩn." });
            }
            // Turn 7: Auditor approves
            return Task.FromResult(new AiChatResponse { Text = "{\"approved\":true,\"score\":10,\"issues\":[]}" });
        }

        var result = await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Chuẩn hóa đơn xin nghỉ phép Word",
                Host = "word",
                OriginalDocumentText = "ĐƠN XIN NGHỈ PHÉP\nTôi tên là: Nguyễn Văn A",
                EnableDualAgentAudit = true,
                ContextOptions = new AgentExecutionOptions
                {
                    Host = "word", Confirmed = true, WordAdapter = fakeWord,
                    RequestUserConfirmation = request =>
                    {
                        Assert.Equal("replaceDocument", request.ActionType);
                        confirmations++;
                        return Task.FromResult(true);
                    }
                }
            },
            MockAi,
            ev => stepTypes.Add(ev.Type));

        Assert.True(result.Success);
        Assert.Equal(2, fakeWord.ReplaceCalls);
        Assert.Equal(2, confirmations);
        Assert.Contains("auditor_reject", stepTypes);
        Assert.Contains("auditor_pass", stepTypes);
        Assert.NotNull(result.AuditReport);
        Assert.True(result.AuditReport!.Approved);
    }

    [Fact]
    public void DetectMechanicalIssues_IdentifiesBrokenLinesUnderscoresAndHallucinatedFields()
    {
        var orig = "Tôi tên là: .......\nĐịa chỉ: .......";
        var broken = "Tôi tên là:\n.......\nĐịa chỉ: ____\nEmail: ....";

        var issues = OfficeAgentLoop.DetectMechanicalIssues(orig, broken);
        Assert.Contains(issues, i => i.Type == "BROKEN_LABEL_LINE");
        Assert.Contains(issues, i => i.Type == "UNDERSCORE_REPLACEMENT");
        Assert.Contains(issues, i => i.Type == "HALLUCINATED_FIELDS");
    }

    [Theory]
    [InlineData("insert_word_smartart", "{\"layout\":\"hierarchy\",\"nodes\":[{\"id\":\"1\",\"label\":\"Giam doc\"}]}")]
    [InlineData("insert_word_shape", "{\"shapeType\":\"rectangle\",\"text\":\"Hop 1\"}")]
    [InlineData("manage_word_shapes", "{\"action\":\"update\",\"shapeIndex\":1,\"text\":\"Da sua\"}")]
    public async Task RunAgentLoopAsync_WordSmartArtOrShapes_DoesNotTriggerDualAgentAuditOrRebuild(string toolName, string argsJson)
    {
        var fakeWord = new FakeWordHost
        {
            DocumentText = "Tai lieu co so do SmartArt va Shapes"
        };
        var stepTypes = new List<string>();
        var callCount = 0;

        Task<AiChatResponse> MockAi(List<AiChatMessage> msgs, List<AiToolDefinition> tools)
        {
            callCount++;
            if (callCount == 1)
            {
                return Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall
                        {
                            Id = "t1",
                            Function = new AiToolFunctionCall { Name = toolName, Arguments = argsJson }
                        }
                    }
                });
            }

            return Task.FromResult(new AiChatResponse { Text = "Đã hoàn tất thao tác trên sơ đồ/hình khối Word." });
        }

        var result = await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Chỉnh sửa sơ đồ hoặc shape trên Word",
                Host = "word",
                OriginalDocumentText = "Tai lieu co so do SmartArt va Shapes",
                EnableDualAgentAudit = true,
                ContextOptions = new AgentExecutionOptions { Host = "word", Confirmed = true, WordAdapter = fakeWord }
            },
            MockAi,
            ev => stepTypes.Add(ev.Type));

        Assert.True(result.Success);
        Assert.True(result.Completed);
        Assert.Equal(2, callCount);
        Assert.Equal(0, fakeWord.RebuildCalls);
        Assert.Equal(0, fakeWord.ReplaceCalls);
        Assert.Null(result.AuditReport);
        Assert.DoesNotContain("auditor_start", stepTypes);
        Assert.DoesNotContain("auditor_reject", stepTypes);
        Assert.DoesNotContain("auditor_pass", stepTypes);
        Assert.Contains("finish", stepTypes);
    }

    [Fact]
    public async Task RunAgentLoopAsync_CaptureVisualPreview_InjectsUserAttachmentMessageForNextAiTurn()
    {
        const string expectedBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
        var fakeWord = new FakeWordHost
        {
            NextPreviewResult = new VisualPreviewResult
            {
                Success = true,
                Host = "word",
                MimeType = "image/png",
                Base64Image = expectedBase64,
                WidthPx = 800,
                HeightPx = 1131,
                PageNumber = 1,
                Message = "Đã chụp trang 1"
            }
        };

        var callCount = 0;
        AiChatMessage? capturedToolMsg = null;
        AiChatMessage? capturedPreviewUserMsg = null;

        Task<AiChatResponse> MockAi(List<AiChatMessage> msgs, List<AiToolDefinition> tools)
        {
            callCount++;
            if (callCount == 1)
            {
                return Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall
                        {
                            Id = "vp_1",
                            Function = new AiToolFunctionCall
                            {
                                Name = "capture_visual_preview",
                                Arguments = "{\"host\":\"word\",\"target\":\"1\"}"
                            }
                        }
                    }
                });
            }

            if (callCount == 2)
            {
                var toolIdx = msgs.FindIndex(m => m.Role == "tool" && m.ToolCallId == "vp_1");
                if (toolIdx >= 0)
                {
                    capturedToolMsg = msgs[toolIdx];
                    if (toolIdx + 1 < msgs.Count)
                    {
                        capturedPreviewUserMsg = msgs[toolIdx + 1];
                    }
                }
            }

            return Task.FromResult(new AiChatResponse { Text = "Đã kiểm tra trực quan trang 1, bố cục sạch." });
        }

        var result = await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Kiểm tra trực quan trang 1 tài liệu Word",
                Host = "word",
                EnableDualAgentAudit = false,
                ContextOptions = new AgentExecutionOptions { Host = "word", Confirmed = true, WordAdapter = fakeWord }
            },
            MockAi);

        Assert.True(result.Success);
        Assert.True(result.Completed);
        Assert.Equal("1", fakeWord.LastPreviewTarget);
        Assert.NotNull(capturedToolMsg);
        Assert.DoesNotContain(expectedBase64, capturedToolMsg!.Content ?? string.Empty);

        Assert.NotNull(capturedPreviewUserMsg);
        Assert.Equal("user", capturedPreviewUserMsg!.Role);
        Assert.Contains("[VISUAL PREVIEW]", capturedPreviewUserMsg.Content);
        Assert.NotNull(capturedPreviewUserMsg.Attachments);
        var attachment = Assert.Single(capturedPreviewUserMsg.Attachments!);
        Assert.Equal("image/png", attachment.MimeType);
        Assert.Equal(expectedBase64, attachment.Base64);
    }

    [Fact]
    public async Task RunAgentLoopAsync_VisualPreviewWithSiblingToolCall_EmitsAllToolMessagesBeforePreviewUserMessage()
    {
        var expectedBase64 = Convert.ToBase64String(new byte[] { 137, 80, 78, 71, 9, 9 });
        var fakeWord = new FakeWordHost
        {
            DocumentText = "Tài liệu nhiều tool trong cùng 1 lượt",
            NextPreviewResult = new VisualPreviewResult
            {
                Success = true,
                Host = "word",
                MimeType = "image/png",
                Base64Image = expectedBase64,
                WidthPx = 800,
                HeightPx = 1100,
                PageNumber = 1,
                Message = "Đã chụp trang 1"
            }
        };

        var callCount = 0;
        List<AiChatMessage>? turn2Messages = null;

        Task<AiChatResponse> MockAi(List<AiChatMessage> msgs, List<AiToolDefinition> tools)
        {
            callCount++;
            if (callCount == 1)
            {
                return Task.FromResult(new AiChatResponse
                {
                    ToolCalls = new List<AiToolCall>
                    {
                        new AiToolCall
                        {
                            Id = "vp_multi",
                            Function = new AiToolFunctionCall
                            {
                                Name = "capture_visual_preview",
                                Arguments = "{\"host\":\"word\",\"target\":\"1\"}"
                            }
                        },
                        new AiToolCall
                        {
                            Id = "scan_multi",
                            Function = new AiToolFunctionCall
                            {
                                Name = "scan_workspace",
                                Arguments = "{\"host\":\"word\"}"
                            }
                        }
                    }
                });
            }

            if (callCount == 2)
            {
                turn2Messages = new List<AiChatMessage>(msgs);
            }

            return Task.FromResult(new AiChatResponse { Text = "Hoàn tất." });
        }

        var result = await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Kiểm tra trực quan và quét tài liệu Word",
                Host = "word",
                EnableDualAgentAudit = false,
                ContextOptions = new AgentExecutionOptions { Host = "word", Confirmed = true, WordAdapter = fakeWord }
            },
            MockAi);

        Assert.True(result.Success);
        Assert.NotNull(turn2Messages);
        var vpIdx = turn2Messages!.FindIndex(m => m.Role == "tool" && m.ToolCallId == "vp_multi");
        var scanIdx = turn2Messages.FindIndex(m => m.Role == "tool" && m.ToolCallId == "scan_multi");
        var previewUserIdx = turn2Messages.FindIndex(m => m.Role == "user" && (m.Content ?? string.Empty).Contains("[VISUAL PREVIEW]"));

        Assert.True(vpIdx >= 0);
        Assert.Equal(vpIdx + 1, scanIdx);
        Assert.Equal(scanIdx + 1, previewUserIdx);
    }
    [Theory]
    [InlineData("excel", "Tổng hợp các sheet và vẽ biểu đồ", "insert_excel_chart")]
    [InlineData("excel", "Tạo Pivot theo tháng", "insert_excel_pivot")]
    [InlineData("word", "Trộn thư cho danh sách khách hàng", "word_mail_merge")]
    [InlineData("word", "Bố trí lại SmartArt", "manage_word_shapes")]
    public async Task RunAgentLoopAsync_RetriesPrematureCompletionWithHostTools(string host, string goal, string expectedTool)
    {
        var calls = 0;
        await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest { UserGoal = goal, Host = host, MaxTurns = 2 },
            (messages, tools) =>
            {
                if (++calls == 1)
                    return Task.FromResult(new AiChatResponse { Text = "Đã hoàn tất." });

                var correction = messages[messages.Count - 1].Content;
                Assert.Contains("CAN THIỆP", correction);
                Assert.Contains(expectedTool, correction);
                Assert.DoesNotContain("Hãy gọi ngay 'write_range_data'", correction);
                Assert.Contains(tools, tool => tool.Function.Name == expectedTool);
                return Task.FromResult(new AiChatResponse { Text = "Cần thêm dữ liệu nguồn." });
            });

        Assert.Equal(2, calls);
    }

    [Fact]
    public void BuildAgentSystemPrompt_DescribesDashboardCleanupAndWordVisualChecks()
    {
        var excel = OfficeAgentLoop.BuildAgentSystemPrompt("excel");
        Assert.Matches("(?s)consolidateData.*createTable.*insert_excel_chart.*targetCell.*capture_visual_preview", excel);
        Assert.Matches("convertVietnameseEncoding.*normalizeDates.*splitColumn.*removeDuplicates.*apply_styling", excel);

        var word = OfficeAgentLoop.BuildAgentSystemPrompt("word");
        Assert.Matches("SmartArt, Chart.*Shape/Connector.*bắt buộc gọi capture_visual_preview", word);
    }

    [Fact]
    public async Task RunAgentLoopAsync_KeepsRecentInspectAndLatestPreviewAndExpandsWorkspaceTools()
    {
        var fake = new FakeWordHost { DocumentText = new string('x', 6000), ShapeCount = 1 };
        var calls = 0;
        await OfficeAgentLoop.RunAgentLoopAsync(
            new AgentRunRequest
            {
                UserGoal = "Kiểm tra bố cục",
                Host = "word",
                ContextOptions = new AgentExecutionOptions { Host = "word", WordAdapter = fake }
            },
            (messages, tools) =>
            {
                switch (++calls)
                {
                    case 1:
                        Assert.DoesNotContain(tools, tool => tool.Function.Name == "manage_word_shapes");
                        return ReplyWithTools("scan_workspace", "inspect_range", "capture_visual_preview");
                    case 2:
                        Assert.Contains(tools, tool => tool.Function.Name == "manage_word_shapes");
                        Assert.Contains(fake.DocumentText, messages.Find(m => m.Name == "inspect_range")!.Content);
                        return ReplyWithTools("inspect_range", "capture_visual_preview");
                    case 3:
                        Assert.All(messages.FindAll(m => m.Name == "inspect_range"),
                            message => Assert.Contains(fake.DocumentText, message.Content));
                        return ReplyWithTools("scan_workspace");
                    default:
                        var inspections = messages.FindAll(m => m.Name == "inspect_range");
                        using (var oldResult = System.Text.Json.JsonDocument.Parse(inspections[0].Content!))
                        {
                            Assert.Contains("đã rút gọn", oldResult.RootElement.GetProperty("Message").GetString());
                            Assert.False(oldResult.RootElement.TryGetProperty("Details", out _));
                        }
                        Assert.Equal("1_1", inspections[0].ToolCallId);
                        Assert.Contains(fake.DocumentText, inspections[1].Content);
                        var previews = messages.FindAll(m => m.Content?.StartsWith("[VISUAL PREVIEW]") == true);
                        Assert.Equal(2, previews.Count);
                        Assert.Null(previews[0].Attachments);
                        Assert.Single(previews[1].Attachments!);
                        return Task.FromResult(new AiChatResponse { Text = "Bố cục ổn định." });
                }
            });

        Assert.Equal(4, calls);

        Task<AiChatResponse> ReplyWithTools(params string[] names)
        {
            var toolCalls = new List<AiToolCall>();
            for (var i = 0; i < names.Length; i++)
            {
                toolCalls.Add(new AiToolCall
                {
                    Id = $"{calls}_{i}",
                    Function = new AiToolFunctionCall
                    {
                        Name = names[i],
                        Arguments = "{\"host\":\"word\",\"startParagraph\":1}"
                    }
                });
            }
            return Task.FromResult(new AiChatResponse { ToolCalls = toolCalls });
        }
    }
    [Fact]
    public async Task VerifiedWordDeleteReportsReadBackInsteadOfModelClaim()
    {
        var word = new FakeWordHost
        {
            TableCheck = new AppliedWriteCheck { Verified = true, Summary = "Bảng #1 còn 5 cột." }
        };
        var calls = 0;
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "word",
            UserGoal = "Xóa cột sáng/chiều",
            ContextOptions = new AgentExecutionOptions { Host = "word", WordAdapter = word, Confirmed = true }
        }, (_, _) => Task.FromResult(++calls == 1
            ? VerificationToolCall("edit_word_table", "{\"action\":\"deleteColumn\",\"column\":2}")
            : new AiChatResponse { Text = "Tôi đã làm một thao tác khác." }));

        Assert.True(result.Completed);
        Assert.Contains("Đã áp dụng và kiểm tra", result.FinalMessage);
        Assert.Contains("Bảng #1 còn 5 cột.", result.FinalMessage);
        Assert.DoesNotContain("thao tác khác", result.FinalMessage);
    }

    [Theory]
    [InlineData(false, "Đã áp dụng một phần")]
    [InlineData(null, "Chưa xác minh được")]
    public async Task UnverifiedExcelWriteStopsAndPreservesUndo(bool? verified, string status)
    {
        var excel = new FakeExcelHost
        {
            FormulaCheck = new AppliedWriteCheck { Verified = verified, Summary = "Sheet1!D2: #DIV/0!", Undo = "Hoàn tác Excel." }
        };
        var calls = 0;
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "excel",
            UserGoal = "Ghi công thức vào D2",
            ContextOptions = new AgentExecutionOptions { Host = "excel", ExcelAdapter = excel, Confirmed = true }
        }, (_, _) =>
        {
            calls++;
            return Task.FromResult(VerificationToolCall("apply_formula_plan", "{\"formula\":\"=1/0\",\"targetAddress\":\"D2\"}"));
        });

        Assert.Equal(1, calls);
        Assert.False(result.Completed);
        Assert.Contains(status, result.FinalMessage);
        Assert.Contains("Sheet1!D2", result.FinalMessage);
        Assert.Contains("Hoàn tác Excel", result.FinalMessage);
        Assert.NotNull(Assert.Single(result.ActionsTaken).Result.Details);
    }

    private static AiChatResponse VerificationToolCall(string name, string arguments) => new AiChatResponse
    {
        ToolCalls = new List<AiToolCall>
        {
            new AiToolCall { Id = "check_1", Function = new AiToolFunctionCall { Name = name, Arguments = arguments } }
        }
    };
    private sealed class ContinuationAiHandler : HttpMessageHandler
    {
        public int Calls { get; private set; }
        public bool AttachmentForwarded { get; private set; }
        public bool SortMode { get; set; }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            var body = await request.Content!.ReadAsStringAsync(ct);
            if (!body.Contains("\"tools\""))
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent("""{"choices":[{"message":{"content":"{\"readable\":true,\"summary\":\"Dữ liệu từ ảnh\"}"}}]}""")
                };
            Calls++;
            if (Calls > 35 && body.Contains("data:image/png;base64,")) AttachmentForwarded = true;
            object Tool(string name, string args, string id) => new
            {
                id, type = "function", function = new { name, arguments = args }
            };
            object Edit(string action, int row, string id) =>
                Tool("edit_word_table", JsonSerializer.Serialize(new { action, tableIndex = 1, row, rowValues = new[] { "updated" } }), id);

            object Sort(int first, int last, string id) => Tool("edit_word_table",
                JsonSerializer.Serialize(new { action = "sortRows", tableIndex = 1, row = first, endRow = last,
                    sortUnit = "rows", sortOrder = new[] { last, first } }), id);
            object message = Calls switch
            {
                1 when SortMode => new { role = "assistant", tool_calls = new[] { Sort(2, 3, "s1") } },
                36 when SortMode => new { role = "assistant", tool_calls = new[] { Sort(2, 3, "s1retry"), Sort(5, 6, "s2") } },
                1 => new { role = "assistant", tool_calls = new[] { Edit("setRow", 1, "r1"), Edit("setRow", 2, "r2"), Edit("formatTable", 1, "f1") } },
                36 => new { role = "assistant", tool_calls = new[]
                {
                    Edit("setRow", 1, "repeat1"), Edit("setRow", 2, "repeat2"),
                    Edit("formatTable", 1, "repeatf"), Edit("splitCell", 3, "split"), Edit("setRow", 3, "r3")
                } },
                > 36 => new { role = "assistant", content = "Đã xử lý phần có thể." },
                _ => new { role = "assistant", tool_calls = new[] { Tool("scan_workspace", "{\"host\":\"word\"}", "scan" + Calls) } }
            };
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(JsonSerializer.Serialize(new { choices = new[] { new { message } } }), Encoding.UTF8, "application/json")
            };
        }
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(false, true)]
    public async Task BridgeResumeAt35_DoesNotReplayAndRejectsStaleDestination(bool staleTable, bool missingAttachment)
    {
        var dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "office_resume_" + Guid.NewGuid().ToString("N"));
        var host = new FakeWordHost();
        var actualWrites = new List<int>();
        var formatCalls = 0;
        var fingerprint = "initial";
        host.TableHandler = request =>
        {
            if (request.Action == "read")
                return new HostActionResult
                {
                    Success = true, ContinuationFingerprint = fingerprint,
                    Details = new WordTableData { RowCount = 3, ColCount = 1, Rows = new()
                        { new() { "row1" }, new() { "row2" }, new() { "row3" } } }
                };
            if (request.Action == "formatTable")
            {
                formatCalls++;
                return new HostActionResult { ErrorType = "WordVerticalMergeFormat", Error = "Ô gộp dọc." };
            }
            if (request.Action == "splitCell") throw new InvalidOperationException("Tách ô không được phép chạy.");
            if (request.ExpectedFingerprint != null) Assert.Equal(fingerprint, request.ExpectedFingerprint);
            actualWrites.Add(request.Row!.Value);
            fingerprint += request.Row.Value;
            return new HostActionResult
            {
                Success = true, ContinuationFingerprint = fingerprint, PartialWrite = request.Row == 2,
                Message = request.Row == 2 ? "Bỏ qua cột 1." : "Đã viết dòng."
            };
        };

        using var handler = new ContinuationAiHandler();
        using var client = new AiGatewayClient(handler);
        WebViewBridgeDispatcher? dispatcher = null;
        try
        {
            dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(dir), client, host, host,
                eventPublisher: (name, payload) =>
                {
                    if (name != "agent_confirm_request") return;
                    var confirmId = payload.GetType().GetProperty("id")!.GetValue(payload);
                    _ = dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    {
                        id = "confirm", action = "resolve_agent_confirmation", payload = new { id = confirmId, approved = true }
                    }));
                });

            var initialData = await Send(new
            {
                host = "word", provider = "9router", apiKey = "test-key", model = "test-model",
                userGoal = "Cập nhật nội dung các dòng trong bảng theo ảnh", maxTurns = 99, enableDualAgentAudit = false,
                files = new[] { new { name = "source.png", mime = "image/png",
                    base64 = missingAttachment ? "" : "aW1hZ2U=" } }
            });
            if (missingAttachment)
            {
                Assert.Contains("không có dữ liệu tệp", initialData.GetProperty("finalMessage").GetString());
                Assert.Equal(0, handler.Calls);
                Assert.Empty(actualWrites);
                return;
            }
            Assert.True(initialData.GetProperty("reachedLimit").GetBoolean());
            Assert.Equal(35, initialData.GetProperty("turns").GetInt32());
            Assert.Contains("Áp dụng một phần. Bỏ qua cột 1.", initialData.GetProperty("continuationHistory").GetString());
            var token = initialData.GetProperty("continuationId").GetString();

            var next = new { continuationId = token, provider = "9router", apiKey = "test-key", model = "test-model", interactiveConfirm = true };
            host.ActiveKey = "different-file";
            Assert.Contains("đúng tài liệu", (await Send(next)).GetProperty("finalMessage").GetString());
            host.ActiveKey = "word-1";
            if (staleTable) fingerprint += "-external-change";

            var resumed = await Send(next);
            Assert.Contains("Bỏ qua cột 1", resumed.GetProperty("continuationHistory").GetString());
            if (staleTable) Assert.Contains("đã khác trạng thái", resumed.GetProperty("continuationHistory").GetString());
            Assert.True(handler.AttachmentForwarded);
            Assert.Contains("đã dùng", (await Send(next)).GetProperty("finalMessage").GetString());
            Assert.Equal(staleTable ? new[] { 1, 2 } : new[] { 1, 2, 3 }, actualWrites.ToArray());
            Assert.Equal(1, formatCalls);
        }
        finally
        {
            dispatcher?.Dispose();
            if (System.IO.Directory.Exists(dir)) System.IO.Directory.Delete(dir, true);
        }

        async Task<JsonElement> Send(object payload)
        {
            var json = await dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new { id = "agent", action = "run_agent_loop", payload }));
            using var parsed = JsonDocument.Parse(json);
            Assert.True(parsed.RootElement.GetProperty("ok").GetBoolean(), json);
            return parsed.RootElement.GetProperty("data").Clone();
        }
    }
    [Fact]
    public async Task WordSortPreviewsOnceAndBlocksStructuralFallbacksAndReplay()
    {
        var host = new FakeWordHost();
        var requests = new List<(string Action, bool Preview, string? Fingerprint)>();
        host.TableHandler = request =>
        {
            requests.Add((request.Action, request.PreviewOnly, request.ExpectedFingerprint));
            Assert.Equal("word-1", request.ExpectedDocumentKey);
            Assert.Equal(2, request.TableIndex);
            Assert.Equal(new[] { 3, 2 }, request.SortOrder);
            return request.PreviewOnly
                ? new HostActionResult { Success = true, Details = new AgentEditPreview { Fingerprint = "revision", Summary = "Bảng #2 hàng 2–3" } }
                : new HostActionResult { Success = true, WriteCheck = new AppliedWriteCheck { Verified = true, Summary = "Thứ tự đã kiểm tra" } };
        };
        var confirms = 0;
        var calls = 0;
        const string sort = "{\"action\":\"sortRows\",\"tableIndex\":2,\"row\":2,\"endRow\":3,\"sortUnit\":\"rows\",\"sortOrder\":[3,2]}";
        AiToolCall Tool(string id, string name, string data) => new()
        { Id = id, Function = new AiToolFunctionCall { Name = name, Arguments = data } };
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "word", UserGoal = "Sắp xếp bảng #2", EnableDualAgentAudit = false,
            ContextOptions = new AgentExecutionOptions
            {
                Host = "word", WordAdapter = host, Selection = new AgentSelection { DocumentKey = "word-1" },
                RequestUserConfirmation = preview =>
                {
                    confirms++;
                    Assert.Contains("Bảng #2", preview.PreviewText);
                    return Task.FromResult(true);
                }
            }
        }, (_, _) => Task.FromResult(++calls == 1
            ? new AiChatResponse { ToolCalls = new List<AiToolCall>
            {
                Tool("split", "edit_word_table", "{\"action\":\"splitCell\",\"tableIndex\":2}"),
                Tool("format", "apply_styling", "{}"),
                Tool("apply", "edit_word_table", sort),
                Tool("repeat", "edit_word_table", sort)
            } }
            : new AiChatResponse { Text = "Hoàn tất." }));
        Assert.Equal(1, confirms);
        Assert.Equal(new[] { ("sortRows", true, (string?)null), ("sortRows", false, "revision") }, requests.ToArray());
        Assert.Contains(result.ActionsTaken, record => record.Result.Error?.Contains("đã có lần sắp xếp") == true);
    }

    [Fact]
    public async Task WordSortStalePreviewReturnsFailureWithoutFallback()
    {
        var host = new FakeWordHost();
        var applyCalls = 0;
        host.TableHandler = request =>
        {
            if (request.PreviewOnly)
                return new HostActionResult { Success = true, Details = new AgentEditPreview { Fingerprint = "old" } };
            applyCalls++;
            Assert.Equal("old", request.ExpectedFingerprint);
            return new HostActionResult { ErrorType = "AgentTargetBlocked", Error = "Bảng đã thay đổi sau khi xem trước." };
        };
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "word", UserGoal = "Đổi thứ tự bảng", EnableDualAgentAudit = false,
            ContextOptions = new AgentExecutionOptions
            {
                Host = "word", WordAdapter = host, Selection = new AgentSelection { DocumentKey = "word-1" },
                RequestUserConfirmation = _ => Task.FromResult(true)
            }
        }, (_, _) => Task.FromResult(VerificationToolCall("edit_word_table",
            "{\"action\":\"sortRows\",\"tableIndex\":1,\"row\":2,\"endRow\":3,\"sortUnit\":\"rows\",\"sortOrder\":[3,2]}")));
        Assert.Equal(1, applyCalls);
        Assert.False(result.Success);
        Assert.Contains("đã thay đổi sau khi xem trước", result.FinalMessage);
    }
    [Theory]
    [InlineData(false, 2)]
    [InlineData(true, 0)]
    public async Task BridgeContinuesSortingOnlyOnDisjointRowsWithSavedFingerprint(bool autoApply, int expectedPrompts)
    {
        var dir = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "office_sort_resume_" + Guid.NewGuid().ToString("N"));
        var host = new FakeWordHost();
        var applied = new List<int>();
        var prompts = 0;
        host.TableHandler = request =>
        {
            Assert.Equal("sortRows", request.Action);
            Assert.Equal(request.Row == 5 ? "after-2" : null, request.ExpectedCheckpointFingerprint);
            if (request.PreviewOnly)
                return new HostActionResult { Success = true, Details = new AgentEditPreview { Fingerprint = "preview-" + request.Row } };
            Assert.Equal("preview-" + request.Row, request.ExpectedFingerprint);
            applied.Add(request.Row!.Value);
            return new HostActionResult
            {
                Success = true, ContinuationFingerprint = "after-" + request.Row,
                WriteCheck = new AppliedWriteCheck { Verified = true, Summary = "Đã so bảng." }
            };
        };

        using var handler = new ContinuationAiHandler { SortMode = true };
        using var client = new AiGatewayClient(handler);
        WebViewBridgeDispatcher? dispatcher = null;
        try
        {
            dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(dir), client, host, host,
                eventPublisher: (name, payload) =>
                {
                    if (name != "agent_confirm_request") return;
                    prompts++;
                    var confirmId = payload.GetType().GetProperty("id")!.GetValue(payload);
                    _ = dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    {
                        id = "confirm", action = "resolve_agent_confirmation", payload = new { id = confirmId, approved = true }
                    }));
                });
            var checkpoint = await Send(new
            {
                host = "word", provider = "9router", apiKey = "test-key", model = "test-model",
                userGoal = "Sắp xếp bảng #1", enableDualAgentAudit = false, interactiveConfirm = true, agentAutoApply = autoApply
            });
            var token = checkpoint.GetProperty("continuationId").GetString();
            Assert.False(string.IsNullOrEmpty(token));
            var continued = await Send(new
                { continuationId = token, provider = "9router", apiKey = "test-key", model = "test-model", interactiveConfirm = true, agentAutoApply = autoApply });
            Assert.Equal(new[] { 2, 5 }, applied.ToArray());
            Assert.Equal(expectedPrompts, prompts);
            Assert.Contains("đã có lần sắp xếp", continued.GetProperty("continuationHistory").GetString());
        }
        finally
        {
            dispatcher?.Dispose();
            if (System.IO.Directory.Exists(dir)) System.IO.Directory.Delete(dir, true);
        }

        async Task<JsonElement> Send(object payload)
        {
            var json = await dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new { id = "sort", action = "run_agent_loop", payload }));
            using var parsed = JsonDocument.Parse(json);
            Assert.True(parsed.RootElement.GetProperty("ok").GetBoolean(), json);
            return parsed.RootElement.GetProperty("data").Clone();
        }
    }
    private sealed class SourceOrderHandler : HttpMessageHandler
    {
        public List<string> Events { get; } = new();
        public string? FirstBody { get; private set; }
        public bool DenyRead { get; set; }
        public bool AskForDestinationOnFirstCall { get; set; }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            var body = await request.Content!.ReadAsStringAsync(ct);
            FirstBody ??= body;
            var tools = body.Contains("\"tools\"");
            Events.Add(tools ? "office-ai" : "source-ai");
            var message = new
            {
                content = tools ? "Cần xác nhận yêu cầu." : AskForDestinationOnFirstCall && Events.Count == 1
                    ? """{"readable":false,"error":"Chưa thấy tệp đích đính kèm."}""" : DenyRead
                    ? """{"readable":false,"error":"Không đọc được trang scan."}"""
                    : """{"readable":true,"summary":"Exam heading from attachment"}""",
                tool_calls = tools ? null : new[] { new { id = "blocked", type = "function",
                    function = new { name = "scan_workspace", arguments = "{}" } } }
            };
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(JsonSerializer.Serialize(new { choices = new[] { new { message } } }), Encoding.UTF8, "application/json")
            };
        }
    }

    [Theory]
    [InlineData("Thêm viền trang đen hai nét quanh cả hai trang, giữ nguyên nội dung", "", "pdf", false, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Thêm viền trang đen hai nét quanh cả hai trang, giữ nguyên nội dung", "", "pdf", true, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Kẻ viền ngoài bảng", "", "pdf", false, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Đổi viền trái của đoạn", "", "pdf", false, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Xóa viền ô đang chọn", "", "pdf", false, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Đọc file này", "", "pdf", false, "source-ai")]
    [InlineData("Đọc file này", "Nội dung riêng đang mở", "pdf", false, "source-ai")]
    [InlineData("Soạn đề theo file này và chèn vào Word", "", "pdf", false, "source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Soạn đề theo file này và chèn vào Word", "", "pdf", true, "source-ai")]
    [InlineData("lấy thông tin trong ảnh điền vào file này cho tôi", "Mẫu Word hiện hành", "image", false, "source-ai,source-ai,destination-selection,destination-document,office-ai")]
    [InlineData("Tóm tắt file này", "Nội dung riêng đang mở", "text", false, "source-ai")]
    [InlineData("Đọc tài liệu đang mở", "Nội dung Word", "none", false, "destination-selection,destination-document,office-ai")]
    [InlineData("Trích xuất hướng dẫn điền vào Word từ file đang mở", "Nội dung Word", "none", false, "destination-selection,destination-document,office-ai")]
    [InlineData("Đọc file đính kèm", "", "none", false, "")]
    [InlineData("Đọc file này", "", "broken", false, "")]
    [InlineData("Giải thích phép nhân", "", "none", false, "source-ai")]
    public async Task AttachmentRoutingKeepsSourceSeparateFromDestination(
        string goal, string document, string attachment, bool denyRead, string expected)
    {
        using var handler = new SourceOrderHandler { DenyRead = denyRead, AskForDestinationOnFirstCall = attachment == "image" };
        using var client = new AiGatewayClient(handler);
        var host = new FakeWordHost { DocumentText = document, SourceEvents = handler.Events };
        var directory = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "office_sources_" + Guid.NewGuid().ToString("N"));
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(directory), client, host, host);
        try
        {
            var pdf = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
            var font = pdf.AddStandard14Font(UglyToad.PdfPig.Fonts.Standard14Fonts.Standard14Font.Helvetica);
            pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4)
                .AddText("Exam heading from attachment", 12, new UglyToad.PdfPig.Core.PdfPoint(40, 750), font);
            var files = attachment == "pdf" || attachment == "broken"
                ? new[] { new { mime = "application/pdf", base64 = attachment == "pdf" ? Convert.ToBase64String(pdf.Build()) : "!" } }
                : attachment == "image" ? new[] { new { mime = "image/png", base64 = "aW1hZ2U=" } } : null;
            var reply = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
            {
                id = "source-choice", action = "run_agent_loop",
                payload = new { host = "word", provider = "9router", apiKey = "test", userGoal = goal,
                    attachmentText = attachment == "text" ? "Local CSV content" : null, files, maxTurns = 1 }
            }));
            using var result = JsonDocument.Parse(reply);
            Assert.True(result.RootElement.GetProperty("ok").GetBoolean(), reply);
            Assert.Equal(expected, string.Join(",", handler.Events));
            if (attachment == "pdf") Assert.Contains("Exam heading from attachment", handler.FirstBody);
            if (attachment == "text") Assert.Contains("Local CSV content", handler.FirstBody);
            if (attachment == "image")
            {
                Assert.Contains("data:image/png;base64,", handler.FirstBody);
                using var request = JsonDocument.Parse(handler.FirstBody!);
                var system = request.RootElement.GetProperty("messages")[0].GetProperty("content").GetString();
                Assert.Contains("Không yêu cầu đính kèm file đích", system);
                Assert.DoesNotContain("Mẫu Word hiện hành", system);
            }
            if (expected == "source-ai") Assert.Empty(result.RootElement.GetProperty("data").GetProperty("actionsTaken").EnumerateArray());
        }
        finally
        {
            if (System.IO.Directory.Exists(directory)) System.IO.Directory.Delete(directory, true);
        }
    }
    [Theory]
    [InlineData(false, false, false)]
    [InlineData(false, false, true)]
    [InlineData(false, true, false)]
    [InlineData(false, true, true)]
    [InlineData(true, false, false)]
    [InlineData(true, false, true)]
    [InlineData(true, true, false)]
    [InlineData(true, true, true)]
    public async Task ConversationReusesExtractedTextAcrossChatAndAgent(bool google, bool firstAgent, bool secondAgent)
    {
        const string image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+aSE0AAAAASUVORK5CYII=";
        const string first = "Chuyển text cho tôi";
        const string followUp = "chèn vào Word cho tôi";
        const string transcript = "QUYẾT ĐỊNH\nĐiều 1. Thời điểm áp dụng: 01/07/2023.\nĐiều 2. Giữ nguyên số 36.";
        var host = new FakeWordHost();
        var provider = google ? "google" : "9router";
        var calls = 0;
        using var gateway = new AiGatewayClient(new HistoryHttpHandler(body =>
        {
            calls++;
            var messages = body.GetProperty(google ? "contents" : "messages");
            if (calls == 1)
            {
                var user = messages[messages.GetArrayLength() - 1];
                if (google)
                    Assert.Equal(image, user.GetProperty("parts")[1].GetProperty("inline_data").GetProperty("data").GetString());
                else
                    Assert.Equal("data:image/png;base64," + image,
                        user.GetProperty("content")[1].GetProperty("image_url").GetProperty("url").GetString());
                return Reply(transcript);
            }

            // Chat Completions sends the history instruction and, in Agent, the playbook.
            var offset = google ? 0 : secondAgent ? 2 : 1;
            string? TextAt(int index) => google
                ? messages[index].GetProperty("parts")[0].GetProperty("text").GetString()
                : messages[index].GetProperty("content").GetString();
            Assert.Equal(first, TextAt(offset));
            Assert.Equal(google ? "model" : "assistant", messages[offset + 1].GetProperty("role").GetString());
            Assert.Equal(transcript, TextAt(offset + 1));
            Assert.Equal(followUp, TextAt(offset + 2));
            Assert.DoesNotContain(google ? "inline_data" : "image_url", body.GetRawText());
            Assert.DoesNotContain("OLD_TOOL_RESULT", body.GetRawText());

            if (!secondAgent)
                return Reply(JsonSerializer.Serialize(new { message = "Đề xuất chèn", actions = new[] { new { type = "insertAfterSelection", newText = transcript } } }));
            if (calls == 3)
            {
                if (google)
                    Assert.Equal("write_range_data", messages[offset + 4].GetProperty("parts")[0].GetProperty("functionResponse").GetProperty("name").GetString());
                else
                    Assert.Equal("insert-1", messages[offset + 4].GetProperty("tool_call_id").GetString());
                return Reply("Đã chèn.");
            }
            Assert.False(messages[offset + 1].TryGetProperty("tool_calls", out _));
            var args = new { host = "word", mode = "insertAfterSelection", text = transcript };
            return google
                ? new { candidates = new[] { new { content = new { parts = new[] { new { functionCall = new { name = "write_range_data", args } } } } } } }
                : new { choices = new[] { new { message = new { tool_calls = new[] { new { id = "insert-1", type = "function",
                    function = new { name = "write_range_data", arguments = JsonSerializer.Serialize(args) } } } } } } };
        }));
        using var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(
            System.IO.Path.Combine(System.IO.Path.GetTempPath(), "chat-test-" + Guid.NewGuid())), gateway, host, host);
        var extracted = await Send(firstAgent, first, new[] { new { name = "source.png", mime = "image/png", base64 = image } }, Array.Empty<object>());
        Assert.Equal(transcript, extracted);
        var reply = await Send(secondAgent, followUp, Array.Empty<object>(),
            new[] { new { user = first, assistant = extracted, base64 = image, tool_calls = "OLD_TOOL_RESULT" } });
        if (secondAgent)
        {
            Assert.Equal("Đã chèn.", reply);
            Assert.Equal(transcript, host.LastInsertedText);
        }
        else
        {
            using var proposed = JsonDocument.Parse(reply);
            Assert.Equal(transcript, proposed.RootElement.GetProperty("actions")[0].GetProperty("newText").GetString());
        }
        Assert.Equal(secondAgent ? 3 : 2, calls);

        object Reply(string text) => google
            ? new { candidates = new[] { new { content = new { parts = new[] { new { text } } } } } }
            : new { choices = new[] { new { message = new { content = text } } } };

        async Task<string> Send(bool agent, string text, object files, object history)
        {
            var request = new
            {
                id = "conversation", action = agent ? "run_agent_loop" : "ai_chat",
                payload = new { provider, apiKey = "offline-test", host = "word", prompt = text, userGoal = text,
                    enableDualAgentAudit = false, autoResume = false, files, conversationHistory = history }
            };
            using var response = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(request)));
            Assert.True(response.RootElement.GetProperty("ok").GetBoolean(), response.RootElement.ToString());
            var data = response.RootElement.GetProperty("data");
            if (agent) Assert.True(data.GetProperty("completed").GetBoolean(), data.ToString());
            return data.GetProperty(agent ? "finalMessage" : "text").GetString()!;
        }
    }

    [Theory]
    [InlineData("đọc toàn bộ nội dung trong dile này cho tôi", true, false)]
    [InlineData("đọc nội dung trong dile này cho tôi", true, false)]
    [InlineData("đọc toàn bộ nội dung trong dile này cho tôi", false, false)]
    [InlineData("Kiểm tra tiêu đề và chữ đen trong Word", true, true)]
    [InlineData("Trích xuất các đoạn đã chỉnh sửa trong file", true, true)]
    [InlineData("Đọc hướng dẫn chèn vào Word trong tài liệu", true, true)]
    public async Task WordReadRequestLeavesDocumentUntouchedWithAutoApply(string goal, bool heading, bool modelAttemptsWrite)
    {
        const string original = "Nội dung gốc.\nGiữ nguyên cấu trúc và định dạng.";
        var host = new FakeWordHost { DocumentText = original };
        var reply = "Dưới đây là nội dung Word đang mở:\n**CÔNG TY MẪU**\n## THÔNG BÁO\n" +
            (heading ? "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM" : "Nội dung kiểm thử.");
        var calls = 0;
        var prompts = 0;
        using var gateway = new AiGatewayClient(new HistoryHttpHandler(body =>
        {
            switch (++calls)
            {
                case 1: return RouterTool("scan_workspace", new { host = "word" });
                case 2: return RouterTool("inspect_range", new { host = "word" });
                case 3 when modelAttemptsWrite:
                    return RouterTool("write_range_data", new { host = "word", mode = "replaceDocument", text = "Nội dung khác." });
                default: return RouterText(reply);
            }
        }));
        using var dispatcher = new WebViewBridgeDispatcher(OfflineConfig(), gateway, host, host,
            eventPublisher: (name, _) => { if (name == "agent_confirm_request") prompts++; });
        using var response = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(RouterWordRun(goal)));
        var data = response.RootElement.GetProperty("data");
        Assert.True(data.GetProperty("completed").GetBoolean());
        Assert.Equal(reply, data.GetProperty("finalMessage").GetString());
        Assert.Equal(modelAttemptsWrite ? 4 : 3, calls);
        Assert.Equal(0, prompts);
        Assert.Equal(0, host.ReplaceCalls);
        Assert.Equal(0, host.RebuildCalls);
        Assert.Equal(original, host.DocumentText);
        var actions = data.GetProperty("actionsTaken");
        Assert.Equal("scan_workspace", actions[0].GetProperty("name").GetString());
        Assert.Equal("inspect_range", actions[1].GetProperty("name").GetString());
        if (modelAttemptsWrite)
            Assert.Equal("ReadOnlyRequest", actions[2].GetProperty("result").GetProperty("errorType").GetString());
    }

    [Theory]
    [InlineData("replaceDocument", false, true)]
    [InlineData("replaceDocument", true, true)]
    [InlineData("replaceDocument", true, false)]
    [InlineData("replaceAll", false, true)]
    [InlineData("replaceBody", false, true)]
    [InlineData("rebuildDocument", false, true)]
    [InlineData("rebuild_formatted_document", false, true)]
    [InlineData("blocks", false, true)]
    public async Task WordWholeDocumentWritesRequireManualConfirmationWithAutoApply(string mode, bool approved, bool interactive)
    {
        const string original = "Tài liệu gốc.";
        const string replacement = "THÔNG BÁO\nNội dung đã làm sạch.";
        var host = new FakeWordHost { DocumentText = original };
        var calls = 0;
        var prompts = 0;
        string? documentAtPrompt = null;
        var args = mode == "blocks" ? (object)new { host = "word", mode = "replaceSelection",
            blocks = new[] { new { type = "title", text = "THÔNG BÁO" } } } : new { host = "word", mode, text = replacement };
        using var gateway = new AiGatewayClient(new HistoryHttpHandler(_ => ++calls == 1
            ? RouterTool(mode == "rebuild_formatted_document" ? mode : "write_range_data", args)
            : RouterText("Đã thay thế.")));
        WebViewBridgeDispatcher? dispatcher = null;
        dispatcher = new WebViewBridgeDispatcher(OfflineConfig(), gateway, host, host, eventPublisher: (name, detail) =>
        {
            if (name != "agent_confirm_request") return;
            prompts++;
            documentAtPrompt = host.DocumentText;
            var id = detail.GetType().GetProperty("id")!.GetValue(detail);
            _ = dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new
            {
                id = "confirm", action = "resolve_agent_confirmation", payload = new { id, approved }
            }));
        });
        using (dispatcher)
        using (var response = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(
            RouterWordRun("Thay thế toàn bộ tài liệu Word", interactive)).WaitAsync(TimeSpan.FromSeconds(5))))
        {
            var wrote = interactive && approved;
            Assert.Equal(interactive ? 1 : 0, prompts);
            if (interactive) Assert.Equal(original, documentAtPrompt);
            Assert.Equal(wrote ? 1 : 0, host.ReplaceCalls);
            Assert.Equal(0, host.RebuildCalls);
            Assert.Equal(wrote ? replacement : original, host.DocumentText);
            Assert.Equal(wrote, response.RootElement.GetProperty("data").GetProperty("success").GetBoolean());
        }
    }

    [Theory]
    [InlineData("Dưới đây là toàn bộ nội dung tài liệu:\nNội dung mẫu.")]
    [InlineData("**THÔNG BÁO**\n## Nội dung")]
    [InlineData("```markdown\n# Tiêu đề\n```")]
    public async Task WordWriteToolRejectsChatPreambleAndMarkdownBeforeConfirmation(string text)
    {
        const string original = "Văn bản gốc";
        var host = new FakeWordHost { DocumentText = original };
        var confirmations = 0;
        using var arguments = JsonDocument.Parse(JsonSerializer.Serialize(new { mode = "replaceDocument", text }));
        var result = await OfficeAgentTools.ExecuteToolAsync("write_range_data", arguments.RootElement,
            new AgentExecutionOptions { Host = "word", WordAdapter = host, RequestUserConfirmation = _ =>
            {
                confirmations++;
                return Task.FromResult(true);
            } });
        Assert.False(result.Success);
        Assert.Equal("InvalidWordContent", result.ErrorType);
        Assert.Equal(0, confirmations);
        Assert.Equal(original, host.DocumentText);
    }

    [Fact]
    public async Task WordFullReplacementWithoutConfirmationCallbackFailsClosed()
    {
        const string original = "Nội dung gốc";
        var host = new FakeWordHost { DocumentText = original };
        using var arguments = JsonDocument.Parse("""{"mode":"replaceDocument","text":"Nội dung mới"}""");
        var result = await OfficeAgentTools.ExecuteToolAsync("write_range_data", arguments.RootElement,
            new AgentExecutionOptions { Host = "word", WordAdapter = host, Confirmed = true });
        Assert.True(result.RequiresConfirmation);
        Assert.False(result.Success);
        Assert.Equal(original, host.DocumentText);
        Assert.Equal(0, host.ReplaceCalls);
    }

    private static object RouterText(string content) => new { choices = new[] { new { message = new { content } } } };

    private static object RouterTool(string name, object args) => new
    {
        choices = new[] { new { message = new { tool_calls = new[] { new {
            id = name, type = "function", function = new { name, arguments = JsonSerializer.Serialize(args) }
        } } } } }
    };

    private static SharedConfigService OfflineConfig() => new(System.IO.Path.Combine(
        System.IO.Path.GetTempPath(), "word-edit-" + Guid.NewGuid()));

    private static string RouterWordRun(string goal, bool interactive = true) => JsonSerializer.Serialize(new
    {
        id = "word", action = "run_agent_loop", payload = new { provider = "9router", apiKey = "offline-test",
            host = "word", userGoal = goal, confirmed = true, agentAutoApply = true, interactiveConfirm = interactive,
            enableDualAgentAudit = false, conversationHistory = Array.Empty<object>() }
    });

    [Theory]
    [InlineData(false, true, false, 1, 0)]
    [InlineData(true, true, false, 1, 0)]
    [InlineData(false, true, true, 1, 0)]
    [InlineData(false, false, false, 0, 1)]
    public async Task ScopedWordOperationsUseActualImpactEvenWhenAgentAutoApplyIsEnabled(
        bool paragraph, bool entire, bool staleAfterApproval, int expectedPrompts, int expectedWrites)
    {
        var host = new ScopedWordHost { CoversEntireDocument = entire, DocumentText = "Original Word content" };
        var prompts = 0;
        var calls = 0;
        using var gateway = new AiGatewayClient(new HistoryHttpHandler(_ => ++calls == 1
            ? paragraph
                ? RouterTool("edit_word_paragraphs", new { action = "delete", paragraphIndex = 1 })
                : RouterTool("write_range_data", new { host = "word", mode = "replaceSelection", text = "New content" })
            : RouterText("Đã sửa.")));
        WebViewBridgeDispatcher? dispatcher = null;
        dispatcher = new WebViewBridgeDispatcher(OfflineConfig(), gateway, host, host, eventPublisher: (name, detail) =>
        {
            if (name != "agent_confirm_request") return;
            prompts++;
            if (staleAfterApproval) host.DocumentText = "Changed while confirmation was open";
            var id = detail.GetType().GetProperty("id")!.GetValue(detail);
            _ = dispatcher!.DispatchJsonAsync(JsonSerializer.Serialize(new
            {
                id = "confirm", action = "resolve_agent_confirmation", payload = new { id, approved = staleAfterApproval }
            }));
        });
        using (dispatcher)
        {
            var response = await dispatcher.DispatchJsonAsync(RouterWordRun("Sửa nội dung trong Word")).WaitAsync(TimeSpan.FromSeconds(5));
            using var json = JsonDocument.Parse(response);
            Assert.True(json.RootElement.GetProperty("ok").GetBoolean(), response);
        }
        Assert.Equal(expectedPrompts, prompts);
        Assert.Equal(expectedWrites, host.ReplaceCalls);
        Assert.Equal(staleAfterApproval ? "Changed while confirmation was open" :
            expectedWrites == 1 ? "New content" : "Original Word content", host.DocumentText);
    }

    private sealed class ScopedWordHost : FakeWordHost, IScopedWordWriteHost
    {
        public bool CoversEntireDocument { get; init; }

        public Task<HostActionResult> ExecuteScopedWordWriteAsync(WordScopedWrite request, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct) =>
            OfficeWriteSafety.ExecuteAsync("word", request.Operation.ToString(), expectedDocumentKey,
                () => Task.FromResult(State()),
                target => OfficeWriteSafety.CheckUndoTarget(target, State()) == null
                    ? ReplaceSelectionAsync(request.Text, ct)
                    : Task.FromResult(new HostActionResult { Host = "word", ErrorType = "AgentTargetBlocked", Error = "Changed target" }),
                confirm, ct);

        public Task<HostActionResult> RestoreWordWriteAsync(string? id, CancellationToken ct) => throw new NotSupportedException();

        private OfficeWriteTarget State() => new()
        {
            DocumentKey = ActiveKey, Address = CoversEntireDocument ? "0:17" : "1:3",
            Destructive = OfficeWriteSafety.CoversWordBody(true, CoversEntireDocument ? 0 : 1,
                CoversEntireDocument ? 17 : 3, 0, 17),
            Fingerprint = AgentSelection.Fingerprint(DocumentText)
        };
    }

    [Theory]
    [InlineData("Trích xuất hướng dẫn điền vào Word từ tài liệu đang mở", "word", "write_range_data")]
    [InlineData("Nội dung này thế nào?", "excel", "apply_formula_plan")]
    [InlineData("Đọc nội dung rồi soạn báo cáo", "word", "write_range_data")]
    public async Task AgentOnlyOffersReadToolsWhenThereIsNoWriteIntent(string goal, string host, string unexpectedTool)
    {
        var document = new FakeWordHost { DocumentText = "NỘI DUNG GỐC" };
        var calls = 0;
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
            { Host = host, UserGoal = goal, ContextOptions = new AgentExecutionOptions { WordAdapter = document, Confirmed = true } },
            (messages, tools) =>
            {
                Assert.DoesNotContain(tools, t => t.Function.Name == unexpectedTool);
                Assert.Contains(tools, t => t.Function.Name == "inspect_range");
                if (++calls == 1) return Task.FromResult(VerificationToolCall(unexpectedTool, "{}"));
                Assert.Contains(messages, m => m.Role == "tool" && m.Content != null &&
                    m.Content.Contains("ReadOnlyRequest"));
                return Task.FromResult(new AiChatResponse { Text = "Nội dung đã đọc." });
            });
        Assert.Equal(2, calls);
        Assert.Equal("NỘI DUNG GỐC", document.DocumentText);
        Assert.Equal(0, document.ReplaceCalls);
        Assert.Equal("Nội dung đã đọc.", result.FinalMessage);
    }

    [Fact]
    public async Task AgentReadOnlyBorderToolsCannotSpoofAnApplyAction()
    {
        var calls = 0;
        await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest { Host = "word", UserGoal = "Đọc viền trang Word" },
            (messages, tools) =>
            {
                var border = tools.Single(t => t.Function.Name == "format_word_layout").Function.Parameters.GetProperty("properties").GetProperty("border");
                Assert.Equal("read", border.GetProperty("properties").GetProperty("operation").GetProperty("enum")[0].GetString());
                if (++calls == 1) return Task.FromResult(VerificationToolCall("format_word_layout",
                    """{"action":"border","border":{"target":"page","operation":"read","Operation":"apply"}}"""));
                Assert.Contains(messages, m => m.Role == "tool" && m.Content != null && m.Content.Contains("ReadOnlyRequest"));
                return Task.FromResult(new AiChatResponse { Text = "Chỉ đọc." });
            });
        Assert.Equal(2, calls);
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task ImageLayoutRemainsOffChatTextAndReachesNextWordTurnWithoutTheImage(bool agentRead)
    {
        const string image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB";
        var host = new FakeWordHost { DocumentText = "Tài liệu đích." };
        var calls = 0;
        using var gateway = new AiGatewayClient(new HistoryHttpHandler(body =>
        {
            if (++calls == 1)
            {
                Assert.Contains("image_url", body.GetRawText());
                Assert.Contains("transcript", body.GetRawText());
                return RouterText("""{"transcript":"THÔNG BÁO","layout":{"kind":"poster","columns":"TWO_COLUMN_SOURCE","centered":"title"}}""");
            }
            Assert.DoesNotContain("image_url", body.GetRawText());
            Assert.DoesNotContain(image, body.GetRawText());
            Assert.Contains("TWO_COLUMN_SOURCE", body.GetRawText());
            Assert.Contains(body.GetProperty("tools").EnumerateArray(),
                tool => tool.GetProperty("function").GetProperty("name").GetString() == "insert_formatted_word");
            return RouterText("Đã hiểu bố cục.");
        }));
        using var dispatcher = new WebViewBridgeDispatcher(OfflineConfig(), gateway, host, host);
        var goal = "Chỉ trích xuất văn bản từ ảnh";
        using var read = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "read-layout", action = agentRead ? "run_agent_loop" : "ai_chat", payload = new
            {
                host = "word", provider = "9router", apiKey = "offline-test", userGoal = goal, chatGoal = goal, prompt = goal,
                files = new[] { new { mime = "image/png", base64 = image } }
            }
        })));
        Assert.True(read.RootElement.GetProperty("ok").GetBoolean(), read.RootElement.ToString());
        var data = read.RootElement.GetProperty("data");
        var transcript = data.GetProperty(agentRead ? "finalMessage" : "text").GetString();
        Assert.Equal("THÔNG BÁO", transcript);
        var wordLayoutId = data.GetProperty("wordLayoutId").GetString();
        Assert.Matches("^[0-9a-f]{32}$", wordLayoutId!);
        Assert.DoesNotContain("TWO_COLUMN_SOURCE", read.RootElement.GetRawText());
        using var write = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "write-layout", action = "run_agent_loop", payload = new
            {
                host = "word", provider = "9router", apiKey = "offline-test", userGoal = "Chèn vào file đang mở cho tôi",
                maxTurns = 1,
                conversationHistory = new[] { new { user = goal, assistant = transcript, wordLayoutId } }
            }
        })));
        Assert.True(write.RootElement.GetProperty("ok").GetBoolean(), write.RootElement.ToString());
        Assert.Equal(2, calls);
        Assert.Equal("Tài liệu đích.", host.DocumentText);
    }

    [Fact]
    public async Task FormattedWordAgentUsesOneWriteAndOnePreviewAndStopsAllFurtherWrites()
    {
        var host = new RichWordHost();
        var goal = "Soạn báo cáo rồi chèn vào Word";
        var calls = 0;
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "word", UserGoal = goal, ContextOptions = new AgentExecutionOptions { WordAdapter = host }
        }, (messages, tools) =>
        {
            calls++;
            if (calls == 1)
            {
                Assert.Contains(tools, tool => tool.Function.Name == "insert_formatted_word");
                return Task.FromResult(VerificationToolCall("insert_formatted_word",
                    """{"blocks":[{"type":"heading","text":"Báo cáo"}]}"""));
            }
            Assert.Empty(tools);
            Assert.Single(messages.Last().Attachments!);
            Assert.Contains("Cấu trúc Word đọc lại", messages.Last().Content);
            return Task.FromResult(VerificationToolCall("insert_formatted_word",
                """{"blocks":[{"type":"heading","text":"Không ghi lần nữa"}]}"""));
        });
        Assert.Equal(2, calls);
        Assert.True(result.Completed);
        Assert.Equal(1, host.Inserts);
        Assert.Single(result.ActionsTaken);
        Assert.Equal("cursor", host.Placement);
    }

    private sealed class RichWordHost : FakeWordHost, AiOffice.Core.Word.IFormattedWordHost
    {
        public int Inserts { get; private set; }
        public string? Placement { get; private set; }
        public Task<HostActionResult> InsertFormattedWordAsync(byte[] bytes, string placement, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            Inserts++;
            Placement = placement;
            return Task.FromResult(new HostActionResult
            {
                Success = true, Message = "Đã chèn.",
                Details = AiOffice.Core.Word.WordLayoutReadback.ReadDocx(bytes),
                WriteCheck = new AppliedWriteCheck { Verified = true, Summary = "Đã đọc lại." },
                TransientImageBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB", TransientImageMimeType = "image/png"
            });
        }
    }

    private sealed class HistoryHttpHandler(Func<JsonElement, object> respond) : HttpMessageHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            using var body = JsonDocument.Parse(await request.Content!.ReadAsStringAsync(ct));
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(JsonSerializer.Serialize(respond(body.RootElement)), Encoding.UTF8, "application/json")
            };
        }
    }

    [Fact]
    public async Task WordDocumentCheckFailureAfterWriteKeepsCompletedSteps()
    {
        var host = new FakeWordHost();
        var identityChecks = 0;
        var turns = 0;
        var events = new List<AgentStepEvent>();
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "word", UserGoal = "Điền nội dung bảng", EnableDualAgentAudit = false,
            ContextOptions = new AgentExecutionOptions
            {
                Host = "word", WordAdapter = host, Selection = new AgentSelection { DocumentKey = "doc" },
                ReadActiveDocumentKey = _ => ++identityChecks == 1 ? Task.FromResult("doc") :
                    throw new System.Runtime.InteropServices.COMException(
                        "This command is not available because no document is open.", unchecked((int)0x800A1098))
            }
        }, (_, _) => Task.FromResult(VerificationToolCall("edit_word_table",
            "{\"action\":\"setRow\",\"row\":" + (++turns) + ",\"rowValues\":[\"A\"]}")), events.Add);
        Assert.False(result.Completed);
        Assert.Single(result.ActionsTaken);
        Assert.True(result.ActionsTaken[0].Result.Success);
        Assert.Contains("Đã áp dụng một phần", result.FinalMessage);
        Assert.Contains(events, step => step.Type == "run_error" && step.Message == "document_check" &&
            step.Name == "edit_word_table");
    }
}
