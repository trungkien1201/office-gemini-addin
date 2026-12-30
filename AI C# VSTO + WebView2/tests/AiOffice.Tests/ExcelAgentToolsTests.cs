using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Excel;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class ExcelAgentToolsTests
{
    [Fact]
    public async Task WorkbookToolResultRetainsStructuredScanWithoutRepeatingItsDigest()
    {
        var host = new CapturingExcelHostAdapter();
        var calls = 0;
        await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            UserGoal = "Kiểm tra cấu trúc Excel", MaxTurns = 2,
            ContextOptions = new AgentExecutionOptions { ExcelAdapter = host, Selection = host.Selection }
        }, (messages, tools) =>
        {
            if (++calls == 1)
                return Task.FromResult(new AiChatResponse { ToolCalls = new List<AiToolCall> { new AiToolCall
                {
                    Id = "fixture-scan", Function = new AiToolFunctionCall { Name = "scan_workspace", Arguments = "{\"host\":\"excel\"}" }
                } } });
            using var toolResult = JsonDocument.Parse(messages.Single(message => message.Role == "tool").Content!);
            Assert.False(toolResult.RootElement.TryGetProperty("Message", out _));
            var details = toolResult.RootElement.GetProperty("Details");
            Assert.Equal(1, details.GetProperty("summary").GetProperty("totalSheets").GetInt32());
            Assert.True(details.TryGetProperty("sheets", out _));
            Assert.True(details.TryGetProperty("dependencyGraph", out _));
            Assert.False(details.TryGetProperty("digest", out _));
            return Task.FromResult(new AiChatResponse { Text = "Đã đọc cấu trúc." });
        });
        Assert.Equal(2, calls);
    }

    [Theory]
    [InlineData("Đổi B2 thành 42.", ExcelQuickEditKind.Number, "B2", "42")]
    [InlineData("Ghi chữ Đã thanh toán vào C5.", ExcelQuickEditKind.Text, "C5", "Đã thanh toán")]
    [InlineData("Tô đỏ vùng A1:A10.", ExcelQuickEditKind.Fill, "A1:A10", "#FF0000")]
    [InlineData("In đậm hàng tiêu đề.", ExcelQuickEditKind.BoldTableHeader, "", "")]
    [InlineData("Căn giữa vùng A1:D20.", ExcelQuickEditKind.Center, "A1:D20", "")]
    public async Task DeterministicExcelEditsReachTheLocalHostWithoutAi(string goal, ExcelQuickEditKind kind, string address, string value)
    {
        var host = new CapturingExcelHostAdapter();
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            UserGoal = goal, ContextOptions = new AgentExecutionOptions { ExcelAdapter = host, Selection = host.Selection }
        }, (_, _) => throw new InvalidOperationException("Local edits must not call the AI."));
        Assert.True(result.Completed);
        Assert.Equal(kind, host.QuickEdit!.Kind);
        Assert.Equal(address, host.QuickEdit.Address);
        Assert.Equal(value, host.QuickEdit.Value);
        Assert.Contains("snapshot", JsonSerializer.Serialize(Assert.Single(result.ActionsTaken).Result.Details));
    }

    [Theory]
    [InlineData("Giải thích cách đổi B2 thành 42.", false)]
    [InlineData("Đổi B2 thành 42 rồi xóa cột C.", false)]
    [InlineData("Đổi B2 thành 42. Chỉ sửa B3 và giữ nguyên nội dung các ô còn lại.", false)]
    [InlineData("Đổi B2 thành 42.", true)]
    [InlineData("Ghi chữ ở trên vào C5.", false)]
    public async Task AmbiguousOrAttachmentRequestsStayWithAgent(string goal, bool external)
    {
        var host = new CapturingExcelHostAdapter();
        int calls = 0;
        await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            UserGoal = goal, MaxTurns = 1, AutoResume = false,
            ContextOptions = new AgentExecutionOptions { ExcelAdapter = host, Selection = host.Selection, HasExternalExcelContext = external }
        }, (_, _) =>
        {
            calls++;
            return Task.FromResult(new AiChatResponse { Text = "Synthetic reply." });
        });
        Assert.Equal(1, calls);
        Assert.Null(host.QuickEdit);
    }

    [Theory]
    [InlineData("A2:A4", true)]
    [InlineData("B2:B4", false)]
    public async Task NarrowBlankRuleCannotRetargetAndFinishesAfterVerifiedWrite(string target, bool accepted)
    {
        var host = new CapturingExcelHostAdapter { VerifyTestStyle = true };
        var history = new List<AiChatMessage>();
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            UserGoal = "Chỉ tô ô thiếu trong A2:A4 bằng định dạng có điều kiện, giữ nguyên font và độ rộng cột. Giữ nguyên nội dung mọi ô.",
            ContextOptions = new AgentExecutionOptions { ExcelAdapter = host, Selection = host.Selection }
        }, (messages, tools) =>
        {
            Assert.Empty(history);
            history.AddRange(messages);
            Assert.Equal(new[] { "inspect_range", "apply_styling" }.OrderBy(name => name),
                tools.Select(tool => tool.Function.Name).OrderBy(name => name));
            Assert.DoesNotContain("scan_workspace", messages[0].Content);
            return Task.FromResult(new AiChatResponse { ToolCalls = new List<AiToolCall> { new AiToolCall
            {
                Id = "fixture-blank",
                Function = new AiToolFunctionCall { Name = "apply_styling", Arguments = JsonSerializer.Serialize(new {
                    host = "excel", sheetName = "", targetAddress = target, conditionalFormatType = "blank" }) }
            } } });
        });
        Assert.Equal(accepted, result.Completed);
        Assert.Equal(accepted, host.LastFormatOptions?.ConditionalOnly == true);
    }

    [Fact]
    public async Task ReconcilingSeparateWorkbooksRequiresSourceApprovalAndKeepsOriginalTarget()
    {
        var host = new CapturingExcelHostAdapter();
        using var args = JsonDocument.Parse("""
            {"left":{"sheetName":"Sheet1","address":"A1:A3","keyColumn":"Item"},
             "right":{"workbookId":"b","sheetName":"Sheet1","address":"A1:A3","keyColumn":"Item"}}
            """);
        var options = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host,
            UserGoal = "Đối chiếu hai workbook", Selection = new AgentSelection { DocumentKey = "a" } };
        var held = await OfficeAgentTools.ExecuteToolAsync("reconcile_excel_tables", args.RootElement, options);
        Assert.True(held.RequiresConfirmation);
        Assert.Null(host.Reconciled);
        options.RequestUserConfirmation = _ => Task.FromResult(false);
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("reconcile_excel_tables", args.RootElement, options)).Cancelled);
        Assert.Null(host.Reconciled);
        options.RequestUserConfirmation = confirmation =>
        {
            Assert.Contains("BangGia.xlsx", confirmation.Title);
            return Task.FromResult(true);
        };
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("reconcile_excel_tables", args.RootElement, options)).Success);
        Assert.Equal(("a", "b"), host.Reconciled!.Value);
    }

    [Fact]
    public async Task QualityPreviewIsLocalOwnedAndAppliedOnlyOnce()
    {
        var host = new CapturingExcelHostAdapter();
        using var handler = new RejectImageHandler(null);
        using var gateway = new AiGatewayClient(handler);
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: host, excelAdapter: host);
        async Task<JsonElement> Call(string action, object payload, string pane = "fixture-pane")
        {
            using var result = JsonDocument.Parse(await bridge.DispatchPaneJsonAsync(
                JsonSerializer.Serialize(new { id = Guid.NewGuid().ToString("N"), action, payload }), pane, _ => { }));
            Assert.True(result.RootElement.GetProperty("ok").GetBoolean(), result.RootElement.GetRawText());
            return result.RootElement.GetProperty("data").Clone();
        }
        var scan = await Call("excel_quality_scan", new { scope = "sheet" });
        var id = scan.GetProperty("id").GetString();
        var preview = await Call("excel_quality_preview", new { id, kinds = new[] { "formula" } });
        Assert.Equal(0, host.QualityApplies);
        var planId = preview.GetProperty("id").GetString();
        var denied = await Call("excel_quality_apply", new { id = planId, approved = true }, "other-pane");
        Assert.False(denied.GetProperty("success").GetBoolean());
        var applied = await Call("excel_quality_apply", new { id = planId, approved = true });
        Assert.True(applied.GetProperty("success").GetBoolean());
        Assert.False((await Call("excel_quality_apply", new { id = planId, approved = true })).GetProperty("success").GetBoolean());
        Assert.Equal(1, host.QualityApplies);
        Assert.Equal(0, handler.Calls);
    }
    [Fact]
    public async Task CancellingOwnerRunBeforeSecondToolKeepsCompletedWrite()
    {
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot() };
        using var gateway = new AiGatewayClient(new TwoExcelWritesHandler());
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        var writes = 0;
        var result = await bridge.DispatchPaneJsonAsync("""
            {"id":"run-cancel","action":"run_agent_loop","payload":{"host":"excel","apiKey":"test",
              "provider":"9router","userGoal":"nhập vào bảng này","agentAutoApply":true}}
            """, "pane-a", evt =>
        {
            if (evt.Event != "agent_step") return;
            var data = JsonSerializer.SerializeToElement(evt.Data, new JsonSerializerOptions { PropertyNamingPolicy = JsonNamingPolicy.CamelCase });
            if (data.GetProperty("type").GetString() != "tool_call" || Interlocked.Increment(ref writes) != 2) return;
            const string stop = """{"id":"stop","action":"cancel_agent_run","payload":{"runId":"run-cancel"}}""";
            using var denied = JsonDocument.Parse(bridge.DispatchPaneJsonAsync(stop, "pane-b", _ => { }).GetAwaiter().GetResult());
            Assert.False(denied.RootElement.GetProperty("data").GetProperty("cancelled").GetBoolean());
            using var accepted = JsonDocument.Parse(bridge.DispatchPaneJsonAsync(stop, "pane-a", _ => { }).GetAwaiter().GetResult());
            Assert.True(accepted.RootElement.GetProperty("data").GetProperty("cancelled").GetBoolean());
        });
        using var response = JsonDocument.Parse(result);
        Assert.True(response.RootElement.GetProperty("ok").GetBoolean(), result);
        var run = response.RootElement.GetProperty("data");
        Assert.True(run.GetProperty("cancelled").GetBoolean());
        Assert.Single(run.GetProperty("actionsTaken").EnumerateArray());
        Assert.Equal(1, adapter.FillAttempts);
    }

    private sealed class TwoExcelWritesHandler : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct) =>
            Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent("""
                {"choices":[{"message":{"tool_calls":[
                   {"id":"a","type":"function","function":{"name":"write_range_data","arguments":"{\"host\":\"excel\",\"targetAddress\":\"A2\",\"values\":[[\"first\"]]}"}},
                   {"id":"b","type":"function","function":{"name":"write_range_data","arguments":"{\"host\":\"excel\",\"targetAddress\":\"A2\",\"values\":[[\"second\"]]}"}}
                ]}}]}
                """) });
    }
    [Theory]
    [InlineData("deleteSheet")]
    [InlineData("deleteRows")]
    [InlineData("deleteColumns")]
    [InlineData("removeDuplicates")]
    public async Task AgentAutoApplyCannotBypassDeclinedExcelDeletion(string action)
    {
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse("edit_excel_structure",
            JsonSerializer.Serialize(new { action, sheetName = "Sheet1", targetAddress = "A1:B8", startIndex = 1, count = 1 })));
        var host = new CapturingExcelHostAdapter();
        var prompts = 0;
        WebViewBridgeDispatcher? bridge = null;
        bridge = new WebViewBridgeDispatcher(new SharedConfigService(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"))),
            gateway, excelAdapter: host, eventPublisher: (name, payload) =>
            {
                if (name != "agent_confirm_request") return;
                prompts++;
                var id = payload.GetType().GetProperty("id")!.GetValue(payload);
                _ = bridge!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    { id = "deny", action = "resolve_agent_confirmation", payload = new { id, approved = false } }));
            });
        using (bridge)
        using (var reply = JsonDocument.Parse(await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "delete", action = "run_agent_loop", payload = new { host = "excel", provider = "9router", apiKey = "test",
                userGoal = "Xóa dữ liệu theo yêu cầu", agentAutoApply = true, interactiveConfirm = true }
        })).WaitAsync(TimeSpan.FromSeconds(5))))
        {
            Assert.True(reply.RootElement.GetProperty("ok").GetBoolean(), reply.RootElement.ToString());
            Assert.Equal(1, prompts);
            Assert.Empty(host.StructureCalls);
        }
    }

    [Theory]
    [InlineData(true, "edit_excel_structure", 1)]
    [InlineData(false, "edit_excel_structure", 1)]
    [InlineData(null, "edit_excel_structure", 1)]
    [InlineData(true, "read_open_excel_workbook", 1)]
    [InlineData(true, "attachment", 0)]
    [InlineData(false, "attachment", 1)]
    public async Task AgentAutoApplyOnlyApprovesChangesInTargetDocument(bool? autoApply, string tool, int expectedPrompts)
    {
        var read = tool == "read_open_excel_workbook";
        var fill = tool == "attachment";
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse(tool, read
            ? "{\"workbookId\":\"b\",\"sheetName\":\"Sheet1\"}"
            : "{\"action\":\"removeDuplicates\",\"sheetName\":\"Sheet1\",\"targetAddress\":\"A1:B8\"}"));
        var adapter = new CapturingExcelHostAdapter();
        var directory = Path.Combine(Path.GetTempPath(), "office_auto_apply_" + Guid.NewGuid().ToString("N"));
        var prompts = 0;
        WebViewBridgeDispatcher? bridge = null;
        try
        {
            bridge = new WebViewBridgeDispatcher(new SharedConfigService(directory), gateway, hostContext: null,
                excelAdapter: adapter, eventPublisher: (name, payload) =>
                {
                    if (name != "agent_confirm_request") return;
                    prompts++;
                    var id = payload.GetType().GetProperty("id")!.GetValue(payload);
                    _ = bridge!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    {
                        id = "confirmation", action = "resolve_agent_confirmation", payload = new { id, approved = !read }
                    }));
                });
            var args = new Dictionary<string, object> { ["host"] = "excel", ["interactiveConfirm"] = true,
                ["apiKey"] = "test", ["provider"] = "9router", ["userGoal"] = read ? "Đọc workbook khác đang mở" : "Xóa dòng trùng",
                ["maxTurns"] = 2 };
            if (autoApply.HasValue) args["agentAutoApply"] = autoApply.Value;
            if (fill)
            {
                args["attachmentText"] = "Báo giá: Truck";
                args["userGoal"] = "Điền dữ liệu vào Excel";
            }
            var json = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new { id = "auto", action = "run_agent_loop", payload = args }));
            using var result = JsonDocument.Parse(json);
            Assert.True(result.RootElement.GetProperty("ok").GetBoolean(), json);
            Assert.Equal(expectedPrompts, prompts);
            if (read)
            {
                Assert.Null(adapter.OpenWorkbookRead);
                Assert.Empty(adapter.StructureCalls);
            }
            else if (fill) Assert.True(adapter.AttachmentApplied);
            else
            {
                Assert.Single(adapter.StructureCalls);
                if (autoApply == true) Assert.Contains("Structure removeDuplicates OK",
                    result.RootElement.GetProperty("data").GetProperty("finalMessage").GetString());
            }
        }
        finally
        {
            bridge?.Dispose();
            if (Directory.Exists(directory)) Directory.Delete(directory, true);
        }
    }

    private sealed class ConfirmingToolResponse(string name, string arguments) : HttpMessageHandler
    {
        private bool _sent;
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = name == "attachment" ? JsonSerializer.Serialize(new { choices = new[] { new { message = new
            {
                content = "{\"edits\":[{\"address\":\"A2\",\"newValue\":\"Truck\",\"source\":\"Báo giá Truck\"}],\"missing\":[]}"
            } } } }) : _sent
                ? "{\"choices\":[{\"message\":{\"content\":\"Kết quả thao tác đây.\"}}]}"
                : JsonSerializer.Serialize(new { choices = new[] { new { message = new
                {
                    tool_calls = new[] { new { id = "edit", type = "function", function = new { name, arguments } } }
                } } } });
            _sent = true;
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(response) });
        }
    }

    [Theory]
    [InlineData("A2", null, true)]
    [InlineData("'Sheet1'!$A$2", "Sheet1", true)]
    [InlineData("SheetKhac!A2", "Sheet1", false)]
    [InlineData("A2", "SheetKhac", false)]
    [InlineData("A2:B3", null, false)]
    [InlineData("A3", null, false)]
    public async Task ExcelTableSelectionRoutesOnlyApprovedCells(string address, string? sheet, bool written)
    {
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot() };
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse("write_range_data",
            JsonSerializer.Serialize(new { host = "excel", targetAddress = address, sheetName = sheet,
                values = new[] { new[] { "0901234567", "" } }, missing = new[] { "Ngày mờ" } })));
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        var data = await RunExcelFill(bridge, "nhập vào bảng này");
        Assert.Equal(written, adapter.AttachmentApplied);
        if (written)
        {
            Assert.Contains("0901234567", adapter.LastFillEdits!.Select(edit => edit.NewValue));
            Assert.Contains("B2", data.GetProperty("finalMessage").GetString());
            Assert.Contains("Ngày mờ", data.GetProperty("finalMessage").GetString());
        }
        else Assert.Equal("AgentTargetBlocked", data.GetProperty("actionsTaken")[0].GetProperty("result").GetProperty("errorType").GetString());
    }

    [Theory]
    [InlineData("nhập vào bảng này", false, false)]
    [InlineData("cập nhật dữ liệu vào sheet đang mở", true, false)]
    [InlineData("cập nhật dữ liệu vào sheet đang mở", true, true)]
    public async Task ExcelOverwriteRequiresExplicitIntentAndApproval(string goal, bool promptsExpected, bool approved)
    {
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot("dữ liệu cũ") };
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse("write_range_data",
            """{"host":"excel","targetAddress":"A2","values":[["0901234567"]]}"""));
        var prompts = 0;
        WebViewBridgeDispatcher? bridge = null;
        bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway, hostContext: adapter,
            excelAdapter: adapter, eventPublisher: (name, payload) =>
            {
                if (name != "agent_confirm_request") return;
                prompts++;
                var id = payload.GetType().GetProperty("id")!.GetValue(payload);
                _ = bridge!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    { id = "resolve", action = "resolve_agent_confirmation", payload = new { id, approved } }));
            });
        using (bridge) await RunExcelFill(bridge, goal);
        Assert.Equal(promptsExpected ? 1 : 0, prompts);
        Assert.Equal(approved, adapter.AttachmentApplied);
        Assert.Equal(approved, adapter.OverwriteConfirmed);
    }

    [Theory]
    [InlineData(false, false)]
    [InlineData(true, false)]
    [InlineData(true, true)]
    public async Task ExcelDuplicateNeedsSeparateConfirmationUnderFullAuthority(bool approved, bool changed)
    {
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot(), CheckDuplicate = true,
            ChangeDuplicateAfterPrompt = changed };
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse("write_range_data",
            """{"host":"excel","targetAddress":"A2","values":[["DEMO01"]]}"""));
        var prompts = 0;
        WebViewBridgeDispatcher? bridge = null;
        bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway, hostContext: adapter,
            excelAdapter: adapter, eventPublisher: (name, payload) =>
            {
                if (name != "agent_confirm_request") return;
                prompts++;
                var id = payload.GetType().GetProperty("id")!.GetValue(payload);
                _ = bridge!.DispatchJsonAsync(JsonSerializer.Serialize(new
                    { id = "resolve", action = "resolve_agent_confirmation", payload = new { id, approved } }));
            });
        JsonElement result;
        using (bridge) result = await RunExcelFill(bridge, "nhập vào bảng này");
        Assert.Equal(1, prompts);
        Assert.Equal(approved && !changed, adapter.AttachmentApplied);
        Assert.Equal(approved ? 2 : 1, adapter.FillAttempts);
        if (!adapter.AttachmentApplied) Assert.Contains(changed ? "dòng 4" : "dòng 3", result.GetProperty("finalMessage").GetString());
    }

    [Theory]
    [InlineData("other-book", "Sheet1", "S1", "A2")]
    [InlineData("book-fill", "Other", "S2", "A2")]
    [InlineData("book-fill", "Sheet1", "S1", "C3")]
    public async Task ExcelCapturesTheTargetBeforeRenderingPdf(string book, string sheet, string code, string address)
    {
        var pdf = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
        pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot() };
        using var http = new RejectImageHandler(null);
        using var gateway = new AiGatewayClient(http);
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        bridge.RenderAttachmentPdfPage = (_, _, _) =>
        {
            adapter.Selection = new AgentSelection { DocumentKey = book, SheetName = sheet, TargetKey = code, Address = address, Areas = 1 };
            return Task.FromResult("aW1hZ2U=");
        };
        var response = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "pdf", action = "run_agent_loop", payload = new { host = "excel", provider = "9router", apiKey = "offline-test",
                userGoal = "Điền vào sheet hiện tại từ PDF", agentAutoApply = true,
                files = new[] { new { name = "fixture.pdf", mime = "application/pdf", base64 = Convert.ToBase64String(pdf.Build()) } } }
        }));
        using var json = JsonDocument.Parse(response);
        var result = json.RootElement.GetProperty("data");
        Assert.False(result.GetProperty("success").GetBoolean());
        Assert.Equal(ExcelWriteScope.TargetChanged, result.GetProperty("finalMessage").GetString());
        Assert.False(adapter.AttachmentApplied);
        Assert.Equal(0, http.Calls);
    }

    [Fact]
    public async Task PaneConfirmationAndAgentEventsStayWithTheOriginatingRun()
    {
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot(), CheckDuplicate = true };
        using var gateway = new AiGatewayClient(new ConfirmingToolResponse("write_range_data",
            """{"host":"excel","targetAddress":"A2","values":[["DEMO01"]]}"""));
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        var eventsA = new System.Collections.Concurrent.ConcurrentQueue<OfficePaneEvent>();
        var eventsB = new System.Collections.Concurrent.ConcurrentQueue<OfficePaneEvent>();
        var confirmation = new TaskCompletionSource<OfficePaneEvent>(TaskCreationOptions.RunContinuationsAsynchronously);
        var run = bridge.DispatchPaneJsonAsync("""
            {"id":"run-a","action":"run_agent_loop","payload":{"host":"excel","provider":"9router","apiKey":"test",
             "userGoal":"nhập vào bảng này","agentAutoApply":true,"interactiveConfirm":true,"maxTurns":2}}
            """, "pane-a", evt =>
            {
                eventsA.Enqueue(evt);
                if (evt.Event == "agent_confirm_request") confirmation.TrySetResult(evt);
            });
        var prompt = await confirmation.Task.WaitAsync(TimeSpan.FromSeconds(5));
        var args = JsonSerializer.SerializeToElement(prompt.Data);
        var request = JsonSerializer.Serialize(new { id = "resolve", action = "resolve_agent_confirmation",
            payload = new { id = args.GetProperty("id").GetString(), runId = "run-a", approved = true } });
        using (var denied = JsonDocument.Parse(await bridge.DispatchPaneJsonAsync(request, "pane-b", eventsB.Enqueue)))
            Assert.False(denied.RootElement.GetProperty("data").GetProperty("resolved").GetBoolean());
        using (var denied = JsonDocument.Parse(await bridge.DispatchPaneJsonAsync(request.Replace("run-a", "other-run"), "pane-a", eventsA.Enqueue)))
            Assert.False(denied.RootElement.GetProperty("data").GetProperty("resolved").GetBoolean());
        Assert.False(adapter.AttachmentApplied);
        using (var approved = JsonDocument.Parse(await bridge.DispatchPaneJsonAsync(request, "pane-a", eventsA.Enqueue)))
            Assert.True(approved.RootElement.GetProperty("data").GetProperty("resolved").GetBoolean());
        await run.WaitAsync(TimeSpan.FromSeconds(5));
        Assert.Empty(eventsB);
        Assert.All(eventsA, evt => { Assert.Equal("pane-a", evt.PaneId); Assert.Equal("run-a", evt.RunId); });
        Assert.True(adapter.AttachmentApplied);
    }

    [Theory]
    [InlineData("9router", false)]
    [InlineData("google", false)]
    [InlineData("9router", true)]
    [InlineData("google", true)]
    [InlineData("google", true, true)]
    [InlineData("9router", true, true)]
    public async Task ExcelScannedPdfFailureReportsConcreteReasonWithoutWriting(string provider, bool render, bool emptyModelReply = false)
    {
        var pdf = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
        pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot() };
        using var http = new RejectImageHandler(emptyModelReply ? provider : null);
        using var gateway = new AiGatewayClient(http);
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        bridge.RenderAttachmentPdfPage = (_, _, _) => render ? Task.FromResult("aW1hZ2U=") :
            Task.FromException<string>(new InvalidOperationException("synthetic render failure"));
        var response = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "pdf", action = "run_agent_loop",
            payload = new { host = "excel", provider, apiKey = "offline-test", agentAutoApply = true,
                userGoal = "Điền vào sheet hiện tại từ file PDF",
                files = new[] { new { name = "synthetic.pdf", mime = "application/pdf", base64 = Convert.ToBase64String(pdf.Build()) } } }
        }));
        using var json = JsonDocument.Parse(response);
        var result = json.RootElement.GetProperty("data");
        Assert.True(json.RootElement.GetProperty("ok").GetBoolean(), response);
        Assert.False(result.GetProperty("success").GetBoolean());
        var message = result.GetProperty("finalMessage").GetString();
        Assert.Contains(emptyModelReply ? "Model không trả về dữ liệu đọc được" :
            render ? "từ chối dữ liệu ảnh" : "Không kết xuất được ảnh", message);
        Assert.Contains("lớp chữ", message);
        Assert.Equal(emptyModelReply ? 2 : render ? 1 : 0, http.Calls);
        Assert.False(adapter.AttachmentApplied);
    }

    private sealed class RejectImageHandler(string? emptyModelReply) : HttpMessageHandler
    {
        public int Calls { get; private set; }
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Calls++;
            if (emptyModelReply != null)
                return Task.FromResult(new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent(emptyModelReply == "google" ? """{"promptFeedback":{"blockReason":"SAFETY"}}""" :
                        """{"choices":[{"message":{"content":"Không đọc được ảnh."}}]}""")
                });
            return Task.FromResult(new HttpResponseMessage(HttpStatusCode.UnsupportedMediaType)
                { Content = new StringContent("{\"error\":{\"message\":\"Mock image rejected\"}}") });
        }
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(true, true)]
    [InlineData(false, true)]
    public async Task ExcelImageTranscriptReusesGroundedFieldsAndReportsUnclearCells(bool agentRead, bool gemini)
    {
        const string image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB";
        const string readGoal = "Chỉ đọc thông tin trong ảnh";
        const string transcript = "Mã: 1234567890123456. Ngày: mờ.";
        var adapter = new CapturingExcelHostAdapter { FillSnapshot = FillTestSnapshot() };
        var provider = gemini ? "google" : "9router";
        using var handler = new ExcelTranscriptHandler(gemini);
        using var gateway = new AiGatewayClient(handler);
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(OfflineDirectory()), gateway,
            hostContext: adapter, excelAdapter: adapter);
        var read = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "read", action = agentRead ? "run_agent_loop" : "ai_chat",
            payload = new { host = "excel", provider, apiKey = "offline-test", userGoal = readGoal,
                chatGoal = readGoal, prompt = readGoal, files = new[] { new { name = "source.png", mime = "image/png", base64 = image } } }
        }));
        var data = JsonDocument.Parse(read).RootElement.GetProperty("data");
        Assert.Equal(transcript, data.GetProperty(agentRead ? "finalMessage" : "text").GetString());
        var sourceId = data.GetProperty("excelSourceId").GetString();
        Assert.False(string.IsNullOrEmpty(sourceId));
        Assert.DoesNotContain("evidence", read);
        var result = await RunExcelFill(bridge, "điền vào sheet hiện tại",
            new[] { new { user = readGoal, assistant = transcript, excelSourceId = sourceId } }, provider);
        Assert.Equal("1234567890123456", Assert.Single(adapter.LastFillEdits!).NewValue);
        Assert.Contains("Ngày (khó đọc)", result.GetProperty("finalMessage").GetString());
        Assert.Contains("B2 (chưa xác minh", result.GetProperty("finalMessage").GetString());
        Assert.Contains(image, handler.Requests[0]);
        Assert.DoesNotContain(image, handler.Requests[1]);
        Assert.Contains("1234567890123456", handler.Requests[1]);
    }

    private sealed class ExcelTranscriptHandler(bool gemini) : HttpMessageHandler
    {
        public List<string> Requests { get; } = new();
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Requests.Add(await request.Content!.ReadAsStringAsync(ct));
            var content = Requests.Count == 1
                ? """{"transcript":"Mã: 1234567890123456. Ngày: mờ.","rows":[[{"label":"Mã","value":"1234567890123456","evidence":"trên: 1234567890123456"},{"label":"Ngày","value":"01/02/2026","evidence":"mờ: 01/02/2026","unclear":true}]]}"""
                : """{"edits":[{"address":"A2","newValue":"1234567890123456","source":"trên: 1234567890123456"},{"address":"B2","newValue":"01/02/2026","source":"mờ: 01/02/2026"}],"missing":[]}""";
            var response = gemini
                ? JsonSerializer.Serialize(new { candidates = new[] { new { content = new { parts = new[] { new { text = content } } } } } })
                : JsonSerializer.Serialize(new { choices = new[] { new { message = new { content } } } });
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(response) };
        }
    }

    private static ExcelFillSnapshot FillTestSnapshot(string? value = null)
    {
        var snapshot = new ExcelFillSnapshot { DocumentKey = "book-fill", SheetName = "Sheet1", SheetCodeName = "S1",
            FirstColumn = 1, LastColumn = 2, RangeAddress = "A2:B2", AnchorAddress = "A2", NextRow = 2 };
        snapshot.Cells.Add(new ExcelFillCell { Address = "A2", Row = 2, Column = 1, CanWrite = true, RawValue = value, Value = value ?? "" });
        snapshot.Cells.Add(new ExcelFillCell { Address = "B2", Row = 2, Column = 2, CanWrite = true });
        return snapshot;
    }

    private static string OfflineDirectory() => Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"));

    private static async Task<JsonElement> RunExcelFill(WebViewBridgeDispatcher bridge, string goal,
        object? conversation = null, string provider = "9router")
    {
        var raw = await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "fill", action = "run_agent_loop", payload = new { host = "excel", provider, apiKey = "offline-test",
                userGoal = goal, confirmed = true, agentAutoApply = true, interactiveConfirm = true, maxTurns = 2,
                conversationHistory = conversation }
        })).WaitAsync(TimeSpan.FromSeconds(5));
        using var reply = JsonDocument.Parse(raw);
        Assert.True(reply.RootElement.GetProperty("ok").GetBoolean(), raw);
        return reply.RootElement.GetProperty("data").Clone();
    }

    [Fact]
    public async Task ListingCountsWorkbooksAndReadingUsesConfirmedWorkbookId()
    {
        var adapter = new CapturingExcelHostAdapter();
        var confirmations = 0;
        var options = new AgentExecutionOptions { Host = "excel", ExcelAdapter = adapter,
            UserGoal = "Liệt kê các workbook đang mở rồi đọc BangGia.xlsx" };
        using var listArgs = JsonDocument.Parse("{}");
        var list = await OfficeAgentTools.ExecuteToolAsync("list_open_excel_workbooks", listArgs.RootElement, options);
        Assert.Contains("3 workbook", list.Message);

        using var readArgs = JsonDocument.Parse("{\"workbookId\":\"b\",\"sheetName\":\"Sheet1\",\"targetAddress\":\"B2:C5\"}");
        var denied = await OfficeAgentTools.ExecuteToolAsync("read_open_excel_workbook", readArgs.RootElement, options);
        Assert.True(denied.RequiresConfirmation);
        Assert.Null(adapter.OpenWorkbookRead);

        options.RequestUserConfirmation = request =>
        {
            Assert.Contains("BangGia.xlsx", request.Title);
            confirmations++;
            return Task.FromResult(true);
        };
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("read_open_excel_workbook", readArgs.RootElement, options)).Success);
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("read_open_excel_workbook", readArgs.RootElement, options)).Success);
        Assert.Equal(1, confirmations);
        Assert.Equal("b", adapter.OpenWorkbookRead?.Id);
        Assert.Equal("B2:C5", adapter.OpenWorkbookRead?.Request.TargetAddress);
    }

    private sealed class CapturingExcelHostAdapter : IExcelHostAdapter, IOpenExcelWorkbookHost, IExcelAttachmentFillHost, IExcelQualityHost, IExcelReconciliationHost, IExcelQuickEditHost,
        IOfficeHostContext, IAgentSelectionHost
    {
        public int QualityApplies { get; private set; }
        public ExcelQuickEdit? QuickEdit { get; private set; }
        public Task<HostActionResult> ApplyQuickEditAsync(ExcelQuickEdit operation, AgentSelection selection,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, bool allowAutoApply, CancellationToken ct)
        {
            QuickEdit = operation;
            Assert.Same(Selection, selection);
            return Task.FromResult(new HostActionResult { Success = true, WriteCheck = new AppliedWriteCheck { Verified = true },
                Details = new { snapshot = "fixture-undo" } });
        }
        public Task<ExcelQualityReport> ScanQualityAsync(ExcelQualityRequest options, Action<ExcelQualityReport> progress, CancellationToken ct)
        {
            var report = new ExcelQualityReport { Target = Selection, Range = "A1", TotalCells = 1, ScannedCells = 1, Complete = true };
            report.Issues.Add(new ExcelQualityIssue { Kind = "formula", Row = 1, Column = 1 });
            report.Counts["formula"] = 1;
            return Task.FromResult(report);
        }
        public Task<HostActionResult> ApplyQualityAsync(ExcelQualityReport report, string[] kinds, string? summarySheet, CancellationToken ct)
        {
            QualityApplies++;
            return Task.FromResult(new HostActionResult { Success = true });
        }
        public Task<HostActionResult> NavigateQualityAsync(ExcelQualityReport report, ExcelQualityIssue issue, CancellationToken ct) =>
            Task.FromResult(new HostActionResult { Success = true });
        public bool AttachmentApplied { get; private set; }
        public ExcelFillSnapshot? FillSnapshot { get; set; }
        public IReadOnlyList<ExcelFillEdit>? LastFillEdits { get; private set; }
        public bool OverwriteConfirmed { get; private set; }
        public bool CheckDuplicate { get; set; }
        public bool ChangeDuplicateAfterPrompt { get; set; }
        public int FillAttempts { get; private set; }
        public string HostName => "Excel";
        public Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default) =>
            Task.FromResult(new OfficeDocumentIdentity { DocumentKey = "book-fill", Host = "Excel" });
        public Task<string> GetAgentDocumentKeyAsync(CancellationToken ct) => Task.FromResult("book-fill");
        public AgentSelection Selection { get; set; } = new AgentSelection
            { DocumentKey = "book-fill", SheetName = "Sheet1", TargetKey = "S1", Address = "A2", Areas = 1 };
        public Task<AgentSelection> CaptureAgentSelectionAsync(CancellationToken ct) => Task.FromResult(Selection);
        public Task<string> GetSelectedTextAsync(CancellationToken ct = default) => Task.FromResult("");
        public Task<string> GetFullDocumentTextAsync(CancellationToken ct = default) => Task.FromResult("");
        public Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default) => Task.FromResult(false);
        public Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default) => Task.FromResult<string?>(null);
        public Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default) => Task.CompletedTask;
        public Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default) => Task.CompletedTask;

        public Task<ExcelFillSnapshot> CaptureExcelFillAsync(CancellationToken ct, string? goal = null)
        {
            if (FillSnapshot != null) return Task.FromResult(FillSnapshot);
            var snapshot = new ExcelFillSnapshot();
            snapshot.Cells.Add(new ExcelFillCell { Address = "A2", CanWrite = true });
            return Task.FromResult(snapshot);
        }
        public Task<HostActionResult> ApplyExcelFillAsync(ExcelFillSnapshot snapshot, IReadOnlyList<ExcelFillEdit> edits,
            CancellationToken ct, bool overwriteConfirmed = false, string? duplicateApproval = null)
        {
            Assert.Equal("A2", Assert.Single(edits).Address);
            FillAttempts++;
            if (CheckDuplicate)
            {
                var affectedRow = ChangeDuplicateAfterPrompt && FillAttempts > 1 ? 4 : 3;
                var notice = new ExcelFillDuplicateNotice
                    { Fingerprint = $"test-{affectedRow}", Message = $"Trùng với dòng {affectedRow}." };
                if (notice.Fingerprint != duplicateApproval)
                    return Task.FromResult(new HostActionResult
                    {
                        Error = notice.Message, ErrorType = "ExcelFillDuplicate",
                        RequiresConfirmation = true, Details = notice
                    });
            }
            LastFillEdits = edits;
            OverwriteConfirmed = overwriteConfirmed;
            AttachmentApplied = true;
            return Task.FromResult(new HostActionResult { Success = true, Message = "Đã điền A2." });
        }
        public (string Id, ExcelInspectRequest Request)? OpenWorkbookRead { get; private set; }
        public (string? Left, string? Right)? Reconciled { get; private set; }
        public Task<HostActionResult> ReconcileAsync(ExcelReconciliationSource left, ExcelReconciliationSource right, CancellationToken ct)
        {
            Reconciled = (left.WorkbookId, right.WorkbookId);
            return Task.FromResult(new HostActionResult { Success = true });
        }
        public Task<IReadOnlyList<OpenExcelWorkbook>> ListOpenWorkbooksAsync(CancellationToken ct) =>
            Task.FromResult<IReadOnlyList<OpenExcelWorkbook>>(new[]
            {
                new OpenExcelWorkbook { Id = "a", Name = "BaoCao.xlsx", IsActive = true },
                new OpenExcelWorkbook { Id = "b", Name = "BangGia.xlsx" },
                new OpenExcelWorkbook { Id = "c", Name = "DonHang.xlsx" }
            });
        public Task<HostActionResult> ReadOpenWorkbookAsync(string id, ExcelInspectRequest request, CancellationToken ct)
        {
            OpenWorkbookRead = (id, request);
            return Task.FromResult(new HostActionResult { Success = true });
        }
        public (string? TargetAddress, string? SheetName)? LastLegacyInspectCall { get; private set; }
        public ExcelInspectRequest? LastInspectOptionsRequest { get; private set; }
        public ExcelFormatOptions? LastFormatOptions { get; private set; }
        public bool VerifyTestStyle { get; set; }
        public ExcelStructureRequest? LastStructureRequest { get; private set; }
        public List<(bool Preview, string? Fingerprint)> StructureCalls { get; } = new();
        public bool ChangeAfterPreview { get; set; }
        public ExcelChartRequest? LastChartRequest { get; private set; }
        public ExcelPivotRequest? LastPivotRequest { get; private set; }
        public ExcelManageShapesRequest? LastManageShapesRequest { get; private set; }
        public ExcelReviewExportRequest? LastReviewExportRequest { get; private set; }
        public (string? TargetAddress, string? SheetName)? LastPreviewCall { get; private set; }
        public VisualPreviewResult? NextPreviewResult { get; set; }

        public Task<WorkbookScanResult> ScanWorkbookAsync(int sampleRows = 5, CancellationToken ct = default) =>
            Task.FromResult(new WorkbookScanResult
            {
                Summary = new WorkbookScanSummary { TotalSheets = 1 },
                Digest = "Sheet1: A1:D10"
            });

        public Task<HostActionResult> InspectRangeAsync(string? targetAddress, string? sheetName, CancellationToken ct = default)
        {
            LastLegacyInspectCall = (targetAddress, sheetName);
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "inspect_range", Message = "Legacy inspect OK" });
        }

        public Task<HostActionResult> InspectRangeWithOptionsAsync(ExcelInspectRequest request, CancellationToken ct = default)
        {
            LastInspectOptionsRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "inspect_range", Message = "Paged inspect OK" });
        }

        public Task<HostActionResult> UpdateRangeAsync(List<List<string>> values, string? expectedFingerprint, bool preserveFormulas, string? targetAddress, string? sheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> PreflightFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ApplyFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> RestoreSnapshotAsync(string snapshotJson, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> StandardFormatExcelAsync(ExcelFormatOptions options, CancellationToken ct = default)
        {
            LastFormatOptions = options;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "apply_styling", Message = "Format OK",
                WriteCheck = VerifyTestStyle ? new AppliedWriteCheck { Verified = true } : null });
        }

        public Task<HostActionResult> CreateTableAsync(List<string> headers, List<List<object?>> rows, string? tableName, string? sheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ManageWorksheetAsync(string actionType, string? sheetName, string? newSheetName, CancellationToken ct = default) =>
            Task.FromResult(new HostActionResult { Success = true, Host = "excel" });

        public Task<HostActionResult> ExecuteExcelStructureAsync(ExcelStructureRequest request, CancellationToken ct = default)
        {
            LastStructureRequest = request;
            StructureCalls.Add((request.PreviewOnly, request.ExpectedFingerprint));
            if (request.PreviewOnly)
                return Task.FromResult(new HostActionResult
                {
                    Success = true, Details = new AgentEditPreview { Fingerprint = "before", Summary = $"{request.SheetName}!{request.TargetAddress}: 4 ô" }
                });
            if (ChangeAfterPreview && request.ExpectedFingerprint != null)
                return Task.FromResult(new HostActionResult { Error = "Dữ liệu đã đổi sau khi xem trước." });
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "edit_excel_structure", Message = $"Structure {request.Action} OK" });
        }

        public Task<HostActionResult> InsertExcelChartAsync(ExcelChartRequest request, CancellationToken ct = default)
        {
            LastChartRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "insert_excel_chart", Message = "Chart OK" });
        }

        public Task<HostActionResult> InsertExcelPivotAsync(ExcelPivotRequest request, CancellationToken ct = default)
        {
            LastPivotRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "insert_excel_pivot", Message = "Pivot OK" });
        }

        public Task<HostActionResult> ManageExcelShapesAsync(ExcelManageShapesRequest request, CancellationToken ct = default)
        {
            LastManageShapesRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "manage_excel_shapes", Message = $"Shapes {request.Action} OK" });
        }

        public Task<HostActionResult> ExecuteExcelReviewOrExportAsync(ExcelReviewExportRequest request, CancellationToken ct = default)
        {
            LastReviewExportRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Host = "excel", Action = "excel_review_and_export", Message = $"ReviewExport {request.Action} OK" });
        }

        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetAddress = null, string? sheetName = null, CancellationToken ct = default)
        {
            LastPreviewCall = (targetAddress, sheetName);
            return Task.FromResult(NextPreviewResult ?? new VisualPreviewResult
            {
                Success = true,
                Host = "excel",
                MimeType = "image/png",
                Base64Image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==",
                WidthPx = 1024,
                HeightPx = 640,
                ScopeDescription = targetAddress ?? sheetName ?? "Sheet1"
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
    public void ToolSchemas_IncludeAllNewExcelToolsAndExtendedProperties()
    {
        var tools = OfficeAgentTools.GetOpenAiToolsDeclaration();
        var names = tools.Select(t => t.Function.Name).ToHashSet(StringComparer.Ordinal);

        Assert.Contains("edit_excel_structure", names);
        Assert.Contains("insert_excel_chart", names);
        Assert.Contains("insert_excel_pivot", names);
        Assert.Contains("manage_excel_shapes", names);
        Assert.Contains("excel_review_and_export", names);

        var inspectParams = JsonSerializer.Serialize(tools.First(t => t.Function.Name == "inspect_range").Function.Parameters);
        Assert.Contains("startRow", inspectParams);
        Assert.Contains("rowCount", inspectParams);
        Assert.Contains("startCol", inspectParams);
        Assert.Contains("colCount", inspectParams);
        Assert.Contains("includeMetadata", inspectParams);

        var stylingParams = JsonSerializer.Serialize(tools.First(t => t.Function.Name == "apply_styling").Function.Parameters);
        Assert.Contains("sheetName", stylingParams);
        Assert.Contains("numberFormat", stylingParams);
        Assert.Contains("horizontalAlign", stylingParams);
        Assert.Contains("verticalAlign", stylingParams);
        Assert.Contains("wrapText", stylingParams);
        Assert.Contains("columnWidth", stylingParams);
        Assert.Contains("rowHeight", stylingParams);
        Assert.Contains("borderStyle", stylingParams);
        Assert.Contains("merge", stylingParams);
        Assert.Contains("unmerge", stylingParams);
        Assert.Contains("conditionalFormatType", stylingParams);

        var prompt = OfficeAgentLoop.BuildAgentSystemPrompt("excel");
        Assert.Contains("edit_excel_structure", prompt);
        Assert.Contains("insert_excel_chart", prompt);
        Assert.Contains("insert_excel_pivot", prompt);
        Assert.Contains("manage_excel_shapes", prompt);
        Assert.Contains("excel_review_and_export", prompt);
        Assert.Contains("startRow", prompt);
        Assert.Contains("INDEX/MATCH", prompt);
        Assert.Contains("XLOOKUP", prompt);
    }

    [Fact]
    public async Task ExecuteToolAsync_ExcelInspectRange_RoutesLegacyAndPagedCorrectly()
    {
        var host = new CapturingExcelHostAdapter();
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host };

        var legacyRes = await OfficeAgentTools.ExecuteToolAsync("inspect_range", ParseArgs(new
        {
            host = "excel",
            sheetName = "Data",
            targetAddress = "A1:C10"
        }), opts);
        Assert.True(legacyRes.Success);
        Assert.NotNull(host.LastLegacyInspectCall);
        Assert.Equal("A1:C10", host.LastLegacyInspectCall!.Value.TargetAddress);
        Assert.Equal("Data", host.LastLegacyInspectCall!.Value.SheetName);
        Assert.Null(host.LastInspectOptionsRequest);

        var pagedRes = await OfficeAgentTools.ExecuteToolAsync("inspect_range", ParseArgs(new
        {
            host = "excel",
            sheetName = "Sales",
            targetAddress = "A1:Z500",
            startRow = 101,
            rowCount = 50,
            startCol = 2,
            colCount = 12,
            includeMetadata = true
        }), opts);
        Assert.True(pagedRes.Success);
        Assert.NotNull(host.LastInspectOptionsRequest);
        Assert.Equal("Sales", host.LastInspectOptionsRequest!.SheetName);
        Assert.Equal(101, host.LastInspectOptionsRequest.StartRow);
        Assert.Equal(50, host.LastInspectOptionsRequest.RowCount);
        Assert.Equal(2, host.LastInspectOptionsRequest.StartCol);
        Assert.Equal(12, host.LastInspectOptionsRequest.ColCount);
        Assert.True(host.LastInspectOptionsRequest.IncludeMetadata);
    }

    [Fact]
    public async Task ExecuteToolAsync_ExcelApplyStyling_ForwardsExtendedOptions()
    {
        var host = new CapturingExcelHostAdapter();
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host };

        var res = await OfficeAgentTools.ExecuteToolAsync("apply_styling", ParseArgs(new
        {
            host = "excel",
            sheetName = "BaoCao",
            targetAddress = "B2:D20",
            numberFormat = "#,##0",
            horizontalAlign = "right",
            verticalAlign = "middle",
            wrapText = true,
            columnWidth = 18.5,
            rowHeight = 22.0,
            borderStyle = "thin",
            merge = false,
            unmerge = true,
            conditionalFormatType = "greaterThan",
            conditionalFormula1 = "1000000",
            conditionalFillColor = "#DCFCE7",
            conditionalFontColor = "#166534"
        }), opts);

        Assert.True(res.Success);
        Assert.NotNull(host.LastFormatOptions);
        Assert.Equal("BaoCao", host.LastFormatOptions!.SheetName);
        Assert.Equal("B2:D20", host.LastFormatOptions.TargetAddress);
        Assert.Equal("#,##0", host.LastFormatOptions.NumberFormat);
        Assert.Equal("right", host.LastFormatOptions.HorizontalAlign);
        Assert.Equal("middle", host.LastFormatOptions.VerticalAlign);
        Assert.True(host.LastFormatOptions.WrapText);
        Assert.Equal(18.5, host.LastFormatOptions.ColumnWidth);
        Assert.Equal(22.0, host.LastFormatOptions.RowHeight);
        Assert.Equal("thin", host.LastFormatOptions.BorderStyle);
        Assert.False(host.LastFormatOptions.Merge);
        Assert.True(host.LastFormatOptions.Unmerge);
        Assert.Equal("greaterThan", host.LastFormatOptions.ConditionalFormatType);
        Assert.Equal("1000000", host.LastFormatOptions.ConditionalFormula1);
        Assert.Equal("#DCFCE7", host.LastFormatOptions.ConditionalFillColor);
        Assert.Equal("#166534", host.LastFormatOptions.ConditionalFontColor);
    }

    [Fact]
    public async Task ExecuteToolAsync_NewExcelTools_DispatchCleanly()
    {
        var host = new CapturingExcelHostAdapter();
        var mermaidCalls = 0;
        var opts = new AgentExecutionOptions
        {
            Host = "excel",
            ExcelAdapter = host,
            Confirmed = true,
            RenderMermaidToPngAsync = (code, _) =>
            {
                mermaidCalls++;
                return Task.FromResult<string?>("data:image/png;base64,iVBORw0KGgo=");
            }
        };

        // 1. edit_excel_structure
        var structRes = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "sortRange",
            sheetName = "Data",
            targetAddress = "A1:D50",
            hasHeaders = true,
            sortKeys = new[] { new { column = "C", descending = true } }
        }), opts);
        Assert.True(structRes.Success);
        Assert.Equal("sortRange", host.LastStructureRequest!.Action);
        Assert.Equal("Data", host.LastStructureRequest.SheetName);
        Assert.True(host.LastStructureRequest.HasHeaders);
        Assert.Single(host.LastStructureRequest.SortKeys!);
        Assert.Equal("C", host.LastStructureRequest.SortKeys![0].Column);
        Assert.True(host.LastStructureRequest.SortKeys[0].Descending);

        // 2. insert_excel_chart
        var chartRes = await OfficeAgentTools.ExecuteToolAsync("insert_excel_chart", ParseArgs(new
        {
            chartType = "combo",
            sheetName = "Dashboard",
            sourceRange = "A1:C12",
            targetCell = "E2",
            title = "Doanh thu vs Chi phi",
            showLegend = true,
            showDataLabels = true,
            widthCm = 16.0,
            heightCm = 9.0
        }), opts);
        Assert.True(chartRes.Success);
        Assert.Equal("combo", host.LastChartRequest!.ChartType);
        Assert.Equal("E2", host.LastChartRequest.TargetCell);
        Assert.True(host.LastChartRequest.ShowDataLabels);
        Assert.Equal(16.0, host.LastChartRequest.WidthCm);

        // 3. insert_excel_pivot
        var pivotRes = await OfficeAgentTools.ExecuteToolAsync("insert_excel_pivot", ParseArgs(new
        {
            sourceSheetName = "Data",
            sourceRange = "A1:F200",
            destinationSheetName = "Pivot",
            destinationCell = "B3",
            pivotTableName = "ptRevenue",
            rowFields = new[] { "KhuVuc" },
            columnFields = new[] { "Thang" },
            filterFields = new[] { "Nam" },
            dataFields = new[] { new { fieldName = "DoanhThu", function = "sum", caption = "Tong DT", numberFormat = "#,##0" } }
        }), opts);
        Assert.True(pivotRes.Success);
        Assert.Equal("Data", host.LastPivotRequest!.SourceSheetName);
        Assert.Equal("B3", host.LastPivotRequest.DestinationCell);
        Assert.Equal(new[] { "KhuVuc" }, host.LastPivotRequest.RowFields);
        Assert.Equal(new[] { "Thang" }, host.LastPivotRequest.ColumnFields);
        Assert.Equal(new[] { "Nam" }, host.LastPivotRequest.FilterFields);
        Assert.Single(host.LastPivotRequest.DataFields);
        Assert.Equal("DoanhThu", host.LastPivotRequest.DataFields[0].FieldName);

        // 4. manage_excel_shapes
        var shapeRes = await OfficeAgentTools.ExecuteToolAsync("manage_excel_shapes", ParseArgs(new
        {
            action = "insertShape",
            sheetName = "Dashboard",
            shapeType = "roundedRectangle",
            text = "KPI Dat",
            targetCell = "H2",
            fillHex = "#DBEAFE",
            fontSize = 12.0
        }), opts);
        Assert.True(shapeRes.Success);
        Assert.Equal("insertShape", host.LastManageShapesRequest!.Action);
        Assert.Equal("roundedRectangle", host.LastManageShapesRequest.ShapeType);
        Assert.Equal("KPI Dat", host.LastManageShapesRequest.Text);
        Assert.Equal("H2", host.LastManageShapesRequest.TargetCell);

        // 5. manage_structure insertMermaidDiagram on Excel -> ManageExcelShapesAsync(insertImage)
        var mermaidRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "excel",
            actionType = "insertMermaidDiagram",
            sheetName = "Flow",
            targetCell = "B4",
            diagramTitle = "Quy trinh duyet",
            mermaidCode = "flowchart TD\nA[Gui]-->B[Duyet]",
            widthCm = 12.0
        }), opts);
        Assert.True(mermaidRes.Success);
        Assert.Equal(1, mermaidCalls);
        Assert.Equal("insertImage", host.LastManageShapesRequest!.Action);
        Assert.Equal("Flow", host.LastManageShapesRequest.SheetName);
        Assert.Equal("B4", host.LastManageShapesRequest.TargetCell);
        Assert.Equal("Quy trinh duyet", host.LastManageShapesRequest.ShapeName);

        // 6. manage_structure autoFilter & freezePanes on Excel
        var afRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "excel",
            actionType = "autoFilter",
            sheetName = "Data",
            targetAddress = "A1:F50",
            enable = true
        }), opts);
        Assert.True(afRes.Success);
        Assert.Equal("autoFilter", host.LastStructureRequest!.Action);
        Assert.True(host.LastStructureRequest.Enable);

        var fpRes = await OfficeAgentTools.ExecuteToolAsync("manage_structure", ParseArgs(new
        {
            host = "excel",
            actionType = "freezePanes",
            sheetName = "Data",
            freezeRow = 1,
            freezeCol = 2
        }), opts);
        Assert.True(fpRes.Success);
        Assert.Equal("freezePanes", host.LastStructureRequest!.Action);
        Assert.Equal(1, host.LastStructureRequest.FreezeRow);
        Assert.Equal(2, host.LastStructureRequest.FreezeCol);

        // 7. excel_review_and_export
        var revRes = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "pageSetup",
            sheetName = "BaoCao",
            paperSize = "A4",
            orientation = "landscape",
            fitToPagesWide = 1,
            fitToPagesTall = 0,
            printGridlines = true
        }), opts);
        Assert.True(revRes.Success);
        Assert.Equal("pageSetup", host.LastReviewExportRequest!.Action);
        Assert.Equal("landscape", host.LastReviewExportRequest.Orientation);
        Assert.Equal(1, host.LastReviewExportRequest.FitToPagesWide);
        Assert.True(host.LastReviewExportRequest.PrintGridlines);
    }

    [Theory]
    [InlineData("deleteSheet")]
    [InlineData("deleteRows")]
    [InlineData("deleteColumns")]
    [InlineData("removeDuplicates")]
    public async Task ExecuteToolAsync_DestructiveExcelStructureActions_BlockedWhenDeclined(string destructiveAction)
    {
        var host = new CapturingExcelHostAdapter();
        var prompts = new List<AgentConfirmationRequest>();
        var opts = new AgentExecutionOptions
        {
            Host = "excel",
            ExcelAdapter = host,
            Confirmed = true,
            RequestUserConfirmation = req =>
            {
                prompts.Add(req);
                return Task.FromResult(false);
            }
        };

        var res = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = destructiveAction,
            sheetName = "Sheet2",
            targetAddress = "A1:C10",
            startIndex = 2,
            count = 1
        }), opts);

        Assert.False(res.Success);
        Assert.True(res.Cancelled);
        Assert.Null(host.LastStructureRequest);
        Assert.Single(prompts);
    }

    [Fact]
    public async Task ExecuteToolAsync_ManageExcelShapesBulkDelete_BlockedWhenDeclined()
    {
        var host = new CapturingExcelHostAdapter();
        var prompts = new List<AgentConfirmationRequest>();
        var opts = new AgentExecutionOptions
        {
            Host = "excel",
            ExcelAdapter = host,
            Confirmed = true,
            RequestUserConfirmation = req =>
            {
                prompts.Add(req);
                return Task.FromResult(false);
            }
        };

        var multiDel = await OfficeAgentTools.ExecuteToolAsync("manage_excel_shapes", ParseArgs(new
        {
            action = "delete",
            shapeIndices = new[] { 1, 2 }
        }), opts);
        Assert.False(multiDel.Success);
        Assert.True(multiDel.Cancelled);

        var allDel = await OfficeAgentTools.ExecuteToolAsync("manage_excel_shapes", ParseArgs(new
        {
            action = "delete"
        }), opts);
        Assert.False(allDel.Success);
        Assert.True(allDel.Cancelled);
        Assert.Null(host.LastManageShapesRequest);
        Assert.Equal(2, prompts.Count);
    }

    [Fact]
    public async Task ExecuteToolAsync_ExcelPathGuard_BlocksDangerousPathsAndInvalidExtensions()
    {
        var host = new CapturingExcelHostAdapter();
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host, Confirmed = true };

        // System32 blocked on exportPdf
        var sysPdf = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "exportPdf",
            outputPath = @"C:\Windows\System32\report.pdf"
        }), opts);
        Assert.False(sysPdf.Success);
        Assert.True(sysPdf.SelfCorrectionNeeded);
        Assert.Null(host.LastReviewExportRequest);

        // UNC blocked on saveWorkbook
        var uncSave = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "saveWorkbook",
            outputPath = @"\\fileserver\share\book.xlsx"
        }), opts);
        Assert.False(uncSave.Success);
        Assert.True(uncSave.SelfCorrectionNeeded);

        // Path traversal '..' blocked on insertImage
        var traversalImg = await OfficeAgentTools.ExecuteToolAsync("manage_excel_shapes", ParseArgs(new
        {
            action = "insertImage",
            imagePath = @"..\..\Windows\System32\evil.png"
        }), opts);
        Assert.False(traversalImg.Success);
        Assert.True(traversalImg.SelfCorrectionNeeded);

        // Wrong extension blocked on exportPdf & saveWorkbook
        var badExtPdf = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "exportPdf",
            outputPath = Path.Combine(Path.GetTempPath(), "wrong.xlsx")
        }), opts);
        Assert.False(badExtPdf.Success);

        var badExtSave = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "saveWorkbook",
            outputPath = Path.Combine(Path.GetTempPath(), "wrong.exe")
        }), opts);
        Assert.False(badExtSave.Success);

        // Valid temp PDF succeeds
        var tempPdf = Path.Combine(Path.GetTempPath(), $"aioffice_excel_{Guid.NewGuid():N}.pdf");
        var okPdf = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
        {
            action = "exportPdf",
            outputPath = tempPdf,
            exportAllSheets = true
        }), opts);
        Assert.True(okPdf.Success);
        Assert.Equal(Path.GetFullPath(tempPdf), host.LastReviewExportRequest!.OutputPath);
        Assert.True(host.LastReviewExportRequest.ExportAllSheets);
    }

    [Fact]
    public async Task WebViewBridgeDispatcher_RoutesNewExcelActionsCleanly()
    {
        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_excel_bridge_" + Guid.NewGuid().ToString("N"));
        using var gateway = new AiGatewayClient();
        var excelHost = new CapturingExcelHostAdapter();
        using var dispatcher = new WebViewBridgeDispatcher(
            new SharedConfigService(tempDir),
            gateway,
            hostContext: null,
            excelAdapter: excelHost);

        try
        {
            var r0 = await dispatcher.DispatchJsonAsync(@"{""id"":""0"",""action"":""excel_inspect_range"",""payload"":{""sheetName"":""Sheet1"",""targetAddress"":""A1:B5""}}");
            using (var doc0 = JsonDocument.Parse(r0))
            {
                Assert.True(doc0.RootElement.GetProperty("ok").GetBoolean(), r0);
            }
            Assert.NotNull(excelHost.LastLegacyInspectCall);
            Assert.Null(excelHost.LastInspectOptionsRequest);

            var r1 = await dispatcher.DispatchJsonAsync(@"{""id"":""1"",""action"":""excel_inspect_range"",""payload"":{""sheetName"":""Sheet1"",""startRow"":51,""rowCount"":100,""includeMetadata"":true}}");
            var r2 = await dispatcher.DispatchJsonAsync(@"{""id"":""2"",""action"":""excel_edit_structure"",""payload"":{""action"":""insertRows"",""sheetName"":""Sheet1"",""startIndex"":3,""count"":2}}");
            var r3 = await dispatcher.DispatchJsonAsync(@"{""id"":""3"",""action"":""excel_insert_chart"",""payload"":{""chartType"":""line"",""sourceRange"":""A1:B10"",""targetCell"":""D2""}}");
            var r4 = await dispatcher.DispatchJsonAsync(@"{""id"":""4"",""action"":""excel_insert_pivot"",""payload"":{""sourceRange"":""A1:D20"",""rowFields"":[""Category""],""dataFields"":[{""fieldName"":""Amount"",""function"":""sum""}]}}");
            var r5 = await dispatcher.DispatchJsonAsync(@"{""id"":""5"",""action"":""excel_manage_shapes"",""payload"":{""action"":""list"",""sheetName"":""Sheet1""}}");
            var r6 = await dispatcher.DispatchJsonAsync(@"{""id"":""6"",""action"":""excel_review_export"",""payload"":{""action"":""listComments"",""sheetName"":""Sheet1""}}");

            foreach (var raw in new[] { r1, r2, r3, r4, r5, r6 })
            {
                using var doc = JsonDocument.Parse(raw);
                Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), raw);
            }

            Assert.Equal(51, excelHost.LastInspectOptionsRequest!.StartRow);
            Assert.True(excelHost.LastInspectOptionsRequest.IncludeMetadata);
            Assert.Equal("insertRows", excelHost.LastStructureRequest!.Action);
            Assert.Equal(3, excelHost.LastStructureRequest.StartIndex);
            Assert.Equal("line", excelHost.LastChartRequest!.ChartType);
            Assert.Equal("A1:D20", excelHost.LastPivotRequest!.SourceRange);
            Assert.Equal("list", excelHost.LastManageShapesRequest!.Action);
            Assert.Equal("listComments", excelHost.LastReviewExportRequest!.Action);

            var r7 = await dispatcher.DispatchJsonAsync(@"{""id"":""7"",""action"":""excel_manage_shapes"",""payload"":{""action"":""insertImage"",""sheetName"":""Sheet1"",""imageBase64"":""AAEC"",""altTextTitle"":""BieuDoMermaid""}}");
            using (var doc7 = JsonDocument.Parse(r7))
            {
                Assert.True(doc7.RootElement.GetProperty("ok").GetBoolean(), r7);
            }
            Assert.Equal("insertImage", excelHost.LastManageShapesRequest!.Action);
            Assert.Equal("AAEC", excelHost.LastManageShapesRequest.Base64Image);
            Assert.Equal("BieuDoMermaid", excelHost.LastManageShapesRequest.ShapeName);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }

    [Theory]
    [InlineData("top10", "5", "#FEF08A", "#854D0E")]
    [InlineData("duplicateValues", null, "#FEE2E2", "#991B1B")]
    [InlineData("clear", null, null, null)]
    public async Task ExecuteToolAsync_ExcelApplyStyling_ForwardsTop10DuplicateValuesAndClearConditionalFormatting(
        string cfType,
        string? formula1,
        string? fillColor,
        string? fontColor)
    {
        var host = new CapturingExcelHostAdapter();
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host };

        var res = await OfficeAgentTools.ExecuteToolAsync("apply_styling", ParseArgs(new
        {
            host = "excel",
            sheetName = "Sheet1",
            targetAddress = "C2:C50",
            conditionalFormatType = cfType,
            conditionalFormula1 = formula1,
            conditionalFillColor = fillColor,
            conditionalFontColor = fontColor
        }), opts);

        Assert.True(res.Success);
        Assert.NotNull(host.LastFormatOptions);
        Assert.Equal(cfType, host.LastFormatOptions!.ConditionalFormatType);
        Assert.Equal(formula1, host.LastFormatOptions.ConditionalFormula1);
        Assert.Equal(fillColor, host.LastFormatOptions.ConditionalFillColor);
        Assert.Equal(fontColor, host.LastFormatOptions.ConditionalFontColor);
    }

    [Fact]
    public async Task ExecuteToolAsync_ExcelReviewAndExport_ExistingRootedAndRelativeFilesRequireOverwriteConfirmation()
    {
        var host = new CapturingExcelHostAdapter();
        var prompts = new List<AgentConfirmationRequest>();
        var allowOverwrite = false;
        var opts = new AgentExecutionOptions
        {
            Host = "excel",
            ExcelAdapter = host,
            Confirmed = true,
            RequestUserConfirmation = req =>
            {
                prompts.Add(req);
                return Task.FromResult(allowOverwrite);
            }
        };

        var rootedExistingPdf = Path.Combine(Path.GetTempPath(), $"aioffice_exist_{Guid.NewGuid():N}.pdf");
        var relativeName = $"aioffice_rel_exist_{Guid.NewGuid():N}.xlsx";
        var relativeFullPath = Path.Combine(Environment.CurrentDirectory, relativeName);

        File.WriteAllText(rootedExistingPdf, "existing");
        File.WriteAllText(relativeFullPath, "existing");
        try
        {
            // Rooted existing PDF triggers overwrite confirmation and cancels when declined
            var resRootedDeclined = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
            {
                action = "exportPdf",
                outputPath = rootedExistingPdf
            }), opts);
            Assert.False(resRootedDeclined.Success);
            Assert.True(resRootedDeclined.Cancelled);
            Assert.Null(host.LastReviewExportRequest);

            // Relative existing XLSX matching Environment.CurrentDirectory triggers overwrite confirmation
            var resRelDeclined = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
            {
                action = "saveWorkbook",
                outputPath = relativeName
            }), opts);
            Assert.False(resRelDeclined.Success);
            Assert.True(resRelDeclined.Cancelled);
            Assert.Null(host.LastReviewExportRequest);
            Assert.Equal(2, prompts.Count);

            // Explicit overwriteExisting=true bypasses confirmation prompt
            var resRelOverwrite = await OfficeAgentTools.ExecuteToolAsync("excel_review_and_export", ParseArgs(new
            {
                action = "saveWorkbook",
                outputPath = relativeName,
                overwriteExisting = true
            }), opts);
            Assert.True(resRelOverwrite.Success);
            Assert.Equal(relativeName, host.LastReviewExportRequest!.OutputPath);
            Assert.Equal(2, prompts.Count);
        }
        finally
        {
            try { if (File.Exists(rootedExistingPdf)) File.Delete(rootedExistingPdf); } catch { }
            try { if (File.Exists(relativeFullPath)) File.Delete(relativeFullPath); } catch { }
        }
    }

    [Fact]
    public void GetOpenAiToolsDeclaration_FiltersExcelToolsAndVbaByGoal()
    {
        var excelOnly = OfficeAgentTools.GetOpenAiToolsDeclaration("excel", "tính tổng cột C")
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);

        Assert.Contains("scan_workspace", excelOnly);
        Assert.Contains("inspect_range", excelOnly);
        Assert.Contains("capture_visual_preview", excelOnly);
        Assert.Contains("apply_formula_plan", excelOnly);
        Assert.Contains("edit_excel_structure", excelOnly);
        Assert.DoesNotContain("insert_excel_chart", excelOnly);
        Assert.DoesNotContain("insert_excel_pivot", excelOnly);

        var specialized = OfficeAgentTools.GetOpenAiToolsDeclaration("excel", "Tổng hợp các sheet thành dashboard")
            .Select(t => t.Function.Name);
        Assert.Contains("insert_excel_chart", specialized);
        Assert.Contains("insert_excel_pivot", specialized);

        Assert.DoesNotContain("edit_word_paragraphs", excelOnly);
        Assert.DoesNotContain("word_mail_merge", excelOnly);
        Assert.DoesNotContain("write_vba_module", excelOnly);
        Assert.DoesNotContain("list_vba_modules", excelOnly);
        Assert.DoesNotContain("read_vba_module", excelOnly);

        var excelWithVba = OfficeAgentTools.GetOpenAiToolsDeclaration("excel", "viết macro VBA kiểm tra")
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);
        Assert.Contains("write_vba_module", excelWithVba);
        Assert.Contains("list_vba_modules", excelWithVba);
        Assert.Contains("read_vba_module", excelWithVba);
        Assert.Contains("edit_excel_structure", excelWithVba);
        Assert.DoesNotContain("edit_word_paragraphs", excelWithVba);

        var allTools = OfficeAgentTools.GetOpenAiToolsDeclaration()
            .Select(t => t.Function.Name)
            .ToHashSet(StringComparer.Ordinal);
        Assert.Contains("edit_word_paragraphs", allTools);
        Assert.Contains("edit_excel_structure", allTools);
        Assert.Contains("write_vba_module", allTools);
        Assert.Contains("capture_visual_preview", allTools);
    }

    [Fact]
    public async Task EditExcelStructure_VietnameseEncodingDatesSplitAndConsolidate_DispatchAndEnforcePathGuard()
    {
        var host = new CapturingExcelHostAdapter();
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host, Confirmed = true };

        // 1. convertVietnameseEncoding
        var encRes = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "convertVietnameseEncoding",
            sheetName = "KhachHang",
            targetAddress = "B2:B100",
            encoding = "tcvn3"
        }), opts);
        Assert.True(encRes.Success);
        Assert.Equal("convertVietnameseEncoding", host.LastStructureRequest!.Action);
        Assert.Equal("tcvn3", host.LastStructureRequest.Encoding);

        // 2. normalizeDates
        var dateRes = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "normalizeDates",
            sheetName = "DonHang",
            targetAddress = "C2:C50",
            targetDateFormat = "dd/MM/yyyy"
        }), opts);
        Assert.True(dateRes.Success);
        Assert.Equal("normalizeDates", host.LastStructureRequest!.Action);
        Assert.Equal("dd/MM/yyyy", host.LastStructureRequest.TargetDateFormat);

        // 3. splitColumn (missing delimiter rejected; valid delimiter dispatched)
        var missingDelim = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "splitColumn",
            sheetName = "DiaChi",
            targetAddress = "D2:D20"
        }), opts);
        Assert.False(missingDelim.Success);
        Assert.True(missingDelim.SelfCorrectionNeeded);

        var splitRes = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "splitColumn",
            sheetName = "DiaChi",
            targetAddress = "D2:D20",
            delimiter = ","
        }), opts);
        Assert.True(splitRes.Success);
        Assert.Equal("splitColumn", host.LastStructureRequest!.Action);
        Assert.Equal(",", host.LastStructureRequest.Delimiter);

        // 4. consolidateData: missing sources & unsafe sourceFiles blocked by path guard
        var missingSources = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "consolidateData",
            destinationSheet = "TongHop"
        }), opts);
        Assert.False(missingSources.Success);
        Assert.True(missingSources.SelfCorrectionNeeded);

        var unsafeSourceFile = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "consolidateData",
            sourceFiles = new[] { @"C:\Windows\System32\drivers\etc\hosts" },
            destinationSheet = "TongHop"
        }), opts);
        Assert.False(unsafeSourceFile.Success);
        Assert.True(unsafeSourceFile.SelfCorrectionNeeded);

        var uncSourceFile = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
        {
            action = "consolidateData",
            sourceFiles = new[] { @"\\fileserver\share\data.xlsx" },
            destinationSheet = "TongHop"
        }), opts);
        Assert.False(uncSourceFile.Success);
        Assert.True(uncSourceFile.SelfCorrectionNeeded);

        // Valid temp sourceFile + sourceSheets dispatches cleanly
        var tempXlsx = Path.Combine(Path.GetTempPath(), $"aioffice_consolidate_{Guid.NewGuid():N}.xlsx");
        File.WriteAllBytes(tempXlsx, new byte[] { 0x50, 0x4B, 0x03, 0x04 });
        try
        {
            var okConsolidate = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new
            {
                action = "consolidateData",
                sourceSheets = new[] { "Thang1", "Thang2" },
                sourceFiles = new[] { tempXlsx },
                destinationSheet = "TongHop",
                destinationCell = "A1",
                includeSourceColumn = true
            }), opts);
            Assert.True(okConsolidate.Success);
            Assert.Equal("consolidateData", host.LastStructureRequest!.Action);
            Assert.Equal(new[] { "Thang1", "Thang2" }, host.LastStructureRequest.SourceSheets);
            Assert.Equal(new[] { Path.GetFullPath(tempXlsx) }, host.LastStructureRequest.SourceFiles);
            Assert.Equal("TongHop", host.LastStructureRequest.DestinationSheet);
            Assert.Equal("A1", host.LastStructureRequest.DestinationCell);
            Assert.True(host.LastStructureRequest.IncludeSourceColumn);
        }
        finally
        {
            try { if (File.Exists(tempXlsx)) File.Delete(tempXlsx); } catch { }
        }
    }

    [Theory]
    [InlineData(false, false, 1)]
    [InlineData(true, false, 2)]
    [InlineData(true, true, 2)]
    public async Task NormalizeSelectedDates_PreviewsBeforeExecuting(bool approve, bool stale, int calls)
    {
        var host = new CapturingExcelHostAdapter { ChangeAfterPreview = stale };
        var result = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure",
            ParseArgs(new { action = "normalizeDates" }),
            new AgentExecutionOptions
            {
                Host = "excel", ExcelAdapter = host, UserGoal = "chuẩn hóa ngày trong vùng này",
                Selection = new AgentSelection { DocumentKey = "w1", SheetName = "Sheet2", Address = "B2:B5", Areas = 1 },
                RequestUserConfirmation = request =>
                {
                    Assert.Contains("Sheet2!B2:B5", request.PreviewText);
                    Assert.Single(host.StructureCalls);
                    return Task.FromResult(approve);
                }
            });
        Assert.Equal(calls, host.StructureCalls.Count);
        Assert.Equal((true, (string?)null), host.StructureCalls[0]);
        if (approve) Assert.Equal((false, "before"), host.StructureCalls[1]);
        Assert.Equal(approve && !stale, result.Success);
        if (stale) Assert.Equal("AgentTargetBlocked", result.ErrorType);
    }

    [Fact]
    public async Task SelectedDatesRejectConflictingExplicitUserAddress()
    {
        var host = new CapturingExcelHostAdapter();
        var result = await OfficeAgentTools.ExecuteToolAsync("edit_excel_structure", ParseArgs(new { action = "normalizeDates" }),
            new AgentExecutionOptions
            {
                Host = "excel", ExcelAdapter = host, UserGoal = "Chuẩn hóa vùng đang chọn A1:A4",
                Selection = new AgentSelection { DocumentKey = "w1", SheetName = "Sheet2", Address = "B2:B5", Areas = 1 }
            });
        Assert.Equal("AgentTargetBlocked", result.ErrorType);
        Assert.Empty(host.StructureCalls);
    }

    [Fact]
    public async Task InspectRangeCompactFormulas_AndCaptureVisualPreview_WorkEndToEnd()
    {
        var host = new CapturingExcelHostAdapter
        {
            NextPreviewResult = new VisualPreviewResult
            {
                Success = true,
                Host = "excel",
                MimeType = "image/png",
                Base64Image = "AQID",
                WidthPx = 1024,
                HeightPx = 640,
                ScopeDescription = "A1:F20"
            }
        };
        var opts = new AgentExecutionOptions { Host = "excel", ExcelAdapter = host };

        var compactFalseRes = await OfficeAgentTools.ExecuteToolAsync("inspect_range", ParseArgs(new
        {
            host = "excel",
            sheetName = "Data",
            targetAddress = "A1:F20",
            compactFormulas = false
        }), opts);
        Assert.True(compactFalseRes.Success);
        Assert.NotNull(host.LastInspectOptionsRequest);
        Assert.False(host.LastInspectOptionsRequest!.CompactFormulas);

        var compactDefaultRes = await OfficeAgentTools.ExecuteToolAsync("inspect_range", ParseArgs(new
        {
            host = "excel",
            sheetName = "Data",
            startRow = 1
        }), opts);
        Assert.True(compactDefaultRes.Success);
        Assert.True(host.LastInspectOptionsRequest!.CompactFormulas);

        var previewRes = await OfficeAgentTools.ExecuteToolAsync("capture_visual_preview", ParseArgs(new
        {
            host = "excel",
            sheetName = "BaoCao",
            target = "A1:H25"
        }), opts);
        Assert.True(previewRes.Success);
        Assert.Equal(("A1:H25", "BaoCao"), host.LastPreviewCall);
        Assert.Equal("AQID", previewRes.TransientImageBase64);
        Assert.Equal("image/png", previewRes.TransientImageMimeType);

        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_excel_vp_" + Guid.NewGuid().ToString("N"));
        using var gateway = new AiGatewayClient();
        using var dispatcher = new WebViewBridgeDispatcher(
            new SharedConfigService(tempDir),
            gateway,
            hostContext: null,
            excelAdapter: host);
        try
        {
            var vpResp = await dispatcher.DispatchJsonAsync(
                @"{""id"":""vp_x"",""action"":""capture_visual_preview"",""payload"":{""host"":""excel"",""sheetName"":""Dashboard"",""targetAddress"":""A1:G15""}}");
            using var doc = JsonDocument.Parse(vpResp);
            Assert.True(doc.RootElement.GetProperty("ok").GetBoolean(), vpResp);
            Assert.Equal(("A1:G15", "Dashboard"), host.LastPreviewCall);
        }
        finally
        {
            try { if (Directory.Exists(tempDir)) Directory.Delete(tempDir, true); } catch { }
        }
    }
}
