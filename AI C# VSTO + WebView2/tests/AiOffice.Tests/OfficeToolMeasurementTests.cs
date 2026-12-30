using System.Net;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using Xunit;
using Xunit.Abstractions;

namespace AiOffice.Tests;

public sealed class OfficeToolMeasurementTests(ITestOutputHelper output)
{
    [Theory]
    [InlineData("word", "Sửa một đoạn", "edit_word_paragraphs", "{\"action\":\"replace\",\"paragraphIndex\":2,\"text\":\"Synthetic\"}")]
    [InlineData("word", "sửa đoạn đang chọn", "edit_word_paragraphs", "{\"action\":\"replace\",\"paragraphIndex\":2,\"text\":\"Synthetic\"}")]
    [InlineData("excel", "Sửa số liệu", "write_range_data", "{\"values\":[[\"Synthetic\"]],\"targetAddress\":\"A1\"}")]
    [InlineData("excel", "chỉ tô ô thiếu, giữ nguyên font và độ rộng cột", "apply_styling", "{\"conditionalFormatType\":\"blank\",\"targetAddress\":\"A1:A4\"}")]
    [InlineData("excel", "đối chiếu hai workbook rồi tô mã lệch", "apply_styling", "{\"conditionalFormatType\":\"duplicateValues\",\"targetAddress\":\"A1:A4\"}")]
    [InlineData("excel", "tạo pivot và biểu đồ", "insert_excel_pivot", "{\"sourceRange\":\"A1:C5\",\"destinationCell\":\"E1\"}")]
    public async Task MeasureWireToolFields(string host, string goal, string tool, string arguments)
    {
        Assert.Equal(33, OfficeAgentTools.GetOpenAiToolsDeclaration().Count);
        foreach (var provider in new[] { "9router", "google" })
        foreach (var optimize in new[] { false, true })
        {
            List<(string Name, string Args)> calls = [];
            if (goal.Contains("hai workbook", StringComparison.Ordinal))
                calls.Add(("reconcile_excel_tables", "{\"left\":{\"sheetName\":\"One\",\"keyColumns\":[\"A\"]},\"right\":{\"sheetName\":\"Two\",\"keyColumns\":[\"A\"]}}"));
            calls.Add((tool, arguments));
            if (tool == "insert_excel_pivot")
                calls.Add(("insert_excel_chart", "{\"chartType\":\"column\",\"sourceRange\":\"E1:F4\"}"));
            using var http = new FixtureHandler(provider, calls);
            using var gateway = new AiGatewayClient(http);
            var run = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
            {
                Host = host, UserGoal = goal, MaxTurns = calls.Count + 1,
                ContextOptions = new AgentExecutionOptions { Host = host, DryRun = true, OptimizeTools = optimize }
            }, (messages, tools) => gateway.ChatAsync(new AiChatRequest
            { Provider = provider, ApiKey = "synthetic-unused", Messages = messages, Tools = tools }));
            output.WriteLine($"{host} | {ArgumentsLabel(tool, arguments)} | {provider} | {(optimize ? "narrow" : "legacy")} | {string.Join("+", http.Counts)} tools | " +
                $"{http.Bytes.Sum()} UTF-8 bytes | {http.Counts.Count} calls | executed={run.ActionsTaken.Count(a => a.Result.Success)}");
            Assert.NotEmpty(http.Counts);
            Assert.Equal(calls.Select(call => call.Name), run.ActionsTaken.Where(action => action.Result.Success).Select(action => action.Name));
            if (arguments.Contains("blank", StringComparison.Ordinal))
            {
                using var wire = JsonDocument.Parse(http.ToolPayloads[0]);
                var functions = provider == "google" ? wire.RootElement[0].GetProperty("functionDeclarations") : wire.RootElement;
                var styling = functions.EnumerateArray().Select(item => provider == "google" ? item : item.GetProperty("function"))
                    .Single(item => item.GetProperty("name").GetString() == "apply_styling");
                var fields = styling.GetProperty("parameters").GetProperty("properties");
                Assert.False(fields.TryGetProperty("fontName", out _));
                Assert.True(fields.TryGetProperty("targetAddress", out _));
                Assert.Contains(fields.GetProperty("conditionalFormatType").GetProperty("enum").EnumerateArray(),
                    type => type.GetString() == "blank");
            }
        }
    }

    [Fact]
    public async Task CatalogRemainsReachableWithHostAndPermissionChecks()
    {
        const string wordGoal = "Quét toàn bộ tài liệu Word, đọc các workbook đang mở rồi sửa Word, trộn thư, dựng lại tài liệu, chèn biểu đồ, SmartArt, sơ đồ, VBA và tra cứu web";
        const string excelGoal = "Đối chiếu hai workbook, đọc file Word đang mở rồi sửa Excel, tạo pivot, vẽ biểu đồ, hình khối, VBA và tra cứu web";
        var word = await PlumbCatalog("word", wordGoal);
        var excel = await PlumbCatalog("excel", excelGoal);
        var catalog = OfficeAgentTools.GetOpenAiToolsDeclaration().Select(tool => tool.Function.Name).OrderBy(name => name);
        Assert.Equal(catalog, word.Union(excel).OrderBy(name => name));
        Assert.Contains("insert_word_chart", word);
        Assert.DoesNotContain("insert_word_chart", excel);
        Assert.Contains("reconcile_excel_tables", excel);
        Assert.DoesNotContain("reconcile_excel_tables", word);
        var read = await PlumbCatalog("excel", "Chỉ đọc và giải thích VBA và pivot của Excel. Tra cứu web.");
        Assert.DoesNotContain("write_vba_module", read);
        Assert.DoesNotContain("write_range_data", read);
        Assert.DoesNotContain("insert_excel_pivot", read);
        var ordinary = await PlumbCatalog("excel", "Sửa số liệu");
        Assert.DoesNotContain(ordinary, name => name is "web_lookup" or "write_vba_module" or "scan_workspace" or
            "list_open_excel_workbooks" or "list_open_office_documents" or "read_open_excel_workbook" or "read_open_office_document");

        static async Task<string[]> PlumbCatalog(string host, string goal)
        {
            string[] advertised = [];
            await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
            {
                Host = host, UserGoal = goal, MaxTurns = 1, AutoResume = false,
                ContextOptions = new AgentExecutionOptions { Host = host, DryRun = true }
            }, (messages, tools) =>
            {
                advertised = tools.Select(tool => tool.Function.Name).ToArray();
                return Task.FromResult(new AiChatResponse { Text = "Synthetic test." });
            });
            return advertised;
        }
    }

    private static string ArgumentsLabel(string tool, string args) =>
        tool + (args.Contains("blank", StringComparison.Ordinal) ? "/blank" : "");

    private sealed class FixtureHandler(string provider, List<(string Name, string Args)> fixture) : HttpMessageHandler
    {
        public List<int> Counts { get; } = [];
        public List<int> Bytes { get; } = [];
        public List<string> ToolPayloads { get; } = [];
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            using var body = JsonDocument.Parse(await request.Content!.ReadAsStringAsync(ct));
            bool google = provider == "google";
            var hasTools = body.RootElement.TryGetProperty("tools", out var tools);
            Counts.Add(!hasTools ? 0 : google ? tools[0].GetProperty("functionDeclarations").GetArrayLength() : tools.GetArrayLength());
            Bytes.Add(hasTools ? Encoding.UTF8.GetByteCount(tools.GetRawText()) : 0);
            ToolPayloads.Add(hasTools ? tools.GetRawText() : "");
            var (tool, arguments) = Counts.Count <= fixture.Count ? fixture[Counts.Count - 1] : default;
            object message = Counts.Count <= fixture.Count
                ? google
                    ? new { candidates = new[] { new { content = new { parts = new[] { new { functionCall = new { name = tool, args = JsonSerializer.Deserialize<JsonElement>(arguments) } } } } } } }
                    : new { choices = new[] { new { message = new { tool_calls = new[] { new { id = "fixture", type = "function", function = new { name = tool, arguments } } } } } } }
                : google
                    ? new { candidates = new[] { new { content = new { parts = new[] { new { text = "Synthetic result" } } } } } }
                    : new { choices = new[] { new { message = new { content = "Synthetic result" } } } };
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(JsonSerializer.Serialize(message)) };
        }
    }

    [Fact]
    public async Task BoundedExpansionNeverExecutesAnUnadvertisedOrRepeatedWrite()
    {
        using var handler = new FixtureHandler("9router", [
            ("manage_structure", "{\"host\":\"excel\",\"action\":\"createSheet\",\"newSheetName\":\"fixture\"}"),
            ("manage_structure", "{\"host\":\"excel\",\"action\":\"createSheet\",\"newSheetName\":\"fixture\"}"),
            ("manage_structure", "{\"newSheetName\":\"fixture\",\"action\":\"createSheet\",\"host\":\"excel\"}")]);
        using var gateway = new AiGatewayClient(handler);
        var result = await OfficeAgentLoop.RunAgentLoopAsync(new AgentRunRequest
        {
            Host = "excel", UserGoal = "tạo pivot và biểu đồ", MaxTurns = 4,
            ContextOptions = new AgentExecutionOptions { Host = "excel", DryRun = true },
        }, (messages, tools) => gateway.ChatAsync(new AiChatRequest
            { Provider = "9router", ApiKey = "fixture-offline", Messages = messages, Tools = tools }));
        Assert.Equal(4, handler.Counts.Count);
        Assert.True(handler.Counts[0] < handler.Counts[1]);
        Assert.False(result.ActionsTaken[0].Result.Success);
        Assert.True(result.ActionsTaken[1].Result.Success);
        Assert.False(result.ActionsTaken[2].Result.Success);
    }
}
