using System.Net;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Excel;
using AiOffice.Core.Gateway;
using AiOffice.Core.Word;
using Xunit;

namespace AiOffice.Tests;

public class RequestBudgetAndWriteQualityTests
{
    [Fact]
    public async Task SourcesTakePriorityAndOmissionsNameThePreview()
    {
        var preview = new AiFileAttachment { Name = "preview-page-9.png", MimeType = "image/png", Preview = true, Base64 = new string('P', 6_000_000) };
        var source = new AiFileAttachment { Name = "fixture.pdf · trang 2", MimeType = "image/png", Base64 = new string('S', 6_000_000) };
        using var gateway = new AiGatewayClient(new CaptureHandler(false, body =>
        {
            Assert.Contains("SSSSSSSSSS", body);
            Assert.DoesNotContain("PPPPPPPPPP", body);
            Assert.Contains("preview-page-9.png", body);
        }));
        var result = await gateway.ChatAsync(new AiChatRequest
        {
            Provider = "9router", Model = "fixture", ApiKey = "test",
            Files = new List<AiFileAttachment> { source },
            Messages = new List<AiChatMessage> { new AiChatMessage { Role = "user", Content = "đọc", Attachments = new List<AiFileAttachment> { preview } } }
        });
        Assert.Contains("preview-page-9.png", Assert.Single(result.MediaWarnings!));
    }

    [Theory]
    [InlineData("GREEN", false)]
    [InlineData("red", true)]
    public void ExcelDropdownRespectsTheList(string value, bool expected) =>
        Assert.Equal(expected, ExcelValidationRules.ListAccepts(new[] { "RED", "BLUE" }, value, false));
    [Theory]
    [InlineData("| Họ tên | Lớp |\n| --- | --- |\n| Lan | 3A |", false)]
    [InlineData("Cột A | Cột B\n:--- | ---:", false)]
    [InlineData("|---|", false)]
    [InlineData("<p>Vâng, tôi đã chép nội dung.</p><p>QUYẾT ĐỊNH</p>", false)]
    [InlineData("QUYẾT ĐỊNH\n\nNếu bạn cần bản khác, hãy cho tôi biết.", false)]
    [InlineData("Kính gửi: Hiệu trưởng\n\nTrân trọng.", true)]
    [InlineData("Phạm vi A | B; x = 1\nHọ tên: ...............", true)]
    [InlineData("<table><tr><th>Họ tên</th><th>Lớp</th></tr><tr><td>Lan</td><td>3A</td></tr></table>", true)]
    public void WordRejectsChatWrappersAndRawTablesButAllowsStructuredContent(string text, bool valid) =>
        Assert.Equal(valid, WordWriteContent.IsClean(text));

    [Fact]
    public void WordChecksNestedToolContentAndLeavesTargetsAlone()
    {
        using var invalid = JsonDocument.Parse("""{"action":"setRow","rowValues":["Lan","|---|"]}""");
        using var valid = JsonDocument.Parse("""{"findText":"**tiêu đề cũ**","replaceText":"Tiêu đề mới","filePath":"C:/Data/report.docx"}""");
        Assert.False(WordWriteContent.IsCleanPayload(invalid.RootElement));
        Assert.True(WordWriteContent.IsCleanPayload(valid.RootElement));
    }

    [Fact]
    public void ExcelBlocksNeverWriteAFormulaCell()
    {
        var formula = new bool[,] { { false, true, false, false }, { false, true, false, false }, { true, false, false, true } };
        var hits = new int[3, 4];
        var blocks = ExcelArrayWritePlan.Build(formula);
        Assert.Contains(blocks, block => block.Row == 0 && block.Column == 2 && block.Rows == 2 && block.Columns == 2);
        foreach (var block in blocks)
            for (var r = block.Row; r < block.Row + block.Rows; r++)
                for (var c = block.Column; c < block.Column + block.Columns; c++) hits[r, c]++;
        for (var r = 0; r < 3; r++)
            for (var c = 0; c < 4; c++) Assert.Equal(formula[r, c] ? 0 : 1, hits[r, c]);
        Assert.Empty(ExcelArrayWritePlan.Build(new bool[,] { { true, true } }));
        Assert.True(ExcelArrayWritePlan.MatchesValue("'=literal", "=literal"));
        Assert.False(ExcelArrayWritePlan.MatchesValue("010", 10d));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ExcelRestoresCalculationAndEventsEvenAfterWriteFails(bool manualInitially)
    {
        var state = new ExcelState { ScreenUpdating = true, EnableEvents = true, DisplayAlerts = false,
            Calculation = manualInitially ? 2 : 1 };
        Assert.Throws<InvalidOperationException>(() => ExcelApplicationGuard.Run(state, () =>
        {
            Assert.False(state.ScreenUpdating);
            Assert.False(state.EnableEvents);
            Assert.Equal(2, state.Calculation);
            throw new InvalidOperationException("Excel write failed");
        }, 2, suspendCalculation: true));
        Assert.True(state.ScreenUpdating);
        Assert.True(state.EnableEvents);
        Assert.False(state.DisplayAlerts);
        Assert.Equal(manualInitially ? 2 : 1, state.Calculation);
    }

    [Fact]
    public void ExcelGuardRestoresEvenWhenEnteringManualModeFails()
    {
        var state = new ExcelState { ScreenUpdating = true, EnableEvents = true, DisplayAlerts = true,
            Calculation = 1, ThrowEnteringManual = true };
        var written = false;
        Assert.Throws<InvalidOperationException>(() => ExcelApplicationGuard.Run(state, () => written = true,
            2, suspendCalculation: true));
        Assert.False(written);
        Assert.True(state.ScreenUpdating && state.EnableEvents && state.DisplayAlerts);
        Assert.Equal(1, state.Calculation);
    }

    private sealed class ExcelState : IExcelApplicationState<int>
    {
        public bool ScreenUpdating { get; set; }
        public bool EnableEvents { get; set; }
        public bool DisplayAlerts { get; set; }
        public bool ThrowEnteringManual { get; set; }
        private int _calculation;
        public int Calculation
        {
            get => _calculation;
            set
            {
                _calculation = value;
                if (value == 2 && ThrowEnteringManual) throw new InvalidOperationException("Calculation setter failed after changing state");
            }
        }
    }

    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public async Task WholeRequestBudgetCompactsLargeTableKeepsImageAndToolPairAndHidesUndo(bool google)
    {
        string? wire = null;
        var table = Enumerable.Range(0, 1200).Select(i => new[] { "table-sample", new string('x', 160), i.ToString() });
        var data = JsonSerializer.Serialize(new
        {
            Success = true,
            Details = new { sheetName = "Sheet1", address = "A1:C1200", values = table, snapshot = new { oldValues = "UNDO_PAYLOAD" } }
        });
        using var gateway = new AiGatewayClient(new CaptureHandler(google, bytes => wire = bytes));
        var emptyResponse = await gateway.ChatAsync(new AiChatRequest
        {
            Provider = google ? "google" : "9router", ApiKey = "offline-test",
            Messages = new List<AiChatMessage>
            {
                new() { Role = "system", Content = "system policy" },
                new() { Role = "user", Content = "CURRENT_QUESTION", Attachments = new()
                    { new AiFileAttachment { MimeType = "image/png", Base64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB" } } },
                new() { Role = "assistant", ToolCalls = new()
                    { new AiToolCall { Id = "call_inspect", Function = new AiToolFunctionCall { Name = "inspect_range", Arguments = "{}" } } } },
                new() { Role = "tool", Name = "inspect_range", ToolCallId = "call_inspect", Content = data }
            }
        });
        Assert.Equal("OK", emptyResponse.Text);
        Assert.NotNull(wire);
        Assert.Contains("CURRENT_QUESTION", wire);
        Assert.Contains(google ? "inline_data" : "image_url", wire);
        Assert.Contains(google ? "functionResponse" : "tool_call_id", wire);
        Assert.Contains("table-sample", wire);
        Assert.Contains("ContextTruncated", wire);
        Assert.DoesNotContain("UNDO_PAYLOAD", wire);
        Assert.DoesNotContain("oldValues", wire);
        Assert.InRange(Encoding.UTF8.GetByteCount(wire!), 1, 20_000);
    }

    private sealed class CaptureHandler(bool google, Action<string> inspect) : HttpMessageHandler
    {
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            inspect(await request.Content!.ReadAsStringAsync(ct));
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(google
                    ? """{"candidates":[{"content":{"parts":[{"text":"OK"}]}}]}"""
                    : """{"choices":[{"message":{"content":"OK"}}]}""")
            };
        }
    }
}
