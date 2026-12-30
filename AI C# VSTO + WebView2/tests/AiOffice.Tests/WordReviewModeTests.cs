using System.Diagnostics;
using System.Net;
using System.Net.Http;
using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using Xunit;
using Xunit.Abstractions;

namespace AiOffice.Tests;

public sealed class WordReviewModeTests(ITestOutputHelper output)
{
    private static WordReviewBlock Block(int id, string text) => new() { Id = id, Paragraph = text,
        Length = text.Length, Location = "Đoạn " + id };

    [Fact]
    public void QuickReviewFindsVietnameseTyposAndKeepsStructuredFragmentsUntouched()
    {
        var block = Block(1, "báo cáo  tổng tổng kết ,đã duyệt!! (thiếu. https://example.test/a!! kỹ thuật@vídụ.test 1.234 QD-2026 {{Mau  thu}}.");
        var results = WordReviewPlan.Scan(new() { Blocks = [block] }, new(), CancellationToken.None);
        Assert.Contains(results, i => i.Kind == "case" && i.Replacement == "B");
        Assert.Contains(results, i => i.Kind == "spacing" && i.Replacement == "");
        Assert.Contains(results, i => i.Kind == "repetition");
        Assert.Contains(results, i => i.Kind == "punctuation");
        Assert.Contains(results, i => i.Kind == "brackets" && !i.CanApply);
        Assert.All(results.Where(i => i.CanApply), issue =>
        {
            Assert.True(issue.Start < block.Paragraph.IndexOf("https://", StringComparison.Ordinal));
            Assert.Equal(issue.Original, block.Paragraph.Substring(issue.Start, issue.Original.Length));
        });
    }

    [Theory]
    [InlineData(1)]
    [InlineData(10)]
    [InlineData(50)]
    [InlineData(100)]
    public void LocalScanFindsSeededErrorsAcrossSyntheticPageGroups(int pages)
    {
        var blocks = Enumerable.Range(0, pages * 16).Select(i => Block(i + 1, "Văn bản tổng hợp kết quả, dữ liệu mục " + i + ".")).ToList();
        var seeded = Enumerable.Range(0, pages).Select(i => 16 * i).ToArray();
        foreach (var index in seeded) blocks[index] = Block(index + 1, "Nội dung  thử nghiệm.");
        var timer = Stopwatch.StartNew();
        var issues = WordReviewPlan.Scan(new() { Blocks = blocks }, new(), CancellationToken.None);
        Assert.Equal(seeded, issues.Select(i => i.Block.Id - 1));
        Assert.All(issues, issue => Assert.Equal(" ", issue.Original));
        output.WriteLine($"page groups={pages}; detected={issues.Count}/{seeded.Length}; false positives=0; ms={timer.ElapsedMilliseconds}; AI=0");
    }

    [Fact]
    public void DeepReviewFindsRemoteConflictsWithoutConstructingReplacements()
    {
        var repeated = "Bộ phận thử nghiệm cần xác nhận đầy đủ nội dung trước khi ký văn bản giả lập.";
        var blocks = new[] { "Điều 1. Danh mục", "1. Nội dung kiểm tra.", "Ngày bàn giao: 02/02/2026", "Số lượng: 10 bộ", repeated,
            "Kinh phí: 1.000 đồng (Bằng chữ: Hai nghìn đồng)", "Ngày bàn giao: ngày 03 tháng 02 năm 2026",
            "Tên đơn vị: Phòng Thử Một", "Tên đơn vị: Phòng Thử Hai", repeated, "Xem khoản 3 Điều 1." }
            .Select((text, index) => Block(index + 1, text)).ToList();
        var left = Block(12, "Số lượng"); left.TableRow = "table1-row1"; left.TableColumn = 1;
        var right = Block(13, "12 bộ"); right.TableRow = "table1-row1"; right.TableColumn = 2;
        blocks.AddRange([left, right]);
        var issues = WordReviewPlan.Scan(new() { Blocks = blocks }, new() { Mode = "deep" }, CancellationToken.None);
        foreach (var kind in new[] { "money", "date", "number", "term", "duplicate", "reference" })
            Assert.Contains(issues, issue => issue.Kind == kind && !issue.CanApply);
        Assert.Contains(issues, issue => issue.Block.Id == 13 && issue.Kind == "number");
        Assert.True(WordReviewPlan.TryReadMoneyWords("Một nghìn không trăm lẻ năm đồng chẵn", out var amount));
        Assert.Equal(1005, amount);
    }

    [Fact]
    public void AiDecoderRejectsBadJsonAmbiguousAndMaterialChangesAndNarrowsRange()
    {
        var block = Block(1, "Chi phí 100 đồng. Đây là văn bẳn dự thảo. Mơ hồ Mơ hồ.");
        var payload = """
            [{"blockId":1,"original":"100 đồng","replacement":"900 đồng","kind":"style","reason":"sai số"},
             {"blockId":1,"original":"Mơ hồ","replacement":"Mô tả","kind":"style","reason":"không rõ vị trí"},
             {"blockId":2,"original":"văn bẳn","replacement":"văn bản","kind":"spelling","reason":"Dấu thanh"},
             {"blockId":1,"original":"văn bẳn","replacement":"văn bản","kind":"spelling","reason":"Dấu thanh"}]
            """;
        var issue = Assert.Single(WordReviewPlan.DecodeAi(payload, [block]));
        Assert.Equal("ẳ", issue.Original);
        Assert.Equal("ả", issue.Replacement);
        Assert.Equal(block.Text.IndexOf('ẳ'), issue.Start);
        Assert.ThrowsAny<JsonException>(() => WordReviewPlan.DecodeAi("unparseable", [block]).ToArray());
    }

    [Fact]
    public async Task BridgeQuickHasZeroAiAndSmartUsesScopesUsageAndCache()
    {
        var configRoot = Directory.CreateTempSubdirectory();
        try
        {
            var config = new SharedConfigService(configRoot.FullName);
            config.Save(new SharedConfigPatch { Provider = "9router", ApiKey = "synthetic", RouterBaseUrl = "http://127.0.0.1:20128/v1" });
            var host = new ReviewHost();
            using var gatewayHandler = new ReviewGateway();
            using var gateway = new AiGatewayClient(gatewayHandler);
            using var bridge = new WebViewBridgeDispatcher(config, gateway, wordAdapter: host);
            const string pane = "word-review-pane";
            async Task<JsonElement> Call(string action, object payload, string owner = pane, bool valid = true, bool approve = true)
            {
                Task? confirmation = null;
                var request = JsonSerializer.Serialize(new { id = Guid.NewGuid().ToString("N"), action, payload });
                var raw = await bridge.DispatchPaneJsonAsync(request, owner, evt =>
                {
                    if (evt.Event != "office_write_confirm_request") return;
                    var id = JsonSerializer.SerializeToElement(evt.Data).GetProperty("id").GetString();
                    confirmation = bridge.DispatchPaneJsonAsync(JsonSerializer.Serialize(new { id = "response", action = "resolve_agent_confirmation",
                        payload = new { id, runId = evt.RunId, approved = approve } }), owner, _ => { });
                });
                if (confirmation != null) await confirmation;
                using var json = JsonDocument.Parse(raw);
                Assert.Equal(valid, json.RootElement.GetProperty("ok").GetBoolean());
                return valid ? json.RootElement.GetProperty("data").Clone() : json.RootElement.GetProperty("error").Clone();
            }
            var quick = await Call("word_review_scan", new { scope = "selection", mode = "quick" });
            Assert.Equal(0, quick.GetProperty("requests").GetInt32());
            Assert.Equal(0, gatewayHandler.Calls);
            Assert.Equal("selection", host.LastScope);
            var declined = await Call("word_review_scan", new { scope = "selection", mode = "smart" }, approve: false);
            Assert.True(declined.GetProperty("cancelled").GetBoolean());
            Assert.Equal(0, gatewayHandler.Calls);
            var smart = await Call("word_review_scan", new { scope = "selection", mode = "smart" });
            Assert.Equal(72, smart.GetProperty("inputTokens").GetInt32());
            Assert.Equal(35, smart.GetProperty("outputTokens").GetInt32());
            var review = smart.GetProperty("page");
            var reviewId = review.GetProperty("reviewId").GetString();
            var issue = review.GetProperty("items").EnumerateArray().Single(i => i.GetProperty("kind").GetString() == "spelling");
            var issueId = issue.GetProperty("id").GetString();
            await Call("word_review_go", new { reviewId, issueId }, owner: "another-pane", valid: false);
            var result = await Call("word_review_apply", new { reviewId, issueId });
            Assert.True(result.GetProperty("result").GetProperty("success").GetBoolean());
            await Call("word_review_apply", new { reviewId, issueId }, valid: false);
            Assert.Equal(1, host.Writes);
            var cached = await Call("word_review_scan", new { scope = "selection", mode = "smart" });
            Assert.Equal(1, cached.GetProperty("reused").GetInt32());
            Assert.Equal(1, gatewayHandler.Calls);
            using var wire = JsonDocument.Parse(gatewayHandler.Body);
            Assert.False(wire.RootElement.TryGetProperty("tools", out _));
            Assert.Contains("Văn bẳn", wire.RootElement.GetProperty("messages").EnumerateArray().Last().GetProperty("content").GetString());
            Assert.DoesNotContain("documentKey", gatewayHandler.Body);

            gatewayHandler.Dropped = true;
            host.Text = "báo cáo  thử nghiệm khác đang chờ kiểm tra.";
            var disconnected = await Call("word_review_scan", new { scope = "selection", mode = "smart" });
            Assert.Equal(2, gatewayHandler.Calls);
            Assert.Equal(1, disconnected.GetProperty("errors").GetInt32());
            Assert.Contains("AI không khả dụng", disconnected.GetProperty("providerWarning").GetString());
            Assert.True(disconnected.GetProperty("page").GetProperty("total").GetInt32() >= 2);
            Assert.Equal(1, host.Writes);
            gatewayHandler.Dropped = false;
            var recovered = await Call("word_review_scan", new { scope = "selection", mode = "smart" });
            Assert.Equal(0, recovered.GetProperty("errors").GetInt32());
        }
        finally { configRoot.Delete(true); }
    }

    private sealed class ReviewHost : WordMailMergeEngineTests.StubMailMergeWordHost, IWordReviewHost
    {
        public string LastScope { get; private set; } = "";
        public int Writes { get; private set; }
        public string Text { get; set; } = "Văn bẳn thử nghiệm đang được kiểm tra.";
        public Task<WordReviewSnapshot> CaptureWordReviewAsync(WordReviewOptions options, CancellationToken ct)
        {
            LastScope = options.Scope;
            return Task.FromResult(new WordReviewSnapshot { Key = "synthetic", Blocks = [Block(1, Text)] });
        }
        public Task NavigateWordReviewAsync(string documentKey, WordReviewIssue issue, CancellationToken ct) => Task.CompletedTask;
        public async Task<HostActionResult> ApplyWordReviewAsync(string key, IReadOnlyList<WordReviewIssue> issues, bool commentOnly,
            bool addComment, Func<AgentConfirmationRequest, Task<bool>> confirm, CancellationToken ct)
        {
            if (!await confirm(new AgentConfirmationRequest { Title = "Thử xác nhận" })) return new() { Cancelled = true };
            Writes++;
            return new() { Success = true };
        }
    }

    private sealed class ReviewGateway : HttpMessageHandler
    {
        public int Calls { get; private set; }
        public bool Dropped { get; set; }
        public string Body { get; private set; } = "";
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Calls++;
            if (Dropped) throw new HttpRequestException("Synthetic connection drop");
            Body = await request.Content!.ReadAsStringAsync(ct);
            const string content = """[{"blockId":1,"original":"bẳn","replacement":"bản","reason":"Dấu thanh","kind":"spelling"}]""";
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(JsonSerializer.Serialize(new {
                choices = new[] { new { message = new { content } } }, usage = new { prompt_tokens = 72, completion_tokens = 35 } })) };
        }
    }
}
