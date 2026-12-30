using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class WebViewBridgeDispatcherTests : IDisposable
{
    [Fact]
    public async Task ConversationBudgetDropsOversizedOlderTurnAndKeepsRecentTranscriptWithImage()
    {
        var handler = new StubHttpHandler((request, body) =>
        {
            Assert.DoesNotContain("OLD_OVERSIZED_TRANSCRIPT", body);
            Assert.Contains("RECENT_TRANSCRIPT", body);
            Assert.Contains("CURRENT_QUESTION", body);
            Assert.Contains("image_url", body);
            using var json = JsonDocument.Parse(body);
            var messages = json.RootElement.GetProperty("messages");
            Assert.Equal("assistant", messages[messages.GetArrayLength() - 2].GetProperty("role").GetString());
            Assert.Equal("RECENT_TRANSCRIPT", messages[messages.GetArrayLength() - 2].GetProperty("content").GetString());
            return new HttpResponseMessage(HttpStatusCode.OK)
            { Content = new StringContent("""{"choices":[{"message":{"content":"OK"}}]}""") };
        });
        using var gateway = new AiGatewayClient(handler);
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), gateway);
        using var response = JsonDocument.Parse(await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "budget-history", action = "ai_chat", payload = new
            {
                provider = "9router", apiKey = "offline-test", prompt = "CURRENT_QUESTION",
                files = new[] { new { mime = "image/png", base64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB" } },
                conversationHistory = new[]
                {
                    new { user = "old question", assistant = "OLD_OVERSIZED_TRANSCRIPT" + new string('á', 35_000) },
                    new { user = "recent question", assistant = "RECENT_TRANSCRIPT" }
                }
            }
        })));
        Assert.True(response.RootElement.GetProperty("ok").GetBoolean(), response.RootElement.ToString());
    }

    [Theory]
    [InlineData("word_edit_table", """{"action":"setRow","rowValues":["| Họ tên | Lớp |","| --- | --- |"]}""")]
    [InlineData("word_insert_after_selection", """{"text":"Vâng, tôi đã chép lại.\nNội dung"}""")]
    [InlineData("word_layout_action", """{"action":"setHeaderFooter","text":"Nội dung\nNếu bạn cần thêm, hãy cho tôi biết."}""")]
    public async Task DirectWordWritesRejectChatFormattingBeforeAccessingOffice(string action, string payload)
    {
        using var args = JsonDocument.Parse(payload);
        using var response = JsonDocument.Parse(await _dispatcher.DispatchJsonAsync(
            JsonSerializer.Serialize(new { id = "word-filter", action, payload = args.RootElement })));
        var data = response.RootElement.GetProperty("data");
        Assert.False(data.GetProperty("success").GetBoolean());
        Assert.Equal("InvalidWordContent", data.GetProperty("errorType").GetString());
    }

    private readonly string _tempDir;
    private readonly AiGatewayClient _gatewayClient;
    private readonly WebViewBridgeDispatcher _dispatcher;

    public WebViewBridgeDispatcherTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "aioffice_bridge_test_" + Guid.NewGuid().ToString("N"));
        _gatewayClient = new AiGatewayClient();
        _dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), _gatewayClient);
    }

    public void Dispose()
    {
        _gatewayClient.Dispose();
        try { if (Directory.Exists(_tempDir)) Directory.Delete(_tempDir, true); } catch { }
    }

    [Fact]
    public async Task DispatchJsonAsync_HandlesConfigSaveLoadAndDocxRender()
    {
        var pingJson = await _dispatcher.DispatchJsonAsync(@"{""id"":""1"",""action"":""ping"",""payload"":{}}");
        using (var pingDoc = JsonDocument.Parse(pingJson))
        {
            Assert.True(pingDoc.RootElement.GetProperty("ok").GetBoolean());
            Assert.Equal("VSTO+WebView2", pingDoc.RootElement.GetProperty("data").GetProperty("runtime").GetString());
        }

        var saveJson = await _dispatcher.DispatchJsonAsync(@"{""id"":""2"",""action"":""save_shared_config"",""payload"":{""provider"":""google"",""apiKey"":""k-999"",""theme"":""light""}}");
        using (var saveDoc = JsonDocument.Parse(saveJson))
        {
            Assert.True(saveDoc.RootElement.GetProperty("ok").GetBoolean());
            Assert.Equal("light", saveDoc.RootElement.GetProperty("data").GetProperty("theme").GetString());
        }

        var docxJson = await _dispatcher.DispatchJsonAsync(@"{""id"":""3"",""action"":""render_docx"",""payload"":{""text"":""ĐƠN XIN PHÉP\nKính gửi: Giám đốc""}}");
        using (var docxDoc = JsonDocument.Parse(docxJson))
        {
            Assert.True(docxDoc.RootElement.GetProperty("ok").GetBoolean());
            var b64 = docxDoc.RootElement.GetProperty("data").GetProperty("base64").GetString();
            Assert.False(string.IsNullOrWhiteSpace(b64));
            Assert.StartsWith("UEsDB", b64); // Valid ZIP/OpenXML header
        }
    }

    [Fact]
    public async Task DispatchJsonAsync_UnknownAction_ReturnsStructuredErrorEnvelope()
    {
        var respJson = await _dispatcher.DispatchJsonAsync(@"{""id"":""err1"",""action"":""non_existent_action"",""payload"":{}}");
        using var doc = JsonDocument.Parse(respJson);
        Assert.False(doc.RootElement.GetProperty("ok").GetBoolean());
        Assert.Equal(500, doc.RootElement.GetProperty("statusCode").GetInt32());
        Assert.Contains("non_existent_action", doc.RootElement.GetProperty("error").GetString());
    }

    [Theory]
    [InlineData("Trích xuất hướng dẫn điền vào Word từ tài liệu đang mở", "read", false)]
    [InlineData("Đọc mục \"Chèn vào Word\" trong tài liệu", "read", true)]
    [InlineData("Kiểm tra bảng có cần xóa hàng không", "read", false)]
    [InlineData("Đọc hướng dẫn chèn ảnh và định dạng bảng trong Word", "read", false)]
    [InlineData("Đọc nội dung, rồi viết tóm tắt", "draft", false)]
    [InlineData("Soạn hướng dẫn điền vào Word", "draft", true)]
    [InlineData("Soạn giáo án", "draft", false)]
    [InlineData("Soạn báo cáo dựa trên số liệu trong Excel", "draft", false)]
    [InlineData("Tạo bản nháp báo cáo", "draft", true)]
    [InlineData("Tổng hợp số liệu các sheet", "read", false)]
    [InlineData("Tổng hợp số liệu vào sheet Tổng", "write", false)]
    [InlineData("Soạn báo cáo, rồi chèn vào Word", "write", false)]
    [InlineData("Chèn vào Word cho tôi", "write", true)]
    [InlineData("Lấy thông tin trong ảnh điền vào file này cho tôi", "write", false)]
    [InlineData("Đọc, sau đó chèn vào Word", "write", false)]
    [InlineData("Tự động điền công thức", "write", false)]
    [InlineData("chuyển text chèn vào word cho tôi", "write", false)]
    [InlineData("đọc ảnh đưa vào word", "write", true)]
    [InlineData("nhập bảng này vào file đang mở", "write", false)]
    [InlineData("chỉ trích xuất", "read", true)]
    public async Task OfficeChatUsesTheNativeIntentToSelectItsPrompt(string goal, string intent, bool google)
    {
        using var gateway = new AiGatewayClient(new StubHttpHandler((request, body) =>
        {
            using var json = JsonDocument.Parse(body);
            var root = json.RootElement;
            Assert.False(root.TryGetProperty("tools", out _));
            var system = google
                ? root.GetProperty("systemInstruction").GetProperty("parts")[0].GetProperty("text").GetString()
                : root.GetProperty("messages")[0].GetProperty("content").GetString();
            Assert.DoesNotContain("client prompt", system);
            Assert.DoesNotContain("đề nghị xóa", system);
            if (intent == "write")
            {
                Assert.Contains("một JSON hợp lệ", system);
                Assert.DoesNotContain("Markdown trong chat", system);
            }
            else
            {
                Assert.Contains(intent == "read" ? "hỏi đáp và đọc" : "soạn nháp", system);
                Assert.DoesNotContain("một JSON hợp lệ", system);
            }
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(google
                    ? """{"candidates":[{"content":{"parts":[{"text":"OK"}]}}]}"""
                    : """{"choices":[{"message":{"content":"OK"}}]}""")
            };
        }));
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), gateway);
        using var response = JsonDocument.Parse(await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "chat-mode", action = "ai_chat",
            payload = new
            {
                provider = google ? "google" : "9router", apiKey = "offline-test", chatGoal = goal,
                prompt = "Dữ liệu đề nghị xóa từ tài liệu.\n" + goal, systemInstruction = "client prompt",
                messages = new[] { new { role = "system", content = "client prompt" } },
                conversationHistory = Array.Empty<object>()
            }
        })));
        Assert.True(response.RootElement.GetProperty("ok").GetBoolean(), response.RootElement.ToString());
        Assert.Equal(intent, response.RootElement.GetProperty("data").GetProperty("officeIntent").GetString());
    }

    [Theory]
    [InlineData(true, false)]
    [InlineData(false, false)]
    [InlineData(false, true)]
    public async Task ConversationWindowKeepsWholeTurnsAndBindsNewImageToNewQuestion(bool google, bool largePrompt)
    {
        const string image = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB";
        var oldest = new string('ệ', 3_000);
        var newest = new string('ế', 19_000);
        var prompt = largePrompt ? new string('đ', 22_000) : "Ảnh mới này";
        using var gateway = new AiGatewayClient(new StubHttpHandler((_, body) =>
        {
            using var parsed = JsonDocument.Parse(body);
            var messages = parsed.RootElement.GetProperty(google ? "contents" : "messages");
            var offset = google ? 0 : 1;
            Assert.Equal(offset + (largePrompt ? 1 : 3), messages.GetArrayLength());
            if (!largePrompt)
            {
                Assert.Equal("Câu mới hơn", ReadText(messages[offset]));
                Assert.Equal(newest, ReadText(messages[offset + 1]));
                var historicalUser = messages[offset];
                if (google) Assert.Equal(1, historicalUser.GetProperty("parts").GetArrayLength());
                else Assert.Equal(JsonValueKind.String, historicalUser.GetProperty("content").ValueKind);
            }
            var latest = messages[messages.GetArrayLength() - 1];
            if (google)
            {
                var parts = latest.GetProperty("parts");
                Assert.Equal(prompt, parts[0].GetProperty("text").GetString());
                Assert.Equal(image, parts[1].GetProperty("inline_data").GetProperty("data").GetString());
            }
            else
            {
                var parts = latest.GetProperty("content");
                Assert.Equal(prompt, parts[0].GetProperty("text").GetString());
                Assert.Equal("data:image/png;base64," + image, parts[1].GetProperty("image_url").GetProperty("url").GetString());
            }
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(google
                    ? @"{""candidates"":[{""content"":{""parts"":[{""text"":""OK""}]}}]}"
                    : @"{""choices"":[{""message"":{""content"":""OK""}}]}")
            };
        }));
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), gateway);
        using var response = JsonDocument.Parse(await bridge.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "window", action = "ai_chat",
            payload = new
            {
                provider = google ? "google" : "9router", apiKey = "offline-test", prompt,
                files = new[] { new { name = "new.png", mime = "image/png", base64 = image } },
                conversationHistory = new[] { new { user = "Câu cũ", assistant = oldest }, new { user = "Câu mới hơn", assistant = newest } }
            }
        })));
        Assert.True(response.RootElement.GetProperty("ok").GetBoolean(), response.RootElement.ToString());

        string? ReadText(JsonElement message) => google
            ? message.GetProperty("parts")[0].GetProperty("text").GetString()
            : message.GetProperty("content").GetString();
    }

    [Fact]
    public async Task AgentSuppliesTextFromAttachedPdfAlongsideTheOriginalFile()
    {
        var builder = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
        var font = builder.AddStandard14Font(UglyToad.PdfPig.Fonts.Standard14Fonts.Standard14Font.Helvetica);
        builder.AddPage(UglyToad.PdfPig.Content.PageSize.A4)
            .AddText("Exam sample heading", 12, new UglyToad.PdfPig.Core.PdfPoint(40, 750), font);
        string? requestBody = null;
        using var client = new AiGatewayClient(new StubHttpHandler((_, body) =>
        {
            requestBody = body;
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent("""{"choices":[{"message":{"role":"assistant","content":"Exam sample heading"}}]}""")
            };
        }));
        using var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), client);
        var response = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "pdf-read",
            action = "run_agent_loop",
            payload = new
            {
                userGoal = "Đọc file này", host = "word", provider = "9router", apiKey = "test",
                files = new[] { new { mime = "application/pdf", base64 = Convert.ToBase64String(builder.Build()) } }
            }
        }));
        using var result = JsonDocument.Parse(response);
        Assert.True(result.RootElement.GetProperty("ok").GetBoolean(), response);
        Assert.Contains("Exam sample heading", requestBody);
        Assert.Contains("data:application/pdf;base64,", requestBody);
    }

    [Fact]
    public async Task DispatchJsonAsync_RunAgentLoop_ForwardsMimeAliasAttachment_To9RouterImageUrl()
    {
        string? capturedBody = null;
        using var stubClient = new AiGatewayClient(new StubHttpHandler((req, body) =>
        {
            capturedBody = body;
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(
                    @"{""choices"":[{""message"":{""role"":""assistant"",""content"":""Đã đọc thông tin từ ảnh.""}}]}",
                    Encoding.UTF8,
                    "application/json")
            };
        }));
        var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), stubClient);

        var requestJson = @"{
            ""id"": ""agent-img-1"",
            ""action"": ""run_agent_loop"",
            ""payload"": {
                ""userGoal"": ""điền thông tin từ ảnh vào file cho tôi"",
                ""host"": ""word"",
                ""provider"": ""9router"",
                ""apiKey"": ""router-key"",
                ""model"": ""cx/gpt-5.4"",
                ""enableDualAgentAudit"": false,
                ""files"": [
                    {
                        ""name"": ""image.png"",
                        ""mime"": ""image/jpeg"",
                        ""base64"": ""data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD=""
                    }
                ]
            }
        }";

        var respJson = await dispatcher.DispatchJsonAsync(requestJson);
        using var respDoc = JsonDocument.Parse(respJson);
        Assert.True(respDoc.RootElement.GetProperty("ok").GetBoolean());
        Assert.Contains("Đã đọc thông tin từ ảnh", respDoc.RootElement.GetProperty("data").GetProperty("finalMessage").GetString());

        Assert.False(string.IsNullOrWhiteSpace(capturedBody));
        using var sentDoc = JsonDocument.Parse(capturedBody!);
        var messages = sentDoc.RootElement.GetProperty("messages");
        JsonElement? userContent = null;
        foreach (var m in messages.EnumerateArray())
        {
            if (m.GetProperty("role").GetString() == "user")
            {
                userContent = m.GetProperty("content");
                break;
            }
        }
        Assert.True(userContent.HasValue);
        Assert.Equal(JsonValueKind.Array, userContent!.Value.ValueKind);

        var foundImageUrl = false;
        foreach (var part in userContent.Value.EnumerateArray())
        {
            if (part.TryGetProperty("type", out var typeEl) && typeEl.GetString() == "image_url")
            {
                var url = part.GetProperty("image_url").GetProperty("url").GetString();
                Assert.Equal("data:image/jpeg;base64,/9j/4AAQSkZJRgABAQAAAQABAAD=", url);
                foundImageUrl = true;
            }
        }
        Assert.True(foundImageUrl, "Expected multimodal 9router payload to include image_url attachment.");
    }

    [Fact]
    public async Task DispatchJsonAsync_RunAgentLoop_ForwardsMimeAliasAttachment_ToGoogleInlineData()
    {
        string? capturedBody = null;
        using var stubClient = new AiGatewayClient(new StubHttpHandler((req, body) =>
        {
            capturedBody = body;
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(
                    @"{""candidates"":[{""content"":{""parts"":[{""text"":""Đã đọc ảnh Google.""}]}}]}",
                    Encoding.UTF8,
                    "application/json")
            };
        }));
        var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), stubClient);

        var requestJson = @"{
            ""id"": ""agent-img-2"",
            ""action"": ""run_agent_loop"",
            ""payload"": {
                ""userGoal"": ""trích xuất thông tin từ ảnh"",
                ""host"": ""word"",
                ""provider"": ""google"",
                ""apiKey"": ""google-key"",
                ""model"": ""gemini-2.5-flash"",
                ""enableDualAgentAudit"": false,
                ""files"": [
                    {
                        ""name"": ""image.png"",
                        ""mime"": ""image/png"",
                        ""base64"": ""iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB""
                    }
                ]
            }
        }";

        var respJson = await dispatcher.DispatchJsonAsync(requestJson);
        using var respDoc = JsonDocument.Parse(respJson);
        Assert.True(respDoc.RootElement.GetProperty("ok").GetBoolean());
        Assert.Contains("Đã đọc ảnh Google", respDoc.RootElement.GetProperty("data").GetProperty("finalMessage").GetString());

        Assert.False(string.IsNullOrWhiteSpace(capturedBody));
        using var sentDoc = JsonDocument.Parse(capturedBody!);
        var contents = sentDoc.RootElement.GetProperty("contents");
        var firstParts = contents[0].GetProperty("parts");
        var foundInlineData = false;
        foreach (var part in firstParts.EnumerateArray())
        {
            if (part.TryGetProperty("inline_data", out var inlineEl))
            {
                Assert.Equal("image/png", inlineEl.GetProperty("mime_type").GetString());
                Assert.Equal("iVBORw0KGgoAAAANSUhEUgAAAAEAAAAB", inlineEl.GetProperty("data").GetString());
                foundInlineData = true;
            }
        }
        Assert.True(foundInlineData, "Expected multimodal Google payload to include inline_data attachment.");
    }

    [Fact]
    public void OfficeDocumentIdentity_DistinguishesSameNameAcrossFolders_AndHandlesUrlsAndUnsaved()
    {
        var docA = OfficeDocumentIdentity.CreateSaved("Word", "Report.docx", @"C:\FolderA\Report.docx");
        var docASlash = OfficeDocumentIdentity.CreateSaved("Word", "Report.docx", @"c:/FolderA/Report.docx ");
        var docB = OfficeDocumentIdentity.CreateSaved("Word", "Report.docx", @"C:\FolderB\Report.docx");

        Assert.True(docA.IsSaved);
        Assert.StartsWith("word:path:", docA.DocumentKey);
        Assert.Equal(docA.DocumentKey, docASlash.DocumentKey);
        Assert.NotEqual(docA.DocumentKey, docB.DocumentKey);

        var cloudExcel = OfficeDocumentIdentity.CreateSaved("Excel", "Budget.xlsx", "https://contoso.sharepoint.com/sites/fin/Budget.xlsx");
        Assert.True(cloudExcel.IsSaved);
        Assert.StartsWith("excel:path:", cloudExcel.DocumentKey);

        var unsaved = OfficeDocumentIdentity.CreateUnsaved("Word", "Document1", "Document1", 0x1234ABCD);
        Assert.False(unsaved.IsSaved);
        Assert.Equal("word:unsaved:1234ABCD", unsaved.DocumentKey);

        var empty = OfficeDocumentIdentity.Empty("Excel");
        Assert.Equal("Excel", empty.Host);
        Assert.Equal(string.Empty, empty.DocumentKey);
        Assert.Equal(string.Empty, empty.Name);
        Assert.Equal(string.Empty, empty.FullName);
        Assert.False(empty.IsSaved);
    }

    [Fact]
    public async Task DispatchJsonAsync_DocumentIdentityAndSettings_IsolatesAcrossDocuments()
    {
        var doc1 = OfficeDocumentIdentity.CreateSaved("Word", "Plan.docx", @"C:\Work\A\Plan.docx");
        var doc2 = OfficeDocumentIdentity.CreateSaved("Word", "Plan.docx", @"C:\Work\B\Plan.docx");
        var unsavedDoc = OfficeDocumentIdentity.CreateUnsaved("Word", "Document1", "Document1", 0xABCDEF01);

        var host = new FakeMultiDocHostContext("Word", doc1);
        using var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), _gatewayClient, host);

        // 1. Verify active identity on doc1
        using (var idDoc = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(@"{""id"":""id-1"",""action"":""get_document_identity"",""payload"":{}}")))
        {
            Assert.True(idDoc.RootElement.GetProperty("ok").GetBoolean());
            var data = idDoc.RootElement.GetProperty("data");
            Assert.Equal("Word", data.GetProperty("host").GetString());
            Assert.Equal(doc1.DocumentKey, data.GetProperty("documentKey").GetString());
            Assert.Equal("Plan.docx", data.GetProperty("name").GetString());
            Assert.True(data.GetProperty("isSaved").GetBoolean());
        }

        // 2. Write setting on doc1 and verify doc_settings_get returns value + doc1.DocumentKey
        var set1Json = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "set-1",
            action = "doc_settings_set",
            payload = new { key = "fixture_document_preference", value = "[{\"id\":\"c1\"}]", documentKey = doc1.DocumentKey }
        }));
        using (var set1 = JsonDocument.Parse(set1Json))
        {
            Assert.True(set1.RootElement.GetProperty("ok").GetBoolean());
            Assert.True(set1.RootElement.GetProperty("data").GetProperty("success").GetBoolean());
            Assert.Equal(doc1.DocumentKey, set1.RootElement.GetProperty("data").GetProperty("documentKey").GetString());
        }

        // 3. Switch to doc2 (same filename, different folder): history must be isolated
        host.SwitchActiveDocument(doc2);
        using (var get2 = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(@"{""id"":""get-2"",""action"":""doc_settings_get"",""payload"":{""key"":""fixture_document_preference""}}")))
        {
            Assert.True(get2.RootElement.GetProperty("ok").GetBoolean());
            var data = get2.RootElement.GetProperty("data");
            Assert.Equal(doc2.DocumentKey, data.GetProperty("documentKey").GetString());
            Assert.Equal(JsonValueKind.Null, data.GetProperty("value").ValueKind);
        }

        // 4. Write setting on unsavedDoc and verify isolation from doc1 & doc2
        host.SwitchActiveDocument(unsavedDoc);
        await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "set-unsaved",
            action = "doc_settings_set",
            payload = new { key = "fixture_document_preference", value = "[{\"id\":\"unsaved-c1\"}]", documentKey = unsavedDoc.DocumentKey }
        }));

        using (var getUnsaved = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(@"{""id"":""get-unsaved"",""action"":""doc_settings_get"",""payload"":{""key"":""fixture_document_preference""}}")))
        {
            var data = getUnsaved.RootElement.GetProperty("data");
            Assert.Equal(unsavedDoc.DocumentKey, data.GetProperty("documentKey").GetString());
            Assert.Equal("[{\"id\":\"unsaved-c1\"}]", data.GetProperty("value").GetString());
        }

        // 5. Switch back to doc1 and confirm doc1's setting remained intact
        host.SwitchActiveDocument(doc1);
        using (var get1 = JsonDocument.Parse(await dispatcher.DispatchJsonAsync(@"{""id"":""get-1"",""action"":""doc_settings_get"",""payload"":{""key"":""fixture_document_preference""}}")))
        {
            var data = get1.RootElement.GetProperty("data");
            Assert.Equal(doc1.DocumentKey, data.GetProperty("documentKey").GetString());
            Assert.Equal("[{\"id\":\"c1\"}]", data.GetProperty("value").GetString());
        }
    }

    [Fact]
    public async Task DispatchJsonAsync_DocSettingsSetAndRemove_BlockedOnDocumentKeyMismatch()
    {
        var docA = OfficeDocumentIdentity.CreateSaved("Excel", "A.xlsx", @"C:\Books\A.xlsx");
        var docB = OfficeDocumentIdentity.CreateSaved("Excel", "B.xlsx", @"C:\Books\B.xlsx");

        var host = new FakeMultiDocHostContext("Excel", docB);
        await host.SetDocumentSettingAsync("fixture_document_preference", "docB-original");

        using var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), _gatewayClient, host);

        // Stale docA attempts to overwrite while docB is active
        var staleSetJson = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "stale-set",
            action = "doc_settings_set",
            payload = new { key = "fixture_document_preference", value = "docA-hijack", documentKey = docA.DocumentKey }
        }));
        using (var staleSetDoc = JsonDocument.Parse(staleSetJson))
        {
            Assert.True(staleSetDoc.RootElement.GetProperty("ok").GetBoolean());
            var data = staleSetDoc.RootElement.GetProperty("data");
            Assert.False(data.GetProperty("success").GetBoolean());
            Assert.True(data.GetProperty("mismatch").GetBoolean());
            Assert.Equal(docB.DocumentKey, data.GetProperty("documentKey").GetString());
        }

        // Stale docA attempts to remove while docB is active
        var staleRemoveJson = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "stale-remove",
            action = "doc_settings_remove",
            payload = new { key = "fixture_document_preference", documentKey = docA.DocumentKey }
        }));
        using (var staleRemoveDoc = JsonDocument.Parse(staleRemoveJson))
        {
            Assert.True(staleRemoveDoc.RootElement.GetProperty("ok").GetBoolean());
            var data = staleRemoveDoc.RootElement.GetProperty("data");
            Assert.False(data.GetProperty("success").GetBoolean());
            Assert.True(data.GetProperty("mismatch").GetBoolean());
            Assert.Equal(docB.DocumentKey, data.GetProperty("documentKey").GetString());
        }

        // Verify docB's setting was untouched
        Assert.Equal("docB-original", await host.GetDocumentSettingAsync("fixture_document_preference"));

        // Matching docB key succeeds for remove
        var validRemoveJson = await dispatcher.DispatchJsonAsync(JsonSerializer.Serialize(new
        {
            id = "valid-remove",
            action = "doc_settings_remove",
            payload = new { key = "fixture_document_preference", documentKey = docB.DocumentKey }
        }));
        using (var validRemoveDoc = JsonDocument.Parse(validRemoveJson))
        {
            Assert.True(validRemoveDoc.RootElement.GetProperty("ok").GetBoolean());
            var data = validRemoveDoc.RootElement.GetProperty("data");
            Assert.True(data.GetProperty("success").GetBoolean());
            Assert.False(data.GetProperty("mismatch").GetBoolean());
            Assert.Equal(docB.DocumentKey, data.GetProperty("documentKey").GetString());
        }
        Assert.Null(await host.GetDocumentSettingAsync("fixture_document_preference"));
    }

    [Fact]
    public async Task DispatchJsonAsync_ConcurrentSettingsCallsAcrossDocumentSwitch_NeverCrossContaminates()
    {
        var doc1 = OfficeDocumentIdentity.CreateSaved("Word", "Doc1.docx", @"C:\Docs\Doc1.docx");
        var doc2 = OfficeDocumentIdentity.CreateSaved("Word", "Doc2.docx", @"C:\Docs\Doc2.docx");
        var host = new FakeMultiDocHostContext("Word", doc1);
        await host.SetDocumentSettingAsync("fixture_document_preference", "doc1-seed");

        using var dispatcher = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), _gatewayClient, host);

        host.SwitchActiveDocument(doc2);
        await host.SetDocumentSettingAsync("fixture_document_preference", "doc2-seed");

        var tasks = new Task[16];
        for (var i = 0; i < tasks.Length; i++)
        {
            var idx = i;
            tasks[i] = Task.Run(async () =>
            {
                var payloadJson = JsonSerializer.Serialize(new
                {
                    id = "conc-" + idx,
                    action = "doc_settings_set",
                    payload = new
                    {
                        key = "fixture_document_preference",
                        value = "stale-doc1-write-" + idx,
                        documentKey = doc1.DocumentKey
                    }
                });
                var respJson = await dispatcher.DispatchJsonAsync(payloadJson);
                using var resp = JsonDocument.Parse(respJson);
                Assert.True(resp.RootElement.GetProperty("ok").GetBoolean());
                var data = resp.RootElement.GetProperty("data");
                Assert.False(data.GetProperty("success").GetBoolean());
                Assert.True(data.GetProperty("mismatch").GetBoolean());
                Assert.Equal(doc2.DocumentKey, data.GetProperty("documentKey").GetString());
            });
        }

        await Task.WhenAll(tasks);
        Assert.Equal("doc2-seed", await host.GetDocumentSettingAsync("fixture_document_preference"));
        host.SwitchActiveDocument(doc1);
        Assert.Equal("doc1-seed", await host.GetDocumentSettingAsync("fixture_document_preference"));
    }

    [Fact]
    public async Task BridgeDoesNotReadOrWriteLegacyChatAndCanRemoveTheOldSetting()
    {
        var host = new FakeMultiDocHostContext("Word",
            OfficeDocumentIdentity.CreateSaved("Word", "Fixture.docx", @"C:\fixtures\Fixture.docx"));
        await host.SetDocumentSettingAsync("gemini_chat_history", "fixture old transcript");
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(_tempDir), _gatewayClient, host);
        using var read = JsonDocument.Parse(await bridge.DispatchJsonAsync("""
            {"id":"read","action":"doc_settings_get","payload":{"key":"gemini_chat_history"}}
            """));
        Assert.Equal(JsonValueKind.Null, read.RootElement.GetProperty("data").GetProperty("value").ValueKind);
        using var write = JsonDocument.Parse(await bridge.DispatchJsonAsync("""
            {"id":"write","action":"doc_settings_set","payload":{"key":"GEMINI_CHAT_HISTORY","value":"fixture new transcript"}}
            """));
        Assert.False(write.RootElement.GetProperty("data").GetProperty("success").GetBoolean());
        Assert.Equal("fixture old transcript", await host.GetDocumentSettingAsync("gemini_chat_history"));
        using var remove = JsonDocument.Parse(await bridge.DispatchJsonAsync("""
            {"id":"remove","action":"doc_settings_remove","payload":{"key":"gemini_chat_history"}}
            """));
        Assert.True(remove.RootElement.GetProperty("data").GetProperty("success").GetBoolean());
        Assert.Null(await host.GetDocumentSettingAsync("gemini_chat_history"));
    }

    private sealed class FakeMultiDocHostContext : IOfficeHostContext
    {
        private readonly Dictionary<string, Dictionary<string, string>> _store = new(StringComparer.Ordinal);
        private OfficeDocumentIdentity _active;

        public FakeMultiDocHostContext(string hostName, OfficeDocumentIdentity initialDocument)
        {
            HostName = hostName;
            _active = initialDocument;
        }

        public string HostName { get; }

        public void SwitchActiveDocument(OfficeDocumentIdentity nextDocument)
        {
            _active = nextDocument;
        }

        public Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default) =>
            Task.FromResult(_active);

        public Task<string> GetSelectedTextAsync(CancellationToken ct = default) => Task.FromResult(string.Empty);
        public Task<string> GetFullDocumentTextAsync(CancellationToken ct = default) => Task.FromResult(string.Empty);
        public Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default) => Task.FromResult(true);

        public Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default)
        {
            if (string.IsNullOrEmpty(_active.DocumentKey) || string.IsNullOrWhiteSpace(key))
            {
                return Task.FromResult<string?>(null);
            }
            if (_store.TryGetValue(_active.DocumentKey, out var bag) && bag.TryGetValue(key, out var val))
            {
                return Task.FromResult<string?>(val);
            }
            return Task.FromResult<string?>(null);
        }

        public Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default)
        {
            if (string.IsNullOrEmpty(_active.DocumentKey) || string.IsNullOrWhiteSpace(key))
            {
                return Task.CompletedTask;
            }
            if (!_store.TryGetValue(_active.DocumentKey, out var bag))
            {
                bag = new Dictionary<string, string>(StringComparer.Ordinal);
                _store[_active.DocumentKey] = bag;
            }
            bag[key] = value ?? string.Empty;
            return Task.CompletedTask;
        }

        public Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default)
        {
            if (!string.IsNullOrEmpty(_active.DocumentKey) && !string.IsNullOrWhiteSpace(key) &&
                _store.TryGetValue(_active.DocumentKey, out var bag))
            {
                bag.Remove(key);
            }
            return Task.CompletedTask;
        }
    }

    private sealed class StubHttpHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, string, HttpResponseMessage> _responder;

        public StubHttpHandler(Func<HttpRequestMessage, string, HttpResponseMessage> responder)
        {
            _responder = responder;
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var body = request.Content != null ? await request.Content.ReadAsStringAsync().ConfigureAwait(false) : string.Empty;
            return _responder(request, body);
        }
    }
}
