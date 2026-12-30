using System;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using Xunit;

namespace AiOffice.Tests;

public class AiGatewayClientTests
{
    [Fact]
    public async Task DirectGeminiPreservesNativeToolPartsAndGroupsResponses()
    {
        var firstBody = """
            {"candidates":[{"content":{"parts":[
              {"functionCall":{"id":"native-a","name":"scan_workspace","args":{"host":"excel"}},"thoughtSignature":"signed-first"},
              {"functionCall":{"id":"native-b","name":"inspect_range","args":{"targetAddress":"A1"}}}
            ]}}]}
            """;
        var payloads = new List<JsonElement>();
        var handler = new StubHttpMessageHandler((request, body) =>
        {
            Assert.Contains("gemini-3-flash-preview:generateContent", request.RequestUri!.AbsoluteUri);
            using var json = JsonDocument.Parse(body!);
            payloads.Add(json.RootElement.Clone());
            return new HttpResponseMessage(HttpStatusCode.OK) { Content = new StringContent(firstBody) };
        });
        using var client = new AiGatewayClient(handler);
        var request = new AiChatRequest { Provider = "google", Model = "gemini-3-flash-preview", ApiKey = "fixture",
            Messages = new List<AiChatMessage> { new AiChatMessage { Role = "user", Content = "Đọc bảng" } } };
        var first = await client.ChatAsync(request);
        request.Messages.Add(new AiChatMessage { Role = "assistant", ToolCalls = first.ToolCalls });
        foreach (var call in first.ToolCalls)
            request.Messages.Add(new AiChatMessage { Role = "tool", ToolCallId = call.Id, Content = """{"Success":true}""" });
        var second = await client.ChatAsync(request);
        Assert.Equal("gemini-3-flash-preview", second.Model);
        Assert.Empty(first.ToolCalls.Select(call => call.Id).Intersect(second.ToolCalls.Select(call => call.Id)));
        var messages = payloads[1].GetProperty("contents");
        Assert.Equal(3, messages.GetArrayLength());
        var native = messages[1].GetProperty("parts")[0];
        Assert.Equal("signed-first", native.GetProperty("thoughtSignature").GetString());
        Assert.Equal("native-a", native.GetProperty("functionCall").GetProperty("id").GetString());
        Assert.Equal(2, messages[2].GetProperty("parts").GetArrayLength());
        Assert.Equal("native-b", messages[2].GetProperty("parts")[1].GetProperty("functionResponse").GetProperty("id").GetString());
    }
    private sealed class StubHttpMessageHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, string?, HttpResponseMessage> _responder;

        public HttpRequestMessage? LastRequest { get; private set; }
        public string? LastBody { get; private set; }

        public StubHttpMessageHandler(Func<HttpRequestMessage, string?, HttpResponseMessage> responder)
        {
            _responder = responder;
        }

        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            LastRequest = request;
            LastBody = request.Content != null ? await request.Content.ReadAsStringAsync(cancellationToken) : null;
            return _responder(request, LastBody);
        }
    }

    [Fact]
    public async Task ChatAsync_GoogleProvider_SendsExpectedHeadersPayloadAndExtractsToolCalls()
    {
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
                            parts = new object[]
                            {
                                new { text = "Checking Excel sheet..." },
                                new { functionCall = new { name = "scan_workspace", args = new { host = "excel" } } }
                            }
                        }
                    }
                }
            }), Encoding.UTF8, "application/json")
        });

        using var client = new AiGatewayClient(handler);
        var resp = await client.ChatAsync(new AiChatRequest
        {
            Provider = "google",
            ApiKey = "goog-key-123",
            Model = "gemini-2.5-flash",
            SystemInstruction = "Be concise.",
            Prompt = "Scan sheet",
            Files = new List<AiFileAttachment>
            {
                new AiFileAttachment { MimeType = "image/png", Base64 = "data:image/png;base64,AAAA" }
            }
        });

        Assert.Equal("Checking Excel sheet...", resp.Text);
        Assert.Single(resp.ToolCalls);
        Assert.Equal("scan_workspace", resp.ToolCalls[0].Function.Name);
        Assert.Contains("generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent", handler.LastRequest!.RequestUri!.ToString());
        Assert.True(handler.LastRequest.Headers.TryGetValues("x-goog-api-key", out var vals));
        Assert.Contains("goog-key-123", vals);
        Assert.Contains("systemInstruction", handler.LastBody);
        Assert.Contains("inline_data", handler.LastBody);
    }

    [Fact]
    public async Task ChatAsync_NineRouterProvider_ParsesOpenAiToolCallsAndModels()
    {
        var handler = new StubHttpMessageHandler((req, _) =>
        {
            if (req.RequestUri!.AbsolutePath.EndsWith("/models", StringComparison.Ordinal))
            {
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = new StringContent(@"{""data"":[{""id"":""ag/gemini-3.8-flash-high""},{""id"":""openai/gpt-5""}]}", Encoding.UTF8, "application/json")
                };
            }

            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = new StringContent(@"{
                    ""choices"":[{
                        ""message"":{
                            ""content"":""Writing formula"",
                            ""tool_calls"":[{""id"":""call_99"",""type"":""function"",""function"":{""name"":""apply_formula_plan"",""arguments"":""{\""sheetName\"":\""Sheet1\"",\""targetAddress\"":\""D2:D5\"",\""formula\"":\""=B2*C2\""}""}}]
                        }
                    }]
                }", Encoding.UTF8, "application/json")
            };
        });

        using var client = new AiGatewayClient(handler);
        var models = await client.FetchModelsAsync(new AiModelsRequest { Provider = "9router", ApiKey = "rk-1", RouterBaseUrl = "http://127.0.0.1:20128/v1" });
        Assert.Equal(new[] { "ag/gemini-3.8-flash-high", "openai/gpt-5" }, models.Models);

        var chat = await client.ChatAsync(new AiChatRequest
        {
            Provider = "9router",
            ApiKey = "rk-1",
            Model = "ag/gemini-3.8-flash-high",
            RouterBaseUrl = "http://127.0.0.1:20128/v1",
            Messages = new List<AiChatMessage> { new AiChatMessage { Role = "user", Content = "Compute total" } }
        });

        Assert.Equal("Writing formula", chat.Text);
        Assert.Single(chat.ToolCalls);
        Assert.Equal("call_99", chat.ToolCalls[0].Id);
        Assert.Equal("apply_formula_plan", chat.ToolCalls[0].Function.Name);
        Assert.Equal("Bearer", handler.LastRequest!.Headers.Authorization!.Scheme);
        Assert.Equal("rk-1", handler.LastRequest.Headers.Authorization.Parameter);
    }

    [Fact]
    public async Task WebLookupAsync_ExtractsGroundingSources()
    {
        var handler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(@"{
                ""candidates"":[{
                    ""content"":{""parts"":[{""text"":""Nghị định 30/2020/NĐ-CP có hiệu lực năm 2020.""}]},
                    ""groundingMetadata"":{
                        ""groundingChunks"":[
                            {""web"":{""uri"":""https://vbpl.vn/nd30"",""title"":""Cổng TTĐT Chính phủ""}},
                            {""web"":{""uri"":""https://vbpl.vn/nd30"",""title"":""Duplicate URL""}}
                        ]
                    }
                }]
            }", Encoding.UTF8, "application/json")
        });

        using var client = new AiGatewayClient(handler);
        var res = await client.WebLookupAsync(new AiWebLookupRequest { ApiKey = "goog-key", Query = "Nghị định 30" });

        Assert.Contains("30/2020", res.Text);
        Assert.Single(res.Sources);
        Assert.Equal("https://vbpl.vn/nd30", res.Sources[0].Url);
        Assert.Contains("google_search", handler.LastBody);
    }

    [Fact]
    public async Task ChatAsync_MissingGoogleKey_ThrowsAiGatewayException400()
    {
        using var client = new AiGatewayClient(new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)));
        var ex = await Assert.ThrowsAsync<AiGatewayException>(() => client.ChatAsync(new AiChatRequest
        {
            Provider = "google",
            ApiKey = "",
            Prompt = "Hello"
        }));
        Assert.Equal(400, ex.StatusCode);
    }

    [Fact]
    public async Task ChatAsync_MessageAttachments_SerializesInlineDataForGoogleAndImageUrlForNineRouter()
    {
        const string pngBase64 = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==";
        var messages = new List<AiChatMessage>
        {
            new AiChatMessage { Role = "user", Content = "Kiểm tra bố cục trang 1" },
            new AiChatMessage
            {
                Role = "assistant",
                ToolCalls = new List<AiToolCall>
                {
                    new AiToolCall
                    {
                        Id = "call_vp_1",
                        Function = new AiToolFunctionCall { Name = "capture_visual_preview", Arguments = "{\"target\":\"1\"}" }
                    }
                }
            },
            new AiChatMessage { Role = "tool", ToolCallId = "call_vp_1", Name = "capture_visual_preview", Content = "{\"Success\":true}" },
            new AiChatMessage
            {
                Role = "user",
                Content = "[VISUAL PREVIEW]: Trang 1",
                Attachments = new List<AiFileAttachment>
                {
                    new AiFileAttachment
                    {
                        Name = "visual_preview.png",
                        MimeType = "image/png",
                        Base64 = "data:image/png;base64," + pngBase64
                    }
                }
            }
        };

        // 1. Google provider -> inline_data
        var googleHandler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(@"{""candidates"":[{""content"":{""parts"":[{""text"":""OK""}]}}]}", Encoding.UTF8, "application/json")
        });
        using (var googleClient = new AiGatewayClient(googleHandler))
        {
            await googleClient.ChatAsync(new AiChatRequest
            {
                Provider = "google",
                ApiKey = "goog-key",
                Model = "gemini-2.5-flash",
                Messages = messages
            });
        }

        using (var googlePayload = JsonDocument.Parse(googleHandler.LastBody!))
        {
            var contents = googlePayload.RootElement.GetProperty("contents");
            var lastContent = contents[contents.GetArrayLength() - 1];
            Assert.Equal("user", lastContent.GetProperty("role").GetString());
            var parts = lastContent.GetProperty("parts");
            Assert.Equal(2, parts.GetArrayLength());
            var inlineData = parts[1].GetProperty("inline_data");
            Assert.Equal("image/png", inlineData.GetProperty("mime_type").GetString());
            Assert.Equal(pngBase64, inlineData.GetProperty("data").GetString());
        }

        // 2. 9router provider -> image_url
        var routerHandler = new StubHttpMessageHandler((_, _) => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = new StringContent(@"{""choices"":[{""message"":{""content"":""OK""}}]}", Encoding.UTF8, "application/json")
        });
        using (var routerClient = new AiGatewayClient(routerHandler))
        {
            await routerClient.ChatAsync(new AiChatRequest
            {
                Provider = "9router",
                ApiKey = "rk-1",
                Model = "ag/gemini-3.7-flash-high",
                Messages = messages
            });
        }

        using (var routerPayload = JsonDocument.Parse(routerHandler.LastBody!))
        {
            var routerMsgs = routerPayload.RootElement.GetProperty("messages");
            var lastMsg = routerMsgs[routerMsgs.GetArrayLength() - 1];
            Assert.Equal("user", lastMsg.GetProperty("role").GetString());
            var contentArr = lastMsg.GetProperty("content");
            Assert.Equal(JsonValueKind.Array, contentArr.ValueKind);
            Assert.Equal(2, contentArr.GetArrayLength());
            var imagePart = contentArr[1];
            Assert.Equal("image_url", imagePart.GetProperty("type").GetString());
            Assert.Equal("data:image/png;base64," + pngBase64, imagePart.GetProperty("image_url").GetProperty("url").GetString());
        }
    }
}
