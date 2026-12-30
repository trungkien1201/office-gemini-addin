using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace AiOffice.Core.Gateway
{
    /// <summary>
    /// Exception raised when an upstream AI gateway call fails.
    /// </summary>
    public sealed class AiGatewayException : Exception
    {
        public int StatusCode { get; }

        public AiGatewayException(string message, int statusCode = 500, Exception? innerException = null)
            : base(message, innerException)
        {
            StatusCode = statusCode;
        }
    }

    /// <summary>
    /// Direct HTTP client communicating with Google Gemini API and 9router OpenAI-compatible API.
    /// Eliminates Node.js completely while preserving exact provider protocols.
    /// </summary>
    public sealed partial class AiGatewayClient : IDisposable
    {
        private const string GoogleDefaultModel = "gemini-2.5-flash";
        private const string RouterDefaultModel = "ag/gemini-3.8-flash-high";
        private const string DefaultRouterBaseUrl = "http://127.0.0.1:20128/v1";
        private const int MaxFileBytes = 20 * 1024 * 1024;

        private readonly HttpClient _httpClient;
        private readonly bool _ownsHttpClient;

        public AiGatewayClient() : this(new HttpClient { Timeout = TimeSpan.FromSeconds(240) }, true)
        {
        }

        public AiGatewayClient(HttpMessageHandler handler)
            : this(new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(240) }, true)
        {
        }

        public AiGatewayClient(HttpClient httpClient, bool ownsHttpClient = false)
        {
            _httpClient = httpClient ?? throw new ArgumentNullException(nameof(httpClient));
            _ownsHttpClient = ownsHttpClient;
        }

        public async Task<AiChatResponse> ChatAsync(AiChatRequest request, CancellationToken cancellationToken = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));

            var provider = NormalizeProvider(request.Provider);
            var apiKey = ResolveApiKey(provider, request.ApiKey);
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                throw new AiGatewayException("Vui lòng nhập API Key trong tab Cài Đặt.", 400);
            }

            if (provider == "google")
            {
                return await SendGoogleChatAsync(request, apiKey, cancellationToken).ConfigureAwait(false);
            }

            return await SendRouterChatAsync(request, apiKey, cancellationToken).ConfigureAwait(false);
        }

        public async Task<AiModelsResponse> FetchModelsAsync(AiModelsRequest request, CancellationToken cancellationToken = default)
        {
            var provider = NormalizeProvider(request?.Provider);
            if (provider == "google")
            {
                return new AiModelsResponse
                {
                    Models = new List<string> { "gemini-2.5-flash", "gemini-2.0-flash" }
                };
            }

            var routerBase = ResolveRouterBaseUrl(request?.RouterBaseUrl);
            var url = routerBase + "/models";
            using var msg = new HttpRequestMessage(HttpMethod.Get, url);
            msg.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            var apiKey = ResolveApiKey(provider, request?.ApiKey);
            if (!string.IsNullOrWhiteSpace(apiKey))
            {
                msg.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            }

            using var resp = await SendAsync(msg, cancellationToken).ConfigureAwait(false);
            var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                throw new AiGatewayException(ExtractUpstreamError(body, (int)resp.StatusCode), (int)resp.StatusCode);
            }

            return new AiModelsResponse
            {
                Models = ExtractModelIds(body)
            };
        }

        public async Task<AiWebLookupResponse> WebLookupAsync(AiWebLookupRequest request, CancellationToken cancellationToken = default)
        {
            if (request == null) throw new ArgumentNullException(nameof(request));
            var query = request.Query?.Trim() ?? string.Empty;
            if (string.IsNullOrWhiteSpace(query))
            {
                throw new AiGatewayException("Chưa có nội dung cần tra cứu Web.", 400);
            }

            if (string.Equals(request.Provider, "9router", StringComparison.OrdinalIgnoreCase))
                return await LookupWithRouterAsync(request, query, cancellationToken).ConfigureAwait(false);
            if (!string.Equals(request.Provider, "google", StringComparison.OrdinalIgnoreCase))
                throw new AiGatewayException("Nguồn AI chưa hỗ trợ tra cứu web.", 400);

            var apiKey = request.ApiKey?.Trim();
            if (string.IsNullOrWhiteSpace(apiKey))
            {
                throw new AiGatewayException("Tra cứu Web trực tiếp yêu cầu Google Gemini API Key trong tab Cài Đặt.", 400);
            }

            var model = NormalizeGoogleModel(request.Model);
            var endpoint = $"https://generativelanguage.googleapis.com/v1beta/models/{Uri.EscapeDataString(model)}:generateContent";

            var payload = new Dictionary<string, object>
            {
                ["contents"] = new object[]
                {
                    new Dictionary<string, object>
                    {
                        ["role"] = "user",
                        ["parts"] = new object[]
                        {
                            new Dictionary<string, object> { ["text"] = query }
                        }
                    }
                },
                ["tools"] = new object[]
                {
                    new Dictionary<string, object> { ["google_search"] = new Dictionary<string, object>() }
                },
                ["generationConfig"] = new Dictionary<string, object>
                {
                    ["temperature"] = 0.1
                }
            };

            if (!string.IsNullOrWhiteSpace(request.SystemInstruction))
            {
                payload["systemInstruction"] = new Dictionary<string, object>
                {
                    ["parts"] = new object[]
                    {
                        new Dictionary<string, object> { ["text"] = request.SystemInstruction!.Trim() }
                    }
                };
            }

            using var msg = new HttpRequestMessage(HttpMethod.Post, endpoint);
            msg.Headers.Add("x-goog-api-key", apiKey);
            msg.Content = new StringContent(JsonSerializer.Serialize(payload), Encoding.UTF8, "application/json");

            using var resp = await SendAsync(msg, cancellationToken).ConfigureAwait(false);
            var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                throw new AiGatewayException(ExtractUpstreamError(body, (int)resp.StatusCode), (int)resp.StatusCode);
            }

            return new AiWebLookupResponse
            {
                Text = ExtractGoogleText(body),
                Sources = ExtractGoogleGroundingSources(body),
                Model = model
            };
        }

        private async Task<AiChatResponse> SendGoogleChatAsync(AiChatRequest request, string apiKey, CancellationToken cancellationToken)
        {
            var model = NormalizeGoogleModel(request.Model);
            var endpoint = $"https://generativelanguage.googleapis.com/v1beta/models/{Uri.EscapeDataString(model)}:generateContent";
            var bounded = AiRequestBudget.Prepare(request, CollectValidAttachments(request), "google", model);
            var payload = BuildGooglePayload(bounded.Request, bounded.Files);
            using var msg = new HttpRequestMessage(HttpMethod.Post, endpoint);
            msg.Headers.Add("x-goog-api-key", apiKey);
            msg.Content = new StringContent(AiRequestBudget.SerializePayload(payload), Encoding.UTF8, "application/json");

            using var resp = await SendAsync(msg, cancellationToken).ConfigureAwait(false);
            var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
            {
                throw new AiGatewayException(ExtractUpstreamError(body, (int)resp.StatusCode), (int)resp.StatusCode);
            }

            var (text, toolCalls, parts, modelVersion, usage) = ParseGoogleResponse(body);
            return new AiChatResponse
            {
                Text = text,
                ToolCalls = toolCalls,
                GoogleParts = parts,
                InputTokens = usage.Input,
                OutputTokens = usage.Output,
                MediaWarnings = bounded.Omitted.Count == 0 ? null : bounded.Omitted,
                Model = modelVersion ?? model,
                Provider = "google"
            };
        }

        private async Task<AiChatResponse> SendRouterChatAsync(AiChatRequest request, string apiKey, CancellationToken cancellationToken)
        {
            var model = !string.IsNullOrWhiteSpace(request.Model) ? request.Model!.Trim() : RouterDefaultModel;
            var endpoint = ResolveRouterBaseUrl(request.RouterBaseUrl) + "/chat/completions";
            var bounded = AiRequestBudget.Prepare(request, CollectValidAttachments(request), "9router", model);
            var payload = BuildRouterPayload(bounded.Request, model, bounded.Files);
            string body;
            try
            {
                body = await PostRouterAsync(endpoint, apiKey, payload, cancellationToken).ConfigureAwait(false);
            }
            catch (AiGatewayException ex) when (ex.StatusCode == 400 &&
                ex.Message.IndexOf("temperature", StringComparison.OrdinalIgnoreCase) >= 0 &&
                Regex.IsMatch(ex.Message, @"unsupported|not support|only.{0,20}default|unknown parameter", RegexOptions.IgnoreCase) &&
                payload.ContainsKey("temperature"))
            {
                // Router aliases can point to a reasoning model that only accepts its default.
                payload.Remove("temperature");
                body = await PostRouterAsync(endpoint, apiKey, payload, cancellationToken).ConfigureAwait(false);
            }

            var (text, toolCalls, usage, reportedModel) = ParseRouterResponse(body);
            if (string.IsNullOrWhiteSpace(text) && toolCalls.Count == 0)
                throw new AiGatewayException($"Model {model} không trả về văn bản hoặc lệnh công cụ Office. Hãy kiểm tra model chat đã chọn trong 9router.", 422);
            var hasSourceImage = bounded.Files.Exists(IsSourceImage) ||
                bounded.Request.Messages?.Exists(message => message.Attachments?.Exists(IsSourceImage) == true) == true;
            if (hasSourceImage && !string.IsNullOrWhiteSpace(reportedModel) &&
                !string.Equals(reportedModel, model, StringComparison.OrdinalIgnoreCase))
                bounded.Omitted.Add($"9Router báo model thực tế là {reportedModel} (đã chọn {model}). Kiểm tra tuyến Vision nếu ảnh chưa được đọc.");
            return new AiChatResponse
            {
                Text = text,
                ToolCalls = toolCalls,
                InputTokens = usage.Input,
                OutputTokens = usage.Output,
                Model = reportedModel ?? model,
                Provider = "9router",
                MediaWarnings = bounded.Omitted.Count == 0 ? null : bounded.Omitted
            };
        }

        private static bool IsSourceImage(AiFileAttachment file) =>
            !file.Preview && file.MimeType?.StartsWith("image/", StringComparison.OrdinalIgnoreCase) == true;

        private static (int? Input, int? Output) ReadChatTokenUsage(JsonElement root, string group, string input, string output)
        {
            if (root.ValueKind != JsonValueKind.Object || !root.TryGetProperty(group, out var usage) || usage.ValueKind != JsonValueKind.Object) return (null, null);
            return (Get(input), Get(output));
            int? Get(string key) => usage.TryGetProperty(key, out var value) && value.ValueKind == JsonValueKind.Number &&
                value.TryGetInt32(out var count) && count >= 0 ? count : (int?)null;
        }

        private async Task<string> PostRouterAsync(string endpoint, string apiKey, object payload, CancellationToken ct)
        {
            using var msg = new HttpRequestMessage(HttpMethod.Post, endpoint);
            msg.Headers.Authorization = new AuthenticationHeaderValue("Bearer", apiKey);
            msg.Content = new StringContent(AiRequestBudget.SerializePayload(payload), Encoding.UTF8, "application/json");
            using var resp = await SendAsync(msg, ct).ConfigureAwait(false);
            var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);
            if (!resp.IsSuccessStatusCode)
                throw new AiGatewayException(ExtractUpstreamError(body, (int)resp.StatusCode), (int)resp.StatusCode);
            return body;
        }

        private async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            try
            {
                return await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
            }
            catch (TaskCanceledException ex) when (!cancellationToken.IsCancellationRequested)
            {
                throw new AiGatewayException("Hết thời gian chờ kết nối tới AI server (timeout 240s).", 504, ex);
            }
            catch (HttpRequestException ex)
            {
                throw new AiGatewayException("Không kết nối được tới máy chủ AI: " + ex.Message, 502, ex);
            }
        }

        private static Dictionary<string, object> BuildGooglePayload(AiChatRequest request, List<AiFileAttachment> attachments)
        {
            var contents = new List<object>();
            var systemTexts = new List<string>();
            if (!string.IsNullOrWhiteSpace(request.SystemInstruction))
            {
                systemTexts.Add(request.SystemInstruction!.Trim());
            }

            var toolCallIdToName = new Dictionary<string, string>(StringComparer.Ordinal);
            var upstreamCallIds = new Dictionary<string, string>(StringComparer.Ordinal);
            List<object>? pendingResponses = null;
            if (request.Messages != null && request.Messages.Count > 0)
            {
                foreach (var msg in request.Messages)
                {
                    if (!string.Equals(msg.Role, "tool", StringComparison.OrdinalIgnoreCase) &&
                        !string.Equals(msg.Role, "system", StringComparison.OrdinalIgnoreCase)) pendingResponses = null;
                    if (msg.ToolCalls != null)
                    {
                        foreach (var tc in msg.ToolCalls)
                        {
                            if (!string.IsNullOrEmpty(tc.Id) && !string.IsNullOrEmpty(tc.Function?.Name))
                            {
                                toolCallIdToName[tc.Id] = tc.Function!.Name;
                                if (tc.GooglePart is JsonElement part && part.TryGetProperty("functionCall", out var call) &&
                                    call.TryGetProperty("id", out var nativeId) && nativeId.ValueKind == JsonValueKind.String)
                                    upstreamCallIds[tc.Id] = nativeId.GetString()!;
                            }
                        }
                    }

                    if (string.Equals(msg.Role, "system", StringComparison.OrdinalIgnoreCase))
                    {
                        if (!string.IsNullOrWhiteSpace(msg.Content))
                        {
                            systemTexts.Add(msg.Content!.Trim());
                        }
                        continue;
                    }

                    if (string.Equals(msg.Role, "assistant", StringComparison.OrdinalIgnoreCase))
                    {
                        if (msg.GoogleParts is JsonElement nativeParts)
                        {
                            contents.Add(new Dictionary<string, object> { ["role"] = "model", ["parts"] = nativeParts });
                            continue;
                        }
                        var parts = new List<object>();
                        if (!string.IsNullOrEmpty(msg.Content))
                        {
                            parts.Add(new Dictionary<string, object> { ["text"] = msg.Content! });
                        }
                        if (msg.ToolCalls != null)
                        {
                            foreach (var tc in msg.ToolCalls)
                            {
                                if (tc.GooglePart is JsonElement nativePart)
                                {
                                    parts.Add(nativePart);
                                    continue;
                                }
                                object parsedArgs = ParseJsonObjectOrEmpty(tc.Function?.Arguments);
                                parts.Add(new Dictionary<string, object>
                                {
                                    ["functionCall"] = new Dictionary<string, object>
                                    {
                                        ["name"] = tc.Function?.Name ?? string.Empty,
                                        ["args"] = parsedArgs
                                    }
                                });
                            }
                        }
                        if (parts.Count == 0)
                        {
                            parts.Add(new Dictionary<string, object> { ["text"] = string.Empty });
                        }
                        contents.Add(new Dictionary<string, object> { ["role"] = "model", ["parts"] = parts });
                        continue;
                    }

                    if (string.Equals(msg.Role, "tool", StringComparison.OrdinalIgnoreCase))
                    {
                        var fnName = msg.Name;
                        if (string.IsNullOrWhiteSpace(fnName) && !string.IsNullOrEmpty(msg.ToolCallId) && toolCallIdToName.TryGetValue(msg.ToolCallId!, out var mapped))
                        {
                            fnName = mapped;
                        }
                        var fnResponse = ParseToolResponseForGoogle(msg.Content);
                        if (pendingResponses == null)
                        {
                            pendingResponses = new List<object>();
                            contents.Add(new Dictionary<string, object>
                            {
                                ["role"] = "user",
                                ["parts"] = pendingResponses
                            });
                        }
                        var functionResult = new Dictionary<string, object> { ["name"] = fnName ?? string.Empty, ["response"] = fnResponse };
                        if (msg.ToolCallId != null && upstreamCallIds.TryGetValue(msg.ToolCallId, out var upstreamId))
                            functionResult["id"] = upstreamId;
                        pendingResponses.Add(new Dictionary<string, object> { ["functionResponse"] = functionResult });
                        continue;
                    }

                    var userParts = new List<object>
                    {
                        new Dictionary<string, object> { ["text"] = msg.Content ?? string.Empty }
                    };
                    if (string.Equals(msg.Role, "user", StringComparison.OrdinalIgnoreCase) &&
                        msg.Attachments != null &&
                        msg.Attachments.Count > 0)
                    {
                        var msgAttachments = ValidateAndNormalizeAttachments(msg.Attachments);
                        if (msgAttachments.Count > 0)
                        {
                            AppendGoogleInlineFiles(userParts, msgAttachments);
                        }
                    }
                    contents.Add(new Dictionary<string, object> { ["role"] = "user", ["parts"] = userParts });
                }

                // Attach files on the first user message when using messages array
                if (attachments.Count > 0)
                {
                    foreach (var item in contents)
                    {
                        if (item is Dictionary<string, object> dict && Equals(dict["role"], "user") && dict["parts"] is List<object> parts)
                        {
                            AppendGoogleInlineFiles(parts, attachments);
                            break;
                        }
                    }
                }
            }
            else
            {
                var prompt = !string.IsNullOrWhiteSpace(request.Prompt) ? request.Prompt!.Trim() : string.Empty;
                if (string.IsNullOrWhiteSpace(prompt))
                {
                    throw new AiGatewayException("Chưa có nội dung yêu cầu (prompt).", 400);
                }

                var userParts = new List<object> { new Dictionary<string, object> { ["text"] = prompt } };
                AppendGoogleInlineFiles(userParts, attachments);
                contents.Add(new Dictionary<string, object> { ["role"] = "user", ["parts"] = userParts });
            }

            var payload = new Dictionary<string, object>
            {
                ["contents"] = contents,
                ["generationConfig"] = new Dictionary<string, object>
                {
                    ["temperature"] = ResolveTemperature(request.Temperature)
                }
            };

            if (systemTexts.Count > 0)
            {
                payload["systemInstruction"] = new Dictionary<string, object>
                {
                    ["parts"] = new object[]
                    {
                        new Dictionary<string, object> { ["text"] = string.Join("\n\n", systemTexts) }
                    }
                };
            }

            if (request.Tools != null && request.Tools.Count > 0)
            {
                var decls = new List<object>();
                foreach (var tool in request.Tools)
                {
                    if (tool?.Function == null) continue;
                    var decl = new Dictionary<string, object>
                    {
                        ["name"] = tool.Function.Name,
                        ["description"] = tool.Function.Description
                    };
                    if (tool.Function.Parameters.ValueKind == JsonValueKind.Object)
                    {
                        decl["parameters"] = tool.Function.Parameters;
                    }
                    decls.Add(decl);
                }
                if (decls.Count > 0)
                {
                    payload["tools"] = new object[]
                    {
                        new Dictionary<string, object> { ["functionDeclarations"] = decls }
                    };
                }
            }

            return payload;
        }

        private static Dictionary<string, object> BuildRouterPayload(AiChatRequest request, string model, List<AiFileAttachment> attachments)
        {
            var messages = new List<object>();

            if (request.Messages != null && request.Messages.Count > 0)
            {
                if (!string.IsNullOrWhiteSpace(request.SystemInstruction))
                {
                    var hasSystem = false;
                    foreach (var m in request.Messages)
                    {
                        if (string.Equals(m.Role, "system", StringComparison.OrdinalIgnoreCase))
                        {
                            hasSystem = true;
                            break;
                        }
                    }
                    if (!hasSystem)
                    {
                        messages.Add(new Dictionary<string, object>
                        {
                            ["role"] = "system",
                            ["content"] = request.SystemInstruction!.Trim()
                        });
                    }
                }

                var attachedToUser = false;
                foreach (var m in request.Messages)
                {
                    var isUser = string.Equals(m.Role, "user", StringComparison.OrdinalIgnoreCase);
                    var msgAttachments = (isUser && m.Attachments != null && m.Attachments.Count > 0)
                        ? ValidateAndNormalizeAttachments(m.Attachments)
                        : null;

                    if (isUser && ((!attachedToUser && attachments.Count > 0) || (msgAttachments != null && msgAttachments.Count > 0)))
                    {
                        var combined = new List<AiFileAttachment>();
                        if (!attachedToUser && attachments.Count > 0)
                        {
                            attachedToUser = true;
                            combined.AddRange(attachments);
                        }
                        if (msgAttachments != null && msgAttachments.Count > 0)
                        {
                            combined.AddRange(msgAttachments);
                        }

                        messages.Add(new Dictionary<string, object>
                        {
                            ["role"] = "user",
                            ["content"] = BuildOpenAiMultimodalParts(m.Content ?? string.Empty, combined)
                        });
                        continue;
                    }

                    var item = new Dictionary<string, object> { ["role"] = m.Role };
                    if (m.Content != null) item["content"] = m.Content;
                    else if (m.ToolCalls != null && m.ToolCalls.Count > 0) item["content"] = null!;
                    if (m.ToolCalls != null && m.ToolCalls.Count > 0) item["tool_calls"] = m.ToolCalls;
                    if (!string.IsNullOrEmpty(m.ToolCallId)) item["tool_call_id"] = m.ToolCallId!;
                    if (!string.IsNullOrEmpty(m.Name) && m.Role != "tool") item["name"] = m.Name!;
                    messages.Add(item);
                }
            }
            else
            {
                var prompt = !string.IsNullOrWhiteSpace(request.Prompt) ? request.Prompt!.Trim() : string.Empty;
                if (string.IsNullOrWhiteSpace(prompt))
                {
                    throw new AiGatewayException("Chưa có nội dung yêu cầu (prompt).", 400);
                }

                if (!string.IsNullOrWhiteSpace(request.SystemInstruction))
                {
                    messages.Add(new Dictionary<string, object>
                    {
                        ["role"] = "system",
                        ["content"] = request.SystemInstruction!.Trim()
                    });
                }

                messages.Add(new Dictionary<string, object>
                {
                    ["role"] = "user",
                    ["content"] = attachments.Count > 0
                        ? (object)BuildOpenAiMultimodalParts(prompt, attachments)
                        : prompt
                });
            }

            var payload = new Dictionary<string, object>
            {
                ["model"] = model,
                ["messages"] = messages,
                ["stream"] = false
            };
            var modelName = model.Substring(model.LastIndexOf('/') + 1);
            if (!Regex.IsMatch(modelName, @"^(?:o[134](?:-|$)|gpt-5(?:$|-(?:mini|nano|pro|codex)(?:-|$)|-\d{4}-\d{2}-\d{2}$))", RegexOptions.IgnoreCase))
                payload["temperature"] = ResolveTemperature(request.Temperature);

            if (request.Tools != null && request.Tools.Count > 0)
            {
                payload["tools"] = request.Tools;
            }

            return payload;
        }

        private static List<object> BuildOpenAiMultimodalParts(string text, List<AiFileAttachment> attachments)
        {
            var parts = new List<object>
            {
                new Dictionary<string, object> { ["type"] = "text", ["text"] = text }
            };

            for (var i = 0; i < attachments.Count; i++)
            {
                var file = attachments[i];
                var mime = file.MimeType ?? "image/png";
                var cleanBase64 = StripDataUrlPrefix(file.Base64 ?? string.Empty);
                var dataUrl = $"data:{mime};base64,{cleanBase64}";
                if (mime == "application/pdf")
                {
                    parts.Add(new Dictionary<string, object>
                    {
                        ["type"] = "file",
                        ["file"] = new Dictionary<string, object>
                        {
                            ["filename"] = $"document_{i + 1}.pdf",
                            ["file_data"] = dataUrl
                        }
                    });
                }
                else
                {
                    parts.Add(new Dictionary<string, object>
                    {
                        ["type"] = "image_url",
                        ["image_url"] = new Dictionary<string, object>
                        {
                            ["url"] = dataUrl,
                            // Preserve full visual fidelity for OCR and document-layout requests.
                            // Do not let a router default silently downgrade the image to low detail.
                            ["detail"] = "high"
                        }
                    });
                }
            }

            return parts;
        }

        private static void AppendGoogleInlineFiles(List<object> parts, List<AiFileAttachment> attachments)
        {
            foreach (var file in attachments)
            {
                parts.Add(new Dictionary<string, object>
                {
                    ["inline_data"] = new Dictionary<string, object>
                    {
                        ["mime_type"] = file.MimeType ?? "image/png",
                        ["data"] = StripDataUrlPrefix(file.Base64 ?? string.Empty)
                    }
                });
            }
        }

        private static List<AiFileAttachment> CollectValidAttachments(AiChatRequest request)
        {
            var rawList = new List<AiFileAttachment>();
            if (request.Files != null && request.Files.Count > 0)
            {
                rawList.AddRange(request.Files);
            }
            else if (!string.IsNullOrWhiteSpace(request.ImageBase64))
            {
                rawList.Add(new AiFileAttachment
                {
                    Base64 = request.ImageBase64,
                    MimeType = request.ImageMime ?? "image/png"
                });
            }

            return ValidateAndNormalizeAttachments(rawList);
        }

        private static List<AiFileAttachment> ValidateAndNormalizeAttachments(IEnumerable<AiFileAttachment>? rawList)
        {
            var valid = new List<AiFileAttachment>();
            if (rawList == null) return valid;

            foreach (var f in rawList)
            {
                if (string.IsNullOrWhiteSpace(f?.Base64)) continue;
                var cleanB64 = StripDataUrlPrefix(f!.Base64!);
                var estimatedBytes = cleanB64.Length * 3 / 4;
                if (estimatedBytes > MaxFileBytes)
                {
                    throw new AiGatewayException("Tệp đính kèm vượt quá 20MB.", 413);
                }
                valid.Add(new AiFileAttachment
                {
                    Name = f.Name,
                    Preview = f.Preview,
                    Base64 = cleanB64,
                    MimeType = NormalizeMimeType(f.MimeType)
                });
            }
            return valid;
        }

        private static (string Text, List<AiToolCall> ToolCalls, JsonElement? Parts, string? ModelVersion,
            (int? Input, int? Output) Usage) ParseGoogleResponse(string body)
        {
            var text = ExtractGoogleText(body);
            var toolCalls = new List<AiToolCall>();
            JsonElement? replyParts = null;

            using var doc = JsonDocument.Parse(body);
            if (doc.RootElement.TryGetProperty("candidates", out var candidates) &&
                candidates.ValueKind == JsonValueKind.Array &&
                candidates.GetArrayLength() > 0)
            {
                var first = candidates[0];
                if (first.TryGetProperty("content", out var content) &&
                    content.TryGetProperty("parts", out var parts) &&
                    parts.ValueKind == JsonValueKind.Array)
                {
                    replyParts = parts.Clone();
                    foreach (var part in parts.EnumerateArray())
                    {
                        if (part.TryGetProperty("functionCall", out var fnCall))
                        {
                            var name = fnCall.TryGetProperty("name", out var nEl) ? (nEl.GetString() ?? string.Empty) : string.Empty;
                            var args = fnCall.TryGetProperty("args", out var aEl) ? aEl.GetRawText() : "{}";
                            toolCalls.Add(new AiToolCall
                            {
                                Id = "google_" + Guid.NewGuid().ToString("N"),
                                Type = "function",
                                GooglePart = part.Clone(),
                                Function = new AiToolFunctionCall { Name = name, Arguments = args }
                            });
                        }
                    }
                }
            }

            var version = doc.RootElement.TryGetProperty("modelVersion", out var versionValue) &&
                versionValue.ValueKind == JsonValueKind.String ? versionValue.GetString() : null;
            return (text, toolCalls, toolCalls.Count == 0 ? null : replyParts, string.IsNullOrWhiteSpace(version) ? null : version,
                ReadChatTokenUsage(doc.RootElement, "usageMetadata", "promptTokenCount", "candidatesTokenCount"));
        }

        private static string ExtractGoogleText(string body)
        {
            using var doc = JsonDocument.Parse(body);
            if (!doc.RootElement.TryGetProperty("candidates", out var candidates) ||
                candidates.ValueKind != JsonValueKind.Array ||
                candidates.GetArrayLength() == 0)
            {
                return string.Empty;
            }

            var sb = new StringBuilder();
            var first = candidates[0];
            if (first.TryGetProperty("content", out var content) &&
                content.TryGetProperty("parts", out var parts) &&
                parts.ValueKind == JsonValueKind.Array)
            {
                foreach (var part in parts.EnumerateArray())
                {
                    if (part.TryGetProperty("text", out var tEl) && tEl.ValueKind == JsonValueKind.String)
                    {
                        sb.Append(tEl.GetString());
                    }
                }
            }
            return sb.ToString();
        }

        private static List<AiGroundSource> ExtractGoogleGroundingSources(string body)
        {
            var list = new List<AiGroundSource>();
            var seenUrls = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            using var doc = JsonDocument.Parse(body);
            if (!doc.RootElement.TryGetProperty("candidates", out var candidates) ||
                candidates.ValueKind != JsonValueKind.Array ||
                candidates.GetArrayLength() == 0)
            {
                return list;
            }

            var first = candidates[0];
            if (!first.TryGetProperty("groundingMetadata", out var gm) ||
                !gm.TryGetProperty("groundingChunks", out var chunks) ||
                chunks.ValueKind != JsonValueKind.Array)
            {
                return list;
            }

            foreach (var chunk in chunks.EnumerateArray())
            {
                if (!chunk.TryGetProperty("web", out var web)) continue;
                var url = web.TryGetProperty("uri", out var uEl) ? (uEl.GetString() ?? string.Empty).Trim() : string.Empty;
                if (string.IsNullOrEmpty(url) || !seenUrls.Add(url)) continue;
                var title = web.TryGetProperty("title", out var tEl) ? (tEl.GetString() ?? url).Trim() : url;
                list.Add(new AiGroundSource { Title = title, Url = url });
            }

            return list;
        }

        private static (string Text, List<AiToolCall> ToolCalls, (int? Input, int? Output) Usage, string? Model) ParseRouterResponse(string body)
        {
            using var doc = JsonDocument.Parse(body);
            var usage = ReadChatTokenUsage(doc.RootElement, "usage", "prompt_tokens", "completion_tokens");
            var model = doc.RootElement.TryGetProperty("model", out var modelValue) &&
                modelValue.ValueKind == JsonValueKind.String ? modelValue.GetString() : null;
            if (string.IsNullOrWhiteSpace(model)) model = null;
            if (!doc.RootElement.TryGetProperty("choices", out var choices) ||
                choices.ValueKind != JsonValueKind.Array ||
                choices.GetArrayLength() == 0)
            {
                return (string.Empty, new List<AiToolCall>(), usage, model);
            }

            var choice = choices[0];
            if (!choice.TryGetProperty("message", out var message))
            {
                return (string.Empty, new List<AiToolCall>(), usage, model);
            }

            var text = string.Empty;
            if (message.TryGetProperty("content", out var contentEl))
            {
                if (contentEl.ValueKind == JsonValueKind.String)
                {
                    text = contentEl.GetString() ?? string.Empty;
                }
                else if (contentEl.ValueKind == JsonValueKind.Array)
                {
                    var sb = new StringBuilder();
                    foreach (var part in contentEl.EnumerateArray())
                    {
                        if (part.TryGetProperty("text", out var pt) && pt.ValueKind == JsonValueKind.String)
                        {
                            sb.Append(pt.GetString());
                        }
                    }
                    text = sb.ToString();
                }
            }

            if (string.IsNullOrWhiteSpace(text) && message.TryGetProperty("refusal", out var refusal) &&
                refusal.ValueKind == JsonValueKind.String)
                text = refusal.GetString() ?? string.Empty;

            var toolCalls = new List<AiToolCall>();
            if (message.TryGetProperty("tool_calls", out var tcArr) && tcArr.ValueKind == JsonValueKind.Array)
            {
                foreach (var tc in tcArr.EnumerateArray())
                {
                    var id = tc.TryGetProperty("id", out var idEl) ? idEl.GetString() : null;
                    var name = string.Empty;
                    var args = "{}";
                    if (tc.TryGetProperty("function", out var fnEl))
                    {
                        if (fnEl.TryGetProperty("name", out var nEl)) name = nEl.GetString() ?? string.Empty;
                        if (fnEl.TryGetProperty("arguments", out var aEl))
                        {
                            args = aEl.ValueKind == JsonValueKind.String ? (aEl.GetString() ?? "{}") : aEl.GetRawText();
                        }
                    }
                    toolCalls.Add(new AiToolCall
                    {
                        Id = string.IsNullOrWhiteSpace(id) ? $"call_{Guid.NewGuid():N}" : id!,
                        Type = "function",
                        ExtraContent = tc.TryGetProperty("extra_content", out var extra) && extra.ValueKind == JsonValueKind.Object
                            ? extra.Clone() : (JsonElement?)null,
                        Function = new AiToolFunctionCall { Name = name, Arguments = args }
                    });
                }
            }

            return (text, toolCalls, usage, model);
        }

        private static List<string> ExtractModelIds(string body)
        {
            var ids = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            using var doc = JsonDocument.Parse(body);

            void ReadArray(JsonElement arr)
            {
                if (arr.ValueKind != JsonValueKind.Array) return;
                foreach (var item in arr.EnumerateArray())
                {
                    string? id = item.ValueKind == JsonValueKind.String
                        ? item.GetString()
                        : (item.TryGetProperty("id", out var idEl) ? idEl.GetString()
                            : (item.TryGetProperty("name", out var nEl) ? nEl.GetString() : null));
                    if (!string.IsNullOrWhiteSpace(id) && seen.Add(id!.Trim()))
                    {
                        ids.Add(id.Trim());
                    }
                }
            }

            if (doc.RootElement.ValueKind == JsonValueKind.Array)
            {
                ReadArray(doc.RootElement);
            }
            else
            {
                if (doc.RootElement.TryGetProperty("data", out var dataArr)) ReadArray(dataArr);
                if (doc.RootElement.TryGetProperty("models", out var modelsArr)) ReadArray(modelsArr);
            }

            return ids;
        }

        private static string ExtractUpstreamError(string body, int statusCode)
        {
            try
            {
                using var doc = JsonDocument.Parse(body);
                if (doc.RootElement.TryGetProperty("error", out var err))
                {
                    if (err.ValueKind == JsonValueKind.String) return err.GetString() ?? $"HTTP {statusCode}";
                    if (err.TryGetProperty("message", out var msg)) return msg.GetString() ?? $"HTTP {statusCode}";
                }
                if (doc.RootElement.TryGetProperty("message", out var topMsg))
                {
                    return topMsg.GetString() ?? $"HTTP {statusCode}";
                }
            }
            catch
            {
                // Keep text fallback below
            }

            if (!string.IsNullOrWhiteSpace(body))
            {
                return $"Upstream AI lỗi HTTP {statusCode}: {body.Substring(0, Math.Min(body.Length, 240))}";
            }
            return $"Upstream AI trả về lỗi HTTP {statusCode}.";
        }

        private static string NormalizeProvider(string? provider) =>
            string.Equals(provider, "google", StringComparison.OrdinalIgnoreCase) ? "google" : "9router";

        private static string NormalizeGoogleModel(string? requested)
        {
            var candidate = string.IsNullOrWhiteSpace(requested) ? GoogleDefaultModel : requested!.Trim();
            if (!Regex.IsMatch(candidate, @"^(?:models/)?gemini-[A-Za-z0-9.-]+$", RegexOptions.CultureInvariant))
                throw new AiGatewayException("Tên model Gemini trực tiếp không hợp lệ.", 400);
            return candidate.StartsWith("models/", StringComparison.Ordinal) ? candidate.Substring(7) : candidate;
        }

        private static string ResolveRouterBaseUrl(string? requested)
        {
            var envUrl = Environment.GetEnvironmentVariable("NINE_ROUTER_BASE_URL");
            var chosen = !string.IsNullOrWhiteSpace(requested) ? requested!
                : (!string.IsNullOrWhiteSpace(envUrl) ? envUrl! : DefaultRouterBaseUrl);
            return chosen.Trim().TrimEnd('/');
        }

        private static string ResolveApiKey(string provider, string? provided)
        {
            var trimmed = provided?.Trim() ?? string.Empty;
            if (!string.IsNullOrEmpty(trimmed)) return trimmed;
            if (provider == "9router")
            {
                return Environment.GetEnvironmentVariable("NINE_ROUTER_API_KEY") ?? "9router-local";
            }
            return string.Empty;
        }

        private static double ResolveTemperature(double? value)
        {
            if (!value.HasValue || double.IsNaN(value.Value) || value.Value < 0 || value.Value > 2.0) return 0.1;
            return value.Value;
        }

        private static string NormalizeMimeType(string? raw)
        {
            var clean = raw?.Trim().ToLowerInvariant() ?? string.Empty;
            return clean switch
            {
                "image/png" or "image/jpeg" or "image/jpg" or "image/webp" or "image/gif" or "application/pdf"
                    => clean == "image/jpg" ? "image/jpeg" : clean,
                _ => "image/png"
            };
        }

        private static string StripDataUrlPrefix(string input) =>
            Regex.Replace(input.Trim(), "^data:[^;]+;base64,", "", RegexOptions.IgnoreCase);

        private static object ParseJsonObjectOrEmpty(string? rawJson)
        {
            if (string.IsNullOrWhiteSpace(rawJson)) return new Dictionary<string, object>();
            try
            {
                using var doc = JsonDocument.Parse(rawJson!);
                return doc.RootElement.Clone();
            }
            catch
            {
                return new Dictionary<string, object>();
            }
        }

        private static object ParseToolResponseForGoogle(string? content)
        {
            if (string.IsNullOrWhiteSpace(content))
            {
                return new Dictionary<string, object> { ["result"] = string.Empty };
            }
            try
            {
                using var doc = JsonDocument.Parse(content!);
                if (doc.RootElement.ValueKind == JsonValueKind.Object)
                {
                    return doc.RootElement.Clone();
                }
                return new Dictionary<string, object> { ["result"] = doc.RootElement.Clone() };
            }
            catch
            {
                return new Dictionary<string, object> { ["result"] = content! };
            }
        }

        public void Dispose()
        {
            if (_ownsHttpClient)
            {
                _httpClient.Dispose();
            }
        }
    }
}
