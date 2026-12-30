using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace AiOffice.Core.Gateway
{
    /// <summary>
    /// Represents an inline binary file (image or PDF) attached to an AI prompt.
    /// </summary>
    public sealed class AiFileAttachment
    {
        [JsonIgnore]
        public bool Preview { get; set; }
        [JsonPropertyName("textContent")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? TextContent { get; set; }

        [JsonPropertyName("name")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? Name { get; set; }

        [JsonPropertyName("mimeType")]
        public string? MimeType { get; set; }

        [JsonPropertyName("mime")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? MimeAlias
        {
            get => null;
            set
            {
                if (string.IsNullOrWhiteSpace(MimeType) && !string.IsNullOrWhiteSpace(value))
                {
                    MimeType = value;
                }
            }
        }

        [JsonPropertyName("base64")]
        public string? Base64 { get; set; }
    }

    /// <summary>
    /// OpenAI-style tool/function call emitted by a model.
    /// </summary>
    public sealed class AiToolCall
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("type")]
        public string Type { get; set; } = "function";

        [JsonPropertyName("function")]
        public AiToolFunctionCall Function { get; set; } = new AiToolFunctionCall();

        [JsonPropertyName("extra_content")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public JsonElement? ExtraContent { get; set; }

        [JsonIgnore]
        internal JsonElement? GooglePart { get; set; }
    }

    public sealed class AiToolFunctionCall
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("arguments")]
        public string Arguments { get; set; } = "{}";
    }

    /// <summary>
    /// Unified chat turn supporting system, user, assistant (with tool_calls), and tool responses.
    /// </summary>
    public sealed class AiChatMessage
    {
        [JsonIgnore]
        internal JsonElement? GoogleParts { get; set; }
        [JsonIgnore]
        internal bool FromHistory { get; set; }

        [JsonPropertyName("role")]
        public string Role { get; set; } = "user";

        [JsonPropertyName("content")]
        public string? Content { get; set; }

        [JsonPropertyName("tool_calls")]
        public List<AiToolCall>? ToolCalls { get; set; }

        [JsonPropertyName("tool_call_id")]
        public string? ToolCallId { get; set; }

        [JsonPropertyName("name")]
        public string? Name { get; set; }

        [JsonPropertyName("attachments")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<AiFileAttachment>? Attachments { get; set; }
    }

    /// <summary>
    /// OpenAI-format tool definition passed to Gemini or 9router.
    /// </summary>
    public sealed class AiToolDefinition
    {
        [JsonPropertyName("type")]
        public string Type { get; set; } = "function";

        [JsonPropertyName("function")]
        public AiToolFunctionSchema Function { get; set; } = new AiToolFunctionSchema();
    }

    public sealed class AiToolFunctionSchema
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;

        [JsonPropertyName("parameters")]
        public JsonElement Parameters { get; set; }
    }

    /// <summary>
    /// Unified request to AiGatewayClient supporting direct Google Gemini and 9router.
    /// </summary>
    public sealed class AiChatRequest
    {
        [JsonIgnore]
        internal string? CurrentGoal { get; set; }

        [JsonPropertyName("provider")]
        public string Provider { get; set; } = "9router";

        [JsonPropertyName("apiKey")]
        public string? ApiKey { get; set; }

        [JsonPropertyName("model")]
        public string? Model { get; set; }

        [JsonPropertyName("routerBaseUrl")]
        public string? RouterBaseUrl { get; set; }

        [JsonPropertyName("prompt")]
        public string? Prompt { get; set; }

        [JsonPropertyName("systemInstruction")]
        public string? SystemInstruction { get; set; }

        [JsonPropertyName("temperature")]
        public double? Temperature { get; set; }

        [JsonPropertyName("messages")]
        public List<AiChatMessage>? Messages { get; set; }

        [JsonPropertyName("tools")]
        public List<AiToolDefinition>? Tools { get; set; }

        [JsonPropertyName("files")]
        public List<AiFileAttachment>? Files { get; set; }

        [JsonPropertyName("imageBase64")]
        public string? ImageBase64 { get; set; }

        [JsonPropertyName("imageMime")]
        public string? ImageMime { get; set; }
    }

    /// <summary>
    /// Normalized response from Google Gemini or 9router.
    /// </summary>
    public sealed class AiChatResponse
    {
        [JsonIgnore]
        public int? InputTokens { get; set; }
        [JsonIgnore]
        public int? OutputTokens { get; set; }
        [JsonPropertyName("mediaWarnings")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public List<string>? MediaWarnings { get; set; }
        [JsonIgnore]
        internal JsonElement? GoogleParts { get; set; }
        [JsonPropertyName("wordLayoutId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? WordLayoutId { get; set; }

        [JsonPropertyName("excelSourceId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ExcelSourceId { get; set; }

        [JsonPropertyName("excelWriteId")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? ExcelWriteId { get; set; }

        [JsonPropertyName("officeIntent")]
        [JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)]
        public string? OfficeIntent { get; set; }

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("toolCalls")]
        public List<AiToolCall> ToolCalls { get; set; } = new List<AiToolCall>();

        [JsonPropertyName("model")]
        public string Model { get; set; } = string.Empty;

        [JsonPropertyName("provider")]
        public string Provider { get; set; } = string.Empty;
    }

    public sealed class AiWebLookupRequest
    {
        [JsonPropertyName("provider")]
        public string Provider { get; set; } = "google";

        [JsonPropertyName("routerBaseUrl")]
        public string? RouterBaseUrl { get; set; }

        [JsonPropertyName("apiKey")]
        public string? ApiKey { get; set; }

        [JsonPropertyName("model")]
        public string? Model { get; set; }

        [JsonPropertyName("query")]
        public string Query { get; set; } = string.Empty;

        [JsonPropertyName("systemInstruction")]
        public string? SystemInstruction { get; set; }
    }

    public sealed class AiGroundSource
    {
        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("url")]
        public string Url { get; set; } = string.Empty;
    }

    public sealed class AiWebLookupResponse
    {
        [JsonPropertyName("lookedUpAt")]
        public System.DateTimeOffset LookedUpAt { get; } = System.DateTimeOffset.UtcNow;

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("sources")]
        public List<AiGroundSource> Sources { get; set; } = new List<AiGroundSource>();

        [JsonPropertyName("model")]
        public string Model { get; set; } = string.Empty;
    }

    public sealed class AiModelsRequest
    {
        [JsonPropertyName("provider")]
        public string Provider { get; set; } = "9router";

        [JsonPropertyName("apiKey")]
        public string? ApiKey { get; set; }

        [JsonPropertyName("routerBaseUrl")]
        public string? RouterBaseUrl { get; set; }
    }

    public sealed class AiModelsResponse
    {
        [JsonPropertyName("models")]
        public List<string> Models { get; set; } = new List<string>();
    }
}
