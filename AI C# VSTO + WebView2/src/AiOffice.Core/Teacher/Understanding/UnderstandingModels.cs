using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Understanding
{
    public sealed class UnderstandingException : Exception
    {
        public string Code { get; }

        public UnderstandingException(string code, string message, Exception? innerException = null)
            : base(message, innerException)
        {
            Code = string.IsNullOrWhiteSpace(code) ? "UNDERSTANDING_ERROR" : code;
        }
    }

    public sealed class PageHeading
    {
        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("level")]
        public int Level { get; set; } = 1;

        [JsonPropertyName("sectionType")]
        public string SectionType { get; set; } = "other";
    }

    public sealed class PageContentBlock
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("type")]
        public string Type { get; set; } = "paragraph";

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;
    }

    public sealed class PageExercise
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("label")]
        public string Label { get; set; } = string.Empty;

        [JsonPropertyName("prompt")]
        public string Prompt { get; set; } = string.Empty;

        [JsonPropertyName("subQuestions")]
        public List<string> SubQuestions { get; set; } = new List<string>();

        [JsonPropertyName("visualDependency")]
        public bool VisualDependency { get; set; }

        [JsonPropertyName("visualRefs")]
        public List<string> VisualRefs { get; set; } = new List<string>();
    }

    public sealed class VisualBoundingBox
    {
        [JsonPropertyName("x")]
        public double X { get; set; }

        [JsonPropertyName("y")]
        public double Y { get; set; }

        [JsonPropertyName("width")]
        public double Width { get; set; }

        [JsonPropertyName("height")]
        public double Height { get; set; }
    }

    public sealed class PageVisualElement
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("type")]
        public string Type { get; set; } = "illustration";

        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;

        [JsonPropertyName("caption")]
        public string? Caption { get; set; }

        [JsonPropertyName("labels")]
        public List<string> Labels { get; set; } = new List<string>();

        [JsonPropertyName("pedagogicalRole")]
        public string PedagogicalRole { get; set; } = "supporting_context";

        [JsonPropertyName("bbox")]
        public VisualBoundingBox? Bbox { get; set; }

        [JsonPropertyName("confidence")]
        public double? Confidence { get; set; }
    }

    public sealed class PageUnderstandingV1
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "v1";

        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("printedPageNumber")]
        public int? PrintedPageNumber { get; set; }

        [JsonPropertyName("textbookId")]
        public string? TextbookId { get; set; }

        [JsonPropertyName("textbookIndexRevision")]
        public int? TextbookIndexRevision { get; set; }

        [JsonPropertyName("extractionMethod")]
        public string ExtractionMethod { get; set; } = "native";

        [JsonPropertyName("hasVisualTriggers")]
        public bool HasVisualTriggers { get; set; }

        [JsonPropertyName("visualRoutingReason")]
        public string? VisualRoutingReason { get; set; }

        [JsonPropertyName("nativeTextAvailable")]
        public bool NativeTextAvailable { get; set; }

        [JsonPropertyName("ocrUsed")]
        public bool OcrUsed { get; set; }

        [JsonPropertyName("visionUsed")]
        public bool VisionUsed { get; set; }

        [JsonPropertyName("provider")]
        public string? Provider { get; set; }

        [JsonPropertyName("model")]
        public string? Model { get; set; }

        [JsonPropertyName("needsReview")]
        public bool NeedsReview { get; set; }

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();

        [JsonPropertyName("visualSummary")]
        public string VisualSummary { get; set; } = string.Empty;

        [JsonPropertyName("headings")]
        public List<PageHeading> Headings { get; set; } = new List<PageHeading>();

        [JsonPropertyName("contentBlocks")]
        public List<PageContentBlock> ContentBlocks { get; set; } = new List<PageContentBlock>();

        [JsonPropertyName("exercises")]
        public List<PageExercise> Exercises { get; set; } = new List<PageExercise>();

        [JsonPropertyName("concepts")]
        public List<string> Concepts { get; set; } = new List<string>();

        [JsonPropertyName("mathExpressions")]
        public List<string> MathExpressions { get; set; } = new List<string>();

        [JsonPropertyName("diagrams")]
        public List<string> Diagrams { get; set; } = new List<string>();

        [JsonPropertyName("visualElements")]
        public List<PageVisualElement> VisualElements { get; set; } = new List<PageVisualElement>();
    }

    public sealed class PageUnderstandingValidationResult
    {
        public bool Success { get; set; }
        public PageUnderstandingV1? Data { get; set; }
        public List<string> Errors { get; set; } = new List<string>();
    }

    public sealed class VisualRoutingOptions
    {
        public int PageNumber { get; set; } = 1;
        public string Mode { get; set; } = "fast";
        public int ImageCount { get; set; }
        public bool HasImages { get; set; }
        public bool ImageAvailable { get; set; }
        public bool ImageSourceAvailable { get; set; }
        public bool HasMockAiResponse { get; set; }
        public string? PageImageBase64 { get; set; }
    }

    public sealed class VisualRoutingResult
    {
        public bool UseVision { get; set; }
        public string Reason { get; set; } = "no_visual_triggers";
        public List<string> Triggers { get; set; } = new List<string>();
        public double Confidence { get; set; }
    }

    public sealed class PageUnderstandingRequest
    {
        public int PageNumber { get; set; } = 1;
        public int? PrintedPageNumber { get; set; }
        public string? RawText { get; set; }
        public string? ImagePath { get; set; }
        public string? PdfPath { get; set; }
        public string? PageImageBase64 { get; set; }
        public string PageImageMime { get; set; } = "image/png";
        public string Mode { get; set; } = "fast";
        public string? TextbookId { get; set; }
        public int? TextbookIndexRevision { get; set; }
        public string ExtractionMethod { get; set; } = "native";
        public bool OcrUsed { get; set; }
        public bool HasImages { get; set; }
        public int ImageCount { get; set; }
        public VisualRoutingResult? Routing { get; set; }
        public string Provider { get; set; } = "9router";
        public string? ApiKey { get; set; }
        public string? Model { get; set; }
        public string? RouterBaseUrl { get; set; }
        public Func<string, string, CancellationToken, Task<string>>? MockAiResponder { get; set; }
    }

    public sealed class UnderstandPagesOptions
    {
        public string Mode { get; set; } = "fast";
        public bool ForceRefresh { get; set; }
        public string Provider { get; set; } = "9router";
        public string? ApiKey { get; set; }
        public string? Model { get; set; }
        public string? RouterBaseUrl { get; set; }
        public Func<string, string, CancellationToken, Task<string>>? MockAiResponder { get; set; }
        public Func<int, byte[]?>? PageImageBytesProvider { get; set; }
        public Action<int, string>? ProgressCallback { get; set; }
    }

    public sealed class UnderstandPagesResult
    {
        public string TextbookId { get; set; } = string.Empty;
        public string FinalStatus { get; set; } = "pending";
        public int ProcessedPages { get; set; }
        public int CacheHits { get; set; }
        public int AiCalls { get; set; }
        public int TotalPages { get; set; }
        public int Revision { get; set; }
        public List<PageUnderstandingRecord> Records { get; set; } = new List<PageUnderstandingRecord>();
    }
}
