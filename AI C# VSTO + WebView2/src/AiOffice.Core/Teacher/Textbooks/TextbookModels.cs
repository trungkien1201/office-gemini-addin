using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Structured exception raised by textbook validation, extraction, OCR, QA, or indexing pipelines.
    /// </summary>
    public sealed class TextbookException : Exception
    {
        public string Code { get; }
        public IReadOnlyList<TextbookQaIssue>? FatalErrors { get; }

        public TextbookException(
            string code,
            string message,
            Exception? innerException = null,
            IReadOnlyList<TextbookQaIssue>? fatalErrors = null)
            : base(message, innerException)
        {
            Code = string.IsNullOrWhiteSpace(code) ? "TEXTBOOK_ERROR" : code;
            FatalErrors = fatalErrors;
        }
    }

    public sealed class ExtractedPdfImage
    {
        public byte[] Bytes { get; set; } = Array.Empty<byte>();
        public string MimeType { get; set; } = "image/png";
        public int Width { get; set; }
        public int Height { get; set; }
    }

    public sealed class PdfPageExtractionResult
    {
        public int PageNumber { get; set; }
        public string RawText { get; set; } = string.Empty;
        public string NormalizedText { get; set; } = string.Empty;
        public int TextLength { get; set; }
        public bool HasText { get; set; }
        public bool HasImages { get; set; }
        public int ImageCount { get; set; }
        public bool HasGarbledText { get; set; }
        public ExtractedPdfImage? PrimaryImage { get; set; }
    }

    public sealed class OcrInput
    {
        public int PageNumber { get; set; }
        public string? ImagePath { get; set; }
        public byte[]? ImageBytes { get; set; }
        public string ImageMimeType { get; set; } = "image/png";
    }

    public sealed class OcrResult
    {
        public string Text { get; set; } = string.Empty;
        public string Method { get; set; } = "none";
        public double? Confidence { get; set; }
        public bool NeedsReview { get; set; }
        public List<string> Warnings { get; set; } = new List<string>();
    }

    public sealed class OcrOptions
    {
        public int MinUsableChars { get; set; } = 25;
        public IOcrProvider? OcrProvider { get; set; }
        public string Provider { get; set; } = "9router";
        public string? ApiKey { get; set; }
        public string? Model { get; set; }
        public string? RouterBaseUrl { get; set; }
        public double Temperature { get; set; } = 0.0;
        public Func<OcrInput, System.Threading.CancellationToken, System.Threading.Tasks.Task<OcrResult>>? MockAiResponder { get; set; }
    }

    public sealed class TextbookPageMetadata
    {
        [JsonPropertyName("extractionMethod")]
        public string ExtractionMethod { get; set; } = "none";

        [JsonPropertyName("nativeTextLength")]
        public int NativeTextLength { get; set; }

        [JsonPropertyName("searchableTextLength")]
        public int SearchableTextLength { get; set; }

        [JsonPropertyName("ocrUsed")]
        public bool OcrUsed { get; set; }

        [JsonPropertyName("ocrConfidence")]
        public double? OcrConfidence { get; set; }

        [JsonPropertyName("ocrNeedsReview")]
        public bool OcrNeedsReview { get; set; }

        [JsonPropertyName("imageRendered")]
        public bool ImageRendered { get; set; }

        [JsonPropertyName("hasImages")]
        public bool HasImages { get; set; }

        [JsonPropertyName("imageCount")]
        public int ImageCount { get; set; }

        [JsonPropertyName("needsReview")]
        public bool NeedsReview { get; set; }

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();
    }

    public sealed class TextbookQaIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("pageNumber")]
        public int? PageNumber { get; set; }

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    public sealed class TextbookQaResult
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("fatalErrors")]
        public List<TextbookQaIssue> FatalErrors { get; set; } = new List<TextbookQaIssue>();

        [JsonPropertyName("warnings")]
        public List<TextbookQaIssue> Warnings { get; set; } = new List<TextbookQaIssue>();
    }

    public sealed class TextbookQaOptions
    {
        public int MinCharsPerUsablePage { get; set; } = 15;
        public double MaxEmptyPageRatioForWarning { get; set; } = 0.50;
    }

    public sealed class TextbookIndexWarning
    {
        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("warning")]
        public string Warning { get; set; } = string.Empty;
    }

    public sealed class TextbookIndexOptions
    {
        public int MinUsableChars { get; set; } = 25;
        public int MinCharsPerUsablePage { get; set; } = 15;
        public double MaxEmptyPageRatioForWarning { get; set; } = 0.50;
        public bool RenderImages { get; set; }
        public IOcrProvider? OcrProvider { get; set; }
        public OcrOptions? OcrOptions { get; set; }
        public Action<int, string>? ProgressCallback { get; set; }
        public Func<int, byte[]?>? PageImageBytesProvider { get; set; }
        public Func<IReadOnlyList<TextbookPageRecord>, int, TextbookQaResult>? CustomFinalQaValidator { get; set; }
    }

    public sealed class TextbookIndexResult
    {
        [JsonPropertyName("textbookId")]
        public string TextbookId { get; set; } = string.Empty;

        [JsonPropertyName("status")]
        public string Status { get; set; } = "indexed";

        [JsonPropertyName("pageCount")]
        public int PageCount { get; set; }

        [JsonPropertyName("textPages")]
        public int TextPages { get; set; }

        [JsonPropertyName("ocrPages")]
        public int OcrPages { get; set; }

        [JsonPropertyName("emptyPages")]
        public int EmptyPages { get; set; }

        [JsonPropertyName("imagePages")]
        public int ImagePages { get; set; }

        [JsonPropertyName("indexRevision")]
        public int IndexRevision { get; set; }

        [JsonPropertyName("warnings")]
        public List<TextbookIndexWarning> Warnings { get; set; } = new List<TextbookIndexWarning>();

        [JsonPropertyName("startedAt")]
        public string StartedAt { get; set; } = string.Empty;

        [JsonPropertyName("completedAt")]
        public string CompletedAt { get; set; } = string.Empty;

        [JsonPropertyName("indexerVersion")]
        public string IndexerVersion { get; set; } = "1.0.0";
    }
}
