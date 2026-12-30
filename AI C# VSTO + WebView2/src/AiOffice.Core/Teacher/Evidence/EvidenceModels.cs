using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Understanding;

namespace AiOffice.Core.Teacher.Evidence
{
    public sealed class EvidenceException : Exception
    {
        public string Code { get; }

        public EvidenceException(string code, string message, Exception? innerException = null)
            : base(message, innerException)
        {
            Code = string.IsNullOrWhiteSpace(code) ? "EVIDENCE_ERROR" : code;
        }
    }

    public enum EvidenceSourceMode
    {
        GroundedPages,
        ManualOnly,
        MissingSource
    }

    public static class EvidenceSourceModeExtensions
    {
        public static string ToWireString(this EvidenceSourceMode mode)
        {
            switch (mode)
            {
                case EvidenceSourceMode.ManualOnly:
                    return "manual_only";
                case EvidenceSourceMode.MissingSource:
                    return "missing_source";
                default:
                    return "grounded_pages";
            }
        }
    }

    public sealed class EvidenceLessonIdentity
    {
        [JsonPropertyName("textbookId")]
        public string TextbookId { get; set; } = string.Empty;

        [JsonPropertyName("catalogLessonId")]
        public string CatalogLessonId { get; set; } = string.Empty;

        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int Grade { get; set; }

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("bookSeriesId")]
        public string BookSeriesId { get; set; } = string.Empty;

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }
    }

    public sealed class EvidencePageRange
    {
        [JsonPropertyName("startPage")]
        public int StartPage { get; set; } = 1;

        [JsonPropertyName("endPage")]
        public int EndPage { get; set; } = 1;
    }

    public sealed class EvidencePageItem
    {
        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("printedPageNumber")]
        public int? PrintedPageNumber { get; set; }

        [JsonPropertyName("understandingVersion")]
        public string UnderstandingVersion { get; set; } = "v1";

        [JsonPropertyName("headings")]
        public List<string> Headings { get; set; } = new List<string>();

        [JsonPropertyName("textSummary")]
        public string TextSummary { get; set; } = string.Empty;

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();
    }

    public sealed class VerifiedExercise
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("label")]
        public string Label { get; set; } = string.Empty;

        [JsonPropertyName("prompt")]
        public string Prompt { get; set; } = string.Empty;

        [JsonPropertyName("subQuestions")]
        public List<string> SubQuestions { get; set; } = new List<string>();

        [JsonPropertyName("hasVisual")]
        public bool HasVisual { get; set; }

        [JsonPropertyName("visualRefs")]
        public List<string> VisualRefs { get; set; } = new List<string>();
    }

    public sealed class VerifiedReading
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("type")]
        public string Type { get; set; } = "paragraph";

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;
    }

    public sealed class VerifiedVisual
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("type")]
        public string Type { get; set; } = "illustration";

        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;

        [JsonPropertyName("pedagogicalRole")]
        public string PedagogicalRole { get; set; } = "supporting_context";

        [JsonPropertyName("labels")]
        public List<string> Labels { get; set; } = new List<string>();

        [JsonPropertyName("bbox")]
        public VisualBoundingBox? Bbox { get; set; }

        [JsonPropertyName("confidence")]
        public double? Confidence { get; set; }
    }

    public sealed class EvidenceFtsHit
    {
        [JsonPropertyName("pageId")]
        public string PageId { get; set; } = string.Empty;

        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("safeSnippet")]
        public string SafeSnippet { get; set; } = string.Empty;

        [JsonPropertyName("inLessonRange")]
        public bool InLessonRange { get; set; }
    }

    public sealed class LessonEvidencePack
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "evidence-v1";

        [JsonIgnore]
        public EvidenceSourceMode EvidenceMode { get; set; } = EvidenceSourceMode.GroundedPages;

        [JsonPropertyName("evidenceMode")]
        public string EvidenceModeCode => EvidenceMode.ToWireString();

        [JsonPropertyName("lessonIdentity")]
        public EvidenceLessonIdentity LessonIdentity { get; set; } = new EvidenceLessonIdentity();

        [JsonPropertyName("pageRange")]
        public EvidencePageRange PageRange { get; set; } = new EvidencePageRange();

        [JsonPropertyName("pages")]
        public List<EvidencePageItem> Pages { get; set; } = new List<EvidencePageItem>();

        [JsonPropertyName("verifiedExercises")]
        public List<VerifiedExercise> VerifiedExercises { get; set; } = new List<VerifiedExercise>();

        [JsonPropertyName("verifiedReadings")]
        public List<VerifiedReading> VerifiedReadings { get; set; } = new List<VerifiedReading>();

        [JsonPropertyName("verifiedVisuals")]
        public List<VerifiedVisual> VerifiedVisuals { get; set; } = new List<VerifiedVisual>();

        [JsonPropertyName("ftsHits")]
        public List<EvidenceFtsHit> FtsHits { get; set; } = new List<EvidenceFtsHit>();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();

        [JsonPropertyName("corpusHash")]
        public string CorpusHash { get; set; } = string.Empty;
    }

    public sealed class EvidencePackBuildRequest
    {
        public CatalogLessonRecord? CatalogLesson { get; set; }
        public TextbookRecord? Textbook { get; set; }
        public string? TextbookId { get; set; }
        public string? CatalogLessonId { get; set; }
        public string? CanonicalSubject { get; set; }
        public string? Subject { get; set; }
        public int? Grade { get; set; }
        public int? Volume { get; set; }
        public string? BookSeriesId { get; set; }
        public string? Title { get; set; }
        public string? LessonPart { get; set; }
        public int? StartPage { get; set; }
        public int? EndPage { get; set; }
        public EvidenceSourceMode? Mode { get; set; }
        public bool RequireUnderstandingReady { get; set; }
        public bool AllowLegacyTextGrounding { get; set; }
        public bool AllowMissingSource { get; set; }
        public bool IncludeFtsHits { get; set; } = true;
        public string? FtsQuery { get; set; }
        public int FtsLimit { get; set; } = 10;
        public string? ManualNotes { get; set; }
        public string? MissingSourceReason { get; set; }
    }

    public sealed class EvidencePackValidationResult
    {
        public bool Success { get; set; }
        public LessonEvidencePack? Data { get; set; }
        public List<string> Errors { get; set; } = new List<string>();
    }

    public sealed class SourceReferenceInput
    {
        public int PdfPage { get; set; }
        public string SourceType { get; set; } = "text";
        public string? EvidenceId { get; set; }
        public string? Evidence { get; set; }
        public string? Quote { get; set; }
        public string? Note { get; set; }
    }

    public sealed class LessonActivityInput
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string TeacherActions { get; set; } = string.Empty;
        public string StudentActions { get; set; } = string.Empty;
        public List<string> Questions { get; set; } = new List<string>();
        public string ExpectedProducts { get; set; } = string.Empty;
        public bool IsAiSupplemented { get; set; }
        public List<SourceReferenceInput> SourceReferences { get; set; } = new List<SourceReferenceInput>();
    }

    public sealed class LessonIdentityInput
    {
        public string? Subject { get; set; }
        public int? Grade { get; set; }
        public int? Volume { get; set; }
        public string? BookSeriesId { get; set; }
        public string? LessonTitle { get; set; }
    }

    public sealed class LessonPlanVerificationInput
    {
        public LessonIdentityInput? Identity { get; set; }
        public List<LessonActivityInput> Activities { get; set; } = new List<LessonActivityInput>();
        public string? RawPlanText { get; set; }
    }

    public sealed class GroundingVerificationOptions
    {
        public bool CheckProsePageCitations { get; set; } = true;
        public bool CheckIdentityConsistency { get; set; } = true;
        public bool CheckUnsupportedNumbersAndEntities { get; set; } = true;
        public bool StrictUnsupportedEntities { get; set; }
    }

    public sealed class GroundingIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("activityId")]
        public string? ActivityId { get; set; }

        [JsonPropertyName("pageNumber")]
        public int? PageNumber { get; set; }

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    public sealed class DeterministicGroundingResult
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("fatalErrors")]
        public List<GroundingIssue> FatalErrors { get; set; } = new List<GroundingIssue>();

        [JsonPropertyName("warnings")]
        public List<GroundingIssue> Warnings { get; set; } = new List<GroundingIssue>();
    }

    public sealed class HallucinationItem
    {
        [JsonPropertyName("activityId")]
        public string? ActivityId { get; set; }

        [JsonPropertyName("claim")]
        public string? Claim { get; set; }

        [JsonPropertyName("reason")]
        public string? Reason { get; set; }
    }

    public sealed class LlmGroundingOptions
    {
        public string Provider { get; set; } = "9router";
        public string? ApiKey { get; set; }
        public string? Model { get; set; }
        public string? RouterBaseUrl { get; set; }
        public Func<string, LessonPlanVerificationInput, LessonEvidencePack, CancellationToken, Task<string>>? MockAiResponder { get; set; }
    }

    public sealed class LlmGroundingVerificationResult
    {
        [JsonPropertyName("isGrounded")]
        public bool IsGrounded { get; set; }

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; }

        [JsonPropertyName("hallucinations")]
        public List<HallucinationItem> Hallucinations { get; set; } = new List<HallucinationItem>();

        [JsonPropertyName("recommendation")]
        public string Recommendation { get; set; } = "REVIEW";

        [JsonPropertyName("verificationFailed")]
        public bool VerificationFailed { get; set; }

        [JsonPropertyName("code")]
        public string? Code { get; set; }
    }
}
