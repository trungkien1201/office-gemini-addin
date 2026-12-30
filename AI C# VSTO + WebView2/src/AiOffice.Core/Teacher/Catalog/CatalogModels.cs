using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Catalog
{
    public sealed class CatalogException : Exception
    {
        public string Code { get; }
        public IReadOnlyList<CatalogQaIssue>? Details { get; }

        public CatalogException(
            string code,
            string message,
            Exception? innerException = null,
            IReadOnlyList<CatalogQaIssue>? details = null)
            : base(message, innerException)
        {
            Code = string.IsNullOrWhiteSpace(code) ? "CATALOG_ERROR" : code;
            Details = details;
        }
    }

    public sealed class ParsedLessonHeading
    {
        public bool IsHeading { get; set; }
        public string HeadingType { get; set; } = "lesson";
        public int? LessonNumber { get; set; }
        public string RawNumber { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string NormalizedTitle { get; set; } = string.Empty;
        public string RawHeading { get; set; } = string.Empty;
    }

    public sealed class TocEntry
    {
        public int? LessonNumber { get; set; }
        public string RawNumber { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string NormalizedTitle { get; set; } = string.Empty;
        public int PrintedPage { get; set; }
        public int TocPageNumber { get; set; }
    }

    public sealed class TableOfContentsResult
    {
        public HashSet<int> TocPages { get; set; } = new HashSet<int>();
        public List<TocEntry> TocEntries { get; set; } = new List<TocEntry>();
    }

    public sealed class LessonEvidenceInfo
    {
        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("headingLine")]
        public string HeadingLine { get; set; } = string.Empty;

        [JsonPropertyName("corroboratedByToc")]
        public bool CorroboratedByToc { get; set; }
    }

    public sealed class LessonCandidate
    {
        public int? LessonNumber { get; set; }
        public string RawNumber { get; set; } = string.Empty;
        public string Title { get; set; } = string.Empty;
        public string NormalizedTitle { get; set; } = string.Empty;
        public string? UnitTitle { get; set; }
        public int StartPage { get; set; }
        public int EndPage { get; set; }
        public LessonEvidenceInfo Evidence { get; set; } = new LessonEvidenceInfo();
        public bool CorroboratedByToc { get; set; }
        public double Confidence { get; set; } = 0.85;
        public string DetectionMethod { get; set; } = "heading";
    }

    public sealed class CatalogQaIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    public sealed class CatalogQaStats
    {
        [JsonPropertyName("totalLessons")]
        public int TotalLessons { get; set; }

        [JsonPropertyName("pageCount")]
        public int PageCount { get; set; }
    }

    public sealed class CatalogQaResult
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("fatalErrors")]
        public List<CatalogQaIssue> FatalErrors { get; set; } = new List<CatalogQaIssue>();

        [JsonPropertyName("warnings")]
        public List<CatalogQaIssue> Warnings { get; set; } = new List<CatalogQaIssue>();

        [JsonPropertyName("stats")]
        public CatalogQaStats Stats { get; set; } = new CatalogQaStats();
    }

    public sealed class LessonQaEntry
    {
        public string? Title { get; set; }
        public string? NormalizedTitle { get; set; }
        public int? LessonNumber { get; set; }
        public double StartPage { get; set; }
        public double EndPage { get; set; }
        public double? Confidence { get; set; }
        public bool HasEvidence { get; set; }
        public double? EvidencePageNumber { get; set; }
    }

    public sealed class CatalogBuildOptions
    {
        public bool AllowEmpty { get; set; }
    }

    public sealed class CatalogBuildResult
    {
        public bool Success { get; set; }
        public bool CatalogUsable { get; set; }
        public string TextbookId { get; set; } = string.Empty;
        public int Revision { get; set; }
        public int TotalLessons { get; set; }
        public CatalogQaResult Qa { get; set; } = new CatalogQaResult();
        public CatalogQaResult DetectionQa { get; set; } = new CatalogQaResult();
        public CatalogQaResult FinalCatalogQa { get; set; } = new CatalogQaResult();
        public List<CatalogLessonRecord> Lessons { get; set; } = new List<CatalogLessonRecord>();
    }

    public sealed class LessonMatchQuery
    {
        public string? LessonTitle { get; set; }
        public string? LessonPart { get; set; }
        public int? LessonNumber { get; set; }
    }

    public sealed class LessonMatchComponents
    {
        [JsonPropertyName("numberMatch")]
        public int NumberMatch { get; set; }

        [JsonPropertyName("textSimilarity")]
        public double TextSimilarity { get; set; }

        [JsonPropertyName("periodMatch")]
        public double PeriodMatch { get; set; }

        [JsonPropertyName("isConfirmed")]
        public bool IsConfirmed { get; set; }
    }

    public sealed class LessonMatchScoreResult
    {
        [JsonPropertyName("score")]
        public double Score { get; set; }

        [JsonPropertyName("components")]
        public LessonMatchComponents Components { get; set; } = new LessonMatchComponents();
    }

    public sealed class LessonGroundingRequest
    {
        public TeachingScheduleItemRecord? ScheduleItem { get; set; }
        public CatalogLessonRecord? Lesson { get; set; }
        public string? LessonId { get; set; }
        public TeachingProfileV2? Profile { get; set; }
        public string? ExplicitSeriesId { get; set; }
        public object? ExplicitGrade { get; set; }
        public int? ExpectedVolume { get; set; }
    }

    public sealed class LessonGroundingResult
    {
        public bool Valid { get; set; }
        public string? Code { get; set; }
        public string? Reason { get; set; }
        public CatalogLessonRecord? Lesson { get; set; }
        public TextbookRecord? Textbook { get; set; }
        public string? CanonicalSubject { get; set; }
        public int? Grade { get; set; }
        public string? BookSeriesId { get; set; }
        public int? CurrentRevision { get; set; }
    }

    public sealed class LessonResolveContext
    {
        public string? SeriesId { get; set; }
        public TeachingProfileV2? Profile { get; set; }
        public TeachingScheduleRecord? Schedule { get; set; }
        public object? Grade { get; set; }
        public int? Volume { get; set; }
    }

    public sealed class ResolvedTextbookInfo
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("bookSeriesId")]
        public string BookSeriesId { get; set; } = string.Empty;

        [JsonPropertyName("indexRevision")]
        public int IndexRevision { get; set; }
    }

    public sealed class LessonCandidateItem
    {
        [JsonPropertyName("lessonId")]
        public string LessonId { get; set; } = string.Empty;

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("textbookId")]
        public string TextbookId { get; set; } = string.Empty;

        [JsonPropertyName("textbookTitle")]
        public string TextbookTitle { get; set; } = string.Empty;

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("startPage")]
        public int StartPage { get; set; }

        [JsonPropertyName("endPage")]
        public int EndPage { get; set; }

        [JsonPropertyName("score")]
        public double Score { get; set; }

        [JsonPropertyName("status")]
        public string Status { get; set; } = "draft";

        [JsonPropertyName("isStale")]
        public bool IsStale { get; set; }
    }

    public sealed class CatalogDiagnostics
    {
        public int TotalCatalogLessons { get; set; }
        public int CurrentRevisionLessons { get; set; }
        public int StaleRevisionLessons { get; set; }
        public int RejectedLessons { get; set; }
        public int QaFailedTextbooks { get; set; }
    }

    public sealed class LessonResolveResult
    {
        public string? ItemId { get; set; }
        public bool Matched { get; set; }
        public bool IsSkipped { get; set; }
        public string Reason { get; set; } = string.Empty;
        public string Subject { get; set; } = string.Empty;
        public string CanonicalSubject { get; set; } = string.Empty;
        public string? LessonId { get; set; }
        public string? LessonTitle { get; set; }
        public double Confidence { get; set; }
        public string MatchMethod { get; set; } = "none";
        public bool RequiresConfirmation { get; set; }
        public bool IsAmbiguous { get; set; }
        public bool IsManualPreserved { get; set; }
        public ResolvedTextbookInfo? Textbook { get; set; }
        public string? TopCandidateTitle { get; set; }
        public double? TopCandidateScore { get; set; }
        public LessonMatchComponents? TopCandidateComponents { get; set; }
        public string? AmbiguousWithTitle { get; set; }
        public double? AmbiguousWithScore { get; set; }
        public int? StartPage { get; set; }
        public int? EndPage { get; set; }
        public List<LessonCandidateItem> Candidates { get; set; } = new List<LessonCandidateItem>();
        public CatalogDiagnostics? CatalogDiagnostics { get; set; }
        public List<string>? QaErrors { get; set; }
        public LessonGroundingResult? Grounding { get; set; }
    }

    public sealed class ScheduleResolveOptions
    {
        public string? SeriesId { get; set; }
        public object? Grade { get; set; }
        public int? Volume { get; set; }
        public TeachingProfileV2? Profile { get; set; }
        public bool Force { get; set; }
    }

    public sealed class ScheduleResolveSummary
    {
        public int Total { get; set; }
        public int Eligible { get; set; }
        public int AutoMatched { get; set; }
        public int ReviewRequired { get; set; }
        public int Unresolved { get; set; }
        public int Skipped { get; set; }
        public int MatchedCount { get; set; }
        public int ReviewCount { get; set; }
        public int UnmatchedCount { get; set; }
        public int SpecialistSkippedCount { get; set; }
        public Dictionary<string, int> ReasonCounts { get; set; } = new Dictionary<string, int>(StringComparer.Ordinal);
        public List<LessonResolveResult> Results { get; set; } = new List<LessonResolveResult>();
    }
}
