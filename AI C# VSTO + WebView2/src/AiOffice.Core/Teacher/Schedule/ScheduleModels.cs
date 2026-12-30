using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Exception raised when schedule parsing fails with a structured error code.
    /// </summary>
    public sealed class ScheduleException : Exception
    {
        public string Code { get; }

        public ScheduleQaReport? QaReport { get; }

        public ScheduleException(string code, string message, Exception? innerException = null, ScheduleQaReport? qaReport = null)
            : base(message, innerException)
        {
            Code = code ?? "SCHEDULE_PARSE_ERROR";
            QaReport = qaReport;
        }
    }

    public sealed class SubjectNormalizationResult
    {
        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonPropertyName("originalSubject")]
        public string OriginalSubject { get; set; } = string.Empty;

        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();
    }

    public sealed class LessonNumberAndPartResult
    {
        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("normalizedTitle")]
        public string NormalizedTitle { get; set; } = string.Empty;
    }

    public sealed class ParsedAdjustment
    {
        [JsonPropertyName("type")]
        public string? Type { get; set; }

        [JsonPropertyName("topic")]
        public string Topic { get; set; } = string.Empty;

        [JsonPropertyName("integrationPart")]
        public string? IntegrationPart { get; set; }

        [JsonPropertyName("province")]
        public string? Province { get; set; }

        [JsonPropertyName("sourceRequired")]
        public bool SourceRequired { get; set; }

        [JsonPropertyName("raw")]
        public string? Raw { get; set; }
    }

    public sealed class SpecialistReason
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    public sealed class ScheduleIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        [JsonPropertyName("severity")]
        public string Severity { get; set; } = "warning";

        [JsonPropertyName("rowIndex")]
        public int? RowIndex { get; set; }
    }

    public sealed class LessonTypeResolution
    {
        [JsonPropertyName("lessonType")]
        public string LessonType { get; set; } = "concept";

        [JsonPropertyName("componentType")]
        public string ComponentType { get; set; } = "general";

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; } = 0.70;

        [JsonPropertyName("reason")]
        public string Reason { get; set; } = string.Empty;

        [JsonPropertyName("evidence")]
        public Dictionary<string, string> Evidence { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);
    }

    public sealed class NormalizedDateInfo
    {
        [JsonPropertyName("date")]
        public string Date { get; set; } = string.Empty;

        [JsonPropertyName("yearKnown")]
        public bool YearKnown { get; set; }

        [JsonPropertyName("rawDate")]
        public string RawDate { get; set; } = string.Empty;

        [JsonPropertyName("invalidDate")]
        public bool InvalidDate { get; set; }

        [JsonPropertyName("year")]
        public int? Year { get; set; }

        [JsonPropertyName("month")]
        public int? Month { get; set; }

        [JsonPropertyName("day")]
        public int? Day { get; set; }
    }

    public sealed class SpecialistDetectionResult
    {
        [JsonPropertyName("isSpecialist")]
        public bool IsSpecialist { get; set; }

        [JsonPropertyName("shouldGenerate")]
        public bool ShouldGenerate { get; set; }

        [JsonPropertyName("teacherType")]
        public string TeacherType { get; set; } = "homeroom";

        [JsonPropertyName("cleanTitle")]
        public string CleanTitle { get; set; } = string.Empty;
    }

    public sealed class NormalizedScheduleRow
    {
        [JsonPropertyName("date")]
        public string Date { get; set; } = string.Empty;

        [JsonPropertyName("dayOfWeek")]
        public string DayOfWeek { get; set; } = string.Empty;

        [JsonPropertyName("periodNumber")]
        public int? PeriodNumber { get; set; }

        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string LessonPart { get; set; } = string.Empty;

        [JsonPropertyName("adjustment")]
        public string Adjustment { get; set; } = string.Empty;

        [JsonPropertyName("teacherType")]
        public string TeacherType { get; set; } = "homeroom";

        [JsonPropertyName("isSpecialist")]
        public bool IsSpecialist { get; set; }

        [JsonPropertyName("shouldGenerate")]
        public bool ShouldGenerate { get; set; } = true;

        [JsonPropertyName("parseConfidence")]
        public double ParseConfidence { get; set; } = 1.0;

        [JsonPropertyName("rawText")]
        public string RawText { get; set; } = string.Empty;

        [JsonPropertyName("parseNotes")]
        public string ParseNotes { get; set; } = "{}";

        [JsonPropertyName("dateInfo")]
        public NormalizedDateInfo DateInfo { get; set; } = new NormalizedDateInfo();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();

        [JsonPropertyName("rawCells")]
        public List<string> RawCells { get; set; } = new List<string>();
    }

    public sealed class ScheduleItemV2
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("rawCells")]
        public List<string> RawCells { get; set; } = new List<string>();

        [JsonPropertyName("sourceTable")]
        public int SourceTable { get; set; }

        [JsonPropertyName("sourceRow")]
        public int SourceRow { get; set; }

        [JsonPropertyName("teachingDate")]
        public string TeachingDate { get; set; } = string.Empty;

        [JsonPropertyName("dayOfWeek")]
        public string DayOfWeek { get; set; } = string.Empty;

        [JsonPropertyName("schedulePeriod")]
        public int SchedulePeriod { get; set; } = 1;

        [JsonPropertyName("originalSubject")]
        public string OriginalSubject { get; set; } = string.Empty;

        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonPropertyName("originalLessonTitle")]
        public string OriginalLessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("normalizedLessonTitle")]
        public string NormalizedLessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("lessonType")]
        public string LessonType { get; set; } = "concept";

        [JsonPropertyName("componentType")]
        public string ComponentType { get; set; } = "general";

        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();

        [JsonPropertyName("rawAdjustments")]
        public string RawAdjustments { get; set; } = string.Empty;

        [JsonPropertyName("parsedAdjustments")]
        public ParsedAdjustment ParsedAdjustments { get; set; } = new ParsedAdjustment();

        [JsonPropertyName("generationPolicy")]
        public string GenerationPolicy { get; set; } = "GENERATE";

        [JsonPropertyName("sourcePolicy")]
        public string SourcePolicy { get; set; } = "textbook";

        [JsonPropertyName("teacherOwnership")]
        public string TeacherOwnership { get; set; } = "homeroom";

        [JsonPropertyName("shouldGenerate")]
        public bool ShouldGenerate { get; set; } = true;

        [JsonPropertyName("parseConfidence")]
        public double ParseConfidence { get; set; } = 0.95;

        [JsonPropertyName("parseReason")]
        public string ParseReason { get; set; } = string.Empty;

        [JsonPropertyName("classificationConfidence")]
        public double ClassificationConfidence { get; set; }

        [JsonPropertyName("classificationReason")]
        public string ClassificationReason { get; set; } = string.Empty;

        [JsonPropertyName("isSpecialist")]
        public bool IsSpecialist { get; set; }

        [JsonPropertyName("specialistReason")]
        public SpecialistReason? SpecialistReason { get; set; }

        [JsonPropertyName("requiresInput")]
        public bool RequiresInput { get; set; }

        [JsonPropertyName("issues")]
        public List<ScheduleIssue> Issues { get; set; } = new List<ScheduleIssue>();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();

        [JsonPropertyName("dateInfo")]
        public NormalizedDateInfo? DateInfo { get; set; }

        [JsonPropertyName("rawText")]
        public string RawText { get; set; } = string.Empty;
    }

    public sealed class ScheduleMetadata
    {
        [JsonPropertyName("weekNumber")]
        public int? WeekNumber { get; set; }

        [JsonPropertyName("startDate")]
        public string StartDate { get; set; } = string.Empty;

        [JsonPropertyName("endDate")]
        public string EndDate { get; set; } = string.Empty;

        [JsonPropertyName("headingYear")]
        public int? HeadingYear { get; set; }

        [JsonPropertyName("gradeHint")]
        public int? GradeHint { get; set; }

        [JsonPropertyName("className")]
        public string? ClassName { get; set; }

        [JsonPropertyName("teacherName")]
        public string? TeacherName { get; set; }

        [JsonPropertyName("warnings")]
        public List<ScheduleIssue> Warnings { get; set; } = new List<ScheduleIssue>();
    }

    public sealed class ScheduleColumnMap
    {
        public int DayCol { get; set; } = -1;
        public int DateCol { get; set; } = -1;
        public bool CombinedDayDate { get; set; }
        public int PeriodCol { get; set; } = -1;
        public int SubjectCol { get; set; } = -1;
        public int TitleCol { get; set; } = -1;
        public int AdjustmentCol { get; set; } = -1;
    }

    public sealed class ScheduleTableScore
    {
        public int Score { get; set; }
        public bool IsScheduleTable { get; set; }
        public int HeaderRowIndex { get; set; } = -1;
        public int HeaderEndRowIndex { get; set; } = -1;
        public ScheduleColumnMap? ColumnMap { get; set; }
    }

    public sealed class ScheduleDiagnostics
    {
        [JsonPropertyName("totalRows")]
        public int TotalRows { get; set; }

        [JsonPropertyName("specialistSkipped")]
        public int SpecialistSkipped { get; set; }

        [JsonPropertyName("processableCount")]
        public int ProcessableCount { get; set; }

        [JsonPropertyName("dailyDistribution")]
        public Dictionary<string, int> DailyDistribution { get; set; } = new Dictionary<string, int>(StringComparer.Ordinal);

        [JsonPropertyName("selectedTableIndex")]
        public int SelectedTableIndex { get; set; } = -1;

        [JsonPropertyName("totalTables")]
        public int TotalTables { get; set; }

        [JsonPropertyName("sourceFormat")]
        public string SourceFormat { get; set; } = "docx";

        [JsonPropertyName("pdfPages")]
        public int PdfPages { get; set; }

        [JsonPropertyName("totalLines")]
        public int TotalLines { get; set; }

        [JsonPropertyName("usedAiFallback")]
        public bool UsedAiFallback { get; set; }
    }

    public sealed class ScheduleQaStats
    {
        [JsonPropertyName("totalItems")]
        public int TotalItems { get; set; }

        [JsonPropertyName("specialistItems")]
        public int SpecialistItems { get; set; }

        [JsonPropertyName("processableItems")]
        public int ProcessableItems { get; set; }

        [JsonPropertyName("reviewItems")]
        public int ReviewItems { get; set; }

        [JsonPropertyName("averageConfidence")]
        public double AverageConfidence { get; set; }
    }

    public sealed class ScheduleQaReport
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("fatalErrors")]
        public List<ScheduleIssue> FatalErrors { get; set; } = new List<ScheduleIssue>();

        [JsonPropertyName("errors")]
        public List<ScheduleIssue> Errors { get; set; } = new List<ScheduleIssue>();

        [JsonPropertyName("warnings")]
        public List<ScheduleIssue> Warnings { get; set; } = new List<ScheduleIssue>();

        [JsonPropertyName("confidenceScore")]
        public double ConfidenceScore { get; set; }

        [JsonPropertyName("dailyPeriodGaps")]
        public Dictionary<string, List<int>> DailyPeriodGaps { get; set; } = new Dictionary<string, List<int>>(StringComparer.Ordinal);

        [JsonPropertyName("stats")]
        public ScheduleQaStats Stats { get; set; } = new ScheduleQaStats();
    }

    public sealed class ScheduleParseResult
    {
        [JsonPropertyName("success")]
        public bool Success { get; set; } = true;

        [JsonPropertyName("parserVersion")]
        public string ParserVersion { get; set; } = "schedule-parser-v2";

        [JsonPropertyName("schedule")]
        public ScheduleMetadata Schedule { get; set; } = new ScheduleMetadata();

        [JsonPropertyName("items")]
        public List<ScheduleItemV2> Items { get; set; } = new List<ScheduleItemV2>();

        [JsonPropertyName("diagnostics")]
        public ScheduleDiagnostics Diagnostics { get; set; } = new ScheduleDiagnostics();

        [JsonPropertyName("totalItems")]
        public int TotalItems { get; set; }

        [JsonPropertyName("specialistItems")]
        public int SpecialistItems { get; set; }

        [JsonPropertyName("processableItems")]
        public int ProcessableItems { get; set; }

        [JsonPropertyName("dailyCounts")]
        public Dictionary<string, int> DailyCounts { get; set; } = new Dictionary<string, int>(StringComparer.Ordinal);

        [JsonPropertyName("issues")]
        public List<ScheduleIssue> Issues { get; set; } = new List<ScheduleIssue>();

        [JsonPropertyName("qaReport")]
        public ScheduleQaReport? QaReport { get; set; }
    }

    public sealed class ScheduleParseOptions
    {
        public const long DefaultMaxInputBufferBytes = 50L * 1024 * 1024;
        public const long DefaultMaxDocumentXmlBytes = 20L * 1024 * 1024;

        public TeachingProfileV2? Profile { get; set; }

        public long MaxInputBufferSize { get; set; } = DefaultMaxInputBufferBytes;

        public long MaxDocumentXmlSize { get; set; } = DefaultMaxDocumentXmlBytes;

        public bool RunQa { get; set; } = true;

        public bool EnableAiFallback { get; set; } = true;

        public AiGatewayClient? AiClient { get; set; }

        public AiChatRequest? AiRequestTemplate { get; set; }

        /// <summary>
        /// Optional delegate used in tests or custom hosts to override AI PDF fallback calls.
        /// </summary>
        public Func<string, CancellationToken, Task<string>>? MockAiFallbackAsync { get; set; }
    }
}
