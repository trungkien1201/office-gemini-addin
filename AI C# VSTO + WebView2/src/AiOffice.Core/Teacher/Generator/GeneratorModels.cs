using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Qa;

namespace AiOffice.Core.Teacher.Generator
{
    public sealed class SourcePageExcerpt
    {
        [JsonPropertyName("pageNumber")]
        public int PageNumber { get; set; }

        [JsonPropertyName("printedPageNumber")]
        public int? PrintedPageNumber { get; set; }

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;
    }

    /// <summary>
    /// Self-contained grounded textbook/source bundle DTO passed into LessonPlanGeneratorV2.
    /// </summary>
    public sealed class GeneratorSourceBundleInput
    {
        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("textbookId")]
        public string? TextbookId { get; set; }

        [JsonPropertyName("catalogLessonId")]
        public string? CatalogLessonId { get; set; }

        [JsonPropertyName("startPage")]
        public int? StartPage { get; set; }

        [JsonPropertyName("endPage")]
        public int? EndPage { get; set; }

        [JsonPropertyName("supplementalPolicy")]
        public string? SupplementalPolicy { get; set; }

        [JsonPropertyName("pageExcerpts")]
        public List<SourcePageExcerpt> PageExcerpts { get; set; } = new List<SourcePageExcerpt>();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();
    }

    public sealed class LessonCompetencyItem
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = "OBJ-1";

        [JsonPropertyName("category")]
        public string Category { get; set; } = "specific";

        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;
    }

    public sealed class LessonDifferentiationDocument
    {
        [JsonPropertyName("strugglingStudents")]
        public string StrugglingStudents { get; set; } = string.Empty;

        [JsonPropertyName("advancedStudents")]
        public string AdvancedStudents { get; set; } = string.Empty;
    }

    public sealed class LessonObjectivesDocument
    {
        [JsonPropertyName("generalCompetencies")]
        public List<string> GeneralCompetencies { get; set; } = new List<string>();

        [JsonPropertyName("specificCompetencies")]
        public List<string> SpecificCompetencies { get; set; } = new List<string>();

        [JsonPropertyName("qualities")]
        public List<string> Qualities { get; set; } = new List<string>();

        [JsonPropertyName("competencies")]
        public List<LessonCompetencyItem> Competencies { get; set; } = new List<LessonCompetencyItem>();

        [JsonPropertyName("differentiation")]
        public LessonDifferentiationDocument Differentiation { get; set; } = new LessonDifferentiationDocument();
    }

    public sealed class LessonMaterialsDocument
    {
        [JsonPropertyName("teacher")]
        public List<string> Teacher { get; set; } = new List<string>();

        [JsonPropertyName("students")]
        public List<string> Students { get; set; } = new List<string>();
    }

    public sealed class LessonActivityDocument
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = "ACT-1";

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonIgnore]
        public string Name
        {
            get => Title;
            set => Title = value;
        }

        [JsonPropertyName("phase")]
        public string Phase { get; set; } = string.Empty;

        [JsonPropertyName("durationMinutes")]
        public int DurationMinutes { get; set; } = 5;

        [JsonPropertyName("objective")]
        public string Objective { get; set; } = string.Empty;

        [JsonPropertyName("objectiveIds")]
        public List<string> ObjectiveIds { get; set; } = new List<string>();

        [JsonPropertyName("organization")]
        public string Organization { get; set; } = string.Empty;

        [JsonPropertyName("teacherActions")]
        public string TeacherActions { get; set; } = string.Empty;

        [JsonPropertyName("studentActions")]
        public string StudentActions { get; set; } = string.Empty;

        [JsonPropertyName("questions")]
        public List<string> Questions { get; set; } = new List<string>();

        [JsonPropertyName("product")]
        public string Product { get; set; } = string.Empty;

        [JsonIgnore]
        public string ExpectedProducts
        {
            get => Product;
            set => Product = value;
        }

        [JsonPropertyName("assessment")]
        public string Assessment { get; set; } = string.Empty;

        [JsonPropertyName("differentiationActions")]
        public string DifferentiationActions { get; set; } = string.Empty;

        [JsonPropertyName("isAiSupplemented")]
        public bool IsAiSupplemented { get; set; }
    }

    public sealed class LessonStrategyInfo
    {
        [JsonPropertyName("type")]
        public string Type { get; set; } = "concept";

        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;
    }

    public sealed class LessonBlueprintRef
    {
        [JsonPropertyName("groupKey")]
        public string? GroupKey { get; set; }

        [JsonPropertyName("sequenceIndex")]
        public int SequenceIndex { get; set; } = 1;

        [JsonPropertyName("totalInGroup")]
        public int TotalInGroup { get; set; } = 1;

        [JsonPropertyName("dependsOn")]
        public List<string> DependsOn { get; set; } = new List<string>();

        [JsonPropertyName("continuityDirective")]
        public string? ContinuityDirective { get; set; }
    }

    public sealed class LessonQaSummary
    {
        [JsonPropertyName("mathVerified")]
        public bool MathVerified { get; set; } = true;

        [JsonPropertyName("genericPhrasesClean")]
        public bool GenericPhrasesClean { get; set; } = true;

        [JsonPropertyName("durationVerified")]
        public bool DurationVerified { get; set; } = true;

        [JsonPropertyName("differentiationVerified")]
        public bool DifferentiationVerified { get; set; } = true;

        [JsonPropertyName("placeholdersClean")]
        public bool PlaceholdersClean { get; set; } = true;

        [JsonPropertyName("continuityVerified")]
        public bool ContinuityVerified { get; set; } = true;
    }

    public sealed class LessonPlanMetadata
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "lesson-plan-v2";

        [JsonPropertyName("provider")]
        public string Provider { get; set; } = "9router";

        [JsonPropertyName("model")]
        public string Model { get; set; } = "gemini-2.5-flash";

        [JsonPropertyName("scheduleItemId")]
        public string ScheduleItemId { get; set; } = string.Empty;

        [JsonPropertyName("teacherName")]
        public string TeacherName { get; set; } = string.Empty;

        [JsonPropertyName("schoolName")]
        public string SchoolName { get; set; } = string.Empty;

        [JsonPropertyName("className")]
        public string ClassName { get; set; } = string.Empty;

        [JsonPropertyName("locality")]
        public string Locality { get; set; } = string.Empty;

        [JsonPropertyName("generatedAt")]
        public string GeneratedAt { get; set; } = DateTime.UtcNow.ToString("O");

        [JsonPropertyName("repairCount")]
        public int RepairCount { get; set; }

        [JsonPropertyName("aiRepairAttempted")]
        public bool AiRepairAttempted { get; set; }

        [JsonPropertyName("aiGenerated")]
        public bool AiGenerated { get; set; }

        [JsonPropertyName("groundingMode")]
        public string GroundingMode { get; set; } = "curriculum_ai";

        [JsonPropertyName("qaSummary")]
        public LessonQaSummary QaSummary { get; set; } = new LessonQaSummary();
    }

    /// <summary>
    /// Structured Lesson Plan V2 document schema.
    /// </summary>
    public sealed class LessonPlanDocument
    {
        private static readonly string DefaultAdjustmentLines = new string('.', 95) + "\n" + new string('.', 95);

        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "lesson-plan-v2";

        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int Grade { get; set; } = 3;

        [JsonPropertyName("className")]
        public string ClassName { get; set; } = string.Empty;

        [JsonPropertyName("schoolYear")]
        public string SchoolYear { get; set; } = "2026-2027";

        [JsonPropertyName("bookSeriesId")]
        public string BookSeriesId { get; set; } = string.Empty;

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("lessonType")]
        public string LessonType { get; set; } = "concept";

        [JsonPropertyName("durationMinutes")]
        public int DurationMinutes { get; set; } = 35;

        [JsonPropertyName("schedulePeriod")]
        public int? SchedulePeriod { get; set; }

        [JsonPropertyName("teachingDate")]
        public string? TeachingDate { get; set; }

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("strategy")]
        public LessonStrategyInfo Strategy { get; set; } = new LessonStrategyInfo();

        [JsonPropertyName("blueprintRef")]
        public LessonBlueprintRef? BlueprintRef { get; set; }

        [JsonPropertyName("objectives")]
        public LessonObjectivesDocument Objectives { get; set; } = new LessonObjectivesDocument();

        [JsonPropertyName("materials")]
        public LessonMaterialsDocument Materials { get; set; } = new LessonMaterialsDocument();

        [JsonPropertyName("activities")]
        public List<LessonActivityDocument> Activities { get; set; } = new List<LessonActivityDocument>();

        [JsonPropertyName("postLessonAdjustment")]
        public string PostLessonAdjustment { get; set; } = DefaultAdjustmentLines;

        [JsonPropertyName("metadata")]
        public LessonPlanMetadata Metadata { get; set; } = new LessonPlanMetadata();
    }

    public sealed class LessonAiCallOptions
    {
        public string? Provider { get; set; }
        public string? Model { get; set; }
        public string? ApiKey { get; set; }
        public string? RouterBaseUrl { get; set; }
        public double Temperature { get; set; } = 0.25;
    }

    public interface ILessonAiClient
    {
        Task<string> GenerateAsync(
            string prompt,
            string systemInstruction,
            LessonAiCallOptions? options = null,
            CancellationToken cancellationToken = default);
    }

    public sealed class DelegateLessonAiClient : ILessonAiClient
    {
        private readonly Func<string, string, LessonAiCallOptions?, CancellationToken, Task<string>> _handler;

        public DelegateLessonAiClient(Func<string, string, CancellationToken, Task<string>> handler)
        {
            if (handler == null) throw new ArgumentNullException(nameof(handler));
            _handler = (prompt, sys, _, ct) => handler(prompt, sys, ct);
        }

        public DelegateLessonAiClient(Func<string, string, LessonAiCallOptions?, CancellationToken, Task<string>> handler)
        {
            _handler = handler ?? throw new ArgumentNullException(nameof(handler));
        }

        public Task<string> GenerateAsync(
            string prompt,
            string systemInstruction,
            LessonAiCallOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            return _handler(prompt, systemInstruction, options, cancellationToken);
        }
    }

    public sealed class LessonGenerationOptions
    {
        public string? Provider { get; set; }
        public string? Model { get; set; }
        public string? ApiKey { get; set; }
        public string? RouterBaseUrl { get; set; }
        public double Temperature { get; set; } = 0.25;
        public double RepairTemperature { get; set; } = 0.15;
        public bool UseSynthetic { get; set; }
        public bool AllowSyntheticFallback { get; set; }
        public string? SourcePagesText { get; set; }
        public List<PreviousPartContext> PreviousSessionSummaries { get; set; } = new List<PreviousPartContext>();
        public LessonPlanDocument? MockPlan { get; set; }
        public bool GenerateDocxBytes { get; set; }
    }

    public sealed class GeneratedLessonPlanDto
    {
        [JsonPropertyName("plan")]
        public LessonPlanDocument Plan { get; set; } = new LessonPlanDocument();

        [JsonPropertyName("qaReport")]
        public QaReport QaReport { get; set; } = new QaReport();

        [JsonPropertyName("repairRounds")]
        public int RepairRounds { get; set; }

        [JsonPropertyName("aiRepairUsed")]
        public bool AiRepairUsed { get; set; }

        [JsonPropertyName("promptUsed")]
        public string PromptUsed { get; set; } = string.Empty;

        [JsonIgnore]
        public byte[]? DocxBytes { get; set; }
    }
}
