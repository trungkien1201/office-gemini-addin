using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Blueprint
{
    public sealed class ParsedAdjustmentInfo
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
    }

    public sealed class BlueprintItemIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    /// <summary>
    /// Self-contained schedule item input DTO consumed by WeekBlueprintBuilder, LessonStrategyRegistry, and LessonPlanGeneratorV2.
    /// </summary>
    public sealed class BlueprintScheduleItemInput
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("scheduleItemId")]
        public string? ScheduleItemId { get; set; }

        [JsonPropertyName("teachingDate")]
        public string? TeachingDate { get; set; }

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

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
        public string? LessonType { get; set; }

        [JsonPropertyName("componentType")]
        public string? ComponentType { get; set; }

        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();

        [JsonPropertyName("rawAdjustment")]
        public string? RawAdjustment { get; set; }

        [JsonPropertyName("parsedAdjustments")]
        public ParsedAdjustmentInfo? ParsedAdjustments { get; set; }

        [JsonPropertyName("generationPolicy")]
        public string GenerationPolicy { get; set; } = "GENERATE";

        [JsonPropertyName("sourcePolicy")]
        public string SourcePolicy { get; set; } = "textbook";

        [JsonPropertyName("isSpecialist")]
        public bool IsSpecialist { get; set; }

        [JsonPropertyName("specialistReasonCode")]
        public string? SpecialistReasonCode { get; set; }

        [JsonPropertyName("specialistReasonMessage")]
        public string? SpecialistReasonMessage { get; set; }

        [JsonPropertyName("requiresInput")]
        public bool RequiresInput { get; set; }

        [JsonPropertyName("issues")]
        public List<BlueprintItemIssue> Issues { get; set; } = new List<BlueprintItemIssue>();
    }

    public sealed class ContentNotToRepeatItem
    {
        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("summary")]
        public string? Summary { get; set; }
    }

    public sealed class PartAllocation
    {
        [JsonPropertyName("itemId")]
        public string ItemId { get; set; } = string.Empty;

        [JsonPropertyName("partKey")]
        public string PartKey { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("sequenceIndex")]
        public int SequenceIndex { get; set; }

        [JsonPropertyName("totalParts")]
        public int TotalParts { get; set; }

        [JsonPropertyName("teachingDate")]
        public string? TeachingDate { get; set; }

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("schedulePeriod")]
        public int SchedulePeriod { get; set; }

        [JsonPropertyName("lessonType")]
        public string LessonType { get; set; } = "concept";

        [JsonPropertyName("previousPartKey")]
        public string? PreviousPartKey { get; set; }

        [JsonPropertyName("previousItemId")]
        public string? PreviousItemId { get; set; }

        [JsonPropertyName("contentNotToRepeat")]
        public List<ContentNotToRepeatItem> ContentNotToRepeat { get; set; } = new List<ContentNotToRepeatItem>();
    }

    public sealed class LessonDependencyNode
    {
        [JsonPropertyName("groupKey")]
        public string GroupKey { get; set; } = string.Empty;

        [JsonPropertyName("sequenceIndex")]
        public int SequenceIndex { get; set; } = 1;

        [JsonPropertyName("totalInGroup")]
        public int TotalInGroup { get; set; } = 1;

        [JsonPropertyName("partKey")]
        public string PartKey { get; set; } = "T1";

        [JsonPropertyName("previousPartKey")]
        public string? PreviousPartKey { get; set; }

        [JsonPropertyName("prerequisites")]
        public List<string> Prerequisites { get; set; } = new List<string>();

        [JsonPropertyName("dependsOn")]
        public List<string> DependsOn { get; set; } = new List<string>();

        [JsonPropertyName("continuityDirective")]
        public string? ContinuityDirective { get; set; }

        [JsonPropertyName("contentNotToRepeat")]
        public List<ContentNotToRepeatItem> ContentNotToRepeat { get; set; } = new List<ContentNotToRepeatItem>();
    }

    public sealed class LessonGroupBlueprint
    {
        [JsonPropertyName("groupKey")]
        public string GroupKey { get; set; } = string.Empty;

        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonIgnore]
        public string Subject
        {
            get => CanonicalSubject;
            set => CanonicalSubject = value;
        }

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("sharedContentSummary")]
        public string SharedContentSummary { get; set; } = string.Empty;

        [JsonPropertyName("previousPartKey")]
        public string? PreviousPartKey { get; set; }

        [JsonPropertyName("partAllocations")]
        public List<PartAllocation> PartAllocations { get; set; } = new List<PartAllocation>();

        [JsonPropertyName("items")]
        public List<BlueprintScheduleItemInput> Items { get; set; } = new List<BlueprintScheduleItemInput>();

        [JsonPropertyName("totalSessions")]
        public int TotalSessions => Items.Count;

        [JsonPropertyName("isMultiSession")]
        public bool IsMultiSession => Items.Count > 1;
    }

    public sealed class LessonGroupsBuildResult
    {
        [JsonPropertyName("lessonGroups")]
        public List<LessonGroupBlueprint> LessonGroups { get; set; } = new List<LessonGroupBlueprint>();

        [JsonPropertyName("dependencyGraph")]
        public Dictionary<string, LessonDependencyNode> DependencyGraph { get; set; } = new Dictionary<string, LessonDependencyNode>(StringComparer.Ordinal);
    }

    public sealed class BlueprintDateRange
    {
        [JsonPropertyName("startDate")]
        public string StartDate { get; set; } = string.Empty;

        [JsonPropertyName("endDate")]
        public string EndDate { get; set; } = string.Empty;

        [JsonPropertyName("headingYear")]
        public int HeadingYear { get; set; } = 2026;
    }

    public sealed class BlueprintProfileSnapshot
    {
        [JsonPropertyName("profileId")]
        public string ProfileId { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }

        [JsonPropertyName("className")]
        public string ClassName { get; set; } = string.Empty;

        [JsonPropertyName("school")]
        public string School { get; set; } = string.Empty;

        [JsonPropertyName("teacher")]
        public string Teacher { get; set; } = string.Empty;

        [JsonPropertyName("province")]
        public string Province { get; set; } = string.Empty;

        [JsonPropertyName("revision")]
        public int Revision { get; set; } = 1;
    }

    public sealed class SubjectKnowledgeOverview
    {
        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("totalPeriods")]
        public int TotalPeriods { get; set; }

        [JsonPropertyName("groups")]
        public List<string> Groups { get; set; } = new List<string>();
    }

    public sealed class ExcludedBlueprintItem
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("teachingDate")]
        public string? TeachingDate { get; set; }

        [JsonPropertyName("schedulePeriod")]
        public int SchedulePeriod { get; set; }

        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonPropertyName("originalSubject")]
        public string OriginalSubject { get; set; } = string.Empty;

        [JsonPropertyName("reasonCode")]
        public string ReasonCode { get; set; } = "SPECIALIST_TEACHER";

        [JsonPropertyName("reasonMessage")]
        public string ReasonMessage { get; set; } = "Tiết do giáo viên bộ môn phụ trách";
    }

    public sealed class UnresolvedBlueprintItem
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("issues")]
        public List<BlueprintItemIssue> Issues { get; set; } = new List<BlueprintItemIssue>();
    }

    public sealed class IntegrationRequirement
    {
        [JsonPropertyName("itemId")]
        public string ItemId { get; set; } = string.Empty;

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("teachingDate")]
        public string? TeachingDate { get; set; }

        [JsonPropertyName("schedulePeriod")]
        public int SchedulePeriod { get; set; }

        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("type")]
        public string Type { get; set; } = string.Empty;

        [JsonPropertyName("topic")]
        public string Topic { get; set; } = string.Empty;

        [JsonPropertyName("province")]
        public string? Province { get; set; }

        [JsonPropertyName("integrationPart")]
        public string? IntegrationPart { get; set; }
    }

    public sealed class RequiredTextbookResource
    {
        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("series")]
        public string? Series { get; set; }

        [JsonPropertyName("volume")]
        public int Volume { get; set; } = 1;

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }
    }

    public sealed class RequiredLocalResource
    {
        [JsonPropertyName("topic")]
        public string Topic { get; set; } = string.Empty;

        [JsonPropertyName("province")]
        public string? Province { get; set; }
    }

    public sealed class RequiredStemResource
    {
        [JsonPropertyName("topic")]
        public string Topic { get; set; } = string.Empty;

        [JsonPropertyName("integrationPart")]
        public string? IntegrationPart { get; set; }
    }

    public sealed class BlueprintRequiredResources
    {
        [JsonPropertyName("textbooks")]
        public List<RequiredTextbookResource> Textbooks { get; set; } = new List<RequiredTextbookResource>();

        [JsonPropertyName("localResources")]
        public List<RequiredLocalResource> LocalResources { get; set; } = new List<RequiredLocalResource>();

        [JsonPropertyName("stemResources")]
        public List<RequiredStemResource> StemResources { get; set; } = new List<RequiredStemResource>();

        [JsonPropertyName("libraryPolicies")]
        public List<string> LibraryPolicies { get; set; } = new List<string>();
    }

    public sealed class WeekBlueprint
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "week-blueprint-v2";

        [JsonPropertyName("weekId")]
        public string WeekId { get; set; } = string.Empty;

        [JsonPropertyName("weekNumber")]
        public int WeekNumber { get; set; } = 1;

        [JsonPropertyName("dateRange")]
        public BlueprintDateRange DateRange { get; set; } = new BlueprintDateRange();

        [JsonPropertyName("profileSnapshot")]
        public BlueprintProfileSnapshot? ProfileSnapshot { get; set; }

        [JsonPropertyName("scheduleRevision")]
        public int ScheduleRevision { get; set; } = 1;

        [JsonPropertyName("lessonGroups")]
        public List<LessonGroupBlueprint> LessonGroups { get; set; } = new List<LessonGroupBlueprint>();

        [JsonPropertyName("dependencyGraph")]
        public Dictionary<string, LessonDependencyNode> DependencyGraph { get; set; } = new Dictionary<string, LessonDependencyNode>(StringComparer.Ordinal);

        [JsonPropertyName("knowledgeMap")]
        public Dictionary<string, SubjectKnowledgeOverview> KnowledgeMap { get; set; } = new Dictionary<string, SubjectKnowledgeOverview>(StringComparer.OrdinalIgnoreCase);

        [JsonPropertyName("excludedItems")]
        public List<ExcludedBlueprintItem> ExcludedItems { get; set; } = new List<ExcludedBlueprintItem>();

        [JsonPropertyName("unresolvedItems")]
        public List<UnresolvedBlueprintItem> UnresolvedItems { get; set; } = new List<UnresolvedBlueprintItem>();

        [JsonPropertyName("requiredResources")]
        public BlueprintRequiredResources RequiredResources { get; set; } = new BlueprintRequiredResources();

        [JsonPropertyName("integrationRequirements")]
        public List<IntegrationRequirement> IntegrationRequirements { get; set; } = new List<IntegrationRequirement>();

        [JsonPropertyName("createdAt")]
        public string CreatedAt { get; set; } = DateTime.UtcNow.ToString("O");
    }

    public sealed class MultiSessionBlueprint
    {
        [JsonPropertyName("groupKey")]
        public string GroupKey { get; set; } = string.Empty;

        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("lessonPart")]
        public string LessonPart { get; set; } = "T1";

        [JsonPropertyName("sessionIndex")]
        public int SessionIndex { get; set; } = 1;

        [JsonPropertyName("totalSessions")]
        public int TotalSessions { get; set; } = 1;

        [JsonPropertyName("continuityDirective")]
        public string ContinuityDirective { get; set; } = string.Empty;

        [JsonPropertyName("contentNotToRepeat")]
        public List<string> ContentNotToRepeat { get; set; } = new List<string>();

        [JsonPropertyName("expectedFocus")]
        public string ExpectedFocus { get; set; } = "concept";

        [JsonPropertyName("homeworkRelationship")]
        public string HomeworkRelationship { get; set; } = string.Empty;
    }

    public sealed class LessonKnowledgeIdentity
    {
        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int Grade { get; set; } = 3;

        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;
    }

    public sealed class LessonKnowledgeMap
    {
        [JsonPropertyName("lessonIdentity")]
        public LessonKnowledgeIdentity LessonIdentity { get; set; } = new LessonKnowledgeIdentity();

        [JsonPropertyName("sections")]
        public List<string> Sections { get; set; } = new List<string>();

        [JsonPropertyName("learningContent")]
        public List<string> LearningContent { get; set; } = new List<string>();

        [JsonPropertyName("verifiedExercises")]
        public List<string> VerifiedExercises { get; set; } = new List<string>();

        [JsonPropertyName("verifiedReadings")]
        public List<string> VerifiedReadings { get; set; } = new List<string>();

        [JsonPropertyName("verifiedVisuals")]
        public List<string> VerifiedVisuals { get; set; } = new List<string>();

        [JsonPropertyName("rulesOrConcepts")]
        public List<string> RulesOrConcepts { get; set; } = new List<string>();

        [JsonPropertyName("sessionHints")]
        public List<string> SessionHints { get; set; } = new List<string>();

        [JsonPropertyName("sourceCoverage")]
        public List<string> SourceCoverage { get; set; } = new List<string>();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();
    }
}
