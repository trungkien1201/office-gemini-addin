using System.Collections.Generic;
using System.Text.Json.Serialization;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Qa
{
    public sealed class PreviousPartContext
    {
        [JsonPropertyName("lessonPart")]
        public string LessonPart { get; set; } = "T1";

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("summary")]
        public string Summary { get; set; } = string.Empty;

        [JsonPropertyName("activityTitles")]
        public List<string> ActivityTitles { get; set; } = new List<string>();

        [JsonPropertyName("activityBodyCorpus")]
        public string ActivityBodyCorpus { get; set; } = string.Empty;
    }

    public sealed class QaContext
    {
        public TeachingProfileV2? Profile { get; set; }
        public LessonDependencyNode? BlueprintNode { get; set; }
        public int? ExpectedDurationMinutes { get; set; }
        public List<PreviousPartContext> PreviousParts { get; set; } = new List<PreviousPartContext>();
    }

    public sealed class QaIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("severity")]
        public string Severity { get; set; } = "error";

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        [JsonPropertyName("activityId")]
        public string? ActivityId { get; set; }

        [JsonPropertyName("field")]
        public string? Field { get; set; }

        [JsonPropertyName("phrase")]
        public string? Phrase { get; set; }

        [JsonPropertyName("expression")]
        public string? Expression { get; set; }

        [JsonPropertyName("expectedResult")]
        public string? ExpectedResult { get; set; }

        [JsonPropertyName("canAutoRepair")]
        public bool CanAutoRepair { get; set; }
    }

    public sealed class QaStats
    {
        [JsonPropertyName("activityCount")]
        public int ActivityCount { get; set; }

        [JsonPropertyName("totalDuration")]
        public int TotalDuration { get; set; }

        [JsonPropertyName("expectedDuration")]
        public int ExpectedDuration { get; set; }

        [JsonPropertyName("genericErrorsCount")]
        public int GenericErrorsCount { get; set; }

        [JsonPropertyName("arithmeticErrorsCount")]
        public int ArithmeticErrorsCount { get; set; }

        [JsonPropertyName("placeholderErrorsCount")]
        public int PlaceholderErrorsCount { get; set; }

        [JsonPropertyName("duplicationErrorsCount")]
        public int DuplicationErrorsCount { get; set; }
    }

    public sealed class QaReport
    {
        [JsonPropertyName("passed")]
        public bool Passed { get; set; }

        [JsonIgnore]
        public bool IsValid => Passed;

        [JsonPropertyName("needsAiRepair")]
        public bool NeedsAiRepair { get; set; }

        [JsonPropertyName("errors")]
        public List<QaIssue> Errors { get; set; } = new List<QaIssue>();

        [JsonPropertyName("warnings")]
        public List<QaIssue> Warnings { get; set; } = new List<QaIssue>();

        [JsonPropertyName("appliedAutoFixes")]
        public List<string> AppliedAutoFixes { get; set; } = new List<string>();

        [JsonPropertyName("repairRoundsExecuted")]
        public int RepairRoundsExecuted { get; set; }

        [JsonPropertyName("stats")]
        public QaStats Stats { get; set; } = new QaStats();
    }
}
