using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher.Blueprint;
using AiOffice.Core.Teacher.Catalog;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Evidence;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Schedule;

namespace AiOffice.Core.Teacher.Orchestrator
{
    public static class WeekRunStatuses
    {
        public const string Queued = "queued";
        public const string Parsing = "parsing";
        public const string Preflight = "preflight";
        public const string AwaitingDecisions = "awaiting_decisions";
        public const string SourceResolving = "source_resolving";
        public const string Blueprinting = "blueprinting";
        public const string Generating = "generating";
        public const string Exporting = "exporting";
        public const string Completed = "completed";
        public const string Partial = "partial";
        public const string Cancelled = "cancelled";
        public const string Failed = "failed";
    }

    public static class WeekRunStages
    {
        public const string Queued = "queued";
        public const string Parsing = "parsing";
        public const string Preflight = "preflight";
        public const string SourceResolving = "source_resolving";
        public const string Blueprinting = "blueprinting";
        public const string Generating = "generating";
        public const string Exporting = "exporting";
        public const string Completed = "completed";
        public const string Cancelled = "cancelled";
        public const string Error = "error";
    }

    public static class WeekRunItemStatuses
    {
        public const string Pending = "pending";
        public const string Skipped = "skipped";
        public const string AwaitingDecisions = "awaiting_decisions";
        public const string Resolved = "resolved";
        public const string Planned = "planned";
        public const string Generating = "generating";
        public const string Completed = "completed";
        public const string Failed = "failed";
        public const string Cancelled = "cancelled";
    }

    public sealed class WeekRunException : InvalidOperationException
    {
        public string Code { get; }

        public WeekRunException(string code, string message, Exception? innerException = null)
            : base(message, innerException)
        {
            Code = string.IsNullOrWhiteSpace(code) ? "WEEK_RUN_ERROR" : code;
        }
    }

    public sealed class PreflightOptions
    {
        public bool StrictSourceGating { get; set; }
        public bool AutoResolveSafeDefaults { get; set; }
        public bool RequireAnalyzedTemplates { get; set; }
        public IReadOnlyList<GenerationDecisionRecord>? ExistingDecisions { get; set; }
    }

    public sealed class PreflightCandidate
    {
        [JsonPropertyName("lessonId")]
        public string LessonId { get; set; } = string.Empty;

        [JsonPropertyName("textbookId")]
        public string TextbookId { get; set; } = string.Empty;

        [JsonPropertyName("textbookTitle")]
        public string TextbookTitle { get; set; } = string.Empty;

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("startPage")]
        public int StartPage { get; set; }

        [JsonPropertyName("endPage")]
        public int EndPage { get; set; }

        [JsonPropertyName("score")]
        public double Score { get; set; }

        [JsonPropertyName("status")]
        public string Status { get; set; } = string.Empty;
    }

    public sealed class PreflightIssue
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("severity")]
        public string Severity { get; set; } = "warning";

        [JsonPropertyName("category")]
        public string Category { get; set; } = "general";

        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("textbookId")]
        public string? TextbookId { get; set; }

        [JsonPropertyName("templateId")]
        public string? TemplateId { get; set; }

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;

        [JsonPropertyName("canAutoResolve")]
        public bool CanAutoResolve { get; set; }

        [JsonPropertyName("candidates")]
        public List<PreflightCandidate> Candidates { get; set; } = new List<PreflightCandidate>();
    }

    public sealed class SuggestedDecision
    {
        [JsonPropertyName("issueId")]
        public string IssueId { get; set; } = string.Empty;

        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("decisionType")]
        public string DecisionType { get; set; } = string.Empty;

        [JsonPropertyName("recommendedAction")]
        public string RecommendedAction { get; set; } = string.Empty;

        [JsonPropertyName("label")]
        public string Label { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }

        [JsonPropertyName("bookSeriesId")]
        public string? BookSeriesId { get; set; }

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("selectedLessonId")]
        public string? SelectedLessonId { get; set; }

        [JsonPropertyName("selectedTextbookId")]
        public string? SelectedTextbookId { get; set; }

        [JsonPropertyName("sourceMode")]
        public string? SourceMode { get; set; }

        [JsonPropertyName("libraryPolicy")]
        public string? LibraryPolicy { get; set; }
    }

    public sealed class PreflightResult
    {
        [JsonPropertyName("canProceedAutomatically")]
        public bool CanProceedAutomatically { get; set; }

        [JsonPropertyName("requiresDecisions")]
        public bool RequiresDecisions { get; set; }

        [JsonPropertyName("ready")]
        public bool Ready => CanProceedAutomatically && BlockingIssues.Count == 0;

        [JsonPropertyName("blockingIssues")]
        public List<PreflightIssue> BlockingIssues { get; set; } = new List<PreflightIssue>();

        [JsonPropertyName("repairableIssues")]
        public List<PreflightIssue> RepairableIssues { get; set; } = new List<PreflightIssue>();

        [JsonPropertyName("warnings")]
        public List<PreflightIssue> Warnings { get; set; } = new List<PreflightIssue>();

        [JsonPropertyName("suggestedDecisions")]
        public List<SuggestedDecision> SuggestedDecisions { get; set; } = new List<SuggestedDecision>();

        [JsonPropertyName("readyItemsCount")]
        public int ReadyItemsCount { get; set; }

        [JsonPropertyName("skippedSpecialistCount")]
        public int SkippedSpecialistCount { get; set; }
    }

    public sealed class SourceResolveOptions
    {
        public bool StrictSourceGating { get; set; }
        public bool AutoResolveSafeDefaults { get; set; }
        public bool RequireUnderstandingReady { get; set; }
        public bool AllowLegacyTextGrounding { get; set; } = true;
        public int MaxSourceExcerptChars { get; set; } = 18000;
    }

    public sealed class ResolvedSourceBundle
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "source-bundle-v2";

        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("canonicalSubject")]
        public string CanonicalSubject { get; set; } = string.Empty;

        [JsonPropertyName("textbookId")]
        public string? TextbookId { get; set; }

        [JsonPropertyName("catalogLessonId")]
        public string? CatalogLessonId { get; set; }

        [JsonPropertyName("bookSeriesId")]
        public string? BookSeriesId { get; set; }

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("startPage")]
        public int? StartPage { get; set; }

        [JsonPropertyName("endPage")]
        public int? EndPage { get; set; }

        [JsonPropertyName("sourceMode")]
        public string SourceMode { get; set; } = "missing_source";

        [JsonPropertyName("supplementalPolicy")]
        public string SupplementalPolicy { get; set; } = "curriculum_ai_fallback";

        [JsonPropertyName("templateId")]
        public string? TemplateId { get; set; }

        [JsonPropertyName("templateHash")]
        public string TemplateHash { get; set; } = "builtin_a4_v1";

        [JsonPropertyName("inputSignature")]
        public string InputSignature { get; set; } = string.Empty;

        [JsonPropertyName("evidencePack")]
        public LessonEvidencePack EvidencePack { get; set; } = new LessonEvidencePack();

        [JsonPropertyName("resolveStatus")]
        public string ResolveStatus { get; set; } = "missing";

        [JsonPropertyName("resolveReason")]
        public string ResolveReason { get; set; } = string.Empty;

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; }

        [JsonPropertyName("isAmbiguous")]
        public bool IsAmbiguous { get; set; }

        [JsonPropertyName("candidates")]
        public List<LessonCandidateItem> Candidates { get; set; } = new List<LessonCandidateItem>();

        [JsonPropertyName("pageExcerpts")]
        public List<SourcePageExcerpt> PageExcerpts { get; set; } = new List<SourcePageExcerpt>();

        [JsonPropertyName("warnings")]
        public List<string> Warnings { get; set; } = new List<string>();

        [JsonPropertyName("issues")]
        public List<PreflightIssue> Issues { get; set; } = new List<PreflightIssue>();

        [JsonPropertyName("resolvedAt")]
        public string ResolvedAt { get; set; } = DateTime.UtcNow.ToString("O");

        public GeneratorSourceBundleInput ToGeneratorSourceBundleInput()
        {
            return new GeneratorSourceBundleInput
            {
                Subject = !string.IsNullOrWhiteSpace(CanonicalSubject) ? CanonicalSubject : Subject,
                TextbookId = TextbookId,
                CatalogLessonId = CatalogLessonId,
                StartPage = StartPage,
                EndPage = EndPage,
                SupplementalPolicy = SupplementalPolicy,
                PageExcerpts = PageExcerpts != null ? new List<SourcePageExcerpt>(PageExcerpts) : new List<SourcePageExcerpt>(),
                Warnings = Warnings != null ? new List<string>(Warnings) : new List<string>()
            };
        }
    }

    public sealed class SourceResolveItemResult
    {
        public string ItemId { get; set; } = string.Empty;
        public string? ScheduleItemId { get; set; }
        public bool IsSkipped { get; set; }
        public bool RequiresDecision { get; set; }
        public string? BlockedReason { get; set; }
        public string? WarningSummary { get; set; }
        public string InputSignature { get; set; } = string.Empty;
        public string TemplateHash { get; set; } = "builtin_a4_v1";
        public ResolvedSourceBundle SourceBundle { get; set; } = new ResolvedSourceBundle();
        public PreflightIssue? DecisionIssue { get; set; }
    }

    public sealed class WeekRunOptions
    {
        public bool AutoResolveSafeDefaults { get; set; }
        public bool StrictSourceGating { get; set; }
        public bool ReuseMatchingArtifacts { get; set; }
        public bool AllowSyntheticFallback { get; set; }
        public bool RequireUnderstandingReady { get; set; }

        [JsonPropertyName("wordDirectMode")]
        public bool WordDirectMode { get; set; }

        [JsonPropertyName("skipDiskExport")]
        public bool SkipDiskExport { get; set; }

        [JsonPropertyName("continueOnMissingSource")]
        public bool ContinueOnMissingSource { get; set; }

        [JsonPropertyName("forceNew")]
        public bool ForceNew { get; set; }

        public int MaxConcurrency { get; set; } = 1;
        public string? Provider { get; set; }
        public string? Model { get; set; }
        public string? ApiKey { get; set; }
        public string? RouterBaseUrl { get; set; }
        public ILessonAiClient? AiClient { get; set; }
        public AiGatewayClient? GatewayClient { get; set; }
    }

    public sealed class WeekRunRequest
    {
        public byte[]? FileBytes { get; set; }
        public string? FileName { get; set; }
        public string? FilePath { get; set; }
        public string? ScheduleId { get; set; }
        public TeachingProfileV2? Profile { get; set; }
        public string? ProfileId { get; set; }
        public bool UseSavedProfileFromDb { get; set; } = true;
        public string? IdempotencyKey { get; set; }
        public bool ForceNew { get; set; }
        public WeekRunOptions? Options { get; set; }
    }

    public sealed class WeekRunDecisionInput
    {
        [JsonPropertyName("issueId")]
        public string IssueId { get; set; } = string.Empty;

        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("decisionType")]
        public string DecisionType { get; set; } = string.Empty;

        [JsonPropertyName("decision")]
        public string? Decision { get; set; }

        [JsonPropertyName("action")]
        public string? Action { get; set; }

        [JsonPropertyName("grade")]
        public int? Grade { get; set; }

        [JsonPropertyName("bookSeriesId")]
        public string? BookSeriesId { get; set; }

        [JsonPropertyName("volume")]
        public int? Volume { get; set; }

        [JsonPropertyName("applyToAllSubjects")]
        public bool ApplyToAllSubjects { get; set; }

        [JsonPropertyName("selectedLessonId")]
        public string? SelectedLessonId { get; set; }

        [JsonPropertyName("selectedTextbookId")]
        public string? SelectedTextbookId { get; set; }

        [JsonPropertyName("sourceMode")]
        public string? SourceMode { get; set; }

        [JsonPropertyName("libraryPolicy")]
        public string? LibraryPolicy { get; set; }

        [JsonPropertyName("className")]
        public string? ClassName { get; set; }

        [JsonPropertyName("manualNotes")]
        public string? ManualNotes { get; set; }

        [JsonPropertyName("reason")]
        public string? Reason { get; set; }

        [JsonPropertyName("saveToProfile")]
        public bool SaveToProfile { get; set; }
    }

    public sealed class WeekRunProgressDto
    {
        [JsonPropertyName("total")]
        public int Total { get; set; }

        [JsonPropertyName("parsed")]
        public int Parsed { get; set; }

        [JsonPropertyName("skippedSpecialist")]
        public int SkippedSpecialist { get; set; }

        [JsonPropertyName("processable")]
        public int Processable { get; set; }

        [JsonPropertyName("resolved")]
        public int Resolved { get; set; }

        [JsonPropertyName("waitingForInput")]
        public int WaitingForInput { get; set; }

        [JsonPropertyName("supplementedCount")]
        public int SupplementedCount { get; set; }

        [JsonPropertyName("planned")]
        public int Planned { get; set; }

        [JsonPropertyName("generated")]
        public int Generated { get; set; }

        [JsonPropertyName("qaPassed")]
        public int QaPassed { get; set; }

        [JsonPropertyName("failedCount")]
        public int FailedCount { get; set; }

        [JsonPropertyName("rendered")]
        public int Rendered { get; set; }

        [JsonPropertyName("ready")]
        public int Ready { get; set; }

        [JsonPropertyName("exported")]
        public bool Exported { get; set; }

        [JsonPropertyName("stage")]
        public string Stage { get; set; } = WeekRunStages.Queued;

        [JsonPropertyName("status")]
        public string Status { get; set; } = WeekRunStatuses.Queued;

        [JsonPropertyName("percent")]
        public int Percent { get; set; }
    }

    public sealed class WeekRunExportInfo
    {
        [JsonPropertyName("zipArtifactPath")]
        public string? ZipArtifactPath { get; set; }

        [JsonPropertyName("zipFilename")]
        public string? ZipFilename { get; set; }

        [JsonPropertyName("zipSha256")]
        public string? ZipSha256 { get; set; }

        [JsonPropertyName("exportDownloadUrl")]
        public string? ExportDownloadUrl { get; set; }

        [JsonPropertyName("completedCount")]
        public int CompletedCount { get; set; }

        [JsonPropertyName("skippedCount")]
        public int SkippedCount { get; set; }

        [JsonPropertyName("failedCount")]
        public int FailedCount { get; set; }

        [JsonPropertyName("isPartial")]
        public bool IsPartial { get; set; }

        [JsonPropertyName("exportedAt")]
        public string? ExportedAt { get; set; }
    }

    public sealed class WeekRunErrorEntry
    {
        [JsonPropertyName("stage")]
        public string Stage { get; set; } = string.Empty;

        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("title")]
        public string? Title { get; set; }

        [JsonPropertyName("error")]
        public string Error { get; set; } = string.Empty;
    }

    public sealed class WeekRunDiagnosticsState
    {
        [JsonPropertyName("revision")]
        public int Revision { get; set; } = 1;

        [JsonPropertyName("preflight")]
        public PreflightResult? Preflight { get; set; }

        [JsonPropertyName("export")]
        public WeekRunExportInfo? Export { get; set; }

        [JsonPropertyName("scheduleDiagnostics")]
        public ScheduleDiagnostics? ScheduleDiagnostics { get; set; }

        [JsonPropertyName("scheduleQaReport")]
        public ScheduleQaReport? ScheduleQaReport { get; set; }

        [JsonPropertyName("errors")]
        public List<WeekRunErrorEntry> Errors { get; set; } = new List<WeekRunErrorEntry>();
    }

    public sealed class WeekRunItemMetadata
    {
        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();

        [JsonPropertyName("parsedAdjustments")]
        public ParsedAdjustmentInfo? ParsedAdjustments { get; set; }

        [JsonPropertyName("lessonNumber")]
        public int? LessonNumber { get; set; }

        [JsonPropertyName("sourcePolicy")]
        public string? SourcePolicy { get; set; }

        [JsonPropertyName("generationPolicy")]
        public string GenerationPolicy { get; set; } = "GENERATE";

        [JsonPropertyName("originalLessonTitle")]
        public string? OriginalLessonTitle { get; set; }

        [JsonPropertyName("rawAdjustment")]
        public string? RawAdjustment { get; set; }

        [JsonPropertyName("componentType")]
        public string? ComponentType { get; set; }

        [JsonPropertyName("parseNotes")]
        public string? ParseNotes { get; set; }

        [JsonPropertyName("qaStatus")]
        public string? QaStatus { get; set; }

        [JsonPropertyName("docxArtifactPath")]
        public string? DocxArtifactPath { get; set; }

        [JsonPropertyName("groundingMode")]
        public string? GroundingMode { get; set; }

        [JsonPropertyName("reusedArtifact")]
        public bool ReusedArtifact { get; set; }
    }

    public sealed class WeekRunEvent
    {
        [JsonPropertyName("type")]
        public string Type { get; set; } = string.Empty;

        [JsonPropertyName("runId")]
        public string RunId { get; set; } = string.Empty;

        [JsonPropertyName("stage")]
        public string? Stage { get; set; }

        [JsonPropertyName("status")]
        public string? Status { get; set; }

        [JsonPropertyName("itemId")]
        public string? ItemId { get; set; }

        [JsonPropertyName("index")]
        public int? Index { get; set; }

        [JsonPropertyName("total")]
        public int? Total { get; set; }

        [JsonPropertyName("totalRows")]
        public int? TotalRows { get; set; }

        [JsonPropertyName("specialistSkipped")]
        public int? SpecialistSkipped { get; set; }

        [JsonPropertyName("processableCount")]
        public int? ProcessableCount { get; set; }

        [JsonPropertyName("totalGroups")]
        public int? TotalGroups { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("title")]
        public string? Title { get; set; }

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("dayOfWeek")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("schedulePeriod")]
        public int? SchedulePeriod { get; set; }

        [JsonPropertyName("planId")]
        public string? PlanId { get; set; }

        [JsonPropertyName("docxArtifactPath")]
        public string? DocxArtifactPath { get; set; }

        [JsonPropertyName("exportZipPath")]
        public string? ExportZipPath { get; set; }

        [JsonPropertyName("exportDownloadUrl")]
        public string? ExportDownloadUrl { get; set; }

        [JsonPropertyName("generatedCount")]
        public int? GeneratedCount { get; set; }

        [JsonPropertyName("failedCount")]
        public int? FailedCount { get; set; }

        [JsonPropertyName("zipFilename")]
        public string? ZipFilename { get; set; }

        [JsonPropertyName("downloadUrl")]
        public string? DownloadUrl { get; set; }

        [JsonPropertyName("qaStatus")]
        public string? QaStatus { get; set; }

        [JsonPropertyName("groundingMode")]
        public string? GroundingMode { get; set; }

        [JsonPropertyName("reused")]
        public bool Reused { get; set; }

        [JsonPropertyName("revision")]
        public int? Revision { get; set; }

        [JsonPropertyName("message")]
        public string? Message { get; set; }

        [JsonPropertyName("error")]
        public string? Error { get; set; }

        [JsonPropertyName("preflight")]
        public PreflightResult? Preflight { get; set; }

        [JsonPropertyName("blockingIssues")]
        public List<PreflightIssue>? BlockingIssues { get; set; }

        [JsonPropertyName("suggestedDecisions")]
        public List<SuggestedDecision>? SuggestedDecisions { get; set; }

        [JsonPropertyName("timestamp")]
        public string Timestamp { get; set; } = DateTime.UtcNow.ToString("O");
    }

    public sealed class WeekRunDetailDto
    {
        [JsonPropertyName("success")]
        public bool Success { get; set; } = true;

        [JsonPropertyName("run")]
        public WeekRunRecord Run { get; set; } = new WeekRunRecord();

        [JsonPropertyName("status")]
        public string Status => Run.Status;

        [JsonPropertyName("stage")]
        public string? Stage => Run.Stage;

        [JsonPropertyName("revision")]
        public int Revision { get; set; } = 1;

        [JsonPropertyName("isExisting")]
        public bool IsExisting { get; set; }

        [JsonPropertyName("preflight")]
        public PreflightResult? Preflight { get; set; }

        [JsonPropertyName("items")]
        public List<WeekRunItemRecord> Items { get; set; } = new List<WeekRunItemRecord>();

        [JsonPropertyName("blueprints")]
        public List<LessonGroupBlueprintRecord> Blueprints { get; set; } = new List<LessonGroupBlueprintRecord>();

        [JsonPropertyName("decisions")]
        public List<GenerationDecisionRecord> Decisions { get; set; } = new List<GenerationDecisionRecord>();

        [JsonPropertyName("progress")]
        public WeekRunProgressDto Progress { get; set; } = new WeekRunProgressDto();

        [JsonPropertyName("events")]
        public List<WeekRunEvent> Events { get; set; } = new List<WeekRunEvent>();

        [JsonPropertyName("exportZipPath")]
        public string? ExportZipPath { get; set; }

        [JsonPropertyName("exportDownloadUrl")]
        public string? ExportDownloadUrl { get; set; }
    }
}
