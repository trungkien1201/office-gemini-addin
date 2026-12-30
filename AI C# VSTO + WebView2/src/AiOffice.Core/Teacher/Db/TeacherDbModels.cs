using System;
using System.Collections.Generic;
using System.Text.Json.Serialization;

namespace AiOffice.Core.Teacher.Db
{
    public sealed class BookSeriesRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
        [JsonPropertyName("slug")] public string Slug { get; set; } = string.Empty;
        [JsonPropertyName("publisher")] public string? Publisher { get; set; }
        [JsonPropertyName("active")] public int Active { get; set; } = 1;
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class TextbookRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("book_series_id")] public string BookSeriesId { get; set; } = string.Empty;
        [JsonPropertyName("grade")] public int Grade { get; set; }
        [JsonPropertyName("subject")] public string Subject { get; set; } = string.Empty;
        [JsonPropertyName("volume")] public int? Volume { get; set; }
        [JsonPropertyName("title")] public string Title { get; set; } = string.Empty;
        [JsonPropertyName("edition_year")] public int? EditionYear { get; set; }
        [JsonPropertyName("publisher")] public string? Publisher { get; set; }
        [JsonPropertyName("pdf_path")] public string PdfPath { get; set; } = string.Empty;
        [JsonPropertyName("file_hash")] public string? FileHash { get; set; }
        [JsonPropertyName("page_count")] public int PageCount { get; set; }
        [JsonPropertyName("index_status")] public string IndexStatus { get; set; } = "pending";
        [JsonPropertyName("uploaded_at")] public string? UploadedAt { get; set; }
        [JsonPropertyName("index_error")] public string? IndexError { get; set; }
        [JsonPropertyName("index_started_at")] public string? IndexStartedAt { get; set; }
        [JsonPropertyName("index_completed_at")] public string? IndexCompletedAt { get; set; }
        [JsonPropertyName("indexer_version")] public string? IndexerVersion { get; set; }
        [JsonPropertyName("index_revision")] public int IndexRevision { get; set; }
        [JsonPropertyName("understanding_status")] public string UnderstandingStatus { get; set; } = "pending";
    }

    public sealed class TextbookPageRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("textbook_id")] public string TextbookId { get; set; } = string.Empty;
        [JsonPropertyName("page_number")] public int PageNumber { get; set; }
        [JsonPropertyName("printed_page_number")] public int? PrintedPageNumber { get; set; }
        [JsonPropertyName("text_content")] public string TextContent { get; set; } = string.Empty;
        [JsonPropertyName("image_path")] public string ImagePath { get; set; } = string.Empty;
        [JsonPropertyName("searchable_text")] public string SearchableText { get; set; } = string.Empty;
        [JsonPropertyName("metadata_json")] public string MetadataJson { get; set; } = "{}";
        [JsonPropertyName("indexed_at")] public string? IndexedAt { get; set; }
    }

    public sealed class TextbookSearchHit
    {
        [JsonPropertyName("page_id")] public string PageId { get; set; } = string.Empty;
        [JsonPropertyName("textbook_id")] public string TextbookId { get; set; } = string.Empty;
        [JsonPropertyName("page_number")] public int PageNumber { get; set; }
        [JsonPropertyName("match_snippet")] public string MatchSnippet { get; set; } = string.Empty;
        [JsonPropertyName("safe_snippet")] public string SafeSnippet { get; set; } = string.Empty;
    }

    public sealed class CatalogLessonRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("textbook_id")] public string TextbookId { get; set; } = string.Empty;
        [JsonPropertyName("textbook_index_revision")] public int TextbookIndexRevision { get; set; }
        [JsonPropertyName("lesson_number")] public int? LessonNumber { get; set; }
        [JsonPropertyName("title")] public string Title { get; set; } = string.Empty;
        [JsonPropertyName("normalized_title")] public string NormalizedTitle { get; set; } = string.Empty;
        [JsonPropertyName("period_label")] public string? PeriodLabel { get; set; }
        [JsonPropertyName("unit_title")] public string? UnitTitle { get; set; }
        [JsonPropertyName("start_page")] public int StartPage { get; set; }
        [JsonPropertyName("end_page")] public int EndPage { get; set; }
        [JsonPropertyName("keywords")] public string? Keywords { get; set; }
        [JsonPropertyName("detection_method")] public string DetectionMethod { get; set; } = "manual";
        [JsonPropertyName("confidence")] public double Confidence { get; set; } = 1.0;
        [JsonPropertyName("status")] public string Status { get; set; } = "confirmed";
        [JsonPropertyName("evidence_json")] public string? EvidenceJson { get; set; }
        [JsonPropertyName("metadata_json")] public string? MetadataJson { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class PageUnderstandingRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("textbook_id")] public string TextbookId { get; set; } = string.Empty;
        [JsonPropertyName("page_number")] public int PageNumber { get; set; }
        [JsonPropertyName("understanding_version")] public string UnderstandingVersion { get; set; } = "v1";
        [JsonPropertyName("has_visual_elements")] public bool HasVisualElements { get; set; }
        [JsonPropertyName("visual_routing_reason")] public string? VisualRoutingReason { get; set; }
        [JsonPropertyName("understanding_json")] public string UnderstandingJson { get; set; } = "{}";
        [JsonPropertyName("model")] public string? Model { get; set; }
        [JsonPropertyName("textbook_index_revision")] public int TextbookIndexRevision { get; set; }
        [JsonPropertyName("page_content_hash")] public string? PageContentHash { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class SubjectTemplateRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("subject")] public string Subject { get; set; } = string.Empty;
        [JsonPropertyName("grade_scope")] public string? GradeScope { get; set; }
        [JsonPropertyName("name")] public string Name { get; set; } = string.Empty;
        [JsonPropertyName("docx_path")] public string DocxPath { get; set; } = string.Empty;
        [JsonPropertyName("is_default")] public int IsDefault { get; set; } = 1;
        [JsonPropertyName("analyzed_json")] public string? AnalyzedJson { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class TeachingScheduleRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("week_number")] public int? WeekNumber { get; set; }
        [JsonPropertyName("start_date")] public string? StartDate { get; set; }
        [JsonPropertyName("end_date")] public string? EndDate { get; set; }
        [JsonPropertyName("raw_filename")] public string? RawFilename { get; set; }
        [JsonPropertyName("raw_path")] public string? RawPath { get; set; }
        [JsonPropertyName("file_hash")] public string? FileHash { get; set; }
        [JsonPropertyName("parse_status")] public string ParseStatus { get; set; } = "pending";
        [JsonPropertyName("parse_error")] public string? ParseError { get; set; }
        [JsonPropertyName("parser_version")] public string? ParserVersion { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
        [JsonPropertyName("items")] public List<TeachingScheduleItemRecord> Items { get; set; } = new List<TeachingScheduleItemRecord>();
    }

    public sealed class TeachingScheduleItemRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("schedule_id")] public string ScheduleId { get; set; } = string.Empty;
        [JsonPropertyName("date")] public string? Date { get; set; }
        [JsonPropertyName("day_of_week")] public string? DayOfWeek { get; set; }
        [JsonPropertyName("period_number")] public int? PeriodNumber { get; set; }
        [JsonPropertyName("subject")] public string Subject { get; set; } = string.Empty;
        [JsonPropertyName("lesson_title")] public string LessonTitle { get; set; } = string.Empty;
        [JsonPropertyName("lesson_part")] public string? LessonPart { get; set; }
        [JsonPropertyName("adjustment")] public string? Adjustment { get; set; }
        [JsonPropertyName("teacher_type")] public string TeacherType { get; set; } = "homeroom";
        [JsonPropertyName("should_generate")] public int ShouldGenerate { get; set; } = 1;
        [JsonPropertyName("matched_lesson_id")] public string? MatchedLessonId { get; set; }
        [JsonPropertyName("match_confidence")] public double MatchConfidence { get; set; }
        [JsonPropertyName("match_method")] public string? MatchMethod { get; set; }
        [JsonPropertyName("match_candidates_json")] public string? MatchCandidatesJson { get; set; }
        [JsonPropertyName("parse_confidence")] public double ParseConfidence { get; set; }
        [JsonPropertyName("raw_text")] public string? RawText { get; set; }
        [JsonPropertyName("parse_notes")] public string? ParseNotes { get; set; }
        [JsonPropertyName("status")] public string Status { get; set; } = "pending";
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
    }

    public sealed class GeneratedLessonPlanRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("schedule_item_id")] public string? ScheduleItemId { get; set; }
        [JsonPropertyName("subject")] public string Subject { get; set; } = string.Empty;
        [JsonPropertyName("grade")] public int Grade { get; set; }
        [JsonPropertyName("book_series_id")] public string? BookSeriesId { get; set; }
        [JsonPropertyName("lesson_title")] public string LessonTitle { get; set; } = string.Empty;
        [JsonPropertyName("lesson_part")] public string? LessonPart { get; set; }
        [JsonPropertyName("plan_json")] public string PlanJson { get; set; } = "{}";
        [JsonPropertyName("qa_status")] public string QaStatus { get; set; } = "pending";
        [JsonPropertyName("qa_warnings_json")] public string QaWarningsJson { get; set; } = "[]";
        [JsonPropertyName("docx_artifact_path")] public string? DocxArtifactPath { get; set; }
        [JsonPropertyName("docx_render_metadata_json")] public string? DocxRenderMetadataJson { get; set; }
        [JsonPropertyName("qa_review_approved_at")] public string? QaReviewApprovedAt { get; set; }
        [JsonPropertyName("qa_review_notes")] public string? QaReviewNotes { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class WeekRunRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("schedule_id")] public string? ScheduleId { get; set; }
        [JsonPropertyName("profile_id")] public string? ProfileId { get; set; }
        [JsonPropertyName("profile_snapshot_json")] public string? ProfileSnapshotJson { get; set; }
        [JsonPropertyName("status")] public string Status { get; set; } = "created";
        [JsonPropertyName("stage")] public string? Stage { get; set; }
        [JsonPropertyName("file_hash")] public string? FileHash { get; set; }
        [JsonPropertyName("idempotency_key")] public string? IdempotencyKey { get; set; }
        [JsonPropertyName("week_number")] public int? WeekNumber { get; set; }
        [JsonPropertyName("start_date")] public string? StartDate { get; set; }
        [JsonPropertyName("end_date")] public string? EndDate { get; set; }
        [JsonPropertyName("progress_json")] public string? ProgressJson { get; set; }
        [JsonPropertyName("diagnostics_json")] public string? DiagnosticsJson { get; set; }
        [JsonPropertyName("error_json")] public string? ErrorJson { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class WeekRunItemRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("run_id")] public string RunId { get; set; } = string.Empty;
        [JsonPropertyName("schedule_item_id")] public string? ScheduleItemId { get; set; }
        [JsonPropertyName("teaching_date")] public string? TeachingDate { get; set; }
        [JsonPropertyName("day_of_week")] public string? DayOfWeek { get; set; }
        [JsonPropertyName("schedule_period")] public int? SchedulePeriod { get; set; }
        [JsonPropertyName("canonical_subject")] public string? CanonicalSubject { get; set; }
        [JsonPropertyName("original_subject")] public string? OriginalSubject { get; set; }
        [JsonPropertyName("lesson_title")] public string? LessonTitle { get; set; }
        [JsonPropertyName("lesson_part")] public string? LessonPart { get; set; }
        [JsonPropertyName("lesson_type")] public string? LessonType { get; set; }
        [JsonPropertyName("status")] public string Status { get; set; } = "pending";
        [JsonPropertyName("source_bundle_json")] public string? SourceBundleJson { get; set; }
        [JsonPropertyName("lesson_blueprint_json")] public string? LessonBlueprintJson { get; set; }
        [JsonPropertyName("generated_plan_id")] public string? GeneratedPlanId { get; set; }
        [JsonPropertyName("docx_artifact_id")] public string? DocxArtifactId { get; set; }
        [JsonPropertyName("attempts")] public int Attempts { get; set; }
        [JsonPropertyName("blocked_reason")] public string? BlockedReason { get; set; }
        [JsonPropertyName("input_signature")] public string? InputSignature { get; set; }
        [JsonPropertyName("metadata_json")] public string? MetadataJson { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class LessonGroupBlueprintRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("run_id")] public string RunId { get; set; } = string.Empty;
        [JsonPropertyName("subject")] public string Subject { get; set; } = string.Empty;
        [JsonPropertyName("group_key")] public string GroupKey { get; set; } = string.Empty;
        [JsonPropertyName("title")] public string Title { get; set; } = string.Empty;
        [JsonPropertyName("blueprint_json")] public string BlueprintJson { get; set; } = "{}";
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }

    public sealed class GenerationDecisionRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("run_id")] public string RunId { get; set; } = string.Empty;
        [JsonPropertyName("issue_id")] public string IssueId { get; set; } = string.Empty;
        [JsonPropertyName("expected_revision")] public int? ExpectedRevision { get; set; }
        [JsonPropertyName("decision_json")] public string DecisionJson { get; set; } = "{}";
        [JsonPropertyName("fingerprint")] public string? Fingerprint { get; set; }
        [JsonPropertyName("resolved_at")] public string? ResolvedAt { get; set; }
    }

    public sealed class TeacherJobRecord
    {
        [JsonPropertyName("id")] public string Id { get; set; } = string.Empty;
        [JsonPropertyName("project_id")] public string? ProjectId { get; set; }
        [JsonPropertyName("type")] public string Type { get; set; } = string.Empty;
        [JsonPropertyName("status")] public string Status { get; set; } = "pending";
        [JsonPropertyName("progress")] public int Progress { get; set; }
        [JsonPropertyName("message")] public string? Message { get; set; }
        [JsonPropertyName("result_json")] public string? ResultJson { get; set; }
        [JsonPropertyName("error")] public string? Error { get; set; }
        [JsonPropertyName("created_at")] public string? CreatedAt { get; set; }
        [JsonPropertyName("updated_at")] public string? UpdatedAt { get; set; }
    }
}
