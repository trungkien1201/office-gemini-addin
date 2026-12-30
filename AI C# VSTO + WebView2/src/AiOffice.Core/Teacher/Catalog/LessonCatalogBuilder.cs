using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Builds or rebuilds the lesson catalog for an indexed textbook while preserving current-revision confirmed entries.
    /// </summary>
    public static class LessonCatalogBuilder
    {
        private static readonly ConcurrentDictionary<string, byte> ActiveBuildLocks =
            new ConcurrentDictionary<string, byte>(StringComparer.Ordinal);

        public static CatalogBuildResult BuildLessonCatalog(
            TeacherDbContext db,
            string textbookId,
            CatalogBuildOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (string.IsNullOrWhiteSpace(textbookId)) throw new ArgumentException("textbookId không được để trống.", nameof(textbookId));

            if (!ActiveBuildLocks.TryAdd(textbookId, 1))
            {
                throw new CatalogException("CATALOG_BUILD_IN_PROGRESS", $"Đang tạo mục lục bài học cho sách '{textbookId}'.");
            }

            try
            {
                var textbook = db.GetTextbook(textbookId);
                if (textbook == null)
                {
                    throw new CatalogException("TEXTBOOK_NOT_FOUND", $"Không tìm thấy SGK với ID {textbookId}.");
                }

                if (!string.Equals(textbook.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase))
                {
                    throw new CatalogException(
                        "TEXTBOOK_NOT_INDEXED",
                        $"SGK '{textbook.Title}' chưa hoàn tất lập chỉ mục (trạng thái hiện tại: {textbook.IndexStatus}).");
                }

                var pages = db.GetTextbookPages(textbookId);
                if (pages.Count == 0)
                {
                    throw new CatalogException("NO_PAGES_FOUND", $"Không có dữ liệu trang cho SGK '{textbook.Title}'.");
                }

                var pageCount = textbook.PageCount > 0 ? textbook.PageCount : pages.Count;
                var indexRevision = textbook.IndexRevision;

                var candidates = LessonCandidateDetector.DetectLessonCandidates(pages, pageCount);
                var detectionQa = LessonCatalogQa.Validate(candidates, pageCount);

                if (!detectionQa.IsValid && !(options?.AllowEmpty ?? false))
                {
                    var firstErr = detectionQa.FatalErrors.Count > 0
                        ? detectionQa.FatalErrors[0]
                        : new CatalogQaIssue { Code = "CATALOG_QA_FAILED", Message = "Catalog QA thất bại" };
                    throw new CatalogException(
                        string.IsNullOrWhiteSpace(firstErr.Code) ? "CATALOG_QA_FAILED" : firstErr.Code,
                        $"Xác thực catalog thất bại: {firstErr.Message}",
                        details: detectionQa.FatalErrors);
                }

                var existingLessons = db.GetCatalogLessons(textbookId);
                var currentConfirmed = existingLessons
                    .Where(l => string.Equals(l.Status, "confirmed", StringComparison.OrdinalIgnoreCase) &&
                                l.TextbookIndexRevision == indexRevision)
                    .ToList();

                db.DeleteDraftCatalogLessons(textbookId);

                foreach (var cand in candidates)
                {
                    var alreadyConfirmed = currentConfirmed.Any(c =>
                        cand.LessonNumber.HasValue && c.LessonNumber.HasValue
                            ? c.LessonNumber.Value == cand.LessonNumber.Value
                            : string.Equals(c.NormalizedTitle, cand.NormalizedTitle, StringComparison.Ordinal));

                    if (alreadyConfirmed) continue;

                    var metaJson = JsonSerializer.Serialize(new
                    {
                        pageSpan = cand.EndPage - cand.StartPage + 1,
                        corroboratedByToc = cand.CorroboratedByToc
                    });

                    db.AddCatalogLesson(new CatalogLessonRecord
                    {
                        TextbookId = textbookId,
                        TextbookIndexRevision = indexRevision,
                        LessonNumber = cand.LessonNumber,
                        Title = cand.Title,
                        NormalizedTitle = cand.NormalizedTitle,
                        PeriodLabel = null,
                        UnitTitle = cand.UnitTitle,
                        StartPage = cand.StartPage,
                        EndPage = cand.EndPage,
                        Confidence = cand.Confidence,
                        DetectionMethod = cand.DetectionMethod,
                        Status = "draft",
                        EvidenceJson = JsonSerializer.Serialize(cand.Evidence),
                        MetadataJson = metaJson
                    });
                }

                var finalLessons = db.GetCatalogLessons(textbookId);
                var currentUsableLessons = finalLessons
                    .Where(l => l.TextbookIndexRevision == indexRevision &&
                                !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase))
                    .ToList();

                var finalCatalogQa = LessonCatalogQa.Validate(currentUsableLessons, pageCount);

                return new CatalogBuildResult
                {
                    Success = true,
                    CatalogUsable = finalCatalogQa.IsValid,
                    TextbookId = textbookId,
                    Revision = indexRevision,
                    TotalLessons = finalLessons.Count,
                    Qa = finalCatalogQa,
                    DetectionQa = detectionQa,
                    FinalCatalogQa = finalCatalogQa,
                    Lessons = finalLessons
                };
            }
            finally
            {
                ActiveBuildLocks.TryRemove(textbookId, out _);
            }
        }
    }
}
