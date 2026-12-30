using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Shared validator for lesson grounding invariants: grade/series/subject/volume alignment,
    /// index status, revision freshness, catalog QA health, and suspicious cross-lesson anomalies.
    /// </summary>
    public static class LessonGroundingValidator
    {
        private static readonly Regex GradeDigitsRegex = new Regex(@"\d+", RegexOptions.Compiled);

        public static string? ResolveBookSeriesForSubject(
            TeachingProfileV2? profile,
            string? canonicalSubject,
            string? explicitSeriesId = null)
        {
            return TeachingProfileService.ResolveBookSeriesForSubject(profile, canonicalSubject, explicitSeriesId);
        }

        public static List<TextbookRecord> FindGroundedTextbooks(
            TeacherDbContext db,
            string? bookSeriesId = null,
            int? grade = null,
            string? canonicalSubject = null,
            bool requireIndexed = true,
            int? volume = null)
        {
            if (db == null) return new List<TextbookRecord>();

            var allBooks = db.ListTextbooks(bookSeriesId, grade, subject: null, volume: volume);
            var targetCanonical = !string.IsNullOrWhiteSpace(canonicalSubject)
                ? TeacherUtils.NormalizeSubjectName(canonicalSubject)
                : null;

            return allBooks.Where(b =>
            {
                if (requireIndexed && !string.Equals(b.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase))
                    return false;

                if (!string.IsNullOrWhiteSpace(bookSeriesId) &&
                    !string.Equals(b.BookSeriesId, bookSeriesId, StringComparison.OrdinalIgnoreCase))
                    return false;

                if (grade.HasValue && b.Grade != grade.Value)
                    return false;

                if (volume.HasValue && b.Volume.HasValue && b.Volume.Value != volume.Value)
                    return false;

                if (!string.IsNullOrWhiteSpace(targetCanonical))
                {
                    var tbCanonical = TeacherUtils.NormalizeSubjectName(b.Subject);
                    if (!string.Equals(tbCanonical, targetCanonical, StringComparison.OrdinalIgnoreCase))
                        return false;
                }

                return true;
            }).ToList();
        }

        public static int? ResolveTargetGrade(
            TeachingScheduleItemRecord? scheduleItem = null,
            TeachingScheduleRecord? schedule = null,
            TeachingProfileV2? profile = null,
            object? explicitGrade = null)
        {
            object? raw = explicitGrade;

            if (raw == null && scheduleItem != null && !string.IsNullOrWhiteSpace(scheduleItem.ParseNotes))
            {
                var m = Regex.Match(scheduleItem.ParseNotes!, @"(?:lớp|lop|grade)\s*(\d+)", RegexOptions.IgnoreCase);
                if (m.Success) raw = m.Groups[1].Value;
            }

            if (raw == null && profile != null && profile.Grade.HasValue)
            {
                raw = profile.Grade.Value;
            }

            if (raw == null) return null;

            int parsed;
            if (raw is int i)
            {
                parsed = i;
            }
            else if (raw is long l)
            {
                parsed = (int)l;
            }
            else
            {
                var str = raw.ToString()?.Trim() ?? string.Empty;
                if (string.IsNullOrEmpty(str)) return null;
                if (!int.TryParse(str, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed))
                {
                    var match = GradeDigitsRegex.Match(str);
                    if (!match.Success || !int.TryParse(match.Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out parsed))
                    {
                        return null;
                    }
                }
            }

            return parsed >= 1 && parsed <= 12 ? parsed : (int?)null;
        }

        public static LessonGroundingResult ValidateLessonGrounding(TeacherDbContext db, string lessonId, TeachingProfileV2? profile = null)
        {
            return ValidateLessonGrounding(db, new LessonGroundingRequest
            {
                LessonId = lessonId,
                Profile = profile
            });
        }

        public static LessonGroundingResult ValidateLessonGrounding(TeacherDbContext db, LessonGroundingRequest? request)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            var req = request ?? new LessonGroundingRequest();
            var targetProfile = req.Profile ?? db.GetTeachingProfileV2();

            var targetLesson = req.Lesson;
            var targetId = !string.IsNullOrWhiteSpace(req.LessonId) ? req.LessonId : req.Lesson?.Id;
            if (targetLesson == null && !string.IsNullOrWhiteSpace(targetId))
            {
                targetLesson = db.GetCatalogLesson(targetId!);
            }

            if (targetLesson == null)
            {
                return Fail("LESSON_NOT_FOUND", "Không tìm thấy bài học trong catalog.");
            }

            if (string.Equals(targetLesson.Status, "rejected", StringComparison.OrdinalIgnoreCase))
            {
                return Fail("LESSON_REJECTED", "Không thể khớp bài học đã bị từ chối.", lesson: targetLesson);
            }

            var textbook = db.GetTextbook(targetLesson.TextbookId);
            if (textbook == null)
            {
                return Fail("TEXTBOOK_NOT_FOUND", "Không tìm thấy sách giáo khoa của bài học.", lesson: targetLesson);
            }

            if (!string.Equals(textbook.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase))
            {
                return Fail("TEXTBOOK_NOT_INDEXED", "Sách giáo khoa chưa hoàn tất lập chỉ mục.", lesson: targetLesson, textbook: textbook, currentRevision: textbook.IndexRevision);
            }

            var tbRev = textbook.IndexRevision;
            var lRev = targetLesson.TextbookIndexRevision;
            if (lRev != tbRev)
            {
                return Fail("CATALOG_STALE", "Bài học thuộc phiên bản chỉ mục cũ của sách giáo khoa.", lesson: targetLesson, textbook: textbook, currentRevision: tbRev);
            }

            var allLessons = db.GetCatalogLessons(textbook.Id);
            var usable = allLessons
                .Where(l => l.TextbookIndexRevision == tbRev && !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase))
                .ToList();

            if (usable.Count > 0)
            {
                var catQa = LessonCatalogQa.Validate(usable, textbook.PageCount > 0 ? textbook.PageCount : 100);
                if (!catQa.IsValid)
                {
                    return Fail(
                        "CATALOG_QA_FAILED",
                        "Danh mục bài học của sách giáo khoa có lỗi kiểm định nghiêm trọng (QA fatal).",
                        lesson: targetLesson,
                        textbook: textbook,
                        currentRevision: tbRev);
                }
            }

            TeachingScheduleRecord? schedule = null;
            if (req.ScheduleItem != null && !string.IsNullOrWhiteSpace(req.ScheduleItem.ScheduleId))
            {
                schedule = db.GetSchedule(req.ScheduleItem.ScheduleId);
            }

            var targetGrade = ResolveTargetGrade(req.ScheduleItem, schedule, targetProfile, req.ExplicitGrade);
            if (!targetGrade.HasValue)
            {
                return Fail("GRADE_NOT_CONFIGURED", "Khối lớp chưa được cấu hình hoặc không hợp lệ (1..12).", lesson: targetLesson, textbook: textbook, currentRevision: tbRev);
            }

            if (textbook.Grade != targetGrade.Value)
            {
                return Fail(
                    "LESSON_GRADE_MISMATCH",
                    $"Khối lớp của sách ({textbook.Grade}) không khớp với khối lớp yêu cầu ({targetGrade.Value}).",
                    lesson: targetLesson,
                    textbook: textbook,
                    grade: targetGrade.Value,
                    currentRevision: tbRev);
            }

            var canonicalScheduleSubj = req.ScheduleItem != null
                ? TeacherUtils.NormalizeSubjectName(req.ScheduleItem.Subject)
                : string.Empty;
            var canonicalTbSubj = TeacherUtils.NormalizeSubjectName(textbook.Subject);

            if (!string.IsNullOrEmpty(canonicalScheduleSubj) &&
                !string.IsNullOrEmpty(canonicalTbSubj) &&
                !string.Equals(canonicalScheduleSubj, canonicalTbSubj, StringComparison.OrdinalIgnoreCase))
            {
                return Fail(
                    "LESSON_SUBJECT_MISMATCH",
                    $"Môn học của sách ({textbook.Subject}) không khớp với môn học của tiết ({req.ScheduleItem!.Subject}).",
                    lesson: targetLesson,
                    textbook: textbook,
                    canonicalSubject: canonicalScheduleSubj,
                    grade: targetGrade.Value,
                    currentRevision: tbRev);
            }

            var canonicalSubject = !string.IsNullOrEmpty(canonicalScheduleSubj) ? canonicalScheduleSubj : canonicalTbSubj;
            var targetBookSeries = ResolveBookSeriesForSubject(targetProfile, canonicalSubject, req.ExplicitSeriesId);
            if (string.IsNullOrWhiteSpace(targetBookSeries))
            {
                return Fail(
                    "BOOK_SERIES_NOT_CONFIGURED",
                    "Chưa cấu hình bộ sách cho môn học.",
                    lesson: targetLesson,
                    textbook: textbook,
                    canonicalSubject: canonicalSubject,
                    grade: targetGrade.Value,
                    currentRevision: tbRev);
            }

            if (!string.Equals(textbook.BookSeriesId, targetBookSeries, StringComparison.OrdinalIgnoreCase))
            {
                return Fail(
                    "LESSON_BOOK_SERIES_MISMATCH",
                    $"Bộ sách của giáo trình ({textbook.BookSeriesId}) không khớp với bộ sách yêu cầu ({targetBookSeries}).",
                    lesson: targetLesson,
                    textbook: textbook,
                    canonicalSubject: canonicalSubject,
                    grade: targetGrade.Value,
                    bookSeriesId: targetBookSeries,
                    currentRevision: tbRev);
            }

            if (req.ExpectedVolume.HasValue && textbook.Volume.HasValue && textbook.Volume.Value != req.ExpectedVolume.Value)
            {
                return Fail(
                    "LESSON_VOLUME_MISMATCH",
                    $"Tập sách của giáo trình (Tập {textbook.Volume.Value}) không khớp với tập yêu cầu (Tập {req.ExpectedVolume.Value}).",
                    lesson: targetLesson,
                    textbook: textbook,
                    canonicalSubject: canonicalSubject,
                    grade: targetGrade.Value,
                    bookSeriesId: targetBookSeries,
                    currentRevision: tbRev);
            }

            return new LessonGroundingResult
            {
                Valid = true,
                Lesson = targetLesson,
                Textbook = textbook,
                CanonicalSubject = canonicalSubject,
                Grade = targetGrade.Value,
                BookSeriesId = targetBookSeries,
                CurrentRevision = tbRev
            };
        }

        /// <summary>
        /// Detects unindexed/empty textbooks and suspicious cross-lesson page collisions in a textbook catalog.
        /// </summary>
        public static List<CatalogQaIssue> DetectCatalogAnomalies(TeacherDbContext db, TextbookRecord? textbook)
        {
            var issues = new List<CatalogQaIssue>();
            if (db == null || textbook == null)
            {
                issues.Add(new CatalogQaIssue { Code = "TEXTBOOK_NOT_FOUND", Message = "Không tìm thấy sách giáo khoa." });
                return issues;
            }

            if (!string.Equals(textbook.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase))
            {
                issues.Add(new CatalogQaIssue { Code = "TEXTBOOK_NOT_INDEXED", Message = "Sách giáo khoa chưa được lập chỉ mục." });
            }

            var pages = db.GetTextbookPages(textbook.Id);
            if (pages.Count == 0 || textbook.PageCount <= 0)
            {
                issues.Add(new CatalogQaIssue { Code = "TEXTBOOK_EMPTY", Message = "Sách giáo khoa không có dữ liệu trang đã trích xuất." });
            }

            var lessons = db.GetCatalogLessons(textbook.Id)
                .Where(l => !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase))
                .OrderBy(l => l.StartPage)
                .ToList();

            var qa = LessonCatalogQa.Validate(lessons, textbook.PageCount > 0 ? textbook.PageCount : pages.Count);
            issues.AddRange(qa.FatalErrors);

            for (var i = 1; i < lessons.Count; i++)
            {
                var prev = lessons[i - 1];
                var cur = lessons[i];
                if (cur.StartPage <= prev.EndPage)
                {
                    issues.Add(new CatalogQaIssue
                    {
                        Code = "SUSPICIOUS_CROSS_LESSON_PAGES",
                        Message = $"Bài '{cur.Title}' (trang {cur.StartPage}-{cur.EndPage}) giao cắt hoặc dùng chung trang với '{prev.Title}' (trang {prev.StartPage}-{prev.EndPage})."
                    });
                }
            }

            return issues;
        }

        private static LessonGroundingResult Fail(
            string code,
            string reason,
            CatalogLessonRecord? lesson = null,
            TextbookRecord? textbook = null,
            string? canonicalSubject = null,
            int? grade = null,
            string? bookSeriesId = null,
            int? currentRevision = null)
        {
            return new LessonGroundingResult
            {
                Valid = false,
                Code = code,
                Reason = reason,
                Lesson = lesson,
                Textbook = textbook,
                CanonicalSubject = canonicalSubject,
                Grade = grade,
                BookSeriesId = bookSeriesId,
                CurrentRevision = currentRevision
            };
        }
    }
}
