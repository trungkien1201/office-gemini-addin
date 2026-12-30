using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Resolves schedule items against indexed textbook catalogs with strict grade, series,
    /// canonical subject, revision freshness, and ambiguity detection.
    /// </summary>
    public static class LessonResolver
    {
        public const double AutoMatchThreshold = 0.90;
        public const double ReviewThreshold = 0.75;
        public const double AmbiguityMargin = 0.05;

        private static readonly HashSet<string> SpecialistSubjects = new HashSet<string>(
            new[] { "Tiếng Anh", "Âm nhạc", "Mĩ thuật", "Tin học", "Giáo dục thể chất" },
            StringComparer.OrdinalIgnoreCase);

        public static bool IsSpecialistSubject(string? subject)
        {
            if (string.IsNullOrWhiteSpace(subject)) return false;
            var norm = TeacherUtils.NormalizeSubjectName(subject);
            return SpecialistSubjects.Contains(norm);
        }

        public static LessonResolveResult ResolveLesson(
            TeacherDbContext db,
            TeachingScheduleItemRecord scheduleItem,
            LessonResolveContext? context = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (scheduleItem == null) throw new ArgumentNullException(nameof(scheduleItem));

            var ctx = context ?? new LessonResolveContext();
            var subject = scheduleItem.Subject ?? string.Empty;
            var canonicalSubject = TeacherUtils.NormalizeSubjectName(subject);

            var teacherType = string.IsNullOrWhiteSpace(scheduleItem.TeacherType) ? "homeroom" : scheduleItem.TeacherType;
            var shouldGenerate = scheduleItem.ShouldGenerate != 0;

            if (string.Equals(teacherType, "specialist", StringComparison.OrdinalIgnoreCase) || !shouldGenerate)
            {
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    IsSkipped = true,
                    Reason = "SCHEDULE_ITEM_SKIPPED",
                    RequiresConfirmation = false,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject
                };
            }

            var profile = ctx.Profile ?? db.GetTeachingProfileV2();
            var seriesId = LessonGroundingValidator.ResolveBookSeriesForSubject(profile, canonicalSubject, ctx.SeriesId);
            if (string.IsNullOrWhiteSpace(seriesId))
            {
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    Reason = "BOOK_SERIES_NOT_CONFIGURED",
                    RequiresConfirmation = true,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject
                };
            }

            var grade = LessonGroundingValidator.ResolveTargetGrade(scheduleItem, ctx.Schedule, profile, ctx.Grade);
            if (!grade.HasValue)
            {
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    Reason = "GRADE_NOT_CONFIGURED",
                    RequiresConfirmation = true,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject
                };
            }

            var textbooks = LessonGroundingValidator.FindGroundedTextbooks(
                db,
                bookSeriesId: seriesId,
                grade: grade.Value,
                canonicalSubject: canonicalSubject,
                requireIndexed: true,
                volume: ctx.Volume);

            if (textbooks.Count == 0)
            {
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    Reason = "NO_INDEXED_TEXTBOOK",
                    MatchMethod = "none",
                    RequiresConfirmation = true,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject
                };
            }

            var rawTitle = scheduleItem.LessonTitle ?? string.Empty;
            var extracted = TeacherUtils.ExtractLessonPartAndTitle(rawTitle);
            var lessonPart = !string.IsNullOrWhiteSpace(scheduleItem.LessonPart) ? scheduleItem.LessonPart : extracted.LessonPart;
            var lessonNum = LessonMatchScorer.ExtractLessonNumber(rawTitle);

            var currentCandidates = new List<(ResolvedTextbookInfo Textbook, CatalogLessonRecord Lesson, double Score, LessonMatchComponents Components)>();
            var staleCandidates = new List<(ResolvedTextbookInfo Textbook, CatalogLessonRecord Lesson, double Score, LessonMatchComponents Components)>();

            var totalCatalogLessons = 0;
            var currentRevisionLessons = 0;
            var staleRevisionLessons = 0;
            var rejectedLessons = 0;
            var qaFailedTextbooks = 0;
            var fatalQaErrors = new List<string>();

            foreach (var tb in textbooks)
            {
                var lessons = db.GetCatalogLessons(tb.Id);
                var tbRev = tb.IndexRevision;
                totalCatalogLessons += lessons.Count;

                var currentUsable = lessons
                    .Where(l => l.TextbookIndexRevision == tbRev && !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                var staleList = lessons
                    .Where(l => tbRev > 0 && l.TextbookIndexRevision != tbRev && !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase))
                    .ToList();
                var rejectedCountForTb = lessons.Count(l => string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase));

                currentRevisionLessons += currentUsable.Count;
                staleRevisionLessons += staleList.Count;
                rejectedLessons += rejectedCountForTb;

                if (currentUsable.Count > 0)
                {
                    var catQa = LessonCatalogQa.Validate(currentUsable, tb.PageCount > 0 ? tb.PageCount : 100);
                    if (!catQa.IsValid)
                    {
                        qaFailedTextbooks++;
                        foreach (var err in catQa.FatalErrors)
                        {
                            fatalQaErrors.Add(!string.IsNullOrWhiteSpace(err.Code) ? err.Code : err.Message);
                        }
                        continue;
                    }
                }

                var tbInfo = new ResolvedTextbookInfo
                {
                    Id = tb.Id,
                    Title = tb.Title,
                    Volume = tb.Volume,
                    BookSeriesId = tb.BookSeriesId,
                    IndexRevision = tbRev
                };

                foreach (var lesson in lessons)
                {
                    if (string.Equals(lesson.Status, "rejected", StringComparison.OrdinalIgnoreCase)) continue;

                    var isStale = tbRev > 0 && lesson.TextbookIndexRevision != tbRev;
                    var scored = LessonMatchScorer.ScoreLessonMatch(new LessonMatchQuery
                    {
                        LessonTitle = rawTitle,
                        LessonPart = lessonPart,
                        LessonNumber = lessonNum
                    }, lesson);

                    if (isStale)
                    {
                        staleCandidates.Add((tbInfo, lesson, scored.Score, scored.Components));
                    }
                    else
                    {
                        currentCandidates.Add((tbInfo, lesson, scored.Score, scored.Components));
                    }
                }
            }

            var diagnostics = new CatalogDiagnostics
            {
                TotalCatalogLessons = totalCatalogLessons,
                CurrentRevisionLessons = currentRevisionLessons,
                StaleRevisionLessons = staleRevisionLessons,
                RejectedLessons = rejectedLessons,
                QaFailedTextbooks = qaFailedTextbooks
            };

            if (currentCandidates.Count == 0 && staleCandidates.Count > 0)
            {
                staleCandidates.Sort((a, b) => b.Score.CompareTo(a.Score));
                var topStale = staleCandidates[0];
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    Reason = "CATALOG_STALE",
                    MatchMethod = "stale_catalog",
                    RequiresConfirmation = true,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject,
                    Textbook = topStale.Textbook,
                    CatalogDiagnostics = diagnostics,
                    Candidates = staleCandidates.Take(5).Select(c => ToCandidateItem(c.Textbook, c.Lesson, c.Score, isStale: true)).ToList()
                };
            }

            if (currentCandidates.Count == 0)
            {
                var isQaFailure = qaFailedTextbooks > 0 && currentRevisionLessons > 0;
                return new LessonResolveResult
                {
                    ItemId = scheduleItem.Id,
                    Matched = false,
                    Reason = isQaFailure ? "CATALOG_QA_FAILED" : "NO_CATALOG_LESSONS",
                    MatchMethod = isQaFailure ? "qa_failed" : "none",
                    RequiresConfirmation = true,
                    Subject = subject,
                    CanonicalSubject = canonicalSubject,
                    QaErrors = isQaFailure ? fatalQaErrors : null,
                    CatalogDiagnostics = diagnostics
                };
            }

            currentCandidates.Sort((a, b) => b.Score.CompareTo(a.Score));
            var top1 = currentCandidates[0];
            var hasTop2 = currentCandidates.Count > 1;

            var isScoreHigh = top1.Score >= AutoMatchThreshold;
            var isAmbiguous = hasTop2 && isScoreHigh && (top1.Score - currentCandidates[1].Score < AmbiguityMargin);

            bool matched;
            bool requiresConfirmation;
            string matchMethod;
            string reason;

            if (isScoreHigh && !isAmbiguous)
            {
                matched = true;
                requiresConfirmation = false;
                matchMethod = "auto";
                reason = "AUTO_MATCHED";
            }
            else if (isAmbiguous)
            {
                matched = false;
                requiresConfirmation = true;
                matchMethod = "ambiguous_high";
                reason = "AMBIGUOUS_MATCH";
            }
            else if (top1.Score >= ReviewThreshold)
            {
                matched = false;
                requiresConfirmation = true;
                matchMethod = "fuzzy_review";
                reason = "REVIEW_REQUIRED";
            }
            else
            {
                matched = false;
                requiresConfirmation = true;
                matchMethod = "none";
                reason = "BELOW_REVIEW_THRESHOLD";
            }

            return new LessonResolveResult
            {
                ItemId = scheduleItem.Id,
                Matched = matched,
                Reason = reason,
                Subject = subject,
                CanonicalSubject = canonicalSubject,
                LessonId = matched ? top1.Lesson.Id : null,
                LessonTitle = top1.Lesson.Title,
                Confidence = top1.Score,
                MatchMethod = matchMethod,
                RequiresConfirmation = requiresConfirmation,
                IsAmbiguous = isAmbiguous,
                Textbook = top1.Textbook,
                TopCandidateTitle = top1.Lesson.Title,
                TopCandidateScore = top1.Score,
                TopCandidateComponents = top1.Components,
                AmbiguousWithTitle = isAmbiguous && hasTop2 ? currentCandidates[1].Lesson.Title : null,
                AmbiguousWithScore = isAmbiguous && hasTop2 ? currentCandidates[1].Score : (double?)null,
                StartPage = top1.Lesson.StartPage,
                EndPage = top1.Lesson.EndPage,
                CatalogDiagnostics = diagnostics,
                Candidates = currentCandidates.Take(5).Select(c => ToCandidateItem(c.Textbook, c.Lesson, c.Score, isStale: false)).ToList()
            };
        }

        public static ScheduleResolveSummary ResolveScheduleLessons(
            TeacherDbContext db,
            string scheduleId,
            ScheduleResolveOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (string.IsNullOrWhiteSpace(scheduleId)) throw new ArgumentException("scheduleId không được để trống.", nameof(scheduleId));

            var opts = options ?? new ScheduleResolveOptions();
            var items = db.GetScheduleItems(scheduleId);
            var schedule = db.GetSchedule(scheduleId);
            var profile = opts.Profile ?? db.GetTeachingProfileV2();

            var context = new LessonResolveContext
            {
                SeriesId = opts.SeriesId,
                Profile = profile,
                Schedule = schedule,
                Grade = opts.Grade,
                Volume = opts.Volume
            };

            var results = new List<LessonResolveResult>(items.Count);
            var matchedCount = 0;
            var reviewCount = 0;
            var unmatchedCount = 0;
            var skippedCount = 0;

            foreach (var item in items)
            {
                var teacherType = string.IsNullOrWhiteSpace(item.TeacherType) ? "homeroom" : item.TeacherType;
                var shouldGenerate = item.ShouldGenerate != 0;

                if (string.Equals(teacherType, "specialist", StringComparison.OrdinalIgnoreCase) || !shouldGenerate)
                {
                    skippedCount++;
                    results.Add(new LessonResolveResult
                    {
                        ItemId = item.Id,
                        Matched = false,
                        IsSkipped = true,
                        Reason = "SCHEDULE_ITEM_SKIPPED",
                        RequiresConfirmation = false,
                        Subject = item.Subject,
                        CanonicalSubject = TeacherUtils.NormalizeSubjectName(item.Subject)
                    });
                    db.UpdateScheduleItemMatch(item.Id, null, 0, "specialist_skip", "[]", item.Status);
                    continue;
                }

                if (!opts.Force &&
                    string.Equals(item.MatchMethod, "manual_confirmed", StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(item.MatchedLessonId))
                {
                    var grounding = LessonGroundingValidator.ValidateLessonGrounding(db, new LessonGroundingRequest
                    {
                        ScheduleItem = item,
                        LessonId = item.MatchedLessonId,
                        Profile = profile,
                        ExplicitSeriesId = context.SeriesId,
                        ExplicitGrade = context.Grade,
                        ExpectedVolume = context.Volume
                    });

                    if (grounding.Valid && grounding.Lesson != null)
                    {
                        matchedCount++;
                        results.Add(new LessonResolveResult
                        {
                            ItemId = item.Id,
                            Matched = true,
                            Reason = "MANUAL_CONFIRMED",
                            LessonId = item.MatchedLessonId,
                            LessonTitle = grounding.Lesson.Title,
                            Confidence = 1.0,
                            MatchMethod = "manual_confirmed",
                            RequiresConfirmation = false,
                            IsManualPreserved = true,
                            Subject = item.Subject,
                            CanonicalSubject = grounding.CanonicalSubject ?? TeacherUtils.NormalizeSubjectName(item.Subject),
                            StartPage = grounding.Lesson.StartPage,
                            EndPage = grounding.Lesson.EndPage,
                            Grounding = grounding
                        });
                        continue;
                    }

                    var invalidatedMethod = string.Equals(grounding.Code, "CATALOG_STALE", StringComparison.Ordinal)
                        ? "manual_stale"
                        : "manual_invalidated";
                    db.UpdateScheduleItemMatch(item.Id, null, 0, invalidatedMethod, "[]", "pending");
                }

                var res = ResolveLesson(db, item, context);
                results.Add(res);

                if (res.Matched && !res.RequiresConfirmation)
                {
                    matchedCount++;
                    db.UpdateScheduleItemMatch(
                        item.Id,
                        res.LessonId,
                        res.Confidence,
                        res.MatchMethod,
                        JsonSerializer.Serialize(res.Candidates),
                        item.Status);
                }
                else
                {
                    if (res.RequiresConfirmation && res.Confidence >= ReviewThreshold)
                    {
                        reviewCount++;
                    }
                    else
                    {
                        unmatchedCount++;
                    }

                    db.UpdateScheduleItemMatch(
                        item.Id,
                        null,
                        res.Confidence,
                        res.MatchMethod,
                        JsonSerializer.Serialize(res.Candidates),
                        item.Status);
                }
            }

            var reasonCounts = new Dictionary<string, int>(StringComparer.Ordinal)
            {
                ["BOOK_SERIES_NOT_CONFIGURED"] = 0,
                ["GRADE_NOT_CONFIGURED"] = 0,
                ["NO_INDEXED_TEXTBOOK"] = 0,
                ["NO_CATALOG_LESSONS"] = 0,
                ["CATALOG_STALE"] = 0,
                ["CATALOG_QA_FAILED"] = 0,
                ["BELOW_REVIEW_THRESHOLD"] = 0,
                ["AMBIGUOUS_MATCH"] = 0,
                ["SCHEDULE_ITEM_SKIPPED"] = 0
            };

            foreach (var r in results)
            {
                if (string.IsNullOrEmpty(r.Reason)) continue;
                reasonCounts[r.Reason] = reasonCounts.TryGetValue(r.Reason, out var cur) ? cur + 1 : 1;
            }

            var total = items.Count;
            var eligible = total - skippedCount;

            return new ScheduleResolveSummary
            {
                Total = total,
                Eligible = eligible,
                AutoMatched = matchedCount,
                ReviewRequired = reviewCount,
                Unresolved = unmatchedCount,
                Skipped = skippedCount,
                MatchedCount = matchedCount,
                ReviewCount = reviewCount,
                UnmatchedCount = unmatchedCount,
                SpecialistSkippedCount = skippedCount,
                ReasonCounts = reasonCounts,
                Results = results
            };
        }

        private static LessonCandidateItem ToCandidateItem(
            ResolvedTextbookInfo tb,
            CatalogLessonRecord lesson,
            double score,
            bool isStale)
        {
            return new LessonCandidateItem
            {
                LessonId = lesson.Id,
                Title = lesson.Title,
                TextbookId = tb.Id,
                TextbookTitle = tb.Title,
                Volume = tb.Volume,
                StartPage = lesson.StartPage,
                EndPage = lesson.EndPage,
                Score = score,
                Status = lesson.Status,
                IsStale = isStale
            };
        }
    }
}
