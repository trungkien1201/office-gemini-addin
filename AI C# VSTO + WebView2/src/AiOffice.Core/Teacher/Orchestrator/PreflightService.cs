using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using AiOffice.Core.Teacher.Catalog;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Schedule;
using AiOffice.Core.Teacher.Templates;

namespace AiOffice.Core.Teacher.Orchestrator
{
    /// <summary>
    /// Evaluates profile completeness, schedule parse QA, indexed/cataloged textbooks,
    /// ambiguous/missing sources, and Word template readiness before week generation runs.
    /// </summary>
    public static class PreflightService
    {
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        public static PreflightResult Evaluate(
            TeacherDbContext db,
            string scheduleId,
            TeachingProfileV2? profile = null,
            PreflightOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (string.IsNullOrWhiteSpace(scheduleId)) throw new ArgumentException("scheduleId không được để trống.", nameof(scheduleId));

            var schedule = db.GetSchedule(scheduleId);
            var items = schedule?.Items ?? db.GetScheduleItems(scheduleId);
            return Evaluate(profile, schedule, items, db, options);
        }

        public static PreflightResult EvaluateItems(
            TeachingProfileV2? profile,
            IReadOnlyList<ScheduleItemV2>? items,
            TeacherDbContext? db = null,
            PreflightOptions? options = null)
        {
            var records = new List<TeachingScheduleItemRecord>();
            if (items != null)
            {
                foreach (var it in items)
                {
                    if (it == null) continue;
                    records.Add(new TeachingScheduleItemRecord
                    {
                        Id = string.IsNullOrWhiteSpace(it.Id) ? Guid.NewGuid().ToString() : it.Id,
                        Date = it.TeachingDate,
                        DayOfWeek = it.DayOfWeek,
                        PeriodNumber = it.SchedulePeriod,
                        Subject = !string.IsNullOrWhiteSpace(it.OriginalSubject) ? it.OriginalSubject : it.CanonicalSubject,
                        LessonTitle = !string.IsNullOrWhiteSpace(it.NormalizedLessonTitle) ? it.NormalizedLessonTitle : it.OriginalLessonTitle,
                        LessonPart = it.LessonPart,
                        Adjustment = it.RawAdjustments,
                        TeacherType = it.IsSpecialist ? "specialist" : "homeroom",
                        ShouldGenerate = it.ShouldGenerate ? 1 : 0,
                        ParseConfidence = it.ParseConfidence,
                        RawText = it.RawText
                    });
                }
            }

            return Evaluate(profile, null, records, db, options);
        }

        public static PreflightResult Evaluate(
            TeachingProfileV2? profile,
            TeachingScheduleRecord? schedule,
            IReadOnlyList<TeachingScheduleItemRecord>? items,
            TeacherDbContext? db = null,
            PreflightOptions? options = null)
        {
            var opts = options ?? new PreflightOptions();
            var result = new PreflightResult();
            var resolvedItemIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var resolvedIssueIds = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            if (opts.ExistingDecisions != null)
            {
                foreach (var decRecord in opts.ExistingDecisions)
                {
                    if (!string.IsNullOrWhiteSpace(decRecord.IssueId))
                    {
                        resolvedIssueIds.Add(decRecord.IssueId);
                    }

                    try
                    {
                        var parsed = JsonSerializer.Deserialize<WeekRunDecisionInput>(decRecord.DecisionJson, JsonOptions);
                        if (parsed != null && !string.IsNullOrWhiteSpace(parsed.ItemId))
                        {
                            resolvedItemIds.Add(parsed.ItemId!);
                        }
                    }
                    catch
                    {
                        // Ignore malformed decision JSON metadata when scanning preflight overrides.
                    }
                }
            }

            // 1. Profile validation
            if (profile == null)
            {
                var issueId = "profile_null";
                result.BlockingIssues.Add(new PreflightIssue
                {
                    Id = issueId,
                    Code = "PROFILE_NULL",
                    Severity = "blocking",
                    Category = "profile",
                    Message = "Chưa cấu hình hồ sơ giảng dạy (TeachingProfileV2).",
                    CanAutoResolve = opts.AutoResolveSafeDefaults
                });
                result.SuggestedDecisions.Add(new SuggestedDecision
                {
                    IssueId = issueId,
                    DecisionType = "set_grade",
                    RecommendedAction = "set_grade_and_series",
                    Label = "Thiết lập khối lớp và bộ sách mặc định",
                    Grade = 3,
                    BookSeriesId = "ket-noi-tri-thuc"
                });
            }
            else
            {
                var profileVal = TeachingProfileService.ValidateTeachingProfileV2(profile);
                foreach (var b in profileVal.BlockingIssues)
                {
                    var issueId = !string.IsNullOrWhiteSpace(b.Subject)
                        ? $"profile_{b.Code}_{TeacherUtils.SlugifyVietnamese(b.Subject)}"
                        : $"profile_{b.Code}";

                    result.BlockingIssues.Add(new PreflightIssue
                    {
                        Id = issueId,
                        Code = b.Code,
                        Severity = "blocking",
                        Category = "profile",
                        Subject = b.Subject,
                        Message = b.Message,
                        CanAutoResolve = opts.AutoResolveSafeDefaults
                    });

                    if (string.Equals(b.Code, "GRADE_NOT_CONFIGURED", StringComparison.Ordinal))
                    {
                        result.SuggestedDecisions.Add(new SuggestedDecision
                        {
                            IssueId = issueId,
                            DecisionType = "set_grade",
                            RecommendedAction = "set_grade",
                            Label = "Chọn khối lớp giảng dạy (1-5)",
                            Grade = 3
                        });
                    }
                    else if (string.Equals(b.Code, "BOOK_SERIES_MISSING", StringComparison.Ordinal))
                    {
                        result.SuggestedDecisions.Add(new SuggestedDecision
                        {
                            IssueId = issueId,
                            Subject = b.Subject,
                            DecisionType = "confirm_book_series",
                            RecommendedAction = "confirm_book_series",
                            Label = $"Chọn bộ sách giáo khoa cho môn {b.Subject ?? "chính"}",
                            BookSeriesId = "ket-noi-tri-thuc",
                            Volume = profile.TextbookVolume > 0 ? profile.TextbookVolume : 1
                        });
                    }
                }

                foreach (var w in profileVal.Warnings)
                {
                    result.Warnings.Add(new PreflightIssue
                    {
                        Id = $"profile_warn_{w.Code}",
                        Code = w.Code,
                        Severity = "warning",
                        Category = "profile",
                        Subject = w.Subject,
                        Message = w.Message,
                        CanAutoResolve = true
                    });
                }
            }

            // 2. Schedule parse & QA validation
            if (schedule != null && string.Equals(schedule.ParseStatus, "error", StringComparison.OrdinalIgnoreCase))
            {
                result.BlockingIssues.Add(new PreflightIssue
                {
                    Id = "schedule_parse_error",
                    Code = "SCHEDULE_PARSE_ERROR",
                    Severity = "blocking",
                    Category = "schedule",
                    Message = string.IsNullOrWhiteSpace(schedule.ParseError)
                        ? "Không thể đọc tệp kế hoạch dạy học tuần."
                        : schedule.ParseError!,
                    CanAutoResolve = false
                });
            }

            var itemList = items ?? Array.Empty<TeachingScheduleItemRecord>();
            if (itemList.Count == 0)
            {
                result.BlockingIssues.Add(new PreflightIssue
                {
                    Id = "schedule_empty",
                    Code = "SCHEDULE_EMPTY",
                    Severity = "blocking",
                    Category = "schedule",
                    Message = "Kế hoạch dạy học tuần chưa có tiết học nào.",
                    CanAutoResolve = false
                });
            }
            else
            {
                var qaInputs = new List<ScheduleItemV2>(itemList.Count);
                foreach (var rec in itemList)
                {
                    if (rec == null) continue;
                    var v2 = ConvertRecordToScheduleItemV2(rec, profile);
                    qaInputs.Add(v2);
                }

                var meta = schedule != null
                    ? new ScheduleMetadata
                    {
                        WeekNumber = schedule.WeekNumber,
                        StartDate = schedule.StartDate ?? string.Empty,
                        EndDate = schedule.EndDate ?? string.Empty
                    }
                    : new ScheduleMetadata();

                var qa = ScheduleParserQa.Validate(qaInputs, meta);
                foreach (var err in qa.FatalErrors)
                {
                    result.BlockingIssues.Add(new PreflightIssue
                    {
                        Id = $"schedule_fatal_{err.Code}_{err.RowIndex?.ToString() ?? "all"}",
                        Code = err.Code,
                        Severity = "blocking",
                        Category = "schedule",
                        Message = err.Message,
                        CanAutoResolve = false
                    });
                }

                foreach (var warn in qa.Warnings)
                {
                    result.Warnings.Add(new PreflightIssue
                    {
                        Id = $"schedule_warn_{warn.Code}_{warn.RowIndex?.ToString() ?? "all"}",
                        Code = warn.Code,
                        Severity = "warning",
                        Category = "schedule",
                        Message = warn.Message,
                        CanAutoResolve = true
                    });
                }
            }

            // If grade is missing or invalid, stop deep textbook/template checks (cannot look up by grade)
            if (profile == null || !profile.Grade.HasValue || profile.Grade.Value < 1 || profile.Grade.Value > 5)
            {
                result.RequiresDecisions = result.BlockingIssues.Count > 0;
                result.CanProceedAutomatically = result.BlockingIssues.Count == 0;
                return result;
            }

            var grade = profile.Grade.Value;
            var bookSeriesList = db != null ? db.ListBookSeries() : new List<BookSeriesRecord>();
            var checkedTemplateSubjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var checkedUnderstandingTextbooks = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            // 3. Per-item textbook, catalog, source, template, and special-policy inspection
            foreach (var item in itemList)
            {
                if (item == null) continue;

                var isSpecialist = item.ShouldGenerate == 0 ||
                                   string.Equals(item.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase) ||
                                   LessonResolver.IsSpecialistSubject(item.Subject);
                if (isSpecialist)
                {
                    result.SkippedSpecialistCount++;
                    continue;
                }

                var itemV2 = ConvertRecordToScheduleItemV2(item, profile);
                if (string.Equals(itemV2.GenerationPolicy, "SKIP_HOLIDAY", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(itemV2.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase))
                {
                    result.SkippedSpecialistCount++;
                    continue;
                }

                var canonicalSubject = !string.IsNullOrWhiteSpace(itemV2.CanonicalSubject)
                    ? itemV2.CanonicalSubject
                    : TeacherUtils.NormalizeSubjectName(item.Subject);

                var itemHasBlocking = false;
                var itemHasDecisionOverride = resolvedItemIds.Contains(item.Id) ||
                    string.Equals(item.MatchMethod, "manual_confirmed", StringComparison.OrdinalIgnoreCase);

                // 3a. Subject Template check (once per subject)
                if (db != null && !string.IsNullOrWhiteSpace(canonicalSubject) && checkedTemplateSubjects.Add(canonicalSubject))
                {
                    InspectSubjectTemplate(db, item.Subject, canonicalSubject, grade, opts, result);
                }

                // 3b. Textbook & Catalog check for textbook-policy subjects
                var isTextbookSubject = string.Equals(itemV2.SourcePolicy, "textbook", StringComparison.OrdinalIgnoreCase);
                if (isTextbookSubject && !itemHasDecisionOverride)
                {
                    var rawSeries = TeachingProfileService.ResolveBookSeriesForSubject(profile, canonicalSubject);
                    var seriesId = ResolveBookSeriesId(rawSeries, bookSeriesList);

                    if (string.IsNullOrWhiteSpace(seriesId))
                    {
                        var issueId = $"series_missing_{item.Id}";
                        var issue = new PreflightIssue
                        {
                            Id = issueId,
                            Code = "TEXTBOOK_NOT_CONFIGURED",
                            Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                            Category = "textbook",
                            ItemId = item.Id,
                            Subject = canonicalSubject,
                            Message = $"Chưa cấu hình bộ sách cho môn {canonicalSubject}.",
                            CanAutoResolve = !opts.StrictSourceGating
                        };

                        if (opts.StrictSourceGating && !resolvedIssueIds.Contains(issueId))
                        {
                            result.BlockingIssues.Add(issue);
                            itemHasBlocking = true;
                        }
                        else
                        {
                            result.RepairableIssues.Add(issue);
                        }

                        result.SuggestedDecisions.Add(new SuggestedDecision
                        {
                            IssueId = issueId,
                            ItemId = item.Id,
                            Subject = canonicalSubject,
                            DecisionType = "confirm_book_series",
                            RecommendedAction = "confirm_book_series",
                            Label = $"Chọn bộ sách cho môn {canonicalSubject}",
                            BookSeriesId = "ket-noi-tri-thuc",
                            Volume = profile.TextbookVolume > 0 ? profile.TextbookVolume : 1
                        });
                    }
                    else if (db != null)
                    {
                        var allBooks = db.ListTextbooks(seriesId, grade, subject: null, volume: null)
                            .Where(b => string.Equals(TeacherUtils.NormalizeSubjectName(b.Subject), TeacherUtils.NormalizeSubjectName(canonicalSubject), StringComparison.OrdinalIgnoreCase))
                            .ToList();

                        if (allBooks.Count == 0)
                        {
                            var issueId = $"tb_not_found_{item.Id}";
                            var issue = new PreflightIssue
                            {
                                Id = issueId,
                                Code = "TEXTBOOK_NOT_FOUND",
                                Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                                Category = "textbook",
                                ItemId = item.Id,
                                Subject = canonicalSubject,
                                Message = $"Chưa có SGK {canonicalSubject} lớp {grade} bộ '{seriesId}' trong kho tài liệu.",
                                CanAutoResolve = !opts.StrictSourceGating
                            };

                            if (opts.StrictSourceGating && !resolvedIssueIds.Contains(issueId))
                            {
                                result.BlockingIssues.Add(issue);
                                itemHasBlocking = true;
                            }
                            else
                            {
                                result.RepairableIssues.Add(issue);
                            }

                            result.SuggestedDecisions.Add(new SuggestedDecision
                            {
                                IssueId = issueId,
                                ItemId = item.Id,
                                Subject = canonicalSubject,
                                DecisionType = "set_source_mode",
                                RecommendedAction = "missing_source",
                                Label = $"Soạn theo chuẩn CT GDPT 2018 (không có SGK PDF) cho {canonicalSubject}",
                                SourceMode = "missing_source"
                            });
                        }
                        else
                        {
                            var indexedBooks = allBooks
                                .Where(tb => string.Equals(tb.IndexStatus, "indexed", StringComparison.OrdinalIgnoreCase))
                                .ToList();

                            if (indexedBooks.Count == 0)
                            {
                                var pendingTb = allBooks[0];
                                var issueId = $"tb_index_pending_{item.Id}";
                                var issue = new PreflightIssue
                                {
                                    Id = issueId,
                                    Code = "TEXTBOOK_INDEX_PENDING",
                                    Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                                    Category = "textbook",
                                    ItemId = item.Id,
                                    Subject = canonicalSubject,
                                    TextbookId = pendingTb.Id,
                                    Message = $"SGK {pendingTb.Title} chưa hoàn tất lập chỉ mục (trạng thái: {pendingTb.IndexStatus}).",
                                    CanAutoResolve = !opts.StrictSourceGating
                                };

                                if (opts.StrictSourceGating && !resolvedIssueIds.Contains(issueId))
                                {
                                    result.BlockingIssues.Add(issue);
                                    itemHasBlocking = true;
                                }
                                else
                                {
                                    result.RepairableIssues.Add(issue);
                                }
                            }
                            else
                            {
                                var totalCurrentLessons = 0;
                                foreach (var tb in indexedBooks)
                                {
                                    var lessons = db.GetCatalogLessons(tb.Id);
                                    totalCurrentLessons += lessons.Count(l =>
                                        l.TextbookIndexRevision == tb.IndexRevision &&
                                        !string.Equals(l.Status, "rejected", StringComparison.OrdinalIgnoreCase));

                                    if (!string.IsNullOrWhiteSpace(tb.UnderstandingStatus) &&
                                        !string.Equals(tb.UnderstandingStatus, "completed", StringComparison.OrdinalIgnoreCase) &&
                                        checkedUnderstandingTextbooks.Add(tb.Id))
                                    {
                                        result.Warnings.Add(new PreflightIssue
                                        {
                                            Id = $"tb_understanding_{tb.Id}",
                                            Code = "TEXTBOOK_UNDERSTANDING_PARTIAL",
                                            Severity = "warning",
                                            Category = "textbook",
                                            Subject = canonicalSubject,
                                            TextbookId = tb.Id,
                                            Message = $"SGK {tb.Title} chưa hoàn tất phân tích đa phương thức (trạng thái: {tb.UnderstandingStatus}).",
                                            CanAutoResolve = true
                                        });
                                    }
                                }

                                if (totalCurrentLessons == 0)
                                {
                                    var issueId = $"catalog_missing_{item.Id}";
                                    var issue = new PreflightIssue
                                    {
                                        Id = issueId,
                                        Code = "CATALOG_MISSING",
                                        Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                                        Category = "textbook",
                                        ItemId = item.Id,
                                        Subject = canonicalSubject,
                                        TextbookId = indexedBooks[0].Id,
                                        Message = $"SGK {indexedBooks[0].Title} chưa có mục lục bài học (Lesson Catalog).",
                                        CanAutoResolve = !opts.StrictSourceGating
                                    };

                                    if (opts.StrictSourceGating && !resolvedIssueIds.Contains(issueId))
                                    {
                                        result.BlockingIssues.Add(issue);
                                        itemHasBlocking = true;
                                    }
                                    else
                                    {
                                        result.RepairableIssues.Add(issue);
                                    }
                                }
                                else
                                {
                                    var resolved = LessonResolver.ResolveLesson(db, item, new LessonResolveContext
                                    {
                                        Profile = profile,
                                        Schedule = schedule,
                                        SeriesId = seriesId,
                                        Grade = grade
                                    });

                                    if (resolved.IsAmbiguous)
                                    {
                                        var issueId = $"ambiguous_{item.Id}";
                                        var cands = MapCandidates(resolved.Candidates);
                                        var issue = new PreflightIssue
                                        {
                                            Id = issueId,
                                            Code = "AMBIGUOUS_MATCH",
                                            Severity = opts.AutoResolveSafeDefaults ? "repairable" : "blocking",
                                            Category = "source",
                                            ItemId = item.Id,
                                            Subject = canonicalSubject,
                                            Message = $"Bài '{item.LessonTitle}' ({canonicalSubject}) khớp mơ hồ với nhiều mục bài học trong SGK.",
                                            CanAutoResolve = opts.AutoResolveSafeDefaults,
                                            Candidates = cands
                                        };

                                        if (!opts.AutoResolveSafeDefaults && !resolvedIssueIds.Contains(issueId))
                                        {
                                            result.BlockingIssues.Add(issue);
                                            itemHasBlocking = true;
                                        }
                                        else
                                        {
                                            result.RepairableIssues.Add(issue);
                                        }

                                        if (resolved.Candidates.Count > 0)
                                        {
                                            var top = resolved.Candidates[0];
                                            result.SuggestedDecisions.Add(new SuggestedDecision
                                            {
                                                IssueId = issueId,
                                                ItemId = item.Id,
                                                Subject = canonicalSubject,
                                                DecisionType = "select_catalog_lesson",
                                                RecommendedAction = "accept_candidate",
                                                Label = $"Chọn bài '{top.Title}' (tr. {top.StartPage}-{top.EndPage})",
                                                SelectedLessonId = top.LessonId,
                                                SelectedTextbookId = top.TextbookId
                                            });
                                        }
                                    }
                                    else if (!resolved.Matched)
                                    {
                                        var issueId = $"source_missing_{item.Id}";
                                        var cands = MapCandidates(resolved.Candidates);
                                        var issue = new PreflightIssue
                                        {
                                            Id = issueId,
                                            Code = string.IsNullOrWhiteSpace(resolved.Reason) ? "SOURCE_MISSING" : resolved.Reason,
                                            Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                                            Category = "source",
                                            ItemId = item.Id,
                                            Subject = canonicalSubject,
                                            Message = $"Không khớp tự động được bài '{item.LessonTitle}' ({canonicalSubject}) trong danh mục SGK ({resolved.Reason}).",
                                            CanAutoResolve = !opts.StrictSourceGating,
                                            Candidates = cands
                                        };

                                        if (opts.StrictSourceGating && !resolvedIssueIds.Contains(issueId))
                                        {
                                            result.BlockingIssues.Add(issue);
                                            itemHasBlocking = true;
                                        }
                                        else
                                        {
                                            result.RepairableIssues.Add(issue);
                                        }

                                        result.SuggestedDecisions.Add(new SuggestedDecision
                                        {
                                            IssueId = issueId,
                                            ItemId = item.Id,
                                            Subject = canonicalSubject,
                                            DecisionType = "set_source_mode",
                                            RecommendedAction = "missing_source",
                                            Label = $"Soạn theo chuẩn CT GDPT 2018 cho bài '{item.LessonTitle}'",
                                            SourceMode = "missing_source"
                                        });
                                    }
                                }
                            }
                        }
                    }
                }

                // 3c. GDĐP, STEM, Library, AI policy checks
                if (string.Equals(itemV2.ParsedAdjustments?.Type, "local_education", StringComparison.OrdinalIgnoreCase) &&
                    (profile.LocalEducationResources == null || profile.LocalEducationResources.Count == 0))
                {
                    var issueId = $"gddp_missing_{item.Id}";
                    var issue = new PreflightIssue
                    {
                        Id = issueId,
                        Code = "LOCAL_EDUCATION_RESOURCE_MISSING",
                        Severity = opts.StrictSourceGating ? "blocking" : "warning",
                        Category = "source",
                        ItemId = item.Id,
                        Subject = canonicalSubject,
                        Message = $"Chưa có tài liệu Giáo dục địa phương cho chủ đề '{itemV2.ParsedAdjustments!.Topic}'.",
                        CanAutoResolve = !opts.StrictSourceGating
                    };
                    if (opts.StrictSourceGating && !itemHasDecisionOverride && !resolvedIssueIds.Contains(issueId))
                    {
                        result.BlockingIssues.Add(issue);
                        itemHasBlocking = true;
                    }
                    else
                    {
                        result.Warnings.Add(issue);
                    }
                }

                if (string.Equals(itemV2.ParsedAdjustments?.Type, "stem", StringComparison.OrdinalIgnoreCase) &&
                    (profile.StemResources == null || profile.StemResources.Count == 0))
                {
                    var issueId = $"stem_missing_{item.Id}";
                    var issue = new PreflightIssue
                    {
                        Id = issueId,
                        Code = "STEM_RESOURCE_MISSING",
                        Severity = opts.StrictSourceGating ? "blocking" : "warning",
                        Category = "source",
                        ItemId = item.Id,
                        Subject = canonicalSubject,
                        Message = $"Chưa có tài liệu hướng dẫn STEM cho chủ đề '{itemV2.ParsedAdjustments!.Topic}'.",
                        CanAutoResolve = !opts.StrictSourceGating
                    };
                    if (opts.StrictSourceGating && !itemHasDecisionOverride && !resolvedIssueIds.Contains(issueId))
                    {
                        result.BlockingIssues.Add(issue);
                        itemHasBlocking = true;
                    }
                    else
                    {
                        result.Warnings.Add(issue);
                    }
                }

                if (string.Equals(canonicalSubject, "Thư viện", StringComparison.OrdinalIgnoreCase))
                {
                    var libPolicy = !string.IsNullOrWhiteSpace(profile.LibraryPolicy)
                        ? profile.LibraryPolicy
                        : profile.SpecialLessonRules?.LibraryPolicy;
                    if (string.IsNullOrWhiteSpace(libPolicy))
                    {
                        var issueId = $"library_policy_{item.Id}";
                        var issue = new PreflightIssue
                        {
                            Id = issueId,
                            Code = "LIBRARY_POLICY_UNCONFIGURED",
                            Severity = opts.StrictSourceGating ? "blocking" : "repairable",
                            Category = "profile",
                            ItemId = item.Id,
                            Subject = canonicalSubject,
                            Message = "Tiết Thư viện chưa cấu hình quy ước xử lý trong hồ sơ.",
                            CanAutoResolve = !opts.StrictSourceGating
                        };
                        if (opts.StrictSourceGating && !itemHasDecisionOverride && !resolvedIssueIds.Contains(issueId))
                        {
                            result.BlockingIssues.Add(issue);
                            itemHasBlocking = true;
                        }
                        else
                        {
                            result.RepairableIssues.Add(issue);
                        }

                        result.SuggestedDecisions.Add(new SuggestedDecision
                        {
                            IssueId = issueId,
                            ItemId = item.Id,
                            Subject = canonicalSubject,
                            DecisionType = "set_library_policy",
                            RecommendedAction = "set_library_policy",
                            Label = "Áp dụng quy ước hoạt động đọc thư viện",
                            LibraryPolicy = "library_activity"
                        });
                    }
                }

                if (itemV2.Tags.Any(t => string.Equals(t, "AI", StringComparison.OrdinalIgnoreCase)) &&
                    string.IsNullOrWhiteSpace(profile.SpecialLessonRules?.AiTagPolicy))
                {
                    result.Warnings.Add(new PreflightIssue
                    {
                        Id = $"ai_tag_{item.Id}",
                        Code = "AI_TAG_POLICY_MISSING",
                        Severity = "warning",
                        Category = "profile",
                        ItemId = item.Id,
                        Subject = canonicalSubject,
                        Message = $"Tiết {canonicalSubject} có nhãn TC-AI chưa có chính sách riêng trong hồ sơ.",
                        CanAutoResolve = true
                    });
                }

                if (!itemHasBlocking)
                {
                    result.ReadyItemsCount++;
                }
            }

            result.RequiresDecisions = result.BlockingIssues.Count > 0;
            result.CanProceedAutomatically = result.BlockingIssues.Count == 0;
            return result;
        }

        internal static string? ResolveBookSeriesId(string? rawSeries, IReadOnlyList<BookSeriesRecord> seriesList)
        {
            if (string.IsNullOrWhiteSpace(rawSeries)) return null;
            var target = rawSeries!.Trim();
            var targetSlug = TeacherUtils.SlugifyVietnamese(target);

            foreach (var bs in seriesList)
            {
                if (string.Equals(bs.Id, target, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(bs.Slug, target, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(bs.Slug, targetSlug, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(bs.Name, target, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(TeacherUtils.SlugifyVietnamese(bs.Name), targetSlug, StringComparison.OrdinalIgnoreCase))
                {
                    return bs.Id;
                }
            }

            if (targetSlug.IndexOf("ket-noi", StringComparison.OrdinalIgnoreCase) >= 0) return "ket-noi-tri-thuc";
            if (targetSlug.IndexOf("canh-dieu", StringComparison.OrdinalIgnoreCase) >= 0) return "canh-dieu";
            if (targetSlug.IndexOf("chan-troi", StringComparison.OrdinalIgnoreCase) >= 0) return "chan-troi-sang-tao";

            return target;
        }

        private static void InspectSubjectTemplate(
            TeacherDbContext db,
            string rawSubject,
            string canonicalSubject,
            int grade,
            PreflightOptions opts,
            PreflightResult result)
        {
            var tpl = db.GetSubjectTemplateBySubject(rawSubject, grade)
                      ?? db.GetSubjectTemplateBySubject(canonicalSubject, grade);

            if (tpl == null)
            {
                result.Warnings.Add(new PreflightIssue
                {
                    Id = $"tpl_missing_{TeacherUtils.SlugifyVietnamese(canonicalSubject)}",
                    Code = "TEMPLATE_MISSING",
                    Severity = "warning",
                    Category = "template",
                    Subject = canonicalSubject,
                    Message = $"Chưa tải lên mẫu Word riêng cho môn {canonicalSubject} (Lớp {grade}); sẽ dùng mẫu chuẩn A4 mặc định.",
                    CanAutoResolve = true
                });
                return;
            }

            if (string.IsNullOrWhiteSpace(tpl.DocxPath) || !File.Exists(tpl.DocxPath))
            {
                result.RepairableIssues.Add(new PreflightIssue
                {
                    Id = $"tpl_file_missing_{tpl.Id}",
                    Code = "TEMPLATE_FILE_MISSING",
                    Severity = "repairable",
                    Category = "template",
                    Subject = canonicalSubject,
                    TemplateId = tpl.Id,
                    Message = $"Không tìm thấy tệp mẫu Word '{tpl.Name}' trên đĩa; sẽ dùng mẫu chuẩn A4 mặc định.",
                    CanAutoResolve = true
                });
                return;
            }

            if (string.IsNullOrWhiteSpace(tpl.AnalyzedJson))
            {
                var issue = new PreflightIssue
                {
                    Id = $"tpl_unanalyzed_{tpl.Id}",
                    Code = "TEMPLATE_UNANALYZED",
                    Severity = opts.RequireAnalyzedTemplates ? "blocking" : "repairable",
                    Category = "template",
                    Subject = canonicalSubject,
                    TemplateId = tpl.Id,
                    Message = $"Mẫu Word '{tpl.Name}' cho môn {canonicalSubject} chưa được phân tích cấu trúc.",
                    CanAutoResolve = !opts.RequireAnalyzedTemplates
                };

                if (opts.RequireAnalyzedTemplates)
                {
                    result.BlockingIssues.Add(issue);
                }
                else
                {
                    result.RepairableIssues.Add(issue);
                }
                return;
            }

            try
            {
                var profile = DeserializeTemplateProfile(tpl.AnalyzedJson!);
                var bytes = File.ReadAllBytes(tpl.DocxPath);
                var staleness = WordTemplateAnalyzer.IsTemplateAnalysisStale(profile, bytes);
                if (staleness.IsStale)
                {
                    result.RepairableIssues.Add(new PreflightIssue
                    {
                        Id = $"tpl_stale_{tpl.Id}",
                        Code = "TEMPLATE_STALE",
                        Severity = "repairable",
                        Category = "template",
                        Subject = canonicalSubject,
                        TemplateId = tpl.Id,
                        Message = $"Mẫu Word '{tpl.Name}' đã thay đổi so với bản phân tích trước ({staleness.Reason}); sẽ tự động phân tích lại khi xuất.",
                        CanAutoResolve = true
                    });
                }
            }
            catch
            {
                result.RepairableIssues.Add(new PreflightIssue
                {
                    Id = $"tpl_invalid_analysis_{tpl.Id}",
                    Code = "TEMPLATE_ANALYSIS_INVALID",
                    Severity = "repairable",
                    Category = "template",
                    Subject = canonicalSubject,
                    TemplateId = tpl.Id,
                    Message = $"Dữ liệu phân tích mẫu '{tpl.Name}' không hợp lệ; sẽ phân tích lại khi xuất.",
                    CanAutoResolve = true
                });
            }
        }

        internal static TemplateAnalysisProfile? DeserializeTemplateProfile(string? analyzedJson)
        {
            if (string.IsNullOrWhiteSpace(analyzedJson)) return null;
            using var doc = JsonDocument.Parse(analyzedJson!);
            if (doc.RootElement.ValueKind == JsonValueKind.Object &&
                doc.RootElement.TryGetProperty("template", out var tplProp) &&
                tplProp.ValueKind == JsonValueKind.Object)
            {
                var full = JsonSerializer.Deserialize<WordTemplateAnalysis>(analyzedJson!, JsonOptions);
                return full?.ToProfile();
            }

            return JsonSerializer.Deserialize<TemplateAnalysisProfile>(analyzedJson!, JsonOptions);
        }

        private static List<PreflightCandidate> MapCandidates(IReadOnlyList<LessonCandidateItem>? candidates)
        {
            var list = new List<PreflightCandidate>();
            if (candidates == null) return list;
            foreach (var c in candidates)
            {
                list.Add(new PreflightCandidate
                {
                    LessonId = c.LessonId,
                    TextbookId = c.TextbookId,
                    TextbookTitle = c.TextbookTitle,
                    Title = c.Title,
                    Volume = c.Volume,
                    StartPage = c.StartPage,
                    EndPage = c.EndPage,
                    Score = c.Score,
                    Status = c.Status
                });
            }
            return list;
        }

        private static ScheduleItemV2 ConvertRecordToScheduleItemV2(TeachingScheduleItemRecord rec, TeachingProfileV2? profile)
        {
            var rawTitle = rec.LessonTitle ?? string.Empty;
            if (!string.IsNullOrWhiteSpace(rec.LessonPart) &&
                !string.IsNullOrWhiteSpace(rawTitle) &&
                rawTitle.IndexOf(rec.LessonPart!, StringComparison.OrdinalIgnoreCase) < 0)
            {
                rawTitle = $"{rawTitle} ({rec.LessonPart})";
            }

            var itemV2 = ScheduleRowNormalizer.CreateScheduleItemV2(
                id: rec.Id,
                teachingDate: rec.Date,
                dayOfWeek: rec.DayOfWeek,
                schedulePeriod: rec.PeriodNumber ?? 1,
                rawSubject: rec.Subject,
                rawTitle: rawTitle,
                rawAdjustment: rec.Adjustment,
                profile: profile,
                parseConfidence: rec.ParseConfidence > 0 ? rec.ParseConfidence : 0.95);

            if (!string.IsNullOrWhiteSpace(rec.LessonPart) && string.IsNullOrWhiteSpace(itemV2.LessonPart))
            {
                itemV2.LessonPart = rec.LessonPart;
            }

            if (rec.ShouldGenerate == 0 || string.Equals(rec.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase))
            {
                itemV2.IsSpecialist = true;
                itemV2.ShouldGenerate = false;
                itemV2.TeacherOwnership = "specialist";
                itemV2.GenerationPolicy = "SKIP_SPECIALIST";
                itemV2.SourcePolicy = "none";
            }

            return itemV2;
        }
    }
}
