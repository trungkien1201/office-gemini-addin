using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Blueprint
{
    /// <summary>
    /// Coordinates weekly lesson grouping, part allocations, and chronological dependency graph construction.
    /// Exact C# port of src/teacher/week-blueprint/lessonFamily.js and weekBlueprint.js.
    /// </summary>
    public static class WeekBlueprintBuilder
    {
        private static readonly Regex LeadingLessonNumberRegex = new Regex(@"^bài\s*\d+[\s:\-–—\.]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LeadingReadPracticeRegex = new Regex(@"^luyện\s*đọc[\s:\-–—\.]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LeadingDictationRegex = new Regex(@"^nghe\s*[-–—:]?\s*viết[\s:\-–—\.]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LeadingExtraPrefixRegex = new Regex(@"^(?:luyện\s*viết|tăng\s*cường|ôn\s*tập|thực\s*hành|hoạt\s*động\s*đọc|chuẩn\s*bị)[\s:\-–—\.]*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex BracketSegmentRegex = new Regex(@"[\(\[\{][^\)\]\}]*[\)\]\}]", RegexOptions.Compiled);
        private static readonly Regex MathMixedPracticeTitleRegex = new Regex(@"luyện\s*tập\s*chung", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex LibraryPrepRegex = new Regex(@"chuẩn\s*bị", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly string[] DateFormats = { "yyyy-MM-dd", "dd/MM/yyyy", "dd-MM-yyyy", "yyyy/MM/dd", "d/M/yyyy", "d-M-yyyy" };

        public static string NormalizeGroupTitle(string? title)
        {
            if (string.IsNullOrWhiteSpace(title)) return string.Empty;
            var s = title!.Normalize(NormalizationForm.FormC).ToLowerInvariant();
            s = LeadingLessonNumberRegex.Replace(s, string.Empty);
            s = LeadingReadPracticeRegex.Replace(s, string.Empty);
            s = LeadingDictationRegex.Replace(s, string.Empty);
            s = BracketSegmentRegex.Replace(s, string.Empty);
            s = Regex.Replace(s, @"[\s\-_:,.]+", " ");
            return s.Trim();
        }

        private static string NormalizeReinforcementAnchor(string? title)
        {
            var baseNorm = NormalizeGroupTitle(title);
            if (string.IsNullOrEmpty(baseNorm)) return string.Empty;
            var stripped = LeadingExtraPrefixRegex.Replace(baseNorm, string.Empty);
            stripped = Regex.Replace(stripped, @"[\s\-_:,.]+", " ").Trim();
            return string.IsNullOrEmpty(stripped) ? baseNorm : stripped;
        }

        public static LessonGroupsBuildResult BuildLessonGroups(
            IReadOnlyList<BlueprintScheduleItemInput>? items,
            TeachingProfileV2? profile = null)
        {
            var result = new LessonGroupsBuildResult();
            if (items == null || items.Count == 0)
            {
                return result;
            }

            var indexedItems = new List<(BlueprintScheduleItemInput Item, int OriginalIndex)>(items.Count);
            for (var idx = 0; idx < items.Count; idx++)
            {
                var it = items[idx];
                if (it != null)
                {
                    indexedItems.Add((it, idx));
                }
            }

            var sortedItems = indexedItems
                .OrderBy(pair => ParseDateKey(pair.Item.TeachingDate))
                .ThenBy(pair => string.IsNullOrWhiteSpace(pair.Item.TeachingDate) ? ParseDayRank(pair.Item.DayOfWeek) : 0)
                .ThenBy(pair => pair.Item.TeachingDate ?? string.Empty, StringComparer.Ordinal)
                .ThenBy(pair => pair.Item.SchedulePeriod)
                .ThenBy(pair => pair.OriginalIndex)
                .Select(pair => pair.Item)
                .ToList();

            var groupsMap = new Dictionary<string, LessonGroupBlueprint>(StringComparer.Ordinal);
            var orderedGroups = new List<LessonGroupBlueprint>();
            var processableItems = new List<BlueprintScheduleItemInput>();

            foreach (var item in sortedItems)
            {
                if (ShouldSkipSpecialist(item, profile))
                {
                    continue;
                }

                processableItems.Add(item);

                var itemId = EnsureItemId(item);
                var subject = ResolveCanonicalSubject(item);
                var tags = ResolveTags(item);
                var effectiveTitle = ResolveEffectiveTitle(item);
                var lessonNumber = item.LessonNumber;
                var isTc = tags.Any(t => string.Equals(t, "TC", StringComparison.OrdinalIgnoreCase)) ||
                           TeacherUtils.IsReinforcementSubject(item.OriginalSubject);

                var groupKey = string.Empty;
                var groupTitle = string.Empty;

                // B-pre: Check Tiếng Việt TC linking before creating a separate group
                if (string.Equals(subject, "Tiếng Việt", StringComparison.OrdinalIgnoreCase) && isTc)
                {
                    var matchAnchor = NormalizeReinforcementAnchor(effectiveTitle);
                    var foundParentKey = string.Empty;

                    foreach (var grp in orderedGroups)
                    {
                        if (!string.Equals(grp.CanonicalSubject, "Tiếng Việt", StringComparison.OrdinalIgnoreCase)) continue;
                        if (lessonNumber.HasValue && grp.LessonNumber == lessonNumber.Value)
                        {
                            foundParentKey = grp.GroupKey;
                            break;
                        }
                        var grpNorm = NormalizeGroupTitle(grp.Title);
                        if (!string.IsNullOrEmpty(grpNorm) && !string.IsNullOrEmpty(matchAnchor) &&
                            (grpNorm.IndexOf(matchAnchor, StringComparison.Ordinal) >= 0 ||
                             matchAnchor.IndexOf(grpNorm, StringComparison.Ordinal) >= 0))
                        {
                            foundParentKey = grp.GroupKey;
                            break;
                        }
                    }

                    if (!string.IsNullOrEmpty(foundParentKey))
                    {
                        groupKey = foundParentKey;
                    }
                    else if (lessonNumber.HasValue)
                    {
                        var normBase = NormalizeGroupTitle(effectiveTitle);
                        var baseSlug = TeacherUtils.SlugifyVietnamese(!string.IsNullOrEmpty(normBase) ? normBase : $"bai_{lessonNumber.Value}");
                        groupKey = $"{TeacherUtils.SlugifyVietnamese(subject)}_bai_{lessonNumber.Value}_{baseSlug}";
                        groupTitle = BuildLessonNumberTitle(lessonNumber.Value, effectiveTitle);
                    }
                    else
                    {
                        var tcSlug = TeacherUtils.SlugifyVietnamese(!string.IsNullOrWhiteSpace(effectiveTitle) ? effectiveTitle : "tang_cuong");
                        groupKey = $"tieng_viet_tc_{tcSlug}";
                        groupTitle = effectiveTitle;
                    }
                }
                // A. Explicit Lesson Number grouping (e.g. Bài 1, Bài 2)
                else if (lessonNumber.HasValue)
                {
                    var normBase = NormalizeGroupTitle(effectiveTitle);
                    var baseSlug = TeacherUtils.SlugifyVietnamese(!string.IsNullOrEmpty(normBase) ? normBase : $"bai_{lessonNumber.Value}");
                    groupKey = $"{TeacherUtils.SlugifyVietnamese(subject)}_bai_{lessonNumber.Value}_{baseSlug}";
                    groupTitle = BuildLessonNumberTitle(lessonNumber.Value, effectiveTitle);
                }
                // C. Toán Reinforcement (e.g. "Toán (TC)" or "Luyện tập chung")
                else if (string.Equals(subject, "Toán", StringComparison.OrdinalIgnoreCase) &&
                         (isTc || MathMixedPracticeTitleRegex.IsMatch(effectiveTitle)))
                {
                    groupKey = $"toan_tc_luyen_tap_chung_{item.TeachingDate ?? string.Empty}_p{item.SchedulePeriod}";
                    groupTitle = effectiveTitle;
                }
                // D. Generic grouping by Subject + Base Title (covers multi-period T1/T2 & Thư viện)
                else
                {
                    var norm = NormalizeGroupTitle(effectiveTitle);
                    if (string.IsNullOrEmpty(norm)) norm = "tiet_hoc";
                    groupKey = $"{TeacherUtils.SlugifyVietnamese(subject)}_{TeacherUtils.SlugifyVietnamese(norm)}";
                    groupTitle = effectiveTitle;
                }

                if (!groupsMap.TryGetValue(groupKey, out var group))
                {
                    group = new LessonGroupBlueprint
                    {
                        GroupKey = groupKey,
                        CanonicalSubject = subject,
                        Title = groupTitle,
                        LessonNumber = lessonNumber
                    };
                    groupsMap[groupKey] = group;
                    orderedGroups.Add(group);
                }

                group.Items.Add(item);
            }

            // Build PartAllocations, DependencyGraph, PreviousPartKey, and SharedContentSummary
            for (var gIdx = 0; gIdx < orderedGroups.Count; gIdx++)
            {
                var group = orderedGroups[gIdx];
                var grpItems = group.Items;
                var partAllocations = new List<PartAllocation>(grpItems.Count);
                string? externalSiblingPartKey = FindExternalSiblingPartKey(group, orderedGroups, gIdx);

                for (var i = 0; i < grpItems.Count; i++)
                {
                    var current = grpItems[i];
                    var currentId = EnsureItemId(current);
                    var partKey = ResolvePartKey(current, i);
                    var prevPartKey = i > 0 ? partAllocations[i - 1].PartKey : externalSiblingPartKey;
                    var prevItemId = i > 0 ? EnsureItemId(grpItems[i - 1]) : null;

                    var prerequisites = new List<string>();
                    if (i > 0)
                    {
                        prerequisites.Add(EnsureItemId(grpItems[i - 1]));
                    }

                    // Chronological dependencies for Math Reinforcement (cannot depend on future lessons)
                    var currentTags = ResolveTags(current);
                    var isCurrentMathTc = string.Equals(group.CanonicalSubject, "Toán", StringComparison.OrdinalIgnoreCase) &&
                                          (currentTags.Any(t => string.Equals(t, "TC", StringComparison.OrdinalIgnoreCase)) ||
                                           TeacherUtils.IsReinforcementSubject(current.OriginalSubject) ||
                                           MathMixedPracticeTitleRegex.IsMatch(ResolveEffectiveTitle(current)));

                    var contentNotToRepeat = new List<ContentNotToRepeatItem>();
                    for (var p = 0; p < i; p++)
                    {
                        contentNotToRepeat.Add(new ContentNotToRepeatItem
                        {
                            ItemId = EnsureItemId(grpItems[p]),
                            LessonPart = partAllocations[p].PartKey,
                            Title = ResolveEffectiveTitle(grpItems[p])
                        });
                    }

                    if (isCurrentMathTc)
                    {
                        foreach (var candidate in processableItems)
                        {
                            var candId = EnsureItemId(candidate);
                            if (candId == currentId) continue;
                            if (!string.Equals(ResolveCanonicalSubject(candidate), "Toán", StringComparison.OrdinalIgnoreCase)) continue;
                            if (!IsStrictlyBefore(candidate, current)) continue;

                            if (!prerequisites.Contains(candId))
                            {
                                prerequisites.Add(candId);
                            }

                            var candPart = !string.IsNullOrWhiteSpace(candidate.LessonPart)
                                ? TeacherUtils.NormalizePeriodLabel(candidate.LessonPart)
                                : null;
                            if (string.IsNullOrEmpty(candPart)) candPart = "T1";
                            prevPartKey ??= candPart;
                            prevItemId ??= candId;
                        }
                    }
                    else if (string.Equals(group.CanonicalSubject, "Thư viện", StringComparison.OrdinalIgnoreCase) && i == 0)
                    {
                        foreach (var candidate in processableItems)
                        {
                            var candId = EnsureItemId(candidate);
                            if (candId == currentId) continue;
                            if (!string.Equals(ResolveCanonicalSubject(candidate), "Thư viện", StringComparison.OrdinalIgnoreCase)) continue;
                            if (!IsStrictlyBefore(candidate, current)) continue;

                            if (!prerequisites.Contains(candId))
                            {
                                prerequisites.Add(candId);
                            }

                            var candPart = !string.IsNullOrWhiteSpace(candidate.LessonPart)
                                ? TeacherUtils.NormalizePeriodLabel(candidate.LessonPart)
                                : "T1";
                            prevPartKey ??= candPart;
                            prevItemId ??= candId;
                            contentNotToRepeat.Add(new ContentNotToRepeatItem
                            {
                                ItemId = candId,
                                LessonPart = candPart,
                                Title = ResolveEffectiveTitle(candidate)
                            });
                        }
                    }

                    var continuityDirective = i > 0
                        ? $"Kế thừa tiến trình và kiến thức từ phần {prevPartKey ?? $"T{i}"} ({i + 1}/{grpItems.Count})"
                        : (!string.IsNullOrEmpty(prevPartKey)
                            ? $"Củng cố, nối tiếp kiến thức từ tiết trước ({prevPartKey})"
                            : "Khởi động tiếp cận bài học mới");

                    var alloc = new PartAllocation
                    {
                        ItemId = currentId,
                        PartKey = partKey,
                        LessonPart = string.IsNullOrWhiteSpace(current.LessonPart) ? partKey : current.LessonPart,
                        SequenceIndex = i + 1,
                        TotalParts = grpItems.Count,
                        TeachingDate = current.TeachingDate,
                        DayOfWeek = current.DayOfWeek,
                        SchedulePeriod = current.SchedulePeriod,
                        LessonType = !string.IsNullOrWhiteSpace(current.LessonType) ? current.LessonType! : "concept",
                        PreviousPartKey = prevPartKey,
                        PreviousItemId = prevItemId,
                        ContentNotToRepeat = contentNotToRepeat
                    };
                    partAllocations.Add(alloc);

                    result.DependencyGraph[currentId] = new LessonDependencyNode
                    {
                        GroupKey = group.GroupKey,
                        SequenceIndex = i + 1,
                        TotalInGroup = grpItems.Count,
                        PartKey = partKey,
                        PreviousPartKey = prevPartKey,
                        Prerequisites = prerequisites,
                        DependsOn = new List<string>(prerequisites),
                        ContinuityDirective = continuityDirective,
                        ContentNotToRepeat = contentNotToRepeat
                    };
                }

                group.PartAllocations = partAllocations;
                group.PreviousPartKey = partAllocations.Count > 1
                    ? partAllocations[partAllocations.Count - 2].PartKey
                    : (partAllocations.Count == 1 ? partAllocations[0].PreviousPartKey : null);
                group.SharedContentSummary = BuildSharedContentSummary(group, partAllocations);
            }

            result.LessonGroups = orderedGroups;
            return result;
        }

        public static List<LessonGroupBlueprint> GroupLessonsIntoFamilies(
            IReadOnlyList<BlueprintScheduleItemInput>? items,
            TeachingProfileV2? profile = null)
        {
            return BuildLessonGroups(items, profile).LessonGroups;
        }

        public static WeekBlueprint CreateWeekBlueprint(
            IReadOnlyList<BlueprintScheduleItemInput>? items,
            TeachingProfileV2? profile = null,
            string? weekId = null,
            int weekNumber = 1,
            string? startDate = null,
            string? endDate = null,
            int? headingYear = null,
            int scheduleRevision = 1)
        {
            var itemList = items ?? Array.Empty<BlueprintScheduleItemInput>();
            var id = !string.IsNullOrWhiteSpace(weekId) ? weekId!.Trim() : Guid.NewGuid().ToString("N");

            var grouped = BuildLessonGroups(itemList, profile);

            var excludedItems = new List<ExcludedBlueprintItem>();
            var unresolvedItems = new List<UnresolvedBlueprintItem>();
            var integrationRequirements = new List<IntegrationRequirement>();
            var requiredResources = new BlueprintRequiredResources();
            var processedSubjects = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (var item in itemList)
            {
                if (item == null) continue;
                var itemId = EnsureItemId(item);
                var canonicalSubj = ResolveCanonicalSubject(item);
                var effectiveTitle = ResolveEffectiveTitle(item);

                if (ShouldSkipSpecialist(item, profile))
                {
                    excludedItems.Add(new ExcludedBlueprintItem
                    {
                        Id = itemId,
                        DayOfWeek = item.DayOfWeek,
                        TeachingDate = item.TeachingDate,
                        SchedulePeriod = item.SchedulePeriod,
                        CanonicalSubject = canonicalSubj,
                        OriginalSubject = item.OriginalSubject,
                        ReasonCode = !string.IsNullOrWhiteSpace(item.SpecialistReasonCode) ? item.SpecialistReasonCode! : "SPECIALIST_TEACHER",
                        ReasonMessage = !string.IsNullOrWhiteSpace(item.SpecialistReasonMessage) ? item.SpecialistReasonMessage! : "Tiết do giáo viên bộ môn phụ trách"
                    });
                    continue;
                }

                if (item.RequiresInput || (item.Issues != null && item.Issues.Count > 0))
                {
                    unresolvedItems.Add(new UnresolvedBlueprintItem
                    {
                        Id = itemId,
                        CanonicalSubject = canonicalSubj,
                        LessonTitle = effectiveTitle,
                        Issues = item.Issues != null ? new List<BlueprintItemIssue>(item.Issues) : new List<BlueprintItemIssue>()
                    });
                }

                if (item.ParsedAdjustments != null && !string.IsNullOrWhiteSpace(item.ParsedAdjustments.Type))
                {
                    var req = new IntegrationRequirement
                    {
                        ItemId = itemId,
                        DayOfWeek = item.DayOfWeek,
                        TeachingDate = item.TeachingDate,
                        SchedulePeriod = item.SchedulePeriod,
                        Subject = canonicalSubj,
                        LessonTitle = effectiveTitle,
                        LessonPart = item.LessonPart,
                        Type = item.ParsedAdjustments.Type!,
                        Topic = item.ParsedAdjustments.Topic,
                        Province = item.ParsedAdjustments.Province,
                        IntegrationPart = item.ParsedAdjustments.IntegrationPart
                    };
                    integrationRequirements.Add(req);

                    if (string.Equals(req.Type, "local_education", StringComparison.OrdinalIgnoreCase))
                    {
                        requiredResources.LocalResources.Add(new RequiredLocalResource
                        {
                            Topic = req.Topic,
                            Province = req.Province
                        });
                    }
                    else if (string.Equals(req.Type, "stem", StringComparison.OrdinalIgnoreCase))
                    {
                        requiredResources.StemResources.Add(new RequiredStemResource
                        {
                            Topic = req.Topic,
                            IntegrationPart = req.IntegrationPart
                        });
                    }
                }

                if (string.Equals(item.SourcePolicy, "textbook", StringComparison.OrdinalIgnoreCase) &&
                    !string.IsNullOrWhiteSpace(canonicalSubj) &&
                    processedSubjects.Add(canonicalSubj))
                {
                    SubjectBookMapping? bookCfg = null;
                    if (profile?.SubjectBooks != null && !profile.SubjectBooks.TryGetValue(canonicalSubj, out bookCfg))
                    {
                        var normSubj = TeacherUtils.NormalizeSubjectName(canonicalSubj);
                        if (!string.IsNullOrEmpty(normSubj))
                        {
                            profile.SubjectBooks.TryGetValue(normSubj, out bookCfg);
                        }
                    }

                    requiredResources.Textbooks.Add(new RequiredTextbookResource
                    {
                        Subject = canonicalSubj,
                        Series = bookCfg?.Series ?? profile?.DefaultBookSeriesId,
                        Volume = bookCfg?.Volume ?? profile?.TextbookVolume ?? 1,
                        Grade = profile?.Grade
                    });
                }
            }

            if (profile != null && !string.IsNullOrWhiteSpace(profile.LibraryPolicy))
            {
                requiredResources.LibraryPolicies.Add(profile.LibraryPolicy!);
            }

            var knowledgeMap = new Dictionary<string, SubjectKnowledgeOverview>(StringComparer.OrdinalIgnoreCase);
            foreach (var grp in grouped.LessonGroups)
            {
                if (!knowledgeMap.TryGetValue(grp.CanonicalSubject, out var overview))
                {
                    overview = new SubjectKnowledgeOverview { Subject = grp.CanonicalSubject };
                    knowledgeMap[grp.CanonicalSubject] = overview;
                }
                overview.TotalPeriods += grp.Items.Count;
                overview.Groups.Add(grp.GroupKey);
            }

            var resolvedYear = headingYear ?? ResolveHeadingYear(startDate);

            return new WeekBlueprint
            {
                SchemaVersion = "week-blueprint-v2",
                WeekId = id,
                WeekNumber = weekNumber,
                DateRange = new BlueprintDateRange
                {
                    StartDate = startDate ?? string.Empty,
                    EndDate = endDate ?? string.Empty,
                    HeadingYear = resolvedYear
                },
                ProfileSnapshot = profile == null ? null : new BlueprintProfileSnapshot
                {
                    ProfileId = profile.ProfileId,
                    Grade = profile.Grade,
                    ClassName = profile.ClassName,
                    School = !string.IsNullOrWhiteSpace(profile.SchoolName) ? profile.SchoolName : profile.School,
                    Teacher = !string.IsNullOrWhiteSpace(profile.TeacherName) ? profile.TeacherName : profile.Teacher,
                    Province = !string.IsNullOrWhiteSpace(profile.Province) ? profile.Province : profile.Locality,
                    Revision = profile.Revision
                },
                ScheduleRevision = scheduleRevision,
                LessonGroups = grouped.LessonGroups,
                DependencyGraph = grouped.DependencyGraph,
                KnowledgeMap = knowledgeMap,
                ExcludedItems = excludedItems,
                UnresolvedItems = unresolvedItems,
                RequiredResources = requiredResources,
                IntegrationRequirements = integrationRequirements,
                CreatedAt = DateTime.UtcNow.ToString("O")
            };
        }

        public static MultiSessionBlueprint CreateMultiSessionBlueprint(
            LessonGroupBlueprint? lessonGroup,
            int sessionIndex = 1,
            int totalSessions = 1,
            BlueprintScheduleItemInput? currentItem = null)
        {
            var part = !string.IsNullOrWhiteSpace(currentItem?.LessonPart)
                ? currentItem!.LessonPart!
                : $"T{sessionIndex}";
            var isLastSession = sessionIndex >= totalSessions;
            var notToRepeat = new List<string>();
            if (sessionIndex > 1)
            {
                notToRepeat.Add($"Không đọc lại toàn bộ bài đọc từ đầu nếu đã hoàn thành ở phần T{sessionIndex - 1}");
                notToRepeat.Add("Không lặp lại các bài tập đã giao ở tiết trước");
            }

            return new MultiSessionBlueprint
            {
                GroupKey = lessonGroup?.GroupKey ?? string.Empty,
                LessonNumber = lessonGroup?.LessonNumber ?? currentItem?.LessonNumber,
                LessonPart = part,
                SessionIndex = sessionIndex,
                TotalSessions = totalSessions,
                ContinuityDirective = sessionIndex > 1
                    ? $"Kế thừa tiến trình và kiến thức từ phần T{sessionIndex - 1}"
                    : "Khởi động tiếp cận bài học mới",
                ContentNotToRepeat = notToRepeat,
                ExpectedFocus = !string.IsNullOrWhiteSpace(currentItem?.LessonType) ? currentItem!.LessonType! : "concept",
                HomeworkRelationship = isLastSession
                    ? "Dặn dò ôn tập toàn bài và củng cố"
                    : "Dặn dò chuẩn bị cho tiết tiếp theo của bài"
            };
        }

        public static LessonKnowledgeMap BuildLessonKnowledgeMap(
            string lessonTitle,
            int? lessonNumber,
            string subject,
            int grade = 3,
            IEnumerable<string>? sections = null,
            IEnumerable<string>? exercises = null,
            IEnumerable<string>? readings = null,
            IEnumerable<string>? visuals = null)
        {
            return new LessonKnowledgeMap
            {
                LessonIdentity = new LessonKnowledgeIdentity
                {
                    Subject = subject ?? string.Empty,
                    Grade = grade,
                    LessonNumber = lessonNumber,
                    LessonTitle = lessonTitle ?? string.Empty
                },
                Sections = sections != null ? sections.ToList() : new List<string>(),
                VerifiedExercises = exercises != null ? exercises.ToList() : new List<string>(),
                VerifiedReadings = readings != null ? readings.ToList() : new List<string>(),
                VerifiedVisuals = visuals != null ? visuals.ToList() : new List<string>()
            };
        }

        private static string EnsureItemId(BlueprintScheduleItemInput item)
        {
            if (string.IsNullOrWhiteSpace(item.Id))
            {
                item.Id = !string.IsNullOrWhiteSpace(item.ScheduleItemId)
                    ? item.ScheduleItemId!
                    : Guid.NewGuid().ToString("N");
            }
            return item.Id;
        }

        private static string ResolveCanonicalSubject(BlueprintScheduleItemInput item)
        {
            if (!string.IsNullOrWhiteSpace(item.CanonicalSubject))
            {
                return item.CanonicalSubject.Trim();
            }
            return TeacherUtils.NormalizeSubjectV2(item.OriginalSubject, out _);
        }

        private static List<string> ResolveTags(BlueprintScheduleItemInput item)
        {
            var result = item.Tags != null ? new List<string>(item.Tags) : new List<string>();
            if (!string.IsNullOrWhiteSpace(item.OriginalSubject))
            {
                TeacherUtils.NormalizeSubjectV2(item.OriginalSubject, out var extracted);
                foreach (var t in extracted)
                {
                    if (!result.Any(existing => string.Equals(existing, t, StringComparison.OrdinalIgnoreCase)))
                    {
                        result.Add(t);
                    }
                }
            }
            return result;
        }

        private static string ResolveEffectiveTitle(BlueprintScheduleItemInput item)
        {
            if (!string.IsNullOrWhiteSpace(item.NormalizedLessonTitle)) return item.NormalizedLessonTitle.Trim();
            if (!string.IsNullOrWhiteSpace(item.OriginalLessonTitle)) return item.OriginalLessonTitle.Trim();
            return "Bài học";
        }

        private static bool ShouldSkipSpecialist(BlueprintScheduleItemInput item, TeachingProfileV2? profile)
        {
            if (string.Equals(item.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase) || item.IsSpecialist)
            {
                return true;
            }
            if (profile == null) return false;

            var canonical = ResolveCanonicalSubject(item);
            if (string.IsNullOrWhiteSpace(canonical)) return false;

            if (profile.SpecialistTeachers != null)
            {
                foreach (var key in profile.SpecialistTeachers.Keys)
                {
                    if (TeacherUtils.MatchesSpecialistSubject(key, canonical) ||
                        TeacherUtils.MatchesSpecialistSubject(key, item.OriginalSubject))
                    {
                        return true;
                    }
                }
            }

            if (profile.SubjectOwnership != null &&
                profile.SubjectOwnership.TryGetValue(canonical, out var ownership) &&
                string.Equals(ownership, "specialist", StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return false;
        }

        private static string BuildLessonNumberTitle(int lessonNumber, string effectiveTitle)
        {
            if (string.IsNullOrWhiteSpace(effectiveTitle)) return $"Bài {lessonNumber}";
            if (LeadingLessonNumberRegex.IsMatch(effectiveTitle)) return effectiveTitle.Trim();
            return $"Bài {lessonNumber}: {effectiveTitle.Trim()}";
        }

        private static string ResolvePartKey(BlueprintScheduleItemInput item, int indexInGroup)
        {
            if (!string.IsNullOrWhiteSpace(item.LessonPart))
            {
                var norm = TeacherUtils.NormalizePeriodLabel(item.LessonPart);
                if (!string.IsNullOrEmpty(norm)) return norm;
                return item.LessonPart!.Trim();
            }

            var extracted = TeacherUtils.ExtractLessonPartAndTitle(item.OriginalLessonTitle);
            if (!string.IsNullOrWhiteSpace(extracted.LessonPart))
            {
                return extracted.LessonPart!;
            }

            return $"T{indexInGroup + 1}";
        }

        private static string? FindExternalSiblingPartKey(
            LessonGroupBlueprint currentGroup,
            List<LessonGroupBlueprint> orderedGroups,
            int currentGroupIndex)
        {
            if (currentGroupIndex <= 0) return null;

            var isLibrary = string.Equals(currentGroup.CanonicalSubject, "Thư viện", StringComparison.OrdinalIgnoreCase);
            var isMathTc = string.Equals(currentGroup.CanonicalSubject, "Toán", StringComparison.OrdinalIgnoreCase) &&
                           currentGroup.GroupKey.StartsWith("toan_tc_", StringComparison.OrdinalIgnoreCase);
            var isTvTc = string.Equals(currentGroup.CanonicalSubject, "Tiếng Việt", StringComparison.OrdinalIgnoreCase) &&
                         currentGroup.GroupKey.StartsWith("tieng_viet_tc_", StringComparison.OrdinalIgnoreCase);

            if (!isLibrary && !isMathTc && !isTvTc) return null;

            for (var j = currentGroupIndex - 1; j >= 0; j--)
            {
                var prevGrp = orderedGroups[j];
                if (string.Equals(prevGrp.CanonicalSubject, currentGroup.CanonicalSubject, StringComparison.OrdinalIgnoreCase) &&
                    prevGrp.Items.Count > 0)
                {
                    var lastItem = prevGrp.Items[prevGrp.Items.Count - 1];
                    return ResolvePartKey(lastItem, prevGrp.Items.Count - 1);
                }
            }
            return null;
        }

        private static string BuildSharedContentSummary(LessonGroupBlueprint group, List<PartAllocation> allocations)
        {
            var partLabels = allocations.Select(a => a.PartKey).ToList();
            var partsText = partLabels.Count > 0 ? string.Join(", ", partLabels) : "T1";
            return $"{group.CanonicalSubject} - {group.Title} ({allocations.Count} tiết: {partsText})";
        }

        private static DateTime ParseDateKey(string? teachingDate)
        {
            if (string.IsNullOrWhiteSpace(teachingDate)) return DateTime.MaxValue;
            if (DateTime.TryParseExact(teachingDate!.Trim(), DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var parsed))
            {
                return parsed.Date;
            }
            return DateTime.MaxValue;
        }

        private static int ParseDayRank(string? dayOfWeek)
        {
            if (string.IsNullOrWhiteSpace(dayOfWeek)) return 99;
            var norm = TeacherUtils.RemoveVietnameseDiacritics(dayOfWeek).ToLowerInvariant().Trim();
            if (norm.IndexOf("hai", StringComparison.Ordinal) >= 0) return 2;
            if (norm.IndexOf("ba", StringComparison.Ordinal) >= 0) return 3;
            if (norm.IndexOf("tu", StringComparison.Ordinal) >= 0) return 4;
            if (norm.IndexOf("nam", StringComparison.Ordinal) >= 0) return 5;
            if (norm.IndexOf("sau", StringComparison.Ordinal) >= 0) return 6;
            if (norm.IndexOf("bay", StringComparison.Ordinal) >= 0) return 7;
            if (norm.IndexOf("chu nhat", StringComparison.Ordinal) >= 0) return 8;
            return 99;
        }

        private static bool IsStrictlyBefore(BlueprintScheduleItemInput candidate, BlueprintScheduleItemInput current)
        {
            var candDate = ParseDateKey(candidate.TeachingDate);
            var currDate = ParseDateKey(current.TeachingDate);
            if (candDate != DateTime.MaxValue && currDate != DateTime.MaxValue)
            {
                if (candDate < currDate) return true;
                if (candDate > currDate) return false;
                return candidate.SchedulePeriod < current.SchedulePeriod;
            }

            var candStr = candidate.TeachingDate ?? string.Empty;
            var currStr = current.TeachingDate ?? string.Empty;
            if (!string.Equals(candStr, currStr, StringComparison.Ordinal))
            {
                return string.CompareOrdinal(candStr, currStr) < 0;
            }

            var candDay = ParseDayRank(candidate.DayOfWeek);
            var currDay = ParseDayRank(current.DayOfWeek);
            if (candDay != currDay)
            {
                return candDay < currDay;
            }

            return candidate.SchedulePeriod < current.SchedulePeriod;
        }

        private static int ResolveHeadingYear(string? startDate)
        {
            if (!string.IsNullOrWhiteSpace(startDate) && startDate!.Length >= 4)
            {
                var parsedDate = ParseDateKey(startDate);
                if (parsedDate != DateTime.MaxValue) return parsedDate.Year;
                if (int.TryParse(startDate.Substring(0, 4), NumberStyles.Integer, CultureInfo.InvariantCulture, out var yr) && yr >= 2000)
                {
                    return yr;
                }
            }
            return 2026;
        }
    }
}
