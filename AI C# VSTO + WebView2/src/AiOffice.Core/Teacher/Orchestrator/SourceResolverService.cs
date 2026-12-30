using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Teacher.Catalog;
using AiOffice.Core.Teacher.Db;
using AiOffice.Core.Teacher.Evidence;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Profile;
using AiOffice.Core.Teacher.Schedule;

namespace AiOffice.Core.Teacher.Orchestrator
{
    public sealed class SourceResolveBatchResult
    {
        public List<SourceResolveItemResult> Items { get; set; } = new List<SourceResolveItemResult>();
        public List<PreflightIssue> Ambiguities { get; set; } = new List<PreflightIssue>();
        public List<PreflightIssue> MissingSources { get; set; } = new List<PreflightIssue>();
        public bool RequiresDecisions { get; set; }
    }

    /// <summary>
    /// Resolves textbook lessons via LessonResolver, builds LessonEvidencePack artifacts,
    /// honors manual/preflight decisions, and computes deterministic SHA-256 InputSignature hashes.
    /// </summary>
    public static class SourceResolverService
    {
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        public static SourceResolveBatchResult ResolveRunSources(
            TeacherDbContext db,
            TeachingProfileV2 profile,
            IReadOnlyList<TeachingScheduleItemRecord> scheduleItems,
            IReadOnlyList<WeekRunItemRecord>? runItems = null,
            IReadOnlyList<GenerationDecisionRecord>? decisions = null,
            SourceResolveOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            if (scheduleItems == null) throw new ArgumentNullException(nameof(scheduleItems));

            var batch = new SourceResolveBatchResult();
            var runItemByScheduleId = new Dictionary<string, WeekRunItemRecord>(StringComparer.OrdinalIgnoreCase);
            if (runItems != null)
            {
                foreach (var ri in runItems)
                {
                    if (!string.IsNullOrWhiteSpace(ri.ScheduleItemId) && !runItemByScheduleId.ContainsKey(ri.ScheduleItemId!))
                    {
                        runItemByScheduleId[ri.ScheduleItemId!] = ri;
                    }
                }
            }

            foreach (var sItem in scheduleItems)
            {
                if (sItem == null) continue;
                runItemByScheduleId.TryGetValue(sItem.Id, out var matchedRunItem);
                var resolved = ResolveItemSource(db, profile, sItem, matchedRunItem, decisions, options);
                batch.Items.Add(resolved);

                if (!resolved.IsSkipped)
                {
                    if (resolved.SourceBundle.IsAmbiguous && resolved.DecisionIssue != null)
                    {
                        batch.Ambiguities.Add(resolved.DecisionIssue);
                    }
                    else if (string.Equals(resolved.SourceBundle.SourceMode, "missing_source", StringComparison.OrdinalIgnoreCase))
                    {
                        batch.MissingSources.Add(new PreflightIssue
                        {
                            Id = $"missing_{resolved.ItemId}",
                            Code = string.IsNullOrWhiteSpace(resolved.SourceBundle.ResolveReason)
                                ? "MISSING_SOURCE"
                                : resolved.SourceBundle.ResolveReason,
                            Severity = resolved.RequiresDecision ? "blocking" : "warning",
                            Category = "source",
                            ItemId = resolved.ItemId,
                            Subject = resolved.SourceBundle.CanonicalSubject,
                            Message = resolved.WarningSummary ?? "Chưa có trang SGK đối chiếu.",
                            CanAutoResolve = !resolved.RequiresDecision
                        });
                    }

                    if (resolved.RequiresDecision)
                    {
                        batch.RequiresDecisions = true;
                    }
                }
            }

            return batch;
        }

        public static SourceResolveItemResult ResolveItemSource(
            TeacherDbContext db,
            TeachingProfileV2 profile,
            TeachingScheduleItemRecord scheduleItem,
            WeekRunItemRecord? runItem = null,
            IReadOnlyList<GenerationDecisionRecord>? decisions = null,
            SourceResolveOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            if (scheduleItem == null) throw new ArgumentNullException(nameof(scheduleItem));

            var opts = options ?? new SourceResolveOptions();
            var itemId = !string.IsNullOrWhiteSpace(runItem?.Id) ? runItem!.Id : scheduleItem.Id;

            if (scheduleItem.ShouldGenerate == 0 ||
                string.Equals(scheduleItem.TeacherType, "specialist", StringComparison.OrdinalIgnoreCase) ||
                LessonResolver.IsSpecialistSubject(scheduleItem.Subject))
            {
                return new SourceResolveItemResult
                {
                    ItemId = itemId,
                    ScheduleItemId = scheduleItem.Id,
                    IsSkipped = true,
                    RequiresDecision = false
                };
            }

            var normV2 = TeacherUtils.NormalizeSubjectV2(scheduleItem.Subject, out var tags);
            var canonicalSubject = TeacherUtils.NormalizeSubjectName(scheduleItem.Subject);
            if (string.IsNullOrWhiteSpace(canonicalSubject)) canonicalSubject = normV2;

            var grade = profile.Grade ?? 3;
            var bookSeriesList = db.ListBookSeries();
            var rawSeries = TeachingProfileService.ResolveBookSeriesForSubject(profile, canonicalSubject);
            var seriesId = PreflightService.ResolveBookSeriesId(rawSeries, bookSeriesList);
            var safeTitle = !string.IsNullOrWhiteSpace(scheduleItem.LessonTitle)
                ? scheduleItem.LessonTitle.Trim()
                : (!string.IsNullOrWhiteSpace(canonicalSubject) ? canonicalSubject : "Bài học");

            var parsedDecisions = ParseDecisions(decisions);
            var matchedDecision = FindApplicableDecision(parsedDecisions, itemId, scheduleItem.Id, canonicalSubject);

            if (matchedDecision != null && !string.IsNullOrWhiteSpace(matchedDecision.BookSeriesId))
            {
                seriesId = PreflightService.ResolveBookSeriesId(matchedDecision.BookSeriesId, bookSeriesList) ?? seriesId;
            }
            if (matchedDecision != null && matchedDecision.Grade.HasValue)
            {
                grade = matchedDecision.Grade.Value;
            }

            var templateHash = ComputeTemplateHash(db, scheduleItem.Subject, grade, out var templateId);

            LessonEvidencePack pack;
            var resolveStatus = "missing";
            var resolveReason = string.Empty;
            var confidence = 0.0;
            var isAmbiguous = false;
            var requiresDecision = false;
            var candidates = new List<LessonCandidateItem>();
            var warnings = new List<string>();
            var issues = new List<PreflightIssue>();
            string? blockedReason = null;
            string? warningSummary = null;
            PreflightIssue? decisionIssue = null;
            var supplementalPolicy = "curriculum_ai_fallback";

            var requestedMode = NormalizeDecisionSourceMode(matchedDecision);

            // 1. Honor explicit manual_only or missing_source decisions
            if (string.Equals(requestedMode, "manual_only", StringComparison.OrdinalIgnoreCase))
            {
                pack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
                {
                    Mode = EvidenceSourceMode.ManualOnly,
                    CanonicalSubject = canonicalSubject,
                    Subject = scheduleItem.Subject,
                    Grade = grade,
                    Volume = profile.TextbookVolume,
                    BookSeriesId = seriesId,
                    Title = safeTitle,
                    LessonPart = scheduleItem.LessonPart,
                    ManualNotes = !string.IsNullOrWhiteSpace(matchedDecision?.ManualNotes)
                        ? matchedDecision!.ManualNotes
                        : (!string.IsNullOrWhiteSpace(scheduleItem.Adjustment) ? scheduleItem.Adjustment : safeTitle)
                });
                resolveStatus = "manual_only";
                resolveReason = "DECISION_MANUAL_ONLY";
                supplementalPolicy = "manual_only";
                confidence = 1.0;
            }
            else if (string.Equals(requestedMode, "missing_source", StringComparison.OrdinalIgnoreCase))
            {
                pack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
                {
                    Mode = EvidenceSourceMode.MissingSource,
                    CanonicalSubject = canonicalSubject,
                    Subject = scheduleItem.Subject,
                    Grade = grade,
                    Volume = profile.TextbookVolume,
                    BookSeriesId = seriesId,
                    Title = safeTitle,
                    LessonPart = scheduleItem.LessonPart,
                    MissingSourceReason = matchedDecision?.Reason ?? "DECISION_MISSING_SOURCE"
                });
                resolveStatus = "missing";
                resolveReason = "DECISION_MISSING_SOURCE";
                supplementalPolicy = "curriculum_ai_fallback";
            }
            else if (matchedDecision != null && !string.IsNullOrWhiteSpace(matchedDecision.SelectedLessonId))
            {
                // 2. User explicitly accepted a catalog lesson candidate
                var selectedLesson = db.GetCatalogLesson(matchedDecision.SelectedLessonId!);
                var selectedTextbook = selectedLesson != null
                    ? db.GetTextbook(selectedLesson.TextbookId)
                    : (!string.IsNullOrWhiteSpace(matchedDecision.SelectedTextbookId) ? db.GetTextbook(matchedDecision.SelectedTextbookId!) : null);

                if (selectedLesson != null && selectedTextbook != null)
                {
                    pack = BuildGroundedEvidencePack(db, selectedLesson, selectedTextbook, canonicalSubject, grade, scheduleItem.LessonPart, opts);
                    resolveStatus = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "matched" : "missing";
                    resolveReason = "DECISION_LESSON_SELECTED";
                    supplementalPolicy = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "standard" : "curriculum_ai_fallback";
                    confidence = 1.0;
                }
                else
                {
                    pack = LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
                    {
                        Mode = EvidenceSourceMode.MissingSource,
                        CanonicalSubject = canonicalSubject,
                        Subject = scheduleItem.Subject,
                        Grade = grade,
                        BookSeriesId = seriesId,
                        Title = safeTitle,
                        LessonPart = scheduleItem.LessonPart,
                        MissingSourceReason = "SELECTED_LESSON_NOT_FOUND"
                    });
                    resolveStatus = "missing";
                    resolveReason = "SELECTED_LESSON_NOT_FOUND";
                    warnings.Add("SELECTED_LESSON_NOT_FOUND");
                }
            }
            else if (string.Equals(scheduleItem.MatchMethod, "manual_confirmed", StringComparison.OrdinalIgnoreCase) &&
                     !string.IsNullOrWhiteSpace(scheduleItem.MatchedLessonId))
            {
                // 3. Preserve prior manual confirmation on schedule item if still grounded
                var grounding = LessonGroundingValidator.ValidateLessonGrounding(db, new LessonGroundingRequest
                {
                    ScheduleItem = scheduleItem,
                    LessonId = scheduleItem.MatchedLessonId,
                    Profile = profile,
                    ExplicitSeriesId = seriesId,
                    ExplicitGrade = grade
                });

                if (grounding.Valid && grounding.Lesson != null && grounding.Textbook != null)
                {
                    pack = BuildGroundedEvidencePack(db, grounding.Lesson, grounding.Textbook, canonicalSubject, grade, scheduleItem.LessonPart, opts);
                    resolveStatus = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "matched" : "missing";
                    resolveReason = "MANUAL_CONFIRMED";
                    supplementalPolicy = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "standard" : "curriculum_ai_fallback";
                    confidence = 1.0;
                }
                else
                {
                    var res = LessonResolver.ResolveLesson(db, scheduleItem, new LessonResolveContext
                    {
                        Profile = profile,
                        SeriesId = seriesId,
                        Grade = grade
                    });
                    pack = ProcessResolverResult(
                        db, profile, scheduleItem, itemId, canonicalSubject, grade, seriesId, safeTitle, tags, res, opts,
                        out resolveStatus, out resolveReason, out confidence, out isAmbiguous, out requiresDecision,
                        out candidates, out warnings, out issues, out blockedReason, out warningSummary, out decisionIssue, out supplementalPolicy);
                }
            }
            else
            {
                // 4. Invoke LessonResolver for every processable item
                var res = LessonResolver.ResolveLesson(db, scheduleItem, new LessonResolveContext
                {
                    Profile = profile,
                    SeriesId = seriesId,
                    Grade = grade
                });

                pack = ProcessResolverResult(
                    db, profile, scheduleItem, itemId, canonicalSubject, grade, seriesId, safeTitle, tags, res, opts,
                    out resolveStatus, out resolveReason, out confidence, out isAmbiguous, out requiresDecision,
                    out candidates, out warnings, out issues, out blockedReason, out warningSummary, out decisionIssue, out supplementalPolicy);
            }

            var pageExcerpts = LoadTextbookPageExcerpts(db, pack, opts.MaxSourceExcerptChars);
            var inputSignature = ComputeInputSignature(profile, scheduleItem, pack, templateHash);

            var bundle = new ResolvedSourceBundle
            {
                SchemaVersion = "source-bundle-v2",
                Subject = scheduleItem.Subject,
                CanonicalSubject = canonicalSubject,
                TextbookId = pack.LessonIdentity.TextbookId == "missing" || pack.LessonIdentity.TextbookId == "manual"
                    ? null
                    : pack.LessonIdentity.TextbookId,
                CatalogLessonId = pack.LessonIdentity.CatalogLessonId == "missing" || pack.LessonIdentity.CatalogLessonId == "manual"
                    ? null
                    : pack.LessonIdentity.CatalogLessonId,
                BookSeriesId = !string.IsNullOrWhiteSpace(pack.LessonIdentity.BookSeriesId)
                    ? pack.LessonIdentity.BookSeriesId
                    : seriesId,
                Grade = pack.LessonIdentity.Grade,
                Volume = pack.LessonIdentity.Volume,
                StartPage = pack.PageRange.StartPage,
                EndPage = pack.PageRange.EndPage,
                SourceMode = pack.EvidenceModeCode,
                SupplementalPolicy = supplementalPolicy,
                TemplateId = templateId,
                TemplateHash = templateHash,
                InputSignature = inputSignature,
                EvidencePack = pack,
                ResolveStatus = resolveStatus,
                ResolveReason = resolveReason,
                Confidence = confidence,
                IsAmbiguous = isAmbiguous,
                Candidates = candidates,
                PageExcerpts = pageExcerpts,
                Warnings = warnings,
                Issues = issues,
                ResolvedAt = DateTime.UtcNow.ToString("O")
            };

            return new SourceResolveItemResult
            {
                ItemId = itemId,
                ScheduleItemId = scheduleItem.Id,
                IsSkipped = false,
                RequiresDecision = requiresDecision,
                BlockedReason = blockedReason,
                WarningSummary = warningSummary,
                InputSignature = inputSignature,
                TemplateHash = templateHash,
                SourceBundle = bundle,
                DecisionIssue = decisionIssue
            };
        }

        public static string ComputeTemplateHash(TeacherDbContext db, string? subject, int? grade, out string? templateId)
        {
            templateId = null;
            if (db == null || string.IsNullOrWhiteSpace(subject))
            {
                return "builtin_a4_v1";
            }

            var tpl = db.GetSubjectTemplateBySubject(subject, grade);
            if (tpl == null)
            {
                return "builtin_a4_v1";
            }

            templateId = tpl.Id;
            if (!string.IsNullOrWhiteSpace(tpl.DocxPath) && File.Exists(tpl.DocxPath))
            {
                try
                {
                    var bytes = File.ReadAllBytes(tpl.DocxPath);
                    return TeacherStorage.ComputeSha256Hex(bytes);
                }
                catch
                {
                    // Fall back to analyzed JSON / template id hash when file cannot be read.
                }
            }

            if (!string.IsNullOrWhiteSpace(tpl.AnalyzedJson))
            {
                return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(tpl.AnalyzedJson!));
            }

            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes($"tpl:{tpl.Id}:{tpl.UpdatedAt}"));
        }

        public static string ComputeInputSignature(
            TeachingProfileV2 profile,
            TeachingScheduleItemRecord scheduleItem,
            LessonEvidencePack evidencePack,
            string templateHash)
        {
            if (profile == null) throw new ArgumentNullException(nameof(profile));
            if (scheduleItem == null) throw new ArgumentNullException(nameof(scheduleItem));
            if (evidencePack == null) throw new ArgumentNullException(nameof(evidencePack));

            var payload = new
            {
                profileId = profile.ProfileId ?? "default_profile",
                profileRevision = profile.Revision,
                grade = profile.Grade ?? evidencePack.LessonIdentity.Grade,
                bookSeriesId = evidencePack.LessonIdentity.BookSeriesId ?? string.Empty,
                subject = TeacherUtils.NormalizeSubjectName(scheduleItem.Subject),
                rawSubject = scheduleItem.Subject ?? string.Empty,
                lessonTitle = scheduleItem.LessonTitle ?? string.Empty,
                lessonPart = scheduleItem.LessonPart ?? string.Empty,
                adjustment = scheduleItem.Adjustment ?? string.Empty,
                dayOfWeek = scheduleItem.DayOfWeek ?? string.Empty,
                periodNumber = scheduleItem.PeriodNumber ?? 1,
                textbookId = evidencePack.LessonIdentity.TextbookId ?? string.Empty,
                catalogLessonId = evidencePack.LessonIdentity.CatalogLessonId ?? string.Empty,
                evidenceMode = evidencePack.EvidenceModeCode,
                corpusHash = evidencePack.CorpusHash ?? string.Empty,
                templateHash = string.IsNullOrWhiteSpace(templateHash) ? "builtin_a4_v1" : templateHash
            };

            var json = JsonSerializer.Serialize(payload);
            return TeacherStorage.ComputeSha256Hex(Encoding.UTF8.GetBytes(json));
        }

        private static LessonEvidencePack ProcessResolverResult(
            TeacherDbContext db,
            TeachingProfileV2 profile,
            TeachingScheduleItemRecord scheduleItem,
            string itemId,
            string canonicalSubject,
            int grade,
            string? seriesId,
            string safeTitle,
            IReadOnlyList<string> tags,
            LessonResolveResult res,
            SourceResolveOptions opts,
            out string resolveStatus,
            out string resolveReason,
            out double confidence,
            out bool isAmbiguous,
            out bool requiresDecision,
            out List<LessonCandidateItem> candidates,
            out List<string> warnings,
            out List<PreflightIssue> issues,
            out string? blockedReason,
            out string? warningSummary,
            out PreflightIssue? decisionIssue,
            out string supplementalPolicy)
        {
            candidates = res.Candidates ?? new List<LessonCandidateItem>();
            warnings = new List<string>();
            issues = new List<PreflightIssue>();
            blockedReason = null;
            warningSummary = null;
            decisionIssue = null;
            requiresDecision = false;
            isAmbiguous = res.IsAmbiguous;
            confidence = res.Confidence;
            resolveReason = res.Reason ?? string.Empty;

            if (res.Matched && !string.IsNullOrWhiteSpace(res.LessonId))
            {
                var lesson = db.GetCatalogLesson(res.LessonId!);
                var tb = lesson != null ? db.GetTextbook(lesson.TextbookId) : null;
                if (lesson != null && tb != null)
                {
                    var pack = BuildGroundedEvidencePack(db, lesson, tb, canonicalSubject, grade, scheduleItem.LessonPart, opts);
                    resolveStatus = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "matched" : "missing";
                    supplementalPolicy = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "standard" : "curriculum_ai_fallback";
                    return pack;
                }
            }

            if (res.IsAmbiguous && opts.AutoResolveSafeDefaults && candidates.Count > 0)
            {
                var top = candidates[0];
                var topLesson = db.GetCatalogLesson(top.LessonId);
                var topTb = topLesson != null ? db.GetTextbook(topLesson.TextbookId) : null;
                if (topLesson != null && topTb != null)
                {
                    var pack = BuildGroundedEvidencePack(db, topLesson, topTb, canonicalSubject, grade, scheduleItem.LessonPart, opts);
                    resolveStatus = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "matched" : "missing";
                    resolveReason = "AMBIGUOUS_AUTO_SELECTED";
                    supplementalPolicy = pack.EvidenceMode == EvidenceSourceMode.GroundedPages ? "standard" : "curriculum_ai_fallback";
                    warnings.Add($"Tự động chọn ứng viên điểm cao nhất '{top.Title}' cho bài mơ hồ.");
                    return pack;
                }
            }

            if (res.IsAmbiguous)
            {
                resolveStatus = "ambiguous";
                requiresDecision = !opts.AutoResolveSafeDefaults;
                supplementalPolicy = "curriculum_ai_fallback";
                blockedReason = $"Bài '{safeTitle}' khớp mơ hồ với nhiều mục SGK; cần xác nhận.";
                decisionIssue = new PreflightIssue
                {
                    Id = $"ambiguous_{scheduleItem.Id}",
                    Code = "AMBIGUOUS_MATCH",
                    Severity = requiresDecision ? "blocking" : "warning",
                    Category = "source",
                    ItemId = itemId,
                    Subject = canonicalSubject,
                    Message = blockedReason,
                    CanAutoResolve = opts.AutoResolveSafeDefaults,
                    Candidates = candidates.Select(c => new PreflightCandidate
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
                    }).ToList()
                };
                issues.Add(decisionIssue);
            }
            else
            {
                resolveStatus = "missing";
                var isTextbookRequired = IsTextbookRequiredSubject(canonicalSubject, tags, scheduleItem.Adjustment);
                requiresDecision = opts.StrictSourceGating && isTextbookRequired && !opts.AutoResolveSafeDefaults;
                supplementalPolicy = "curriculum_ai_fallback";

                var fallbackMsg = $"Chưa có trang SGK đối chiếu ({resolveReason}); áp dụng chuẩn CT GDPT 2018.";
                warningSummary = fallbackMsg;
                warnings.Add(fallbackMsg);

                if (requiresDecision)
                {
                    blockedReason = $"Thiếu nguồn SGK cho bài '{safeTitle}' ({canonicalSubject}): {resolveReason}";
                    decisionIssue = new PreflightIssue
                    {
                        Id = $"source_missing_{scheduleItem.Id}",
                        Code = string.IsNullOrWhiteSpace(resolveReason) ? "MISSING_SOURCE" : resolveReason,
                        Severity = "blocking",
                        Category = "source",
                        ItemId = itemId,
                        Subject = canonicalSubject,
                        Message = blockedReason,
                        CanAutoResolve = false
                    };
                    issues.Add(decisionIssue);
                }
            }

            return LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
            {
                Mode = EvidenceSourceMode.MissingSource,
                CanonicalSubject = canonicalSubject,
                Subject = scheduleItem.Subject,
                Grade = grade,
                Volume = profile.TextbookVolume,
                BookSeriesId = seriesId,
                Title = safeTitle,
                LessonPart = scheduleItem.LessonPart,
                MissingSourceReason = string.IsNullOrWhiteSpace(resolveReason) ? "MISSING_SOURCE" : resolveReason
            });
        }

        private static LessonEvidencePack BuildGroundedEvidencePack(
            TeacherDbContext db,
            CatalogLessonRecord lesson,
            TextbookRecord textbook,
            string canonicalSubject,
            int grade,
            string? lessonPart,
            SourceResolveOptions opts)
        {
            return LessonEvidencePackBuilder.Build(db, new EvidencePackBuildRequest
            {
                CatalogLesson = lesson,
                Textbook = textbook,
                CanonicalSubject = canonicalSubject,
                Grade = grade,
                Volume = textbook.Volume,
                BookSeriesId = textbook.BookSeriesId,
                Title = lesson.Title,
                LessonPart = lessonPart,
                StartPage = lesson.StartPage,
                EndPage = lesson.EndPage,
                RequireUnderstandingReady = opts.RequireUnderstandingReady,
                AllowLegacyTextGrounding = opts.AllowLegacyTextGrounding,
                AllowMissingSource = true,
                IncludeFtsHits = true
            });
        }

        private static List<SourcePageExcerpt> LoadTextbookPageExcerpts(
            TeacherDbContext db,
            LessonEvidencePack pack,
            int maxChars)
        {
            var excerpts = new List<SourcePageExcerpt>();
            if (pack.EvidenceMode != EvidenceSourceMode.GroundedPages) return excerpts;

            var tbId = pack.LessonIdentity.TextbookId;
            if (string.IsNullOrWhiteSpace(tbId) || tbId == "missing" || tbId == "manual") return excerpts;

            var startPage = Math.Max(1, pack.PageRange.StartPage);
            var endPage = Math.Max(startPage, pack.PageRange.EndPage);
            var limit = maxChars > 0 ? maxChars : 18000;
            var totalChars = 0;

            var pages = db.GetTextbookPages(tbId)
                .Where(p => p.PageNumber >= startPage && p.PageNumber <= endPage)
                .OrderBy(p => p.PageNumber);

            foreach (var p in pages)
            {
                if (totalChars >= limit) break;
                var rawText = !string.IsNullOrWhiteSpace(p.TextContent)
                    ? p.TextContent.Trim()
                    : (!string.IsNullOrWhiteSpace(p.SearchableText) ? p.SearchableText.Trim() : string.Empty);
                if (string.IsNullOrEmpty(rawText)) continue;

                var remaining = limit - totalChars;
                var snippet = rawText.Length > remaining ? rawText.Substring(0, remaining) : rawText;
                excerpts.Add(new SourcePageExcerpt
                {
                    PageNumber = p.PageNumber,
                    PrintedPageNumber = p.PrintedPageNumber ?? p.PageNumber,
                    Text = snippet
                });
                totalChars += snippet.Length;
            }

            if (excerpts.Count == 0 && pack.VerifiedReadings.Count > 0)
            {
                foreach (var r in pack.VerifiedReadings)
                {
                    if (totalChars >= limit || string.IsNullOrWhiteSpace(r.Text)) break;
                    var remaining = limit - totalChars;
                    var snippet = r.Text.Length > remaining ? r.Text.Substring(0, remaining) : r.Text;
                    excerpts.Add(new SourcePageExcerpt
                    {
                        PageNumber = r.PageNumber,
                        PrintedPageNumber = r.PageNumber,
                        Text = snippet
                    });
                    totalChars += snippet.Length;
                }
            }

            return excerpts;
        }

        private static bool IsTextbookRequiredSubject(string canonicalSubject, IReadOnlyList<string> tags, string? adjustment)
        {
            if (tags.Any(t => string.Equals(t, "TC", StringComparison.OrdinalIgnoreCase))) return false;
            if (string.Equals(canonicalSubject, "HĐTN", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalSubject, "Hoạt động trải nghiệm", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(canonicalSubject, "Thư viện", StringComparison.OrdinalIgnoreCase))
            {
                return false;
            }
            if (!string.IsNullOrWhiteSpace(adjustment))
            {
                var parsed = ScheduleRowNormalizer.ParseAdjustmentsV2(adjustment);
                if (string.Equals(parsed.Type, "local_education", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(parsed.Type, "stem", StringComparison.OrdinalIgnoreCase))
                {
                    return false;
                }
            }
            return true;
        }

        private static List<(string IssueId, WeekRunDecisionInput Decision)> ParseDecisions(IReadOnlyList<GenerationDecisionRecord>? records)
        {
            var list = new List<(string, WeekRunDecisionInput)>();
            if (records == null) return list;

            foreach (var rec in records)
            {
                if (rec == null || string.IsNullOrWhiteSpace(rec.DecisionJson)) continue;
                try
                {
                    var parsed = JsonSerializer.Deserialize<WeekRunDecisionInput>(rec.DecisionJson, JsonOptions);
                    if (parsed != null)
                    {
                        list.Add((rec.IssueId ?? string.Empty, parsed));
                    }
                }
                catch
                {
                    // Skip malformed historical decision rows.
                }
            }

            return list;
        }

        private static WeekRunDecisionInput? FindApplicableDecision(
            List<(string IssueId, WeekRunDecisionInput Decision)> decisions,
            string runItemId,
            string scheduleItemId,
            string canonicalSubject)
        {
            WeekRunDecisionInput? subjectLevel = null;
            for (var i = decisions.Count - 1; i >= 0; i--)
            {
                var (issueId, dec) = decisions[i];
                if (!string.IsNullOrWhiteSpace(dec.ItemId) &&
                    (string.Equals(dec.ItemId, runItemId, StringComparison.OrdinalIgnoreCase) ||
                     string.Equals(dec.ItemId, scheduleItemId, StringComparison.OrdinalIgnoreCase)))
                {
                    return dec;
                }

                if (!string.IsNullOrWhiteSpace(issueId) &&
                    (issueId.IndexOf(scheduleItemId, StringComparison.OrdinalIgnoreCase) >= 0 ||
                     issueId.IndexOf(runItemId, StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return dec;
                }

                if (subjectLevel == null &&
                    string.IsNullOrWhiteSpace(dec.ItemId) &&
                    !string.IsNullOrWhiteSpace(dec.Subject) &&
                    string.Equals(TeacherUtils.NormalizeSubjectName(dec.Subject), canonicalSubject, StringComparison.OrdinalIgnoreCase))
                {
                    subjectLevel = dec;
                }
            }

            return subjectLevel;
        }

        private static string? NormalizeDecisionSourceMode(WeekRunDecisionInput? dec)
        {
            if (dec == null) return null;
            var raw = !string.IsNullOrWhiteSpace(dec.SourceMode)
                ? dec.SourceMode
                : (!string.IsNullOrWhiteSpace(dec.Action)
                    ? dec.Action
                    : (!string.IsNullOrWhiteSpace(dec.DecisionType) ? dec.DecisionType : dec.Decision));

            if (string.IsNullOrWhiteSpace(raw)) return null;
            var val = raw!.Trim().ToLowerInvariant();
            if (val == "manual_only" || val == "manual") return "manual_only";
            if (val == "missing_source" || val == "continue_without_source" || val == "curriculum_ai" || val == "curriculum_ai_fallback") return "missing_source";
            return null;
        }
    }
}
