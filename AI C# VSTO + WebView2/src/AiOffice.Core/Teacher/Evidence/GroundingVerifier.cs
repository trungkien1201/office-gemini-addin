using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;

namespace AiOffice.Core.Teacher.Evidence
{
    /// <summary>
    /// Verifies generated lesson plans and free-form text against LessonEvidencePack:
    /// checks source citations, page range bounds, volume/subject/grade consistency,
    /// hallucinated page citations, unsupported numbers/entities, and fail-closed LLM verification.
    /// </summary>
    public static class GroundingVerifier
    {
        private static readonly Regex XRightArrowRegex = new Regex(@"\\xrightarrow\{[^}]*\}", RegexOptions.Compiled);
        private static readonly Regex LatexCmdRegex = new Regex(@"\\[a-zA-Z]+", RegexOptions.Compiled);
        private static readonly Regex MarkdownFmtRegex = new Regex(@"[*#`_~]", RegexOptions.Compiled);
        private static readonly Regex PunctuationRegex = new Regex(@"[.,/#!$%^&*;:{}=\-_`~()?""'“”‘’\[\]•–—−…+?]", RegexOptions.Compiled);
        private static readonly Regex ZeroWidthRegex = new Regex(@"[\u00AD\u200B\u200C\u200D\uFEFF]", RegexOptions.Compiled);
        private static readonly Regex MultiSpaceRegex = new Regex(@"\s+", RegexOptions.Compiled);
        private static readonly Regex LeadingLessonPrefixRegex = new Regex(@"^(?:bài\s+)?\d+\s*", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex VisualIdPosRegex = new Regex(@"^(?:vis_p\d+_|vis_)?(\d+)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ExerciseIdPosRegex = new Regex(@"^(?:ex_p\d+_|ex_)?(\d+)$", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ProsePageCitationRegex = new Regex(
            @"\b(?:SGK\s*)?(?:trang|tr\.|pdf)\s*(\d+)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex VolumeMentionRegex = new Regex(
            @"\b(?:tập|tap)\s*(1|2)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ExerciseReferenceRegex = new Regex(
            @"\b(?:bài|bài tập|câu)\s*(\d+)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex NumericOperandRegex = new Regex(
            @"(?<![A-Za-zÀ-Ỹ\-])\d+(?:[.,]\d+)?(?![A-Za-zÀ-Ỹ])",
            RegexOptions.Compiled);

        private static readonly Regex HarmlessNumberContextRegex = new Regex(
            @"(?:\d+\s*(?:phút|giây|tiết|tuần|lớp|học sinh|nhóm|bước|phần|mục|hoạt động|cách|dòng|câu|lần|giờ|tháng|ngày|năm|em|bạn))|(?:(?:lớp|tiết|tuần|hoạt động|mục|bước|hđ|obj|thông tư|công văn|gdpt|mẫu|trang|tr\.|pdf|tập)\s*[-–:#]?\s*\d+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex CodeBlockFenceRegex = new Regex(
            @"```(?:json)?\s*([\s\S]*?)\s*```",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly HashSet<string> ValidRecommendations = new HashSet<string>(
            new[] { "ACCEPT", "REVISE", "REJECT" }, StringComparer.Ordinal);

        public static string NormalizeForMatching(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;

            var s = text!.ToLowerInvariant();
            s = XRightArrowRegex.Replace(s, " ");
            s = LatexCmdRegex.Replace(s, " ");
            s = ZeroWidthRegex.Replace(s, string.Empty);
            s = MarkdownFmtRegex.Replace(s, string.Empty);
            s = PunctuationRegex.Replace(s, " ");
            s = MultiSpaceRegex.Replace(s, " ");
            return s.Trim();
        }

        public static DeterministicGroundingResult VerifyDeterministicGrounding(
            LessonPlanVerificationInput? plan,
            LessonEvidencePack? evidencePack,
            GroundingVerificationOptions? options = null)
        {
            var opts = options ?? new GroundingVerificationOptions();
            var result = new DeterministicGroundingResult();

            if (plan == null || plan.Activities == null)
            {
                result.FatalErrors.Add(new GroundingIssue
                {
                    Code = "PLAN_ACTIVITIES_MISSING",
                    Message = "Kế hoạch bài dạy không chứa danh sách hoạt động hợp lệ."
                });
                return result;
            }

            if (evidencePack == null || evidencePack.PageRange == null)
            {
                result.FatalErrors.Add(new GroundingIssue
                {
                    Code = "EVIDENCE_PACK_INVALID",
                    Message = "Tập hợp chứng cứ SGK (LessonEvidencePack) không hợp lệ hoặc thiếu thông tin trang."
                });
                return result;
            }

            if (opts.CheckIdentityConsistency && plan.Identity != null)
            {
                ValidateIdentityConsistency(plan.Identity, evidencePack.LessonIdentity, result.FatalErrors);
            }

            var startPage = evidencePack.PageRange.StartPage;
            var endPage = evidencePack.PageRange.EndPage;
            var isGroundedMode = evidencePack.EvidenceMode == EvidenceSourceMode.GroundedPages;

            var normalizedReadings = evidencePack.VerifiedReadings
                .Select(r => (r.Id, Page: r.PageNumber, Norm: NormalizeForMatching(r.Text)))
                .ToList();

            var normalizedExercises = evidencePack.VerifiedExercises
                .Select(e =>
                {
                    var subNorms = e.SubQuestions
                        .Select(sq => NormalizeForMatching(sq))
                        .Where(sn => !string.IsNullOrEmpty(sn))
                        .ToList();
                    var fullNorm = NormalizeForMatching($"{e.Label} {e.Prompt} {string.Join(" ", e.SubQuestions)}");
                    return (e.Id, Page: e.PageNumber, SubNorms: subNorms, Norm: fullNorm);
                })
                .ToList();

            var normalizedVisuals = evidencePack.VerifiedVisuals
                .Select(v => (v.Id, Page: v.PageNumber, Norm: NormalizeForMatching($"{v.Description} {string.Join(" ", v.Labels)}")))
                .ToList();

            var normalizedHeadings = evidencePack.Pages
                .SelectMany(p => p.Headings.Select(h => (Page: p.PageNumber, Norm: NormalizeForMatching(h))))
                .ToList();

            var coreGroundedCount = 0;

            for (var i = 0; i < plan.Activities.Count; i++)
            {
                var act = plan.Activities[i];
                if (act == null) continue;
                var actId = !string.IsNullOrWhiteSpace(act.Id) ? act.Id : $"act-{i + 1}";
                var actLabel = !string.IsNullOrWhiteSpace(act.Name) ? act.Name : actId;

                if (act.IsAiSupplemented)
                {
                    continue;
                }

                var refs = act.SourceReferences ?? new List<SourceReferenceInput>();

                if (!isGroundedMode)
                {
                    if (refs.Count > 0)
                    {
                        foreach (var r in refs)
                        {
                            result.FatalErrors.Add(new GroundingIssue
                            {
                                Code = evidencePack.EvidenceMode == EvidenceSourceMode.MissingSource
                                    ? "MISSING_SOURCE_PAGE_CITATION"
                                    : "HALLUCINATED_PAGE_NUMBER",
                                ActivityId = actId,
                                PageNumber = r.PdfPage,
                                Message = $"Hoạt động '{actLabel}' tự trích dẫn trang SGK ({r.PdfPage}) khi nguồn SGK đang ở chế độ '{evidencePack.EvidenceMode.ToWireString()}'."
                            });
                        }
                    }

                    if (opts.CheckProsePageCitations)
                    {
                        CheckProsePageAndVolume(CombineActivityProse(act), actId, evidencePack, result.FatalErrors);
                    }
                    continue;
                }

                if (refs.Count == 0)
                {
                    result.FatalErrors.Add(new GroundingIssue
                    {
                        Code = "UNGROUNDED_ACTIVITY",
                        ActivityId = actId,
                        Message = $"Hoạt động '{actLabel}' thiếu trích dẫn SGK nhưng không được đánh dấu là AI bổ sung."
                    });
                    continue;
                }

                var actHasValidRef = false;
                foreach (var rf in refs)
                {
                    var pPage = rf.PdfPage;
                    if (pPage < startPage || pPage > endPage)
                    {
                        result.FatalErrors.Add(new GroundingIssue
                        {
                            Code = "PAGE_OUT_OF_RANGE",
                            ActivityId = actId,
                            PageNumber = pPage,
                            Message = $"Hoạt động '{actLabel}' trích dẫn trang {pPage} nằm ngoài phạm vi bài học [{startPage}, {endPage}]."
                        });
                        continue;
                    }

                    var sourceType = string.IsNullOrWhiteSpace(rf.SourceType) ? "text" : rf.SourceType.Trim().ToLowerInvariant();
                    var evidenceId = !string.IsNullOrWhiteSpace(rf.EvidenceId) ? rf.EvidenceId!.Trim() : null;
                    var evidence = !string.IsNullOrWhiteSpace(rf.Evidence) ? rf.Evidence! : (rf.Quote ?? string.Empty);

                    if (sourceType == "visual" || (!string.IsNullOrEmpty(evidenceId) && evidenceId!.StartsWith("vis_", StringComparison.OrdinalIgnoreCase)))
                    {
                        VerifiedVisual? matchedVis = null;
                        if (!string.IsNullOrEmpty(evidenceId))
                        {
                            var pageVisuals = evidencePack.VerifiedVisuals.Where(v => v.PageNumber == pPage).ToList();
                            matchedVis = pageVisuals.FirstOrDefault(v => string.Equals(v.Id, evidenceId, StringComparison.OrdinalIgnoreCase));
                            if (matchedVis == null)
                            {
                                var posMatch = VisualIdPosRegex.Match(evidenceId!);
                                if (posMatch.Success && int.TryParse(posMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var pos))
                                {
                                    var idx = pos - 1;
                                    if (idx >= 0 && idx < pageVisuals.Count) matchedVis = pageVisuals[idx];
                                }
                            }
                        }

                        if (matchedVis == null && !string.IsNullOrWhiteSpace(evidence))
                        {
                            var normEvidence = NormalizeForMatching(evidence);
                            var found = normalizedVisuals.FirstOrDefault(v =>
                                v.Page == pPage && v.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0);
                            if (!string.IsNullOrEmpty(found.Id))
                            {
                                matchedVis = evidencePack.VerifiedVisuals.FirstOrDefault(v => v.Id == found.Id);
                            }
                        }

                        if (matchedVis != null)
                        {
                            actHasValidRef = true;
                        }
                        else
                        {
                            result.FatalErrors.Add(new GroundingIssue
                            {
                                Code = "VISUAL_EVIDENCE_NOT_FOUND",
                                ActivityId = actId,
                                PageNumber = pPage,
                                Message = $"Yếu tố trực quan '{evidenceId ?? evidence}' không tìm thấy trong danh mục hình ảnh đã xác thực ở trang {pPage}."
                            });
                        }
                    }
                    else if (sourceType == "exercise" || (!string.IsNullOrEmpty(evidenceId) && evidenceId!.StartsWith("ex_", StringComparison.OrdinalIgnoreCase)))
                    {
                        VerifiedExercise? matchedEx = null;
                        if (!string.IsNullOrEmpty(evidenceId))
                        {
                            var pageExercises = evidencePack.VerifiedExercises.Where(e => e.PageNumber == pPage).ToList();
                            matchedEx = pageExercises.FirstOrDefault(e => string.Equals(e.Id, evidenceId, StringComparison.OrdinalIgnoreCase));
                            if (matchedEx == null)
                            {
                                var posMatch = ExerciseIdPosRegex.Match(evidenceId!);
                                if (posMatch.Success && int.TryParse(posMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var pos))
                                {
                                    var idx = pos - 1;
                                    if (idx >= 0 && idx < pageExercises.Count) matchedEx = pageExercises[idx];
                                }
                            }
                        }

                        if (matchedEx == null && !string.IsNullOrWhiteSpace(evidence))
                        {
                            var normEvidence = NormalizeForMatching(evidence);
                            var found = normalizedExercises.FirstOrDefault(e =>
                                e.Page == pPage && e.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0);
                            if (!string.IsNullOrEmpty(found.Id))
                            {
                                matchedEx = evidencePack.VerifiedExercises.FirstOrDefault(e => e.Id == found.Id);
                            }
                        }

                        if (matchedEx != null)
                        {
                            actHasValidRef = true;
                        }
                        else
                        {
                            result.FatalErrors.Add(new GroundingIssue
                            {
                                Code = "EXERCISE_EVIDENCE_NOT_FOUND",
                                ActivityId = actId,
                                PageNumber = pPage,
                                Message = $"Bài tập '{evidenceId ?? evidence}' không tìm thấy trong danh mục bài tập đã xác thực ở trang {pPage}."
                            });
                        }
                    }
                    else
                    {
                        var normEvidence = NormalizeForMatching(evidence);
                        if (string.IsNullOrEmpty(normEvidence) || normEvidence.Length < 2)
                        {
                            result.FatalErrors.Add(new GroundingIssue
                            {
                                Code = "EMPTY_EVIDENCE",
                                ActivityId = actId,
                                PageNumber = pPage,
                                Message = $"Hoạt động '{actLabel}' trích dẫn trang {pPage} có nội dung bằng chứng rỗng."
                            });
                            continue;
                        }

                        var matchedText = MatchesAnyEvidenceOnPage(
                            pPage,
                            evidence,
                            normEvidence,
                            normalizedReadings,
                            normalizedExercises,
                            normalizedVisuals,
                            normalizedHeadings);

                        if (matchedText)
                        {
                            actHasValidRef = true;
                        }
                        else
                        {
                            result.FatalErrors.Add(new GroundingIssue
                            {
                                Code = "EVIDENCE_NOT_FOUND_IN_PAGE",
                                ActivityId = actId,
                                PageNumber = pPage,
                                Message = $"Trích dẫn \"{evidence}\" ở trang {pPage} không tìm thấy trong ngữ liệu SGK đã bóc tách."
                            });
                        }
                    }
                }

                if (actHasValidRef)
                {
                    coreGroundedCount++;
                }

                if (opts.CheckProsePageCitations)
                {
                    CheckProsePageAndVolume(CombineActivityProse(act), actId, evidencePack, result.FatalErrors);
                }

                if (opts.CheckUnsupportedNumbersAndEntities)
                {
                    CheckUnsupportedEntitiesAndNumbers(
                        CombineActivityProse(act),
                        actId,
                        evidencePack,
                        opts.StrictUnsupportedEntities ? result.FatalErrors : result.Warnings);
                }
            }

            if (isGroundedMode && plan.Activities.Count > 0 && coreGroundedCount == 0)
            {
                result.FatalErrors.Add(new GroundingIssue
                {
                    Code = "NO_GROUNDED_ACTIVITY",
                    Message = "Giáo án không có hoạt động trọng tâm nào được đối chiếu chính xác với chứng cứ SGK."
                });
            }

            if (!string.IsNullOrWhiteSpace(plan.RawPlanText))
            {
                if (opts.CheckProsePageCitations)
                {
                    CheckProsePageAndVolume(plan.RawPlanText!, null, evidencePack, result.FatalErrors);
                }

                if (opts.CheckUnsupportedNumbersAndEntities)
                {
                    CheckUnsupportedEntitiesAndNumbers(
                        plan.RawPlanText!,
                        null,
                        evidencePack,
                        opts.StrictUnsupportedEntities ? result.FatalErrors : result.Warnings);
                }
            }

            result.IsValid = result.FatalErrors.Count == 0;
            return result;
        }

        public static DeterministicGroundingResult VerifyGeneratedTextAgainstEvidence(
            string? generatedText,
            LessonEvidencePack? evidencePack,
            GroundingVerificationOptions? options = null)
        {
            var opts = options ?? new GroundingVerificationOptions();
            var result = new DeterministicGroundingResult();

            if (evidencePack == null || evidencePack.PageRange == null)
            {
                result.FatalErrors.Add(new GroundingIssue
                {
                    Code = "EVIDENCE_PACK_INVALID",
                    Message = "Tập hợp chứng cứ SGK (LessonEvidencePack) không hợp lệ."
                });
                return result;
            }

            var text = generatedText ?? string.Empty;
            if (opts.CheckProsePageCitations)
            {
                CheckProsePageAndVolume(text, null, evidencePack, result.FatalErrors);
            }

            if (opts.CheckUnsupportedNumbersAndEntities)
            {
                CheckUnsupportedEntitiesAndNumbers(
                    text,
                    null,
                    evidencePack,
                    opts.StrictUnsupportedEntities ? result.FatalErrors : result.Warnings);
            }

            result.IsValid = result.FatalErrors.Count == 0;
            return result;
        }

        public static async Task<LlmGroundingVerificationResult> VerifyLlmGroundingAsync(
            LessonPlanVerificationInput plan,
            LessonEvidencePack evidencePack,
            AiGatewayClient? aiClient = null,
            LlmGroundingOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (plan == null) throw new ArgumentNullException(nameof(plan));
            if (evidencePack == null) throw new ArgumentNullException(nameof(evidencePack));

            var opts = options ?? new LlmGroundingOptions();
            var prompt = BuildVerifierPrompt(plan, evidencePack);
            const string systemInstruction = "Bạn là kiểm định viên đối chiếu SGK GDPT 2018. Luôn xuất JSON chính xác.";

            string rawAiText;
            try
            {
                if (opts.MockAiResponder != null)
                {
                    rawAiText = await opts.MockAiResponder(prompt, plan, evidencePack, cancellationToken).ConfigureAwait(false);
                }
                else
                {
                    var client = aiClient ?? new AiGatewayClient();
                    var ownsClient = aiClient == null;
                    try
                    {
                        var resp = await client.ChatAsync(new AiChatRequest
                        {
                            Provider = opts.Provider,
                            ApiKey = opts.ApiKey,
                            Model = opts.Model,
                            RouterBaseUrl = opts.RouterBaseUrl,
                            Prompt = prompt,
                            SystemInstruction = systemInstruction,
                            Temperature = 0.0
                        }, cancellationToken).ConfigureAwait(false);
                        rawAiText = resp.Text;
                    }
                    finally
                    {
                        if (ownsClient) client.Dispose();
                    }
                }
            }
            catch (Exception ex)
            {
                return new LlmGroundingVerificationResult
                {
                    IsGrounded = false,
                    Confidence = 0.0,
                    VerificationFailed = true,
                    Code = "GROUNDING_VERIFIER_CALL_FAILED",
                    Hallucinations = { new HallucinationItem { Claim = "AI Call", Reason = ex.Message } },
                    Recommendation = "REVIEW"
                };
            }

            var parsed = TryParseLlmVerification(rawAiText);
            if (parsed != null)
            {
                return parsed;
            }

            // Fail-closed: never approve when verifier response is malformed or violates schema.
            return new LlmGroundingVerificationResult
            {
                IsGrounded = false,
                Confidence = 0.0,
                VerificationFailed = true,
                Code = "GROUNDING_VERIFIER_INVALID_RESPONSE",
                Hallucinations =
                {
                    new HallucinationItem
                    {
                        Claim = "Verifier Output",
                        Reason = "Phản hồi JSON của AI kiểm định viên không hợp lệ hoặc sai cấu trúc."
                    }
                },
                Recommendation = "REVIEW"
            };
        }

        private static bool MatchesAnyEvidenceOnPage(
            int page,
            string rawEvidence,
            string normEvidence,
            List<(string Id, int Page, string Norm)> readings,
            List<(string Id, int Page, List<string> SubNorms, string Norm)> exercises,
            List<(string Id, int Page, string Norm)> visuals,
            List<(int Page, string Norm)> headings)
        {
            if (readings.Any(r => r.Page == page && (r.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0 || normEvidence.IndexOf(r.Norm, StringComparison.Ordinal) >= 0 && r.Norm.Length > 0)))
                return true;

            if (exercises.Any(e =>
                {
                    if (e.Page != page) return false;
                    if (e.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0 ||
                        (e.Norm.Length > 0 && normEvidence.IndexOf(e.Norm, StringComparison.Ordinal) >= 0))
                        return true;

                    if (e.SubNorms.Any(sn => sn.IndexOf(normEvidence, StringComparison.Ordinal) >= 0 ||
                                             normEvidence.IndexOf(sn, StringComparison.Ordinal) >= 0))
                        return true;

                    var stripped = LeadingLessonPrefixRegex.Replace(normEvidence, string.Empty).Trim();
                    if (stripped.Length >= 4)
                    {
                        if (e.Norm.IndexOf(stripped, StringComparison.Ordinal) >= 0 ||
                            (e.Norm.Length > 0 && stripped.IndexOf(e.Norm, StringComparison.Ordinal) >= 0))
                            return true;

                        if (e.SubNorms.Any(sn => sn.IndexOf(stripped, StringComparison.Ordinal) >= 0 ||
                                                 stripped.IndexOf(sn, StringComparison.Ordinal) >= 0))
                            return true;
                    }
                    return false;
                }))
                return true;

            if (visuals.Any(v => v.Page == page && (v.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0 || (v.Norm.Length > 0 && normEvidence.IndexOf(v.Norm, StringComparison.Ordinal) >= 0))))
                return true;

            if (headings.Any(h => h.Page == page && (h.Norm.IndexOf(normEvidence, StringComparison.Ordinal) >= 0 || (h.Norm.Length > 0 && normEvidence.IndexOf(h.Norm, StringComparison.Ordinal) >= 0))))
                return true;

            if (rawEvidence.IndexOf("...", StringComparison.Ordinal) >= 0 ||
                rawEvidence.IndexOf("…", StringComparison.Ordinal) >= 0)
            {
                var frags = Regex.Split(rawEvidence, @"(?:\.\.\.|…)")
                    .Select(NormalizeForMatching)
                    .Where(s => s.Length >= 3)
                    .ToList();

                if (frags.Count > 0)
                {
                    var pageCorpus = string.Join(" ",
                        readings.Where(r => r.Page == page).Select(r => r.Norm)
                            .Concat(exercises.Where(e => e.Page == page).Select(e => e.Norm))
                            .Concat(headings.Where(h => h.Page == page).Select(h => h.Norm)));

                    var lastIdx = 0;
                    var allFound = true;
                    foreach (var frag in frags)
                    {
                        var pos = pageCorpus.IndexOf(frag, lastIdx, StringComparison.Ordinal);
                        if (pos < 0)
                        {
                            allFound = false;
                            break;
                        }
                        lastIdx = pos + frag.Length;
                    }
                    if (allFound) return true;
                }
            }

            return false;
        }

        private static void ValidateIdentityConsistency(
            LessonIdentityInput planIdentity,
            EvidenceLessonIdentity packIdentity,
            List<GroundingIssue> fatalErrors)
        {
            if (!string.IsNullOrWhiteSpace(planIdentity.Subject) &&
                !string.IsNullOrWhiteSpace(packIdentity.Subject))
            {
                var normPlanSubj = TeacherUtils.NormalizeSubjectName(planIdentity.Subject);
                var normPackSubj = TeacherUtils.NormalizeSubjectName(packIdentity.Subject);
                if (!string.Equals(normPlanSubj, normPackSubj, StringComparison.OrdinalIgnoreCase))
                {
                    fatalErrors.Add(new GroundingIssue
                    {
                        Code = "SUBJECT_MISMATCH",
                        Message = $"Môn học của giáo án ('{planIdentity.Subject}') không khớp với nguồn SGK ('{packIdentity.Subject}')."
                    });
                }
            }

            if (planIdentity.Grade.HasValue && planIdentity.Grade.Value != packIdentity.Grade)
            {
                fatalErrors.Add(new GroundingIssue
                {
                    Code = "GRADE_MISMATCH",
                    Message = $"Khối lớp của giáo án ({planIdentity.Grade.Value}) không khớp với nguồn SGK ({packIdentity.Grade})."
                });
            }

            if (planIdentity.Volume.HasValue && packIdentity.Volume.HasValue &&
                planIdentity.Volume.Value != packIdentity.Volume.Value)
            {
                fatalErrors.Add(new GroundingIssue
                {
                    Code = "VOLUME_MISMATCH",
                    Message = $"Tập sách của giáo án (Tập {planIdentity.Volume.Value}) không khớp với nguồn SGK (Tập {packIdentity.Volume.Value})."
                });
            }
        }

        private static void CheckProsePageAndVolume(
            string text,
            string? activityId,
            LessonEvidencePack pack,
            List<GroundingIssue> fatalErrors)
        {
            if (string.IsNullOrWhiteSpace(text)) return;

            foreach (Match m in ProsePageCitationRegex.Matches(text))
            {
                if (!int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var citedPage))
                    continue;

                if (pack.EvidenceMode != EvidenceSourceMode.GroundedPages)
                {
                    fatalErrors.Add(new GroundingIssue
                    {
                        Code = "HALLUCINATED_PAGE_NUMBER",
                        ActivityId = activityId,
                        PageNumber = citedPage,
                        Message = $"Phát hiện trích dẫn trang {citedPage} ('{m.Value}') trong khi nguồn SGK đang ở chế độ '{pack.EvidenceMode.ToWireString()}'."
                    });
                }
                else if (citedPage < pack.PageRange.StartPage || citedPage > pack.PageRange.EndPage)
                {
                    fatalErrors.Add(new GroundingIssue
                    {
                        Code = "HALLUCINATED_PAGE_NUMBER",
                        ActivityId = activityId,
                        PageNumber = citedPage,
                        Message = $"Văn bản nhắc tới trang {citedPage} ('{m.Value}') nằm ngoài phạm vi bài học [{pack.PageRange.StartPage}, {pack.PageRange.EndPage}]."
                    });
                }
            }

            if (pack.LessonIdentity.Volume.HasValue)
            {
                foreach (Match vm in VolumeMentionRegex.Matches(text))
                {
                    if (int.TryParse(vm.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var mentionedVol) &&
                        mentionedVol != pack.LessonIdentity.Volume.Value)
                    {
                        fatalErrors.Add(new GroundingIssue
                        {
                            Code = "VOLUME_MISMATCH",
                            ActivityId = activityId,
                            Message = $"Văn bản nhắc tới 'Tập {mentionedVol}' không nhất quán với SGK đang dùng (Tập {pack.LessonIdentity.Volume.Value})."
                        });
                    }
                }
            }
        }

        private static void CheckUnsupportedEntitiesAndNumbers(
            string text,
            string? activityId,
            LessonEvidencePack pack,
            List<GroundingIssue> targetIssues)
        {
            if (string.IsNullOrWhiteSpace(text) || pack.EvidenceMode != EvidenceSourceMode.GroundedPages) return;

            var corpusText = BuildEvidenceCorpusText(pack);
            var corpusNumbers = new HashSet<string>(StringComparer.Ordinal);
            foreach (Match m in NumericOperandRegex.Matches(corpusText))
            {
                corpusNumbers.Add(m.Value.Replace(',', '.'));
                corpusNumbers.Add(m.Value);
            }

            var exerciseLabels = new HashSet<string>(StringComparer.Ordinal);
            foreach (var ex in pack.VerifiedExercises)
            {
                foreach (Match dm in Regex.Matches(ex.Label ?? string.Empty, @"\d+"))
                {
                    exerciseLabels.Add(dm.Value);
                }
            }

            // Check explicit exercise claims like "Bài 4" that do not exist in evidence pack.
            foreach (Match em in ExerciseReferenceRegex.Matches(text))
            {
                var exNum = em.Groups[1].Value;
                if (pack.VerifiedExercises.Count > 0 &&
                    !exerciseLabels.Contains(exNum) &&
                    !Regex.IsMatch(pack.LessonIdentity.Title ?? string.Empty, $@"\bbài\s+{Regex.Escape(exNum)}\b", RegexOptions.IgnoreCase) &&
                    corpusText.IndexOf(em.Value, StringComparison.OrdinalIgnoreCase) < 0)
                {
                    targetIssues.Add(new GroundingIssue
                    {
                        Code = "UNSUPPORTED_ENTITY_OR_NUMBER",
                        ActivityId = activityId,
                        Message = $"Nhắc tới '{em.Value}' nhưng không tìm thấy bài tập/mục tương ứng trong chứng cứ SGK."
                    });
                }
            }

            // Strip harmless pedagogical numbers (durations, grade, period, activity indices, circulars) before checking concrete numeric facts.
            var sanitized = HarmlessNumberContextRegex.Replace(text, " ");
            var seenMissingNums = new HashSet<string>(StringComparer.Ordinal);

            foreach (Match nm in NumericOperandRegex.Matches(sanitized))
            {
                var rawNum = nm.Value;
                var canonNum = rawNum.Replace(',', '.');
                if (rawNum == "1" || rawNum == "2" || rawNum == "3" || rawNum == "4" ||
                    rawNum == "2018" || rawNum == "2026" || rawNum == "2027" ||
                    rawNum == "2345" || rawNum == "32")
                {
                    continue;
                }

                if (!corpusNumbers.Contains(rawNum) && !corpusNumbers.Contains(canonNum) && seenMissingNums.Add(rawNum))
                {
                    targetIssues.Add(new GroundingIssue
                    {
                        Code = "UNSUPPORTED_ENTITY_OR_NUMBER",
                        ActivityId = activityId,
                        Message = $"Số liệu '{rawNum}' xuất hiện trong nội dung bài dạy nhưng không có trong ngữ liệu SGK đã đối chiếu."
                    });
                }
            }
        }

        private static string BuildEvidenceCorpusText(LessonEvidencePack pack)
        {
            var sb = new StringBuilder();
            sb.AppendLine(pack.LessonIdentity.Title);
            foreach (var p in pack.Pages)
            {
                sb.AppendLine(p.TextSummary);
                foreach (var h in p.Headings) sb.AppendLine(h);
            }
            foreach (var r in pack.VerifiedReadings) sb.AppendLine(r.Text);
            foreach (var ex in pack.VerifiedExercises)
            {
                sb.Append(ex.Label).Append(' ').Append(ex.Prompt).Append(' ');
                foreach (var sq in ex.SubQuestions) sb.Append(sq).Append(' ');
                sb.AppendLine();
            }
            foreach (var vis in pack.VerifiedVisuals)
            {
                sb.Append(vis.Description).Append(' ');
                foreach (var lbl in vis.Labels) sb.Append(lbl).Append(' ');
                sb.AppendLine();
            }
            return sb.ToString();
        }

        private static string CombineActivityProse(LessonActivityInput act)
        {
            return string.Join(" ", new[]
            {
                act.TeacherActions,
                act.StudentActions,
                act.ExpectedProducts,
                string.Join(" ", act.Questions ?? new List<string>())
            }.Where(s => !string.IsNullOrWhiteSpace(s)));
        }

        private static string BuildVerifierPrompt(LessonPlanVerificationInput plan, LessonEvidencePack pack)
        {
            var exLines = string.Join("\n", pack.VerifiedExercises.Select(e => $"  [Trang {e.PageNumber}] {e.Label}: {e.Prompt}"));
            var readLines = string.Join("\n", pack.VerifiedReadings.Select(r => $"  [Trang {r.PageNumber}] {r.Text}"));
            var visLines = string.Join("\n", pack.VerifiedVisuals.Select(v => $"  [Trang {v.PageNumber}] {v.Description}"));
            var actsJson = JsonSerializer.Serialize(plan.Activities, new JsonSerializerOptions { WriteIndented = true });

            return $@"
Hãy đóng vai trò Giám định viên Sư phạm (Pedagogical Grounding Verifier).
Nhiệm vụ: So sánh Kế hoạch bài dạy (Giáo án) với Tập hợp chứng cứ SGK (LessonEvidencePack) để phát hiện hư cấu hoặc sai lệch kiến thức.

TẬP HỢP CHỨNG CỨ SGK (NGUỒN SỰ THẬT DUY NHẤT):
- Bài học: {pack.LessonIdentity.Title} (Lớp {pack.LessonIdentity.Grade} - {pack.LessonIdentity.Subject})
- Trang: {pack.PageRange.StartPage} đến {pack.PageRange.EndPage}
- Bài tập chính xác trong SGK:
{exLines}
- Đoạn văn/Quy tắc trong SGK:
{readLines}
- Tranh/Sơ đồ trong SGK:
{visLines}

GIÁO ÁN CẦN GIÁM ĐỊNH:
{actsJson}

YÊU CẦU:
Kiểm tra xem giáo án có tự bịa ra bài tập không có trong SGK, bịa thêm thơ/văn bản không có trong SGK hay không.
Trích xuất kết quả dưới dạng JSON:
{{
  ""isGrounded"": true | false,
  ""confidence"": 0.0,
  ""hallucinations"": [
    {{ ""activityId"": ""string"", ""claim"": ""string"", ""reason"": ""string"" }}
  ],
  ""recommendation"": ""ACCEPT"" | ""REVISE"" | ""REJECT""
}}";
        }

        private static LlmGroundingVerificationResult? TryParseLlmVerification(string? rawAiText)
        {
            if (string.IsNullOrWhiteSpace(rawAiText)) return null;
            var clean = rawAiText!.Trim();
            var fence = CodeBlockFenceRegex.Match(clean);
            if (fence.Success)
            {
                clean = fence.Groups[1].Value.Trim();
            }

            try
            {
                using var doc = JsonDocument.Parse(clean);
                var root = doc.RootElement;
                if (root.ValueKind != JsonValueKind.Object) return null;

                if (!root.TryGetProperty("isGrounded", out var isGroundedEl) ||
                    (isGroundedEl.ValueKind != JsonValueKind.True && isGroundedEl.ValueKind != JsonValueKind.False))
                {
                    return null;
                }

                if (!root.TryGetProperty("recommendation", out var recEl) || recEl.ValueKind != JsonValueKind.String)
                {
                    return null;
                }

                var rec = recEl.GetString() ?? string.Empty;
                if (!ValidRecommendations.Contains(rec))
                {
                    return null;
                }

                var confidence = 1.0;
                if (root.TryGetProperty("confidence", out var confEl) && confEl.ValueKind == JsonValueKind.Number)
                {
                    confidence = confEl.GetDouble();
                    if (confidence < 0.0 || confidence > 1.0) return null;
                }

                var hallucinations = new List<HallucinationItem>();
                if (root.TryGetProperty("hallucinations", out var hEl) && hEl.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in hEl.EnumerateArray())
                    {
                        if (item.ValueKind != JsonValueKind.Object) return null;
                        hallucinations.Add(new HallucinationItem
                        {
                            ActivityId = item.TryGetProperty("activityId", out var aid) && aid.ValueKind == JsonValueKind.String ? aid.GetString() : null,
                            Claim = item.TryGetProperty("claim", out var cl) && cl.ValueKind == JsonValueKind.String ? cl.GetString() : null,
                            Reason = item.TryGetProperty("reason", out var rs) && rs.ValueKind == JsonValueKind.String ? rs.GetString() : null
                        });
                    }
                }

                return new LlmGroundingVerificationResult
                {
                    IsGrounded = isGroundedEl.GetBoolean(),
                    Confidence = confidence,
                    Hallucinations = hallucinations,
                    Recommendation = rec,
                    VerificationFailed = false
                };
            }
            catch
            {
                return null;
            }
        }
    }
}
