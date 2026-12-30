using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Generator;
using AiOffice.Core.Teacher.Profile;

namespace AiOffice.Core.Teacher.Qa
{
    public sealed class GenericPhraseRule
    {
        public string Phrase { get; set; } = string.Empty;
        public Regex Pattern { get; set; } = null!;
        public string Replacement { get; set; } = string.Empty;
    }

    /// <summary>
    /// Deterministic Pedagogical QA V2 engine:
    /// - Arithmetic equation validation (including Vietnamese comma decimals & remainder division)
    /// - Blacklisted generic filler phrase detection & replacement
    /// - Placeholder leakage detection (TODO, {{...}}, [Điền...])
    /// - Duration sum verification & scaling
    /// - Required section / GV-HS column validation
    /// - Multi-part T1/T2 anti-duplication & continuity validation
    /// - Auto-normalization via TeacherUtils.NormalizeMathOperatorSpacing & NormalizeLessonContentText
    /// </summary>
    public static class PedagogicalQaV2
    {
        public const string ErrorArithmeticMismatch = "ARITHMETIC_MISMATCH";
        public const string ErrorGenericPhrase = "GENERIC_PEDAGOGICAL_PHRASE";
        public const string ErrorPlaceholderLeakage = "PLACEHOLDER_LEAKAGE";
        public const string ErrorDurationMismatch = "DURATION_MISMATCH";
        public const string ErrorMissingRequiredSection = "MISSING_REQUIRED_SECTION";
        public const string ErrorMissingTeacherColumn = "MISSING_TEACHER_COLUMN";
        public const string ErrorMissingStudentColumn = "MISSING_STUDENT_COLUMN";
        public const string ErrorPreviousPartDuplication = "PREVIOUS_PART_DUPLICATION";

        public const string WarningDifferentiationInsufficient = "DIFFERENTIATION_INSUFFICIENT";
        public const string WarningUncoveredObjective = "UNCOVERED_OBJECTIVE";
        public const string WarningContinuityMissing = "CONTINUITY_MISSING";
        public const string WarningSpacingNormalization = "MATH_SPACING_UNNORMALIZED";

        private static readonly Regex DateMaskRegex = new Regex(
            @"(?<![\d-])(?:\d{4}-(?:0[1-9]|1[0-2])-(?:0[1-9]|[12]\d|3[01])|(?:0[1-9]|[12]\d|3[01])-(?:0[1-9]|1[0-2])-\d{4})(?![\d-])",
            RegexOptions.Compiled);

        private static readonly Regex EquationRegex = new Regex(
            @"(?<![\d.,/\-])(\d+(?:[.,]\d+)?)\s*([+\-−*xX×:/÷])\s*(\d+(?:[.,]\d+)?)\s*=\s*(\d+(?:[.,]\d+)?)(?!(?:\d|[.,]\d)|\s*[+\-−*xX×:/÷]\s*\d)",
            RegexOptions.Compiled);

        private static readonly Regex LabelPrefixBeforeColonRegex = new Regex(
            @"(?:bài|câu|ví\s*dụ|bước|phần|nhóm|tiết|trang|hình|mục|ý|hoạt\s*động|số)\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RemainderTrailingRegex = new Regex(
            @"^\s*\(?\s*dư\s+(\d+)\s*\)?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PlaceholderTokenRegex = new Regex(
            @"\b(?:TODO|FIXME|TBD|XXX)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex MustachePlaceholderRegex = new Regex(
            @"\{\{[^}]+\}\}",
            RegexOptions.Compiled);

        private static readonly Regex BracketPlaceholderRegex = new Regex(
            @"\[(?:Điền|Nội dung|Tên bài|Tên chủ điểm|HS thực hiện|Đáp án|Chỉnh sửa|Ghi chú|\.\.\.)[^\]]*\]",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static readonly IReadOnlyList<GenericPhraseRule> BlacklistedGenericPatterns = new[]
        {
            new GenericPhraseRule
            {
                Phrase = "GV hướng dẫn, HS thực hiện",
                Pattern = new Regex(@"GV\s+hướng\s+dẫn[,\s]+HS\s+thực\s+hiện", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Giáo viên nêu yêu cầu cụ thể, phát phiếu học tập và hướng dẫn từng nhóm thực hiện"
            },
            new GenericPhraseRule
            {
                Phrase = "HS làm theo hướng dẫn của GV",
                Pattern = new Regex(@"HS\s+làm\s+theo\s+hướng\s+dẫn\s+của\s+GV", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Học sinh thực hiện thao tác theo từng bước cụ thể"
            },
            new GenericPhraseRule
            {
                Phrase = "HS làm theo yêu cầu của GV",
                Pattern = new Regex(@"HS\s+làm\s+theo\s+yêu\s+cầu\s+của\s+GV", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Học sinh thảo luận nhóm đôi và thực hiện từng nhiệm vụ được giao"
            },
            new GenericPhraseRule
            {
                Phrase = "GV nhận xét chung",
                Pattern = new Regex(@"GV\s+nhận\s+xét\s+chung", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Giáo viên nhận xét cụ thể câu trả lời của nhóm 1 và nhóm 2, tuyên dương tinh thần học tập"
            },
            new GenericPhraseRule
            {
                Phrase = "GV gọi một số HS trả lời",
                Pattern = new Regex(@"GV\s+gọi\s+một\s+số\s+HS\s+trả\s+lời", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Giáo viên mời đại diện hai nhóm trình bày kết quả thảo luận trước lớp"
            },
            new GenericPhraseRule
            {
                Phrase = "Cả lớp lắng nghe",
                Pattern = new Regex(@"cả\s+lớp\s+lắng\s+nghe(?!\s+bạn)", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Cả lớp lắng nghe bạn trình bày và chuẩn bị ý kiến nhận xét"
            },
            new GenericPhraseRule
            {
                Phrase = "giáo viên giảng giải",
                Pattern = new Regex(@"(?:giáo\s+viên|GV)\s+giảng\s+giải(?:\s+kiến\s+thức)?", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Giáo viên tổ chức cho học sinh quan sát ví dụ mẫu, đặt câu hỏi gợi mở để học sinh tự rút ra nhận xét"
            },
            new GenericPhraseRule
            {
                Phrase = "học sinh lắng nghe và ghi chép thụ động",
                Pattern = new Regex(@"(?:học\s+sinh|HS)\s+lắng\s+nghe\s+và\s+ghi\s+chép\s+thụ\s+động", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Học sinh chủ động thảo luận nhóm, thực hành làm bài và ghi lại kết quả khám phá vào vở"
            },
            new GenericPhraseRule
            {
                Phrase = "phát triển toàn diện nhân cách",
                Pattern = new Regex(@"phát\s+triển\s+toàn\s+diện\s+nhân\s+cách", RegexOptions.IgnoreCase | RegexOptions.Compiled),
                Replacement = "Bồi dưỡng phẩm chất chăm chỉ, trung thực, trách nhiệm gắn với tình huống học tập cụ thể"
            }
        };

        public static List<QaIssue> CheckGenericPedagogicalPhrases(LessonPlanDocument? plan)
        {
            var errors = new List<QaIssue>();
            if (plan == null) return errors;

            if (plan.Objectives != null)
            {
                ScanGenericInList(plan.Objectives.GeneralCompetencies, "Objectives.GeneralCompetencies", null, errors);
                ScanGenericInList(plan.Objectives.SpecificCompetencies, "Objectives.SpecificCompetencies", null, errors);
                ScanGenericInList(plan.Objectives.Qualities, "Objectives.Qualities", null, errors);
                if (plan.Objectives.Competencies != null)
                {
                    foreach (var comp in plan.Objectives.Competencies)
                    {
                        if (comp == null) continue;
                        ScanGenericInText(comp.Description, "Objectives.Competencies", comp.Id, errors);
                    }
                }
            }

            if (plan.Activities != null)
            {
                foreach (var act in plan.Activities)
                {
                    if (act == null) continue;
                    var actLabel = !string.IsNullOrWhiteSpace(act.Title) ? act.Title : act.Id;
                    ScanGenericInText(act.TeacherActions, "TeacherActions", act.Id, errors, actLabel);
                    ScanGenericInText(act.StudentActions, "StudentActions", act.Id, errors, actLabel);
                    ScanGenericInText(act.Product, "Product", act.Id, errors, actLabel);
                    ScanGenericInText(act.Assessment, "Assessment", act.Id, errors, actLabel);
                    ScanGenericInText(act.DifferentiationActions, "DifferentiationActions", act.Id, errors, actLabel);
                }
            }

            return errors;
        }

        public static List<QaIssue> VerifyMathCalculationsInPlan(LessonPlanDocument? plan)
        {
            var errors = new List<QaIssue>();
            if (plan == null) return errors;

            if (plan.Objectives != null)
            {
                ScanMathInList(plan.Objectives.SpecificCompetencies, "Objectives.SpecificCompetencies", null, errors);
                ScanMathInList(plan.Objectives.GeneralCompetencies, "Objectives.GeneralCompetencies", null, errors);
                if (plan.Objectives.Competencies != null)
                {
                    foreach (var comp in plan.Objectives.Competencies)
                    {
                        if (comp != null)
                        {
                            ScanMathInText(comp.Description, "Objectives.Competencies", null, errors);
                        }
                    }
                }
            }

            if (plan.Activities != null)
            {
                foreach (var act in plan.Activities)
                {
                    if (act == null) continue;
                    ScanMathInText(act.TeacherActions, "TeacherActions", act.Id, errors);
                    ScanMathInText(act.StudentActions, "StudentActions", act.Id, errors);
                    ScanMathInText(act.Product, "Product", act.Id, errors);
                    ScanMathInText(act.Objective, "Objective", act.Id, errors);
                    ScanMathInText(act.Assessment, "Assessment", act.Id, errors);
                    ScanMathInText(act.DifferentiationActions, "DifferentiationActions", act.Id, errors);
                    ScanMathInList(act.Questions, "Questions", act.Id, errors);
                }
            }

            return errors;
        }

        public static List<QaIssue> CheckPlaceholderLeakage(LessonPlanDocument? plan)
        {
            var errors = new List<QaIssue>();
            if (plan == null) return errors;

            ScanPlaceholdersInText(plan.LessonTitle, "LessonTitle", null, errors);
            ScanPlaceholdersInText(plan.BookSeriesId, "BookSeriesId", null, errors);

            if (plan.Objectives != null)
            {
                ScanPlaceholdersInList(plan.Objectives.SpecificCompetencies, "Objectives.SpecificCompetencies", null, errors);
                ScanPlaceholdersInList(plan.Objectives.GeneralCompetencies, "Objectives.GeneralCompetencies", null, errors);
                ScanPlaceholdersInList(plan.Objectives.Qualities, "Objectives.Qualities", null, errors);
                if (plan.Objectives.Competencies != null)
                {
                    foreach (var c in plan.Objectives.Competencies)
                    {
                        if (c != null) ScanPlaceholdersInText(c.Description, "Objectives.Competencies", null, errors);
                    }
                }
                if (plan.Objectives.Differentiation != null)
                {
                    ScanPlaceholdersInText(plan.Objectives.Differentiation.StrugglingStudents, "Objectives.Differentiation.StrugglingStudents", null, errors);
                    ScanPlaceholdersInText(plan.Objectives.Differentiation.AdvancedStudents, "Objectives.Differentiation.AdvancedStudents", null, errors);
                }
            }

            if (plan.Materials != null)
            {
                ScanPlaceholdersInList(plan.Materials.Teacher, "Materials.Teacher", null, errors);
                ScanPlaceholdersInList(plan.Materials.Students, "Materials.Students", null, errors);
            }

            if (plan.Activities != null)
            {
                foreach (var act in plan.Activities)
                {
                    if (act == null) continue;
                    ScanPlaceholdersInText(act.Title, "Activities.Title", act.Id, errors);
                    ScanPlaceholdersInText(act.Objective, "Activities.Objective", act.Id, errors);
                    ScanPlaceholdersInText(act.Organization, "Activities.Organization", act.Id, errors);
                    ScanPlaceholdersInText(act.TeacherActions, "Activities.TeacherActions", act.Id, errors);
                    ScanPlaceholdersInText(act.StudentActions, "Activities.StudentActions", act.Id, errors);
                    ScanPlaceholdersInList(act.Questions, "Activities.Questions", act.Id, errors);
                    ScanPlaceholdersInText(act.Product, "Activities.Product", act.Id, errors);
                    ScanPlaceholdersInText(act.Assessment, "Activities.Assessment", act.Id, errors);
                    ScanPlaceholdersInText(act.DifferentiationActions, "Activities.DifferentiationActions", act.Id, errors);
                }
            }

            ScanPlaceholdersInText(plan.PostLessonAdjustment, "PostLessonAdjustment", null, errors);

            return errors;
        }

        public static (bool IsValid, int Total, int Expected, QaIssue? Error) VerifyDuration(
            IReadOnlyList<LessonActivityDocument>? activities,
            int expectedDuration = 35)
        {
            var expected = expectedDuration > 0 ? expectedDuration : 35;
            var total = activities == null ? 0 : activities.Where(a => a != null).Sum(a => a.DurationMinutes);
            var hasNonPositive = activities != null && activities.Any(a => a != null && a.DurationMinutes <= 0);

            if (total != expected || hasNonPositive)
            {
                return (false, total, expected, new QaIssue
                {
                    Code = ErrorDurationMismatch,
                    Severity = "error",
                    Field = "Activities.DurationMinutes",
                    CanAutoRepair = activities != null && activities.Count > 0,
                    Message = $"Tổng thời lượng các hoạt động ({total} phút) không khớp với quy định ({expected} phút)."
                });
            }

            return (true, total, expected, null);
        }

        public static QaReport Validate(LessonPlanDocument? plan, QaContext? context = null)
        {
            var report = new QaReport();
            if (plan == null)
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Message = "Giáo án rỗng (null), không thể kiểm định.",
                    CanAutoRepair = false
                });
                report.NeedsAiRepair = true;
                return report;
            }

            var expectedDuration = ResolveExpectedDuration(plan, context);

            // 1. Required sections and GV/HS columns
            if (string.IsNullOrWhiteSpace(plan.Subject))
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "Subject",
                    CanAutoRepair = false,
                    Message = "Thiếu thông tin môn học."
                });
            }
            if (string.IsNullOrWhiteSpace(plan.LessonTitle))
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "LessonTitle",
                    CanAutoRepair = false,
                    Message = "Thiếu tên bài dạy."
                });
            }

            var hasAnyObjective = plan.Objectives != null &&
                                  ((plan.Objectives.Competencies != null && plan.Objectives.Competencies.Count > 0) ||
                                   (plan.Objectives.SpecificCompetencies != null && plan.Objectives.SpecificCompetencies.Count > 0) ||
                                   (plan.Objectives.GeneralCompetencies != null && plan.Objectives.GeneralCompetencies.Count > 0));
            if (!hasAnyObjective)
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "Objectives",
                    CanAutoRepair = false,
                    Message = "Thiếu mục I. Yêu cầu cần đạt (Năng lực đặc thù / Năng lực chung)."
                });
            }

            var hasAnyMaterial = plan.Materials != null &&
                                 ((plan.Materials.Teacher != null && plan.Materials.Teacher.Count > 0) ||
                                  (plan.Materials.Students != null && plan.Materials.Students.Count > 0));
            if (!hasAnyMaterial)
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "Materials",
                    CanAutoRepair = false,
                    Message = "Thiếu mục II. Đồ dùng dạy học (Giáo viên / Học sinh)."
                });
            }

            var activities = plan.Activities ?? new List<LessonActivityDocument>();
            if (activities.Count == 0)
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "Activities",
                    CanAutoRepair = false,
                    Message = "Thiếu mục III. Các hoạt động dạy học."
                });
            }
            else
            {
                for (var i = 0; i < activities.Count; i++)
                {
                    var act = activities[i];
                    if (act == null) continue;
                    var actId = !string.IsNullOrWhiteSpace(act.Id) ? act.Id : $"ACT-{i + 1}";
                    if (string.IsNullOrWhiteSpace(act.Title))
                    {
                        report.Errors.Add(new QaIssue
                        {
                            Code = ErrorMissingRequiredSection,
                            Severity = "error",
                            ActivityId = actId,
                            Field = "Activities.Title",
                            CanAutoRepair = false,
                            Message = $"Hoạt động {actId} thiếu tiêu đề."
                        });
                    }
                    if (string.IsNullOrWhiteSpace(act.TeacherActions))
                    {
                        report.Errors.Add(new QaIssue
                        {
                            Code = ErrorMissingTeacherColumn,
                            Severity = "error",
                            ActivityId = actId,
                            Field = "Activities.TeacherActions",
                            CanAutoRepair = false,
                            Message = $"Hoạt động \"{act.Title}\" thiếu cột Hoạt động của Giáo viên."
                        });
                    }
                    if (string.IsNullOrWhiteSpace(act.StudentActions))
                    {
                        report.Errors.Add(new QaIssue
                        {
                            Code = ErrorMissingStudentColumn,
                            Severity = "error",
                            ActivityId = actId,
                            Field = "Activities.StudentActions",
                            CanAutoRepair = false,
                            Message = $"Hoạt động \"{act.Title}\" thiếu cột Hoạt động của Học sinh."
                        });
                    }
                }
            }

            if (string.IsNullOrWhiteSpace(plan.PostLessonAdjustment))
            {
                report.Errors.Add(new QaIssue
                {
                    Code = ErrorMissingRequiredSection,
                    Severity = "error",
                    Field = "PostLessonAdjustment",
                    CanAutoRepair = true,
                    Message = "Thiếu mục IV. Điều chỉnh sau bài dạy."
                });
            }

            // 2. Generic phrases
            var genericErrors = CheckGenericPedagogicalPhrases(plan);
            report.Errors.AddRange(genericErrors);

            // 3. Arithmetic validation
            var mathErrors = VerifyMathCalculationsInPlan(plan);
            report.Errors.AddRange(mathErrors);

            // 4. Placeholder leakage
            var placeholderErrors = CheckPlaceholderLeakage(plan);
            report.Errors.AddRange(placeholderErrors);

            // 5. Duration validation
            var durCheck = VerifyDuration(activities, expectedDuration);
            if (!durCheck.IsValid && durCheck.Error != null)
            {
                report.Errors.Add(durCheck.Error);
            }

            // 6. Multi-part duplication & continuity check
            var dupErrors = CheckPreviousPartDuplication(plan, context, out var continuityWarnings);
            report.Errors.AddRange(dupErrors);
            report.Warnings.AddRange(continuityWarnings);

            // 7. Differentiation warning
            var diff = plan.Objectives?.Differentiation;
            var hasStruggling = !string.IsNullOrWhiteSpace(diff?.StrugglingStudents) && diff!.StrugglingStudents.Trim().Length > 5;
            var hasAdvanced = !string.IsNullOrWhiteSpace(diff?.AdvancedStudents) && diff!.AdvancedStudents.Trim().Length > 5;
            if (!hasStruggling || !hasAdvanced)
            {
                report.Warnings.Add(new QaIssue
                {
                    Code = WarningDifferentiationInsufficient,
                    Severity = "warning",
                    Field = "Objectives.Differentiation",
                    Message = "Kế hoạch bài dạy chưa có chỉ dẫn phân hóa đầy đủ cho học sinh cần hỗ trợ và học sinh khá giỏi."
                });
            }

            // 8. Objective linkage warning
            if (plan.Objectives?.Competencies != null && plan.Objectives.Competencies.Count > 0)
            {
                var referenced = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (var act in activities)
                {
                    if (act?.ObjectiveIds == null) continue;
                    foreach (var oid in act.ObjectiveIds)
                    {
                        if (!string.IsNullOrWhiteSpace(oid)) referenced.Add(oid.Trim());
                    }
                }

                foreach (var comp in plan.Objectives.Competencies)
                {
                    if (comp != null && !string.IsNullOrWhiteSpace(comp.Id) && !referenced.Contains(comp.Id.Trim()))
                    {
                        report.Warnings.Add(new QaIssue
                        {
                            Code = WarningUncoveredObjective,
                            Severity = "warning",
                            Field = "Objectives.Competencies",
                            Message = $"Mục tiêu {comp.Id} chưa được hoạt động nào giải quyết."
                        });
                    }
                }
            }

            // 9. Math operator spacing normalization warning (if not yet normalized)
            if (HasUnnormalizedText(plan))
            {
                report.Warnings.Add(new QaIssue
                {
                    Code = WarningSpacingNormalization,
                    Severity = "warning",
                    CanAutoRepair = true,
                    Message = "Nội dung có khoảng trắng hoặc ký hiệu phép tính chưa chuẩn hóa."
                });
            }

            report.Passed = report.Errors.Count == 0;
            report.NeedsAiRepair = !report.Passed && report.Errors.Any(e => !e.CanAutoRepair);
            report.Stats = new QaStats
            {
                ActivityCount = activities.Count,
                TotalDuration = durCheck.Total,
                ExpectedDuration = durCheck.Expected,
                GenericErrorsCount = genericErrors.Count,
                ArithmeticErrorsCount = mathErrors.Count,
                PlaceholderErrorsCount = placeholderErrors.Count,
                DuplicationErrorsCount = dupErrors.Count
            };

            return report;
        }

        public static List<string> AutoNormalize(LessonPlanDocument? plan)
        {
            var fixes = new List<string>();
            if (plan == null) return fixes;

            var cleanTitle = NormalizeSingleLine(plan.LessonTitle);
            if (!string.Equals(plan.LessonTitle, cleanTitle, StringComparison.Ordinal))
            {
                plan.LessonTitle = cleanTitle;
                fixes.Add("Normalized LessonTitle spacing");
            }

            if (plan.Objectives != null)
            {
                NormalizeStringList(plan.Objectives.GeneralCompetencies, "Objectives.GeneralCompetencies", fixes);
                NormalizeStringList(plan.Objectives.SpecificCompetencies, "Objectives.SpecificCompetencies", fixes);
                NormalizeStringList(plan.Objectives.Qualities, "Objectives.Qualities", fixes);
                if (plan.Objectives.Competencies != null)
                {
                    foreach (var comp in plan.Objectives.Competencies)
                    {
                        if (comp == null) continue;
                        var norm = TeacherUtils.NormalizeLessonContentText(comp.Description);
                        if (!string.Equals(comp.Description, norm, StringComparison.Ordinal))
                        {
                            comp.Description = norm;
                            fixes.Add($"Normalized {comp.Id} description");
                        }
                    }
                }
                if (plan.Objectives.Differentiation != null)
                {
                    var s = TeacherUtils.NormalizeLessonContentText(plan.Objectives.Differentiation.StrugglingStudents);
                    if (!string.Equals(plan.Objectives.Differentiation.StrugglingStudents, s, StringComparison.Ordinal))
                    {
                        plan.Objectives.Differentiation.StrugglingStudents = s;
                        fixes.Add("Normalized Differentiation.StrugglingStudents");
                    }
                    var a = TeacherUtils.NormalizeLessonContentText(plan.Objectives.Differentiation.AdvancedStudents);
                    if (!string.Equals(plan.Objectives.Differentiation.AdvancedStudents, a, StringComparison.Ordinal))
                    {
                        plan.Objectives.Differentiation.AdvancedStudents = a;
                        fixes.Add("Normalized Differentiation.AdvancedStudents");
                    }
                }

                SyncObjectivesRepresentations(plan.Objectives);
            }

            if (plan.Materials != null)
            {
                NormalizeStringList(plan.Materials.Teacher, "Materials.Teacher", fixes);
                NormalizeStringList(plan.Materials.Students, "Materials.Students", fixes);
            }

            if (plan.Activities != null)
            {
                for (var i = 0; i < plan.Activities.Count; i++)
                {
                    var act = plan.Activities[i];
                    if (act == null) continue;
                    var actId = !string.IsNullOrWhiteSpace(act.Id) ? act.Id : $"ACT-{i + 1}";

                    act.Title = NormalizeField(act.Title, $"{actId}.Title", fixes);
                    act.Objective = NormalizeField(act.Objective, $"{actId}.Objective", fixes);
                    act.Organization = NormalizeField(act.Organization, $"{actId}.Organization", fixes);
                    act.TeacherActions = NormalizeField(act.TeacherActions, $"{actId}.TeacherActions", fixes);
                    act.StudentActions = NormalizeField(act.StudentActions, $"{actId}.StudentActions", fixes);
                    act.Product = NormalizeField(act.Product, $"{actId}.Product", fixes);
                    act.Assessment = NormalizeField(act.Assessment, $"{actId}.Assessment", fixes);
                    act.DifferentiationActions = NormalizeField(act.DifferentiationActions, $"{actId}.DifferentiationActions", fixes);
                    NormalizeStringList(act.Questions, $"{actId}.Questions", fixes);
                }
            }

            if (!string.IsNullOrWhiteSpace(plan.PostLessonAdjustment))
            {
                var normAdj = TeacherUtils.NormalizeLessonContentText(plan.PostLessonAdjustment);
                if (!string.Equals(plan.PostLessonAdjustment, normAdj, StringComparison.Ordinal))
                {
                    plan.PostLessonAdjustment = normAdj;
                    fixes.Add("Normalized PostLessonAdjustment");
                }
            }

            return fixes;
        }

        /// <summary>
        /// Runs AutoNormalize + up to 2 deterministic auto-repair rounds and returns the final QaReport.
        /// </summary>
        public static QaReport ValidateAndRepair(LessonPlanDocument plan, QaContext? context = null, int maxRounds = 2)
        {
            if (plan == null) throw new ArgumentNullException(nameof(plan));
            var appliedFixes = new List<string>();
            appliedFixes.AddRange(AutoNormalize(plan));

            var qaReport = Validate(plan, context);
            var rounds = 0;

            while (!qaReport.Passed && rounds < Math.Max(0, maxRounds))
            {
                var beforeSig = BuildErrorSignature(qaReport.Errors);
                var roundFixes = ApplyDeterministicRepairs(plan, qaReport, context);
                rounds++;

                if (roundFixes.Count > 0)
                {
                    appliedFixes.AddRange(roundFixes);
                }

                var normFixes = AutoNormalize(plan);
                if (normFixes.Count > 0)
                {
                    appliedFixes.AddRange(normFixes);
                }

                qaReport = Validate(plan, context);
                var afterSig = BuildErrorSignature(qaReport.Errors);
                if (!qaReport.Passed && string.Equals(beforeSig, afterSig, StringComparison.Ordinal))
                {
                    break;
                }
            }

            qaReport.RepairRoundsExecuted = rounds;
            qaReport.AppliedAutoFixes = appliedFixes.Distinct(StringComparer.Ordinal).ToList();
            qaReport.NeedsAiRepair = !qaReport.Passed;
            return qaReport;
        }

        public static List<string> ApplyDeterministicRepairs(LessonPlanDocument plan, QaReport qaReport, QaContext? context = null)
        {
            var fixes = new List<string>();
            if (plan == null || qaReport == null) return fixes;

            var hasGeneric = qaReport.Errors.Any(e => e.Code == ErrorGenericPhrase);
            var mathErrors = qaReport.Errors.Where(e => e.Code == ErrorArithmeticMismatch && e.CanAutoRepair).ToList();
            var hasDuration = qaReport.Errors.Any(e => e.Code == ErrorDurationMismatch);
            var hasMissingAdj = qaReport.Errors.Any(e => e.Code == ErrorMissingRequiredSection && e.Field == "PostLessonAdjustment");

            if (hasGeneric)
            {
                ReplaceGenericPhrasesInPlan(plan, fixes);
            }

            if (mathErrors.Count > 0)
            {
                RepairDeterministicMathErrors(plan, mathErrors, fixes);
            }

            if (hasDuration && plan.Activities != null && plan.Activities.Count > 0)
            {
                var expected = ResolveExpectedDuration(plan, context);
                NormalizeActivityDurations(plan.Activities, expected);
                plan.DurationMinutes = expected;
                fixes.Add($"Adjusted activity durations to exact total {expected} minutes");
            }

            if (hasMissingAdj)
            {
                var dotLine = new string('.', 95);
                plan.PostLessonAdjustment = dotLine + "\n" + dotLine;
                fixes.Add("Restored default PostLessonAdjustment dotted lines");
            }

            return fixes;
        }

        public static string ReplaceGenericPhrasesInText(string? text)
        {
            if (string.IsNullOrEmpty(text)) return string.Empty;
            var current = text!;
            foreach (var rule in BlacklistedGenericPatterns)
            {
                current = rule.Pattern.Replace(current, rule.Replacement);
            }
            return current;
        }

        private static void ReplaceGenericPhrasesInPlan(LessonPlanDocument plan, List<string> fixes)
        {
            if (plan.Objectives != null)
            {
                ReplaceGenericInList(plan.Objectives.GeneralCompetencies, "Objectives.GeneralCompetencies", fixes);
                ReplaceGenericInList(plan.Objectives.SpecificCompetencies, "Objectives.SpecificCompetencies", fixes);
                ReplaceGenericInList(plan.Objectives.Qualities, "Objectives.Qualities", fixes);
                if (plan.Objectives.Competencies != null)
                {
                    foreach (var comp in plan.Objectives.Competencies)
                    {
                        if (comp == null) continue;
                        var updated = TeacherUtils.NormalizeLessonContentText(ReplaceGenericPhrasesInText(comp.Description));
                        if (!string.Equals(comp.Description, updated, StringComparison.Ordinal))
                        {
                            comp.Description = updated;
                            fixes.Add($"Replaced generic phrase in {comp.Id}");
                        }
                    }
                }
            }

            if (plan.Activities != null)
            {
                foreach (var act in plan.Activities)
                {
                    if (act == null) continue;
                    var t = TeacherUtils.NormalizeLessonContentText(ReplaceGenericPhrasesInText(act.TeacherActions));
                    if (!string.Equals(act.TeacherActions, t, StringComparison.Ordinal))
                    {
                        act.TeacherActions = t;
                        fixes.Add($"Replaced generic phrase in {act.Id}.TeacherActions");
                    }

                    var s = TeacherUtils.NormalizeLessonContentText(ReplaceGenericPhrasesInText(act.StudentActions));
                    if (!string.Equals(act.StudentActions, s, StringComparison.Ordinal))
                    {
                        act.StudentActions = s;
                        fixes.Add($"Replaced generic phrase in {act.Id}.StudentActions");
                    }

                    var p = TeacherUtils.NormalizeLessonContentText(ReplaceGenericPhrasesInText(act.Product));
                    if (!string.Equals(act.Product, p, StringComparison.Ordinal))
                    {
                        act.Product = p;
                        fixes.Add($"Replaced generic phrase in {act.Id}.Product");
                    }
                }
            }
        }

        private static void RepairDeterministicMathErrors(LessonPlanDocument plan, List<QaIssue> mathErrors, List<string> fixes)
        {
            foreach (var err in mathErrors)
            {
                if (string.IsNullOrWhiteSpace(err.Expression) || string.IsNullOrWhiteSpace(err.ExpectedResult)) continue;

                var fixedExpr = Regex.Replace(err.Expression!, @"=\s*\d+(?:[.,]\d+)?$", $"= {err.ExpectedResult}");
                var pattern = new Regex(Regex.Escape(err.Expression!), RegexOptions.Compiled);

                if (plan.Activities != null)
                {
                    foreach (var act in plan.Activities)
                    {
                        if (act == null) continue;
                        if (!string.IsNullOrEmpty(err.ActivityId) && !string.Equals(act.Id, err.ActivityId, StringComparison.Ordinal)) continue;

                        act.TeacherActions = ReplaceMathInField(act.TeacherActions, pattern, fixedExpr, err.Expression!, $"{act.Id}.TeacherActions", fixes);
                        act.StudentActions = ReplaceMathInField(act.StudentActions, pattern, fixedExpr, err.Expression!, $"{act.Id}.StudentActions", fixes);
                        act.Product = ReplaceMathInField(act.Product, pattern, fixedExpr, err.Expression!, $"{act.Id}.Product", fixes);
                        act.Assessment = ReplaceMathInField(act.Assessment, pattern, fixedExpr, err.Expression!, $"{act.Id}.Assessment", fixes);
                        act.DifferentiationActions = ReplaceMathInField(act.DifferentiationActions, pattern, fixedExpr, err.Expression!, $"{act.Id}.DifferentiationActions", fixes);
                        if (act.Questions != null)
                        {
                            for (var i = 0; i < act.Questions.Count; i++)
                            {
                                act.Questions[i] = ReplaceMathInField(act.Questions[i], pattern, fixedExpr, err.Expression!, $"{act.Id}.Questions[{i}]", fixes);
                            }
                        }
                    }
                }
            }
        }

        private static string ReplaceMathInField(string? value, Regex pattern, string fixedExpr, string originalExpr, string fieldName, List<string> fixes)
        {
            if (string.IsNullOrEmpty(value)) return string.Empty;
            var updated = pattern.Replace(value!, fixedExpr);
            if (!string.Equals(updated, value, StringComparison.Ordinal))
            {
                fixes.Add($"Fixed arithmetic in {fieldName}: {originalExpr} -> {fixedExpr}");
                return TeacherUtils.NormalizeLessonContentText(updated);
            }
            return value!;
        }

        private static void NormalizeActivityDurations(List<LessonActivityDocument> activities, int expected)
        {
            var count = activities.Count;
            if (count == 0) return;

            var currentSum = activities.Sum(a => a.DurationMinutes > 0 ? a.DurationMinutes : 1);
            if (currentSum <= 0) currentSum = count;

            var allocated = 0;
            for (var i = 0; i < count; i++)
            {
                var act = activities[i];
                if (i == count - 1)
                {
                    act.DurationMinutes = Math.Max(1, expected - allocated);
                }
                else
                {
                    var remainingSlots = count - 1 - i;
                    var maxAllowed = Math.Max(1, expected - allocated - remainingSlots);
                    var currentDur = act.DurationMinutes > 0 ? act.DurationMinutes : 1;
                    var scaled = (int)Math.Round(((double)currentDur / currentSum) * expected, MidpointRounding.AwayFromZero);
                    scaled = Math.Min(maxAllowed, Math.Max(1, scaled));
                    act.DurationMinutes = scaled;
                    allocated += scaled;
                }
            }

            var drift = expected - activities.Sum(a => a.DurationMinutes);
            for (var i = count - 1; i >= 0 && drift != 0; i--)
            {
                if (drift > 0)
                {
                    activities[i].DurationMinutes += drift;
                    drift = 0;
                }
                else if (activities[i].DurationMinutes > 1)
                {
                    var take = Math.Min(activities[i].DurationMinutes - 1, -drift);
                    activities[i].DurationMinutes -= take;
                    drift += take;
                }
            }
        }

        private static void ScanGenericInList(IEnumerable<string>? items, string field, string? activityId, List<QaIssue> errors)
        {
            if (items == null) return;
            foreach (var item in items)
            {
                ScanGenericInText(item, field, activityId, errors);
            }
        }

        private static void ScanGenericInText(string? text, string field, string? activityId, List<QaIssue> errors, string? activityLabel = null)
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            foreach (var rule in BlacklistedGenericPatterns)
            {
                if (rule.Pattern.IsMatch(text!))
                {
                    var label = !string.IsNullOrWhiteSpace(activityLabel) ? $"Hoạt động \"{activityLabel}\"" : field;
                    errors.Add(new QaIssue
                    {
                        Code = ErrorGenericPhrase,
                        Severity = "error",
                        ActivityId = activityId,
                        Field = field,
                        Phrase = rule.Phrase,
                        CanAutoRepair = true,
                        Message = $"{label} chứa khẩu lệnh chung chung cấm dùng: \"{rule.Phrase}\". Phải cụ thể hóa hành động thực tế."
                    });
                }
            }
        }

        private static void ScanMathInList(IEnumerable<string>? items, string field, string? activityId, List<QaIssue> errors)
        {
            if (items == null) return;
            foreach (var item in items)
            {
                ScanMathInText(item, field, activityId, errors);
            }
        }

        private static void ScanMathInText(string? text, string field, string? activityId, List<QaIssue> errors)
        {
            if (string.IsNullOrWhiteSpace(text)) return;

            var masked = DateMaskRegex.Replace(text!, m => new string('_', m.Length));
            foreach (Match match in EquationRegex.Matches(masked))
            {
                var aStr = match.Groups[1].Value;
                var op = match.Groups[2].Value;
                var bStr = match.Groups[3].Value;
                var cStr = match.Groups[4].Value;

                // Ignore colon punctuation after Vietnamese labels like "Bài 1: 5 = 2 + 3" or "Câu 1: 3 = ..."
                if (op == ":")
                {
                    var prefix = masked.Substring(0, match.Index);
                    if (LabelPrefixBeforeColonRegex.IsMatch(prefix))
                    {
                        continue;
                    }
                }

                if (!TryParseDecimal(aStr, out var a) || !TryParseDecimal(bStr, out var b) || !TryParseDecimal(cStr, out var c))
                {
                    continue;
                }

                var hasComma = match.Value.IndexOf(',') >= 0;

                // Handle primary school Euclidean division with remainder: e.g. 17 : 3 = 5 (dư 2)
                if (op == ":" || op == "/" || op == "÷")
                {
                    var trailing = masked.Substring(match.Index + match.Length);
                    var remMatch = RemainderTrailingRegex.Match(trailing);
                    if (remMatch.Success && decimal.TryParse(remMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var rem))
                    {
                        if (b == 0m)
                        {
                            errors.Add(new QaIssue
                            {
                                Code = ErrorArithmeticMismatch,
                                Severity = "error",
                                ActivityId = activityId,
                                Field = field,
                                Expression = match.Value,
                                CanAutoRepair = false,
                                Message = $"Phép chia cho 0 không hợp lệ: \"{match.Value}\"."
                            });
                        }
                        else if (a != b * c + rem || rem < 0m || rem >= b)
                        {
                            var q = Math.Floor(a / b);
                            var r = a - q * b;
                            errors.Add(new QaIssue
                            {
                                Code = ErrorArithmeticMismatch,
                                Severity = "error",
                                ActivityId = activityId,
                                Field = field,
                                Expression = match.Value,
                                ExpectedResult = FormatDecimal(q, hasComma),
                                CanAutoRepair = false,
                                Message = $"Phát hiện phép chia có dư sai: \"{match.Value}{remMatch.Value}\". Kết quả đúng phải là {FormatDecimal(q, hasComma)} (dư {FormatDecimal(r, hasComma)})."
                            });
                        }
                        continue;
                    }
                }

                decimal? expected = null;
                var deterministic = true;

                if (op == "+")
                {
                    expected = a + b;
                }
                else if (op == "-" || op == "−")
                {
                    expected = a - b;
                    if (expected.Value < 0m) deterministic = false;
                }
                else if (op == "*" || op == "x" || op == "X" || op == "×")
                {
                    expected = a * b;
                }
                else if (op == ":" || op == "/" || op == "÷")
                {
                    if (b == 0m)
                    {
                        errors.Add(new QaIssue
                        {
                            Code = ErrorArithmeticMismatch,
                            Severity = "error",
                            ActivityId = activityId,
                            Field = field,
                            Expression = match.Value,
                            CanAutoRepair = false,
                            Message = $"Phép chia cho 0 không hợp lệ: \"{match.Value}\"."
                        });
                        continue;
                    }

                    var quotient = a / b;
                    var rounded4 = Math.Round(quotient, 4, MidpointRounding.AwayFromZero);
                    expected = quotient;
                    if (a != b * rounded4)
                    {
                        // Non-terminating decimal division (e.g., 10 / 3 = 4) -> let AI clarify
                        deterministic = false;
                    }
                }

                if (expected.HasValue && Math.Abs(expected.Value - c) > 0.0001m)
                {
                    var expectedFormatted = FormatDecimal(Math.Round(expected.Value, 6, MidpointRounding.AwayFromZero), hasComma);
                    errors.Add(new QaIssue
                    {
                        Code = ErrorArithmeticMismatch,
                        Severity = "error",
                        ActivityId = activityId,
                        Field = field,
                        Expression = match.Value,
                        ExpectedResult = expectedFormatted,
                        CanAutoRepair = deterministic,
                        Message = $"Phát hiện phép tính toán học sai: \"{match.Value}\". Kết quả đúng phải là {expectedFormatted}."
                    });
                }
            }
        }

        private static void ScanPlaceholdersInList(IEnumerable<string>? items, string field, string? activityId, List<QaIssue> errors)
        {
            if (items == null) return;
            foreach (var item in items)
            {
                ScanPlaceholdersInText(item, field, activityId, errors);
            }
        }

        private static void ScanPlaceholdersInText(string? text, string field, string? activityId, List<QaIssue> errors)
        {
            if (string.IsNullOrWhiteSpace(text)) return;
            var source = text!;

            CheckRegexPlaceholder(PlaceholderTokenRegex, source, field, activityId, errors);
            CheckRegexPlaceholder(MustachePlaceholderRegex, source, field, activityId, errors);
            CheckRegexPlaceholder(BracketPlaceholderRegex, source, field, activityId, errors);
        }

        private static void CheckRegexPlaceholder(Regex regex, string text, string field, string? activityId, List<QaIssue> errors)
        {
            foreach (Match m in regex.Matches(text))
            {
                errors.Add(new QaIssue
                {
                    Code = ErrorPlaceholderLeakage,
                    Severity = "error",
                    ActivityId = activityId,
                    Field = field,
                    Phrase = m.Value,
                    CanAutoRepair = false,
                    Message = $"Phát hiện placeholder chưa điền \"{m.Value}\" trong mục {field}."
                });
            }
        }

        private static List<QaIssue> CheckPreviousPartDuplication(
            LessonPlanDocument plan,
            QaContext? context,
            out List<QaIssue> warnings)
        {
            var errors = new List<QaIssue>();
            warnings = new List<QaIssue>();

            var seqIdx = context?.BlueprintNode?.SequenceIndex ?? plan.BlueprintRef?.SequenceIndex ?? 1;
            var prevParts = context?.PreviousParts;

            if (seqIdx > 1 && string.IsNullOrWhiteSpace(plan.BlueprintRef?.ContinuityDirective))
            {
                warnings.Add(new QaIssue
                {
                    Code = WarningContinuityMissing,
                    Severity = "warning",
                    Field = "BlueprintRef.ContinuityDirective",
                    Message = $"Tiết nối tiếp (T{seqIdx}) chưa có chỉ dẫn liên kết với tiết trước."
                });
            }

            if (prevParts == null || prevParts.Count == 0 || plan.Activities == null || plan.Activities.Count == 0)
            {
                return errors;
            }

            var currentCorpus = string.Join("\n", plan.Activities.Select(a =>
                $"{a?.TeacherActions ?? string.Empty}\n{a?.StudentActions ?? string.Empty}\n{a?.Product ?? string.Empty}"));
            var normalizedCurrentCorpus = NormalizeComparisonText(currentCorpus);
            var currentTokens = TokenizeSignificant(normalizedCurrentCorpus);

            foreach (var prev in prevParts)
            {
                if (prev == null) continue;
                var prevCorpus = string.Join("\n", new[] { prev.ActivityBodyCorpus ?? string.Empty, prev.Summary ?? string.Empty });
                if (string.IsNullOrWhiteSpace(prevCorpus)) continue;

                // 1. Check verbatim sentence duplication (>= 25 chars)
                var prevSentences = SplitSentencesForDuplicationCheck(prevCorpus);
                var foundVerbatim = false;
                foreach (var sentence in prevSentences)
                {
                    if (normalizedCurrentCorpus.IndexOf(sentence, StringComparison.Ordinal) >= 0)
                    {
                        errors.Add(new QaIssue
                        {
                            Code = ErrorPreviousPartDuplication,
                            Severity = "error",
                            Field = "Activities",
                            Phrase = sentence,
                            CanAutoRepair = false,
                            Message = $"Nội dung tiết {plan.LessonPart ?? $"T{seqIdx}"} lặp lại nguyên văn phần đã dạy ở {prev.LessonPart}: \"{sentence}\"."
                        });
                        foundVerbatim = true;
                        break;
                    }
                }

                if (foundVerbatim) continue;

                // 2. Check high lexical overlap (Jaccard >= 0.72) across significant body tokens
                var overlapSource = !string.IsNullOrWhiteSpace(prev.ActivityBodyCorpus) ? prev.ActivityBodyCorpus : prevCorpus;
                var prevTokens = TokenizeSignificant(NormalizeComparisonText(overlapSource));
                if (prevTokens.Count >= 8 && currentTokens.Count >= 8)
                {
                    var intersection = prevTokens.Count(t => currentTokens.Contains(t));
                    var union = prevTokens.Count + currentTokens.Count - intersection;
                    var jaccard = union > 0 ? (double)intersection / union : 0.0;
                    if (jaccard >= 0.72)
                    {
                        errors.Add(new QaIssue
                        {
                            Code = ErrorPreviousPartDuplication,
                            Severity = "error",
                            Field = "Activities",
                            CanAutoRepair = false,
                            Message = $"Nội dung hoạt động của tiết {plan.LessonPart ?? $"T{seqIdx}"} trùng lặp cao ({Math.Round(jaccard * 100)}%) với phần trước ({prev.LessonPart})."
                        });
                    }
                }
            }

            return errors;
        }

        private static bool HasUnnormalizedText(LessonPlanDocument plan)
        {
            if (plan.Activities == null) return false;
            foreach (var act in plan.Activities)
            {
                if (act == null) continue;
                if (!string.IsNullOrEmpty(act.TeacherActions) &&
                    !string.Equals(act.TeacherActions, TeacherUtils.NormalizeLessonContentText(act.TeacherActions), StringComparison.Ordinal))
                    return true;
                if (!string.IsNullOrEmpty(act.StudentActions) &&
                    !string.Equals(act.StudentActions, TeacherUtils.NormalizeLessonContentText(act.StudentActions), StringComparison.Ordinal))
                    return true;
                if (!string.IsNullOrEmpty(act.Product) &&
                    !string.Equals(act.Product, TeacherUtils.NormalizeLessonContentText(act.Product), StringComparison.Ordinal))
                    return true;
            }
            return false;
        }

        private static int ResolveExpectedDuration(LessonPlanDocument plan, QaContext? context)
        {
            if (context?.ExpectedDurationMinutes is int exp && exp > 0) return exp;

            if (context?.Profile != null)
            {
                if (!string.IsNullOrWhiteSpace(plan.LessonType) &&
                    context.Profile.DurationByType != null &&
                    context.Profile.DurationByType.TryGetValue(plan.LessonType, out var typeDur) &&
                    typeDur > 0)
                {
                    return typeDur;
                }
                if (context.Profile.DefaultDuration > 0)
                {
                    return context.Profile.DefaultDuration;
                }
            }

            return plan.DurationMinutes > 0 ? plan.DurationMinutes : 35;
        }

        private static void NormalizeStringList(List<string>? list, string field, List<string> fixes)
        {
            if (list == null) return;
            for (var i = 0; i < list.Count; i++)
            {
                var orig = list[i] ?? string.Empty;
                var norm = TeacherUtils.NormalizeLessonContentText(orig);
                if (!string.Equals(orig, norm, StringComparison.Ordinal))
                {
                    list[i] = norm;
                    fixes.Add($"Normalized {field}[{i}]");
                }
            }
        }

        private static void ReplaceGenericInList(List<string>? list, string field, List<string> fixes)
        {
            if (list == null) return;
            for (var i = 0; i < list.Count; i++)
            {
                var orig = list[i] ?? string.Empty;
                var updated = TeacherUtils.NormalizeLessonContentText(ReplaceGenericPhrasesInText(orig));
                if (!string.Equals(orig, updated, StringComparison.Ordinal))
                {
                    list[i] = updated;
                    fixes.Add($"Replaced generic phrase in {field}[{i}]");
                }
            }
        }

        private static string NormalizeField(string? value, string fieldName, List<string> fixes)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            var norm = TeacherUtils.NormalizeLessonContentText(value);
            if (!string.Equals(value, norm, StringComparison.Ordinal))
            {
                fixes.Add($"Normalized {fieldName}");
            }
            return norm;
        }

        private static string NormalizeSingleLine(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return string.Empty;
            var norm = TeacherUtils.NormalizeLessonContentText(value);
            return Regex.Replace(norm, @"\s*\n+\s*", " ").Trim();
        }

        private static void SyncObjectivesRepresentations(LessonObjectivesDocument objectives)
        {
            if (objectives.Competencies.Count == 0)
            {
                var idx = 1;
                foreach (var s in objectives.SpecificCompetencies)
                {
                    if (!string.IsNullOrWhiteSpace(s))
                    {
                        objectives.Competencies.Add(new LessonCompetencyItem { Id = $"OBJ-{idx++}", Category = "specific", Description = s });
                    }
                }
                foreach (var g in objectives.GeneralCompetencies)
                {
                    if (!string.IsNullOrWhiteSpace(g))
                    {
                        objectives.Competencies.Add(new LessonCompetencyItem { Id = $"OBJ-{idx++}", Category = "general", Description = g });
                    }
                }
            }
            else
            {
                if (objectives.SpecificCompetencies.Count == 0)
                {
                    foreach (var c in objectives.Competencies)
                    {
                        if (string.Equals(c.Category, "specific", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(c.Description))
                        {
                            objectives.SpecificCompetencies.Add(c.Description);
                        }
                    }
                }
                if (objectives.GeneralCompetencies.Count == 0)
                {
                    foreach (var c in objectives.Competencies)
                    {
                        if (string.Equals(c.Category, "general", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(c.Description))
                        {
                            objectives.GeneralCompetencies.Add(c.Description);
                        }
                    }
                }
            }
        }

        private static bool TryParseDecimal(string raw, out decimal value)
        {
            var invariant = raw.Replace(',', '.');
            return decimal.TryParse(invariant, NumberStyles.Number, CultureInfo.InvariantCulture, out value);
        }

        private static string FormatDecimal(decimal val, bool useComma)
        {
            var str = val.ToString("0.########", CultureInfo.InvariantCulture);
            return useComma ? str.Replace('.', ',') : str;
        }

        private static string BuildErrorSignature(List<QaIssue> errors)
        {
            return string.Join("|", errors.Select(e => $"{e.Code}:{e.ActivityId ?? string.Empty}:{e.Message}"));
        }

        private static string NormalizeComparisonText(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return string.Empty;
            var lower = text!.Trim().ToLowerInvariant();
            return Regex.Replace(lower, @"\s+", " ");
        }

        private static List<string> SplitSentencesForDuplicationCheck(string corpus)
        {
            var list = new List<string>();
            var parts = Regex.Split(corpus, @"[\n.;!?]+");
            foreach (var p in parts)
            {
                var norm = NormalizeComparisonText(p);
                if (norm.Length >= 25)
                {
                    list.Add(norm);
                }
            }
            return list;
        }

        private static HashSet<string> TokenizeSignificant(string normalizedText)
        {
            var tokens = new HashSet<string>(StringComparer.Ordinal);
            if (string.IsNullOrWhiteSpace(normalizedText)) return tokens;
            foreach (Match m in Regex.Matches(normalizedText, @"[\p{L}\p{N}]{3,}"))
            {
                tokens.Add(m.Value);
            }
            return tokens;
        }
    }
}
