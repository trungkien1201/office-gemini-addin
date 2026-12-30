using System;
using System.Collections.Generic;
using System.Linq;

namespace AiOffice.Core.Teacher.Templates
{
    /// <summary>
    /// Validates template analysis results, coverage of canonical KHBD sections (I-IV),
    /// confidence bounds, reference integrity, and warnings.
    /// Exact C# port of templateAnalyzerQa.js (Section 25 Template QA invariants).
    /// </summary>
    public static class TemplateAnalyzerQa
    {
        public static TemplateQaResult Validate(WordTemplateAnalysis? analysis)
        {
            if (analysis == null)
            {
                return new TemplateQaResult
                {
                    IsValid = false,
                    FatalErrors = new List<TemplateIssue>
                    {
                        new TemplateIssue { Code = "INVALID_DOCX", Message = "Kết quả phân tích mẫu không tồn tại." }
                    },
                    Warnings = new List<TemplateIssue>(),
                    NeedsReview = true,
                    CoverageScore = 0.0,
                    MissingSections = new List<string> { "requirements", "materials", "activities", "adjustments" }
                };
            }

            return ValidateCore(
                analysis.Paragraphs,
                analysis.Tables,
                analysis.Mappings,
                analysis.ScoredTables,
                analysis.DetectedSections,
                analysis.ActivitySubheadings,
                analysis.FatalErrors);
        }

        public static TemplateQaResult Validate(
            TemplateStructure? structure,
            TemplateMappingResult? mappingResult,
            string? layoutMode = null)
        {
            if (structure == null || mappingResult == null)
            {
                return Validate(null);
            }

            return ValidateCore(
                structure.Paragraphs,
                structure.Tables,
                mappingResult.Mappings,
                mappingResult.ScoredTables,
                structure.DetectedSections,
                structure.ActivitySubheadings,
                existingFatalErrors: null);
        }

        private static TemplateQaResult ValidateCore(
            IReadOnlyList<DocxParagraphInfo>? paragraphs,
            IReadOnlyList<DocxTableInfo>? tables,
            TemplateMappings? mappings,
            IReadOnlyList<TableScoreInfo>? scoredTables,
            DetectedSectionsInfo? detectedSections,
            IReadOnlyList<ActivitySubheadingInfo>? activitySubheadings,
            IReadOnlyList<TemplateIssue>? existingFatalErrors)
        {
            var fatalErrors = new List<TemplateIssue>();
            var warnings = new List<TemplateIssue>();

            if (existingFatalErrors != null && existingFatalErrors.Count > 0)
            {
                fatalErrors.AddRange(existingFatalErrors);
            }

            var paraList = paragraphs ?? Array.Empty<DocxParagraphInfo>();
            var tableList = tables ?? Array.Empty<DocxTableInfo>();
            var map = mappings ?? new TemplateMappings();
            var scored = scoredTables ?? Array.Empty<TableScoreInfo>();

            if (paraList.Count == 0 && tableList.Count == 0)
            {
                fatalErrors.Add(new TemplateIssue
                {
                    Code = "NO_USABLE_STRUCTURE",
                    Message = "Tệp Word không chứa đoạn văn bản hoặc bảng biểu hợp lệ để phân tích."
                });
            }

            // Activity Table reference & column QA
            if (map.ActivityTable == null || !map.ActivityTable.TableIndex.HasValue)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "ACTIVITY_TABLE_NOT_FOUND",
                    Message = "Không tìm thấy bảng tiến trình/hoạt động dạy học (cần GV/HS) trong mẫu Word."
                });
            }
            else
            {
                var tIdx = map.ActivityTable.TableIndex.Value;
                if (tIdx < 0 || tIdx >= tableList.Count)
                {
                    fatalErrors.Add(new TemplateIssue
                    {
                        Code = "MAPPING_TABLE_OUT_OF_RANGE",
                        Message = $"Bảng hoạt động được chỉ định ({tIdx}) nằm ngoài phạm vi số bảng ({tableList.Count})."
                    });
                }
                else
                {
                    var tbl = tableList[tIdx];
                    if (!map.ActivityTable.PrototypeRowIndex.HasValue)
                    {
                        warnings.Add(new TemplateIssue
                        {
                            Code = "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND",
                            Message = "Không tìm thấy hàng mẫu hoạt động trong bảng tiến trình (bảng chỉ có hàng tiêu đề)."
                        });
                    }
                    else if (map.ActivityTable.PrototypeRowIndex.Value < 0 || map.ActivityTable.PrototypeRowIndex.Value >= tbl.RowCount)
                    {
                        warnings.Add(new TemplateIssue
                        {
                            Code = "MAPPING_ROW_OUT_OF_RANGE",
                            Message = $"Hàng mẫu ({map.ActivityTable.PrototypeRowIndex.Value}) nằm ngoài phạm vi hàng của bảng."
                        });
                    }

                    if (map.ActivityTable.HeaderRowIndex.HasValue &&
                        (map.ActivityTable.HeaderRowIndex.Value < 0 || map.ActivityTable.HeaderRowIndex.Value >= tbl.RowCount))
                    {
                        warnings.Add(new TemplateIssue
                        {
                            Code = "MAPPING_ROW_OUT_OF_RANGE",
                            Message = $"Hàng tiêu đề ({map.ActivityTable.HeaderRowIndex.Value}) nằm ngoài phạm vi hàng của bảng."
                        });
                    }

                    if (!map.ActivityTable.TeacherColumn.HasValue ||
                        !map.ActivityTable.StudentColumn.HasValue ||
                        map.ActivityTable.Confidence < 0.70)
                    {
                        warnings.Add(new TemplateIssue
                        {
                            Code = "ACTIVITY_COLUMNS_AMBIGUOUS",
                            Message = "Không xác định rõ ràng cột Giáo viên và Học sinh trong bảng hoạt động (độ tin cậy < 70%). Cần giáo viên đối soát."
                        });
                    }
                    else
                    {
                        if (map.ActivityTable.TeacherColumn.Value < 0 || map.ActivityTable.TeacherColumn.Value >= tbl.LogicalColumnCount)
                        {
                            warnings.Add(new TemplateIssue
                            {
                                Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                                Message = $"Cột Giáo viên ({map.ActivityTable.TeacherColumn.Value}) nằm ngoài phạm vi cột của bảng."
                            });
                        }
                        if (map.ActivityTable.StudentColumn.Value < 0 || map.ActivityTable.StudentColumn.Value >= tbl.LogicalColumnCount)
                        {
                            warnings.Add(new TemplateIssue
                            {
                                Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                                Message = $"Cột Học sinh ({map.ActivityTable.StudentColumn.Value}) nằm ngoài phạm vi cột của bảng."
                            });
                        }
                    }
                }
            }

            // Paragraph mapping bounds checks
            CheckParagraphBounds(map.LessonTitle, "lessonTitle", paraList.Count, warnings);
            CheckParagraphBounds(map.Subject, "subject", paraList.Count, warnings);
            CheckParagraphBounds(map.Grade, "grade", paraList.Count, warnings);
            CheckParagraphBounds(map.Duration, "duration", paraList.Count, warnings);

            CheckSectionBounds(map.RequirementsSection, "requirementsSection", paraList.Count, warnings);
            CheckSectionBounds(map.MaterialsSection, "materialsSection", paraList.Count, warnings);
            CheckSectionBounds(map.AdjustmentsSection, "adjustmentsSection", paraList.Count, warnings);

            if (scored.Count(t => t.Score >= 50 && !t.IsSignature) > 1)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "MULTIPLE_ACTIVITY_TABLE_CANDIDATES",
                    Message = "Mẫu chứa nhiều hơn một bảng có cấu trúc giống bảng hoạt động. Vui lòng xác nhận bảng chính xác."
                });
            }

            if (map.LessonTitle == null || map.LessonTitle.Confidence < 0.70)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "LESSON_TITLE_MAPPING_LOW_CONFIDENCE",
                    Message = "Vị trí tên bài học chưa được nhận diện tự động với độ tin cậy cao."
                });
            }

            if (map.RequirementsSection == null)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "REQUIREMENTS_SECTION_NOT_FOUND",
                    Message = "Không tìm thấy tiêu đề mục 'I. Yêu cầu cần đạt / Mục tiêu' trong mẫu Word."
                });
            }

            if (map.MaterialsSection == null)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "MATERIALS_SECTION_NOT_FOUND",
                    Message = "Không tìm thấy tiêu đề mục 'II. Đồ dùng dạy học / Chuẩn bị' trong mẫu Word."
                });
            }

            if (map.AdjustmentsSection == null)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "ADJUSTMENTS_SECTION_NOT_FOUND",
                    Message = "Không tìm thấy tiêu đề mục 'IV. Điều chỉnh sau bài dạy / Rút kinh nghiệm' trong mẫu Word."
                });
            }

            var foundSections = new List<string>();
            var missingSections = new List<string>();

            if (map.RequirementsSection != null || detectedSections?.Requirements != null)
                foundSections.Add("requirements");
            else
                missingSections.Add("requirements");

            if (map.MaterialsSection != null || detectedSections?.Materials != null)
                foundSections.Add("materials");
            else
                missingSections.Add("materials");

            var hasActivitiesSection = detectedSections?.Activities != null ||
                                       (map.ActivityTable != null && map.ActivityTable.TableIndex.HasValue) ||
                                       (activitySubheadings != null && activitySubheadings.Count > 0);
            if (hasActivitiesSection)
                foundSections.Add("activities");
            else
                missingSections.Add("activities");

            if (map.AdjustmentsSection != null || detectedSections?.Adjustments != null)
                foundSections.Add("adjustments");
            else
                missingSections.Add("adjustments");

            var scoreParts = 0;
            if (foundSections.Contains("requirements")) scoreParts++;
            if (foundSections.Contains("materials")) scoreParts++;
            if (foundSections.Contains("activities")) scoreParts++;
            if (foundSections.Contains("adjustments")) scoreParts++;
            if (map.LessonTitle != null && map.LessonTitle.Confidence >= 0.70) scoreParts++;

            var coverageScore = Math.Round(scoreParts / 5.0, 2);
            var isValid = fatalErrors.Count == 0;
            var needsReview = warnings.Count > 0 ||
                              map.ActivityTable == null ||
                              map.ActivityTable.Confidence < 0.90 ||
                              !map.ActivityTable.PrototypeRowIndex.HasValue;

            return new TemplateQaResult
            {
                IsValid = isValid,
                FatalErrors = fatalErrors,
                Warnings = warnings,
                NeedsReview = needsReview,
                CoverageScore = coverageScore,
                FoundSections = foundSections,
                MissingSections = missingSections
            };
        }

        private static void CheckParagraphBounds(ParagraphMappingEntry? entry, string key, int paragraphCount, List<TemplateIssue> warnings)
        {
            if (entry?.ParagraphIndex == null) return;
            var idx = entry.ParagraphIndex.Value;
            if (idx < 0 || idx >= paragraphCount)
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"Vị trí đoạn văn ({idx}) của {key} nằm ngoài tài liệu."
                });
            }
        }

        private static void CheckSectionBounds(SectionMappingEntry? entry, string key, int paragraphCount, List<TemplateIssue> warnings)
        {
            if (entry == null) return;
            if (entry.StartParagraphIndex.HasValue &&
                (entry.StartParagraphIndex.Value < 0 || entry.StartParagraphIndex.Value >= paragraphCount))
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"Đoạn bắt đầu của {key} nằm ngoài tài liệu."
                });
            }
            if (entry.EndParagraphIndex.HasValue &&
                (entry.EndParagraphIndex.Value < 0 || entry.EndParagraphIndex.Value >= paragraphCount))
            {
                warnings.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"Đoạn kết thúc của {key} nằm ngoài tài liệu."
                });
            }
        }
    }
}
