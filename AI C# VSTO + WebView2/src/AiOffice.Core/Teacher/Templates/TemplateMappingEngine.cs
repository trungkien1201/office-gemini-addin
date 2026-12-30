using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.WordRenderer;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Teacher.Templates
{
    /// <summary>
    /// Scores activity table candidates, validates manual mapping overrides,
    /// produces TemplateAnalysisProfile + canonical LessonPlan slot mappings,
    /// and renders LessonPlan data into custom .docx templates or A4 fallback .docx via DocumentFormat.OpenXml.
    /// </summary>
    public static class TemplateMappingEngine
    {
        public const int MaxActivityHeaderScanRows = TemplateConstants.MaxActivityHeaderScanRows;

        public static readonly string[] TeacherKeywords =
        {
            "hoạt động của giáo viên",
            "hoạt động của gv",
            "hoạt động giáo viên",
            "nhiệm vụ của giáo viên",
            "nhiệm vụ giáo viên",
            "hoạt động gv",
            "giáo viên",
            "gv"
        };

        public static readonly string[] StudentKeywords =
        {
            "hoạt động của học sinh",
            "hoạt động của hs",
            "hoạt động học sinh",
            "nhiệm vụ của học sinh",
            "nhiệm vụ học sinh",
            "hoạt động hs",
            "học sinh",
            "hs"
        };

        public static readonly string[] PhaseKeywords =
        {
            "tiến trình",
            "các hoạt động",
            "hoạt động dạy học",
            "hoạt động",
            "thời gian",
            "thời lượng",
            "nội dung"
        };

        public static readonly string[] ProductKeywords =
        {
            "sản phẩm dự kiến",
            "sản phẩm",
            "yêu cầu cần đạt",
            "kết quả"
        };

        public static readonly string[] SignatureKeywords =
        {
            "hiệu trưởng",
            "phó hiệu trưởng",
            "tổ trưởng",
            "tổ chuyên môn",
            "giáo viên soạn",
            "người soạn",
            "người duyệt",
            "ban giám hiệu",
            "ký tên",
            "chữ ký"
        };

        public static readonly string[] SchoolInfoKeywords =
        {
            "trường tiểu học",
            "trường th",
            "phòng gd&đt",
            "phòng giáo dục",
            "năm học",
            "tuần:"
        };

        private static readonly Regex LessonTitleSemanticRegex = new Regex(
            @"(?:Tên\s*bài(?:\s*(?:học|dạy))?|Bài(?:\s*(?:học|dạy)|\/Chủ\s*đề)?|BÀI\s*\[\.\.\.\]|LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP)\s*[:：]\s*(.+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LessonTitleBracketRegex = new Regex(
            @"\[(?:Tên\s*bài(?:\s*(?:dạy|học|\/chủ đề|\/nội dung|luyện\s*tập))?|Nội\s*dung\s*bài\s*dạy|Số\s*bài\s*và\s*tên\s*bài(?:\/chủ\s*đề)?|Chủ\s*đề)\]",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SubjectSemanticRegex = new Regex(
            @"(?:Môn(?:\s*học|\/Hoạt\s*động\s*giáo\s*dục)?)\s*[:：]\s*(.+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex GradeSemanticRegex = new Regex(
            @"(?:Lớp|Khối)\s*[:：]\s*(.+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationSemanticRegex = new Regex(
            @"(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*(.+)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex DurationStripRegex = new Regex(
            @"\s*\(\s*(?:khoảng\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)|\s*-\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static List<TableScoreInfo> ScoreTables(IReadOnlyList<DocxTableInfo>? tables)
        {
            var scored = new List<TableScoreInfo>();
            if (tables == null || tables.Count == 0) return scored;

            foreach (var table in tables)
            {
                var score = 0;
                var isSignature = false;
                var isMetadata = false;
                var headerRowIdx = -1;
                var gvCol = -1;
                var hsCol = -1;
                int? phaseCol = null;
                int? productCol = null;

                var scanLimit = Math.Min(table.Rows.Count, MaxActivityHeaderScanRows);
                for (var rIdx = 0; rIdx < scanLimit; rIdx++)
                {
                    var row = table.Rows[rIdx];
                    var rowGv = -1;
                    var rowHs = -1;
                    var rowPhase = -1;
                    var rowProduct = -1;

                    for (var cIdx = 0; cIdx < row.Cells.Count; cIdx++)
                    {
                        var cell = row.Cells[cIdx];
                        if (string.IsNullOrWhiteSpace(cell.Text)) continue;

                        var colLogical = cell.LogicalStartColumn >= 0 ? cell.LogicalStartColumn : cIdx;
                        if (rowGv == -1 && MatchKeywordList(cell.Text, TeacherKeywords) != null)
                        {
                            rowGv = colLogical;
                        }
                        if (rowHs == -1 && MatchKeywordList(cell.Text, StudentKeywords) != null)
                        {
                            rowHs = colLogical;
                        }
                        if (rowPhase == -1 && MatchKeywordList(cell.Text, PhaseKeywords) != null)
                        {
                            rowPhase = colLogical;
                        }
                        if (rowProduct == -1 && MatchKeywordList(cell.Text, ProductKeywords) != null)
                        {
                            rowProduct = colLogical;
                        }
                    }

                    if (rowGv != -1 && rowHs != -1)
                    {
                        headerRowIdx = rIdx;
                        gvCol = rowGv;
                        hsCol = rowHs;
                        phaseCol = rowPhase != -1 && rowPhase != rowGv && rowPhase != rowHs ? rowPhase : (int?)null;
                        productCol = rowProduct != -1 && rowProduct != rowGv && rowProduct != rowHs && rowProduct != rowPhase ? rowProduct : (int?)null;
                        score += 120;
                        break;
                    }
                    else if (rowGv != -1 || rowHs != -1)
                    {
                        if (headerRowIdx == -1)
                        {
                            headerRowIdx = rIdx;
                            gvCol = rowGv;
                            hsCol = rowHs;
                            score += 40;
                        }
                    }
                }

                var fullTableText = NormalizeText(
                    string.Join(" ", table.Rows.Select(r => string.Join(" ", r.Cells.Select(c => c.Text)))));

                var hasStrongActivityHeader = gvCol != -1 && hsCol != -1;

                foreach (var sigKw in SignatureKeywords)
                {
                    if (fullTableText.IndexOf(sigKw, StringComparison.Ordinal) >= 0)
                    {
                        if (!hasStrongActivityHeader)
                        {
                            isSignature = true;
                            score -= 100;
                        }
                        break;
                    }
                }

                foreach (var metaKw in SchoolInfoKeywords)
                {
                    if (fullTableText.IndexOf(metaKw, StringComparison.Ordinal) >= 0)
                    {
                        if (!hasStrongActivityHeader)
                        {
                            isMetadata = true;
                            score -= 60;
                        }
                        break;
                    }
                }

                if (table.RowCount >= 2) score += 15;
                if (table.LogicalColumnCount >= 2) score += 10;

                scored.Add(new TableScoreInfo
                {
                    TableIndex = table.TableIndex,
                    RowCount = table.RowCount,
                    LogicalColumnCount = table.LogicalColumnCount,
                    Score = score,
                    IsSignature = isSignature,
                    IsMetadata = isMetadata,
                    HeaderRowIndex = headerRowIdx,
                    TeacherColumn = gvCol != -1 ? gvCol : (int?)null,
                    StudentColumn = hsCol != -1 ? hsCol : (int?)null,
                    PhaseColumn = phaseCol,
                    ExpectedProductColumn = productCol
                });
            }

            return scored.OrderByDescending(s => s.Score).ThenBy(s => s.TableIndex).ToList();
        }

        public static OverrideValidationResult ValidateManualOverrides(TemplateStructure? structure, ManualMappingOverrides? manualOverrides)
        {
            var errors = new List<TemplateIssue>();
            if (manualOverrides == null || structure == null)
            {
                return new OverrideValidationResult { IsValid = true, Errors = errors };
            }

            var tables = structure.Tables;
            var paragraphs = structure.Paragraphs;

            if (manualOverrides.ActivityTable != null)
            {
                var mo = manualOverrides.ActivityTable;
                if (!mo.TableIndex.HasValue || mo.TableIndex.Value < 0 || mo.TableIndex.Value >= tables.Count)
                {
                    errors.Add(new TemplateIssue
                    {
                        Code = "MAPPING_TABLE_OUT_OF_RANGE",
                        Message = $"tableIndex ({mo.TableIndex?.ToString() ?? "null"}) không hợp lệ hoặc nằm ngoài số lượng bảng ({tables.Count})."
                    });
                }
                else
                {
                    var targetTable = tables[mo.TableIndex.Value];
                    var maxCol = Math.Max(1, targetTable.LogicalColumnCount);
                    var maxRow = Math.Max(0, targetTable.RowCount);

                    if (mo.HeaderRowIndex.HasValue && (mo.HeaderRowIndex.Value < 0 || mo.HeaderRowIndex.Value >= maxRow))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_ROW_OUT_OF_RANGE",
                            Message = $"headerRowIndex ({mo.HeaderRowIndex.Value}) nằm ngoài phạm vi hàng của bảng (0..{maxRow - 1})."
                        });
                    }

                    if (mo.PrototypeRowIndex.HasValue && (mo.PrototypeRowIndex.Value < 0 || mo.PrototypeRowIndex.Value >= maxRow))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_ROW_OUT_OF_RANGE",
                            Message = $"prototypeRowIndex ({mo.PrototypeRowIndex.Value}) nằm ngoài phạm vi hàng của bảng (0..{maxRow - 1})."
                        });
                    }

                    if (mo.TeacherColumn.HasValue && (mo.TeacherColumn.Value < 0 || mo.TeacherColumn.Value >= maxCol))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                            Message = $"teacherColumn ({mo.TeacherColumn.Value}) nằm ngoài phạm vi cột logic của bảng (0..{maxCol - 1})."
                        });
                    }

                    if (mo.StudentColumn.HasValue && (mo.StudentColumn.Value < 0 || mo.StudentColumn.Value >= maxCol))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                            Message = $"studentColumn ({mo.StudentColumn.Value}) nằm ngoài phạm vi cột logic của bảng (0..{maxCol - 1})."
                        });
                    }

                    if (mo.TeacherColumn.HasValue && mo.StudentColumn.HasValue && mo.TeacherColumn.Value == mo.StudentColumn.Value)
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "INVALID_TEMPLATE_MAPPING",
                            Message = "Cột Giáo viên và cột Học sinh không được trùng nhau."
                        });
                    }

                    if (mo.PhaseColumn.HasValue && (mo.PhaseColumn.Value < 0 || mo.PhaseColumn.Value >= maxCol))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                            Message = $"phaseColumn ({mo.PhaseColumn.Value}) nằm ngoài phạm vi cột logic của bảng (0..{maxCol - 1})."
                        });
                    }

                    if (mo.ExpectedProductColumn.HasValue && (mo.ExpectedProductColumn.Value < 0 || mo.ExpectedProductColumn.Value >= maxCol))
                    {
                        errors.Add(new TemplateIssue
                        {
                            Code = "MAPPING_COLUMN_OUT_OF_RANGE",
                            Message = $"expectedProductColumn ({mo.ExpectedProductColumn.Value}) nằm ngoài phạm vi cột logic của bảng (0..{maxCol - 1})."
                        });
                    }
                }
            }

            ValidateParagraphOverride("lessonTitle", manualOverrides.LessonTitle, paragraphs.Count, errors);
            ValidateParagraphOverride("subject", manualOverrides.Subject, paragraphs.Count, errors);
            ValidateParagraphOverride("grade", manualOverrides.Grade, paragraphs.Count, errors);
            ValidateParagraphOverride("duration", manualOverrides.Duration, paragraphs.Count, errors);

            ValidateSectionOverride("requirementsSection", manualOverrides.RequirementsSection, paragraphs.Count, errors);
            ValidateSectionOverride("materialsSection", manualOverrides.MaterialsSection, paragraphs.Count, errors);
            ValidateSectionOverride("adjustmentsSection", manualOverrides.AdjustmentsSection, paragraphs.Count, errors);

            return new OverrideValidationResult
            {
                IsValid = errors.Count == 0,
                Errors = errors
            };
        }

        public static TemplateMappingResult MapTemplateComponents(TemplateStructure structure, ManualMappingOverrides? manualOverrides = null)
        {
            if (structure == null) throw new ArgumentNullException(nameof(structure));

            var paragraphs = structure.Paragraphs;
            var detectedSections = structure.DetectedSections;
            var tables = structure.Tables;

            var mappings = new TemplateMappings();
            var confidence = new Dictionary<string, double>(StringComparer.Ordinal);

            // 1. Placeholder tag mapping
            foreach (var p in paragraphs)
            {
                foreach (var tag in p.Tags)
                {
                    var cleanTag = tag.TrimStart('#', '/');
                    if (cleanTag == "ten_bai" && mappings.LessonTitle == null)
                    {
                        mappings.LessonTitle = new ParagraphMappingEntry
                        {
                            Type = "tag",
                            Tag = "ten_bai",
                            ParagraphIndex = p.Index,
                            Confidence = 1.0,
                            Evidence = p.Text
                        };
                        confidence["lessonTitle"] = 1.0;
                    }
                    else if (cleanTag == "mon" && mappings.Subject == null)
                    {
                        mappings.Subject = new ParagraphMappingEntry
                        {
                            Type = "tag",
                            Tag = "mon",
                            ParagraphIndex = p.Index,
                            Confidence = 1.0,
                            Evidence = p.Text
                        };
                        confidence["subject"] = 1.0;
                    }
                    else if (cleanTag == "lop" && mappings.Grade == null)
                    {
                        mappings.Grade = new ParagraphMappingEntry
                        {
                            Type = "tag",
                            Tag = "lop",
                            ParagraphIndex = p.Index,
                            Confidence = 1.0,
                            Evidence = p.Text
                        };
                        confidence["grade"] = 1.0;
                    }
                    else if (cleanTag == "thoi_luong" && mappings.Duration == null)
                    {
                        mappings.Duration = new ParagraphMappingEntry
                        {
                            Type = "tag",
                            Tag = "thoi_luong",
                            ParagraphIndex = p.Index,
                            Confidence = 1.0,
                            Evidence = p.Text
                        };
                        confidence["duration"] = 1.0;
                    }
                }
            }

            // 2. Semantic inference on header paragraphs before first heading
            var firstHeadingIdx = structure.Headings.Count > 0
                ? structure.Headings.Min(h => h.ParagraphIndex)
                : paragraphs.Count;
            var headerParas = paragraphs.Take(firstHeadingIdx).ToList();

            if (mappings.LessonTitle == null)
            {
                foreach (var p in headerParas)
                {
                    var m1 = LessonTitleSemanticRegex.Match(p.Text);
                    var m2 = m1.Success ? null : LessonTitleBracketRegex.Match(p.Text);
                    if ((m1.Success && !string.IsNullOrWhiteSpace(m1.Groups[1].Value)) ||
                        (m2 != null && m2.Success))
                    {
                        mappings.LessonTitle = new ParagraphMappingEntry
                        {
                            Type = "paragraph",
                            Strategy = "after-label",
                            Label = "Bài:",
                            ParagraphIndex = p.Index,
                            Confidence = 0.92,
                            Evidence = p.Text
                        };
                        confidence["lessonTitle"] = 0.92;
                        break;
                    }
                }
            }

            if (mappings.Subject == null)
            {
                foreach (var p in headerParas)
                {
                    var m = SubjectSemanticRegex.Match(p.Text);
                    if (m.Success && !string.IsNullOrWhiteSpace(m.Groups[1].Value))
                    {
                        mappings.Subject = new ParagraphMappingEntry
                        {
                            Type = "paragraph",
                            Strategy = "after-label",
                            Label = "Môn:",
                            ParagraphIndex = p.Index,
                            Confidence = 0.92,
                            Evidence = p.Text
                        };
                        confidence["subject"] = 0.92;
                        break;
                    }
                }
            }

            if (mappings.Grade == null)
            {
                foreach (var p in headerParas)
                {
                    var m = GradeSemanticRegex.Match(p.Text);
                    if (m.Success && !string.IsNullOrWhiteSpace(m.Groups[1].Value))
                    {
                        mappings.Grade = new ParagraphMappingEntry
                        {
                            Type = "paragraph",
                            Strategy = "after-label",
                            Label = "Lớp:",
                            ParagraphIndex = p.Index,
                            Confidence = 0.90,
                            Evidence = p.Text
                        };
                        confidence["grade"] = 0.90;
                        break;
                    }
                }
            }

            if (mappings.Duration == null)
            {
                foreach (var p in headerParas)
                {
                    var m = DurationSemanticRegex.Match(p.Text);
                    if (m.Success && !string.IsNullOrWhiteSpace(m.Groups[1].Value))
                    {
                        mappings.Duration = new ParagraphMappingEntry
                        {
                            Type = "paragraph",
                            Strategy = "after-label",
                            Label = "Thời lượng:",
                            ParagraphIndex = p.Index,
                            Confidence = 0.88,
                            Evidence = p.Text
                        };
                        confidence["duration"] = 0.88;
                        break;
                    }
                }
            }

            // 3. Section mappings
            if (detectedSections.Requirements != null)
            {
                mappings.RequirementsSection = new SectionMappingEntry
                {
                    StartParagraphIndex = detectedSections.Requirements.StartParagraphIndex,
                    EndParagraphIndex = detectedSections.Requirements.EndParagraphIndex,
                    HeadingText = detectedSections.Requirements.HeadingText,
                    Confidence = 0.95
                };
                confidence["requirementsSection"] = 0.95;
            }
            if (detectedSections.Materials != null)
            {
                mappings.MaterialsSection = new SectionMappingEntry
                {
                    StartParagraphIndex = detectedSections.Materials.StartParagraphIndex,
                    EndParagraphIndex = detectedSections.Materials.EndParagraphIndex,
                    HeadingText = detectedSections.Materials.HeadingText,
                    Confidence = 0.95
                };
                confidence["materialsSection"] = 0.95;
            }
            if (detectedSections.Adjustments != null)
            {
                mappings.AdjustmentsSection = new SectionMappingEntry
                {
                    StartParagraphIndex = detectedSections.Adjustments.StartParagraphIndex,
                    EndParagraphIndex = detectedSections.Adjustments.EndParagraphIndex,
                    HeadingText = detectedSections.Adjustments.HeadingText,
                    Confidence = 0.95
                };
                confidence["adjustmentsSection"] = 0.95;
            }

            // 4. Activity Table Mapping
            var scoredTables = ScoreTables(tables);
            var bestTable = scoredTables.FirstOrDefault(t => t.Score >= 50 && !t.IsSignature);
            if (bestTable != null && bestTable.TeacherColumn.HasValue && bestTable.StudentColumn.HasValue)
            {
                var tableObj = tables.FirstOrDefault(t => t.TableIndex == bestTable.TableIndex);
                var headerRowIdx = bestTable.HeaderRowIndex >= 0 ? bestTable.HeaderRowIndex : 0;
                var hasBodyRow = tableObj != null && tableObj.RowCount > headerRowIdx + 1;
                int? protoRowIdx = null;

                if (tableObj != null)
                {
                    for (var r = headerRowIdx + 1; r < tableObj.Rows.Count; r++)
                    {
                        var row = tableObj.Rows[r];
                        var cellGv = row.Cells.FirstOrDefault(c =>
                            c.LogicalStartColumn <= bestTable.TeacherColumn.Value &&
                            c.LogicalEndColumn >= bestTable.TeacherColumn.Value);
                        var cellHs = row.Cells.FirstOrDefault(c =>
                            c.LogicalStartColumn <= bestTable.StudentColumn.Value &&
                            c.LogicalEndColumn >= bestTable.StudentColumn.Value);

                        if (cellGv != null && cellHs != null && !ReferenceEquals(cellGv, cellHs) &&
                            string.IsNullOrEmpty(cellGv.VMerge) && string.IsNullOrEmpty(cellHs.VMerge))
                        {
                            protoRowIdx = r;
                            break;
                        }
                    }

                    if (!protoRowIdx.HasValue && hasBodyRow)
                    {
                        protoRowIdx = headerRowIdx + 1;
                    }
                }

                var prototypeRow = BuildPrototypeRowInfo(tableObj, protoRowIdx);
                var conf = bestTable.Score >= 100 ? 0.95 : 0.80;

                mappings.ActivityTable = new ActivityTableMapping
                {
                    TableIndex = bestTable.TableIndex,
                    HeaderRowIndex = headerRowIdx,
                    PrototypeRowIndex = protoRowIdx,
                    ActivityStartRow = protoRowIdx,
                    ActivityEndRow = tableObj != null && protoRowIdx.HasValue ? tableObj.RowCount - 1 : (int?)null,
                    TeacherColumn = bestTable.TeacherColumn,
                    StudentColumn = bestTable.StudentColumn,
                    PhaseColumn = bestTable.PhaseColumn,
                    ExpectedProductColumn = bestTable.ExpectedProductColumn,
                    LogicalColumnCount = tableObj?.LogicalColumnCount ?? bestTable.LogicalColumnCount,
                    HasMergedActivityHeaders = HasActivityHeaderRows(tableObj),
                    SlotRoles = CollectDistinctSlotRoles(tableObj),
                    PrototypeRow = prototypeRow,
                    Confidence = conf
                };
                confidence["activityTable"] = conf;
            }
            else if (bestTable != null)
            {
                var tableObj = tables.FirstOrDefault(t => t.TableIndex == bestTable.TableIndex);
                mappings.ActivityTable = new ActivityTableMapping
                {
                    TableIndex = bestTable.TableIndex,
                    HeaderRowIndex = bestTable.HeaderRowIndex >= 0 ? bestTable.HeaderRowIndex : 0,
                    PrototypeRowIndex = null,
                    ActivityStartRow = null,
                    ActivityEndRow = null,
                    TeacherColumn = bestTable.TeacherColumn,
                    StudentColumn = bestTable.StudentColumn,
                    PhaseColumn = bestTable.PhaseColumn,
                    ExpectedProductColumn = bestTable.ExpectedProductColumn,
                    LogicalColumnCount = tableObj?.LogicalColumnCount ?? bestTable.LogicalColumnCount,
                    HasMergedActivityHeaders = HasActivityHeaderRows(tableObj),
                    SlotRoles = CollectDistinctSlotRoles(tableObj),
                    PrototypeRow = null,
                    Confidence = 0.60
                };
                confidence["activityTable"] = 0.60;
            }

            // 5. Apply Manual Overrides if provided (structurally validated)
            if (manualOverrides != null && manualOverrides.HasAnyOverride())
            {
                var validation = ValidateManualOverrides(structure, manualOverrides);
                if (!validation.IsValid)
                {
                    var firstErr = validation.Errors[0];
                    throw new DocxPackageException(
                        string.IsNullOrEmpty(firstErr.Code) ? "INVALID_TEMPLATE_MAPPING" : firstErr.Code,
                        firstErr.Message,
                        null,
                        validation.Errors);
                }

                if (manualOverrides.ActivityTable != null)
                {
                    var mo = manualOverrides.ActivityTable;
                    var existing = mappings.ActivityTable ?? new ActivityTableMapping();
                    var targetTableIdx = mo.TableIndex ?? existing.TableIndex ?? 0;
                    var targetTable = tables.FirstOrDefault(t => t.TableIndex == targetTableIdx);
                    var pIdx = mo.PrototypeRowIndex ?? existing.PrototypeRowIndex;

                    var customProtoRow = BuildPrototypeRowInfo(targetTable, pIdx) ?? existing.PrototypeRow;
                    mappings.ActivityTable = new ActivityTableMapping
                    {
                        TableIndex = targetTableIdx,
                        HeaderRowIndex = mo.HeaderRowIndex ?? existing.HeaderRowIndex,
                        PrototypeRowIndex = pIdx,
                        ActivityStartRow = mo.ActivityStartRow ?? existing.ActivityStartRow ?? pIdx,
                        ActivityEndRow = mo.ActivityEndRow ?? existing.ActivityEndRow ?? (targetTable != null && pIdx.HasValue ? targetTable.RowCount - 1 : (int?)null),
                        TeacherColumn = mo.TeacherColumn ?? existing.TeacherColumn,
                        StudentColumn = mo.StudentColumn ?? existing.StudentColumn,
                        PhaseColumn = mo.PhaseColumn ?? existing.PhaseColumn,
                        ExpectedProductColumn = mo.ExpectedProductColumn ?? existing.ExpectedProductColumn,
                        LogicalColumnCount = targetTable?.LogicalColumnCount ?? existing.LogicalColumnCount,
                        HasMergedActivityHeaders = HasActivityHeaderRows(targetTable),
                        SlotRoles = CollectDistinctSlotRoles(targetTable),
                        PrototypeRow = customProtoRow,
                        IsManualOverride = true,
                        Confidence = 1.0
                    };
                    confidence["activityTable"] = 1.0;

                    if (targetTable != null)
                    {
                        ApplyActivityColumnSlotRoles(targetTable, mappings.ActivityTable);
                        mappings.ActivityTable.SlotRoles = CollectDistinctSlotRoles(targetTable);
                    }
                }

                ApplyParagraphOverride(manualOverrides.LessonTitle, "lessonTitle", mappings, confidence, (m, v) => m.LessonTitle = v, m => m.LessonTitle);
                ApplyParagraphOverride(manualOverrides.Subject, "subject", mappings, confidence, (m, v) => m.Subject = v, m => m.Subject);
                ApplyParagraphOverride(manualOverrides.Grade, "grade", mappings, confidence, (m, v) => m.Grade = v, m => m.Grade);
                ApplyParagraphOverride(manualOverrides.Duration, "duration", mappings, confidence, (m, v) => m.Duration = v, m => m.Duration);

                ApplySectionOverride(manualOverrides.RequirementsSection, "requirementsSection", mappings, confidence, (m, v) => m.RequirementsSection = v, m => m.RequirementsSection);
                ApplySectionOverride(manualOverrides.MaterialsSection, "materialsSection", mappings, confidence, (m, v) => m.MaterialsSection = v, m => m.MaterialsSection);
                ApplySectionOverride(manualOverrides.AdjustmentsSection, "adjustmentsSection", mappings, confidence, (m, v) => m.AdjustmentsSection = v, m => m.AdjustmentsSection);
            }

            var layoutMode = structure.LayoutMode;
            if (mappings.ActivityTable != null &&
                mappings.ActivityTable.TeacherColumn.HasValue &&
                mappings.ActivityTable.StudentColumn.HasValue)
            {
                layoutMode = structure.ActivitySubheadings.Any(a => !a.InsideTable) ? "hybrid" : "table_2col";
            }

            return new TemplateMappingResult
            {
                Mappings = mappings,
                Confidence = confidence,
                ScoredTables = scoredTables,
                LayoutMode = layoutMode,
                ActivityTableSchema = mappings.ActivityTable
            };
        }

        public static TemplateAnalysisProfile BuildAnalysisProfile(
            TemplateStructure structure,
            TemplateMappingResult mappingResult,
            TemplateQaResult qaResult,
            TemplateFileInfo? templateFile = null)
        {
            if (structure == null) throw new ArgumentNullException(nameof(structure));
            if (mappingResult == null) throw new ArgumentNullException(nameof(mappingResult));
            if (qaResult == null) throw new ArgumentNullException(nameof(qaResult));

            var sections = new List<TemplateSectionSummary>();
            if (structure.DetectedSections.Requirements != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "requirements",
                    HeadingText = structure.DetectedSections.Requirements.HeadingText,
                    StartParagraphIndex = structure.DetectedSections.Requirements.StartParagraphIndex,
                    EndParagraphIndex = structure.DetectedSections.Requirements.EndParagraphIndex
                });
            }
            if (structure.DetectedSections.Materials != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "materials",
                    HeadingText = structure.DetectedSections.Materials.HeadingText,
                    StartParagraphIndex = structure.DetectedSections.Materials.StartParagraphIndex,
                    EndParagraphIndex = structure.DetectedSections.Materials.EndParagraphIndex
                });
            }
            if (structure.DetectedSections.Activities != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "activities",
                    HeadingText = structure.DetectedSections.Activities.HeadingText,
                    StartParagraphIndex = structure.DetectedSections.Activities.StartParagraphIndex,
                    EndParagraphIndex = structure.DetectedSections.Activities.EndParagraphIndex
                });
            }
            if (structure.DetectedSections.Adjustments != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "adjustments",
                    HeadingText = structure.DetectedSections.Adjustments.HeadingText,
                    StartParagraphIndex = structure.DetectedSections.Adjustments.StartParagraphIndex,
                    EndParagraphIndex = structure.DetectedSections.Adjustments.EndParagraphIndex
                });
            }

            return new TemplateAnalysisProfile
            {
                SchemaVersion = TemplateConstants.SchemaVersion,
                AnalyzerVersion = TemplateConstants.AnalyzerVersion,
                LayoutMode = mappingResult.LayoutMode,
                Sections = sections,
                DetectedSections = structure.DetectedSections,
                ActivitySubheadings = structure.ActivitySubheadings,
                ActivityTableSchema = mappingResult.ActivityTableSchema ?? mappingResult.Mappings.ActivityTable,
                Placeholders = structure.Placeholders,
                DetectedTags = structure.DetectedTags,
                HeaderMetadata = structure.HeaderMetadata,
                Typography = structure.Typography,
                PageSetup = structure.PageSetup,
                Mappings = mappingResult.Mappings,
                Confidence = mappingResult.Confidence,
                ScoredTables = mappingResult.ScoredTables,
                FileHash = templateFile?.FileHash ?? string.Empty,
                Filename = templateFile?.Filename,
                CoverageScore = qaResult.CoverageScore,
                Warnings = qaResult.Warnings,
                FatalErrors = qaResult.FatalErrors,
                NeedsReview = qaResult.NeedsReview
            };
        }

        public static TemplateSlotAssignment MapLessonPlanToTemplateSlots(
            TemplateAnalysisProfile? template,
            LessonPlanRenderInput input)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            var id = input.Identity ?? new LessonPlanIdentity();
            var sch = input.Schedule ?? new ScheduleRenderContext();
            var opts = input.Options ?? new LessonPlanRenderOptions();

            var lessonTitle = id.LessonTitle ?? string.Empty;
            var subject = id.Subject ?? string.Empty;
            var grade = id.Grade > 0 ? id.Grade.ToString() : string.Empty;
            var duration = id.TotalDurationMinutes > 0 ? $"{id.TotalDurationMinutes} phút" : string.Empty;
            var lessonPart = id.LessonPart ?? sch.LessonPart ?? string.Empty;
            var weekStr = sch.WeekNumber?.ToString() ?? opts.WeekNumber?.ToString() ?? string.Empty;
            var periodStr = sch.PeriodNumber?.ToString() ?? opts.PeriodNumber?.ToString() ?? string.Empty;
            var dateStr = sch.Date ?? opts.Date ?? string.Empty;
            var schoolName = id.SchoolName ?? opts.SchoolName ?? template?.HeaderMetadata?.School ?? string.Empty;
            var teacherName = id.TeacherName ?? opts.TeacherName ?? template?.HeaderMetadata?.Teacher ?? string.Empty;

            var reqLines = FormatRequirementsLines(input.Requirements);
            var matLines = FormatMaterialsLines(input.Materials);
            var dotLine = new string('.', 95);
            var rawAdj = string.IsNullOrWhiteSpace(input.AdjustmentsAfterLesson)
                ? dotLine + "\n" + dotLine
                : input.AdjustmentsAfterLesson;

            var adjLines = rawAdj
                .Split(new[] { "\r\n", "\n" }, StringSplitOptions.None)
                .Select(l => Regex.IsMatch(l.Trim(), @"^\.{10,}$") ? dotLine : TeacherUtils.NormalizeLessonContentText(l))
                .Where(l => !string.IsNullOrEmpty(l))
                .ToList();
            if (adjLines.Count == 0)
            {
                adjLines.Add(dotLine);
                adjLines.Add(dotLine);
            }

            var reqText = string.Join("\n", reqLines);
            var matText = string.Join("\n", matLines);
            var adjText = string.Join("\n", adjLines);

            var upperLesson = lessonTitle.ToUpperInvariant();
            var upperSubject = subject.ToUpperInvariant();

            var dict = new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["ten_bai"] = lessonTitle,
                ["mon"] = subject,
                ["lop"] = grade,
                ["thoi_luong"] = duration,
                ["bo_sach"] = id.BookSeriesId ?? string.Empty,
                ["phan_bai"] = lessonPart,
                ["hoc_ky"] = opts.Semester ?? "1",
                ["tuan"] = weekStr,
                ["ngay_day"] = dateStr,
                ["tiet"] = periodStr,
                ["truong"] = schoolName,
                ["giao_vien"] = teacherName,
                ["yeu_cau_can_dat"] = reqText,
                ["muc_tieu"] = reqText,
                ["do_dung_day_hoc"] = matText,
                ["thiet_bi"] = matText,
                ["chuan_bi"] = matText,
                ["dieu_chinh_sau_bai_day"] = adjText,
                ["rut_kinh_nghiem"] = adjText,
                ["[Tên bài/chủ đề]"] = upperLesson,
                ["[Tên bài dạy]"] = upperLesson,
                ["[Tên bài học]"] = upperLesson,
                ["[Tên bài]"] = upperLesson,
                ["[Chủ đề]"] = upperLesson,
                ["[Tên chủ đề]"] = upperLesson,
                ["[Tên chủ điểm/chủ đề]"] = upperLesson,
                ["[Tên chủ điểm]"] = upperLesson,
                ["[Tên bài luyện tập]"] = upperLesson,
                ["[Nội dung bài dạy]"] = upperLesson,
                ["[Số bài và tên bài/chủ đề]"] = upperLesson,
                ["[Môn]"] = upperSubject,
                ["[Môn học]"] = upperSubject,
                ["[Tên môn/hoạt động]"] = upperSubject,
                ["[Lớp]"] = grade,
                ["[Khối]"] = grade,
                ["[Thời lượng]"] = duration,
                ["[Ngày dạy]"] = dateStr,
                ["[Tên trường]"] = schoolName,
                ["[Họ và tên]"] = teacherName,
                ["[Số tuần]"] = weekStr
            };

            if (!string.IsNullOrWhiteSpace(periodStr))
            {
                foreach (var kv in OoxmlTextWriter.BuildTietPlaceholderVariants(periodStr))
                {
                    dict[kv.Key] = kv.Value;
                }
            }

            var actSchema = template?.ActivityTableSchema ?? template?.Mappings?.ActivityTable;
            var assignment = new TemplateSlotAssignment
            {
                Placeholders = dict,
                LessonTitle = lessonTitle,
                Subject = subject,
                Grade = grade,
                Duration = duration,
                RequirementsLines = reqLines,
                MaterialsLines = matLines,
                AdjustmentsLines = adjLines,
                HomeworkText = TeacherUtils.NormalizeLessonContentText(input.Homework),
                ActivityTableIndex = actSchema?.TableIndex,
                TeacherColumn = actSchema?.TeacherColumn,
                StudentColumn = actSchema?.StudentColumn,
                PhaseColumn = actSchema?.PhaseColumn,
                ExpectedProductColumn = actSchema?.ExpectedProductColumn
            };

            var includeRefs = opts.IncludeSourceReferences;
            for (var i = 0; i < input.Activities.Count; i++)
            {
                var act = input.Activities[i];
                var actNum = act.ActivityNumber ?? (i + 1);
                var rawTitle = !string.IsNullOrWhiteSpace(act.Name)
                    ? act.Name
                    : (!string.IsNullOrWhiteSpace(act.Title) ? act.Title! : $"Hoạt động {actNum}");
                var cleanTitle = DurationStripRegex.Replace(rawTitle, string.Empty).Trim();
                var phasePrefix = !string.IsNullOrWhiteSpace(act.Phase) &&
                                  cleanTitle.IndexOf(act.Phase, StringComparison.OrdinalIgnoreCase) < 0
                    ? $"[{act.Phase}] "
                    : string.Empty;
                var headerText = (phasePrefix + cleanTitle).Trim();

                var teacherLines = new List<string>();
                if (assignment.PhaseColumn == null)
                {
                    teacherLines.Add(headerText);
                }

                var objText = !string.IsNullOrWhiteSpace(act.Objectives)
                    ? TeacherUtils.NormalizeLessonContentText(act.Objectives)
                    : (act.ObjectiveIds.Count > 0 ? string.Join(", ", act.ObjectiveIds) : null);
                if (!string.IsNullOrWhiteSpace(objText))
                {
                    teacherLines.Add($"- Mục tiêu: {objText}");
                }

                var tAct = !string.IsNullOrWhiteSpace(act.TeacherActions) ? act.TeacherActions : (act.TeacherActivity ?? string.Empty);
                if (!string.IsNullOrWhiteSpace(tAct))
                {
                    teacherLines.Add($"- Cách tiến hành:\n{TeacherUtils.NormalizeLessonContentText(tAct)}");
                }

                if (act.Questions.Count > 0)
                {
                    var qLines = string.Join("\n", act.Questions
                        .Select(TeacherUtils.NormalizeLessonContentText)
                        .Where(q => !string.IsNullOrWhiteSpace(q))
                        .Select(q => "+ " + q));
                    if (!string.IsNullOrEmpty(qLines))
                    {
                        teacherLines.Add($"- Câu hỏi / Gợi ý:\n{qLines}");
                    }
                }

                if (!string.IsNullOrWhiteSpace(act.Assessment))
                {
                    teacherLines.Add($"- Đánh giá:\n{TeacherUtils.NormalizeLessonContentText(act.Assessment)}");
                }

                if (includeRefs && act.SourceReferences.Count > 0)
                {
                    var refParts = new List<string>();
                    foreach (var r in act.SourceReferences)
                    {
                        var book = !string.IsNullOrWhiteSpace(r.Textbook) ? r.Textbook!.Trim() + " " : string.Empty;
                        var pg = r.PdfPage ?? r.Page;
                        var pgStr = pg.HasValue ? $"tr. {pg.Value}" : string.Empty;
                        var item = (book + pgStr).Trim();
                        if (!string.IsNullOrEmpty(item)) refParts.Add(item);
                    }
                    if (refParts.Count > 0)
                    {
                        teacherLines.Add($"(Nguồn SGK: {string.Join("; ", refParts)})");
                    }
                }

                var studentLines = new List<string>();
                var expProd = !string.IsNullOrWhiteSpace(act.ExpectedProducts) ? act.ExpectedProducts : (act.ExpectedProduct ?? string.Empty);
                if (!string.IsNullOrWhiteSpace(expProd) && assignment.ExpectedProductColumn == null)
                {
                    studentLines.Add($"- Sản phẩm dự kiến:\n{TeacherUtils.NormalizeLessonContentText(expProd)}");
                }

                var sAct = !string.IsNullOrWhiteSpace(act.StudentActions) ? act.StudentActions : (act.StudentActivity ?? string.Empty);
                if (!string.IsNullOrWhiteSpace(sAct))
                {
                    studentLines.Add($"- Hoạt động học tập:\n{TeacherUtils.NormalizeLessonContentText(sAct)}");
                }

                assignment.Activities.Add(new ActivitySlotAssignment
                {
                    ActivityNumber = actNum,
                    Title = cleanTitle,
                    Phase = act.Phase ?? string.Empty,
                    HeaderText = headerText,
                    TeacherContent = string.Join("\n", teacherLines),
                    StudentContent = string.Join("\n", studentLines),
                    ExpectedProductContent = TeacherUtils.NormalizeLessonContentText(expProd)
                });
            }

            return assignment;
        }

        public static byte[] RenderLessonPlanUsingTemplate(
            TemplateAnalysisProfile? template,
            string? templateDocxPath,
            LessonPlanRenderInput input)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            if (!string.IsNullOrWhiteSpace(templateDocxPath))
            {
                if (!File.Exists(templateDocxPath))
                {
                    throw new FileNotFoundException("Không tìm thấy tệp mẫu Word (.docx).", templateDocxPath);
                }

                var templateBytes = File.ReadAllBytes(templateDocxPath!);
                return RenderLessonPlanUsingTemplate(template, templateBytes, input);
            }

            return RenderFallbackA4StandardDocx(template, input);
        }

        public static byte[] RenderLessonPlanUsingTemplate(
            TemplateAnalysisProfile? template,
            byte[]? templateDocxBytes,
            LessonPlanRenderInput input)
        {
            if (input == null) throw new ArgumentNullException(nameof(input));

            if (templateDocxBytes == null || templateDocxBytes.Length == 0)
            {
                return RenderFallbackA4StandardDocx(template, input);
            }

            // Validate package security invariants first (ZIP magic, Zip Slip, DTD prohibit, document.xml existence)
            var pkg = DocxPackageReader.ReadPackage(templateDocxBytes);
            var effectiveProfile = template;
            if (effectiveProfile == null)
            {
                var structure = TemplateStructureDetector.DetectStructure(pkg);
                var mapped = MapTemplateComponents(structure);
                var qa = TemplateAnalyzerQa.Validate(structure, mapped, mapped.LayoutMode);
                effectiveProfile = BuildAnalysisProfile(structure, mapped, qa, new TemplateFileInfo
                {
                    FileHash = pkg.FileHash,
                    FileSizeBytes = pkg.FileSizeBytes
                });
            }

            var slots = MapLessonPlanToTemplateSlots(effectiveProfile, input);

            using var ms = new MemoryStream();
            ms.Write(templateDocxBytes, 0, templateDocxBytes.Length);
            ms.Position = 0;

            using (var wordDoc = WordprocessingDocument.Open(ms, true))
            {
                var mainPart = wordDoc.MainDocumentPart
                    ?? throw new DocxPackageException("DOCUMENT_XML_MISSING", "Tệp DOCX thiếu MainDocumentPart.");
                var document = mainPart.Document
                    ?? throw new DocxPackageException("DOCUMENT_XML_MISSING", "Tệp DOCX thiếu Document.");
                var body = document.Body
                    ?? throw new DocxPackageException("DOCUMENT_XML_MISSING", "Tệp DOCX thiếu Body.");

                // 1. Validate that no section mapping targets a table unsupportedly
                if (IsTableTargetedSection(effectiveProfile.Mappings.RequirementsSection) ||
                    IsTableTargetedSection(effectiveProfile.Mappings.MaterialsSection) ||
                    IsTableTargetedSection(effectiveProfile.Mappings.AdjustmentsSection))
                {
                    throw new DocxPackageException(
                        "UNSUPPORTED_SECTION_TABLE_MAPPING",
                        "Ánh xạ phần nội dung nhắm vào bảng hiện chưa được hỗ trợ.");
                }

                // 2. Replace placeholders ({tag}, {{tag}}, [Placeholder], Tiết [...], BÀI [...]) across all body paragraphs
                foreach (var p in EnumerateAllNonFallbackParagraphs(body))
                {
                    ReplacePlaceholdersInParagraph(p, slots.Placeholders, input);
                }

                // 3. Semantic metadata replacement for templates without explicit placeholder tags
                var bodyParagraphsSnapshot = EnumerateAllNonFallbackParagraphs(body).ToList();
                ApplySemanticHeaderLabel(bodyParagraphsSnapshot, effectiveProfile.Mappings.LessonTitle, slots.LessonTitle,
                    @"^(?:Tên\s*bài(?:\s*học|\s*dạy)?|BÀI(?:\s*HỌC|\s*DẠY)?|BÀI\s+\d+|BÀI\s*\[\.\.\.\]|(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|KỂ\s*CHUYỆN|HĐTCĐ|SINH\s*HOẠT\s*LỚP|SINH\s*HOẠT\s*DƯỚI\s*CỜ))\s*[:：]\s*");
                ApplySemanticHeaderLabel(bodyParagraphsSnapshot, effectiveProfile.Mappings.Subject, slots.Subject,
                    @"^(?:Môn(?:\s*học|\/Hoạt\s*động\s*giáo\s*dục)?)\s*[:：]\s*");
                ApplySemanticHeaderLabel(bodyParagraphsSnapshot, effectiveProfile.Mappings.Grade, slots.Grade,
                    @"^(?:Lớp|Khối)\s*[:：]\s*");
                ApplySemanticHeaderLabel(bodyParagraphsSnapshot, effectiveProfile.Mappings.Duration, slots.Duration,
                    @"^(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*");

                // 4. Fill Section IV (Adjustments), Section II (Materials), Section I (Requirements) bottom-up
                ApplySectionContentInBody(body, effectiveProfile, slots, input);

                // 5. Render activities into ActivityTable or linear Section III
                if (effectiveProfile.ActivityTableSchema != null &&
                    effectiveProfile.ActivityTableSchema.TableIndex.HasValue &&
                    input.Activities.Count > 0)
                {
                    RenderActivityTableInOpenXmlBody(body, effectiveProfile.ActivityTableSchema, slots, input);
                }
                else if (input.Activities.Count > 0)
                {
                    RenderLinearActivitiesInOpenXmlBody(body, effectiveProfile, slots);
                }

                document.Save();
            }

            return OoxmlDocumentEditor.PostProcessDocxBytes(ms.ToArray());
        }

        private static byte[] RenderFallbackA4StandardDocx(TemplateAnalysisProfile? template, LessonPlanRenderInput input)
        {
            var slots = MapLessonPlanToTemplateSlots(template, input);

            var fontName = AiOffice.Core.Word.WordDocxRenderer.DefaultFont;
            const int fontSizeHalfPts = 28; // 14pt standard Vietnamese lesson plan

            var lineSpacing = template?.Typography?.LineSpacingTwips is int ls && ls > 0
                ? ls
                : AiOffice.Core.Word.WordDocxRenderer.DefaultLineSpacing;

            var pageWidth = template?.PageSetup?.PageSize?.WidthTwips > 0
                ? (uint)template!.PageSetup.PageSize.WidthTwips
                : AiOffice.Core.Word.WordDocxRenderer.A4PageWidth;

            var pageHeight = template?.PageSetup?.PageSize?.HeightTwips > 0
                ? (uint)template!.PageSetup.PageSize.HeightTwips
                : AiOffice.Core.Word.WordDocxRenderer.A4PageHeight;

            var isLandscape = string.Equals(template?.PageSetup?.Orientation, "landscape", StringComparison.OrdinalIgnoreCase);

            var marginTop = template?.PageSetup?.Margins?.TopTwips > 0
                ? template!.PageSetup.Margins.TopTwips
                : AiOffice.Core.Word.WordDocxRenderer.MarginTop;
            var marginBottom = template?.PageSetup?.Margins?.BottomTwips > 0
                ? template!.PageSetup.Margins.BottomTwips
                : AiOffice.Core.Word.WordDocxRenderer.MarginBottom;
            var marginLeft = template?.PageSetup?.Margins?.LeftTwips > 0
                ? (uint)template!.PageSetup.Margins.LeftTwips
                : AiOffice.Core.Word.WordDocxRenderer.MarginLeft;
            var marginRight = template?.PageSetup?.Margins?.RightTwips > 0
                ? (uint)template!.PageSetup.Margins.RightTwips
                : AiOffice.Core.Word.WordDocxRenderer.MarginRight;

            var printableWidth = (int)Math.Max(4000, (long)pageWidth - marginLeft - marginRight);

            using var stream = new MemoryStream();
            using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
            {
                var mainPart = wordDoc.AddMainDocumentPart();
                mainPart.Document = new Document();
                var body = new Body();

                var stylePart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = BuildLessonPlanStyles(fontName, fontSizeHalfPts, lineSpacing);

                // Optional school/teacher/week banner line
                var school = input.Identity.SchoolName ?? input.Options?.SchoolName;
                var teacher = input.Identity.TeacherName ?? input.Options?.TeacherName;
                var weekStr = input.Schedule?.WeekNumber?.ToString() ?? input.Options?.WeekNumber?.ToString();
                if (!string.IsNullOrWhiteSpace(school) || !string.IsNullOrWhiteSpace(teacher) || !string.IsNullOrWhiteSpace(weekStr))
                {
                    var parts = new List<string>();
                    if (!string.IsNullOrWhiteSpace(school)) parts.Add("Trường: " + school!.Trim());
                    if (!string.IsNullOrWhiteSpace(teacher)) parts.Add("Giáo viên: " + teacher!.Trim());
                    if (!string.IsNullOrWhiteSpace(weekStr)) parts.Add("Tuần: " + weekStr!.Trim());
                    body.Append(CreatePara(JustificationValues.Left, 0, 60, lineSpacing,
                        CreateRun(string.Join("    |    ", parts), fontName, fontSizeHalfPts, italic: true)));
                }

                // Title
                body.Append(CreatePara(JustificationValues.Center, 40, 120, lineSpacing,
                    CreateRun("KẾ HOẠCH BÀI DẠY", fontName, fontSizeHalfPts, bold: true)));

                // Metadata lines (Môn, Lớp, Bài, Thời lượng)
                var metaRuns = new List<OpenXmlElement>();
                if (!string.IsNullOrWhiteSpace(slots.Subject))
                {
                    metaRuns.Add(CreateRun("Môn: ", fontName, fontSizeHalfPts, bold: true));
                    metaRuns.Add(CreateRun(slots.Subject + "    ", fontName, fontSizeHalfPts));
                }
                if (!string.IsNullOrWhiteSpace(slots.Grade))
                {
                    metaRuns.Add(CreateRun("Lớp: ", fontName, fontSizeHalfPts, bold: true));
                    metaRuns.Add(CreateRun(slots.Grade + "    ", fontName, fontSizeHalfPts));
                }
                if (!string.IsNullOrWhiteSpace(slots.Duration))
                {
                    metaRuns.Add(CreateRun("Thời lượng: ", fontName, fontSizeHalfPts, bold: true));
                    metaRuns.Add(CreateRun(slots.Duration, fontName, fontSizeHalfPts));
                }
                if (metaRuns.Count > 0)
                {
                    body.Append(CreatePara(JustificationValues.Center, 0, 60, lineSpacing, metaRuns.ToArray()));
                }

                if (!string.IsNullOrWhiteSpace(slots.LessonTitle))
                {
                    body.Append(CreatePara(JustificationValues.Center, 0, 140, lineSpacing,
                        CreateRun("Bài: ", fontName, fontSizeHalfPts, bold: true),
                        CreateRun(slots.LessonTitle, fontName, fontSizeHalfPts, bold: true)));
                }

                // Section I
                body.Append(CreatePara(JustificationValues.Left, 120, 60, lineSpacing,
                    CreateRun("I. YÊU CẦU CẦN ĐẠT", fontName, fontSizeHalfPts, bold: true)));
                foreach (var line in slots.RequirementsLines)
                {
                    var isSubHeader = line.StartsWith("1.", StringComparison.Ordinal) ||
                                      line.StartsWith("2.", StringComparison.Ordinal) ||
                                      line.StartsWith("a)", StringComparison.Ordinal) ||
                                      line.StartsWith("b)", StringComparison.Ordinal);
                    body.Append(CreatePara(JustificationValues.Left, 20, 60, lineSpacing,
                        CreateRun(line, fontName, fontSizeHalfPts, bold: isSubHeader)));
                }

                // Section II
                body.Append(CreatePara(JustificationValues.Left, 120, 60, lineSpacing,
                    CreateRun("II. ĐỒ DÙNG DẠY HỌC", fontName, fontSizeHalfPts, bold: true)));
                if (slots.MaterialsLines.Count > 0)
                {
                    foreach (var line in slots.MaterialsLines)
                    {
                        var isSubHeader = line.StartsWith("1.", StringComparison.Ordinal) || line.StartsWith("2.", StringComparison.Ordinal);
                        body.Append(CreatePara(JustificationValues.Left, 20, 60, lineSpacing,
                            CreateRun(line, fontName, fontSizeHalfPts, bold: isSubHeader)));
                    }
                }
                else
                {
                    body.Append(CreatePara(JustificationValues.Left, 20, 60, lineSpacing,
                        CreateRun("- SGK, kế hoạch bài dạy và đồ dùng học tập.", fontName, fontSizeHalfPts)));
                }

                // Section III
                body.Append(CreatePara(JustificationValues.Left, 120, 80, lineSpacing,
                    CreateRun("III. CÁC HOẠT ĐỘNG DẠY HỌC CHỦ YẾU", fontName, fontSizeHalfPts, bold: true)));

                if (string.Equals(template?.LayoutMode, "linear", StringComparison.OrdinalIgnoreCase))
                {
                    foreach (var act in slots.Activities)
                    {
                        body.Append(CreatePara(JustificationValues.Left, 80, 40, lineSpacing,
                            CreateRun($"{act.ActivityNumber}. {act.Title}", fontName, fontSizeHalfPts, bold: true)));
                        if (!string.IsNullOrWhiteSpace(act.TeacherContent))
                        {
                            body.Append(CreatePara(JustificationValues.Left, 20, 40, lineSpacing,
                                CreateRun("Hoạt động của giáo viên:", fontName, fontSizeHalfPts, bold: true)));
                            foreach (var l in act.TeacherContent.Split('\n'))
                            {
                                if (!string.IsNullOrWhiteSpace(l))
                                    body.Append(CreatePara(JustificationValues.Left, 0, 40, lineSpacing, CreateRun(l, fontName, fontSizeHalfPts)));
                            }
                        }
                        if (!string.IsNullOrWhiteSpace(act.StudentContent))
                        {
                            body.Append(CreatePara(JustificationValues.Left, 20, 40, lineSpacing,
                                CreateRun("Hoạt động của học sinh:", fontName, fontSizeHalfPts, bold: true)));
                            foreach (var l in act.StudentContent.Split('\n'))
                            {
                                if (!string.IsNullOrWhiteSpace(l))
                                    body.Append(CreatePara(JustificationValues.Left, 0, 40, lineSpacing, CreateRun(l, fontName, fontSizeHalfPts)));
                            }
                        }
                    }
                }
                else
                {
                    body.Append(BuildFallbackActivityTable(slots, template?.ActivityTableSchema, printableWidth, fontName, fontSizeHalfPts, lineSpacing));
                }

                // Optional Homework
                if (!string.IsNullOrWhiteSpace(slots.HomeworkText))
                {
                    body.Append(CreatePara(JustificationValues.Left, 100, 60, lineSpacing,
                        CreateRun("Bài tập về nhà: ", fontName, fontSizeHalfPts, bold: true),
                        CreateRun(slots.HomeworkText, fontName, fontSizeHalfPts)));
                }

                // Section IV
                body.Append(CreatePara(JustificationValues.Left, 140, 60, lineSpacing,
                    CreateRun("IV. ĐIỀU CHỈNH SAU BÀI DẠY", fontName, fontSizeHalfPts, bold: true)));
                foreach (var adjLine in slots.AdjustmentsLines)
                {
                    body.Append(CreatePara(JustificationValues.Left, 20, 60, lineSpacing,
                        CreateRun(adjLine, fontName, fontSizeHalfPts)));
                }

                var pageSize = new PageSize { Width = pageWidth, Height = pageHeight };
                if (isLandscape)
                {
                    pageSize.Orient = PageOrientationValues.Landscape;
                }

                body.Append(new SectionProperties(
                    pageSize,
                    new PageMargin
                    {
                        Top = marginTop,
                        Bottom = marginBottom,
                        Left = marginLeft,
                        Right = marginRight,
                        Header = 720U,
                        Footer = 720U
                    }));

                mainPart.Document.Append(body);
                mainPart.Document.Save();
            }

            return OoxmlDocumentEditor.PostProcessDocxBytes(stream.ToArray());
        }

        private static Table BuildFallbackActivityTable(
            TemplateSlotAssignment slots,
            ActivityTableMapping? tableSchema,
            int printableWidth,
            string fontName,
            int fontSizeHalfPts,
            int lineSpacing)
        {
            var hasPhaseCol = tableSchema?.PhaseColumn != null;
            int[] colWidths = hasPhaseCol
                ? new[] { (int)(printableWidth * 0.22), (int)(printableWidth * 0.43), printableWidth - (int)(printableWidth * 0.22) - (int)(printableWidth * 0.43) }
                : new[] { printableWidth / 2, printableWidth - printableWidth / 2 };

            var tblPr = new TableProperties(
                new TableWidth { Width = printableWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableBorders(
                    new TopBorder { Val = BorderValues.Single, Size = 6, Color = "000000" },
                    new BottomBorder { Val = BorderValues.Single, Size = 6, Color = "000000" },
                    new LeftBorder { Val = BorderValues.Single, Size = 6, Color = "000000" },
                    new RightBorder { Val = BorderValues.Single, Size = 6, Color = "000000" },
                    new InsideHorizontalBorder { Val = BorderValues.Single, Size = 6, Color = "000000" },
                    new InsideVerticalBorder { Val = BorderValues.Single, Size = 6, Color = "000000" }),
                new TableCellMarginDefault(
                    new TopMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                    new TableCellLeftMargin { Width = 120, Type = TableWidthValues.Dxa },
                    new BottomMargin { Width = "80", Type = TableWidthUnitValues.Dxa },
                    new TableCellRightMargin { Width = 120, Type = TableWidthValues.Dxa }));

            var grid = new TableGrid();
            foreach (var w in colWidths)
            {
                grid.Append(new GridColumn { Width = w.ToString() });
            }

            var table = new Table(tblPr, grid);

            // Header row
            var headerRow = new TableRow(new TableRowProperties(new TableHeader(), new CantSplit()));
            if (hasPhaseCol)
            {
                headerRow.Append(BuildStyledTableCell(colWidths[0], "E2E8F0", null,
                    new[] { CreatePara(JustificationValues.Center, 40, 40, lineSpacing, CreateRun("Tiến trình hoạt động", fontName, fontSizeHalfPts, bold: true)) }));
                headerRow.Append(BuildStyledTableCell(colWidths[1], "E2E8F0", null,
                    new[] { CreatePara(JustificationValues.Center, 40, 40, lineSpacing, CreateRun("Hoạt động của giáo viên", fontName, fontSizeHalfPts, bold: true)) }));
                headerRow.Append(BuildStyledTableCell(colWidths[2], "E2E8F0", null,
                    new[] { CreatePara(JustificationValues.Center, 40, 40, lineSpacing, CreateRun("Hoạt động của học sinh", fontName, fontSizeHalfPts, bold: true)) }));
            }
            else
            {
                headerRow.Append(BuildStyledTableCell(colWidths[0], "E2E8F0", null,
                    new[] { CreatePara(JustificationValues.Center, 40, 40, lineSpacing, CreateRun("Hoạt động của giáo viên", fontName, fontSizeHalfPts, bold: true)) }));
                headerRow.Append(BuildStyledTableCell(colWidths[1], "E2E8F0", null,
                    new[] { CreatePara(JustificationValues.Center, 40, 40, lineSpacing, CreateRun("Hoạt động của học sinh", fontName, fontSizeHalfPts, bold: true)) }));
            }
            table.Append(headerRow);

            foreach (var act in slots.Activities)
            {
                if (!hasPhaseCol)
                {
                    var titleText = act.Title.StartsWith(act.ActivityNumber + ".", StringComparison.Ordinal) ||
                                    act.Title.StartsWith("Hoạt động", StringComparison.OrdinalIgnoreCase)
                        ? act.Title
                        : $"{act.ActivityNumber}. Hoạt động {act.Title}";

                    var subHeaderRow = new TableRow(new TableRowProperties(new CantSplit()));
                    subHeaderRow.Append(BuildStyledTableCell(
                        printableWidth,
                        "F8FAFC",
                        colWidths.Length,
                        new[]
                        {
                            CreatePara(JustificationValues.Left, 40, 40, lineSpacing,
                                CreateRun(titleText, fontName, fontSizeHalfPts, bold: true))
                        }));
                    table.Append(subHeaderRow);
                }

                var contentRow = new TableRow(new TableRowProperties(new CantSplit()));
                if (hasPhaseCol)
                {
                    contentRow.Append(BuildStyledTableCell(colWidths[0], null, null,
                        BuildMultilineParagraphs(act.HeaderText, fontName, fontSizeHalfPts, lineSpacing, boldFirstLine: true)));
                    contentRow.Append(BuildStyledTableCell(colWidths[1], null, null,
                        BuildMultilineParagraphs(act.TeacherContent, fontName, fontSizeHalfPts, lineSpacing, boldFirstLine: false)));
                    contentRow.Append(BuildStyledTableCell(colWidths[2], null, null,
                        BuildMultilineParagraphs(act.StudentContent, fontName, fontSizeHalfPts, lineSpacing, boldFirstLine: false)));
                }
                else
                {
                    // Skip redundant header line since we emitted a merged activity_header row above
                    var tLines = act.TeacherContent.Split('\n').ToList();
                    if (tLines.Count > 1 && string.Equals(tLines[0].Trim(), act.HeaderText.Trim(), StringComparison.Ordinal))
                    {
                        tLines.RemoveAt(0);
                    }
                    contentRow.Append(BuildStyledTableCell(colWidths[0], null, null,
                        BuildMultilineParagraphs(string.Join("\n", tLines), fontName, fontSizeHalfPts, lineSpacing, boldFirstLine: false)));
                    contentRow.Append(BuildStyledTableCell(colWidths[1], null, null,
                        BuildMultilineParagraphs(act.StudentContent, fontName, fontSizeHalfPts, lineSpacing, boldFirstLine: false)));
                }
                table.Append(contentRow);
            }

            if (slots.Activities.Count == 0)
            {
                var emptyRow = new TableRow();
                for (var i = 0; i < colWidths.Length; i++)
                {
                    emptyRow.Append(BuildStyledTableCell(colWidths[i], null, null,
                        new[] { CreatePara(JustificationValues.Left, 20, 40, lineSpacing, CreateRun(string.Empty, fontName, fontSizeHalfPts)) }));
                }
                table.Append(emptyRow);
            }

            return table;
        }

        private static void RenderActivityTableInOpenXmlBody(
            Body body,
            ActivityTableMapping tableMapping,
            TemplateSlotAssignment slots,
            LessonPlanRenderInput input)
        {
            var bodyTables = body.Descendants<Table>().Where(t => t.Ancestors<Table>().FirstOrDefault() == null).ToList();
            var tIdx = tableMapping.TableIndex ?? 0;
            if (tIdx < 0 || tIdx >= bodyTables.Count) return;

            var targetTable = bodyTables[tIdx];
            var rows = targetTable.Elements<TableRow>().ToList();
            if (rows.Count == 0) return;

            // Check if table uses pre-structured detailed placeholders ([Nội dung GV thực hiện], [HS thực hiện/trả lời], ...)
            var allTableText = string.Join(" ", rows.Select(r => GetElementPlainText(r)));
            if (Regex.IsMatch(allTableText, @"\[(?:Nội\s*dung\s*(?:GV|giáo\s*viên)|HS\s*(?:thực\s*hiện|trả\s*lời)|Nội\s*dung\s*câu\s*hỏi|Đáp\s*án\s*dự\s*kiến|Tên\s*hoạt\s*động|Nội\s*dung\s*bài\s*tập)[^\]]*\]", RegexOptions.IgnoreCase))
            {
                FillPreStructuredActivityTable(targetTable, rows, slots, input);
                return;
            }

            // Prototype-row cloning mode
            var headerRowIdx = tableMapping.HeaderRowIndex ?? 0;
            if (headerRowIdx < 0 || headerRowIdx >= rows.Count) headerRowIdx = 0;

            var teacherCol = tableMapping.TeacherColumn ?? 0;
            var studentCol = tableMapping.StudentColumn ?? 1;
            var phaseCol = tableMapping.PhaseColumn;
            var productCol = tableMapping.ExpectedProductColumn;

            // Find trailing signature rows to preserve
            var firstTrailingSigIdx = rows.Count;
            for (var r = headerRowIdx + 1; r < rows.Count; r++)
            {
                if (IsSignatureRowText(GetElementPlainText(rows[r])))
                {
                    firstTrailingSigIdx = r;
                    break;
                }
            }

            var startRowIdx = tableMapping.ActivityStartRow ?? (tableMapping.PrototypeRowIndex ?? (headerRowIdx + 1));
            if (startRowIdx <= headerRowIdx) startRowIdx = headerRowIdx + 1;

            var endRowIdx = tableMapping.ActivityEndRow ?? (firstTrailingSigIdx - 1);
            if (endRowIdx >= firstTrailingSigIdx) endRowIdx = firstTrailingSigIdx - 1;

            TableRow prototypeRow;
            if (tableMapping.PrototypeRowIndex.HasValue &&
                tableMapping.PrototypeRowIndex.Value >= 0 &&
                tableMapping.PrototypeRowIndex.Value < rows.Count)
            {
                prototypeRow = rows[tableMapping.PrototypeRowIndex.Value];
            }
            else if (startRowIdx < firstTrailingSigIdx && startRowIdx < rows.Count)
            {
                prototypeRow = rows[startRowIdx];
            }
            else
            {
                // Header-only activity table fallback: synthesize a clean 2-col row matching header columns
                prototypeRow = SynthesizePrototypeRowFromHeader(rows[headerRowIdx]);
            }

            // Validate prototype row vMerge safety and column distinctness
            var protoCells = prototypeRow.Elements<TableCell>().ToList();
            if (protoCells.Count == 0) return;

            var cellRanges = ComputeLogicalCellRanges(protoCells);
            foreach (var cr in cellRanges)
            {
                var vm = cr.Cell.GetFirstChild<TableCellProperties>()?.GetFirstChild<VerticalMerge>();
                if (vm != null && (vm.Val == null || vm.Val.Value == MergedCellValues.Continue))
                {
                    throw new DocxPackageException(
                        "UNSAFE_PROTOTYPE_MERGE",
                        "Hàng mẫu hoạt động chứa ô gộp dọc tiếp diễn (vMerge continuation), không thể nhân bản an toàn.");
                }
            }

            var teacherCellIdx = cellRanges.FindIndex(c => c.Start <= teacherCol && c.End >= teacherCol);
            var studentCellIdx = cellRanges.FindIndex(c => c.Start <= studentCol && c.End >= studentCol);
            if (teacherCellIdx == -1 || studentCellIdx == -1 || teacherCellIdx == studentCellIdx)
            {
                throw new DocxPackageException(
                    "AMBIGUOUS_ACTIVITY_COLUMN_MAPPING",
                    $"Cột giáo viên (logical {teacherCol}) và cột học sinh (logical {studentCol}) ánh xạ vào cùng một ô hoặc không tồn tại.");
            }

            var clonedTemplate = (TableRow)prototypeRow.CloneNode(true);

            // Remove old activity rows [startRowIdx .. endRowIdx]
            var insertionAnchor = firstTrailingSigIdx < rows.Count ? rows[firstTrailingSigIdx] : null;
            for (var r = startRowIdx; r <= endRowIdx && r < rows.Count; r++)
            {
                rows[r].Remove();
            }

            // Insert rendered activity rows
            foreach (var act in slots.Activities)
            {
                var newRow = BuildClonedActivityRow(clonedTemplate, act, teacherCol, studentCol, phaseCol, productCol);
                if (insertionAnchor != null)
                {
                    insertionAnchor.InsertBeforeSelf(newRow);
                }
                else
                {
                    targetTable.Append(newRow);
                }
            }
        }

        private static void FillPreStructuredActivityTable(
            Table targetTable,
            List<TableRow> rows,
            TemplateSlotAssignment slots,
            LessonPlanRenderInput input)
        {
            var warmup = input.Activities.FirstOrDefault(a =>
                (a.Name + " " + a.Phase).IndexOf("khởi động", StringComparison.OrdinalIgnoreCase) >= 0) ?? input.Activities[0];
            var wrapup = input.Activities.FirstOrDefault(a =>
                (a.Name + " " + a.Phase).IndexOf("vận dụng", StringComparison.OrdinalIgnoreCase) >= 0 ||
                (a.Name + " " + a.Phase).IndexOf("củng cố", StringComparison.OrdinalIgnoreCase) >= 0) ?? input.Activities[input.Activities.Count - 1];
            var mainActs = input.Activities.Where(a => !ReferenceEquals(a, warmup) && !ReferenceEquals(a, wrapup)).ToList();
            if (mainActs.Count == 0)
            {
                mainActs.Add(input.Activities.Count > 1 ? input.Activities[1] : input.Activities[0]);
            }

            var currentPhase = "warmup";
            var mainIdx = 0;
            var qIdx = 0;
            var aIdx = 0;
            var exIdx = 0;

            foreach (var row in rows)
            {
                var rowText = GetElementPlainText(row);
                if (Regex.IsMatch(rowText, @"khởi\s*động", RegexOptions.IgnoreCase))
                {
                    currentPhase = "warmup";
                    qIdx = 0;
                    aIdx = 0;
                }
                else if (Regex.IsMatch(rowText, @"khám\s*phá|luyện\s*tập|thực\s*hành", RegexOptions.IgnoreCase))
                {
                    currentPhase = "main";
                    qIdx = 0;
                    aIdx = 0;
                    exIdx = 0;
                }
                else if (Regex.IsMatch(rowText, @"vận\s*dụng", RegexOptions.IgnoreCase))
                {
                    currentPhase = "wrapup";
                    qIdx = 0;
                    aIdx = 0;
                }

                var currentAct = currentPhase == "warmup"
                    ? warmup
                    : (currentPhase == "wrapup" ? wrapup : mainActs[mainIdx % mainActs.Count]);

                var rawTeacher = DurationStripRegex.Replace(
                    !string.IsNullOrWhiteSpace(currentAct.TeacherActions) ? currentAct.TeacherActions : (currentAct.TeacherActivity ?? "Tổ chức cho học sinh thực hiện hoạt động."),
                    string.Empty);
                var rawStudent = DurationStripRegex.Replace(
                    !string.IsNullOrWhiteSpace(currentAct.StudentActions) ? currentAct.StudentActions : (currentAct.StudentActivity ?? "Học sinh chú ý lắng nghe và tích cực thực hiện."),
                    string.Empty);

                var teacherBullets = SplitIntoKeyPoints(rawTeacher);
                var studentBullets = SplitIntoKeyPoints(rawStudent);
                var tIdx = 0;
                var sIdx = 0;

                foreach (var cell in row.Elements<TableCell>())
                {
                    var cellParas = cell.Elements<Paragraph>().ToList();
                    var toRemove = new List<Paragraph>();

                    foreach (var p in cellParas)
                    {
                        var pText = GetElementPlainText(p);
                        if (!Regex.IsMatch(pText, @"\[(?:Nội\s*dung\s*(?:GV|giáo\s*viên)|HS\s*(?:thực\s*hiện|trả\s*lời)|Nội\s*dung\s*câu\s*hỏi|Đáp\s*án\s*dự\s*kiến|Tên\s*hoạt\s*động|Nội\s*dung\s*bài\s*tập)[^\]]*\]", RegexOptions.IgnoreCase))
                        {
                            continue;
                        }

                        var removePara = false;
                        var map = new Dictionary<string, string>(StringComparer.Ordinal);

                        if (Regex.IsMatch(pText, @"\[Nội\s*dung\s*(?:GV|giáo\s*viên)\s*thực\s*hiện\]", RegexOptions.IgnoreCase))
                        {
                            if (tIdx < teacherBullets.Count)
                            {
                                var v = TeacherUtils.NormalizeLessonContentText(teacherBullets[tIdx++]);
                                map["[Nội dung GV thực hiện]"] = v;
                                map["[nội dung gv thực hiện]"] = v;
                            }
                            else
                            {
                                removePara = true;
                            }
                        }

                        if (!removePara && Regex.IsMatch(pText, @"\[HS\s*thực\s*hiện(?:\/trả\s*lời)?\]", RegexOptions.IgnoreCase))
                        {
                            if (sIdx < studentBullets.Count)
                            {
                                var v = TeacherUtils.NormalizeLessonContentText(studentBullets[sIdx++]);
                                map["[HS thực hiện/trả lời]"] = v;
                                map["[HS thực hiện]"] = v;
                            }
                            else
                            {
                                removePara = true;
                            }
                        }

                        if (!removePara && Regex.IsMatch(pText, @"\[Nội\s*dung\s*câu\s*hỏi\]", RegexOptions.IgnoreCase))
                        {
                            if (qIdx < currentAct.Questions.Count)
                            {
                                map["[Nội dung câu hỏi]"] = TeacherUtils.NormalizeLessonContentText(currentAct.Questions[qIdx++]);
                            }
                            else
                            {
                                removePara = true;
                            }
                        }

                        if (!removePara && Regex.IsMatch(pText, @"\[Đáp\s*án\s*dự\s*kiến\]", RegexOptions.IgnoreCase))
                        {
                            var expText = !string.IsNullOrWhiteSpace(currentAct.ExpectedProducts)
                                ? currentAct.ExpectedProducts
                                : (currentAct.ExpectedProduct ?? string.Empty);
                            var expLines = SplitIntoKeyPoints(expText);
                            if (aIdx < expLines.Count)
                            {
                                map["[Đáp án dự kiến]"] = TeacherUtils.NormalizeLessonContentText(expLines[aIdx++]);
                            }
                            else
                            {
                                removePara = true;
                            }
                        }

                        if (!removePara && Regex.IsMatch(pText, @"\[Tên\s*hoạt\s*động\]", RegexOptions.IgnoreCase))
                        {
                            var actObj = mainActs[mainIdx % mainActs.Count];
                            mainIdx++;
                            var actName = !string.IsNullOrWhiteSpace(actObj.Name) ? actObj.Name : (actObj.Title ?? "Hoạt động học tập");
                            map["[Tên hoạt động]"] = TeacherUtils.NormalizeLessonContentText(actName);
                        }

                        if (!removePara && Regex.IsMatch(pText, @"\[Nội\s*dung\s*bài\s*tập\]", RegexOptions.IgnoreCase))
                        {
                            var exAct = mainActs[exIdx % mainActs.Count];
                            exIdx++;
                            var exVal = !string.IsNullOrWhiteSpace(exAct.ExpectedProducts)
                                ? exAct.ExpectedProducts
                                : (!string.IsNullOrWhiteSpace(exAct.TeacherActions) ? exAct.TeacherActions : "Hoàn thành bài tập theo hướng dẫn của SGK.");
                            map["[Nội dung bài tập]"] = TeacherUtils.NormalizeLessonContentText(exVal);
                        }

                        if (removePara)
                        {
                            toRemove.Add(p);
                        }
                        else if (map.Count > 0)
                        {
                            ReplacePlaceholdersInParagraph(p, map, input);
                        }
                    }

                    foreach (var rp in toRemove)
                    {
                        if (cell.Elements<Paragraph>().Count() > 1)
                        {
                            rp.Remove();
                        }
                        else
                        {
                            ClearParagraphText(rp);
                        }
                    }
                }
            }
        }

        private static void RenderLinearActivitiesInOpenXmlBody(
            Body body,
            TemplateAnalysisProfile profile,
            TemplateSlotAssignment slots)
        {
            var bodyParagraphs = body.Elements<Paragraph>().ToList();
            var actHeading = bodyParagraphs.FirstOrDefault(p =>
                Regex.IsMatch(GetElementPlainText(p), @"^(?:[-–—•*]\s*)?(?:III|3)[\.\:\s\-]+(?:CÁC\s*HOẠT\s*ĐỘNG|TIẾN\s*TRÌNH|TỔ\s*CHỨC|HOẠT\s*ĐỘNG)", RegexOptions.IgnoreCase));

            var adjHeading = bodyParagraphs.FirstOrDefault(p =>
                Regex.IsMatch(GetElementPlainText(p), @"^(?:[-–—•*]\s*)?(?:IV|4)[\.\:\s\-]+(?:ĐIỀU\s*CHỈNH|RÚT\s*KINH\s*NGHIỆM)", RegexOptions.IgnoreCase));

            var fontName = !string.IsNullOrWhiteSpace(profile.Typography.DefaultFont) ? profile.Typography.DefaultFont : "Times New Roman";
            var fontSizeHalfPts = profile.Typography.DefaultFontSizePt > 0 ? (int)Math.Round(profile.Typography.DefaultFontSizePt * 2) : 28;
            var lineSpacing = profile.Typography.LineSpacingTwips ?? 288;

            // Remove direct body paragraphs between III and IV before re-inserting
            if (actHeading != null)
            {
                var toRemove = new List<OpenXmlElement>();
                var sibling = actHeading.NextSibling();
                while (sibling != null && sibling != adjHeading && !(sibling is SectionProperties))
                {
                    if (sibling is Paragraph)
                    {
                        toRemove.Add(sibling);
                    }
                    sibling = sibling.NextSibling();
                }
                foreach (var el in toRemove) el.Remove();
            }

            var newParas = new List<Paragraph>();
            foreach (var act in slots.Activities)
            {
                newParas.Add(CreatePara(JustificationValues.Left, 80, 40, lineSpacing,
                    CreateRun($"{act.ActivityNumber}. {act.Title}", fontName, fontSizeHalfPts, bold: true)));
                if (!string.IsNullOrWhiteSpace(act.TeacherContent))
                {
                    newParas.Add(CreatePara(JustificationValues.Left, 20, 40, lineSpacing,
                        CreateRun("Hoạt động của giáo viên:", fontName, fontSizeHalfPts, bold: true)));
                    foreach (var line in act.TeacherContent.Split('\n'))
                    {
                        if (!string.IsNullOrWhiteSpace(line))
                            newParas.Add(CreatePara(JustificationValues.Left, 0, 40, lineSpacing, CreateRun(line, fontName, fontSizeHalfPts)));
                    }
                }
                if (!string.IsNullOrWhiteSpace(act.StudentContent))
                {
                    newParas.Add(CreatePara(JustificationValues.Left, 20, 40, lineSpacing,
                        CreateRun("Hoạt động của học sinh:", fontName, fontSizeHalfPts, bold: true)));
                    foreach (var line in act.StudentContent.Split('\n'))
                    {
                        if (!string.IsNullOrWhiteSpace(line))
                            newParas.Add(CreatePara(JustificationValues.Left, 0, 40, lineSpacing, CreateRun(line, fontName, fontSizeHalfPts)));
                    }
                }
            }

            if (actHeading != null)
            {
                OpenXmlElement cursor = actHeading;
                foreach (var np in newParas)
                {
                    cursor.InsertAfterSelf(np);
                    cursor = np;
                }
            }
            else if (adjHeading != null)
            {
                foreach (var np in newParas)
                {
                    adjHeading.InsertBeforeSelf(np);
                }
            }
            else
            {
                var sectPr = body.Elements<SectionProperties>().LastOrDefault();
                foreach (var np in newParas)
                {
                    if (sectPr != null) sectPr.InsertBeforeSelf(np);
                    else body.Append(np);
                }
            }
        }

        private static void ApplySectionContentInBody(
            Body body,
            TemplateAnalysisProfile profile,
            TemplateSlotAssignment slots,
            LessonPlanRenderInput input)
        {
            // Fill Section I & II in-place if bracket placeholders exist; else replace direct body paragraphs
            var reqHeading = FindDirectSectionHeading(body, @"^(?:[-–—•*]\s*)?(?:I|1)[\.\:\s\-]+(?:YÊU\s*CẦU\s*CẦN\s*ĐẠT|MỤC\s*TIÊU)");
            var matHeading = FindDirectSectionHeading(body, @"^(?:[-–—•*]\s*)?(?:II|2)[\.\:\s\-]+(?:ĐỒ\s*DÙNG\s*DẠY|CHUẨN\s*BỊ|THIẾT\s*BỊ)");
            var adjHeading = FindDirectSectionHeading(body, @"^(?:[-–—•*]\s*)?(?:IV|4)[\.\:\s\-]+(?:ĐIỀU\s*CHỈNH|RÚT\s*KINH\s*NGHIỆM)");

            // Section IV (Adjustments) + Homework before Section IV
            if (adjHeading != null)
            {
                if (!string.IsNullOrWhiteSpace(slots.HomeworkText))
                {
                    var protoPPr = adjHeading.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
                    var hwPara = new Paragraph();
                    if (protoPPr != null) hwPara.Append(protoPPr);
                    hwPara.Append(CreateRun("Bài tập về nhà: ", profile.Typography.DefaultFont,
                        (int)Math.Round((profile.Typography.DefaultFontSizePt > 0 ? profile.Typography.DefaultFontSizePt : 14) * 2), bold: true));
                    hwPara.Append(CreateRun(slots.HomeworkText, profile.Typography.DefaultFont,
                        (int)Math.Round((profile.Typography.DefaultFontSizePt > 0 ? profile.Typography.DefaultFontSizePt : 14) * 2)));
                    adjHeading.InsertBeforeSelf(hwPara);
                }

                var adjRegion = GetSafeDirectBodyParagraphsAfterHeading(adjHeading);
                var hadUnresolvedAdjTag = adjRegion.Any(p => GetElementPlainText(p).IndexOf("{dieu_chinh_sau_bai_day}", StringComparison.OrdinalIgnoreCase) >= 0);
                if (!hadUnresolvedAdjTag)
                {
                    ReplaceDirectSectionParagraphs(adjHeading, adjRegion, slots.AdjustmentsLines, profile.Typography);
                }
            }

            // Section II (Materials)
            if (matHeading != null)
            {
                var matRegion = GetSafeDirectBodyParagraphsAfterHeading(matHeading);
                var filledInPlace = TryFillMaterialsSectionInPlace(matRegion, input);
                if (!filledInPlace && slots.MaterialsLines.Count > 0)
                {
                    ReplaceDirectSectionParagraphs(matHeading, matRegion, slots.MaterialsLines, profile.Typography);
                }
            }

            // Section I (Requirements)
            if (reqHeading != null)
            {
                var reqRegion = GetSafeDirectBodyParagraphsAfterHeading(reqHeading);
                var filledInPlace = TryFillRequirementsSectionInPlace(reqRegion, input);
                if (!filledInPlace && slots.RequirementsLines.Count > 0)
                {
                    ReplaceDirectSectionParagraphs(reqHeading, reqRegion, slots.RequirementsLines, profile.Typography);
                }
            }
        }

        private static bool TryFillRequirementsSectionInPlace(List<Paragraph> region, LessonPlanRenderInput input)
        {
            var hasPlaceholders = region.Any(p =>
            {
                var t = GetElementPlainText(p);
                return Regex.IsMatch(t, @"\[(?:Yêu\s*cầu\s*cần\s*đạt|Nội\s*dung\s*(?:cần\s*đạt|yêu\s*cầu)|Mục\s*tiêu|Năng\s*lực|Phẩm\s*chất|Kiến\s*thức)[^\]]*\]", RegexOptions.IgnoreCase);
            });
            if (!hasPlaceholders) return false;

            var comps = input.Requirements.Competencies;
            var specificPool = comps.Where(c => string.IsNullOrEmpty(c.Category) || c.Category == "specific")
                .Select(c => TeacherUtils.NormalizeLessonContentText(c.Description))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            var generalPool = comps.Where(c => c.Category == "general")
                .Select(c => TeacherUtils.NormalizeLessonContentText(c.Description))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            var qualityPool = input.Requirements.Qualities
                .Select(q => TeacherUtils.NormalizeLessonContentText(q))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            var allPool = new List<string>();
            allPool.AddRange(specificPool);
            allPool.AddRange(generalPool);
            allPool.AddRange(qualityPool);

            foreach (var p in region)
            {
                var text = GetElementPlainText(p);
                var bracketMatch = Regex.Match(text, @"\[([^\]]+)\]");
                if (!bracketMatch.Success) continue;

                string? val = null;
                var remove = false;

                if (Regex.IsMatch(text, @"tự\s*chủ|tự\s*học", RegexOptions.IgnoreCase))
                {
                    val = generalPool.FirstOrDefault(x => Regex.IsMatch(x, @"tự\s*chủ|tự\s*học", RegexOptions.IgnoreCase))
                          ?? generalPool.FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"giải\s*quyết\s*vấn\s*đề|sáng\s*tạo", RegexOptions.IgnoreCase))
                {
                    val = generalPool.FirstOrDefault(x => Regex.IsMatch(x, @"giải\s*quyết|sáng\s*tạo", RegexOptions.IgnoreCase))
                          ?? generalPool.Skip(1).FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"giao\s*tiếp|hợp\s*tác", RegexOptions.IgnoreCase))
                {
                    val = generalPool.FirstOrDefault(x => Regex.IsMatch(x, @"giao\s*tiếp|hợp\s*tác", RegexOptions.IgnoreCase))
                          ?? generalPool.Skip(2).FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"nhân\s*ái", RegexOptions.IgnoreCase))
                {
                    val = qualityPool.FirstOrDefault(x => Regex.IsMatch(x, @"nhân\s*ái", RegexOptions.IgnoreCase))
                          ?? qualityPool.FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"chăm\s*chỉ", RegexOptions.IgnoreCase))
                {
                    val = qualityPool.FirstOrDefault(x => Regex.IsMatch(x, @"chăm\s*chỉ", RegexOptions.IgnoreCase))
                          ?? qualityPool.Skip(1).FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"trách\s*nhiệm", RegexOptions.IgnoreCase))
                {
                    val = qualityPool.FirstOrDefault(x => Regex.IsMatch(x, @"trách\s*nhiệm", RegexOptions.IgnoreCase))
                          ?? qualityPool.Skip(2).FirstOrDefault() ?? PopFirst(allPool) ?? string.Empty;
                }
                else if (Regex.IsMatch(text, @"Năng\s*lực\s*đặc\s*thù", RegexOptions.IgnoreCase))
                {
                    val = specificPool.Count > 0 ? string.Join("; ", specificPool) : (PopFirst(allPool) ?? string.Empty);
                }
                else if (Regex.IsMatch(text, @"Năng\s*lực\s*chung", RegexOptions.IgnoreCase))
                {
                    val = generalPool.Count > 0 ? string.Join("; ", generalPool) : (PopFirst(allPool) ?? string.Empty);
                }
                else if (Regex.IsMatch(text, @"Phẩm\s*chất", RegexOptions.IgnoreCase))
                {
                    val = qualityPool.Count > 0 ? string.Join("; ", qualityPool) : (PopFirst(allPool) ?? string.Empty);
                }
                else if (Regex.IsMatch(text, @"\[(?:Yêu\s*cầu\s*cần\s*đạt|Nội\s*dung\s*cần\s*đạt)[^\]]*\]", RegexOptions.IgnoreCase))
                {
                    val = PopFirst(allPool);
                    if (val == null) remove = true;
                }

                if (remove)
                {
                    p.Remove();
                }
                else if (val != null)
                {
                    ReplacePlaceholdersInParagraph(p, new Dictionary<string, string>(StringComparer.Ordinal)
                    {
                        [bracketMatch.Value] = val
                    }, input);
                }
            }

            return true;
        }

        private static bool TryFillMaterialsSectionInPlace(List<Paragraph> region, LessonPlanRenderInput input)
        {
            var hasPlaceholders = region.Any(p =>
            {
                var t = GetElementPlainText(p);
                return Regex.IsMatch(t, @"\[(?:Đồ\s*dùng|Thiết\s*bị|Chuẩn\s*bị|SGK,\s*học\s*liệu)[^\]]*\]", RegexOptions.IgnoreCase);
            });
            if (!hasPlaceholders) return false;

            var teacherList = input.Materials.Teacher
                .Select(TeacherUtils.NormalizeLessonContentText)
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            var studentList = input.Materials.Students
                .Select(TeacherUtils.NormalizeLessonContentText)
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            var teacherMats = teacherList.Count > 0
                ? string.Join("; ", teacherList)
                : "SGK, kế hoạch bài dạy, bài giảng điện tử / tranh ảnh.";
            var studentMats = studentList.Count > 0
                ? string.Join("; ", studentList)
                : "SGK, vở bài tập, đồ dùng học tập.";

            for (var i = 0; i < region.Count; i++)
            {
                var p = region[i];
                var text = GetElementPlainText(p);
                var phMatch = Regex.Match(text, @"\[(?:Đồ\s*dùng|Thiết\s*bị|Học\s*liệu|Chuẩn\s*bị|SGK|Sách)[^\]]*\]", RegexOptions.IgnoreCase);
                if (!phMatch.Success) continue;

                string replacement;
                if (Regex.IsMatch(text, @"GV|giáo\s*viên", RegexOptions.IgnoreCase))
                {
                    replacement = teacherMats;
                }
                else if (Regex.IsMatch(text, @"HS|học\s*sinh", RegexOptions.IgnoreCase))
                {
                    replacement = studentMats;
                }
                else
                {
                    replacement = (i == region.Count - 1 && i > 0)
                        ? "Học sinh: " + studentMats
                        : "Giáo viên: " + teacherMats;
                }

                ReplacePlaceholdersInParagraph(p, new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    [phMatch.Value] = replacement
                }, input);
            }

            return true;
        }

        private static Paragraph? FindDirectSectionHeading(Body body, string regexPattern)
        {
            foreach (var p in body.Elements<Paragraph>())
            {
                var text = GetElementPlainText(p);
                if (Regex.IsMatch(text, regexPattern, RegexOptions.IgnoreCase))
                {
                    return p;
                }
            }
            return null;
        }

        private static List<Paragraph> GetSafeDirectBodyParagraphsAfterHeading(Paragraph heading)
        {
            var result = new List<Paragraph>();
            var sibling = heading.NextSibling();
            while (sibling != null)
            {
                if (sibling is Table || sibling is SdtBlock || sibling is SectionProperties) break;
                if (sibling is Paragraph p)
                {
                    var txt = GetElementPlainText(p);
                    if (Regex.IsMatch(txt, @"^(?:[-–—•*]\s*)?(?:I|II|III|IV|V)[\.\:\s\-]+", RegexOptions.IgnoreCase) &&
                        !Regex.IsMatch(txt, @"^\d+[\.\)]\s+"))
                    {
                        break;
                    }
                    result.Add(p);
                }
                sibling = sibling.NextSibling();
            }
            return result;
        }

        private static void ReplaceDirectSectionParagraphs(
            Paragraph heading,
            List<Paragraph> existingBodyParas,
            List<string> newLines,
            TemplateTypography typography)
        {
            var hasExistingBody = existingBodyParas.Count > 0;
            var protoPara = hasExistingBody ? existingBodyParas[0] : heading;
            var protoPPr = protoPara.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
            var protoRPr = hasExistingBody
                ? protoPara.Descendants<Run>().FirstOrDefault()?.RunProperties?.CloneNode(true) as RunProperties
                : null;
            if (protoRPr != null && !hasExistingBody)
            {
                foreach (var b in protoRPr.Elements<Bold>().ToList()) b.Remove();
            }

            foreach (var oldP in existingBodyParas)
            {
                oldP.Remove();
            }

            var fontName = !string.IsNullOrWhiteSpace(typography.DefaultFont) ? typography.DefaultFont : "Times New Roman";
            var fontSizeHalfPts = typography.DefaultFontSizePt > 0 ? (int)Math.Round(typography.DefaultFontSizePt * 2) : 28;

            OpenXmlElement cursor = heading;
            foreach (var line in newLines)
            {
                var newP = new Paragraph();
                if (protoPPr != null) newP.Append((ParagraphProperties)protoPPr.CloneNode(true));

                var run = new Run();
                if (protoRPr != null)
                {
                    run.Append((RunProperties)protoRPr.CloneNode(true));
                }
                else
                {
                    run.Append(new RunProperties(
                        new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                        new FontSize { Val = fontSizeHalfPts.ToString() },
                        new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() }));
                }
                run.Append(new Text(line) { Space = SpaceProcessingModeValues.Preserve });
                newP.Append(run);

                cursor.InsertAfterSelf(newP);
                cursor = newP;
            }
        }

        private static TableRow SynthesizePrototypeRowFromHeader(TableRow headerRow)
        {
            var newRow = new TableRow(new TableRowProperties(new CantSplit()));
            var cells = headerRow.Elements<TableCell>().ToList();
            foreach (var hc in cells)
            {
                var tcPr = hc.TableCellProperties?.CloneNode(true) as TableCellProperties ?? new TableCellProperties();
                var shd = tcPr.GetFirstChild<Shading>();
                shd?.Remove();
                newRow.Append(new TableCell(tcPr, new Paragraph(new Run(new Text(string.Empty)))));
            }
            return newRow;
        }

        private static TableRow BuildClonedActivityRow(
            TableRow prototypeTemplate,
            ActivitySlotAssignment act,
            int teacherCol,
            int studentCol,
            int? phaseCol,
            int? productCol)
        {
            var newRow = (TableRow)prototypeTemplate.CloneNode(true);
            var cells = newRow.Elements<TableCell>().ToList();
            var ranges = ComputeLogicalCellRanges(cells);

            foreach (var cr in ranges)
            {
                var tc = cr.Cell;
                var tcPr = tc.GetFirstChild<TableCellProperties>();
                if (tcPr != null)
                {
                    foreach (var vm in tcPr.Elements<VerticalMerge>().ToList())
                    {
                        vm.Remove();
                    }
                }

                var protoPara = tc.Elements<Paragraph>().FirstOrDefault();
                var protoPPr = protoPara?.ParagraphProperties?.CloneNode(true) as ParagraphProperties;
                var protoRPr = protoPara?.Descendants<Run>().FirstOrDefault()?.RunProperties?.CloneNode(true) as RunProperties;

                string? content = null;
                var boldFirstLine = false;
                if (cr.Start <= teacherCol && cr.End >= teacherCol)
                {
                    content = act.TeacherContent;
                    boldFirstLine = phaseCol == null;
                }
                else if (cr.Start <= studentCol && cr.End >= studentCol)
                {
                    content = act.StudentContent;
                }
                else if (phaseCol.HasValue && cr.Start <= phaseCol.Value && cr.End >= phaseCol.Value)
                {
                    content = act.HeaderText;
                    boldFirstLine = true;
                }
                else if (productCol.HasValue && cr.Start <= productCol.Value && cr.End >= productCol.Value)
                {
                    content = act.ExpectedProductContent;
                }

                foreach (var oldP in tc.Elements<Paragraph>().ToList())
                {
                    oldP.Remove();
                }

                if (string.IsNullOrWhiteSpace(content))
                {
                    var emptyP = new Paragraph();
                    if (protoPPr != null) emptyP.Append((ParagraphProperties)protoPPr.CloneNode(true));
                    tc.Append(emptyP);
                }
                else
                {
                    var lines = content!.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
                    for (var i = 0; i < lines.Length; i++)
                    {
                        var line = lines[i].TrimEnd();
                        if (line.Length == 0) continue;

                        var p = new Paragraph();
                        if (protoPPr != null) p.Append((ParagraphProperties)protoPPr.CloneNode(true));

                        var rPr = protoRPr != null ? (RunProperties)protoRPr.CloneNode(true) : new RunProperties();
                        if (i == 0 && boldFirstLine && rPr.GetFirstChild<Bold>() == null)
                        {
                            rPr.Append(new Bold());
                        }
                        p.Append(new Run(rPr, new Text(line) { Space = SpaceProcessingModeValues.Preserve }));
                        tc.Append(p);
                    }

                    if (!tc.Elements<Paragraph>().Any())
                    {
                        var emptyP = new Paragraph();
                        if (protoPPr != null) emptyP.Append((ParagraphProperties)protoPPr.CloneNode(true));
                        tc.Append(emptyP);
                    }
                }
            }

            return newRow;
        }

        private static List<(TableCell Cell, int Start, int End)> ComputeLogicalCellRanges(List<TableCell> cells)
        {
            var list = new List<(TableCell, int, int)>(cells.Count);
            var col = 0;
            foreach (var cell in cells)
            {
                var span = 1;
                var gs = cell.TableCellProperties?.GetFirstChild<GridSpan>();
                if (gs?.Val != null && gs.Val.Value > 1)
                {
                    span = gs.Val.Value;
                }
                list.Add((cell, col, col + span - 1));
                col += span;
            }
            return list;
        }

        private static void ReplacePlaceholdersInParagraph(
            Paragraph paragraph,
            Dictionary<string, string> placeholderMap,
            LessonPlanRenderInput input)
        {
            var effectiveMap = new Dictionary<string, string>(placeholderMap, StringComparer.Ordinal);
            AddContextualBracketMappings(effectiveMap, input);

            var sortedKeys = effectiveMap.Keys.OrderByDescending(k => k.Length).ToList();

            for (var safety = 0; safety < 50; safety++)
            {
                var texts = CollectNonFallbackTextElements(paragraph);
                if (texts.Count == 0) break;

                var fullText = string.Concat(texts.Select(t => t.Text ?? string.Empty));
                if (string.IsNullOrEmpty(fullText)) break;

                var foundIdx = -1;
                var targetLen = 0;
                var matchedValue = string.Empty;

                foreach (var key in sortedKeys)
                {
                    if (!effectiveMap.TryGetValue(key, out var val)) continue;

                    var variants = BuildKeyVariants(key);
                    foreach (var variant in variants)
                    {
                        var idx = fullText.IndexOf(variant, StringComparison.Ordinal);
                        var len = variant.Length;

                        if (idx < 0 && variant.StartsWith("[", StringComparison.Ordinal) && variant.EndsWith("]", StringComparison.Ordinal))
                        {
                            var inner = variant.Substring(1, variant.Length - 2);
                            var flexPattern = @"\[\s*" + Regex.Replace(Regex.Escape(inner), @"\\\s+", @"\s*") + @"\s*\]";
                            var m = Regex.Match(fullText, flexPattern, RegexOptions.IgnoreCase);
                            if (m.Success)
                            {
                                idx = m.Index;
                                len = m.Length;
                            }
                        }

                        if (idx >= 0)
                        {
                            foundIdx = idx;
                            targetLen = len;
                            matchedValue = val;

                            var textBefore = fullText.Substring(0, idx);
                            if (Regex.IsMatch(textBefore, @"(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*$", RegexOptions.IgnoreCase))
                            {
                                matchedValue = Regex.Replace(
                                    matchedValue,
                                    @"^(?:Luyện\s*đọc|Luyện\s*tập|Luyện\s*từ\s*và\s*câu|Viết|Nghe\s*-\s*viết|HĐTCĐ|Sinh\s*hoạt\s*lớp|Bài(?:\s*học|\s*dạy)?)\s*[:：\-]?\s*",
                                    string.Empty,
                                    RegexOptions.IgnoreCase).Trim();
                            }
                            break;
                        }
                    }

                    if (foundIdx >= 0) break;
                }

                if (foundIdx < 0) break;

                ApplyTextSpanReplacement(texts, foundIdx, foundIdx + targetLen, matchedValue);
            }
        }

        private static List<string> BuildKeyVariants(string rawKey)
        {
            if (rawKey.IndexOf('[') >= 0 || rawKey.IndexOf(']') >= 0)
            {
                return new List<string> { rawKey, rawKey.ToLowerInvariant(), rawKey.ToUpperInvariant() };
            }

            var clean = rawKey.Trim('{', '}');
            return new List<string> { "{{" + clean + "}}", "{" + clean + "}" };
        }

        private static void AddContextualBracketMappings(Dictionary<string, string> map, LessonPlanRenderInput input)
        {
            var period = input.Schedule?.PeriodNumber?.ToString() ?? input.Options?.PeriodNumber?.ToString();
            if (!string.IsNullOrWhiteSpace(period))
            {
                foreach (var kv in OoxmlTextWriter.BuildTietPlaceholderVariants(period!))
                {
                    map[kv.Key] = kv.Value;
                }
            }

            var part = input.Identity.LessonPart ?? input.Schedule?.LessonPart;
            if (!string.IsNullOrWhiteSpace(part))
            {
                var m = Regex.Match(part!, @"\d+");
                if (m.Success)
                {
                    map["(T[...])"] = $"(T{m.Value})";
                    map["(t[...])"] = $"(T{m.Value})";
                    map["T[...]"] = $"T{m.Value}";
                    map["t[...]"] = $"T{m.Value}";
                }
            }

            var lessonNum = input.Identity.LessonNumber ?? input.Schedule?.LessonNumber;
            if (string.IsNullOrWhiteSpace(lessonNum) && !string.IsNullOrWhiteSpace(input.Identity.LessonTitle))
            {
                var m = Regex.Match(input.Identity.LessonTitle, @"bài\s*(\d+)", RegexOptions.IgnoreCase);
                if (m.Success) lessonNum = m.Groups[1].Value;
            }
            if (!string.IsNullOrWhiteSpace(lessonNum))
            {
                map["BÀI [...]"] = $"BÀI {lessonNum}";
                map["Bài [...]"] = $"BÀI {lessonNum}";
                map["bài [...]"] = $"BÀI {lessonNum}";
                map["BÀI [..]"] = $"BÀI {lessonNum}";
                map["Bài [..]"] = $"BÀI {lessonNum}";
            }

            if (!string.IsNullOrWhiteSpace(input.Identity.LessonTitle))
            {
                var topicMatch = Regex.Match(input.Identity.LessonTitle, @"chủ\s*(?:đề|điểm)\s*(\d+)", RegexOptions.IgnoreCase);
                if (topicMatch.Success)
                {
                    var topicNum = topicMatch.Groups[1].Value;
                    map["CHỦ ĐỀ [...]"] = $"CHỦ ĐỀ {topicNum}";
                    map["Chủ đề [...]"] = $"CHỦ ĐỀ {topicNum}";
                    map["CHỦ ĐIỂM [...]"] = $"CHỦ ĐIỂM {topicNum}";
                    map["Chủ điểm [...]"] = $"CHỦ ĐIỂM {topicNum}";
                }
            }
        }

        private static void ApplySemanticHeaderLabel(
            List<Paragraph> bodyParagraphs,
            ParagraphMappingEntry? mapping,
            string value,
            string labelPattern)
        {
            if (mapping == null || !mapping.ParagraphIndex.HasValue || string.IsNullOrWhiteSpace(value)) return;
            if (string.Equals(mapping.Type, "tag", StringComparison.OrdinalIgnoreCase)) return;
            if (!string.IsNullOrEmpty(mapping.Evidence) &&
                (mapping.Evidence!.IndexOf('[') >= 0 || mapping.Evidence.IndexOf('{') >= 0))
            {
                // Already handled by explicit placeholder replacement in Step 2
                return;
            }

            var idx = mapping.ParagraphIndex.Value;
            Paragraph? p = null;
            if (idx >= 0 && idx < bodyParagraphs.Count)
            {
                var candidate = bodyParagraphs[idx];
                if (Regex.IsMatch(GetElementPlainText(candidate), labelPattern, RegexOptions.IgnoreCase))
                {
                    p = candidate;
                }
            }
            if (p == null)
            {
                p = bodyParagraphs.Take(15).FirstOrDefault(bp =>
                    Regex.IsMatch(GetElementPlainText(bp), labelPattern, RegexOptions.IgnoreCase));
            }
            if (p == null) return;
            var texts = CollectNonFallbackTextElements(p);
            if (texts.Count == 0) return;

            var fullText = string.Concat(texts.Select(t => t.Text ?? string.Empty));
            var m = Regex.Match(fullText, labelPattern, RegexOptions.IgnoreCase);
            if (!m.Success) return;

            var prefixEnd = m.Index + m.Length;
            var after = fullText.Substring(prefixEnd);
            var nextField = Regex.Match(after, @"(\t{1,}|\s{3,})(?=[A-ZĐÀ-Ỹ][a-zà-ỹ]+\s*:)");
            var valEnd = nextField.Success ? prefixEnd + nextField.Index : fullText.Length;

            var beforeSlice = fullText.Substring(0, prefixEnd);
            var needsLeadingSpace = beforeSlice.Length > 0 && !beforeSlice.EndsWith(" ", StringComparison.Ordinal) && !beforeSlice.EndsWith("\t", StringComparison.Ordinal);
            var replacement = (needsLeadingSpace ? " " : string.Empty) + value.Trim();

            ApplyTextSpanReplacement(texts, prefixEnd, valEnd, replacement);
        }

        private static void ApplyTextSpanReplacement(List<Text> texts, int startChar, int endChar, string replacementValue)
        {
            var charCounter = 0;
            var startIdx = -1;
            var startOffset = 0;
            var endIdx = -1;
            var endOffset = 0;

            for (var i = 0; i < texts.Count; i++)
            {
                var txt = texts[i].Text ?? string.Empty;
                var len = txt.Length;
                var runStart = charCounter;
                var runEnd = charCounter + len;

                if (startIdx == -1 && startChar >= runStart && (startChar < runEnd || (startChar == runEnd && startChar == endChar)))
                {
                    startIdx = i;
                    startOffset = startChar - runStart;
                }
                if (endChar >= runStart && endChar <= runEnd)
                {
                    endIdx = i;
                    endOffset = endChar - runStart;
                    if (startIdx != -1) break;
                }
                charCounter += len;
            }

            if (startIdx == -1 || endIdx == -1) return;

            if (startIdx == endIdx)
            {
                var target = texts[startIdx];
                var orig = target.Text ?? string.Empty;
                var before = orig.Substring(0, startOffset);
                var after = orig.Substring(endOffset);
                SetTextWithLineBreaks(target, before + replacementValue + after);
            }
            else
            {
                var first = texts[startIdx];
                var firstOrig = first.Text ?? string.Empty;
                var before = firstOrig.Substring(0, startOffset);

                var last = texts[endIdx];
                var lastOrig = last.Text ?? string.Empty;
                var after = lastOrig.Substring(endOffset);

                for (var k = startIdx + 1; k < endIdx; k++)
                {
                    texts[k].Text = string.Empty;
                }

                last.Text = after;
                last.Space = SpaceProcessingModeValues.Preserve;
                SetTextWithLineBreaks(first, before + replacementValue);
            }
        }

        private static void SetTextWithLineBreaks(Text target, string value)
        {
            var normalized = (value ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
            if (normalized.IndexOf('\n') < 0)
            {
                target.Text = normalized;
                target.Space = SpaceProcessingModeValues.Preserve;
                return;
            }

            var lines = normalized.Split('\n');
            target.Text = lines[0];
            target.Space = SpaceProcessingModeValues.Preserve;

            OpenXmlElement cursor = target;
            for (var i = 1; i < lines.Length; i++)
            {
                var br = new Break();
                cursor.InsertAfterSelf(br);
                var nextT = new Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve };
                br.InsertAfterSelf(nextT);
                cursor = nextT;
            }
        }

        private static List<Text> CollectNonFallbackTextElements(OpenXmlElement root)
        {
            var result = new List<Text>();
            CollectNonFallbackTextElementsRecursive(root, result);
            return result;
        }

        private static void CollectNonFallbackTextElementsRecursive(OpenXmlElement element, List<Text> result)
        {
            foreach (var child in element.ChildElements)
            {
                var local = child.LocalName;
                if (local == "Fallback" || local == "del" || local == "pPr" || local == "rPr") continue;
                if (child is Text t)
                {
                    result.Add(t);
                }
                else
                {
                    CollectNonFallbackTextElementsRecursive(child, result);
                }
            }
        }

        private static IEnumerable<Paragraph> EnumerateAllNonFallbackParagraphs(OpenXmlElement root)
        {
            foreach (var child in root.ChildElements)
            {
                var local = child.LocalName;
                if (local == "Fallback" || local == "del" || local == "sectPr") continue;
                if (child is Paragraph p)
                {
                    if (p.HasChildren)
                    {
                        yield return p;
                    }
                }
                else
                {
                    foreach (var nested in EnumerateAllNonFallbackParagraphs(child))
                    {
                        yield return nested;
                    }
                }
            }
        }

        private static string GetElementPlainText(OpenXmlElement element)
        {
            var sb = new StringBuilder();
            foreach (var t in CollectNonFallbackTextElements(element))
            {
                sb.Append(t.Text);
            }
            return sb.ToString().Trim();
        }

        private static void ClearParagraphText(Paragraph p)
        {
            foreach (var t in p.Descendants<Text>())
            {
                t.Text = string.Empty;
            }
        }

        private static bool IsSignatureRowText(string text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            var lower = text.ToLowerInvariant();
            foreach (var kw in SignatureKeywords)
            {
                if (lower.IndexOf(kw, StringComparison.Ordinal) >= 0) return true;
            }
            return lower.IndexOf("xác nhận của", StringComparison.Ordinal) >= 0 ||
                   lower.IndexOf("duyệt của", StringComparison.Ordinal) >= 0;
        }

        private static List<string> SplitIntoKeyPoints(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return new List<string>();
            var str = text!.Trim();
            var lines = str.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None)
                .Select(l => Regex.Replace(l, @"^[-+*•\d.)\s]+", string.Empty).Trim())
                .Where(l => l.Length > 3)
                .ToList();
            if (lines.Count > 1) return lines;

            var sentences = Regex.Split(str, @"(?<=[.!?])\s+")
                .Select(s => Regex.Replace(s, @"^[-+*•\d.)\s]+", string.Empty).Trim())
                .Where(s => s.Length > 5)
                .ToList();
            return sentences.Count > 0 ? sentences : new List<string> { str };
        }

        private static string? PopFirst(List<string> list)
        {
            if (list.Count == 0) return null;
            var first = list[0];
            list.RemoveAt(0);
            return first;
        }

        private static Styles BuildLessonPlanStyles(string fontName, int fontSizeHalfPts, int lineSpacing)
        {
            var docDefaults = new DocDefaults(
                new RunPropertiesDefault(new RunProperties(
                    new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                    new FontSize { Val = fontSizeHalfPts.ToString() },
                    new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() },
                    new Color { Val = "000000" })),
                new ParagraphPropertiesDefault(new ParagraphProperties(
                    new SpacingBetweenLines { After = "80", Line = lineSpacing.ToString(), LineRule = LineSpacingRuleValues.Auto })));

            var normalStyle = new Style(
                new StyleName { Val = "Normal" },
                new PrimaryStyle(),
                new StyleRunProperties(
                    new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                    new FontSize { Val = fontSizeHalfPts.ToString() },
                    new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() },
                    new Color { Val = "000000" }),
                new StyleParagraphProperties(
                    new SpacingBetweenLines { After = "80", Line = lineSpacing.ToString(), LineRule = LineSpacingRuleValues.Auto }))
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true
            };

            return new Styles(docDefaults, normalStyle);
        }

        private static List<Paragraph> BuildMultilineParagraphs(
            string? text,
            string fontName,
            int fontSizeHalfPts,
            int lineSpacing,
            bool boldFirstLine)
        {
            var list = new List<Paragraph>();
            if (string.IsNullOrWhiteSpace(text))
            {
                list.Add(CreatePara(JustificationValues.Left, 20, 40, lineSpacing, CreateRun(string.Empty, fontName, fontSizeHalfPts)));
                return list;
            }

            var lines = text!.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i].TrimEnd();
                if (line.Length == 0) continue;
                list.Add(CreatePara(JustificationValues.Left, 20, 40, lineSpacing,
                    CreateRun(line, fontName, fontSizeHalfPts, bold: i == 0 && boldFirstLine)));
            }

            if (list.Count == 0)
            {
                list.Add(CreatePara(JustificationValues.Left, 20, 40, lineSpacing, CreateRun(string.Empty, fontName, fontSizeHalfPts)));
            }
            return list;
        }

        private static TableCell BuildStyledTableCell(int widthDxa, string? shadingHex, int? gridSpan, IEnumerable<OpenXmlElement> children)
        {
            var tcPr = new TableCellProperties(
                new TableCellWidth { Width = widthDxa.ToString(), Type = TableWidthUnitValues.Dxa });

            if (gridSpan.HasValue && gridSpan.Value > 1)
            {
                tcPr.Append(new GridSpan { Val = gridSpan.Value });
            }
            if (!string.IsNullOrWhiteSpace(shadingHex))
            {
                tcPr.Append(new Shading { Val = ShadingPatternValues.Clear, Color = "auto", Fill = shadingHex });
            }

            var cell = new TableCell(tcPr);
            foreach (var child in children)
            {
                cell.Append(child);
            }
            return cell;
        }

        private static Paragraph CreatePara(
            JustificationValues align,
            int spaceBefore,
            int spaceAfter,
            int lineSpacing,
            params OpenXmlElement[] runs)
        {
            var pPr = new ParagraphProperties(
                new Justification { Val = align },
                new SpacingBetweenLines
                {
                    Before = spaceBefore.ToString(),
                    After = spaceAfter.ToString(),
                    Line = lineSpacing.ToString(),
                    LineRule = LineSpacingRuleValues.Auto
                });

            var p = new Paragraph(pPr);
            foreach (var r in runs)
            {
                p.Append(r);
            }
            return p;
        }

        private static Run CreateRun(string text, string fontName, int fontSizeHalfPts, bool bold = false, bool italic = false)
        {
            var rPr = new RunProperties(
                new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                new FontSize { Val = fontSizeHalfPts.ToString() },
                new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() },
                new Color { Val = "000000" });
            if (bold) rPr.Append(new Bold());
            if (italic) rPr.Append(new Italic());
            return new Run(rPr, new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
        }

        private static List<string> FormatRequirementsLines(LessonPlanRequirements? requirements)
        {
            var lines = new List<string>();
            if (requirements == null) return lines;

            var specific = requirements.Competencies
                .Where(c => string.IsNullOrEmpty(c.Category) || c.Category == "specific")
                .Select(c => TeacherUtils.NormalizeLessonContentText(c.Description))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            var general = requirements.Competencies
                .Where(c => c.Category == "general")
                .Select(c => TeacherUtils.NormalizeLessonContentText(c.Description))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            var qualities = requirements.Qualities
                .Select(q => TeacherUtils.NormalizeLessonContentText(q))
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            lines.Add("1. Về năng lực:");
            if (specific.Count > 0)
            {
                lines.Add("a) Năng lực đặc thù:");
                foreach (var s in specific) AddBulletLines(lines, s);
            }
            if (general.Count > 0)
            {
                lines.Add("b) Năng lực chung:");
                foreach (var g in general) AddBulletLines(lines, g);
            }
            if (qualities.Count > 0)
            {
                lines.Add("2. Về phẩm chất:");
                foreach (var q in qualities) AddBulletLines(lines, q);
            }

            return lines;
        }

        private static List<string> FormatMaterialsLines(LessonPlanMaterials? materials)
        {
            var lines = new List<string>();
            if (materials == null) return lines;

            var teacher = materials.Teacher
                .Select(TeacherUtils.NormalizeLessonContentText)
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();
            var students = materials.Students
                .Select(TeacherUtils.NormalizeLessonContentText)
                .Where(s => !string.IsNullOrEmpty(s))
                .ToList();

            if (teacher.Count > 0)
            {
                lines.Add("1. Giáo viên:");
                foreach (var t in teacher) AddBulletLines(lines, t);
            }
            if (students.Count > 0)
            {
                lines.Add("2. Học sinh:");
                foreach (var s in students) AddBulletLines(lines, s);
            }
            return lines;
        }

        private static void AddBulletLines(List<string> target, string normalizedText)
        {
            var sub = normalizedText.Split('\n');
            for (var i = 0; i < sub.Length; i++)
            {
                var line = sub[i].Trim();
                if (string.IsNullOrEmpty(line)) continue;
                target.Add(i == 0 && !line.StartsWith("-", StringComparison.Ordinal) ? "- " + line : line);
            }
        }

        private static bool IsTableTargetedSection(SectionMappingEntry? entry)
        {
            return entry != null &&
                   (string.Equals(entry.TargetType, "table", StringComparison.OrdinalIgnoreCase) ||
                    entry.InsideTable == true ||
                    entry.TableIndex.HasValue);
        }

        private static string NormalizeText(string? str)
        {
            if (string.IsNullOrWhiteSpace(str)) return string.Empty;
            return Regex.Replace(str!.ToLowerInvariant(), @"\s+", " ").Trim();
        }

        private static string? MatchKeywordList(string? text, string[] keywords)
        {
            var norm = NormalizeText(text);
            if (string.IsNullOrEmpty(norm)) return null;
            foreach (var kw in keywords)
            {
                if (norm == kw ||
                    norm.StartsWith(kw + " ", StringComparison.Ordinal) ||
                    norm.EndsWith(" " + kw, StringComparison.Ordinal) ||
                    norm.IndexOf(" " + kw + " ", StringComparison.Ordinal) >= 0 ||
                    norm.IndexOf(kw, StringComparison.Ordinal) >= 0)
                {
                    return kw;
                }
            }
            return null;
        }

        private static void ValidateParagraphOverride(string key, ManualParagraphOverride? mo, int paragraphCount, List<TemplateIssue> errors)
        {
            if (mo == null || !mo.ParagraphIndex.HasValue) return;
            var pIdx = mo.ParagraphIndex.Value;
            if (pIdx < 0 || pIdx >= paragraphCount)
            {
                errors.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"paragraphIndex ({pIdx}) của {key} nằm ngoài phạm vi đoạn văn (0..{paragraphCount - 1})."
                });
            }
        }

        private static void ValidateSectionOverride(string key, ManualSectionOverride? mo, int paragraphCount, List<TemplateIssue> errors)
        {
            if (mo == null) return;
            if (mo.StartParagraphIndex.HasValue && (mo.StartParagraphIndex.Value < 0 || mo.StartParagraphIndex.Value >= paragraphCount))
            {
                errors.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"startParagraphIndex ({mo.StartParagraphIndex.Value}) của {key} nằm ngoài phạm vi đoạn văn."
                });
            }
            if (mo.EndParagraphIndex.HasValue && (mo.EndParagraphIndex.Value < 0 || mo.EndParagraphIndex.Value >= paragraphCount))
            {
                errors.Add(new TemplateIssue
                {
                    Code = "MAPPING_PARAGRAPH_OUT_OF_RANGE",
                    Message = $"endParagraphIndex ({mo.EndParagraphIndex.Value}) của {key} nằm ngoài phạm vi đoạn văn."
                });
            }
            if (mo.StartParagraphIndex.HasValue && mo.EndParagraphIndex.HasValue &&
                mo.StartParagraphIndex.Value > mo.EndParagraphIndex.Value)
            {
                errors.Add(new TemplateIssue
                {
                    Code = "INVALID_TEMPLATE_MAPPING",
                    Message = $"startParagraphIndex không được lớn hơn endParagraphIndex trong {key}."
                });
            }
        }

        private static PrototypeRowInfo? BuildPrototypeRowInfo(DocxTableInfo? tableObj, int? protoRowIdx)
        {
            if (tableObj == null || !protoRowIdx.HasValue || protoRowIdx.Value < 0 || protoRowIdx.Value >= tableObj.Rows.Count)
            {
                return null;
            }
            var row = tableObj.Rows[protoRowIdx.Value];
            return new PrototypeRowInfo
            {
                RowIndex = protoRowIdx.Value,
                IsHeader = row.IsHeader,
                CantSplit = row.CantSplit,
                Cells = row.Cells.Select(c => new PrototypeCellInfo
                {
                    CellIndex = c.CellIndex,
                    LogicalStartColumn = c.LogicalStartColumn,
                    LogicalEndColumn = c.LogicalEndColumn,
                    GridSpan = c.GridSpan,
                    VMerge = c.VMerge,
                    WidthTwips = c.WidthTwips,
                    Shading = c.Shading,
                    SlotRole = c.SlotRole
                }).ToList()
            };
        }

        private static bool HasActivityHeaderRows(DocxTableInfo? tableObj)
        {
            if (tableObj == null) return false;
            return tableObj.Rows.Any(r => r.Cells.Any(c => string.Equals(c.SlotRole, "activity_header", StringComparison.Ordinal)));
        }

        private static List<string> CollectDistinctSlotRoles(DocxTableInfo? tableObj)
        {
            if (tableObj == null) return new List<string>();
            var set = new HashSet<string>(StringComparer.Ordinal);
            var list = new List<string>();
            foreach (var r in tableObj.Rows)
            {
                foreach (var c in r.Cells)
                {
                    if (!string.IsNullOrEmpty(c.SlotRole) && set.Add(c.SlotRole!))
                    {
                        list.Add(c.SlotRole!);
                    }
                }
            }
            return list;
        }

        private static void ApplyActivityColumnSlotRoles(DocxTableInfo tableObj, ActivityTableMapping mapping)
        {
            foreach (var row in tableObj.Rows)
            {
                foreach (var cell in row.Cells)
                {
                    var spansFull = !row.IsHeader && cell.GridSpan >= 2 && row.Cells.Count == 1;
                    if (spansFull)
                    {
                        cell.SlotRole = "activity_header";
                    }
                    else if (mapping.TeacherColumn.HasValue &&
                             cell.LogicalStartColumn <= mapping.TeacherColumn.Value &&
                             cell.LogicalEndColumn >= mapping.TeacherColumn.Value)
                    {
                        cell.SlotRole = "teacher_column";
                    }
                    else if (mapping.StudentColumn.HasValue &&
                             cell.LogicalStartColumn <= mapping.StudentColumn.Value &&
                             cell.LogicalEndColumn >= mapping.StudentColumn.Value)
                    {
                        cell.SlotRole = "student_column";
                    }
                    else if (mapping.PhaseColumn.HasValue &&
                             cell.LogicalStartColumn <= mapping.PhaseColumn.Value &&
                             cell.LogicalEndColumn >= mapping.PhaseColumn.Value)
                    {
                        cell.SlotRole = "phase_column";
                    }
                    else if (mapping.ExpectedProductColumn.HasValue &&
                             cell.LogicalStartColumn <= mapping.ExpectedProductColumn.Value &&
                             cell.LogicalEndColumn >= mapping.ExpectedProductColumn.Value)
                    {
                        cell.SlotRole = "expected_product_column";
                    }
                }
            }
        }

        private static void ApplyParagraphOverride(
            ManualParagraphOverride? mo,
            string key,
            TemplateMappings mappings,
            Dictionary<string, double> confidence,
            Action<TemplateMappings, ParagraphMappingEntry> setter,
            Func<TemplateMappings, ParagraphMappingEntry?> getter)
        {
            if (mo == null) return;
            var existing = getter(mappings);
            var updated = new ParagraphMappingEntry
            {
                Type = existing?.Type ?? "paragraph",
                Strategy = mo.Strategy ?? existing?.Strategy,
                Label = mo.Label ?? existing?.Label,
                Tag = mo.Tag ?? existing?.Tag,
                ParagraphIndex = mo.ParagraphIndex ?? existing?.ParagraphIndex,
                Evidence = existing?.Evidence,
                IsManualOverride = true,
                Confidence = 1.0
            };
            setter(mappings, updated);
            confidence[key] = 1.0;
        }

        private static void ApplySectionOverride(
            ManualSectionOverride? mo,
            string key,
            TemplateMappings mappings,
            Dictionary<string, double> confidence,
            Action<TemplateMappings, SectionMappingEntry> setter,
            Func<TemplateMappings, SectionMappingEntry?> getter)
        {
            if (mo == null) return;
            var existing = getter(mappings);
            var updated = new SectionMappingEntry
            {
                StartParagraphIndex = mo.StartParagraphIndex ?? existing?.StartParagraphIndex,
                EndParagraphIndex = mo.EndParagraphIndex ?? existing?.EndParagraphIndex,
                HeadingText = mo.HeadingText ?? existing?.HeadingText,
                TargetType = existing?.TargetType,
                InsideTable = existing?.InsideTable,
                TableIndex = existing?.TableIndex,
                IsManualOverride = true,
                Confidence = 1.0
            };
            setter(mappings, updated);
            confidence[key] = 1.0;
        }
    }
}
