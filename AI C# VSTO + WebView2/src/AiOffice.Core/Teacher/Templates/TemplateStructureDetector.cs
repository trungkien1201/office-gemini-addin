using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;

namespace AiOffice.Core.Teacher.Templates
{
    /// <summary>
    /// Detects Vietnamese primary-school KHBD sections (I-IV), activity subheadings,
    /// layout modes (table_2col / linear / hybrid / banner_table), placeholders,
    /// header/footer inventories, typography, and header metadata from a DocxPackage.
    /// </summary>
    public static class TemplateStructureDetector
    {
        private static readonly Regex NumericDecEntityRegex = new Regex(@"&#(\d+);", RegexOptions.Compiled);
        private static readonly Regex NumericHexEntityRegex = new Regex(@"&#x([0-9a-fA-F]+);", RegexOptions.Compiled);
        private static readonly Regex MustacheTagRegex = new Regex(@"\{\{([#\/]?[a-zA-Z0-9_.\-]+)\}\}", RegexOptions.Compiled);
        private static readonly Regex SingleBraceTagRegex = new Regex(@"(?<!\{)\{([#\/]?[a-zA-Z0-9_.\-]+)\}(?!\})", RegexOptions.Compiled);
        private static readonly Regex BracketPlaceholderRegex = new Regex(@"\[([^\[\]\r\n]{1,120})\]", RegexOptions.Compiled);
        private static readonly Regex EllipsisPlaceholderRegex = new Regex(@"(?:\.{3,}|…+|__{2,})", RegexOptions.Compiled);

        // KHBD Section Headings (I, II, III, IV)
        private static readonly Regex RequirementsHeadingRegex = new Regex(
            @"^(?:[-–—•*]\s*)?(?:I|1)[\.\:\s\-]+(?:YÊU\s*CẦU\s*CẦN\s*ĐẠT|MỤC\s*TIÊU(?:\s*BÀI\s*HỌC)?)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex MaterialsHeadingRegex = new Regex(
            @"^(?:[-–—•*]\s*)?(?:II|2)[\.\:\s\-]+(?:ĐỒ\s*DÙNG\s*DẠY[\s\-–—]*HỌC|CHUẨN\s*BỊ|THIẾT\s*BỊ\s*DẠY[\s\-–—]*HỌC(?:\s*VÀ\s*HỌC\s*LIỆU)?)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ActivitiesHeadingRegex = new Regex(
            @"^(?:[-–—•*]\s*)?(?:III|3)[\.\:\s\-]+(?:CÁC\s*HOẠT\s*ĐỘNG\s*DẠY(?:\s*(?:VÀ|&|[\-–—]))?\s*HỌC(?:\s*CHỦ\s*YẾU)?|TIẾN\s*TRÌNH\s*DẠY(?:\s*(?:VÀ|&|[\-–—]))?\s*HỌC(?:\s*CHỦ\s*YẾU)?|TỔ\s*CHỨC\s*CÁC\s*HOẠT\s*ĐỘNG(?:\s*DẠY[\s\-–—]*HỌC)?|HOẠT\s*ĐỘNG\s*DẠY(?:\s*(?:VÀ|&|[\-–—]))?\s*HỌC(?:\s*CHỦ\s*YẾU)?)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex AdjustmentsHeadingRegex = new Regex(
            @"^(?:[-–—•*]\s*)?(?:IV|4)[\.\:\s\-]+(?:ĐIỀU\s*CHỈNH\s*SAU\s*(?:BÀI|TIẾT)\s*DẠY|RÚT\s*KINH\s*NGHIỆM)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        // Activity subheadings
        private static readonly Regex NumberedActivityPhaseRegex = new Regex(
            @"^\s*(\d+)\s*[\.\):\-]\s*(?:(?:Hoạt\s*động|HĐ)\s*[:\-]?\s*)?(Khởi\s*động|Khám\s*phá|Hình\s*thành\s*kiến\s*thức(?:\s*mới)?|Luyện\s*tập(?:\s*[,–\-]\s*thực\s*hành|\s*và\s*thực\s*hành)?|Thực\s*hành|Vận\s*dụng(?:\s*[,–\-]\s*(?:trải\s*nghiệm|củng\s*cố))?|Củng\s*cố(?:\s*[,–\-]\s*dặn\s*dò)?)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex NamedActivityRegex = new Regex(
            @"^\s*(?:Hoạt\s*động|HĐ)\s*(\d+)\s*[:\.\-]\s*(.+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex NumberedGenericActivityRegex = new Regex(
            @"^\s*(\d+)\s*[\.\)]\s*(?:Hoạt\s*động|HĐ)\s+(.+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex StandaloneSubjectHeaderRegex = new Regex(
            @"^(?:TOÁN(?:\s*\(.*?\))?|TIẾNG\s*VIỆT(?:\s*[\-–—]\s*TC)?|TỰ\s*NHIÊN\s*(?:VÀ|&)\s*XÃ\s*HỘI|HOẠT\s*ĐỘNG\s*TRẢI\s*NGHIỆM|CÔNG\s*NGHỆ|ĐẠO\s*ĐỨC|TIN\s*HỌC|TIẾNG\s*ANH|MĨ\s*THUẬT|MỸ\s*THUẬT|ÂM\s*NHẠC|KHOA\s*HỌC|LỊCH\s*SỬ\s*(?:VÀ|&)\s*ĐỊA\s*LÍ)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static string DecodeXmlText(string? str)
        {
            if (string.IsNullOrEmpty(str)) return string.Empty;
            var s = str!
                .Replace("&amp;", "&")
                .Replace("&lt;", "<")
                .Replace("&gt;", ">")
                .Replace("&quot;", "\"")
                .Replace("&apos;", "'");

            s = NumericDecEntityRegex.Replace(s, m =>
            {
                if (int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var code) &&
                    code >= 0 && code <= 0x10FFFF)
                {
                    return char.ConvertFromUtf32(code);
                }
                return m.Value;
            });

            s = NumericHexEntityRegex.Replace(s, m =>
            {
                if (int.TryParse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var code) &&
                    code >= 0 && code <= 0x10FFFF)
                {
                    return char.ConvertFromUtf32(code);
                }
                return m.Value;
            });

            return s;
        }

        public static string? ExtractAttr(string? tagStr, string attrName)
        {
            if (string.IsNullOrEmpty(tagStr) || string.IsNullOrEmpty(attrName)) return null;
            var regex = new Regex($@"(?:w:|r:)?{Regex.Escape(attrName)}=""([^""]*)""", RegexOptions.IgnoreCase);
            var match = regex.Match(tagStr!);
            return match.Success ? match.Groups[1].Value : null;
        }

        public static TemplateStructure DetectStructure(DocxPackage package)
        {
            if (package == null) throw new ArgumentNullException(nameof(package));

            if (package.Paragraphs.Count == 0 && package.Tables.Count == 0 && !string.IsNullOrWhiteSpace(package.DocumentXml))
            {
                var docXDoc = DocxPackageReader.ParseXmlSafely(package.DocumentXml, "word/document.xml");
                XDocument? stylesXDoc = string.IsNullOrWhiteSpace(package.StylesXml)
                    ? null
                    : DocxPackageReader.ParseXmlSafely(package.StylesXml, "word/styles.xml");
                XDocument? relsXDoc = string.IsNullOrWhiteSpace(package.DocumentRelsXml)
                    ? null
                    : DocxPackageReader.ParseXmlSafely(package.DocumentRelsXml, "word/_rels/document.xml.rels");
                DocxPackageReader.PopulateExtractedPackageModel(package, docXDoc, stylesXDoc, relsXDoc);
            }

            var sections = package.PageSetup.Sections;
            if (sections.Count == 0)
            {
                sections.Add(new DocxSectionProperties { SectionIndex = 0 });
            }

            var detailedHeaders = BuildHeaderFooterDetails(package.Headers, sections, isHeader: true);
            var detailedFooters = BuildHeaderFooterDetails(package.Footers, sections, isHeader: false);

            var detectedTagsSet = new HashSet<string>(StringComparer.Ordinal);
            var detectedTags = new List<string>();
            var allPlaceholders = new List<TemplatePlaceholderInfo>();

            // Extract tags & placeholders across all paragraphs (body + tables)
            var tableParaLookup = new Dictionary<int, (int TableIndex, int RowIndex, int CellIndex)>();
            foreach (var tbl in package.Tables)
            {
                foreach (var row in tbl.Rows)
                {
                    foreach (var cell in row.Cells)
                    {
                        cell.Tags.Clear();
                        cell.Placeholders.Clear();
                        var cellTagSet = new HashSet<string>(StringComparer.Ordinal);

                        foreach (var nestedP in cell.NestedParagraphs)
                        {
                            tableParaLookup[nestedP.Index] = (tbl.TableIndex, row.RowIndex, cell.CellIndex);
                        }

                        var cellMatches = ExtractPlaceholdersAndTags(
                            cell.Text,
                            cell.NestedParagraphs.Count > 0 ? cell.NestedParagraphs[0].Index : -1,
                            insideTable: true,
                            tableIndex: tbl.TableIndex,
                            rowIndex: row.RowIndex,
                            cellIndex: cell.CellIndex,
                            out var cellTags);

                        cell.Placeholders.AddRange(cellMatches);
                        foreach (var t in cellTags)
                        {
                            if (cellTagSet.Add(t)) cell.Tags.Add(t);
                            if (detectedTagsSet.Add(t)) detectedTags.Add(t);
                        }
                    }
                }
            }

            foreach (var p in package.Paragraphs)
            {
                p.Tags.Clear();
                p.Placeholders.Clear();

                int? tIdx = p.TableIndex;
                int? rIdx = null;
                int? cIdx = null;
                if (tableParaLookup.TryGetValue(p.Index, out var loc))
                {
                    tIdx = loc.TableIndex;
                    rIdx = loc.RowIndex;
                    cIdx = loc.CellIndex;
                }

                var matches = ExtractPlaceholdersAndTags(
                    p.Text,
                    p.Index,
                    p.InsideTable,
                    tIdx,
                    rIdx,
                    cIdx,
                    out var pTags);

                p.Tags.AddRange(pTags);
                p.Placeholders.AddRange(matches);
                allPlaceholders.AddRange(matches);

                foreach (var t in pTags)
                {
                    if (detectedTagsSet.Add(t)) detectedTags.Add(t);
                }
            }

            // Detect Vietnamese KHBD headings I-IV
            var headings = new List<TemplateHeadingInfo>();
            var detectedSections = new DetectedSectionsInfo();

            for (var i = 0; i < package.Paragraphs.Count; i++)
            {
                var text = package.Paragraphs[i].Text;
                if (string.IsNullOrWhiteSpace(text)) continue;

                if (RequirementsHeadingRegex.IsMatch(text))
                {
                    headings.Add(new TemplateHeadingInfo { SectionKey = "requirements", Text = text, ParagraphIndex = i });
                    if (detectedSections.Requirements == null)
                    {
                        detectedSections.Requirements = new SectionRangeInfo { StartParagraphIndex = i, HeadingText = text };
                    }
                }
                else if (MaterialsHeadingRegex.IsMatch(text))
                {
                    headings.Add(new TemplateHeadingInfo { SectionKey = "materials", Text = text, ParagraphIndex = i });
                    if (detectedSections.Materials == null)
                    {
                        detectedSections.Materials = new SectionRangeInfo { StartParagraphIndex = i, HeadingText = text };
                    }
                }
                else if (ActivitiesHeadingRegex.IsMatch(text))
                {
                    headings.Add(new TemplateHeadingInfo { SectionKey = "activities", Text = text, ParagraphIndex = i });
                    if (detectedSections.Activities == null)
                    {
                        detectedSections.Activities = new SectionRangeInfo { StartParagraphIndex = i, HeadingText = text };
                    }
                }
                else if (AdjustmentsHeadingRegex.IsMatch(text))
                {
                    headings.Add(new TemplateHeadingInfo { SectionKey = "adjustments", Text = text, ParagraphIndex = i });
                    if (detectedSections.Adjustments == null)
                    {
                        detectedSections.Adjustments = new SectionRangeInfo { StartParagraphIndex = i, HeadingText = text };
                    }
                }
            }

            var sortedHeadings = headings.OrderBy(h => h.ParagraphIndex).ToList();
            for (var h = 0; h < sortedHeadings.Count; h++)
            {
                var cur = sortedHeadings[h];
                var endIdx = h + 1 < sortedHeadings.Count
                    ? sortedHeadings[h + 1].ParagraphIndex - 1
                    : Math.Max(0, package.Paragraphs.Count - 1);

                var targetRange = cur.SectionKey switch
                {
                    "requirements" => detectedSections.Requirements,
                    "materials" => detectedSections.Materials,
                    "activities" => detectedSections.Activities,
                    "adjustments" => detectedSections.Adjustments,
                    _ => null
                };

                if (targetRange != null && targetRange.StartParagraphIndex == cur.ParagraphIndex)
                {
                    targetRange.EndParagraphIndex = endIdx;
                }
            }

            // Detect activity subheadings (1. Khởi động, 2. Khám phá, 3. Luyện tập, 4. Vận dụng...)
            var activitySubheadings = DetectActivitySubheadings(package.Paragraphs, tableParaLookup);

            // Extract header metadata from paragraphs before first heading
            var firstHeadingIdx = sortedHeadings.Count > 0 ? sortedHeadings[0].ParagraphIndex : package.Paragraphs.Count;
            var headerMetadata = ExtractHeaderMetadata(package.Paragraphs.Take(firstHeadingIdx).ToList());

            // Preliminary layout & slot-role classification
            var scoredTables = TemplateMappingEngine.ScoreTables(package.Tables);
            AssignPreliminarySlotRoles(package.Tables, scoredTables);
            var layoutMode = DetermineLayoutMode(package.Tables, scoredTables, activitySubheadings);

            var primarySection = sections[sections.Count - 1];
            var typography = package.Typography;
            var hasNumbering = !string.IsNullOrEmpty(package.NumberingXml) &&
                               package.NumberingXml.IndexOf("abstractNum", StringComparison.OrdinalIgnoreCase) >= 0;

            return new TemplateStructure
            {
                Document = new DocumentMetadata
                {
                    SectionCount = sections.Count,
                    Sections = sections,
                    PageSize = primarySection.PageSize,
                    Orientation = primarySection.Orientation,
                    PageMargins = primarySection.Margins,
                    DefaultFont = typography.DefaultFont,
                    DefaultFontSize = typography.DefaultFontSizePt,
                    Typography = typography
                },
                DetailedHeaders = detailedHeaders,
                DetailedFooters = detailedFooters,
                Paragraphs = package.Paragraphs,
                OrderedBlocks = package.OrderedBlocks,
                Headings = headings,
                ActivitySubheadings = activitySubheadings,
                DetectedSections = detectedSections,
                Tables = package.Tables,
                DetectedTags = detectedTags,
                Placeholders = allPlaceholders,
                LayoutMode = layoutMode,
                Typography = typography,
                HeaderMetadata = headerMetadata,
                PageSetup = package.PageSetup,
                HasNumbering = hasNumbering,
                HeaderCount = package.Headers.Count,
                FooterCount = package.Footers.Count
            };
        }

        internal static string DetermineLayoutMode(
            IReadOnlyList<DocxTableInfo> tables,
            IReadOnlyList<TableScoreInfo> scoredTables,
            IReadOnlyList<ActivitySubheadingInfo> activitySubheadings)
        {
            var hasGvHsTable = scoredTables.Any(t =>
                t.Score >= 50 && !t.IsSignature && t.TeacherColumn.HasValue && t.StudentColumn.HasValue);

            var hasLinearActivities = activitySubheadings.Any(a => !a.InsideTable);

            if (hasGvHsTable)
            {
                return hasLinearActivities ? "hybrid" : "table_2col";
            }

            // No GV-HS 2-col table: check if template uses non-signature banner/framed tables
            var hasBannerOrFramedTable = scoredTables.Any(t => !t.IsSignature);
            if (hasBannerOrFramedTable && tables.Count > 0)
            {
                return "banner_table";
            }

            return "linear";
        }

        internal static void AssignPreliminarySlotRoles(
            IReadOnlyList<DocxTableInfo> tables,
            IReadOnlyList<TableScoreInfo> scoredTables)
        {
            var scoreByTable = scoredTables.ToDictionary(s => s.TableIndex, s => s);

            foreach (var tbl in tables)
            {
                scoreByTable.TryGetValue(tbl.TableIndex, out var score);
                var hasGvHs = score != null && score.Score >= 50 && !score.IsSignature &&
                              score.TeacherColumn.HasValue && score.StudentColumn.HasValue;

                foreach (var row in tbl.Rows)
                {
                    foreach (var cell in row.Cells)
                    {
                        if (hasGvHs && score != null)
                        {
                            var spansWholeOrMultiple = (cell.GridSpan >= 2 && row.Cells.Count == 1) ||
                                                       (tbl.LogicalColumnCount >= 2 && row.Cells.Count == 1 && cell.GridSpan >= tbl.LogicalColumnCount);

                            if (spansWholeOrMultiple && !row.IsHeader)
                            {
                                cell.SlotRole = "activity_header";
                            }
                            else if (score.TeacherColumn.HasValue &&
                                     cell.LogicalStartColumn <= score.TeacherColumn.Value &&
                                     cell.LogicalEndColumn >= score.TeacherColumn.Value)
                            {
                                cell.SlotRole = "teacher_column";
                            }
                            else if (score.StudentColumn.HasValue &&
                                     cell.LogicalStartColumn <= score.StudentColumn.Value &&
                                     cell.LogicalEndColumn >= score.StudentColumn.Value)
                            {
                                cell.SlotRole = "student_column";
                            }
                            else if (score.PhaseColumn.HasValue &&
                                     cell.LogicalStartColumn <= score.PhaseColumn.Value &&
                                     cell.LogicalEndColumn >= score.PhaseColumn.Value)
                            {
                                cell.SlotRole = "phase_column";
                            }
                            else if (score.ExpectedProductColumn.HasValue &&
                                     cell.LogicalStartColumn <= score.ExpectedProductColumn.Value &&
                                     cell.LogicalEndColumn >= score.ExpectedProductColumn.Value)
                            {
                                cell.SlotRole = "expected_product_column";
                            }
                            else if (tbl.LogicalColumnCount == 1)
                            {
                                cell.SlotRole = "single_column";
                            }
                        }
                        else if (tbl.LogicalColumnCount <= 1 || row.Cells.Count == 1)
                        {
                            cell.SlotRole = IsActivitySubheadingText(cell.Text, out _, out _, out _)
                                ? "activity_header"
                                : "single_column";
                        }
                    }
                }
            }
        }

        private static List<DocxHeaderFooterInfo> BuildHeaderFooterDetails(
            List<DocxPartContent> parts,
            List<DocxSectionProperties> sections,
            bool isHeader)
        {
            var list = new List<DocxHeaderFooterInfo>();
            foreach (var part in parts)
            {
                var matchingSections = new HashSet<int>();
                var relIds = new HashSet<string>(StringComparer.Ordinal);

                foreach (var sec in sections)
                {
                    var refs = isHeader ? sec.HeaderReferences : sec.FooterReferences;
                    foreach (var r in refs)
                    {
                        var targetMatch = string.Equals(r.Target, part.Name, StringComparison.OrdinalIgnoreCase) ||
                                          (!string.IsNullOrEmpty(r.Target) &&
                                           part.Name.EndsWith(r.Target!, StringComparison.OrdinalIgnoreCase));
                        if (targetMatch)
                        {
                            matchingSections.Add(sec.SectionIndex);
                            if (!string.IsNullOrEmpty(r.RelationshipId)) relIds.Add(r.RelationshipId!);
                        }
                    }
                }

                var sample = (part.Text ?? string.Empty).Trim();
                if (sample.Length > 100) sample = sample.Substring(0, 100);

                var xml = part.Xml ?? string.Empty;
                list.Add(new DocxHeaderFooterInfo
                {
                    Name = part.Name,
                    RelationshipIds = relIds.ToList(),
                    SectionIndexes = matchingSections.OrderBy(i => i).ToList(),
                    LogicalTextSample = sample,
                    ContainsTables = xml.IndexOf("<w:tbl", StringComparison.OrdinalIgnoreCase) >= 0,
                    ContainsImages = xml.IndexOf("<w:drawing", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     xml.IndexOf("<w:pict", StringComparison.OrdinalIgnoreCase) >= 0 ||
                                     xml.IndexOf("<a:blip", StringComparison.OrdinalIgnoreCase) >= 0,
                    PartExists = true
                });
            }
            return list;
        }

        private static List<TemplatePlaceholderInfo> ExtractPlaceholdersAndTags(
            string text,
            int paragraphIndex,
            bool insideTable,
            int? tableIndex,
            int? rowIndex,
            int? cellIndex,
            out List<string> tags)
        {
            tags = new List<string>();
            var results = new List<TemplatePlaceholderInfo>();
            if (string.IsNullOrEmpty(text)) return results;

            var tagSet = new HashSet<string>(StringComparer.Ordinal);
            var occupiedRanges = new List<(int Start, int End)>();

            foreach (Match m in MustacheTagRegex.Matches(text))
            {
                var key = m.Groups[1].Value;
                if (tagSet.Add(key)) tags.Add(key);
                occupiedRanges.Add((m.Index, m.Index + m.Length));
                results.Add(new TemplatePlaceholderInfo
                {
                    Kind = "mustache",
                    RawText = m.Value,
                    Key = key,
                    ParagraphIndex = paragraphIndex,
                    InsideTable = insideTable,
                    TableIndex = tableIndex,
                    RowIndex = rowIndex,
                    CellIndex = cellIndex
                });
            }

            foreach (Match m in SingleBraceTagRegex.Matches(text))
            {
                var key = m.Groups[1].Value;
                if (tagSet.Add(key)) tags.Add(key);
                occupiedRanges.Add((m.Index, m.Index + m.Length));
                results.Add(new TemplatePlaceholderInfo
                {
                    Kind = "brace_tag",
                    RawText = m.Value,
                    Key = key,
                    ParagraphIndex = paragraphIndex,
                    InsideTable = insideTable,
                    TableIndex = tableIndex,
                    RowIndex = rowIndex,
                    CellIndex = cellIndex
                });
            }

            foreach (Match m in BracketPlaceholderRegex.Matches(text))
            {
                occupiedRanges.Add((m.Index, m.Index + m.Length));
                results.Add(new TemplatePlaceholderInfo
                {
                    Kind = "bracket",
                    RawText = m.Value,
                    Key = m.Groups[1].Value.Trim(),
                    ParagraphIndex = paragraphIndex,
                    InsideTable = insideTable,
                    TableIndex = tableIndex,
                    RowIndex = rowIndex,
                    CellIndex = cellIndex
                });
            }

            foreach (Match m in EllipsisPlaceholderRegex.Matches(text))
            {
                var start = m.Index;
                var end = m.Index + m.Length;
                var overlaps = false;
                foreach (var r in occupiedRanges)
                {
                    if (start < r.End && end > r.Start)
                    {
                        overlaps = true;
                        break;
                    }
                }
                if (overlaps) continue;

                results.Add(new TemplatePlaceholderInfo
                {
                    Kind = "ellipsis",
                    RawText = m.Value,
                    Key = "ellipsis",
                    ParagraphIndex = paragraphIndex,
                    InsideTable = insideTable,
                    TableIndex = tableIndex,
                    RowIndex = rowIndex,
                    CellIndex = cellIndex
                });
            }

            return results;
        }

        private static List<ActivitySubheadingInfo> DetectActivitySubheadings(
            List<DocxParagraphInfo> paragraphs,
            Dictionary<int, (int TableIndex, int RowIndex, int CellIndex)> tableParaLookup)
        {
            var list = new List<ActivitySubheadingInfo>();
            foreach (var p in paragraphs)
            {
                if (string.IsNullOrWhiteSpace(p.Text)) continue;
                if (!IsActivitySubheadingText(p.Text, out var num, out var title, out var phaseKey)) continue;

                int? tIdx = p.TableIndex;
                int? rIdx = null;
                if (tableParaLookup.TryGetValue(p.Index, out var loc))
                {
                    tIdx = loc.TableIndex;
                    rIdx = loc.RowIndex;
                }

                list.Add(new ActivitySubheadingInfo
                {
                    ParagraphIndex = p.Index,
                    InsideTable = p.InsideTable,
                    TableIndex = tIdx,
                    RowIndex = rIdx,
                    PhaseKey = phaseKey,
                    ActivityNumber = num,
                    Title = title,
                    Text = p.Text
                });
            }
            return list;
        }

        internal static bool IsActivitySubheadingText(string? text, out int? activityNumber, out string title, out string phaseKey)
        {
            activityNumber = null;
            title = string.Empty;
            phaseKey = "activity";
            if (string.IsNullOrWhiteSpace(text)) return false;

            var trimmed = text!.Trim();
            if (trimmed.Length > 140) return false;

            // Guard against Section I / II numbered items ("1. Về năng lực:", "1. Giáo viên:", "2. Học sinh:")
            if (Regex.IsMatch(trimmed, @"^\d+\s*\.\s*(?:Về\s+|Năng\s*lực|Phẩm\s*chất|Giáo\s*viên|Học\s*sinh)\b", RegexOptions.IgnoreCase))
            {
                return false;
            }

            var m1 = NumberedActivityPhaseRegex.Match(trimmed);
            if (m1.Success)
            {
                if (int.TryParse(m1.Groups[1].Value, out var n)) activityNumber = n;
                title = trimmed;
                phaseKey = ClassifyPhaseKey(m1.Groups[2].Value);
                return true;
            }

            var m2 = NamedActivityRegex.Match(trimmed);
            if (m2.Success)
            {
                if (int.TryParse(m2.Groups[1].Value, out var n)) activityNumber = n;
                title = trimmed;
                phaseKey = ClassifyPhaseKey(m2.Groups[2].Value);
                return true;
            }

            var m3 = NumberedGenericActivityRegex.Match(trimmed);
            if (m3.Success)
            {
                if (int.TryParse(m3.Groups[1].Value, out var n)) activityNumber = n;
                title = trimmed;
                phaseKey = ClassifyPhaseKey(m3.Groups[2].Value);
                return true;
            }

            return false;
        }

        private static string ClassifyPhaseKey(string text)
        {
            var lower = (text ?? string.Empty).ToLowerInvariant();
            if (lower.IndexOf("khởi động", StringComparison.Ordinal) >= 0) return "warm_up";
            if (lower.IndexOf("khám phá", StringComparison.Ordinal) >= 0 ||
                lower.IndexOf("hình thành kiến thức", StringComparison.Ordinal) >= 0) return "explore";
            if (lower.IndexOf("luyện tập", StringComparison.Ordinal) >= 0 ||
                lower.IndexOf("thực hành", StringComparison.Ordinal) >= 0) return "practice";
            if (lower.IndexOf("vận dụng", StringComparison.Ordinal) >= 0 ||
                lower.IndexOf("củng cố", StringComparison.Ordinal) >= 0) return "apply";
            return "activity";
        }

        private static TemplateHeaderMetadata ExtractHeaderMetadata(List<DocxParagraphInfo> headerParas)
        {
            var meta = new TemplateHeaderMetadata();
            foreach (var p in headerParas)
            {
                if (string.IsNullOrWhiteSpace(p.Text)) continue;
                var line = p.Text.Trim();
                meta.RawHeaderLines.Add(line);

                if (meta.School == null) meta.School = ExtractFieldSegment(line, @"(?:Trường)\s*[:：]\s*");
                if (meta.Teacher == null) meta.Teacher = ExtractFieldSegment(line, @"(?:Giáo\s*viên|Người\s*soạn)\s*[:：]\s*");
                if (meta.Week == null) meta.Week = ExtractFieldSegment(line, @"(?:Tuần)\s*[:：]\s*");
                if (meta.Date == null)
                {
                    meta.Date = ExtractFieldSegment(line, @"(?:Ngày\s*dạy)\s*[:：]\s*")
                                ?? MatchStandalone(line, @"Thứ\s+[^,\r\n]+,\s*ngày\s+.+$");
                }
                if (meta.Subject == null)
                {
                    meta.Subject = ExtractFieldSegment(line, @"(?:Môn(?:\s*học|\/Hoạt\s*động\s*giáo\s*dục)?)\s*[:：]\s*");
                    if (meta.Subject == null)
                    {
                        var subjM = StandaloneSubjectHeaderRegex.Match(line);
                        if (subjM.Success)
                        {
                            meta.Subject = subjM.Value;
                        }
                        else
                        {
                            var tabSplit = Regex.Split(line, @"\s{3,}|\t");
                            foreach (var seg in tabSplit)
                            {
                                var trimmedSeg = seg.Trim();
                                if (StandaloneSubjectHeaderRegex.IsMatch(trimmedSeg))
                                {
                                    meta.Subject = trimmedSeg;
                                    break;
                                }
                            }
                        }
                    }
                }
                if (meta.Grade == null) meta.Grade = ExtractFieldSegment(line, @"(?:Lớp|Khối)\s*[:：]\s*");
                if (meta.Period == null)
                {
                    meta.Period = ExtractFieldSegment(line, @"(?:Tiết(?:\s*theo\s*TKB|\s*của\s*bài)?)\s*[:：.]?\s*");
                }
                if (meta.Duration == null) meta.Duration = ExtractFieldSegment(line, @"(?:Thời\s*lượng|Số\s*tiết)\s*[:：]\s*");
                if (meta.BookSeries == null) meta.BookSeries = ExtractFieldSegment(line, @"(?:Bộ\s*sách(?:\/Tài\s*liệu)?)\s*[:：]\s*");
                if (meta.LessonTitle == null)
                {
                    meta.LessonTitle = ExtractFieldSegment(line,
                        @"(?:Tên\s*bài(?:\s*(?:học|dạy))?|Bài(?:\/Chủ\s*đề|\s*(?:học|dạy))?|BÀI\s*\[\.\.\.\]|LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP)\s*[:：]\s*")
                        ?? MatchStandalone(line, @"^\[(?:Tên\s*bài(?:\s*(?:dạy|học|\/chủ đề|\/nội dung|luyện\s*tập))?|Chủ\s*đề)\]$");
                }
            }

            return meta;
        }

        private static string? ExtractFieldSegment(string line, string labelRegexPattern)
        {
            var m = Regex.Match(line, labelRegexPattern, RegexOptions.IgnoreCase);
            if (!m.Success) return null;

            var after = line.Substring(m.Index + m.Length);
            var nextLabel = Regex.Match(after, @"(?:\t|\s{2,})(?=[A-ZĐÀ-Ỹa-zà-ỹ][^:\t]{1,35}[:：]|(?:TOÁN|TIẾNG\s*VIỆT|TỰ\s*NHIÊN|HOẠT\s*ĐỘNG\s*TRẢI\s*NGHIỆM|CÔNG\s*NGHỆ|ĐẠO\s*ĐỨC)\b)");
            if (nextLabel.Success)
            {
                after = after.Substring(0, nextLabel.Index);
            }
            var trimmed = after.Trim().TrimEnd('.');
            return string.IsNullOrWhiteSpace(trimmed) ? null : trimmed;
        }

        private static string? MatchStandalone(string line, string pattern)
        {
            var m = Regex.Match(line, pattern, RegexOptions.IgnoreCase);
            return m.Success ? m.Value.Trim() : null;
        }
    }
}
