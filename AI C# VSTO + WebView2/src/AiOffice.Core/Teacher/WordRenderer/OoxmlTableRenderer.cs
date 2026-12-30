using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Templates;

namespace AiOffice.Core.Teacher.WordRenderer
{
    public sealed class OoxmlCellTemplates
    {
        public string TcPr { get; set; } = string.Empty;
        public string PPr { get; set; } = string.Empty;
        public string RPr { get; set; } = string.Empty;
    }

    public sealed class OoxmlParagraphTextItem
    {
        public string Text { get; set; } = string.Empty;
        public bool Bold { get; set; }
        public bool Italic { get; set; }
    }

    public sealed class OoxmlTableCellInfo
    {
        public string RawXml { get; set; } = string.Empty;
        public string CellInner { get; set; } = string.Empty;
        public int LogicalStart { get; set; }
        public int LogicalEnd { get; set; }
        public int GridSpan { get; set; } = 1;
        public OoxmlCellTemplates Templates { get; set; } = new OoxmlCellTemplates();
    }

    /// <summary>
    /// OOXML activity table renderer supporting pre-structured placeholder tables and prototype-row cloning.
    /// C# netstandard2.0 port of src/teacher/word-renderer/ooxmlTableRenderer.js.
    /// </summary>
    public static class OoxmlTableRenderer
    {
        private static readonly string[] SignatureKeywords =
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
            "chữ ký",
            "xác nhận của",
            "duyệt của"
        };

        private static readonly Regex TcPrRegex = new Regex(@"<w:tcPr(?:\s[^>]*)?>([\s\S]*?)</w:tcPr>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex PPrRegex = new Regex(@"<w:pPr(?:\s[^>]*)?>([\s\S]*?)</w:pPr>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RPrRegex = new Regex(@"<w:rPr(?:\s[^>]*)?>([\s\S]*?)</w:rPr>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TrPrRegex = new Regex(@"<w:trPr(?:\s[^>]*)?>([\s\S]*?)</w:trPr>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TcRegex = new Regex(@"<w:tc(?:\s[^>]*)?>([\s\S]*?)</w:tc>", RegexOptions.Compiled);
        private static readonly Regex GridSpanRegex = new Regex(@"<w:gridSpan\s+[^>]*w:val=""(\d+)""", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex VMergeRemoveSelfRegex = new Regex(@"<w:vMerge(?:\s+[^>]*)?\/>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex VMergeRemoveFullRegex = new Regex(@"<w:vMerge(?:\s+[^>]*)?>[\s\S]*?</w:vMerge>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex VMergeDetectRegex = new Regex(@"<w:vMerge(?:\s[^>]*)?\/?>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex TblRegex = new Regex(@"<w:tbl(?:\s[^>]*)?>([\s\S]*?)</w:tbl>", RegexOptions.Compiled);
        private static readonly Regex TrRegex = new Regex(@"<w:tr(?:\s[^>]*)?>([\s\S]*?)</w:tr>", RegexOptions.Compiled);
        private static readonly Regex DetailedPlaceholderRegex = new Regex(
            @"\[(?:Nội\s*dung\s*(?:GV|giáo\s*viên)|HS\s*(?:thực\s*hiện|trả\s*lời)|Nội\s*dung\s*câu\s*hỏi|Đáp\s*án\s*dự\s*kiến|Tên\s*hoạt\s*động|Nội\s*dung\s*bài\s*tập)[^\]]*\]",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DurationStripRegex = new Regex(
            @"\s*\(\s*(?:khoảng?\s*)?\d+(?:[–\-]\d+)?\s*phút\s*\)|\s*-\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DurationLabelStripRegex = new Regex(
            @"Thời\s*lượng\s*:\s*\d+\s*phút",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex DrawingBlockRegex = new Regex(@"<w:drawing[\s\S]*?</w:drawing>", RegexOptions.Compiled);
        private static readonly Regex PictBlockRegex = new Regex(@"<w:pict[\s\S]*?</w:pict>", RegexOptions.Compiled);
        private static readonly Regex TextTagStripRegex = new Regex(@"<w:t(\b[^>]*)>([\s\S]*?)</w:t>", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex ParagraphExistsRegex = new Regex(@"<w:p(?:\s[^>]*)?(?:\/>|>)", RegexOptions.Compiled);

        public static List<string> SplitIntoKeyPoints(string? text)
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

        public static bool IsSignatureRow(string? rowXml)
        {
            if (string.IsNullOrEmpty(rowXml)) return false;
            var norm = rowXml!.ToLowerInvariant();
            foreach (var kw in SignatureKeywords)
            {
                if (norm.IndexOf(kw, StringComparison.Ordinal) >= 0)
                {
                    return true;
                }
            }
            return false;
        }

        public static OoxmlCellTemplates ExtractCellTemplates(string? cellXml)
        {
            if (string.IsNullOrEmpty(cellXml)) return new OoxmlCellTemplates();

            var tcPrMatch = TcPrRegex.Match(cellXml!);
            var tcPr = tcPrMatch.Success ? tcPrMatch.Value : string.Empty;

            var pPrMatch = PPrRegex.Match(cellXml!);
            var pPr = pPrMatch.Success ? pPrMatch.Value : string.Empty;

            var rPrMatch = RPrRegex.Match(cellXml!);
            var rPr = rPrMatch.Success ? rPrMatch.Value : string.Empty;

            pPr = OoxmlTextWriter.NormalizeParagraphAlignmentLeftXml(pPr);

            return new OoxmlCellTemplates
            {
                TcPr = tcPr,
                PPr = pPr,
                RPr = rPr
            };
        }

        public static string CreateParagraphsXml(
            IEnumerable<OoxmlParagraphTextItem>? items,
            string? defaultPPr = "",
            string? defaultRPr = "")
        {
            var cleanPPr = OoxmlTextWriter.NormalizeParagraphAlignmentLeftXml(defaultPPr ?? string.Empty);
            if (items == null)
            {
                return $"<w:p>{cleanPPr}</w:p>";
            }

            var paragraphs = new List<string>();
            foreach (var item in items)
            {
                if (item == null || item.Text == null) continue;
                var normalizedText = TeacherUtils.NormalizeLessonContentText(item.Text);
                if (string.IsNullOrEmpty(normalizedText)) continue;

                var rPr = defaultRPr ?? string.Empty;
                if (item.Bold && rPr.IndexOf("<w:b", StringComparison.OrdinalIgnoreCase) < 0)
                {
                    rPr = !string.IsNullOrEmpty(rPr)
                        ? rPr.Replace("</w:rPr>", "<w:b/></w:rPr>")
                        : "<w:rPr><w:b/></w:rPr>";
                }
                if (item.Italic && rPr.IndexOf("<w:i", StringComparison.OrdinalIgnoreCase) < 0)
                {
                    rPr = !string.IsNullOrEmpty(rPr)
                        ? rPr.Replace("</w:rPr>", "<w:i/></w:rPr>")
                        : "<w:rPr><w:i/></w:rPr>";
                }

                var lines = normalizedText.Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
                foreach (var line in lines)
                {
                    paragraphs.Add($"<w:p>{cleanPPr}<w:r>{rPr}<w:t xml:space=\"preserve\">{OoxmlTextWriter.EscapeXml(line)}</w:t></w:r></w:p>");
                }
            }

            if (paragraphs.Count == 0)
            {
                return $"<w:p>{cleanPPr}</w:p>";
            }

            return string.Concat(paragraphs);
        }

        public static List<OoxmlTableCellInfo> ParseRowCells(string? rowXml)
        {
            var cells = new List<OoxmlTableCellInfo>();
            if (string.IsNullOrEmpty(rowXml)) return cells;

            var currentLogicalCol = 0;
            foreach (Match match in TcRegex.Matches(rowXml!))
            {
                var rawXml = match.Value;
                var cellInner = match.Groups[1].Value;

                var gridSpan = 1;
                var gsMatch = GridSpanRegex.Match(cellInner);
                if (gsMatch.Success && int.TryParse(gsMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var parsed) && parsed > 0)
                {
                    gridSpan = parsed;
                }

                var logicalStart = currentLogicalCol;
                var logicalEnd = currentLogicalCol + gridSpan - 1;
                currentLogicalCol += gridSpan;

                cells.Add(new OoxmlTableCellInfo
                {
                    RawXml = rawXml,
                    CellInner = cellInner,
                    LogicalStart = logicalStart,
                    LogicalEnd = logicalEnd,
                    GridSpan = gridSpan,
                    Templates = ExtractCellTemplates(cellInner)
                });
            }

            return cells;
        }

        public static string GenerateActivityRowXml(
            string prototypeRowXml,
            LessonPlanActivity activity,
            ActivityTableMapping mapping,
            bool includeSourceReferences = false)
        {
            if (string.IsNullOrEmpty(prototypeRowXml) || activity == null || mapping == null)
            {
                return prototypeRowXml ?? string.Empty;
            }

            var trPrMatch = TrPrRegex.Match(prototypeRowXml);
            var trPr = trPrMatch.Success ? trPrMatch.Value : string.Empty;

            var cells = ParseRowCells(prototypeRowXml);
            if (cells.Count == 0) return prototypeRowXml;

            var teacherCol = mapping.TeacherColumn ?? 0;
            var studentCol = mapping.StudentColumn ?? 1;
            var phaseCol = mapping.PhaseColumn;
            var productCol = mapping.ExpectedProductColumn;

            var actNumber = activity.ActivityNumber ?? 1;
            var rawTitle = !string.IsNullOrWhiteSpace(activity.Name)
                ? activity.Name
                : (!string.IsNullOrWhiteSpace(activity.Title) ? activity.Title! : $"Hoạt động {actNumber}");
            var actTitle = DurationStripRegex.Replace(rawTitle, string.Empty).Trim();
            var phase = !string.IsNullOrWhiteSpace(activity.Phase) ? $"[{activity.Phase}] " : string.Empty;
            var headerText = (phase + actTitle).Trim();

            var teacherBlocks = new List<OoxmlParagraphTextItem>();
            if (!phaseCol.HasValue)
            {
                teacherBlocks.Add(new OoxmlParagraphTextItem { Text = headerText, Bold = true });
            }
            if (!string.IsNullOrWhiteSpace(activity.Objectives))
            {
                teacherBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Mục tiêu: {activity.Objectives}", Italic = true });
            }
            var teacherAct = !string.IsNullOrWhiteSpace(activity.TeacherActivity)
                ? activity.TeacherActivity!
                : activity.TeacherActions;
            if (!string.IsNullOrWhiteSpace(teacherAct))
            {
                teacherBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Cách tiến hành:\n{teacherAct}" });
            }
            if (activity.Questions != null && activity.Questions.Count > 0)
            {
                var qText = string.Join("\n", activity.Questions.Where(q => !string.IsNullOrWhiteSpace(q)).Select(q => "+ " + q.Trim()));
                if (!string.IsNullOrEmpty(qText))
                {
                    teacherBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Câu hỏi / Gợi ý:\n{qText}" });
                }
            }
            if (!string.IsNullOrWhiteSpace(activity.Assessment))
            {
                teacherBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Đánh giá:\n{activity.Assessment}", Italic = true });
            }
            if (includeSourceReferences && activity.SourceReferences != null && activity.SourceReferences.Count > 0)
            {
                var refs = string.Join("; ", activity.SourceReferences.Select(r =>
                {
                    var book = !string.IsNullOrWhiteSpace(r.Textbook) ? r.Textbook!.Trim() + " " : string.Empty;
                    var pg = r.PdfPage ?? r.Page;
                    var p = pg.HasValue ? $"tr. {pg.Value}" : string.Empty;
                    return (book + p).Trim();
                }).Where(s => !string.IsNullOrEmpty(s)));
                if (!string.IsNullOrEmpty(refs))
                {
                    teacherBlocks.Add(new OoxmlParagraphTextItem { Text = $"(Nguồn SGK: {refs})", Italic = true });
                }
            }

            var studentBlocks = new List<OoxmlParagraphTextItem>();
            var expectedProd = !string.IsNullOrWhiteSpace(activity.ExpectedProduct)
                ? activity.ExpectedProduct!
                : activity.ExpectedProducts;
            if (!string.IsNullOrWhiteSpace(expectedProd) && !productCol.HasValue)
            {
                studentBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Sản phẩm dự kiến:\n{expectedProd}", Italic = true });
            }
            var studentAct = !string.IsNullOrWhiteSpace(activity.StudentActivity)
                ? activity.StudentActivity!
                : activity.StudentActions;
            if (!string.IsNullOrWhiteSpace(studentAct))
            {
                studentBlocks.Add(new OoxmlParagraphTextItem { Text = $"- Hoạt động học tập:\n{studentAct}" });
            }

            var sb = new StringBuilder();
            sb.Append("<w:tr>").Append(trPr);

            foreach (var cell in cells)
            {
                var tcPr = cell.Templates.TcPr;
                if (!string.IsNullOrEmpty(tcPr))
                {
                    tcPr = VMergeRemoveSelfRegex.Replace(tcPr, string.Empty);
                    tcPr = VMergeRemoveFullRegex.Replace(tcPr, string.Empty);
                }
                var pPr = cell.Templates.PPr;
                var rPr = cell.Templates.RPr;

                if (cell.LogicalStart <= teacherCol && cell.LogicalEnd >= teacherCol)
                {
                    var pXml = CreateParagraphsXml(teacherBlocks, pPr, rPr);
                    sb.Append("<w:tc>").Append(tcPr).Append(pXml).Append("</w:tc>");
                }
                else if (cell.LogicalStart <= studentCol && cell.LogicalEnd >= studentCol)
                {
                    var pXml = CreateParagraphsXml(studentBlocks, pPr, rPr);
                    sb.Append("<w:tc>").Append(tcPr).Append(pXml).Append("</w:tc>");
                }
                else if (phaseCol.HasValue && cell.LogicalStart <= phaseCol.Value && cell.LogicalEnd >= phaseCol.Value)
                {
                    var pXml = CreateParagraphsXml(new[] { new OoxmlParagraphTextItem { Text = headerText, Bold = true } }, pPr, rPr);
                    sb.Append("<w:tc>").Append(tcPr).Append(pXml).Append("</w:tc>");
                }
                else if (productCol.HasValue && cell.LogicalStart <= productCol.Value && cell.LogicalEnd >= productCol.Value)
                {
                    var pXml = CreateParagraphsXml(new[] { new OoxmlParagraphTextItem { Text = expectedProd } }, pPr, rPr);
                    sb.Append("<w:tc>").Append(tcPr).Append(pXml).Append("</w:tc>");
                }
                else
                {
                    sb.Append("<w:tc>").Append(tcPr).Append("<w:p>").Append(pPr).Append("</w:p></w:tc>");
                }
            }

            sb.Append("</w:tr>");
            return sb.ToString();
        }

        public static string RenderActivityTableInDocumentXml(
            string? documentXml,
            ActivityTableMapping? mapping,
            IReadOnlyList<LessonPlanActivity>? activities,
            bool includeSourceReferences = false)
        {
            if (string.IsNullOrEmpty(documentXml) || mapping == null || activities == null || activities.Count == 0)
            {
                return documentXml ?? string.Empty;
            }

            var tableIndex = mapping.TableIndex ?? 0;
            var curIndex = 0;
            Match? targetMatch = null;

            foreach (Match m in TblRegex.Matches(documentXml!))
            {
                if (curIndex == tableIndex)
                {
                    targetMatch = m;
                    break;
                }
                curIndex++;
            }

            if (targetMatch == null)
            {
                return documentXml!;
            }

            var fullTblXml = targetMatch.Value;
            var innerTblXml = targetMatch.Groups[1].Value;
            var tblStart = targetMatch.Index;
            var tblEnd = targetMatch.Index + targetMatch.Length;

            if (DetailedPlaceholderRegex.IsMatch(innerTblXml))
            {
                var warmup = activities.FirstOrDefault(a => Regex.IsMatch(a.Title ?? a.Name ?? string.Empty, @"khởi\s*động", RegexOptions.IgnoreCase)) ?? activities[0];
                var wrapup = activities.FirstOrDefault(a => Regex.IsMatch(a.Title ?? a.Name ?? string.Empty, @"vận\s*dụng|củng\s*cố", RegexOptions.IgnoreCase)) ?? activities[activities.Count - 1];
                var mainActs = activities.Where(a => !ReferenceEquals(a, warmup) && !ReferenceEquals(a, wrapup)).ToList();
                if (mainActs.Count == 0)
                {
                    mainActs.Add(activities.Count > 1 ? activities[1] : activities[0]);
                }

                var currentPhase = "warmup";
                var mainIdx = 0;
                var qIdx = 0;
                var aIdx = 0;
                var exIdx = 0;

                var newTblInner = TrRegex.Replace(innerTblXml, rowMatch =>
                {
                    var rowXml = rowMatch.Value;
                    var rowText = Regex.Replace(rowXml, @"<[^>]+>", " ");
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
                        !string.IsNullOrWhiteSpace(currentAct.TeacherActivity) ? currentAct.TeacherActivity! :
                        (!string.IsNullOrWhiteSpace(currentAct.TeacherActions) ? currentAct.TeacherActions : "Tổ chức cho học sinh thực hiện hoạt động."),
                        string.Empty);
                    var rawStudent = DurationStripRegex.Replace(
                        !string.IsNullOrWhiteSpace(currentAct.StudentActivity) ? currentAct.StudentActivity! :
                        (!string.IsNullOrWhiteSpace(currentAct.StudentActions) ? currentAct.StudentActions : "Học sinh chú ý lắng nghe và tích cực thực hiện."),
                        string.Empty);

                    var teacherBullets = SplitIntoKeyPoints(rawTeacher);
                    var studentBullets = SplitIntoKeyPoints(rawStudent);
                    var tIdx = 0;
                    var sIdx = 0;

                    var processedRow = OoxmlTextWriter.ForEachOuterParagraphSafely(rowXml, pXml =>
                    {
                        var pText = Regex.Replace(pXml, @"<[^>]+>", string.Empty);
                        if (!DetailedPlaceholderRegex.IsMatch(pText))
                        {
                            return pXml;
                        }

                        var updatedP = pXml;
                        if (Regex.IsMatch(pText, @"\[Nội\s*dung\s*(?:GV|giáo\s*viên)\s*thực\s*hiện\]", RegexOptions.IgnoreCase))
                        {
                            if (tIdx < teacherBullets.Count)
                            {
                                var val = TeacherUtils.NormalizeLessonContentText(teacherBullets[tIdx++]);
                                updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                                {
                                    ["[Nội dung GV thực hiện]"] = val,
                                    ["[nội dung gv thực hiện]"] = val
                                });
                            }
                            else
                            {
                                return string.Empty;
                            }
                        }

                        if (Regex.IsMatch(pText, @"\[HS\s*thực\s*hiện(?:\/trả\s*lời)?\]", RegexOptions.IgnoreCase))
                        {
                            if (sIdx < studentBullets.Count)
                            {
                                var val = TeacherUtils.NormalizeLessonContentText(studentBullets[sIdx++]);
                                updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                                {
                                    ["[HS thực hiện/trả lời]"] = val,
                                    ["[HS thực hiện]"] = val
                                });
                            }
                            else
                            {
                                return string.Empty;
                            }
                        }

                        if (Regex.IsMatch(pText, @"\[Nội\s*dung\s*câu\s*hỏi\]", RegexOptions.IgnoreCase))
                        {
                            if (currentAct.Questions != null && qIdx < currentAct.Questions.Count)
                            {
                                var qVal = TeacherUtils.NormalizeLessonContentText(currentAct.Questions[qIdx++]);
                                updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                                {
                                    ["[Nội dung câu hỏi]"] = qVal
                                });
                            }
                            else
                            {
                                return string.Empty;
                            }
                        }

                        if (Regex.IsMatch(pText, @"\[Đáp\s*án\s*dự\s*kiến\]", RegexOptions.IgnoreCase))
                        {
                            var exp = !string.IsNullOrWhiteSpace(currentAct.ExpectedProduct)
                                ? currentAct.ExpectedProduct
                                : currentAct.ExpectedProducts;
                            var expLines = SplitIntoKeyPoints(exp);
                            if (aIdx < expLines.Count)
                            {
                                var aVal = TeacherUtils.NormalizeLessonContentText(expLines[aIdx++]);
                                updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                                {
                                    ["[Đáp án dự kiến]"] = aVal
                                });
                            }
                            else
                            {
                                return string.Empty;
                            }
                        }

                        if (Regex.IsMatch(pText, @"\[Tên\s*hoạt\s*động\]", RegexOptions.IgnoreCase))
                        {
                            var targetAct = mainIdx < mainActs.Count ? mainActs[mainIdx] : currentAct;
                            var actName = TeacherUtils.NormalizeLessonContentText(
                                !string.IsNullOrWhiteSpace(targetAct.Title) ? targetAct.Title :
                                (!string.IsNullOrWhiteSpace(targetAct.Name) ? targetAct.Name : "Hoạt động học tập"));
                            mainIdx++;
                            updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                            {
                                ["[Tên hoạt động]"] = actName
                            });
                        }

                        if (Regex.IsMatch(pText, @"\[Nội\s*dung\s*bài\s*tập\]", RegexOptions.IgnoreCase))
                        {
                            var exAct = exIdx < mainActs.Count ? mainActs[exIdx++] : currentAct;
                            exIdx = exIdx <= mainActs.Count ? exIdx : exIdx;
                            var exRaw = !string.IsNullOrWhiteSpace(exAct.ExpectedProduct) ? exAct.ExpectedProduct :
                                (!string.IsNullOrWhiteSpace(exAct.ExpectedProducts) ? exAct.ExpectedProducts :
                                (!string.IsNullOrWhiteSpace(exAct.TeacherActivity) ? exAct.TeacherActivity :
                                (!string.IsNullOrWhiteSpace(exAct.TeacherActions) ? exAct.TeacherActions : "Hoàn thành bài tập theo hướng dẫn của SGK.")));
                            var exVal = TeacherUtils.NormalizeLessonContentText(exRaw);
                            updatedP = OoxmlTextWriter.ReplacePlaceholdersInParagraph(updatedP, new Dictionary<string, string>(StringComparer.Ordinal)
                            {
                                ["[Nội dung bài tập]"] = exVal
                            });
                        }

                        return updatedP;
                    });

                    processedRow = DrawingBlockRegex.Replace(processedRow, string.Empty);
                    processedRow = PictBlockRegex.Replace(processedRow, string.Empty);

                    processedRow = TextTagStripRegex.Replace(processedRow, m =>
                    {
                        var attrs = m.Groups[1].Value;
                        var text = m.Groups[2].Value;
                        var cleaned = DurationStripRegex.Replace(text, string.Empty);
                        cleaned = DurationLabelStripRegex.Replace(cleaned, string.Empty);
                        return cleaned != text ? $"<w:t{attrs}>{cleaned}</w:t>" : m.Value;
                    });

                    processedRow = TcRegex.Replace(processedRow, tcMatch =>
                    {
                        if (!ParagraphExistsRegex.IsMatch(tcMatch.Groups[1].Value))
                        {
                            return tcMatch.Value.Replace("</w:tc>", "<w:p><w:pPr><w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\"/></w:rPr></w:pPr></w:p></w:tc>");
                        }
                        return tcMatch.Value;
                    });

                    return OoxmlTextWriter.NormalizeParagraphsInXml(processedRow);
                });

                newTblInner = DrawingBlockRegex.Replace(newTblInner, string.Empty);
                newTblInner = PictBlockRegex.Replace(newTblInner, string.Empty);

                var newTableXml = fullTblXml.Replace(innerTblXml, newTblInner);
                return documentXml!.Substring(0, tblStart) + newTableXml + documentXml.Substring(tblEnd);
            }

            // Prototype-row cloning mode
            var rows = new List<(string FullXml, string InnerXml)>();
            foreach (Match rm in TrRegex.Matches(innerTblXml))
            {
                rows.Add((rm.Value, rm.Groups[1].Value));
            }
            if (rows.Count == 0) return documentXml!;

            if (!mapping.PrototypeRowIndex.HasValue)
            {
                throw new DocxPackageException(
                    "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND",
                    "Mẫu Word thiếu cấu hình hàng mẫu hoạt động (prototypeRowIndex).");
            }
            var protoRowIdx = mapping.PrototypeRowIndex.Value;
            if (protoRowIdx < 0 || protoRowIdx >= rows.Count)
            {
                throw new DocxPackageException(
                    "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND",
                    $"Hàng mẫu prototypeRowIndex ({protoRowIdx}) không tồn tại trong bảng (tổng {rows.Count} hàng).");
            }

            var startRowIdx = mapping.ActivityStartRow ?? protoRowIdx;
            var endRowIdx = mapping.ActivityEndRow ?? protoRowIdx;
            if (startRowIdx < 0 || startRowIdx > protoRowIdx || protoRowIdx > endRowIdx || endRowIdx >= rows.Count)
            {
                throw new DocxPackageException(
                    "INVALID_ACTIVITY_REGION",
                    $"Phạm vi hàng hoạt động không hợp lệ: start={startRowIdx}, proto={protoRowIdx}, end={endRowIdx}, tổng hàng={rows.Count}.");
            }

            var prototypeRowXml = rows[protoRowIdx].FullXml;
            var protoCells = ParseRowCells(prototypeRowXml);

            foreach (var cell in protoCells)
            {
                var tcPr = cell.Templates.TcPr;
                var vMergeMatch = VMergeDetectRegex.Match(tcPr);
                if (vMergeMatch.Success && !Regex.IsMatch(vMergeMatch.Value, @"w:val=""restart""", RegexOptions.IgnoreCase))
                {
                    throw new DocxPackageException(
                        "UNSAFE_PROTOTYPE_MERGE",
                        "Hàng mẫu hoạt động chứa ô gộp dọc tiếp diễn (vMerge continuation), không thể nhân bản an toàn.");
                }
            }

            var teacherCol = mapping.TeacherColumn ?? 0;
            var studentCol = mapping.StudentColumn ?? 1;
            var teacherCellIdx = protoCells.FindIndex(c => c.LogicalStart <= teacherCol && c.LogicalEnd >= teacherCol);
            var studentCellIdx = protoCells.FindIndex(c => c.LogicalStart <= studentCol && c.LogicalEnd >= studentCol);
            if (teacherCellIdx == -1 || studentCellIdx == -1 || teacherCellIdx == studentCellIdx)
            {
                throw new DocxPackageException(
                    "AMBIGUOUS_ACTIVITY_COLUMN_MAPPING",
                    $"Cột giáo viên (logical {teacherCol}) và cột học sinh (logical {studentCol}) ánh xạ vào cùng một ô hoặc không tồn tại.");
            }

            var headerRowsXml = string.Concat(rows.Take(startRowIdx).Select(r => r.FullXml));
            var trailingRowsXml = string.Concat(rows.Skip(endRowIdx + 1).Select(r => r.FullXml));
            var newActivityRowsXml = string.Concat(activities.Select(act => GenerateActivityRowXml(prototypeRowXml, act, mapping, includeSourceReferences)));

            var firstTrIdx = innerTblXml.IndexOf("<w:tr", StringComparison.Ordinal);
            var tblPrAndGrid = firstTrIdx > 0 ? innerTblXml.Substring(0, firstTrIdx) : string.Empty;

            var updatedTableXml = $"<w:tbl>{tblPrAndGrid}{headerRowsXml}{newActivityRowsXml}{trailingRowsXml}</w:tbl>";
            return documentXml!.Substring(0, tblStart) + updatedTableXml + documentXml.Substring(tblEnd);
        }
    }
}
