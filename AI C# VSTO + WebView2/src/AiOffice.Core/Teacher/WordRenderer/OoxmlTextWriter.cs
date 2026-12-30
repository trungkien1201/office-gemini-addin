using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using AiOffice.Core.Teacher.Templates;

namespace AiOffice.Core.Teacher.WordRenderer
{
    public sealed class OoxmlTextRun
    {
        public string FullMatch { get; set; } = string.Empty;
        public string Attrs { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
        public string RawInner { get; set; } = string.Empty;
        public int StartIndex { get; set; }
        public int EndIndex { get; set; }
    }

    public sealed class OoxmlBalancedElement
    {
        public int Index { get; set; }
        public int StartIndex { get; set; }
        public int EndIndex { get; set; }
        public string OpenTag { get; set; } = string.Empty;
        public string Attrs { get; set; } = string.Empty;
        public string CloseTag { get; set; } = string.Empty;
        public string InnerXml { get; set; } = string.Empty;
        public string FullMatch { get; set; } = string.Empty;
        public string RawXml { get; set; } = string.Empty;
    }

    public sealed class OoxmlDocumentParagraph
    {
        public int Index { get; set; }
        public int StartIndex { get; set; }
        public int EndIndex { get; set; }
        public string RawXml { get; set; } = string.Empty;
        public string InnerXml { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
        public bool InsideTable { get; set; }
        public int? TableIndex { get; set; }
        public bool InsideContentControl { get; set; }
        public bool DirectBodyParagraph { get; set; }
    }

    public sealed class OoxmlMaskedBlock
    {
        public string Token { get; set; } = string.Empty;
        public string Content { get; set; } = string.Empty;
    }

    public sealed class OoxmlMaskedResult
    {
        public string Masked { get; set; } = string.Empty;
        public List<OoxmlMaskedBlock> Blocks { get; set; } = new List<OoxmlMaskedBlock>();
    }

    /// <summary>
    /// Low-level OOXML paragraph/run reader, placeholder replacer, soft-break splitter,
    /// alignment/whitespace/math normalizer, and 14pt Times New Roman run standardizer.
    /// C# netstandard2.0 port of src/teacher/word-renderer/ooxmlTextWriter.js.
    /// </summary>
    public static class OoxmlTextWriter
    {
        private const string OpenTagAttrsPattern = @"(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?";
        private const string AttrCharsLazyPattern = @"(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*?";
        private const string WsCharClass = @"[ \t\u00a0\u1680\u2000-\u200a\u202f\u205f\u3000]";

        public const string Default14PtRFonts = "<w:rFonts w:ascii=\"Times New Roman\" w:hAnsi=\"Times New Roman\" w:cs=\"Times New Roman\"/>";
        public const string Default14PtSz = "<w:sz w:val=\"28\"/><w:szCs w:val=\"28\"/>";
        public const string Default14PtRPrChildren = Default14PtRFonts + Default14PtSz;

        private static readonly string[] OpaqueContainerTags =
        {
            "mc:AlternateContent",
            "w:drawing",
            "w:pict",
            "w:object",
            "w:txbxContent"
        };

        private static readonly Regex TextTagRegex = new Regex(
            @"<w:t(?=[>\s])(\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>([\s\S]*?)</w:t\s*>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SimpleTextTagRegex = new Regex(
            @"<w:t(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>([^<]*)</w:t\s*>",
            RegexOptions.Compiled);

        private static readonly Regex NextFieldRegex = new Regex(
            @"(\t{1,}|\s{3,})(?=[A-ZĐÀÁẢÃẠĂẮẰẲẴẶÂẤẦẨẪẬÊẾỀỂỄỆÔỐỒỔỖỘƠỚỜỞỠỢƯỨỪỬỮỰ][a-zàáảãạăắằẳẵặâấầẩẫậêếềểễệôốồổỗộơớờởỡợưứừửữự]+\s*:)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PrefixLabelRegex = new Regex(
            @"(?:LUYỆN\s*ĐỌC|LUYỆN\s*TẬP|LUYỆN\s*TỪ\s*VÀ\s*CÂU|VIẾT|NGHE\s*-\s*VIẾT|HĐTCĐ|SINH\s*HOẠT\s*LỚP|BÀI(?:\s*HỌC|\s*DẠY)?)\s*[:：]\s*$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex PrefixStripRegex = new Regex(
            @"^(?:Luyện\s*đọc|Luyện\s*tập|Luyện\s*từ\s*và\s*câu|Viết|Nghe\s*-\s*viết|HĐTCĐ|Sinh\s*hoạt\s*lớp|Bài(?:\s*học|\s*dạy)?)\s*[:：\-]?\s*",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LeadingWsRegex = new Regex("^" + WsCharClass + "+", RegexOptions.Compiled);
        private static readonly Regex TrailingWsRegex = new Regex(WsCharClass + "+$", RegexOptions.Compiled);
        private static readonly Regex MultiWsRegex = new Regex(WsCharClass + "{2,}", RegexOptions.Compiled);
        private static readonly Regex DottedLineRegex = new Regex(@"^\s*\.{10,}\s*$", RegexOptions.Compiled);
        private static readonly Regex EdgeWhitespaceRegex = new Regex(@"^\s|\s$", RegexOptions.Compiled);
        private static readonly Regex XmlSpaceAttrRegex = new Regex(@"\s*xml:space\s*=\s*[""'][^""']*[""']", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex XmlSpaceAttrNoLeadingWsRegex = new Regex(@"xml:space\s*=\s*[""'][^""']*[""']", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex OpaqueCheckRegex = new Regex(
            @"<(?:w:txbxContent|w:drawing|w:pict|w:object|mc:AlternateContent)(?=[/>\s])",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex OpaqueContainerScanRegex = new Regex(
            @"<(\/?)(" + string.Join("|", OpaqueContainerTags.Select(Regex.Escape)) + @")(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex BrTagRegex = new Regex(
            @"<w:br(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>\s*</w:br\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex BrTypeAttrRegex = new Regex(
            @"\bw:type\s*=\s*[""']([^""']*)[""']",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex TabElementCheckRegex = new Regex(
            @"<w:tab(?:\s|/|>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex JcOpenCloseRegex = new Regex(
            @"<w:jc\s+" + AttrCharsLazyPattern + @"w:val=[""'](?:both|distribute)[""']" + AttrCharsLazyPattern + @">\s*</w:jc\s*>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex JcSelfClosingRegex = new Regex(
            @"<w:jc\s+" + AttrCharsLazyPattern + @"w:val=[""'](?:both|distribute)[""']" + AttrCharsLazyPattern + @"/?>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RunWrapperRegex = new Regex(
            @"^<w:r((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)>([\s\S]*)</w:r\s*>$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LeadingRPrRegex = new Regex(
            @"^\s*(<w:rPr(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:rPr\s*>))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SplitBodyTokenRegex = new Regex(
            @"<(\/?)(w:r|w:hyperlink|w:ins|w:br)(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex HyperlinkOrInsWrapperRegex = new Regex(
            @"^<w:(hyperlink|ins)((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)>([\s\S]*)</w:\1\s*>$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex VisibleNonTextElementRegex = new Regex(
            @"<(?:w:drawing|w:pict|w:sym|w:object|w:br|w:tab|w:cr|w:fldChar|w:instrText|w:txbxContent|mc:AlternateContent)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ParagraphOuterRegex = new Regex(
            @"^(\s*<w:p(?=[>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>)([\s\S]*)(</w:p\s*>\s*)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex LeadingPPrRegex = new Regex(
            @"^\s*(<w:pPr(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:pPr\s*>))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex AnyPPrRegex = new Regex(
            @"<w:pPr(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:pPr\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SzTagRegex = new Regex(
            @"<w:sz\s+" + AttrCharsLazyPattern + @"\bw:val=[""'][^""']*[""']" + AttrCharsLazyPattern + @"(?:\/>|>\s*</w:sz\s*>|>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SzCsTagRegex = new Regex(
            @"<w:szCs\s+" + AttrCharsLazyPattern + @"\bw:val=[""'][^""']*[""']" + AttrCharsLazyPattern + @"(?:\/>|>\s*</w:szCs\s*>|>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex SelfClosingRPrRegex = new Regex(
            @"^(\s*)<w:rPr((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)\/>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex OpenRPrStartRegex = new Regex(
            @"^(\s*)<w:rPr(?=[>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?>",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RPrChangeRegex = new Regex(
            @"<w:rPrChange(?=[/>\s])(?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?(?:\/>|>[\s\S]*?</w:rPrChange\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RFontsCheckRegex = new Regex(@"<w:rFonts(?=[/>\s])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SzCheckRegex = new Regex(@"<w:sz(?=[/>\s])", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex SzCsCheckRegex = new Regex(@"<w:szCs(?=[/>\s])", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex ClampDots96Regex = new Regex(
            @"(<w:t(?:\s[^>]*)?>)\s*\.{96,}\s*(</w:t\s*>)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly ConcurrentDictionary<string, Regex> BalancedTagRegexCache =
            new ConcurrentDictionary<string, Regex>(StringComparer.Ordinal);

        public static string EscapeXml(string? val)
        {
            if (val == null) return string.Empty;
            return val
                .Replace("&", "&amp;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;")
                .Replace("\"", "&quot;")
                .Replace("'", "&apos;");
        }

        public static string UnescapeXml(string? str)
        {
            if (string.IsNullOrEmpty(str)) return string.Empty;
            return str!
                .Replace("&quot;", "\"")
                .Replace("&apos;", "'")
                .Replace("&gt;", ">")
                .Replace("&lt;", "<")
                .Replace("&amp;", "&");
        }

        public static string FormatTextForOoxmlRun(string? text)
        {
            var escaped = EscapeXml(text);
            var parts = Regex.Split(escaped, @"\r?\n");
            if (parts.Length <= 1) return escaped;
            return string.Join("</w:t><w:br/><w:t xml:space=\"preserve\">", parts);
        }

        public static List<OoxmlTextRun> ExtractRunsFromParagraph(string? pXml)
        {
            var runs = new List<OoxmlTextRun>();
            if (string.IsNullOrEmpty(pXml)) return runs;

            foreach (Match m in TextTagRegex.Matches(pXml!))
            {
                var rawInner = m.Groups[2].Value;
                runs.Add(new OoxmlTextRun
                {
                    FullMatch = m.Value,
                    Attrs = m.Groups[1].Value,
                    Text = UnescapeXml(rawInner),
                    RawInner = rawInner,
                    StartIndex = m.Index,
                    EndIndex = m.Index + m.Length
                });
            }
            return runs;
        }

        public static string ReplacePlaceholdersInParagraph(string pXml, IDictionary<string, string>? placeholderMap)
        {
            if (string.IsNullOrEmpty(pXml) || placeholderMap == null || placeholderMap.Count == 0)
            {
                return pXml ?? string.Empty;
            }

            var modifiedXml = pXml;
            var hasMatch = true;
            var safetyLoop = 0;

            var sortedEntries = placeholderMap
                .OrderByDescending(kv => kv.Key.Length)
                .ToList();

            while (hasMatch && safetyLoop < 50)
            {
                safetyLoop++;
                hasMatch = false;

                var runs = ExtractRunsFromParagraph(modifiedXml);
                if (runs.Count == 0) break;

                var fullText = string.Concat(runs.Select(r => r.Text));

                foreach (var kv in sortedEntries)
                {
                    if (kv.Value == null) continue;
                    var rawKey = kv.Key;
                    var valStr = kv.Value;

                    var keyVariants = BuildPlaceholderKeyVariants(rawKey);
                    foreach (var variant in keyVariants)
                    {
                        var foundIdx = fullText.IndexOf(variant, StringComparison.Ordinal);
                        var targetLen = variant.Length;

                        if (foundIdx < 0 && variant.StartsWith("[", StringComparison.Ordinal) && variant.EndsWith("]", StringComparison.Ordinal))
                        {
                            var inner = variant.Substring(1, variant.Length - 2);
                            var innerEsc = Regex.Replace(Regex.Escape(inner), @"\\\s+", @"\s*");
                            var flexMatch = Regex.Match(fullText, @"\[\s*" + innerEsc + @"\s*\]", RegexOptions.IgnoreCase);
                            if (flexMatch.Success)
                            {
                                foundIdx = flexMatch.Index;
                                targetLen = flexMatch.Length;
                            }
                        }

                        if (foundIdx < 0) continue;

                        hasMatch = true;
                        var targetEnd = foundIdx + targetLen;

                        var effectiveVal = valStr;
                        var textBefore = fullText.Substring(0, foundIdx);
                        if (PrefixLabelRegex.IsMatch(textBefore))
                        {
                            effectiveVal = PrefixStripRegex.Replace(effectiveVal, string.Empty).Trim();
                        }

                        if (TryMapTextSpanToRuns(runs, foundIdx, targetEnd, out var startRunIdx, out var startOffsetInRun, out var endRunIdx, out var endOffsetInRun))
                        {
                            modifiedXml = ReplaceSpanAcrossRuns(modifiedXml, runs, startRunIdx, startOffsetInRun, endRunIdx, endOffsetInRun, FormatTextForOoxmlRun(effectiveVal));
                            break;
                        }
                    }

                    if (hasMatch) break;
                }
            }

            return modifiedXml;
        }

        public static string ReplaceContextualPlaceholdersInParagraph(
            string pXml,
            ScheduleRenderContext? scheduleItem = null,
            IDictionary<string, string>? placeholders = null,
            string? fallbackLessonTitle = null,
            string? fallbackLessonPart = null,
            string? fallbackLessonNumber = null)
        {
            if (string.IsNullOrEmpty(pXml)) return pXml ?? string.Empty;
            var modifiedXml = pXml;

            string? period = scheduleItem?.PeriodNumber?.ToString();
            if (string.IsNullOrWhiteSpace(period) && placeholders != null && placeholders.TryGetValue("tiet", out var pVal))
            {
                period = pVal;
            }
            if (!string.IsNullOrWhiteSpace(period))
            {
                var periodMap = BuildTietPlaceholderVariants(period!);
                modifiedXml = ReplacePlaceholdersInParagraph(modifiedXml, periodMap);
                modifiedXml = Regex.Replace(modifiedXml, @"TIẾT\s*(\d+|\[\.\.\.\])::", "TIẾT $1:");
            }

            var part = fallbackLessonPart ?? scheduleItem?.LessonPart;
            if (string.IsNullOrWhiteSpace(part) && placeholders != null && placeholders.TryGetValue("phan_bai", out var partVal))
            {
                part = partVal;
            }
            var partNum = string.Empty;
            if (!string.IsNullOrWhiteSpace(part))
            {
                var m = Regex.Match(part!, @"\d+");
                if (m.Success) partNum = m.Value;
            }
            if (!string.IsNullOrEmpty(partNum))
            {
                var partMap = new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    ["(T[...])"] = $"(T{partNum})",
                    ["(t[...])"] = $"(T{partNum})",
                    ["T[...]"] = $"T{partNum}",
                    ["t[...]"] = $"T{partNum}"
                };
                modifiedXml = ReplacePlaceholdersInParagraph(modifiedXml, partMap);
            }

            var title = fallbackLessonTitle;
            if (string.IsNullOrWhiteSpace(title) && placeholders != null && placeholders.TryGetValue("ten_bai", out var tbVal))
            {
                title = tbVal;
            }

            var lessonNum = fallbackLessonNumber ?? scheduleItem?.LessonNumber;
            if (string.IsNullOrWhiteSpace(lessonNum) && !string.IsNullOrWhiteSpace(title))
            {
                var m = Regex.Match(title!, @"bài\s*(\d+)", RegexOptions.IgnoreCase);
                if (m.Success) lessonNum = m.Groups[1].Value;
            }
            if (!string.IsNullOrWhiteSpace(lessonNum))
            {
                var lessonMap = new Dictionary<string, string>(StringComparer.Ordinal)
                {
                    ["BÀI [...]"] = $"BÀI {lessonNum}",
                    ["Bài [...]"] = $"BÀI {lessonNum}",
                    ["bài [...]"] = $"BÀI {lessonNum}",
                    ["BÀI [..]"] = $"BÀI {lessonNum}",
                    ["Bài [..]"] = $"BÀI {lessonNum}"
                };
                modifiedXml = ReplacePlaceholdersInParagraph(modifiedXml, lessonMap);
            }

            if (!string.IsNullOrWhiteSpace(title))
            {
                var topicMatch = Regex.Match(title!, @"chủ\s*(?:đề|điểm)\s*(\d+)", RegexOptions.IgnoreCase);
                if (topicMatch.Success)
                {
                    var topicNum = topicMatch.Groups[1].Value;
                    var topicMap = new Dictionary<string, string>(StringComparer.Ordinal)
                    {
                        ["CHỦ ĐỀ [...]"] = $"CHỦ ĐỀ {topicNum}",
                        ["Chủ đề [...]"] = $"CHỦ ĐỀ {topicNum}",
                        ["CHỦ ĐIỂM [...]"] = $"CHỦ ĐIỂM {topicNum}",
                        ["Chủ điểm [...]"] = $"CHỦ ĐIỂM {topicNum}"
                    };
                    modifiedXml = ReplacePlaceholdersInParagraph(modifiedXml, topicMap);
                }
            }

            return modifiedXml;
        }

        public static Dictionary<string, string> BuildTietPlaceholderVariants(string period)
        {
            var p = period.Trim();
            return new Dictionary<string, string>(StringComparer.Ordinal)
            {
                ["Tiết [...]"] = $"TIẾT {p}:",
                ["tiết [...]"] = $"TIẾT {p}:",
                ["TIẾT [...]"] = $"TIẾT {p}:",
                ["Tiết: [...]"] = $"TIẾT {p}:",
                ["tiết: [...]"] = $"TIẾT {p}:",
                ["TIẾT: [...]"] = $"TIẾT {p}:",
                ["Tiết [...]:"] = $"TIẾT {p}:",
                ["tiết [...]:"] = $"tiết {p}:",
                ["TIẾT [...]:"] = $"TIẾT {p}:",
                ["Tiết [...] ."] = $"TIẾT {p}:",
                ["Tiết [...]."] = $"TIẾT {p}:",
                ["tiết [...]."] = $"TIẾT {p}:",
                ["TIẾT [...]."] = $"TIẾT {p}:",
                ["Tiết: [...]."] = $"TIẾT {p}:",
                ["Tiết: [...] :"] = $"TIẾT {p}:",
                ["Tiết [...]-"] = $"TIẾT {p}:",
                ["TIẾT [...]-"] = $"TIẾT {p}:"
            };
        }

        public static string ReplaceSemanticLabelsInParagraph(
            string pXml,
            IEnumerable<(Regex[] Patterns, string Value)>? labelReplacements)
        {
            if (string.IsNullOrEmpty(pXml) || labelReplacements == null)
            {
                return pXml ?? string.Empty;
            }

            var modifiedXml = pXml;
            foreach (var (patterns, value) in labelReplacements)
            {
                if (string.IsNullOrEmpty(value)) continue;

                var runs = ExtractRunsFromParagraph(modifiedXml);
                if (runs.Count == 0) continue;

                var fullText = string.Concat(runs.Select(r => r.Text));

                foreach (var pattern in patterns)
                {
                    var match = pattern.Match(fullText);
                    if (!match.Success) continue;

                    var prefixEndIdx = match.Index + match.Length;
                    var afterText = fullText.Substring(prefixEndIdx);
                    var nextFieldMatch = NextFieldRegex.Match(afterText);
                    var valEndIdx = nextFieldMatch.Success ? prefixEndIdx + nextFieldMatch.Index : fullText.Length;

                    if (TryMapTextSpanToRunsInclusiveEnd(runs, prefixEndIdx, valEndIdx, out var startRunIdx, out var startOffsetInRun, out var endRunIdx, out var endOffsetInRun))
                    {
                        var beforeRaw = runs[startRunIdx].Text.Substring(0, startOffsetInRun);
                        var needsLeadingSpace = beforeRaw.Length > 0 &&
                                                !beforeRaw.EndsWith(" ", StringComparison.Ordinal) &&
                                                !beforeRaw.EndsWith("\t", StringComparison.Ordinal);
                        var formattedVal = FormatTextForOoxmlRun((needsLeadingSpace ? " " : string.Empty) + value.Trim());
                        modifiedXml = ReplaceSpanAcrossRuns(modifiedXml, runs, startRunIdx, startOffsetInRun, endRunIdx, endOffsetInRun, formattedVal);
                        break;
                    }
                }
            }

            return modifiedXml;
        }

        public static List<(int Index, int Start, int End)> FindEnclosingRanges(string? documentXml, string openTag, string closeTag)
        {
            var ranges = new List<(int Index, int Start, int End)>();
            if (string.IsNullOrEmpty(documentXml) || string.IsNullOrEmpty(openTag) || string.IsNullOrEmpty(closeTag))
            {
                return ranges;
            }

            var openRegex = new Regex("<" + Regex.Escape(openTag) + OpenTagAttrsPattern + ">");
            var closeRegex = new Regex("</" + Regex.Escape(closeTag) + @"\s*>");

            var events = new List<(int Pos, int EndPos, bool IsOpen)>();
            foreach (Match m in openRegex.Matches(documentXml!))
            {
                events.Add((m.Index, m.Index + m.Length, true));
            }
            foreach (Match m in closeRegex.Matches(documentXml!))
            {
                events.Add((m.Index, m.Index + m.Length, false));
            }
            events.Sort((a, b) => a.Pos.CompareTo(b.Pos));

            var stack = new Stack<(int Pos, int EndPos)>();
            var rootIndex = 0;
            foreach (var ev in events)
            {
                if (ev.IsOpen)
                {
                    stack.Push((ev.Pos, ev.EndPos));
                }
                else if (stack.Count > 0)
                {
                    var openEv = stack.Pop();
                    if (stack.Count == 0)
                    {
                        ranges.Add((rootIndex++, openEv.Pos, ev.EndPos));
                    }
                }
            }

            return ranges;
        }

        public static List<OoxmlBalancedElement> FindOuterBalancedElements(string? xml, string tagName)
        {
            var elements = new List<OoxmlBalancedElement>();
            if (string.IsNullOrEmpty(xml) || string.IsNullOrEmpty(tagName)) return elements;

            var tagRegex = BalancedTagRegexCache.GetOrAdd(tagName, t =>
                new Regex(
                    @"<(\/?)(" + Regex.Escape(t) + @")(?=[/>\s])((?:\s(?:[^>\""'/]|""[^""]*""|'[^']*'|/(?!>))*)?)(\/?)>",
                    RegexOptions.IgnoreCase | RegexOptions.Compiled));

            var stack = new Stack<(int StartIndex, int OpenTagEnd, string OpenTag, string Attrs)>();
            var index = 0;

            foreach (Match m in tagRegex.Matches(xml!))
            {
                var isClosing = m.Groups[1].Value == "/";
                var attrs = m.Groups[3].Value;
                var isSelfClosing = !isClosing && m.Groups[4].Value == "/";

                if (isSelfClosing) continue;

                if (!isClosing)
                {
                    stack.Push((m.Index, m.Index + m.Length, m.Value, attrs));
                }
                else if (stack.Count > 0)
                {
                    var openInfo = stack.Pop();
                    if (stack.Count == 0)
                    {
                        var endIndex = m.Index + m.Length;
                        var innerXml = xml!.Substring(openInfo.OpenTagEnd, m.Index - openInfo.OpenTagEnd);
                        var fullMatch = xml.Substring(openInfo.StartIndex, endIndex - openInfo.StartIndex);
                        elements.Add(new OoxmlBalancedElement
                        {
                            Index = index++,
                            StartIndex = openInfo.StartIndex,
                            EndIndex = endIndex,
                            OpenTag = openInfo.OpenTag,
                            Attrs = openInfo.Attrs,
                            CloseTag = m.Value,
                            InnerXml = innerXml,
                            FullMatch = fullMatch,
                            RawXml = fullMatch
                        });
                    }
                }
            }

            return elements;
        }

        public static string ReplaceOuterBalancedElements(
            string? xml,
            string tagName,
            Func<string, OoxmlBalancedElement, string?> replacer)
        {
            if (string.IsNullOrEmpty(xml) || replacer == null) return xml ?? string.Empty;

            var elements = FindOuterBalancedElements(xml, tagName);
            if (elements.Count == 0) return xml!;

            var sb = new StringBuilder(xml!.Length);
            var cursor = 0;
            foreach (var el in elements)
            {
                if (el.StartIndex > cursor)
                {
                    sb.Append(xml, cursor, el.StartIndex - cursor);
                }
                var replacement = replacer(el.FullMatch, el);
                sb.Append(replacement ?? el.FullMatch);
                cursor = el.EndIndex;
            }
            if (cursor < xml.Length)
            {
                sb.Append(xml, cursor, xml.Length - cursor);
            }
            return sb.ToString();
        }

        public static List<OoxmlBalancedElement> ExtractOpenParagraphsSafely(string? xml)
        {
            return FindOuterBalancedElements(xml, "w:p");
        }

        public static string ForEachOuterParagraphSafely(string? xml, Func<string, OoxmlBalancedElement, string?> callback)
        {
            return ReplaceOuterBalancedElements(xml, "w:p", callback);
        }

        public static string ForEachOuterParagraphSafely(string? xml, Func<string, string?> callback)
        {
            if (callback == null) return xml ?? string.Empty;
            return ReplaceOuterBalancedElements(xml, "w:p", (fullMatch, _) => callback(fullMatch));
        }

        public static List<OoxmlDocumentParagraph> ParseDocumentParagraphs(string? documentXml)
        {
            var paragraphs = new List<OoxmlDocumentParagraph>();
            if (string.IsNullOrEmpty(documentXml)) return paragraphs;

            var tblRanges = FindEnclosingRanges(documentXml, "w:tbl", "w:tbl");
            var sdtRanges = FindEnclosingRanges(documentXml, "w:sdt", "w:sdt");
            var openParagraphs = ExtractOpenParagraphsSafely(documentXml);

            foreach (var p in openParagraphs)
            {
                var innerXml = p.InnerXml;
                var textSource = OpaqueCheckRegex.IsMatch(innerXml)
                    ? MaskOpaqueContainers(innerXml).Masked
                    : innerXml;

                var sb = new StringBuilder();
                foreach (Match tMatch in SimpleTextTagRegex.Matches(textSource))
                {
                    sb.Append(UnescapeXml(tMatch.Groups[1].Value));
                }

                var pStart = p.StartIndex;
                var pEnd = p.EndIndex;
                int? tableIndex = null;
                var insideTable = false;
                foreach (var r in tblRanges)
                {
                    if (pStart >= r.Start && pEnd <= r.End)
                    {
                        insideTable = true;
                        tableIndex = r.Index;
                        break;
                    }
                }

                var insideContentControl = sdtRanges.Any(r => pStart >= r.Start && pEnd <= r.End);

                paragraphs.Add(new OoxmlDocumentParagraph
                {
                    Index = p.Index,
                    StartIndex = pStart,
                    EndIndex = pEnd,
                    RawXml = p.RawXml,
                    InnerXml = innerXml,
                    Text = sb.ToString().Trim(),
                    InsideTable = insideTable,
                    TableIndex = tableIndex,
                    InsideContentControl = insideContentControl,
                    DirectBodyParagraph = !insideTable && !insideContentControl
                });
            }

            return paragraphs;
        }

        public static OoxmlDocumentParagraph? LocateDocumentParagraphByAnalysisIndex(string? documentXml, int targetIndex)
        {
            if (targetIndex < 0 || string.IsNullOrEmpty(documentXml)) return null;
            var paras = ParseDocumentParagraphs(documentXml);
            return targetIndex < paras.Count ? paras[targetIndex] : null;
        }

        public static OoxmlMaskedResult MaskOpaqueContainers(string? xml)
        {
            if (string.IsNullOrEmpty(xml))
            {
                return new OoxmlMaskedResult { Masked = xml ?? string.Empty };
            }

            var ranges = new List<(int Start, int End)>();
            var stack = new List<(string TagName, int StartIndex)>();

            foreach (Match m in OpaqueContainerScanRegex.Matches(xml!))
            {
                var isClosing = m.Groups[1].Value == "/";
                var tagName = m.Groups[2].Value.ToLowerInvariant();
                var isSelfClosing = !isClosing && m.Groups[4].Value == "/";
                if (isSelfClosing) continue;

                if (!isClosing)
                {
                    stack.Add((tagName, m.Index));
                }
                else if (stack.Count > 0)
                {
                    var matchIdx = -1;
                    for (var i = stack.Count - 1; i >= 0; i--)
                    {
                        if (stack[i].TagName == tagName)
                        {
                            matchIdx = i;
                            break;
                        }
                    }
                    if (matchIdx != -1)
                    {
                        var opened = stack[matchIdx];
                        stack.RemoveRange(matchIdx, stack.Count - matchIdx);
                        if (stack.Count == 0)
                        {
                            ranges.Add((opened.StartIndex, m.Index + m.Length));
                        }
                    }
                }
            }

            if (ranges.Count == 0)
            {
                return new OoxmlMaskedResult { Masked = xml! };
            }

            var prefix = "__ooxml_opaque_";
            while (xml!.IndexOf(prefix, StringComparison.Ordinal) >= 0)
            {
                prefix += "x_";
            }

            var blocks = new List<OoxmlMaskedBlock>(ranges.Count);
            var sb = new StringBuilder(xml.Length);
            var cursor = 0;
            for (var i = 0; i < ranges.Count; i++)
            {
                var r = ranges[i];
                if (r.Start > cursor)
                {
                    sb.Append(xml, cursor, r.Start - cursor);
                }
                var token = $"<{prefix}{i}/>";
                blocks.Add(new OoxmlMaskedBlock
                {
                    Token = token,
                    Content = xml.Substring(r.Start, r.End - r.Start)
                });
                sb.Append(token);
                cursor = r.End;
            }
            if (cursor < xml.Length)
            {
                sb.Append(xml, cursor, xml.Length - cursor);
            }

            return new OoxmlMaskedResult
            {
                Masked = sb.ToString(),
                Blocks = blocks
            };
        }

        public static string UnmaskOpaqueContainers(string? xml, IReadOnlyList<OoxmlMaskedBlock>? blocks)
        {
            if (string.IsNullOrEmpty(xml) || blocks == null || blocks.Count == 0)
            {
                return xml ?? string.Empty;
            }

            var result = xml!;
            foreach (var b in blocks)
            {
                result = result.Replace(b.Token, b.Content);
            }
            return result;
        }

        public static string NormalizeParagraphAlignmentLeftXml(string? pXml)
        {
            if (string.IsNullOrEmpty(pXml)) return string.Empty;
            var masked = MaskOpaqueContainers(pXml);
            var updated = JcOpenCloseRegex.Replace(masked.Masked, "<w:jc w:val=\"left\"/>");
            updated = JcSelfClosingRegex.Replace(updated, "<w:jc w:val=\"left\"/>");
            return UnmaskOpaqueContainers(updated, masked.Blocks);
        }

        public static bool IsSoftBreakTag(string? brTag)
        {
            if (string.IsNullOrEmpty(brTag)) return false;
            var m = BrTypeAttrRegex.Match(brTag!);
            if (!m.Success) return true;
            return string.Equals(m.Groups[1].Value, "textWrapping", StringComparison.OrdinalIgnoreCase);
        }

        public static string SplitSoftBreaksInParagraphXml(string? pXml)
        {
            if (string.IsNullOrEmpty(pXml)) return string.Empty;

            var masked = MaskOpaqueContainers(pXml);

            var hasSoftBreak = false;
            foreach (Match m in BrTagRegex.Matches(masked.Masked))
            {
                if (IsSoftBreakTag(m.Value))
                {
                    hasSoftBreak = true;
                    break;
                }
            }

            if (!hasSoftBreak)
            {
                return NormalizeParagraphAlignmentLeftXml(pXml);
            }

            var pMatch = ParagraphOuterRegex.Match(masked.Masked);
            if (!pMatch.Success)
            {
                return NormalizeParagraphAlignmentLeftXml(pXml);
            }

            var pOpen = pMatch.Groups[1].Value.TrimStart();
            var pInner = pMatch.Groups[2].Value;
            var pClose = pMatch.Groups[3].Value.TrimEnd();

            var rawPPr = string.Empty;
            var bodyXml = pInner;
            var pPrMatch = LeadingPPrRegex.Match(pInner);
            if (pPrMatch.Success)
            {
                rawPPr = pPrMatch.Groups[1].Value;
                bodyXml = pInner.Substring(pPrMatch.Length);
            }
            var cleanPPr = NormalizeParagraphAlignmentLeftXml(rawPPr);

            var lineChunksList = SplitBodyOnSoftBreaks(bodyXml);
            var nonEmptyParagraphs = new List<string>();

            foreach (var chunks in lineChunksList)
            {
                var rawLineBody = string.Concat(chunks);
                var leadingTrimmed = TrimLeadingWhitespaceInParagraphBody(rawLineBody);
                var cleanedMaskedBody = TrimTrailingWhitespaceInParagraphBody(leadingTrimmed);
                var cleanedLineBody = UnmaskOpaqueContainers(cleanedMaskedBody, masked.Blocks);
                if (HasVisibleParagraphContent(cleanedLineBody))
                {
                    nonEmptyParagraphs.Add(pOpen + cleanPPr + cleanedLineBody + pClose);
                }
            }

            if (nonEmptyParagraphs.Count == 0)
            {
                return pOpen + cleanPPr + pClose;
            }

            return string.Concat(nonEmptyParagraphs);
        }

        public static string NormalizeWhitespaceAndMathInParagraphXml(string? pXml)
        {
            if (string.IsNullOrEmpty(pXml)) return string.Empty;

            var masked = MaskOpaqueContainers(pXml);
            var runs = ExtractRunsFromParagraph(masked.Masked);
            if (runs.Count == 0) return pXml!;

            var plainText = string.Concat(runs.Select(r => r.Text));
            if (DottedLineRegex.IsMatch(plainText))
            {
                return pXml!;
            }

            var pPrMatch = AnyPPrRegex.Match(masked.Masked);
            var contentStartIdx = pPrMatch.Success ? pPrMatch.Index + pPrMatch.Length : 0;

            var processedTexts = new string[runs.Count];
            var segStarts = new List<int> { 0 };
            var segmentContentStartIdx = contentStartIdx;
            var foundFirstTextInSegment = false;
            var prevEndedWithSpace = false;

            for (var i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                var text = run.Text;

                var baseIdx = i == 0 ? contentStartIdx : runs[i - 1].EndIndex;
                var betweenPrev = masked.Masked.Substring(baseIdx, Math.Max(0, run.StartIndex - baseIdx));
                var brMatches = BrTagRegex.Matches(betweenPrev);
                var hasBrBefore = brMatches.Count > 0;

                if (hasBrBefore)
                {
                    var lastBr = brMatches[brMatches.Count - 1];
                    segmentContentStartIdx = baseIdx + lastBr.Index + lastBr.Length;
                    if (i > 0)
                    {
                        segStarts.Add(i);
                    }
                    foundFirstTextInSegment = false;
                    prevEndedWithSpace = false;
                }

                var sliceStart = (hasBrBefore || i == 0) ? segmentContentStartIdx : runs[i - 1].EndIndex;
                var sliceSinceSegmentOrPrev = masked.Masked.Substring(sliceStart, Math.Max(0, run.StartIndex - sliceStart));
                var hasTabBefore = TabElementCheckRegex.IsMatch(sliceSinceSegmentOrPrev);
                if (hasTabBefore)
                {
                    prevEndedWithSpace = false;
                }

                if (!foundFirstTextInSegment)
                {
                    var contentBeforeRunInSeg = masked.Masked.Substring(segmentContentStartIdx, Math.Max(0, run.StartIndex - segmentContentStartIdx));
                    if (!TabElementCheckRegex.IsMatch(contentBeforeRunInSeg))
                    {
                        text = LeadingWsRegex.Replace(text, string.Empty);
                    }
                }
                else if (!hasTabBefore && prevEndedWithSpace)
                {
                    text = LeadingWsRegex.Replace(text, string.Empty);
                }

                text = MultiWsRegex.Replace(text, " ");
                text = TeacherUtils.NormalizeMathOperatorSpacing(text);

                if (text.Length > 0)
                {
                    foundFirstTextInSegment = true;
                    prevEndedWithSpace = TrailingWsRegex.IsMatch(text);
                }

                processedTexts[i] = text;
            }

            for (var s = 0; s < segStarts.Count; s++)
            {
                var segStart = segStarts[s];
                var segEnd = (s + 1 < segStarts.Count ? segStarts[s + 1] : runs.Count) - 1;
                for (var i = segEnd; i >= segStart; i--)
                {
                    var trimmed = TrailingWsRegex.Replace(processedTexts[i], string.Empty);
                    processedTexts[i] = trimmed;
                    if (trimmed.Length > 0)
                    {
                        break;
                    }
                }
            }

            var sb = new StringBuilder(masked.Masked.Length);
            var cursor = 0;
            for (var i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                var originalText = run.Text;
                var text = processedTexts[i];

                if (run.StartIndex > cursor)
                {
                    sb.Append(masked.Masked, cursor, run.StartIndex - cursor);
                }
                sb.Append(text != originalText ? FormatModifiedTextRunTag(run, text) : run.FullMatch);
                cursor = run.EndIndex;
            }

            if (cursor < masked.Masked.Length)
            {
                sb.Append(masked.Masked, cursor, masked.Masked.Length - cursor);
            }
            return UnmaskOpaqueContainers(sb.ToString(), masked.Blocks);
        }

        public static string NormalizeParagraphsInXml(string? xml)
        {
            if (string.IsNullOrEmpty(xml)) return string.Empty;

            var normalizedXml = ReplaceOuterBalancedElements(xml, "w:txbxContent", (_, el) =>
            {
                var innerNormalized = NormalizeParagraphsInXml(el.InnerXml);
                return el.OpenTag + innerNormalized + el.CloseTag;
            });

            normalizedXml = ForEachOuterParagraphSafely(normalizedXml, pXml =>
            {
                var splitXml = SplitSoftBreaksInParagraphXml(pXml);
                return ForEachOuterParagraphSafely(splitXml, subP =>
                    NormalizeWhitespaceAndMathInParagraphXml(NormalizeParagraphAlignmentLeftXml(subP)));
            });

            return normalizedXml;
        }

        public static string StandardizeRuns14ptInXml(string? xml)
        {
            if (string.IsNullOrEmpty(xml)) return string.Empty;
            var szNormalized = SzTagRegex.Replace(xml!, "<w:sz w:val=\"28\"/>");
            szNormalized = SzCsTagRegex.Replace(szNormalized, "<w:szCs w:val=\"28\"/>");
            return StandardizeRuns14ptRecursive(szNormalized);
        }

        public static string ClampDottedLinesTo95(string? xml)
        {
            if (string.IsNullOrEmpty(xml)) return string.Empty;
            var maxDotLine = new string('.', 95);
            return ClampDots96Regex.Replace(xml!, "$1" + maxDotLine + "$2");
        }

        private static string StandardizeRuns14ptRecursive(string xml)
        {
            return ReplaceOuterBalancedElements(xml, "w:r", (_, el) =>
            {
                var processedInner = !string.IsNullOrEmpty(el.InnerXml)
                    ? StandardizeRuns14ptRecursive(el.InnerXml)
                    : string.Empty;

                var selfClosingRPrMatch = SelfClosingRPrRegex.Match(processedInner);
                if (selfClosingRPrMatch.Success)
                {
                    var leadingWs = selfClosingRPrMatch.Groups[1].Value;
                    var attrs = selfClosingRPrMatch.Groups[2].Value.TrimEnd();
                    var rest = processedInner.Substring(selfClosingRPrMatch.Length);
                    return $"{el.OpenTag}{leadingWs}<w:rPr{attrs}>{Default14PtRPrChildren}</w:rPr>{rest}{el.CloseTag}";
                }

                var openRPrMatch = OpenRPrStartRegex.Match(processedInner);
                if (openRPrMatch.Success)
                {
                    var rPrEls = FindOuterBalancedElements(processedInner, "w:rPr");
                    var rPrEl = rPrEls.Count > 0 ? rPrEls[0] : null;
                    if (rPrEl != null && rPrEl.StartIndex == openRPrMatch.Groups[1].Value.Length)
                    {
                        var activeRPrInner = RPrChangeRegex.Replace(rPrEl.InnerXml, string.Empty);
                        var insertXml = new StringBuilder();
                        if (!RFontsCheckRegex.IsMatch(activeRPrInner))
                        {
                            insertXml.Append(Default14PtRFonts);
                        }
                        if (!SzCheckRegex.IsMatch(activeRPrInner))
                        {
                            insertXml.Append("<w:sz w:val=\"28\"/>");
                        }
                        if (!SzCsCheckRegex.IsMatch(activeRPrInner))
                        {
                            insertXml.Append("<w:szCs w:val=\"28\"/>");
                        }
                        if (insertXml.Length == 0)
                        {
                            return el.OpenTag + processedInner + el.CloseTag;
                        }

                        var beforeRPr = processedInner.Substring(0, rPrEl.StartIndex);
                        var afterRPr = processedInner.Substring(rPrEl.EndIndex);
                        return $"{el.OpenTag}{beforeRPr}{rPrEl.OpenTag}{insertXml}{rPrEl.InnerXml}{rPrEl.CloseTag}{afterRPr}{el.CloseTag}";
                    }
                }

                return $"{el.OpenTag}<w:rPr>{Default14PtRPrChildren}</w:rPr>{processedInner}{el.CloseTag}";
            });
        }

        private static List<List<string>> SplitSingleRunOnSoftBreaks(string runXml)
        {
            var masked = MaskOpaqueContainers(runXml);
            var rMatch = RunWrapperRegex.Match(masked.Masked);
            if (!rMatch.Success) return new List<List<string>> { new List<string> { runXml } };

            var rAttrs = rMatch.Groups[1].Value;
            var rInner = rMatch.Groups[2].Value;

            var rPrMatch = LeadingRPrRegex.Match(rInner);
            var rPr = rPrMatch.Success ? rPrMatch.Groups[1].Value : string.Empty;
            var rContent = rPrMatch.Success ? rInner.Substring(rPrMatch.Length) : rInner;

            var breakRanges = new List<(int Start, int End)>();
            foreach (Match m in BrTagRegex.Matches(rContent))
            {
                if (IsSoftBreakTag(m.Value))
                {
                    breakRanges.Add((m.Index, m.Index + m.Length));
                }
            }

            if (breakRanges.Count == 0)
            {
                return new List<List<string>> { new List<string> { runXml } };
            }

            var lines = new List<List<string>>();
            var cursor = 0;
            foreach (var br in breakRanges)
            {
                var seg = rContent.Substring(cursor, br.Start - cursor);
                lines.Add(!string.IsNullOrWhiteSpace(seg)
                    ? new List<string> { UnmaskOpaqueContainers($"<w:r{rAttrs}>{rPr}{seg}</w:r>", masked.Blocks) }
                    : new List<string>());
                cursor = br.End;
            }
            var tail = rContent.Substring(cursor);
            lines.Add(!string.IsNullOrWhiteSpace(tail)
                ? new List<string> { UnmaskOpaqueContainers($"<w:r{rAttrs}>{rPr}{tail}</w:r>", masked.Blocks) }
                : new List<string>());

            return lines;
        }

        private static List<List<string>> SplitBodyOnSoftBreaks(string xml)
        {
            if (string.IsNullOrEmpty(xml)) return new List<List<string>> { new List<string>() };

            var masked = MaskOpaqueContainers(xml);
            var lines = new List<List<string>> { new List<string>() };
            var stack = new List<(string TagName, int StartIndex)>();
            var cursor = 0;

            foreach (Match m in SplitBodyTokenRegex.Matches(masked.Masked))
            {
                var isClosing = m.Groups[1].Value == "/";
                var tagName = m.Groups[2].Value.ToLowerInvariant();
                var isSelfClosing = !isClosing && m.Groups[4].Value == "/";

                if (stack.Count == 0)
                {
                    if (isClosing) continue;

                    if (tagName == "w:br" && isSelfClosing)
                    {
                        if (m.Index > cursor)
                        {
                            var gap = masked.Masked.Substring(cursor, m.Index - cursor);
                            if (gap.Length > 0) lines[lines.Count - 1].Add(gap);
                        }
                        if (IsSoftBreakTag(m.Value))
                        {
                            lines.Add(new List<string>());
                        }
                        else
                        {
                            lines[lines.Count - 1].Add(m.Value);
                        }
                        cursor = m.Index + m.Length;
                        continue;
                    }

                    if (isSelfClosing) continue;

                    if (m.Index > cursor)
                    {
                        var gap = masked.Masked.Substring(cursor, m.Index - cursor);
                        if (gap.Length > 0) lines[lines.Count - 1].Add(gap);
                    }
                    stack.Add((tagName, m.Index));
                    cursor = m.Index;
                }
                else
                {
                    if (isSelfClosing) continue;

                    if (!isClosing)
                    {
                        stack.Add((tagName, m.Index));
                    }
                    else
                    {
                        var matchIdx = -1;
                        for (var i = stack.Count - 1; i >= 0; i--)
                        {
                            if (stack[i].TagName == tagName)
                            {
                                matchIdx = i;
                                break;
                            }
                        }
                        if (matchIdx != -1)
                        {
                            var opened = stack[matchIdx];
                            stack.RemoveRange(matchIdx, stack.Count - matchIdx);

                            if (stack.Count == 0)
                            {
                                var endIdx = m.Index + m.Length;
                                var token = masked.Masked.Substring(opened.StartIndex, endIdx - opened.StartIndex);
                                if (opened.TagName == "w:r")
                                {
                                    var runLines = SplitSingleRunOnSoftBreaks(token);
                                    lines[lines.Count - 1].AddRange(runLines[0]);
                                    for (var i = 1; i < runLines.Count; i++)
                                    {
                                        lines.Add(new List<string>(runLines[i]));
                                    }
                                }
                                else if (opened.TagName == "w:hyperlink" || opened.TagName == "w:ins")
                                {
                                    var wrapMatch = HyperlinkOrInsWrapperRegex.Match(token);
                                    if (wrapMatch.Success)
                                    {
                                        var origTagName = wrapMatch.Groups[1].Value;
                                        var wrapAttrs = wrapMatch.Groups[2].Value;
                                        var wrapInner = wrapMatch.Groups[3].Value;
                                        var innerLines = SplitBodyOnSoftBreaks(wrapInner);
                                        if (innerLines.Count == 1)
                                        {
                                            lines[lines.Count - 1].Add(token);
                                        }
                                        else
                                        {
                                            var firstContent = string.Concat(innerLines[0]);
                                            if (!string.IsNullOrWhiteSpace(firstContent))
                                            {
                                                lines[lines.Count - 1].Add($"<w:{origTagName}{wrapAttrs}>{firstContent}</w:{origTagName}>");
                                            }
                                            for (var i = 1; i < innerLines.Count; i++)
                                            {
                                                var partContent = string.Concat(innerLines[i]);
                                                lines.Add(!string.IsNullOrWhiteSpace(partContent)
                                                    ? new List<string> { $"<w:{origTagName}{wrapAttrs}>{partContent}</w:{origTagName}>" }
                                                    : new List<string>());
                                            }
                                        }
                                    }
                                    else
                                    {
                                        lines[lines.Count - 1].Add(token);
                                    }
                                }
                                else if (opened.TagName == "w:br")
                                {
                                    if (IsSoftBreakTag(token))
                                    {
                                        lines.Add(new List<string>());
                                    }
                                    else
                                    {
                                        lines[lines.Count - 1].Add(token);
                                    }
                                }
                                cursor = endIdx;
                            }
                        }
                    }
                }
            }

            if (cursor < masked.Masked.Length)
            {
                var tail = masked.Masked.Substring(cursor);
                if (tail.Length > 0)
                {
                    lines[lines.Count - 1].Add(tail);
                }
            }

            if (masked.Blocks.Count == 0) return lines;

            return lines
                .Select(chunks => chunks.Select(chunk => UnmaskOpaqueContainers(chunk, masked.Blocks)).ToList())
                .ToList();
        }

        private static string EnsureXmlSpacePreserveAttr(string? attrs)
        {
            var baseAttrs = attrs ?? string.Empty;
            if (XmlSpaceAttrNoLeadingWsRegex.IsMatch(baseAttrs))
            {
                return XmlSpaceAttrNoLeadingWsRegex.Replace(baseAttrs, "xml:space=\"preserve\"", 1);
            }
            return baseAttrs + " xml:space=\"preserve\"";
        }

        private static string FormatModifiedTextRunTag(OoxmlTextRun run, string newText)
        {
            if (newText.Length == 0)
            {
                var extraAttrs = XmlSpaceAttrRegex.Replace(run.Attrs, string.Empty);
                return $"<w:t{extraAttrs}></w:t>";
            }
            var newAttrs = EdgeWhitespaceRegex.IsMatch(newText)
                ? EnsureXmlSpacePreserveAttr(run.Attrs)
                : run.Attrs;
            return $"<w:t{newAttrs}>{EscapeXml(newText)}</w:t>";
        }

        private static string TrimLeadingWhitespaceInParagraphBody(string bodyXml)
        {
            if (string.IsNullOrEmpty(bodyXml)) return bodyXml ?? string.Empty;
            var runs = ExtractRunsFromParagraph(bodyXml);
            if (runs.Count == 0) return bodyXml;

            var plainText = string.Concat(runs.Select(r => r.Text));
            if (DottedLineRegex.IsMatch(plainText))
            {
                return bodyXml;
            }

            var sb = new StringBuilder(bodyXml.Length);
            var cursor = 0;

            foreach (var run in runs)
            {
                var sliceBeforeRun = bodyXml.Substring(0, run.StartIndex);
                if (TabElementCheckRegex.IsMatch(sliceBeforeRun))
                {
                    sb.Append(bodyXml, cursor, bodyXml.Length - cursor);
                    cursor = bodyXml.Length;
                    break;
                }

                var trimmed = LeadingWsRegex.Replace(run.Text, string.Empty);
                if (run.StartIndex > cursor)
                {
                    sb.Append(bodyXml, cursor, run.StartIndex - cursor);
                }

                if (trimmed.Length == 0)
                {
                    sb.Append(trimmed != run.Text ? FormatModifiedTextRunTag(run, string.Empty) : run.FullMatch);
                    cursor = run.EndIndex;
                    continue;
                }

                sb.Append(trimmed != run.Text ? FormatModifiedTextRunTag(run, trimmed) : run.FullMatch);
                cursor = run.EndIndex;
                sb.Append(bodyXml, cursor, bodyXml.Length - cursor);
                cursor = bodyXml.Length;
                break;
            }

            if (cursor < bodyXml.Length)
            {
                sb.Append(bodyXml, cursor, bodyXml.Length - cursor);
            }
            return sb.ToString();
        }

        private static string TrimTrailingWhitespaceInParagraphBody(string bodyXml)
        {
            if (string.IsNullOrEmpty(bodyXml)) return bodyXml ?? string.Empty;
            var runs = ExtractRunsFromParagraph(bodyXml);
            if (runs.Count == 0) return bodyXml;

            var plainText = string.Concat(runs.Select(r => r.Text));
            if (DottedLineRegex.IsMatch(plainText))
            {
                return bodyXml;
            }

            var replacements = new Dictionary<int, string>();
            for (var i = runs.Count - 1; i >= 0; i--)
            {
                var run = runs[i];
                var trimmed = TrailingWsRegex.Replace(run.Text, string.Empty);
                if (trimmed != run.Text)
                {
                    replacements[i] = FormatModifiedTextRunTag(run, trimmed);
                }
                if (trimmed.Length > 0)
                {
                    break;
                }
            }

            if (replacements.Count == 0) return bodyXml;

            var sb = new StringBuilder(bodyXml.Length);
            var cursor = 0;
            for (var i = 0; i < runs.Count; i++)
            {
                var run = runs[i];
                if (run.StartIndex > cursor)
                {
                    sb.Append(bodyXml, cursor, run.StartIndex - cursor);
                }
                sb.Append(replacements.TryGetValue(i, out var rep) ? rep : run.FullMatch);
                cursor = run.EndIndex;
            }
            if (cursor < bodyXml.Length)
            {
                sb.Append(bodyXml, cursor, bodyXml.Length - cursor);
            }
            return sb.ToString();
        }

        private static bool HasVisibleParagraphContent(string bodyXml)
        {
            if (string.IsNullOrEmpty(bodyXml)) return false;
            var runs = ExtractRunsFromParagraph(bodyXml);
            if (runs.Any(r => !string.IsNullOrWhiteSpace(r.Text))) return true;
            return VisibleNonTextElementRegex.IsMatch(bodyXml);
        }

        private static List<string> BuildPlaceholderKeyVariants(string rawKey)
        {
            var list = new List<string>();
            if (rawKey.IndexOf('[') >= 0 || rawKey.IndexOf(']') >= 0)
            {
                list.Add(rawKey);
                list.Add(rawKey.ToLowerInvariant());
                list.Add(rawKey.ToUpperInvariant());
            }
            else
            {
                var cleanKey = rawKey.Trim('{', '}');
                list.Add("{{" + cleanKey + "}}");
                list.Add("{" + cleanKey + "}");

                if (cleanKey == "ten_bai")
                {
                    list.AddRange(new[]
                    {
                        "[Tên bài/chủ đề]", "[Tên bài dạy]", "[Tên bài học]", "[Tên bài]",
                        "[tên bài/chủ đề]", "[tên bài dạy]", "[tên bài học]", "[tên bài]",
                        "[TÊN BÀI/CHỦ ĐỀ]", "[TÊN BÀI DẠY]", "[TÊN BÀI HỌC]", "[TÊN BÀI]",
                        "[Chủ đề]", "[chủ đề]", "[CHỦ ĐỀ]",
                        "[Tên chủ đề]", "[tên chủ đề]", "[TÊN CHỦ ĐỀ]",
                        "[Tên chủ điểm/chủ đề]", "[tên chủ điểm/chủ đề]", "[TÊN CHỦ ĐIỂM/CHỦ ĐỀ]",
                        "[Tên chủ điểm]", "[tên chủ điểm]", "[TÊN CHỦ ĐIỂM]",
                        "[Tên bài luyện tập]", "[tên bài luyện tập]", "[TÊN BÀI LUYỆN TẬP]",
                        "[Nội dung bài dạy]", "[nội dung bài dạy]", "[NỘI DUNG BÀI DẠY]"
                    });
                }
                else if (cleanKey == "mon")
                {
                    list.AddRange(new[] { "[Môn]", "[môn]", "[Môn học]", "[môn học]", "[MÔN]", "[MÔN HỌC]" });
                }
                else if (cleanKey == "lop")
                {
                    list.AddRange(new[] { "[Lớp]", "[lớp]", "[Khối]", "[khối]", "[LỚP]", "[KHỐI]" });
                }
                else if (cleanKey == "thoi_luong")
                {
                    list.AddRange(new[] { "[Thời lượng]", "[thời lượng]", "[THỜI LƯỢNG]" });
                }
                else if (cleanKey == "ngay_day")
                {
                    list.AddRange(new[] { "[Ngày dạy]", "[ngày dạy]", "[NGÀY DẠY]" });
                }
            }

            return list.Distinct(StringComparer.Ordinal).ToList();
        }

        private static bool TryMapTextSpanToRuns(
            List<OoxmlTextRun> runs,
            int foundIdx,
            int targetEnd,
            out int startRunIdx,
            out int startOffsetInRun,
            out int endRunIdx,
            out int endOffsetInRun)
        {
            startRunIdx = -1;
            startOffsetInRun = 0;
            endRunIdx = -1;
            endOffsetInRun = 0;

            var charCounter = 0;
            for (var i = 0; i < runs.Count; i++)
            {
                var runLen = runs[i].Text.Length;
                var runStartChar = charCounter;
                var runEndChar = charCounter + runLen;

                if (startRunIdx == -1 && foundIdx >= runStartChar && foundIdx < runEndChar)
                {
                    startRunIdx = i;
                    startOffsetInRun = foundIdx - runStartChar;
                }
                if (targetEnd > runStartChar && targetEnd <= runEndChar)
                {
                    endRunIdx = i;
                    endOffsetInRun = targetEnd - runStartChar;
                    break;
                }
                charCounter += runLen;
            }

            return startRunIdx != -1 && endRunIdx != -1;
        }

        private static bool TryMapTextSpanToRunsInclusiveEnd(
            List<OoxmlTextRun> runs,
            int startIdx,
            int endIdx,
            out int startRunIdx,
            out int startOffsetInRun,
            out int endRunIdx,
            out int endOffsetInRun)
        {
            startRunIdx = -1;
            startOffsetInRun = 0;
            endRunIdx = -1;
            endOffsetInRun = 0;

            var charCounter = 0;
            for (var i = 0; i < runs.Count; i++)
            {
                var runLen = runs[i].Text.Length;
                var runStartChar = charCounter;
                var runEndChar = charCounter + runLen;

                if (startRunIdx == -1 && startIdx >= runStartChar && startIdx <= runEndChar)
                {
                    startRunIdx = i;
                    startOffsetInRun = startIdx - runStartChar;
                }
                if (endIdx >= runStartChar && endIdx <= runEndChar)
                {
                    endRunIdx = i;
                    endOffsetInRun = endIdx - runStartChar;
                    break;
                }
                charCounter += runLen;
            }

            return startRunIdx != -1 && endRunIdx != -1;
        }

        private static string ReplaceSpanAcrossRuns(
            string modifiedXml,
            List<OoxmlTextRun> runs,
            int startRunIdx,
            int startOffsetInRun,
            int endRunIdx,
            int endOffsetInRun,
            string formattedVal)
        {
            if (startRunIdx == endRunIdx)
            {
                var r = runs[startRunIdx];
                var before = EscapeXml(r.Text.Substring(0, startOffsetInRun));
                var after = EscapeXml(r.Text.Substring(endOffsetInRun));
                var newTag = $"<w:t xml:space=\"preserve\">{before}{formattedVal}{after}</w:t>";
                return modifiedXml.Substring(0, r.StartIndex) + newTag + modifiedXml.Substring(r.EndIndex);
            }

            var lastRun = runs[endRunIdx];
            var afterEnd = EscapeXml(lastRun.Text.Substring(endOffsetInRun));
            var newLastTag = $"<w:t xml:space=\"preserve\">{afterEnd}</w:t>";
            modifiedXml = modifiedXml.Substring(0, lastRun.StartIndex) + newLastTag + modifiedXml.Substring(lastRun.EndIndex);

            for (var k = endRunIdx - 1; k > startRunIdx; k--)
            {
                var midRun = runs[k];
                modifiedXml = modifiedXml.Substring(0, midRun.StartIndex) + "<w:t></w:t>" + modifiedXml.Substring(midRun.EndIndex);
            }

            var firstRun = runs[startRunIdx];
            var beforeStart = EscapeXml(firstRun.Text.Substring(0, startOffsetInRun));
            var newFirstTag = $"<w:t xml:space=\"preserve\">{beforeStart}{formattedVal}</w:t>";
            return modifiedXml.Substring(0, firstRun.StartIndex) + newFirstTag + modifiedXml.Substring(firstRun.EndIndex);
        }
    }
}
