using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Word
{
    /// <summary>
    /// OpenXML-based Mail Merge engine supporting {{Field}}, «Field», &lt;&lt;Field&gt;&gt;, and Word MERGEFIELD
    /// across MainDocumentPart, HeaderParts, FooterParts, and TextBoxContent while preserving first-run formatting.
    /// </summary>
    public static partial class WordMailMergeEngine
    {
        private static readonly Regex TextTokenRegex = new Regex(
            @"\{\{\s*([^{}]+?)\s*\}\}|«([^»]+?)»|<<([^<>]+?)>>",
            RegexOptions.Compiled);

        private static readonly Regex MergeFieldInstrRegex = new Regex(
            @"^\s*MERGEFIELD\s+(?:""([^""]+)""|([^\s\\]+))",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private readonly struct CharLocation
        {
            public CharLocation(Run run, Text textElement, int localIndex)
            {
                Run = run;
                TextElement = textElement;
                LocalIndex = localIndex;
            }

            public Run Run { get; }
            public Text TextElement { get; }
            public int LocalIndex { get; }
        }

        /// <summary>
        /// Renders a single merged .docx document from a .docx template and a key/value record.
        /// </summary>
        public static byte[] RenderSingleRecordDocx(byte[] templateBytes, IDictionary<string, string> record)
        {
            if (templateBytes == null) throw new ArgumentNullException(nameof(templateBytes));
            var lookup = BuildCaseInsensitiveLookup(record);

            using var ms = new MemoryStream();
            ms.Write(templateBytes, 0, templateBytes.Length);
            ms.Position = 0;

            using (var doc = WordprocessingDocument.Open(ms, true))
            {
                var mainPart = doc.MainDocumentPart;
                if (mainPart != null)
                {
                    if (mainPart.Document != null)
                    {
                        ReplaceFieldsInRoot(mainPart.Document, lookup);
                        mainPart.Document.Save();
                    }

                    foreach (var headerPart in mainPart.HeaderParts)
                    {
                        if (headerPart.Header != null)
                        {
                            ReplaceFieldsInRoot(headerPart.Header, lookup);
                            headerPart.Header.Save();
                        }
                    }

                    foreach (var footerPart in mainPart.FooterParts)
                    {
                        if (footerPart.Footer != null)
                        {
                            ReplaceFieldsInRoot(footerPart.Footer, lookup);
                            footerPart.Footer.Save();
                        }
                    }
                }
            }

            return ms.ToArray();
        }

        /// <summary>
        /// Renders and combines multiple merged records into a single .docx document.
        /// </summary>
        public static byte[] RenderCombinedRecordsDocx(
            byte[] templateBytes,
            IReadOnlyList<IDictionary<string, string>> records,
            string separatorType = "sectionBreak")
        {
            if (templateBytes == null) throw new ArgumentNullException(nameof(templateBytes));
            if (records == null || records.Count == 0)
            {
                return (byte[])templateBytes.Clone();
            }

            if (records.Count == 1)
            {
                return RenderSingleRecordDocx(templateBytes, records[0]);
            }

            var mode = NormalizeSeparatorType(separatorType);
            var firstBytes = RenderSingleRecordDocx(templateBytes, records[0]);

            using var outMs = new MemoryStream();
            outMs.Write(firstBytes, 0, firstBytes.Length);
            outMs.Position = 0;

            using (var baseDoc = WordprocessingDocument.Open(outMs, true))
            {
                var baseBody = baseDoc.MainDocumentPart?.Document?.Body;
                if (baseBody != null)
                {
                    var trailingSectPr = baseBody.GetFirstChild<SectionProperties>();
                    var templateSectPr = trailingSectPr != null
                        ? (SectionProperties)trailingSectPr.CloneNode(true)
                        : null;

                    for (var i = 1; i < records.Count; i++)
                    {
                        InsertRecordSeparator(baseBody, trailingSectPr, templateSectPr, mode);

                        var nextBytes = RenderSingleRecordDocx(templateBytes, records[i]);
                        using var nextMs = new MemoryStream(nextBytes, writable: false);
                        using var nextDoc = WordprocessingDocument.Open(nextMs, false);
                        var nextBody = nextDoc.MainDocumentPart?.Document?.Body;
                        if (nextBody == null) continue;

                        foreach (var child in nextBody.ChildElements)
                        {
                            if (child is SectionProperties) continue;
                            var cloned = child.CloneNode(true);
                            if (trailingSectPr != null)
                            {
                                baseBody.InsertBefore(cloned, trailingSectPr);
                            }
                            else
                            {
                                baseBody.AppendChild(cloned);
                            }
                        }
                    }

                    baseDoc.MainDocumentPart!.Document!.Save();
                }
            }

            return outMs.ToArray();
        }

        private static void InsertRecordSeparator(
            Body baseBody,
            SectionProperties? trailingSectPr,
            SectionProperties? templateSectPr,
            string mode)
        {
            if (mode == "none")
            {
                return;
            }

            OpenXmlElement separatorNode;
            if (mode == "pagebreak")
            {
                separatorNode = new Paragraph(new Run(new Break { Type = BreakValues.Page }));
            }
            else
            {
                var sectPr = templateSectPr != null
                    ? (SectionProperties)templateSectPr.CloneNode(true)
                    : new SectionProperties();
                if (sectPr.GetFirstChild<SectionType>() == null)
                {
                    var pageSize = sectPr.GetFirstChild<PageSize>();
                    if (pageSize != null)
                    {
                        sectPr.InsertBefore(new SectionType { Val = SectionMarkValues.NextPage }, pageSize);
                    }
                    else
                    {
                        sectPr.AppendChild(new SectionType { Val = SectionMarkValues.NextPage });
                    }
                }
                separatorNode = new Paragraph(new ParagraphProperties(sectPr));
            }

            if (trailingSectPr != null)
            {
                baseBody.InsertBefore(separatorNode, trailingSectPr);
            }
            else
            {
                baseBody.AppendChild(separatorNode);
            }
        }

        private static string NormalizeSeparatorType(string? separatorType)
        {
            var raw = (separatorType ?? "sectionBreak").Trim().ToLowerInvariant();
            if (raw == "pagebreak" || raw == "page") return "pagebreak";
            if (raw == "none" || raw == "paragraph") return "none";
            return "sectionbreak";
        }

        private static Dictionary<string, string> BuildCaseInsensitiveLookup(IDictionary<string, string>? record)
        {
            var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            if (record == null) return dict;
            foreach (var kv in record)
            {
                if (!string.IsNullOrWhiteSpace(kv.Key))
                {
                    dict[kv.Key.Trim()] = kv.Value ?? string.Empty;
                }
            }
            return dict;
        }

        private static void ReplaceFieldsInRoot(OpenXmlElement root, Dictionary<string, string> lookup)
        {
            if (lookup.Count == 0) return;

            foreach (var paragraph in root.Descendants<Paragraph>())
            {
                ReplaceSimpleMergeFields(paragraph, lookup);
                ReplaceComplexMergeFields(paragraph, lookup);
                ReplaceTextTokensInParagraph(paragraph, lookup);
            }
        }

        private static void ReplaceSimpleMergeFields(Paragraph paragraph, Dictionary<string, string> lookup)
        {
            var simpleFields = new List<SimpleField>();
            foreach (var child in paragraph.ChildElements)
            {
                if (child is SimpleField sf)
                {
                    simpleFields.Add(sf);
                }
            }

            foreach (var sf in simpleFields)
            {
                var fieldName = ExtractMergeFieldName(sf.Instruction?.Value);
                if (fieldName == null || !lookup.TryGetValue(fieldName, out var value))
                {
                    continue;
                }

                RunProperties? firstRPr = null;
                foreach (var r in sf.Descendants<Run>())
                {
                    if (r.RunProperties != null)
                    {
                        firstRPr = (RunProperties)r.RunProperties.CloneNode(true);
                    }
                    break;
                }

                var replacementRun = CreateMergedRun(value, firstRPr);
                sf.InsertBeforeSelf(replacementRun);
                sf.Remove();
            }
        }

        private static void ReplaceComplexMergeFields(Paragraph paragraph, Dictionary<string, string> lookup)
        {
            var runs = new List<Run>();
            foreach (var child in paragraph.ChildElements)
            {
                if (child is Run r)
                {
                    runs.Add(r);
                }
            }

            var i = 0;
            while (i < runs.Count)
            {
                var beginRun = runs[i];
                if (!HasFieldCharType(beginRun, FieldCharValues.Begin))
                {
                    i++;
                    continue;
                }

                var depth = 1;
                var instrSb = new StringBuilder();
                var separateIdx = -1;
                var endIdx = -1;

                for (var j = i + 1; j < runs.Count; j++)
                {
                    var r = runs[j];
                    if (HasFieldCharType(r, FieldCharValues.Begin))
                    {
                        depth++;
                    }
                    else if (HasFieldCharType(r, FieldCharValues.Separate) && depth == 1 && separateIdx < 0)
                    {
                        separateIdx = j;
                    }
                    else if (HasFieldCharType(r, FieldCharValues.End))
                    {
                        depth--;
                        if (depth == 0)
                        {
                            endIdx = j;
                            break;
                        }
                    }
                    else if (depth == 1 && separateIdx < 0)
                    {
                        foreach (var ft in r.Elements<FieldCode>())
                        {
                            instrSb.Append(ft.Text);
                        }
                    }
                }

                if (endIdx < 0)
                {
                    i++;
                    continue;
                }

                var fieldName = ExtractMergeFieldName(instrSb.ToString());
                if (fieldName != null && lookup.TryGetValue(fieldName, out var value))
                {
                    RunProperties? firstRPr = null;
                    if (separateIdx >= 0)
                    {
                        for (var k = separateIdx + 1; k < endIdx; k++)
                        {
                            if (runs[k].RunProperties != null)
                            {
                                firstRPr = (RunProperties)runs[k].RunProperties!.CloneNode(true);
                                break;
                            }
                            if (runs[k].GetFirstChild<Text>() != null)
                            {
                                break;
                            }
                        }
                    }

                    if (firstRPr == null && beginRun.RunProperties != null)
                    {
                        firstRPr = (RunProperties)beginRun.RunProperties.CloneNode(true);
                    }

                    var replacementRun = CreateMergedRun(value, firstRPr);
                    beginRun.InsertBeforeSelf(replacementRun);
                    for (var k = i; k <= endIdx; k++)
                    {
                        runs[k].Remove();
                    }
                    i = endIdx + 1;
                    continue;
                }

                i = endIdx + 1;
            }
        }

        private static void ReplaceTextTokensInParagraph(Paragraph paragraph, Dictionary<string, string> lookup)
        {
            var segmentRuns = new List<Run>();
            foreach (var child in paragraph.ChildElements)
            {
                if (child is Run r && IsMergeableTextRun(r))
                {
                    segmentRuns.Add(r);
                }
                else if (segmentRuns.Count > 0)
                {
                    ReplaceTextTokensInRunSegment(segmentRuns, lookup);
                    segmentRuns.Clear();
                }
            }

            if (segmentRuns.Count > 0)
            {
                ReplaceTextTokensInRunSegment(segmentRuns, lookup);
            }
        }

        private static void ReplaceTextTokensInRunSegment(List<Run> runs, Dictionary<string, string> lookup)
        {
            var sb = new StringBuilder();
            var charMap = new List<CharLocation>();

            foreach (var run in runs)
            {
                foreach (var textEl in run.Elements<Text>())
                {
                    var val = textEl.Text ?? string.Empty;
                    for (var idx = 0; idx < val.Length; idx++)
                    {
                        sb.Append(val[idx]);
                        charMap.Add(new CharLocation(run, textEl, idx));
                    }
                }
            }

            if (sb.Length == 0) return;
            var fullText = sb.ToString();
            var matches = TextTokenRegex.Matches(fullText);
            if (matches.Count == 0) return;

            // Process right-to-left so earlier indices in charMap stay valid.
            for (var mIdx = matches.Count - 1; mIdx >= 0; mIdx--)
            {
                var match = matches[mIdx];
                var fieldName = (match.Groups[1].Success ? match.Groups[1].Value
                    : match.Groups[2].Success ? match.Groups[2].Value
                    : match.Groups[3].Value).Trim();

                if (!lookup.TryGetValue(fieldName, out var replacement))
                {
                    continue;
                }

                var startLoc = charMap[match.Index];
                var endLoc = charMap[match.Index + match.Length - 1];

                if (ReferenceEquals(startLoc.TextElement, endLoc.TextElement))
                {
                    var oldText = startLoc.TextElement.Text ?? string.Empty;
                    var prefix = oldText.Substring(0, startLoc.LocalIndex);
                    var suffix = oldText.Substring(endLoc.LocalIndex + 1);
                    ApplyTextWithBreaks(startLoc.Run, startLoc.TextElement, prefix, replacement, suffix);
                    continue;
                }

                // Multi-run split token: merge into first run of token, preserving first run's <w:rPr>.
                var firstText = startLoc.TextElement.Text ?? string.Empty;
                var firstPrefix = firstText.Substring(0, startLoc.LocalIndex);

                var lastText = endLoc.TextElement.Text ?? string.Empty;
                var lastSuffix = lastText.Substring(endLoc.LocalIndex + 1);

                var clearedElements = new HashSet<Text>();
                var touchedRuns = new List<Run>();
                for (var p = match.Index; p < match.Index + match.Length; p++)
                {
                    var loc = charMap[p];
                    if (!ReferenceEquals(loc.TextElement, startLoc.TextElement) &&
                        !ReferenceEquals(loc.TextElement, endLoc.TextElement) &&
                        clearedElements.Add(loc.TextElement))
                    {
                        loc.TextElement.Text = string.Empty;
                        if (!ReferenceEquals(loc.Run, startLoc.Run) && !touchedRuns.Contains(loc.Run))
                        {
                            touchedRuns.Add(loc.Run);
                        }
                    }
                }

                endLoc.TextElement.Text = lastSuffix;
                if (!string.IsNullOrEmpty(lastSuffix))
                {
                    EnsurePreserveSpace(endLoc.TextElement);
                }
                if (!ReferenceEquals(endLoc.Run, startLoc.Run) && !touchedRuns.Contains(endLoc.Run))
                {
                    touchedRuns.Add(endLoc.Run);
                }

                ApplyTextWithBreaks(startLoc.Run, startLoc.TextElement, firstPrefix, replacement, string.Empty);

                foreach (var tr in touchedRuns)
                {
                    RemoveRunIfEmpty(tr);
                }
            }
        }

        private static void ApplyTextWithBreaks(
            Run run,
            Text targetTextElement,
            string prefix,
            string value,
            string suffix)
        {
            var normalized = (value ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
            if (normalized.IndexOf('\n') < 0)
            {
                var combined = prefix + normalized + suffix;
                targetTextElement.Text = combined;
                EnsurePreserveSpace(targetTextElement);
                return;
            }

            var lines = normalized.Split('\n');
            targetTextElement.Text = prefix + lines[0];
            EnsurePreserveSpace(targetTextElement);

            OpenXmlElement cursor = targetTextElement;
            for (var i = 1; i < lines.Length; i++)
            {
                var br = new Break();
                cursor.InsertAfterSelf(br);
                var nextText = new Text(i == lines.Length - 1 ? lines[i] + suffix : lines[i]);
                EnsurePreserveSpace(nextText);
                br.InsertAfterSelf(nextText);
                cursor = nextText;
            }
        }

        private static Run CreateMergedRun(string value, RunProperties? rPr)
        {
            var run = new Run();
            if (rPr != null)
            {
                run.AppendChild((RunProperties)rPr.CloneNode(true));
            }

            var normalized = (value ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n');
            var lines = normalized.Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i > 0)
                {
                    run.AppendChild(new Break());
                }
                var t = new Text(lines[i]);
                EnsurePreserveSpace(t);
                run.AppendChild(t);
            }

            return run;
        }

        private static void EnsurePreserveSpace(Text t)
        {
            var val = t.Text ?? string.Empty;
            if (val.Length > 0 && (char.IsWhiteSpace(val[0]) || char.IsWhiteSpace(val[val.Length - 1])))
            {
                t.Space = SpaceProcessingModeValues.Preserve;
            }
        }

        private static bool IsMergeableTextRun(Run run)
        {
            var hasText = false;
            foreach (var child in run.ChildElements)
            {
                if (child is RunProperties) continue;
                if (child is Text)
                {
                    hasText = true;
                    continue;
                }
                return false;
            }
            return hasText;
        }

        private static void RemoveRunIfEmpty(Run run)
        {
            if (run.Parent == null) return;
            foreach (var child in run.ChildElements)
            {
                if (child is RunProperties) continue;
                if (child is Text t && string.IsNullOrEmpty(t.Text)) continue;
                return;
            }
            run.Remove();
        }

        private static bool HasFieldCharType(Run run, FieldCharValues expectedType)
        {
            foreach (var fc in run.Elements<FieldChar>())
            {
                if (fc.FieldCharType != null && fc.FieldCharType.Value == expectedType)
                {
                    return true;
                }
            }
            return false;
        }

        private static string? ExtractMergeFieldName(string? instruction)
        {
            if (string.IsNullOrWhiteSpace(instruction)) return null;
            var m = MergeFieldInstrRegex.Match(instruction!);
            if (!m.Success) return null;
            var name = m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value;
            return string.IsNullOrWhiteSpace(name) ? null : name.Trim();
        }
    }
}
