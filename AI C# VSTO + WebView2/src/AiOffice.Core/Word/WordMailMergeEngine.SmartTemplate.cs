using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using AiOffice.Core.Agent;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Word
{
    public static partial class WordMailMergeEngine
    {
        private static readonly Regex SmartTextTokens = new Regex(
            @"\{\{\s*(?<brace>[^{}\r\n]{1,120}?)\s*\}\}|«(?<guillemet>[^»\r\n]{1,120})»|<<(?<angle>[^<>\r\n]{1,120})>>|\[(?<bracket>[\p{L}\p{N}_ .\-]{1,120})\]",
            RegexOptions.Compiled);

        public static IReadOnlyList<SmartField> InspectSmartTemplate(byte[] template) => ProcessSmartTemplate(template, null).Fields;

        public static byte[] RenderSmartRecord(byte[] template, IReadOnlyDictionary<string, string> values) =>
            ProcessSmartTemplate(template, values).Bytes!;

        public static byte[] SmartTemplateFromFlatXml(string flatXml)
        {
            CheckSmartFlatXmlSize(flatXml);
            using var stream = new MemoryStream();
            using (WordprocessingDocument.FromFlatOpcString(flatXml, stream, true)) { }
            return stream.ToArray();
        }

        public static string SmartTemplateFlatRevision(string flatXml)
        {
            CheckSmartFlatXmlSize(flatXml);
            var xml = XDocument.Parse(flatXml, LoadOptions.PreserveWhitespace);
            XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            XNamespace word14 = "http://schemas.microsoft.com/office/word/2010/wordml";
            // Word assigns fresh save-session IDs on each capture of an unsaved template.
            xml.Descendants(word + "rsids").Remove();
            xml.Descendants(word + "lastRenderedPageBreak").Remove();
            xml.Descendants(word + "proofErr").Remove();
            xml.Descendants().Attributes().Where(attribute => attribute.Name.Namespace == word &&
                attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).Remove();
            var separators = xml.Descendants().Where(element =>
                (element.Name == word + "footnote" || element.Name == word + "endnote") &&
                (string?)element.Attribute(word + "type") is "separator" or "continuationSeparator");
            separators.SelectMany(element => element.Descendants(word + "p")).Attributes(word14 + "paraId").Remove();
            return AgentSelection.Fingerprint(xml.ToString(SaveOptions.DisableFormatting));
        }

        private static void CheckSmartFlatXmlSize(string flatXml)
        {
            if (flatXml.Length > 80 * 1024 * 1024) throw new InvalidDataException("Mẫu Word đang mở vượt giới hạn kích thước.");
        }

        private static (List<SmartField> Fields, byte[]? Bytes) ProcessSmartTemplate(byte[] template,
            IReadOnlyDictionary<string, string>? values)
        {
            using var stream = new MemoryStream(template.Length + 4096);
            stream.Write(template, 0, template.Length);
            stream.Position = 0;
            var fields = new Dictionary<string, SmartField>(StringComparer.OrdinalIgnoreCase);
            using (var document = WordprocessingDocument.Open(stream, values != null, new OpenSettings { AutoSave = false }))
            {
                var main = document.MainDocumentPart ?? throw new InvalidDataException("Mẫu Word thiếu nội dung chính.");
                if (document.DocumentType != WordprocessingDocumentType.Document)
                    throw new InvalidDataException("Dùng mẫu Word .docx.");
                var roots = new[] { (OpenXmlPartRootElement)main.Document }
                    .Concat(main.HeaderParts.Select(part => (OpenXmlPartRootElement)part.Header))
                    .Concat(main.FooterParts.Select(part => (OpenXmlPartRootElement)part.Footer));
                var updates = new List<(OpenXmlPartRootElement Root, SmartField Field, Action<string> Write)>();
                foreach (var root in roots)
                {
                    if (root == null) continue;
                    void Register(string kind, string name, Action<string>? writer, string? warning = null)
                    {
                        name = name.Trim();
                        if (name.Length == 0 || name.Length > 120) return;
                        var id = kind + ":" + name;
                        if (!fields.TryGetValue(id, out var field))
                        {
                            field = new SmartField { Id = id, Name = name, Kind = kind };
                            fields.Add(id, field);
                        }
                        field.Occurrences++;
                        if (writer == null) field.Warning = warning ?? "Trường có cấu trúc phức tạp.";
                        else if (values != null) updates.Add((root, field, writer));
                    }
                    FindSmartFields(root, Register);
                }
                foreach (var unsupported in new OpenXmlElement?[] { main.FootnotesPart?.Footnotes,
                    main.EndnotesPart?.Endnotes, main.WordprocessingCommentsPart?.Comments }.Where(item => item != null))
                {
                    foreach (var match in SmartTextTokens.Matches(unsupported!.InnerText).Cast<Match>().Take(20))
                    {
                        var token = new[] { "brace", "guillemet", "angle", "bracket" }.First(kind => match.Groups[kind].Success);
                        var name = match.Groups[token].Value.Trim();
                        var id = "unsupported:" + name;
                        if (!fields.ContainsKey(id)) fields.Add(id, new SmartField { Id = id,
                            Name = name, Kind = "unsupported", Occurrences = 1, Warning = "Trường trong chú thích hoặc nhận xét được giữ nguyên." });
                    }
                }
                if (values != null)
                {
                    var touched = new HashSet<OpenXmlPartRootElement>();
                    foreach (var item in updates)
                    {
                        if (item.Field.Warning != null || !values.TryGetValue(item.Field.Id, out var value)) continue;
                        item.Write(value);
                        touched.Add(item.Root);
                    }
                    foreach (var root in touched) root.Save();
                }
            }
            return (fields.Values.ToList(), values == null ? null : stream.ToArray());
        }

        private static void FindSmartFields(OpenXmlPartRootElement root, Action<string, string, Action<string>?, string?> register)
        {
            var reserved = new HashSet<OpenXmlElement>();
            foreach (var control in root.Descendants<SdtElement>())
            {
                reserved.Add(control);
                var props = control.Elements<SdtProperties>().FirstOrDefault();
                var name = props?.GetFirstChild<Tag>()?.Val?.Value ?? props?.GetFirstChild<SdtAlias>()?.Val?.Value;
                if (string.IsNullOrWhiteSpace(name)) continue;
                var content = control.ChildElements.FirstOrDefault(item => item.LocalName == "sdtContent");
                var children = content is SdtContentBlock && content.ChildElements.Count == 1 && content.FirstChild is Paragraph p
                    ? p.ChildElements.Where(item => !(item is ParagraphProperties)).ToArray() : content?.ChildElements.ToArray();
                var simple = content is SdtContentRun || content is SdtContentBlock && content.FirstChild is Paragraph;
                var guarded = props!.ChildElements.Any(item => item.LocalName is "lock" or "dataBinding" or "picture" or "checkbox" or
                    "comboBox" or "dropDownList" or "date" or "repeatingSection" or "repeatingSectionItem" or "group");
                var runs = children?.OfType<Run>().ToArray() ?? Array.Empty<Run>();
                if (!simple || guarded || children == null || runs.Length != children.Length || runs.Any(run => !IsMergeableTextRun(run)) ||
                    control.Ancestors<SdtElement>().Any())
                {
                    register("control", name!, null, "Content Control bị khóa, có liên kết dữ liệu hoặc chứa cấu trúc phức tạp.");
                    continue;
                }
                register("control", name!, value =>
                {
                    var parent = content!.FirstChild is Paragraph paragraph ? (OpenXmlCompositeElement)paragraph : (OpenXmlCompositeElement)content;
                    parent.Append(CreateMergedRun(value, runs.FirstOrDefault()?.RunProperties));
                    foreach (var run in runs) run.Remove();
                    props.ChildElements.FirstOrDefault(item => item.LocalName == "showingPlcHdr")?.Remove();
                }, null);
            }

            var ends = root.Descendants<BookmarkEnd>().Where(end => end.Id?.Value != null)
                .ToLookup(end => end.Id!.Value!, StringComparer.Ordinal);
            foreach (var start in root.Descendants<BookmarkStart>())
            {
                var name = start.Name?.Value;
                if (string.IsNullOrWhiteSpace(name) || name!.StartsWith("_", StringComparison.Ordinal)) continue;
                var matching = ends[start.Id?.Value ?? ""].Take(2).ToArray();
                var end = matching.Length == 1 ? matching[0] : null;
                var inside = start.ElementsAfter().TakeWhile(item => item != end).ToArray();
                if (end == null || !start.ElementsAfter().Contains(end) || start.Parent != end.Parent || !(start.Parent is Paragraph) ||
                    start.Ancestors<SdtElement>().Any() || inside.Any(item => !(item is Run run && IsMergeableTextRun(run))))
                {
                    register("bookmark", name, null, "Bookmark không khép kín trong một đoạn văn bản đơn giản.");
                    continue;
                }
                foreach (var item in inside) reserved.Add(item);
                register("bookmark", name, value =>
                {
                    var style = inside.OfType<Run>().FirstOrDefault()?.RunProperties ??
                        start.PreviousSibling<Run>()?.RunProperties ?? end.NextSibling<Run>()?.RunProperties;
                    start.InsertAfterSelf(CreateMergedRun(value, style));
                    foreach (var item in inside) item.Remove();
                }, null);
            }

            foreach (var paragraph in root.Descendants<Paragraph>())
            {
                if (paragraph.Ancestors().Any(reserved.Contains)) continue;
                var children = paragraph.ChildElements.ToArray();
                for (var i = 0; i < children.Length; i++)
                {
                    if (children[i] is SimpleField field)
                    {
                        var name = ExtractMergeFieldName(field.Instruction?.Value);
                        if (name != null)
                        {
                            if (field.ChildElements.Any(child => !(child is Run run && IsMergeableTextRun(run))))
                                register("merge", name, null, "MERGEFIELD có nội dung lồng hoặc định dạng phức tạp.");
                            else register("merge", name, value =>
                            {
                                field.InsertBeforeSelf(CreateMergedRun(value, field.Descendants<Run>().FirstOrDefault()?.RunProperties));
                                field.Remove();
                            }, null);
                        }
                    }
                    else if (children[i] is Run start && HasFieldCharType(start, FieldCharValues.Begin))
                        i = FindSmartComplexField(children, i, reserved, register);
                }

                var segment = new List<Run>();
                foreach (var child in children)
                {
                    if (child is ProofError) continue;
                    if (child is Run run && run.ChildElements.All(item => item is RunProperties or Text or LastRenderedPageBreak) &&
                        !reserved.Contains(run)) segment.Add(run);
                    else if (segment.Count > 0)
                    {
                        RegisterSmartText(segment, register);
                        segment.Clear();
                    }
                }
                RegisterSmartText(segment, register);
            }
        }

        private static int FindSmartComplexField(OpenXmlElement[] children, int start, HashSet<OpenXmlElement> reserved,
            Action<string, string, Action<string>?, string?> register)
        {
            var depth = 1;
            var nested = false;
            var separator = -1;
            var code = new StringBuilder();
            var end = start + 1;
            for (; end < children.Length; end++)
            {
                if (!(children[end] is Run run)) { nested = true; continue; }
                if (HasFieldCharType(run, FieldCharValues.Begin)) { depth++; nested = true; }
                if (HasFieldCharType(run, FieldCharValues.End) && --depth == 0) break;
                if (depth == 1 && HasFieldCharType(run, FieldCharValues.Separate)) separator = end;
                if (depth == 1 && separator < 0)
                    foreach (var item in run.Elements<FieldCode>()) code.Append(item.Text);
            }
            var range = children.Skip(start).Take(end - start + 1).ToArray();
            foreach (var item in range) reserved.Add(item);
            var name = ExtractMergeFieldName(code.ToString());
            if (name != null)
            {
                var valid = end < children.Length && !nested && range.OfType<Run>().Count() == range.Length &&
                    range.OfType<Run>().All(run => run.ChildElements.All(item => item is RunProperties or FieldCode or FieldChar or Text));
                if (!valid) register("merge", name, null, "MERGEFIELD có trường lồng, đối tượng nhúng hoặc thiếu dấu kết thúc.");
                else register("merge", name, value =>
                {
                    var style = separator >= 0 && separator + 1 < end ? (children[separator + 1] as Run)?.RunProperties : null;
                    range[0].InsertBeforeSelf(CreateMergedRun(value, style));
                    foreach (var item in range) item.Remove();
                }, null);
            }
            return Math.Min(end, children.Length - 1);
        }

        private static void RegisterSmartText(List<Run> runs, Action<string, string, Action<string>?, string?> register)
        {
            var text = new StringBuilder();
            var positions = new List<CharLocation>();
            foreach (var run in runs)
                foreach (var part in run.Elements<Text>())
                    for (var i = 0; i < part.Text.Length; i++)
                    {
                        text.Append(part.Text[i]);
                        positions.Add(new CharLocation(run, part, i));
                    }
            foreach (var match in SmartTextTokens.Matches(text.ToString()).Cast<Match>().Reverse())
            {
                var kind = new[] { "brace", "guillemet", "angle", "bracket" }.First(key => match.Groups[key].Success);
                var first = positions[match.Index];
                var last = positions[match.Index + match.Length - 1];
                var middle = positions.Skip(match.Index + 1).Take(match.Length - 2).Select(position => position.TextElement)
                    .Where(part => part != first.TextElement && part != last.TextElement).Distinct().ToArray();
                register(kind, match.Groups[kind].Value, value =>
                {
                    var prefix = first.TextElement.Text.Substring(0, first.LocalIndex);
                    var suffix = last.TextElement.Text.Substring(last.LocalIndex + 1);
                    if (first.TextElement != last.TextElement)
                    {
                        foreach (var part in middle) part.Text = "";
                        last.TextElement.Text = suffix;
                        EnsurePreserveSpace(last.TextElement);
                    }
                    ApplyTextWithBreaks(first.Run, first.TextElement, prefix, value,
                        first.TextElement == last.TextElement ? suffix : "");
                }, null);
            }
        }
    }
}
