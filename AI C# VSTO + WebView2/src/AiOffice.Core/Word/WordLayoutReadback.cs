using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Xml.Linq;
using DocumentFormat.OpenXml.Packaging;

namespace AiOffice.Core.Word
{
    public sealed class WordLayoutReadback
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
        private static readonly XNamespace Package = "http://schemas.microsoft.com/office/2006/xmlPackage";

        public int Paragraphs { get; private set; }
        public int[] HeadingLevels { get; private set; } = Array.Empty<int>();
        public int[] TableColumns { get; private set; } = Array.Empty<int>();
        public int BorderlessTables { get; private set; }
        public int MergedCells { get; private set; }
        public int Centered { get; private set; }
        public int Justified { get; private set; }
        public int SpacedParagraphs { get; private set; }
        public int BoldRuns { get; private set; }
        public int ItalicRuns { get; private set; }
        public int UnderlinedRuns { get; private set; }
        public int[] FontSizesHalfPt { get; private set; } = Array.Empty<int>();
        public int ListItems { get; private set; }
        public int[] BeforeTwips { get; private set; } = Array.Empty<int>();
        public int[] AfterTwips { get; private set; } = Array.Empty<int>();
        [System.Text.Json.Serialization.JsonIgnore]
        public string Text { get; private set; } = "";

        public static WordLayoutReadback ReadDocx(byte[] bytes)
        {
            using var stream = new MemoryStream(bytes, writable: false);
            using var document = WordprocessingDocument.Open(stream, false);
            using var xml = document.MainDocumentPart!.GetStream();
            return Read(XDocument.Load(xml).Root!);
        }

        public static WordLayoutReadback ReadWordXml(string xml, bool inExistingCell = false)
        {
            var document = XDocument.Parse(xml);
            var body = document.Descendants(Package + "part")
                .FirstOrDefault(part => (string?)part.Attribute(Package + "name") == "/word/document.xml")
                ?.Descendants(W + "body").FirstOrDefault() ?? document.Descendants(W + "body").FirstOrDefault();
            if (body == null) throw new InvalidOperationException("Word không trả về cấu trúc XML của vùng chèn.");
            body.Descendants().Where(element => element.Name == W + "del" || element.Name == W + "moveFrom").Remove();
            if (inExistingCell)
            {
                var outer = body.Descendants(W + "tbl").FirstOrDefault();
                if (outer != null)
                    outer.ReplaceWith(outer.Elements(W + "tr").SelectMany(row => row.Elements(W + "tc"))
                        .SelectMany(cell => cell.Elements().Where(element => element.Name != W + "tcPr")).ToArray());
            }
            return Read(body);
        }

        private static WordLayoutReadback Read(XElement root)
        {
            var paragraphs = root.Descendants(W + "p").Select(p => p.Element(W + "pPr")).ToArray();
            var tables = root.Descendants(W + "tbl").ToArray();
            var runs = root.Descendants(W + "r").Where(run => run.Element(W + "t") != null)
                .Select(run => run.Element(W + "rPr")).ToArray();
            bool Enabled(XElement? element) => element != null && (string?)element.Attribute(W + "val") is not ("0" or "false" or "off" or "none");
            return new WordLayoutReadback
            {
                Paragraphs = paragraphs.Length,
                Text = Regex.Replace(string.Concat(root.Descendants(W + "t").Select(text => text.Value)), @"\s+", " ").Trim(),
                HeadingLevels = paragraphs.Select(p => (int?)p?.Element(W + "outlineLvl")?.Attribute(W + "val"))
                    .Where(level => level.HasValue && level >= 0 && level < 9).Select(level => level!.Value + 1).Distinct().OrderBy(x => x).ToArray(),
                TableColumns = tables.Select(table => table.Element(W + "tblGrid")?.Elements(W + "gridCol").Count() ?? 0).ToArray(),
                BorderlessTables = tables.Count(table => table.Element(W + "tblPr")?.Element(W + "tblBorders") is XElement borders &&
                    borders.HasElements && borders.Elements().All(edge => (string?)edge.Attribute(W + "val") is "nil" or "none")),
                MergedCells = root.Descendants(W + "gridSpan").Count(span => (int?)span.Attribute(W + "val") > 1) +
                    root.Descendants(W + "vMerge").Count(span => (string?)span.Attribute(W + "val") == "restart"),
                Centered = paragraphs.Count(p => (string?)p?.Element(W + "jc")?.Attribute(W + "val") == "center"),
                Justified = paragraphs.Count(p => (string?)p?.Element(W + "jc")?.Attribute(W + "val") == "both"),
                SpacedParagraphs = paragraphs.Count(p => ((int?)p?.Element(W + "spacing")?.Attribute(W + "after") ?? 0) > 0 ||
                    ((int?)p?.Element(W + "spacing")?.Attribute(W + "before") ?? 0) > 0),
                BeforeTwips = paragraphs.Select(p => (int?)p?.Element(W + "spacing")?.Attribute(W + "before") ?? 0).ToArray(),
                AfterTwips = paragraphs.Select(p => (int?)p?.Element(W + "spacing")?.Attribute(W + "after") ?? 0).ToArray(),
                BoldRuns = runs.Count(run => Enabled(run?.Element(W + "b"))),
                ItalicRuns = runs.Count(run => Enabled(run?.Element(W + "i"))),
                UnderlinedRuns = runs.Count(run => Enabled(run?.Element(W + "u"))),
                FontSizesHalfPt = runs.Select(run => (int?)run?.Element(W + "sz")?.Attribute(W + "val"))
                    .Where(n => n.HasValue).Select(n => n!.Value).Distinct().OrderBy(x => x).ToArray(),
                ListItems = paragraphs.Count(p => p?.Element(W + "numPr")?.Element(W + "numId") is XElement list &&
                    ((int?)list.Attribute(W + "val") ?? 0) != 0)
            };
        }

        public List<string> DifferencesFrom(WordLayoutReadback expected, bool sharesExistingParagraph = false, int? effectiveSizeHalfPoints = null)
        {
            var warnings = new List<string>();
            if (expected.Text.Length > 0 && Text.IndexOf(expected.Text, StringComparison.Ordinal) < 0)
                warnings.Add("Văn bản đọc lại chưa khớp nội dung đã chèn.");
            if (expected.HeadingLevels.Except(HeadingLevels).Any()) warnings.Add("Thiếu cấp tiêu đề.");
            if (!expected.TableColumns.SequenceEqual(TableColumns) || BorderlessTables < expected.BorderlessTables || MergedCells < expected.MergedCells)
                warnings.Add("Số cột, ô gộp hoặc bảng không viền chưa khớp.");
            if (!sharesExistingParagraph && (Centered < expected.Centered || Justified < expected.Justified))
                warnings.Add("Căn lề chưa khớp.");
            if (!sharesExistingParagraph && expected.SpacedParagraphs > 0 && SpacedParagraphs == 0)
                warnings.Add("Mất khoảng cách trước/sau đoạn.");
            if (BoldRuns == 0 && expected.BoldRuns > 0 || ItalicRuns == 0 && expected.ItalicRuns > 0 ||
                UnderlinedRuns == 0 && expected.UnderlinedRuns > 0 ||
                expected.FontSizesHalfPt.Except(FontSizesHalfPt).Any(size => size != effectiveSizeHalfPoints))
                warnings.Add("Thiếu nhấn chữ hoặc một cấp cỡ chữ.");
            if (ListItems < expected.ListItems) warnings.Add("Thiếu danh sách Word.");
            return warnings;
        }

        public bool CanRestoreDroppedSpacing(WordLayoutReadback expected) => expected.SpacedParagraphs > 0 &&
            SpacedParagraphs == 0 && Paragraphs == expected.Paragraphs &&
            TableColumns.SequenceEqual(expected.TableColumns) && ListItems == expected.ListItems;
    }
}
