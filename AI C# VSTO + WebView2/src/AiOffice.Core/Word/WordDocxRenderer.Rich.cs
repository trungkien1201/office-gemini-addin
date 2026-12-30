using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Word
{
    public sealed partial class SemanticDocxBlock
    {
        public int? Level { get; set; }
        public double? FontSizePt { get; set; }
        public double? SpaceBeforePt { get; set; }
        public double? SpaceAfterPt { get; set; }
        public double? FirstLinePt { get; set; }
        public List<WordInlineRun>? Runs { get; set; }
        public bool? Numbered { get; set; }
        public List<List<WordInlineRun>>? ListItems { get; set; }
        public bool? Borders { get; set; }
        public string? HeaderFill { get; set; }
        public List<int>? ColumnWidths { get; set; }
        public List<List<WordRichCell>>? Rows { get; set; }
    }

    public sealed class WordInlineRun
    {
        public string Text { get; set; } = "";
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public bool? Underline { get; set; }
        public string? LetterCase { get; set; }
        public double? FontSizePt { get; set; }
    }

    public sealed class WordRichCell
    {
        public string? Text { get; set; }
        public List<WordInlineRun>? Runs { get; set; }
        public string? Align { get; set; }
        public int ColSpan { get; set; } = 1;
        public int RowSpan { get; set; } = 1;
    }

    public static partial class WordDocxRenderer
    {
        private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");

        private static Paragraph BuildRichParagraph(SemanticDocxBlock block, string font, int size, int spacing, int? level)
        {
            if (level.HasValue && (level < 1 || level > 6))
                throw new ArgumentException("Cấp tiêu đề phải nằm trong khoảng 1–6.");
            var blockSize = HalfPoints(block.FontSizePt, level == 1 ? Math.Max(32, size) :
                level.HasValue ? Math.Max(26, size) : size);
            var align = RichAlignment(block.Alignment ?? block.Align, level.HasValue || block.Type == "list"
                ? JustificationValues.Left : JustificationValues.Both);
            var first = align == JustificationValues.Both && block.FirstLinePt == null ? FirstLineIndent :
                Twips(block.FirstLinePt, block.FirstLine ?? 0);
            var italic = block.Italics ?? Regex.IsMatch(block.Text ?? block.Content ?? "", @"^Căn\s+cứ\b", RegexOptions.IgnoreCase);
            var paragraph = CreateParagraph(align, first,
                Twips(block.SpaceBeforePt, level.HasValue ? 200 : 0), Twips(block.SpaceAfterPt, DefaultParaAfter),
                spacing, RichRuns(block.Runs, block.Text ?? block.Content, font, blockSize, block.Bold ?? level.HasValue, italic));
            if (level.HasValue) paragraph.ParagraphProperties!.OutlineLevel = new OutlineLevel { Val = level.Value - 1 };
            return paragraph;
        }

        private static IEnumerable<OpenXmlElement> RichRuns(List<WordInlineRun>? runs, string? text, string font,
            int fontSize, bool bold = false, bool italic = false)
        {
            if (runs == null || runs.Count == 0)
            {
                yield return BuildRun(text ?? "", font, fontSize, bold, italic, false);
                yield break;
            }
            foreach (var item in runs)
            {
                if (item == null) throw new ArgumentException("Đoạn chữ định dạng không hợp lệ.");
                var value = item.Text ?? "";
                if (item.LetterCase == "upper") value = value.ToUpper(Vietnamese);
                else if (item.LetterCase == "lower") value = value.ToLower(Vietnamese);
                yield return BuildRun(value, font, HalfPoints(item.FontSizePt, fontSize), item.Bold ?? bold,
                    item.Italic ?? italic, item.Underline == true);
            }
        }

        private static Run BuildRun(string text, string font, int size, bool bold, bool italic, bool underline)
        {
            var run = CreateRun("", font, size, bold, italic);
            run.GetFirstChild<Text>()?.Remove();
            if (underline) run.RunProperties!.Underline = new Underline { Val = UnderlineValues.Single };
            var lines = text.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                if (i != 0) run.Append(new Break());
                run.Append(new Text(lines[i]) { Space = SpaceProcessingModeValues.Preserve });
            }
            return run;
        }

        private static IEnumerable<Paragraph> BuildRichList(MainDocumentPart part, SemanticDocxBlock block,
            int id, string font, int size, int spacing)
        {
            var numbering = part.NumberingDefinitionsPart ?? part.AddNewPart<NumberingDefinitionsPart>();
            numbering.Numbering ??= new Numbering();
            var numbered = block.Numbered == true;
            var level = new Level(
                new StartNumberingValue { Val = 1 },
                new NumberingFormat { Val = numbered ? NumberFormatValues.Decimal : NumberFormatValues.Bullet },
                new LevelText { Val = numbered ? "%1." : "•" },
                new LevelJustification { Val = LevelJustificationValues.Left },
                new PreviousParagraphProperties(new Indentation { Left = "480", Hanging = "240" })) { LevelIndex = 0 };
            var definition = new AbstractNum(new MultiLevelType { Val = MultiLevelValues.SingleLevel }, level) { AbstractNumberId = id };
            var firstInstance = numbering.Numbering.GetFirstChild<NumberingInstance>();
            if (firstInstance == null) numbering.Numbering.Append(definition);
            else numbering.Numbering.InsertBefore(definition, firstInstance);
            numbering.Numbering.Append(new NumberingInstance(new AbstractNumId { Val = id }) { NumberID = id });

            var items = block.ListItems ?? block.Items?.Select(text => new List<WordInlineRun> { new WordInlineRun { Text = text } }).ToList();
            if (items == null || items.Count == 0) throw new ArgumentException("Danh sách Word thiếu mục.");
            foreach (var runs in items)
            {
                var paragraph = BuildRichParagraph(new SemanticDocxBlock { Type = "list", Runs = runs, FirstLinePt = 0,
                    SpaceAfterPt = block.SpaceAfterPt ?? 4, FontSizePt = block.FontSizePt }, font, size, spacing, null);
                paragraph.ParagraphProperties!.Indentation = new Indentation { Left = "480", Hanging = "240" };
                paragraph.ParagraphProperties.NumberingProperties =
                    new NumberingProperties(new NumberingLevelReference { Val = 0 }, new NumberingId { Val = id });
                yield return paragraph;
            }
        }

        private static Paragraph BuildHorizontalRule()
        {
            var paragraph = new Paragraph(new ParagraphProperties(
                new ParagraphBorders(new BottomBorder { Val = BorderValues.Single, Size = 4, Color = "606060", Space = 1 }),
                new SpacingBetweenLines { Before = "80", After = "80" }));
            return paragraph;
        }

        private static Table BuildRichTable(SemanticDocxBlock block, string font, int size, int spacing)
        {
            var rows = block.Rows;
            if (rows == null || rows.Count == 0 || rows.Count > 300 ||
                rows[0] == null || rows[0].Any(cell => cell == null || cell.ColSpan < 1 || cell.ColSpan > 24))
                throw new ArgumentException("Bảng Word cần có từ 1 đến 300 hàng hợp lệ.");
            var count = block.ColumnWidths?.Count ?? rows[0].Sum(cell => cell.ColSpan);
            if (count < 1 || count > 24 || block.ColumnWidths?.Any(width => width < 1 || width > 1000) == true)
                throw new ArgumentException("Bảng Word cần từ 1 đến 24 cột với độ rộng tương đối hợp lệ.");
            var weights = block.ColumnWidths ?? Enumerable.Repeat(1, count).ToList();
            var widths = weights.Select(w => PrintableWidth * w / weights.Sum()).ToArray();
            widths[count - 1] += PrintableWidth - widths.Sum();
            var header = block.HeaderFill?.Trim().TrimStart('#');
            if (header != null && !Regex.IsMatch(header, @"\A[0-9a-fA-F]{6}\z"))
                throw new ArgumentException("Màu nền tiêu đề phải là mã RGB 6 ký tự.");
            var border = block.Borders == true ? BorderValues.Single : BorderValues.None;
            var table = new Table(new TableProperties(
                new TableWidth { Type = TableWidthUnitValues.Pct, Width = "5000" },
                new TableBorders(new TopBorder { Val = border, Size = 4 }, new LeftBorder { Val = border, Size = 4 },
                    new BottomBorder { Val = border, Size = 4 }, new RightBorder { Val = border, Size = 4 },
                    new InsideHorizontalBorder { Val = border, Size = 4 }, new InsideVerticalBorder { Val = border, Size = 4 }),
                new TableLayout { Type = TableLayoutValues.Fixed }),
                new TableGrid(widths.Select(w => new GridColumn { Width = w.ToString(CultureInfo.InvariantCulture) })));
            var spans = new Dictionary<int, (int Width, int Until)>();
            for (var r = 0; r < rows.Count; r++)
            {
                var row = new TableRow(new TableRowProperties(new CantSplit()));
                if (r == 0 && header != null) row.TableRowProperties!.Append(new TableHeader());
                var source = rows[r] ?? throw new ArgumentException("Hàng bảng Word không hợp lệ.");
                var index = 0;
                for (var col = 0; col < count;)
                {
                    var inherited = spans.TryGetValue(col, out var span) && span.Until >= r;
                    var cell = inherited ? null : index < source.Count ? source[index++] : throw new ArgumentException("Hàng bảng thiếu ô.");
                    var width = inherited ? span.Width : cell?.ColSpan ?? 0;
                    var height = cell?.RowSpan ?? 1;
                    if (width < 1 || width > count - col || height < 1 || height > rows.Count - r ||
                        (!inherited && spans.Any(other => other.Key > col && other.Key < col + width && other.Value.Until >= r)))
                        throw new ArgumentException("Ô gộp nằm ngoài hoặc chồng lên lưới bảng Word.");
                    var props = new TableCellProperties(new TableCellWidth
                        { Type = TableWidthUnitValues.Dxa, Width = widths.Skip(col).Take(width).Sum().ToString(CultureInfo.InvariantCulture) });
                    if (width > 1) props.Append(new GridSpan { Val = width });
                    if (inherited) props.Append(new VerticalMerge { Val = MergedCellValues.Continue });
                    else if (height > 1)
                    {
                        props.Append(new VerticalMerge { Val = MergedCellValues.Restart });
                        spans[col] = (width, r + height - 1);
                    }
                    if (r == 0 && header != null) props.Append(new Shading { Val = ShadingPatternValues.Clear, Fill = header.ToUpperInvariant() });
                    row.Append(new TableCell(props, CreateParagraph(RichAlignment(cell?.Align, JustificationValues.Left),
                        0, 40, 60, spacing, RichRuns(cell?.Runs, cell?.Text, font, size, r == 0 && header != null))));
                    col += width;
                }
                if (index != source.Count) throw new ArgumentException("Hàng bảng có thừa ô.");
                table.Append(row);
            }
            return table;
        }

        private static JustificationValues RichAlignment(string? value, JustificationValues fallback) => value?.Trim().ToLowerInvariant() switch
        {
            "left" => JustificationValues.Left,
            "right" => JustificationValues.Right,
            "center" => JustificationValues.Center,
            "justify" or "both" => JustificationValues.Both,
            _ => fallback
        };

        private static int HalfPoints(double? value, int fallback) => value.HasValue ? (int)Math.Round(Math.Max(6, Math.Min(72, value.Value)) * 2) : fallback;
        private static int Twips(double? value, int fallback) => value.HasValue ? (int)Math.Round(Math.Max(0, Math.Min(144, value.Value)) * 20) : fallback;
    }
}
