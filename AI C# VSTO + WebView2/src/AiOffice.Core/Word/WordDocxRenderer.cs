using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Word
{
    public sealed class DocxRenderOptions
    {
        [JsonPropertyName("fontName")]
        public string? FontName { get; set; }

        [JsonPropertyName("fontSize")]
        public double? FontSize { get; set; }

        [JsonPropertyName("fontSizePt")]
        public double? FontSizePt { get; set; }

        [JsonPropertyName("lineSpacing")]
        public int? LineSpacing { get; set; }
    }

    public sealed class DocxFormFieldItem
    {
        [JsonPropertyName("label")]
        public string? Label { get; set; }

        [JsonPropertyName("name")]
        public string? Name { get; set; }

        [JsonPropertyName("text")]
        public string? Text { get; set; }

        [JsonPropertyName("value")]
        public string? Value { get; set; }

        [JsonPropertyName("bold")]
        public bool? Bold { get; set; }

        [JsonPropertyName("hasDots")]
        public bool? HasDots { get; set; }
    }

    public sealed partial class SemanticDocxBlock
    {
        [JsonPropertyName("type")]
        public string Type { get; set; } = "body_paragraph";

        [JsonPropertyName("agency")]
        public JsonElement? Agency { get; set; }

        [JsonPropertyName("organization")]
        public JsonElement? Organization { get; set; }

        [JsonPropertyName("documentNumber")]
        public string? DocumentNumber { get; set; }

        [JsonPropertyName("quocHieu")]
        public string? QuocHieu { get; set; }

        [JsonPropertyName("tieuNgu")]
        public string? TieuNgu { get; set; }

        [JsonPropertyName("separator")]
        public string? Separator { get; set; }

        [JsonPropertyName("forceTwoColumns")]
        public bool? ForceTwoColumns { get; set; }

        [JsonPropertyName("text")]
        public string? Text { get; set; }

        [JsonPropertyName("content")]
        public string? Content { get; set; }

        [JsonPropertyName("label")]
        public string? Label { get; set; }

        [JsonPropertyName("value")]
        public string? Value { get; set; }

        [JsonPropertyName("header")]
        public string? Header { get; set; }

        [JsonPropertyName("items")]
        public List<string>? Items { get; set; }

        [JsonPropertyName("fields")]
        public List<DocxFormFieldItem>? Fields { get; set; }

        [JsonPropertyName("extraLines")]
        public int? ExtraLines { get; set; }

        [JsonPropertyName("blankLines")]
        public int? BlankLines { get; set; }

        [JsonPropertyName("bold")]
        public bool? Bold { get; set; }

        [JsonPropertyName("hasDots")]
        public bool? HasDots { get; set; }

        [JsonPropertyName("boldLabel")]
        public bool? BoldLabel { get; set; }

        [JsonPropertyName("boldLabels")]
        public bool? BoldLabels { get; set; }

        [JsonPropertyName("boldItems")]
        public bool? BoldItems { get; set; }

        [JsonPropertyName("italics")]
        public bool? Italics { get; set; }

        [JsonPropertyName("alignment")]
        public string? Alignment { get; set; }

        [JsonPropertyName("align")]
        public string? Align { get; set; }

        [JsonPropertyName("indent")]
        public JsonElement? Indent { get; set; }

        [JsonPropertyName("firstLine")]
        public int? FirstLine { get; set; }

        [JsonPropertyName("noiNhan")]
        public List<string>? NoiNhan { get; set; }

        [JsonPropertyName("noiNhanHeader")]
        public string? NoiNhanHeader { get; set; }

        [JsonPropertyName("leftTitle")]
        public string? LeftTitle { get; set; }

        [JsonPropertyName("leftNote")]
        public string? LeftNote { get; set; }

        [JsonPropertyName("leftName")]
        public string? LeftName { get; set; }

        [JsonPropertyName("signerTitle")]
        public string? SignerTitle { get; set; }

        [JsonPropertyName("signerNote")]
        public string? SignerNote { get; set; }

        [JsonPropertyName("signerName")]
        public string? SignerName { get; set; }
    }

    /// <summary>
    /// Native OpenXML (.docx) renderer compliant with Vietnamese Decree 30/2020/ND-CP A4 standards.
    /// Exact C# port of src/wordDocxRenderer.js using DocumentFormat.OpenXml.
    /// </summary>
    public static partial class WordDocxRenderer
    {
        public const uint A4PageWidth = 11906;
        public const uint A4PageHeight = 16838;
        public const int MarginTop = 1134;      // 20mm
        public const int MarginBottom = 1134;   // 20mm
        public const uint MarginLeft = 1701;    // 30mm
        public const uint MarginRight = 1134;   // 20mm
        public const int PrintableWidth = 9070;
        public const int FirstLineIndent = 720; // 1.27cm
        public const string DefaultFont = "Times New Roman";
        public const int DefaultFontSizeHalfPts = 26; // 13pt
        public const int DefaultLineSpacing = 288;    // 1.2x
        public const int DefaultParaAfter = 120;      // 6pt

        private static readonly Regex InlineRunRegex = new Regex(@"(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*)", RegexOptions.Compiled);
        private static readonly Regex DotRunsRegex = new Regex(@"(?:\.{3,}|_{3,}|\t+)", RegexOptions.Compiled);
        private static readonly Regex CleanDotsRegex = new Regex(@"(?:\.{3,}|_{3,}|…+)", RegexOptions.Compiled);

        public static byte[] RenderDocxBytes(IReadOnlyList<SemanticDocxBlock>? blocks, DocxRenderOptions? options = null,
            bool includePageSetup = true, bool strictBlocks = false)
        {
            var fontName = ResolveFontName(options);
            var fontSizeHalfPts = ResolveBaseFontSize(options);
            var lineSpacing = options?.LineSpacing is int ls && ls > 0 ? ls : DefaultLineSpacing;

            using var stream = new MemoryStream();
            using (var wordDoc = WordprocessingDocument.Create(stream, WordprocessingDocumentType.Document, true))
            {
                var mainPart = wordDoc.AddMainDocumentPart();
                mainPart.Document = new Document();
                var body = new Body();

                var stylePart = mainPart.AddNewPart<StyleDefinitionsPart>();
                stylePart.Styles = BuildDefaultStyles(fontName, fontSizeHalfPts, lineSpacing);
                var listId = 0;

                var safeBlocks = blocks ?? Array.Empty<SemanticDocxBlock>();
                foreach (var block in safeBlocks)
                {
                    if (block == null) continue;
                    var normalizedType = (block.Type ?? string.Empty)
                        .Replace("-", string.Empty)
                        .Replace("_", string.Empty)
                        .Replace(" ", string.Empty)
                        .ToLowerInvariant();

                    switch (normalizedType)
                    {
                        case "heading":
                        case "paragraph":
                            body.Append(BuildRichParagraph(block, fontName, fontSizeHalfPts, lineSpacing,
                                normalizedType == "heading" ? block.Level ?? 1 : (int?)null));
                            break;
                        case "list":
                            foreach (var item in BuildRichList(mainPart, block, ++listId, fontName, fontSizeHalfPts, lineSpacing))
                                body.Append(item);
                            break;
                        case "table":
                            body.Append(BuildRichTable(block, fontName, fontSizeHalfPts, lineSpacing));
                            break;
                        case "rule":
                            body.Append(BuildHorizontalRule());
                            break;
                        case "headertable":
                        case "header":
                        case "quochieu":
                            body.Append(BuildHeaderTable(block, fontName, fontSizeHalfPts));
                            break;
                        case "dateline":
                        case "date":
                        case "diadanh":
                            body.Append(BuildDateLine(block, fontName, fontSizeHalfPts));
                            break;
                        case "title":
                        case "documenttitle":
                            body.Append(BuildTitle(block, fontName, fontSizeHalfPts));
                            break;
                        case "subtitle":
                        case "trichyeu":
                            body.Append(BuildSubtitle(block, fontName, fontSizeHalfPts));
                            break;
                        case "recipientlist":
                        case "kinhgui":
                            foreach (var el in BuildRecipientList(block, fontName, fontSizeHalfPts, lineSpacing))
                                body.Append(el);
                            break;
                        case "formfield":
                        case "field":
                        case "fillline":
                            foreach (var el in BuildFormField(block, fontName, fontSizeHalfPts, lineSpacing))
                                body.Append(el);
                            break;
                        case "signaturetable":
                        case "signature":
                        case "chuky":
                            body.Append(CreateParagraph(JustificationValues.Left, 0, 120, 40, lineSpacing, new[] { CreateRun(string.Empty, fontName, fontSizeHalfPts) }));
                            body.Append(BuildSignatureTable(block, fontName, fontSizeHalfPts));
                            break;
                        default:
                            if (strictBlocks && normalizedType != "bodyparagraph")
                                throw new ArgumentException("Loại block Word không hỗ trợ: " + block.Type);
                            foreach (var el in BuildBodyParagraph(block, fontName, fontSizeHalfPts, lineSpacing))
                                body.Append(el);
                            break;
                    }
                }

                if (!body.HasChildren)
                {
                    body.Append(CreateParagraph(JustificationValues.Left, 0, 0, DefaultParaAfter, lineSpacing, new[] { CreateRun(string.Empty, fontName, fontSizeHalfPts) }));
                }

                if (includePageSetup) body.Append(new SectionProperties(
                    new PageSize { Width = A4PageWidth, Height = A4PageHeight },
                    new PageMargin
                    {
                        Top = MarginTop,
                        Bottom = MarginBottom,
                        Left = MarginLeft,
                        Right = MarginRight
                    }));

                mainPart.Document.Append(body);
                mainPart.Document.Save();
            }

            return stream.ToArray();
        }

        public static string RenderDocxBase64(IReadOnlyList<SemanticDocxBlock>? blocks, DocxRenderOptions? options = null)
        {
            var bytes = RenderDocxBytes(blocks, options);
            return Convert.ToBase64String(bytes);
        }

        public static List<SemanticDocxBlock> ParseTextToSemanticBlocks(string? rawText)
        {
            var blocks = new List<SemanticDocxBlock>();
            if (string.IsNullOrWhiteSpace(rawText)) return blocks;

            var lines = new List<string>();
            foreach (var rawLine in rawText!.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None))
            {
                var trimmed = rawLine.Trim();
                if (trimmed.Length > 0) lines.Add(trimmed);
            }

            var i = 0;
            var quocHieuIdx = -1;
            var tieuNguIdx = -1;
            var scanLimit = Math.Min(10, lines.Count);
            for (var j = 0; j < scanLimit; j++)
            {
                if (Regex.IsMatch(lines[j], @"CỘNG\s+HÒA\s+XÃ\s+HỘI\s+CHỦ\s+NGHĨA\s+VIỆT\s+NAM", RegexOptions.IgnoreCase))
                    quocHieuIdx = j;
                if (Regex.IsMatch(lines[j], @"Độc\s+lập\s+[–\-—]\s*Tự\s+do\s+[–\-—]\s*Hạnh\s+phúc", RegexOptions.IgnoreCase))
                    tieuNguIdx = j;
            }

            if (quocHieuIdx != -1 && tieuNguIdx != -1)
            {
                var leftLines = new List<string>();
                for (var k = 0; k < quocHieuIdx; k++)
                {
                    if (!Regex.IsMatch(lines[k], @"^[\-\–\—\s]*o\s*0\s*o[\-\–\—\s]*$", RegexOptions.IgnoreCase))
                    {
                        leftLines.Add(lines[k]);
                    }
                }

                JsonElement? agencyEl = leftLines.Count > 0
                    ? JsonDocument.Parse(JsonSerializer.Serialize(leftLines)).RootElement.Clone()
                    : (JsonElement?)null;

                blocks.Add(new SemanticDocxBlock
                {
                    Type = "header_table",
                    Agency = agencyEl,
                    QuocHieu = lines[quocHieuIdx],
                    TieuNgu = lines[tieuNguIdx]
                });
                i = Math.Max(quocHieuIdx, tieuNguIdx) + 1;
            }

            while (i < lines.Count)
            {
                var line = lines[i];

                if (Regex.IsMatch(line, @"^[\-\–\—\s]*o\s*0\s*o[\-\–\—\s]*$", RegexOptions.IgnoreCase) ||
                    Regex.IsMatch(line, @"^[\-\–\—_=]{5,}$"))
                {
                    i++;
                    continue;
                }

                if (Regex.IsMatch(line, @"^[A-ZÀ-Ỹa-zà-ỹ\s\.-]+,\s*ngày\s+.*tháng\s+.*năm", RegexOptions.IgnoreCase))
                {
                    blocks.Add(new SemanticDocxBlock { Type = "date_line", Text = line });
                    i++;
                    continue;
                }

                if (Regex.IsMatch(line, @"^(ĐƠN\s+[A-ZÀ-Ỹ\s]+|TỜ\s+TRÌNH|QUYẾT\s+ĐỊNH|BÁO\s+CÁO|BIÊN\s+BẢN|GIẤY\s+[A-ZÀ-Ỹ\s]+|THÔNG\s+BÁO|BẢN\s+CAM\s+KẾT)\b", RegexOptions.IgnoreCase) && line.Length < 100)
                {
                    blocks.Add(new SemanticDocxBlock { Type = "title", Text = line });
                    i++;
                    if (i < lines.Count && Regex.IsMatch(lines[i], @"^\([^\)]+\)$"))
                    {
                        blocks.Add(new SemanticDocxBlock { Type = "subtitle", Text = lines[i] });
                        i++;
                    }
                    continue;
                }

                if (Regex.IsMatch(line, @"^Kính\s+gửi\s*:?", RegexOptions.IgnoreCase))
                {
                    var items = new List<string>();
                    var headerPart = Regex.Replace(line, @"^Kính\s+gửi\s*:?\s*", string.Empty, RegexOptions.IgnoreCase).Trim();
                    if (!string.IsNullOrEmpty(headerPart)) items.Add(headerPart);
                    i++;
                    while (i < lines.Count && Regex.IsMatch(lines[i], @"^[-–—•\*\+]\s*"))
                    {
                        items.Add(lines[i]);
                        i++;
                    }
                    blocks.Add(new SemanticDocxBlock { Type = "recipient_list", Header = "Kính gửi:", Items = items });
                    continue;
                }

                if (Regex.IsMatch(line, @"^(Người\s+làm\s+đơn|Người\s+khiếu\s+nại|Người\s+viết\s+đơn|Thủ\s+trưởng\s+đơn\s+vị|Giám\s+đốc|Hiệu\s+trưởng|Chủ\s+tịch)\b", RegexOptions.IgnoreCase) && line.Length < 70)
                {
                    var sTitle = line;
                    var sNote = "(Ký, ghi rõ họ tên)";
                    var sName = string.Empty;
                    i++;
                    if (i < lines.Count && Regex.IsMatch(lines[i], @"^\(Ký", RegexOptions.IgnoreCase))
                    {
                        sNote = lines[i];
                        i++;
                    }
                    while (i < lines.Count)
                    {
                        if (!Regex.IsMatch(lines[i], @"^[\.\s_\-–—]+$"))
                        {
                            sName = lines[i];
                        }
                        i++;
                    }
                    blocks.Add(new SemanticDocxBlock
                    {
                        Type = "signature_table",
                        SignerTitle = sTitle,
                        SignerNote = sNote,
                        SignerName = sName
                    });
                    break;
                }

                if (Regex.IsMatch(line, @"^[\.\s_…]+$") && blocks.Count > 0 && blocks[blocks.Count - 1].Type == "form_field")
                {
                    blocks[blocks.Count - 1].ExtraLines = (blocks[blocks.Count - 1].ExtraLines ?? 0) + 1;
                    i++;
                    continue;
                }

                var hasDotFill = Regex.IsMatch(line, @"(?:\.{4,}|_{4,}|…{2,})");
                var isFieldStart = Regex.IsMatch(line, @"^(Tôi\s+là|Họ\s+và\s+tên|Sinh\s+ngày|CMND|CCCD|Địa\s+chỉ|Số\s+điện\s+thoại|Nơi\s+cấp|Ngày\s+cấp|Hiện\s+cư\s+trú)\b", RegexOptions.IgnoreCase);
                if (isFieldStart || (hasDotFill && line.Length < 180))
                {
                    var multi = ParseMultiFieldText(line);
                    if (multi != null)
                    {
                        blocks.Add(new SemanticDocxBlock { Type = "form_field", Fields = multi });
                    }
                    else
                    {
                        var cleanLabel = CleanDotsRegex.Replace(line, string.Empty).Trim();
                        blocks.Add(new SemanticDocxBlock { Type = "form_field", Label = cleanLabel });
                    }
                    i++;
                    continue;
                }

                blocks.Add(new SemanticDocxBlock { Type = "body_paragraph", Text = line });
                i++;
            }

            return blocks;
        }

        public static List<DocxFormFieldItem>? ParseMultiFieldText(string? rawText)
        {
            if (string.IsNullOrWhiteSpace(rawText)) return null;
            var normalized = rawText!.Replace("\u2026", "...").Trim();
            var matches = DotRunsRegex.Matches(normalized);
            if (matches.Count < 2) return null;

            var segments = DotRunsRegex.Split(normalized);
            var fields = new List<DocxFormFieldItem>();
            foreach (var segRaw in segments)
            {
                var seg = segRaw.Trim();
                if (seg.Length == 0) continue;
                if (Regex.IsMatch(seg, @"^[\/\-\.,;]+$")) return null;
                fields.Add(new DocxFormFieldItem { Label = seg, Value = string.Empty });
            }
            return fields.Count >= 2 ? fields : null;
        }

        private static Styles BuildDefaultStyles(string fontName, int fontSizeHalfPts, int lineSpacing)
        {
            var rPr = new StyleRunProperties(
                new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                new FontSize { Val = fontSizeHalfPts.ToString() },
                new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() },
                new Color { Val = "000000" });

            var pPr = new StyleParagraphProperties(
                new SpacingBetweenLines { After = DefaultParaAfter.ToString(), Line = lineSpacing.ToString(), LineRule = LineSpacingRuleValues.Auto });

            var docDefaults = new DocDefaults(
                new RunPropertiesDefault(new RunProperties(
                    new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName },
                    new FontSize { Val = fontSizeHalfPts.ToString() },
                    new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() },
                    new Color { Val = "000000" })),
                new ParagraphPropertiesDefault(new ParagraphProperties(
                    new SpacingBetweenLines { After = DefaultParaAfter.ToString(), Line = lineSpacing.ToString(), LineRule = LineSpacingRuleValues.Auto })));

            var normalStyle = new Style(
                new StyleName { Val = "Normal" },
                new PrimaryStyle(),
                rPr,
                pPr)
            {
                Type = StyleValues.Paragraph,
                StyleId = "Normal",
                Default = true
            };

            return new Styles(docDefaults, normalStyle);
        }

        private static Table BuildHeaderTable(SemanticDocxBlock block, string fontName, int fontSize)
        {
            const int colLeftWidth = 3800;
            const int colRightWidth = PrintableWidth - colLeftWidth;

            var leftParagraphs = new List<OpenXmlElement>();
            var agencyLines = ExtractAgencyLines(block);
            for (var idx = 0; idx < agencyLines.Count; idx++)
            {
                var bold = agencyLines.Count == 1 || idx > 0;
                leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 40, null,
                    new[] { CreateRun(agencyLines[idx], fontName, Math.Max(16, fontSize - 2), bold: bold) }));
            }

            if (!string.IsNullOrWhiteSpace(block.DocumentNumber))
            {
                leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 60, 40, null,
                    new[] { CreateRun(block.DocumentNumber!.Trim(), fontName, Math.Max(16, fontSize - 2)) }));
            }

            var quocHieu = !string.IsNullOrWhiteSpace(block.QuocHieu) ? block.QuocHieu!.Trim() : "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM";
            var tieuNgu = !string.IsNullOrWhiteSpace(block.TieuNgu) ? block.TieuNgu!.Trim() : "Độc lập - Tự do - Hạnh phúc";
            var separator = block.Separator ?? "──────────────";

            var rightParagraphs = new List<OpenXmlElement>
            {
                CreateParagraph(JustificationValues.Center, 0, 0, 40, null,
                    new[] { CreateRun(quocHieu, fontName, Math.Max(16, fontSize - 2), bold: true) }),
                CreateParagraph(JustificationValues.Center, 0, 0, 20, null,
                    new[] { CreateRun(tieuNgu, fontName, fontSize, bold: true) })
            };

            if (!string.IsNullOrEmpty(separator))
            {
                rightParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 100, null,
                    new[] { CreateRun(separator, fontName, Math.Max(16, fontSize - 6)) }));
            }

            var hasLeftContent = leftParagraphs.Count > 0;
            if (!hasLeftContent && block.ForceTwoColumns != true)
            {
                var mergedCell = CreateBorderlessCell(PrintableWidth, rightParagraphs, gridSpan: 2);
                return CreateBorderlessTable(new[] { colLeftWidth, colRightWidth }, new[] { new TableRow(new TableRowProperties(new CantSplit()), mergedCell) });
            }

            if (!hasLeftContent)
            {
                leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 40, null, new[] { CreateRun(string.Empty, fontName, fontSize) }));
            }

            return CreateBorderlessTable(
                new[] { colLeftWidth, colRightWidth },
                new[]
                {
                    new TableRow(
                        new TableRowProperties(new CantSplit()),
                        CreateBorderlessCell(colLeftWidth, leftParagraphs),
                        CreateBorderlessCell(colRightWidth, rightParagraphs))
                });
        }

        private static Paragraph BuildDateLine(SemanticDocxBlock block, string fontName, int fontSize)
        {
            var text = (block.Text ?? block.Content ?? string.Empty).Trim();
            return CreateParagraph(JustificationValues.Right, 0, 120, 140, null,
                new[] { CreateRun(text, fontName, fontSize, italic: true) });
        }

        private static Paragraph BuildTitle(SemanticDocxBlock block, string fontName, int fontSize)
        {
            var titleSize = Math.Max(28, fontSize + 2);
            var text = (block.Text ?? block.Content ?? string.Empty).Trim();
            return CreateParagraph(JustificationValues.Center, 0, 180, 140, null,
                new[] { CreateRun(text, fontName, titleSize, bold: true) });
        }

        private static Paragraph BuildSubtitle(SemanticDocxBlock block, string fontName, int fontSize)
        {
            var text = (block.Text ?? block.Content ?? string.Empty).Trim();
            return CreateParagraph(JustificationValues.Center, 0, 20, 160, null,
                new[] { CreateRun(text, fontName, fontSize, bold: block.Bold == true, italic: block.Italics != false) });
        }

        private static IEnumerable<OpenXmlElement> BuildRecipientList(SemanticDocxBlock block, string fontName, int fontSize, int lineSpacing)
        {
            var header = !string.IsNullOrWhiteSpace(block.Header) ? block.Header!.Trim()
                : (!string.IsNullOrWhiteSpace(block.Label) ? block.Label!.Trim() : "Kính gửi:");

            var items = new List<string>();
            if (block.Items != null && block.Items.Count > 0)
            {
                foreach (var it in block.Items)
                {
                    var cleaned = (it ?? string.Empty).Trim();
                    if (cleaned.Length > 0) items.Add(cleaned);
                }
            }
            else if (!string.IsNullOrWhiteSpace(block.Text))
            {
                foreach (var line in block.Text!.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
                {
                    var cleaned = line.Trim();
                    if (cleaned.Length > 0) items.Add(cleaned);
                }
            }

            if (items.Count == 0)
            {
                yield return CreateParagraph(JustificationValues.Left, 0, 80, 80, lineSpacing,
                    new[] { CreateRun(header, fontName, fontSize, bold: true) });
                yield break;
            }

            const int labelColWidth = 1750;
            const int listColWidth = PrintableWidth - labelColWidth;
            var itemParagraphs = new List<OpenXmlElement>();

            foreach (var item in items)
            {
                var hasDash = Regex.IsMatch(item, @"^[-–—•\*\+]\s*");
                var display = items.Count > 1 ? (hasDash ? item : "– " + item) : item;
                itemParagraphs.Add(CreateParagraph(JustificationValues.Left, 0, 30, 40, lineSpacing,
                    ParseInlineRuns(display, fontName, fontSize, defaultBold: block.BoldItems == true)));
            }

            var leftParagraph = CreateParagraph(JustificationValues.Right, 0, 30, 40, lineSpacing,
                new[] { CreateRun(string.IsNullOrEmpty(header) ? string.Empty : header + " ", fontName, fontSize, bold: true) });

            yield return CreateBorderlessTable(
                new[] { labelColWidth, listColWidth },
                new[]
                {
                    new TableRow(
                        new TableRowProperties(new CantSplit()),
                        CreateBorderlessCell(labelColWidth, new OpenXmlElement[] { leftParagraph }),
                        CreateBorderlessCell(listColWidth, itemParagraphs))
                });
        }

        private static IEnumerable<OpenXmlElement> BuildFormField(SemanticDocxBlock block, string fontName, int fontSize, int lineSpacing)
        {
            var elements = new List<OpenXmlElement>();
            var rawText = (block.Label ?? block.Text ?? block.Content ?? string.Empty).Trim();
            var fields = block.Fields != null && block.Fields.Count > 0 ? block.Fields : ParseMultiFieldText(rawText);

            if (fields != null && fields.Count > 1)
            {
                var numCols = fields.Count;
                var baseWidth = PrintableWidth / numCols;
                var colWidths = new int[numCols];
                var cells = new TableCell[numCols];

                for (var idx = 0; idx < numCols; idx++)
                {
                    var fld = fields[idx];
                    var actualWidth = idx == numCols - 1 ? PrintableWidth - baseWidth * (numCols - 1) : baseWidth;
                    colWidths[idx] = actualWidth;
                    var tabTarget = Math.Max(1000, actualWidth - 120);

                    var fLabel = CleanDotsRegex.Replace((fld.Label ?? fld.Name ?? fld.Text ?? string.Empty), string.Empty).Trim();
                    var fValue = CleanDotsRegex.Replace((fld.Value ?? string.Empty), string.Empty).Trim();

                    var children = new List<OpenXmlElement>();
                    if (!string.IsNullOrEmpty(fLabel))
                    {
                        var displayLabel = (fLabel.EndsWith(":", StringComparison.Ordinal) ? fLabel : fLabel + ":") + " ";
                        children.Add(CreateRun(displayLabel, fontName, fontSize, bold: block.BoldLabels == true || fld.Bold == true));
                    }

                    var needsDots = string.IsNullOrEmpty(fValue) || fld.HasDots == true;
                    if (!string.IsNullOrEmpty(fValue))
                    {
                        children.Add(CreateRun(fValue, fontName, fontSize));
                    }
                    if (needsDots)
                    {
                        children.Add(new Run(new TabChar()));
                    }

                    var para = CreateParagraphWithDotTab(children, tabTarget, needsDots, 40, 40, lineSpacing);
                    cells[idx] = CreateBorderlessCell(actualWidth, new OpenXmlElement[] { para });
                }

                var formRow = new TableRow(new TableRowProperties(new CantSplit()));
                foreach (var c in cells) formRow.Append(c);
                elements.Add(CreateBorderlessTable(colWidths, new[] { formRow }));
            }
            else
            {
                var single = fields != null && fields.Count == 1 ? fields[0] : null;
                var sourceLabel = single != null ? (single.Label ?? single.Text ?? string.Empty) : rawText;
                var labelClean = CleanDotsRegex.Replace(sourceLabel, string.Empty).Trim();
                var rawValue = single?.Value ?? block.Value;
                var valueClean = rawValue != null ? CleanDotsRegex.Replace(rawValue, string.Empty).Trim() : string.Empty;

                var children = new List<OpenXmlElement>();
                if (!string.IsNullOrEmpty(labelClean))
                {
                    var displayLabel = (labelClean.EndsWith(":", StringComparison.Ordinal) ? labelClean : labelClean + ":") + " ";
                    children.Add(CreateRun(displayLabel, fontName, fontSize, bold: block.Bold == true || block.BoldLabel == true, italic: block.Italics == true));
                }

                var needsDots = string.IsNullOrEmpty(valueClean) || block.HasDots == true || single?.HasDots == true;
                if (!string.IsNullOrEmpty(valueClean))
                {
                    children.Add(CreateRun(valueClean, fontName, fontSize));
                }
                if (needsDots)
                {
                    children.Add(new Run(new TabChar()));
                }

                elements.Add(CreateParagraphWithDotTab(children, PrintableWidth, needsDots, 50, 50, lineSpacing));
            }

            var extraLines = block.ExtraLines ?? block.BlankLines ?? 0;
            if (extraLines > 0)
            {
                var count = Math.Min(extraLines, 15);
                for (var k = 0; k < count; k++)
                {
                    elements.Add(CreateParagraphWithDotTab(new OpenXmlElement[] { new Run(new TabChar()) }, PrintableWidth, true, 40, 40, lineSpacing));
                }
            }

            return elements;
        }

        private static IEnumerable<OpenXmlElement> BuildBodyParagraph(SemanticDocxBlock block, string fontName, int fontSize, int lineSpacing)
        {
            var text = (block.Text ?? block.Content ?? string.Empty).Trim();
            var trailingDots = Regex.Match(text, @"^(.*?)\s*(?:\.{4,}|_{4,}|…{2,})\s*$");
            if (trailingDots.Success && !string.IsNullOrWhiteSpace(trailingDots.Groups[1].Value) && trailingDots.Groups[1].Value.Length < 180)
            {
                return BuildFormField(new SemanticDocxBlock
                {
                    Type = "form_field",
                    Label = trailingDots.Groups[1].Value.Trim(),
                    Bold = block.Bold,
                    Italics = block.Italics
                }, fontName, fontSize, lineSpacing);
            }

            var reqAlign = (block.Alignment ?? block.Align ?? string.Empty).ToLowerInvariant();
            var isCanCu = Regex.IsMatch(text, @"^Căn\s+cứ\b", RegexOptions.IgnoreCase);
            var isBullet = Regex.IsMatch(text, @"^[-–—•\*\+]\s+");
            var hasInlineLongDots = Regex.IsMatch(text, @"(?:\.{5,}|_{5,})");

            var alignment = JustificationValues.Both;
            if (reqAlign == "center" || reqAlign == "centered") alignment = JustificationValues.Center;
            else if (reqAlign == "right") alignment = JustificationValues.Right;
            else if (reqAlign == "left" || isBullet || hasInlineLongDots) alignment = JustificationValues.Left;

            var firstLine = FirstLineIndent;
            if (block.FirstLine.HasValue) firstLine = block.FirstLine.Value;
            else if (block.Indent.HasValue && block.Indent.Value.ValueKind == JsonValueKind.False) firstLine = 0;
            else if (isBullet) firstLine = 0;

            if (alignment == JustificationValues.Center || alignment == JustificationValues.Right)
            {
                firstLine = 0;
            }

            var runs = ParseInlineRuns(text, fontName, fontSize, defaultBold: block.Bold == true, defaultItalic: block.Italics == true || isCanCu);
            return new OpenXmlElement[]
            {
                CreateParagraph(alignment, firstLine, 40, DefaultParaAfter, lineSpacing, runs)
            };
        }

        private static Table BuildSignatureTable(SemanticDocxBlock block, string fontName, int fontSize)
        {
            const int colLeftWidth = 4200;
            const int colRightWidth = PrintableWidth - colLeftWidth;

            var leftParagraphs = new List<OpenXmlElement>();
            var noiNhan = new List<string>();
            if (block.NoiNhan != null)
            {
                foreach (var n in block.NoiNhan)
                {
                    var cleaned = (n ?? string.Empty).Trim();
                    if (cleaned.Length > 0) noiNhan.Add(cleaned);
                }
            }

            if (noiNhan.Count > 0 || !string.IsNullOrWhiteSpace(block.NoiNhanHeader))
            {
                leftParagraphs.Add(CreateParagraph(JustificationValues.Left, 0, 0, 40, null,
                    new[] { CreateRun(block.NoiNhanHeader ?? "Nơi nhận:", fontName, Math.Max(16, fontSize - 2), bold: true, italic: true) }));
                foreach (var item in noiNhan)
                {
                    var display = Regex.IsMatch(item, @"^[-–—]") ? item : "- " + item;
                    leftParagraphs.Add(CreateParagraph(JustificationValues.Left, 0, 20, 20, null,
                        new[] { CreateRun(display, fontName, Math.Max(20, fontSize - 4)) }, leftIndent: 140));
                }
            }
            else if (!string.IsNullOrWhiteSpace(block.LeftTitle))
            {
                leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 40, null,
                    new[] { CreateRun(block.LeftTitle!.Trim(), fontName, fontSize, bold: true) }));
                if (!string.IsNullOrWhiteSpace(block.LeftNote))
                {
                    leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 120, null,
                        new[] { CreateRun(block.LeftNote!.Trim(), fontName, Math.Max(16, fontSize - 2), italic: true) }));
                }
                if (!string.IsNullOrWhiteSpace(block.LeftName))
                {
                    leftParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 720, 40, null,
                        new[] { CreateRun(block.LeftName!.Trim(), fontName, fontSize, bold: true) }));
                }
            }
            else
            {
                leftParagraphs.Add(CreateParagraph(JustificationValues.Left, 0, 0, 40, null, new[] { CreateRun(string.Empty, fontName, fontSize) }));
            }

            var signerTitle = !string.IsNullOrWhiteSpace(block.SignerTitle) ? block.SignerTitle!.Trim() : "Người làm đơn";
            var signerNote = block.SignerNote ?? "(Ký, ghi rõ họ tên)";
            var rightParagraphs = new List<OpenXmlElement>
            {
                CreateParagraph(JustificationValues.Center, 0, 0, 40, null,
                    new[] { CreateRun(signerTitle, fontName, fontSize, bold: true) })
            };

            if (!string.IsNullOrWhiteSpace(signerNote))
            {
                rightParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 0, 120, null,
                    new[] { CreateRun(signerNote.Trim(), fontName, Math.Max(16, fontSize - 2), italic: true) }));
            }

            rightParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 720, 0, null,
                new[] { CreateRun(string.Empty, fontName, fontSize) }));

            if (!string.IsNullOrWhiteSpace(block.SignerName))
            {
                rightParagraphs.Add(CreateParagraph(JustificationValues.Center, 0, 80, 40, null,
                    new[] { CreateRun(block.SignerName!.Trim(), fontName, fontSize, bold: true) }));
            }

            return CreateBorderlessTable(
                new[] { colLeftWidth, colRightWidth },
                new[]
                {
                    new TableRow(
                        new TableRowProperties(new CantSplit()),
                        CreateBorderlessCell(colLeftWidth, leftParagraphs),
                        CreateBorderlessCell(colRightWidth, rightParagraphs))
                });
        }

        private static List<OpenXmlElement> ParseInlineRuns(string text, string fontName, int fontSize, bool defaultBold = false, bool defaultItalic = false)
        {
            var runs = new List<OpenXmlElement>();
            if (string.IsNullOrEmpty(text))
            {
                runs.Add(CreateRun(string.Empty, fontName, fontSize, defaultBold, defaultItalic));
                return runs;
            }

            var lastIdx = 0;
            foreach (Match m in InlineRunRegex.Matches(text))
            {
                if (m.Index > lastIdx)
                {
                    runs.Add(CreateRun(text.Substring(lastIdx, m.Index - lastIdx), fontName, fontSize, defaultBold, defaultItalic));
                }

                var tok = m.Value;
                if (tok.StartsWith("***", StringComparison.Ordinal) && tok.EndsWith("***", StringComparison.Ordinal) && tok.Length > 6)
                {
                    runs.Add(CreateRun(tok.Substring(3, tok.Length - 6), fontName, fontSize, true, true));
                }
                else if (tok.StartsWith("**", StringComparison.Ordinal) && tok.EndsWith("**", StringComparison.Ordinal) && tok.Length > 4)
                {
                    runs.Add(CreateRun(tok.Substring(2, tok.Length - 4), fontName, fontSize, true, defaultItalic));
                }
                else if (tok.StartsWith("*", StringComparison.Ordinal) && tok.EndsWith("*", StringComparison.Ordinal) && tok.Length > 2)
                {
                    runs.Add(CreateRun(tok.Substring(1, tok.Length - 2), fontName, fontSize, defaultBold, true));
                }

                lastIdx = m.Index + m.Length;
            }

            if (lastIdx < text.Length)
            {
                runs.Add(CreateRun(text.Substring(lastIdx), fontName, fontSize, defaultBold, defaultItalic));
            }

            if (runs.Count == 0)
            {
                runs.Add(CreateRun(string.Empty, fontName, fontSize, defaultBold, defaultItalic));
            }

            return runs;
        }

        private static List<string> ExtractAgencyLines(SemanticDocxBlock block)
        {
            var lines = new List<string>();
            var src = block.Agency ?? block.Organization;
            if (!src.HasValue) return lines;

            var el = src.Value;
            if (el.ValueKind == JsonValueKind.Array)
            {
                foreach (var item in el.EnumerateArray())
                {
                    var s = item.ToString().Trim();
                    if (s.Length > 0) lines.Add(s);
                }
            }
            else if (el.ValueKind == JsonValueKind.String)
            {
                foreach (var line in (el.GetString() ?? string.Empty).Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
                {
                    var s = line.Trim();
                    if (s.Length > 0) lines.Add(s);
                }
            }
            return lines;
        }

        private static Paragraph CreateParagraph(
            JustificationValues align,
            int firstLine,
            int spaceBefore,
            int spaceAfter,
            int? lineSpacing,
            IEnumerable<OpenXmlElement> children,
            int leftIndent = 0)
        {
            var pPr = new ParagraphProperties(
                new SpacingBetweenLines
                {
                    Before = spaceBefore.ToString(),
                    After = spaceAfter.ToString(),
                    Line = (lineSpacing ?? DefaultLineSpacing).ToString(),
                    LineRule = LineSpacingRuleValues.Auto
                },
                new Indentation
                {
                    FirstLine = firstLine.ToString(),
                    Left = leftIndent.ToString(),
                    Right = "0"
                },
                new Justification { Val = align });

            var p = new Paragraph(pPr);
            foreach (var child in children)
            {
                p.Append(child);
            }
            return p;
        }

        private static Paragraph CreateParagraphWithDotTab(
            IEnumerable<OpenXmlElement> children,
            int tabPosDxa,
            bool addDotTabStop,
            int spaceBefore,
            int spaceAfter,
            int lineSpacing)
        {
            var pPr = new ParagraphProperties(
                new Justification { Val = JustificationValues.Left },
                new Indentation { FirstLine = "0", Left = "0", Right = "0" },
                new SpacingBetweenLines
                {
                    Before = spaceBefore.ToString(),
                    After = spaceAfter.ToString(),
                    Line = lineSpacing.ToString(),
                    LineRule = LineSpacingRuleValues.Auto
                });

            if (addDotTabStop)
            {
                pPr.Append(new Tabs(new TabStop
                {
                    Val = TabStopValues.Right,
                    Leader = TabStopLeaderCharValues.Dot,
                    Position = tabPosDxa
                }));
            }

            var p = new Paragraph(pPr);
            foreach (var child in children)
            {
                p.Append(child);
            }
            return p;
        }

        private static Run CreateRun(string text, string fontName, int fontSizeHalfPts, bool bold = false, bool italic = false)
        {
            var rPr = new RunProperties(new RunFonts { Ascii = fontName, HighAnsi = fontName, ComplexScript = fontName });
            if (bold) rPr.Append(new Bold());
            if (italic) rPr.Append(new Italic());
            rPr.Append(new Color { Val = "000000" },
                new FontSize { Val = fontSizeHalfPts.ToString() },
                new FontSizeComplexScript { Val = fontSizeHalfPts.ToString() });

            return new Run(rPr, new Text(text ?? string.Empty) { Space = SpaceProcessingModeValues.Preserve });
        }

        private static Table CreateBorderlessTable(int[] colWidths, IEnumerable<TableRow> rows)
        {
            var tblPr = new TableProperties(
                new TableWidth { Width = PrintableWidth.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableBorders(
                    new TopBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new BottomBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new LeftBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new RightBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new InsideHorizontalBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new InsideVerticalBorder { Val = BorderValues.None, Size = 0, Color = "auto" }));

            var grid = new TableGrid();
            foreach (var w in colWidths)
            {
                grid.Append(new GridColumn { Width = w.ToString() });
            }

            var table = new Table(tblPr, grid);
            foreach (var row in rows)
            {
                table.Append(row);
            }
            return table;
        }

        private static TableCell CreateBorderlessCell(int widthDxa, IEnumerable<OpenXmlElement> children, int? gridSpan = null)
        {
            var tcPr = new TableCellProperties(
                new TableCellWidth { Width = widthDxa.ToString(), Type = TableWidthUnitValues.Dxa },
                new TableCellBorders(
                    new TopBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new BottomBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new LeftBorder { Val = BorderValues.None, Size = 0, Color = "auto" },
                    new RightBorder { Val = BorderValues.None, Size = 0, Color = "auto" }));

            if (gridSpan.HasValue)
            {
                tcPr.Append(new GridSpan { Val = gridSpan.Value });
            }

            var cell = new TableCell(tcPr);
            foreach (var child in children)
            {
                cell.Append(child);
            }
            return cell;
        }

        private static int ResolveBaseFontSize(DocxRenderOptions? options)
        {
            if (options?.FontSize is double fs && fs > 0)
            {
                return fs <= 20 ? (int)Math.Round(fs * 2) : (int)Math.Round(fs);
            }
            if (options?.FontSizePt is double fpt && fpt > 0)
            {
                return (int)Math.Round(fpt * 2);
            }
            return DefaultFontSizeHalfPts;
        }

        private static string ResolveFontName(DocxRenderOptions? options) =>
            !string.IsNullOrWhiteSpace(options?.FontName) ? options!.FontName!.Trim() : DefaultFont;
    }
}
