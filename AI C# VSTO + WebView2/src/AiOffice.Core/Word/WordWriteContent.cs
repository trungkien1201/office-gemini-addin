using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Net;
using System.Text.Json;
using System.Text.RegularExpressions;
using AiOffice.Core.Host;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Word
{
    public static class WordWriteContent
    {
        private static readonly Regex Markdown = new Regex(
            @"^[ \t]*(?:#{1,6}[ \t]|>[ \t]|\x60{3}|~~~|[*+][ \t])|(?<!\w)(?:\*{1,2}[^*\r\n]+\*{1,2}|_{1,2}[^_\r\n]+_{1,2})(?!\w)|\x60[^\x60\r\n]+\x60|!?\[[^\]\r\n]+\]\([^)\r\n]+\)",
            RegexOptions.Multiline | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex TableSeparator = new Regex(
            @"^\s*(?:\|\s*:?-{3,}:?\s*\||\|?\s*:?-{3,}:?\s*(?:\|\s*:?-{3,}:?\s*)+\|?)\s*$", RegexOptions.Compiled);
        private static readonly Regex ChatOpening = new Regex(
            @"^\s*(?:dưới đây (?:là|tôi)|đây là (?:bản chép|bản trích|bản nháp|nội dung|văn bản)|(?:vâng|được|chắc chắn rồi|xin chào)[,!:]|here (?:is|are)\b|sure[,!:]|tôi đã (?:chép|trích xuất|soạn|chuẩn bị)\b)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
        private static readonly Regex ChatClosing = new Regex(
            @"^\s*(?:hy vọng (?:nội dung|bản|điều|phần|thông tin|bạn)\b|nếu bạn (?:muốn|cần|có thêm)\b|bạn (?:có muốn|có cần)\b|hãy cho tôi biết\b|cảm ơn bạn đã (?:gửi|cung cấp)\b|(?:let me know|hope this helps|if you (?:want|need))\b)",
            RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);

        private static readonly HashSet<string> TextFields = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "text", "content", "newText", "html", "replaceText", "newValue", "rowValues", "values", "rows", "headers",
            "title", "tableTitle", "diagramTitle", "subtitle", "description", "label", "name", "caption", "displayText",
            "nodeText", "altTextTitle", "altTextDescription", "documentNumber", "quocHieu", "tieuNgu", "subject",
            "header", "footer", "headerText", "footerText", "items", "signerTitle", "signerName", "signerNote",
            "organization", "agency", "recipient", "noiNhan", "categories", "body", "paragraphs", "basis", "date", "place",
            "issuingAgency", "superiorAgency", "leftRole", "rightRole", "drafterName", "drafterTitle", "dayHeader", "watermarkText"
        };

        public static bool IsClean(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return true;
            var visible = text!;
            if (Regex.IsMatch(visible, @"</?(?:html|body|p|div|h[1-6]|table|tr|td|pre|span|strong|br)\b", RegexOptions.IgnoreCase))
            {
                visible = Regex.Replace(visible, @"<!--[\s\S]*?-->|<(style|script|head)\b[^>]*>[\s\S]*?</\1\s*>", "", RegexOptions.IgnoreCase);
                visible = Regex.Replace(visible, @"<br\b[^>]*>|</(?:p|div|h[1-6]|td|th|tr|li)\s*>", "\n", RegexOptions.IgnoreCase);
                visible = Regex.Replace(visible, @"<[^>]+>", "");
                visible = WebUtility.HtmlDecode(visible);
            }
            var lines = visible.Split(new[] { "\r\n", "\r", "\n" }, StringSplitOptions.RemoveEmptyEntries)
                .Select(line => line.Trim()).Where(line => line.Length > 0).ToArray();
            if (lines.Length == 0) return true;
            if (ChatOpening.IsMatch(lines[0]) || ChatClosing.IsMatch(lines[lines.Length - 1]) || Markdown.IsMatch(visible))
                return false;
            return !lines.Any(line =>
                TableSeparator.IsMatch(line) ||
                (line.StartsWith("|", StringComparison.Ordinal) && line.EndsWith("|", StringComparison.Ordinal) &&
                 line.Count(c => c == '|') >= 3));
        }

        public static bool IsCleanPayload(JsonElement value) => CheckFields(value, false, false);

        private static bool CheckFields(JsonElement value, bool text, bool blocks)
        {
            if (value.ValueKind == JsonValueKind.String)
                return (!text && !blocks) || IsClean(value.GetString());
            if (value.ValueKind == JsonValueKind.Array)
                return value.EnumerateArray().All(item => CheckFields(item, text, blocks));
            if (value.ValueKind != JsonValueKind.Object) return true;
            return value.EnumerateObject().All(property => CheckFields(property.Value, TextFields.Contains(property.Name),
                blocks || string.Equals(property.Name, "blocks", StringComparison.OrdinalIgnoreCase)));
        }

        public static bool IsCleanDocx(byte[]? bytes)
        {
            if (bytes == null || bytes.Length == 0) return false;
            try
            {
                using var stream = new MemoryStream(bytes, writable: false);
                using var package = WordprocessingDocument.Open(stream, false);
                var part = package.MainDocumentPart;
                if (part?.Document?.Body == null) return false;
                var roots = new List<OpenXmlElement> { part.Document.Body };
                roots.AddRange(part.HeaderParts.Select(header => header.Header));
                roots.AddRange(part.FooterParts.Select(footer => footer.Footer));
                if (part.FootnotesPart?.Footnotes is OpenXmlElement footnotes) roots.Add(footnotes);
                if (part.EndnotesPart?.Endnotes is OpenXmlElement endnotes) roots.Add(endnotes);
                if (part.WordprocessingCommentsPart?.Comments is OpenXmlElement comments) roots.Add(comments);
                return roots.All(root => IsClean(string.Join("\n", root.Descendants<Paragraph>().Select(p => p.InnerText))));
            }
            catch (Exception ex) when (ex is IOException || ex is OpenXmlPackageException ||
                ex is FileFormatException || ex is InvalidOperationException || ex is System.Xml.XmlException)
            {
                return false;
            }
        }

        public static HostActionResult Reject(string action) => new HostActionResult
        {
            Host = "word", Action = action, ErrorType = "InvalidWordContent", SelfCorrectionNeeded = true,
            Error = "Nội dung ghi Word chứa Markdown, lời dẫn/kết hội thoại hoặc DOCX không hợp lệ. Hãy gửi văn bản thuần hoặc bảng Word có cấu trúc."
        };
    }
}
