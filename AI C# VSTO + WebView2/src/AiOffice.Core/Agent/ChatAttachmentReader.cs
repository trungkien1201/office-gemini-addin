using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using DocumentFormat.OpenXml.Packaging;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;
using UglyToad.PdfPig;

namespace AiOffice.Core.Agent
{
    public sealed class ChatAttachmentBatch
    {
        public List<AiFileAttachment> Media { get; } = new List<AiFileAttachment>();
        public string Context { get; internal set; } = "";
        public bool HasText { get; internal set; }
        public bool HasPdf { get; internal set; }
        public bool PdfRenderFailed { get; internal set; }
        public List<string> MediaWarnings { get; } = new List<string>();
    }

    public static class ChatAttachmentReader
    {
        public static async Task<ChatAttachmentBatch> ReadAsync(IEnumerable<AiFileAttachment>? files,
            Func<byte[], int, CancellationToken, Task<string>>? renderPdfPage, CancellationToken ct)
        {
            var batch = new ChatAttachmentBatch();
            var context = new StringBuilder();
            var rendered = 0;
            var remaining = 32000;
            foreach (var file in files ?? Enumerable.Empty<AiFileAttachment>())
            {
                ct.ThrowIfCancellationRequested();
                if (file == null) continue;
                var name = Path.GetFileName(file.Name ?? "Tệp nguồn");
                var ext = Path.GetExtension(name).ToLowerInvariant();
                var mime = file.MimeType?.Trim().ToLowerInvariant() ?? "";
                var raw = file.Base64?.Trim() ?? "";
                var dataHeaderEnd = raw.StartsWith("data:", StringComparison.OrdinalIgnoreCase) ? raw.IndexOf(',') : -1;
                if (dataHeaderEnd > 5 && raw.Substring(0, dataHeaderEnd).EndsWith(";base64", StringComparison.OrdinalIgnoreCase))
                {
                    var dataMime = raw.Substring(5, dataHeaderEnd - 5 - ";base64".Length).ToLowerInvariant();
                    if (dataMime.StartsWith("image/", StringComparison.Ordinal)) mime = dataMime;
                    raw = raw.Substring(dataHeaderEnd + 1);
                }
                var isPdf = mime == "application/pdf" || ext == ".pdf";
                batch.HasPdf |= isPdf;
                if (!isPdf && (mime.StartsWith("image/", StringComparison.Ordinal) || ext is ".png" or ".jpg" or ".jpeg" or ".webp" or ".gif"))
                {
                    mime = mime is "image/png" or "image/jpeg" or "image/webp" or "image/gif" ? mime :
                        ext switch { ".png" => "image/png", ".jpg" or ".jpeg" => "image/jpeg", ".webp" => "image/webp",
                            ".gif" => "image/gif", _ => mime == "image/jpg" ? "image/jpeg" : "" };
                    if (mime.Length == 0 || raw.Length == 0 || raw.Length > 28 * 1024 * 1024)
                    {
                        batch.MediaWarnings.Add(name + " (ảnh rỗng, sai định dạng hoặc vượt giới hạn)");
                        continue;
                    }
                    try
                    {
                        if (Convert.FromBase64String(raw).Length == 0) throw new FormatException();
                        batch.Media.Add(new AiFileAttachment { Name = name, MimeType = mime, Base64 = raw });
                    }
                    catch (FormatException)
                    {
                        batch.MediaWarnings.Add(name + " (dữ liệu ảnh không hợp lệ)");
                    }
                    continue;
                }
                if (mime == "application/pdf" && renderPdfPage == null)
                {
                    batch.Media.Add(file);
                    continue;
                }

                context.AppendLine($"[{name}]");
                try
                {
                    if (remaining <= 0)
                    {
                        context.AppendLine("Chưa đọc vì đã đạt giới hạn ngữ cảnh.");
                        batch.MediaWarnings.Add(name + " (vượt ngân sách trích xuất)");
                        continue;
                    }
                    if ((raw.Length == 0 && string.IsNullOrEmpty(file.TextContent)) || raw.Length > 28 * 1024 * 1024)
                        throw new InvalidDataException("File rỗng hoặc vượt giới hạn.");
                    var bytes = Convert.FromBase64String(raw);
                    var output = new StringBuilder();
                    if (isPdf)
                    {
                        using var pdf = PdfDocument.Open(bytes);
                        var pages = Math.Min(pdf.NumberOfPages, 20);
                        var page = 1;
                        for (; page <= pages && output.Length < remaining; page++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var current = pdf.GetPage(page);
                            var text = AiOffice.Core.Teacher.Textbooks.TextbookPdfExtractor.ExtractPageText(
                                current, page, extractPrimaryImage: false).NormalizedText ?? "";
                            output.AppendLine($"Trang {page}: {text}");
                            if (!string.IsNullOrWhiteSpace(text)) batch.HasText = true;
                            if (!string.IsNullOrWhiteSpace(text) && !current.GetImages().Any()) continue;
                            if (renderPdfPage == null || rendered >= 6)
                            {
                                output.AppendLine($"Trang {page}: phần hình chưa được đọc.");
                                batch.MediaWarnings.Add($"{name} · trang {page} (không gửi được ảnh trang)");
                                continue;
                            }
                            try
                            {
                                rendered++;
                                var image = await renderPdfPage(bytes, page, ct).ConfigureAwait(false);
                                if (string.IsNullOrWhiteSpace(image)) throw new InvalidDataException("PDF render returned no image.");
                                batch.Media.Add(new AiFileAttachment { Name = $"{name} · trang {page}",
                                    MimeType = "image/png", Base64 = image });
                                output.AppendLine($"Trang {page}: có bản ảnh để đọc nếu được đính kèm vào yêu cầu.");
                            }
                            catch (Exception ex) when (!ct.IsCancellationRequested && !(ex is OutOfMemoryException))
                            {
                                batch.PdfRenderFailed = true;
                                output.AppendLine($"Trang {page}: không kết xuất được ảnh.");
                                batch.MediaWarnings.Add($"{name} · trang {page} (lỗi kết xuất ảnh)");
                            }
                        }
                        if (page <= pdf.NumberOfPages)
                        {
                            batch.MediaWarnings.Add($"{name} · trang {page}–{pdf.NumberOfPages} (vượt ngân sách trích xuất)");
                            output.AppendLine($"Chỉ đọc {page - 1}/{pdf.NumberOfPages} trang.");
                        }
                    }
                    else if (ext == ".docx") ReadWord(bytes, output, remaining);
                    else if (ext == ".xlsx") ReadExcel(bytes, output, remaining);
                    else if (ext == ".csv" || ext == ".tsv" || ext == ".txt")
                    {
                        var text = (file.TextContent ?? new UTF8Encoding(false, true).GetString(bytes)).TrimStart('\uFEFF');
                        if (ext == ".txt") output.Append(text);
                        else ReadDelimited(text, ext == ".csv" ? ',' : '\t', output, remaining);
                    }
                    else
                    {
                        context.AppendLine(ext == ".doc" || ext == ".xls"
                            ? "Định dạng cũ. Hãy mở trong Office hoặc lưu thành DOCX/XLSX."
                            : "Định dạng đính kèm chưa hỗ trợ.");
                    }
                    if (output.Length > 0)
                    {
                        if (mime != "application/pdf" && ext != ".pdf") batch.HasText = true;
                        var count = Math.Min(output.Length, remaining);
                        context.AppendLine(output.ToString(0, count));
                        remaining -= count;
                        if (count < output.Length) context.AppendLine("Chỉ đọc một phần vì đạt giới hạn ngữ cảnh.");
                    }
                }
                catch (Exception ex) when (!ct.IsCancellationRequested && !(ex is OutOfMemoryException))
                {
                    var reason = ex is UglyToad.PdfPig.Exceptions.PdfDocumentEncryptedException
                        ? "PDF có mật khẩu." : "Không đọc được nội dung tệp. Kiểm tra định dạng hoặc tệp bị lỗi.";
                    context.AppendLine(reason);
                    batch.MediaWarnings.Add(name + " (" + reason + ")");
                }
            }
            batch.Context = context.ToString();
            return batch;
        }

        private static void ReadDelimited(string text, char delimiter, StringBuilder output, int limit)
        {
            var row = new List<string>();
            var field = new StringBuilder();
            var quoted = false;
            var rowNumber = 0;
            for (var i = 0; i <= text.Length; i++)
            {
                if (output.Length >= limit || field.Length >= limit)
                {
                    output.AppendLine("Dữ liệu phân cách còn phần chưa đọc.");
                    break;
                }
                var eof = i == text.Length;
                var ch = eof ? '\n' : text[i];
                if (!eof && ch == '"' && (quoted || field.Length == 0))
                {
                    if (quoted && i + 1 < text.Length && text[i + 1] == '"')
                    {
                        field.Append('"');
                        i++;
                    }
                    else quoted = !quoted;
                }
                else if (eof || (!quoted && (ch == delimiter || ch == '\r' || ch == '\n')))
                {
                    if (eof && row.Count == 0 && field.Length == 0) break;
                    row.Add(field.ToString());
                    field.Clear();
                    if (!eof && ch == delimiter) continue;
                    if (ch == '\r' && i + 1 < text.Length && text[i + 1] == '\n') i++;
                    output.AppendLine($"Hàng {++rowNumber}: {JsonSerializer.Serialize(row)}");
                    row.Clear();
                }
                else field.Append(ch);
            }
        }

        private static void ReadWord(byte[] bytes, StringBuilder output, int limit)
        {
            using var stream = new MemoryStream(bytes, false);
            using var document = WordprocessingDocument.Open(stream, false);
            var body = document.MainDocumentPart?.Document.Body;
            if (body == null) return;
            var number = 0;
            foreach (var block in body.ChildElements)
            {
                if (output.Length >= limit) break;
                if (block is W.Paragraph paragraph) output.AppendLine($"Đoạn {++number}: {paragraph.InnerText}");
                if (block is W.Table table)
                    foreach (var row in table.Elements<W.TableRow>())
                    {
                        if (output.Length >= limit) break;
                        output.AppendLine(string.Join(" | ", row.Elements<W.TableCell>().Select(cell => cell.InnerText)));
                    }
            }
            if (output.Length >= limit) output.AppendLine("Nội dung DOCX còn phần chưa đọc.");
        }

        private static void ReadExcel(byte[] bytes, StringBuilder output, int limit)
        {
            using var stream = new MemoryStream(bytes, false);
            using var document = SpreadsheetDocument.Open(stream, false);
            var workbook = document.WorkbookPart;
            var shared = workbook?.SharedStringTablePart?.SharedStringTable?.Elements<S.SharedStringItem>().ToArray()
                ?? Array.Empty<S.SharedStringItem>();
            var sheets = workbook?.Workbook.Sheets;
            if (workbook == null || sheets == null) return;
            foreach (var sheet in sheets.Elements<S.Sheet>())
            {
                if (output.Length >= limit) break;
                if (sheet.Id?.Value == null || !(workbook.GetPartById(sheet.Id.Value) is WorksheetPart part)) continue;
                output.AppendLine("Sheet: " + sheet.Name);
                foreach (var row in part.Worksheet.Descendants<S.Row>())
                {
                    if (output.Length >= limit) break;
                    foreach (var cell in row.Elements<S.Cell>())
                    {
                        var value = cell.CellValue?.Text ?? cell.InlineString?.InnerText ?? "";
                        if (cell.DataType?.Value == S.CellValues.SharedString &&
                            int.TryParse(value, out var index) && index >= 0 && index < shared.Length)
                            value = shared[index].InnerText;
                        if (value.Length == 0 && cell.CellFormula == null) continue;
                        output.Append($"{cell.CellReference}: {value}");
                        if (cell.CellFormula != null) output.Append($" (công thức: ={cell.CellFormula.Text})");
                        output.Append(" | ");
                        if (output.Length >= limit) break;
                    }
                    output.AppendLine();
                }
            }
            if (output.Length >= limit) output.AppendLine("Nội dung XLSX còn phần chưa đọc.");
        }
    }
}
