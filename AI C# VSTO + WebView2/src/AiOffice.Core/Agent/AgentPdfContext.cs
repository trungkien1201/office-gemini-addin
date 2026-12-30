using System;
using System.Collections.Generic;
using System.Text;
using AiOffice.Core.Gateway;
using AiOffice.Core.Teacher.Textbooks;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Exceptions;

namespace AiOffice.Core.Agent
{
    internal static class AgentPdfContext
    {
        internal static string? Build(IEnumerable<AiFileAttachment>? files, out bool hasText)
        {
            hasText = false;
            if (files == null) return null;
            var context = new StringBuilder();
            var remaining = 16000;
            var count = 0;
            foreach (var file in files)
            {
                if (!string.Equals(file.MimeType, "application/pdf", StringComparison.OrdinalIgnoreCase)) continue;
                if (count++ >= 4)
                {
                    context.AppendLine("Bản trích chữ cục bộ giới hạn 4 PDF.");
                    break;
                }
                context.AppendLine("PDF đính kèm #" + count);
                var data = file.Base64 ?? "";
                if (data.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
                    data = data.Substring(data.IndexOf(',') + 1);
                if (data.Length == 0 || data.Length > 20 * 1024 * 1024)
                {
                    context.AppendLine("Dữ liệu không có hoặc vượt giới hạn trích chữ cục bộ.");
                    continue;
                }

                try
                {
                    using var pdf = PdfDocument.Open(Convert.FromBase64String(data));
                    context.AppendLine("Tổng số trang: " + pdf.NumberOfPages);
                    var pages = Math.Min(pdf.NumberOfPages, 12);
                    for (var page = 1; page <= pages && remaining > 0; page++)
                    {
                        var parsed = TextbookPdfExtractor.ExtractPageText(pdf.GetPage(page), page, extractPrimaryImage: false);
                        var value = parsed.NormalizedText ?? "";
                        if (string.IsNullOrWhiteSpace(value))
                        {
                            context.AppendLine($"[Trang {page}] Không trích được chữ; có thể cần đọc ảnh hoặc OCR.");
                            continue;
                        }
                        hasText = true;
                        var take = Math.Min(remaining, value.Length);
                        context.AppendLine($"[Trang {page}]");
                        context.AppendLine(value.Substring(0, take));
                        remaining -= take;
                    }
                    if (pages < pdf.NumberOfPages || remaining == 0)
                        context.AppendLine("Văn bản trích cục bộ chỉ là một phần của tệp.");
                }
                catch (PdfDocumentEncryptedException)
                {
                    context.AppendLine("PDF có mật khẩu, không trích được chữ.");
                }
                catch (Exception ex) when (!(ex is OutOfMemoryException))
                {
                    context.AppendLine("Không trích được chữ cục bộ từ PDF này.");
                }
            }
            return context.Length == 0 ? null : context.ToString();
        }
    }
}
