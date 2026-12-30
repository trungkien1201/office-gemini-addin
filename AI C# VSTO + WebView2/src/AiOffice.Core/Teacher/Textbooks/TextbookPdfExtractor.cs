using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;
using UglyToad.PdfPig.DocumentLayoutAnalysis.TextExtractor;
using UglyToad.PdfPig.Exceptions;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Disposable handle wrapping an opened and validated PdfPig document.
    /// </summary>
    public sealed class ValidatedPdfDocument : IDisposable
    {
        public PdfDocument Document { get; }
        public string PdfPath { get; }
        public int PageCount => Document.NumberOfPages;

        internal ValidatedPdfDocument(PdfDocument document, string pdfPath)
        {
            Document = document ?? throw new ArgumentNullException(nameof(document));
            PdfPath = pdfPath;
        }

        public void Dispose()
        {
            Document.Dispose();
        }
    }

    /// <summary>
    /// Validates PDF signatures/structure and extracts per-page text and embedded images using PdfPig.
    /// </summary>
    public static class TextbookPdfExtractor
    {
        private static readonly Regex CidArtifactRegex = new Regex(@"(?:cid:\d+|/G\d{2,})", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        public static ValidatedPdfDocument ValidatePdf(string? pdfPath)
        {
            if (string.IsNullOrWhiteSpace(pdfPath) || !File.Exists(pdfPath))
            {
                throw new TextbookException("TEXTBOOK_FILE_NOT_FOUND", $"Tệp PDF không tồn tại: {pdfPath}");
            }

            var fullPath = pdfPath!;
            var info = new FileInfo(fullPath);
            if (info.Length < 4)
            {
                throw new TextbookException("PDF_CORRUPT", "Tệp PDF có dung lượng không hợp lệ hoặc bị rỗng.");
            }

            var headerLen = (int)Math.Min(1024L, info.Length);
            var headerBuffer = new byte[headerLen];
            using (var fs = new FileStream(fullPath, FileMode.Open, FileAccess.Read, FileShare.Read))
            {
                var offset = 0;
                while (offset < headerLen)
                {
                    var read = fs.Read(headerBuffer, offset, headerLen - offset);
                    if (read <= 0) break;
                    offset += read;
                }
            }

            if (!TeacherUtils.ValidateFileSignature(headerBuffer, "pdf"))
            {
                throw new TextbookException("PDF_CORRUPT", "Tệp không có chữ ký PDF hợp lệ (%PDF).");
            }

            PdfDocument pdfDoc;
            try
            {
                pdfDoc = PdfDocument.Open(fullPath);
            }
            catch (PdfDocumentEncryptedException ex)
            {
                throw new TextbookException("PDF_PASSWORD_PROTECTED", "Tệp PDF có mật khẩu bảo vệ, không thể giải mã.", ex);
            }
            catch (Exception ex)
            {
                if (ex.Message.IndexOf("encrypt", StringComparison.OrdinalIgnoreCase) >= 0 ||
                    ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    throw new TextbookException("PDF_PASSWORD_PROTECTED", "Tệp PDF có mật khẩu bảo vệ, không thể giải mã.", ex);
                }

                throw new TextbookException("PDF_CORRUPT", $"Tệp PDF bị hỏng hoặc lỗi định dạng: {ex.Message}", ex);
            }

            if (pdfDoc.NumberOfPages <= 0)
            {
                pdfDoc.Dispose();
                throw new TextbookException("PDF_NO_PAGES", "Tệp PDF không có trang nào.");
            }

            return new ValidatedPdfDocument(pdfDoc, fullPath);
        }

        public static PdfPageExtractionResult ExtractPageText(ValidatedPdfDocument pdfDoc, int pageNumber, bool extractPrimaryImage = true)
        {
            if (pdfDoc == null) throw new ArgumentNullException(nameof(pdfDoc));
            try
            {
                var page = pdfDoc.Document.GetPage(pageNumber);
                return ExtractPageText(page, pageNumber, extractPrimaryImage);
            }
            catch (TextbookException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new TextbookException("PDF_TEXT_EXTRACTION_FAILED", $"Lỗi trích xuất văn bản trang {pageNumber}: {ex.Message}", ex);
            }
        }

        public static PdfPageExtractionResult ExtractPageText(Page page, int pageNumber, bool extractPrimaryImage = true)
        {
            if (page == null) throw new ArgumentNullException(nameof(page));

            try
            {
                string rawText;
                try
                {
                    rawText = ContentOrderTextExtractor.GetText(page) ?? string.Empty;
                    if (string.IsNullOrWhiteSpace(rawText) && !string.IsNullOrWhiteSpace(page.Text))
                    {
                        rawText = page.Text;
                    }
                }
                catch
                {
                    rawText = page.Text ?? string.Empty;
                }

                if (string.IsNullOrWhiteSpace(rawText) && page.Letters != null && page.Letters.Count > 0)
                {
                    rawText = string.Concat(page.Letters.Select(l => l.Value));
                }

                var normalizedText = TeacherUtils.NormalizeTextbookPageText(rawText);
                var hasGarbledText = DetectGarbledCidText(normalizedText);

                var imageCount = 0;
                ExtractedPdfImage? primaryImage = null;
                try
                {
                    imageCount = page.NumberOfImages;
                    if (extractPrimaryImage && imageCount > 0)
                    {
                        foreach (var img in page.GetImages())
                        {
                            primaryImage = TryExtractImage(img);
                            if (primaryImage != null) break;
                        }
                    }
                }
                catch
                {
                    // Embedded image metadata failures must not break text extraction.
                }

                return new PdfPageExtractionResult
                {
                    PageNumber = pageNumber,
                    RawText = rawText,
                    NormalizedText = normalizedText,
                    TextLength = normalizedText.Length,
                    HasText = normalizedText.Length > 0,
                    HasImages = imageCount > 0,
                    ImageCount = imageCount,
                    HasGarbledText = hasGarbledText,
                    PrimaryImage = primaryImage
                };
            }
            catch (Exception ex)
            {
                throw new TextbookException("PDF_TEXT_EXTRACTION_FAILED", $"Lỗi trích xuất văn bản trang {pageNumber}: {ex.Message}", ex);
            }
        }

        internal static bool DetectGarbledCidText(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return false;
            var trimmed = text!.Trim();
            if (CidArtifactRegex.IsMatch(trimmed)) return true;

            var total = trimmed.Length;
            var badChars = 0;
            var usableChars = 0;
            foreach (var ch in trimmed)
            {
                if (ch == '\uFFFD' || (ch >= '\uE000' && ch <= '\uF8FF'))
                {
                    badChars++;
                }
                else if (char.IsLetterOrDigit(ch))
                {
                    usableChars++;
                }
            }

            if (total > 0 && (double)badChars / total > 0.10) return true;
            if (total >= 20 && (double)usableChars / total < 0.35) return true;
            return false;
        }

        private static ExtractedPdfImage? TryExtractImage(IPdfImage img)
        {
            if (img == null) return null;

            if (img.TryGetPng(out var pngBytes) && pngBytes != null && pngBytes.Length > 0)
            {
                return new ExtractedPdfImage
                {
                    Bytes = pngBytes,
                    MimeType = "image/png",
                    Width = img.WidthInSamples,
                    Height = img.HeightInSamples
                };
            }

            var rawBytes = img.RawMemory.ToArray();
            if (rawBytes.Length >= 3 && rawBytes[0] == 0xFF && rawBytes[1] == 0xD8 && rawBytes[2] == 0xFF)
            {
                return new ExtractedPdfImage
                {
                    Bytes = rawBytes,
                    MimeType = "image/jpeg",
                    Width = img.WidthInSamples,
                    Height = img.HeightInSamples
                };
            }

            return null;
        }
    }
}
