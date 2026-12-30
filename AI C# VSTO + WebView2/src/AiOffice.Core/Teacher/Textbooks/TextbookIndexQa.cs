using System;
using System.Collections.Generic;
using System.IO;
using System.Text.Json;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Quality assurance checks for staged and committed textbook pages and FTS5 index parity.
    /// </summary>
    public static class TextbookIndexQa
    {
        public const int DefaultMinCharsPerUsablePage = 15;
        public const double DefaultMaxEmptyPageRatioForWarning = 0.50;
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };

        public static TextbookQaResult Validate(
            string textbookId,
            int expectedPageCount,
            TeacherDbContext db,
            TextbookQaOptions? options = null)
        {
            if (db == null) throw new ArgumentNullException(nameof(db));

            var minChars = options?.MinCharsPerUsablePage ?? DefaultMinCharsPerUsablePage;
            var maxEmptyRatio = options?.MaxEmptyPageRatioForWarning ?? DefaultMaxEmptyPageRatioForWarning;

            var result = new TextbookQaResult();
            if (expectedPageCount <= 0)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "ZERO_PAGES",
                    Message = "Số lượng trang SGK phải lớn hơn 0."
                });
            }

            var pages = db.GetTextbookPages(textbookId);

            if (pages.Count != expectedPageCount)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "DB_PAGE_COUNT_MISMATCH",
                    Message = $"Số lượng trang trong CSDL ({pages.Count}) không khớp với số trang PDF thực tế ({expectedPageCount})."
                });
            }

            var seenPages = new HashSet<int>();
            var isSequential = true;
            for (var i = 0; i < pages.Count; i++)
            {
                var pNum = pages[i].PageNumber;
                if (!seenPages.Add(pNum))
                {
                    result.FatalErrors.Add(new TextbookQaIssue
                    {
                        Code = "DUPLICATE_PAGE_NUMBER",
                        PageNumber = pNum,
                        Message = $"Trùng lặp số trang {pNum} trong CSDL."
                    });
                }

                if (pNum != i + 1)
                {
                    isSequential = false;
                }
            }

            if (!isSequential && pages.Count > 0)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "NON_SEQUENTIAL_PAGES",
                    Message = "Số trang trong CSDL không liên tục từ 1 đến N."
                });
            }

            var emptyCount = 0;
            var usableCount = 0;
            var nonEmptySearchableCount = 0;
            var hasOcrUnavailable = false;

            foreach (var page in pages)
            {
                var text = (!string.IsNullOrWhiteSpace(page.SearchableText) ? page.SearchableText : page.TextContent).Trim();
                var meta = ParseMetadata(page.MetadataJson);

                if (text.Length == 0)
                {
                    emptyCount++;
                    result.Warnings.Add(new TextbookQaIssue
                    {
                        Code = "EMPTY_PAGE",
                        PageNumber = page.PageNumber,
                        Message = $"Trang {page.PageNumber} không có văn bản."
                    });
                }
                else
                {
                    nonEmptySearchableCount++;
                    if (text.Length >= minChars)
                    {
                        usableCount++;
                    }
                    else
                    {
                        result.Warnings.Add(new TextbookQaIssue
                        {
                            Code = "LOW_TEXT_QUALITY",
                            PageNumber = page.PageNumber,
                            Message = $"Trang {page.PageNumber} có ít hơn {minChars} ký tự usable."
                        });
                    }
                }

                if (meta != null)
                {
                    if (meta.ImageRendered && !string.IsNullOrWhiteSpace(page.ImagePath) && !File.Exists(page.ImagePath))
                    {
                        result.Warnings.Add(new TextbookQaIssue
                        {
                            Code = "IMAGE_FILE_MISSING",
                            PageNumber = page.PageNumber,
                            Message = $"Tệp ảnh trang {page.PageNumber} không tồn tại trên đĩa."
                        });
                    }

                    if (meta.Warnings != null)
                    {
                        foreach (var w in meta.Warnings)
                        {
                            if (string.Equals(w, "OCR_UNAVAILABLE", StringComparison.OrdinalIgnoreCase))
                            {
                                hasOcrUnavailable = true;
                            }
                            result.Warnings.Add(new TextbookQaIssue
                            {
                                Code = w,
                                PageNumber = page.PageNumber
                            });
                        }
                    }
                }
            }

            if (pages.Count > 0 && usableCount == 0)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "NO_USABLE_TEXT",
                    Message = $"Không trích xuất được văn bản usable từ SGK (không trang nào đạt tối thiểu {minChars} ký tự)."
                });

                if (hasOcrUnavailable)
                {
                    result.FatalErrors.Add(new TextbookQaIssue
                    {
                        Code = "SCANNED_PDF_OCR_UNAVAILABLE",
                        Message = "SGK này là PDF scan/ảnh và cần OCR để đọc chữ, nhưng dịch vụ OCR hiện chưa khả dụng."
                    });
                }
            }
            else if (pages.Count > 0 && ((double)emptyCount / pages.Count) > maxEmptyRatio)
            {
                result.Warnings.Add(new TextbookQaIssue
                {
                    Code = "LOW_TEXT_COVERAGE",
                    Message = $"Tỷ lệ trang không có văn bản cao ({emptyCount}/{pages.Count} trang rỗng)."
                });
            }

            var ftsCount = db.CountTextbookFtsRows(textbookId);
            if (ftsCount != nonEmptySearchableCount)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "FTS_PAGE_MISMATCH",
                    Message = $"Số dòng FTS ({ftsCount}) không khớp với số trang có văn bản ({nonEmptySearchableCount})."
                });
            }

            result.IsValid = result.FatalErrors.Count == 0;
            return result;
        }

        public static TextbookQaResult ValidateStagedPages(
            IReadOnlyList<TextbookPageRecord> stagedPages,
            int expectedPageCount,
            TextbookQaOptions? options = null)
        {
            if (stagedPages == null) throw new ArgumentNullException(nameof(stagedPages));

            var minChars = options?.MinCharsPerUsablePage ?? DefaultMinCharsPerUsablePage;
            var result = new TextbookQaResult();

            if (expectedPageCount <= 0)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "ZERO_PAGES",
                    Message = "Số lượng trang SGK phải lớn hơn 0."
                });
            }

            if (stagedPages.Count != expectedPageCount)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "DB_PAGE_COUNT_MISMATCH",
                    Message = $"Số lượng trang trích xuất ({stagedPages.Count}) không khớp với tổng số trang ({expectedPageCount})."
                });
            }

            var usableCount = 0;
            var hasOcrUnavailable = false;

            foreach (var p in stagedPages)
            {
                var text = (!string.IsNullOrWhiteSpace(p.SearchableText) ? p.SearchableText : p.TextContent).Trim();
                if (text.Length == 0)
                {
                    result.Warnings.Add(new TextbookQaIssue
                    {
                        Code = "EMPTY_PAGE",
                        PageNumber = p.PageNumber
                    });
                }
                else if (text.Length >= minChars)
                {
                    usableCount++;
                }
                else
                {
                    result.Warnings.Add(new TextbookQaIssue
                    {
                        Code = "LOW_TEXT_QUALITY",
                        PageNumber = p.PageNumber
                    });
                }

                var meta = ParseMetadata(p.MetadataJson);
                if (meta?.Warnings != null && meta.Warnings.Contains("OCR_UNAVAILABLE"))
                {
                    hasOcrUnavailable = true;
                }
            }

            if (stagedPages.Count > 0 && usableCount == 0)
            {
                result.FatalErrors.Add(new TextbookQaIssue
                {
                    Code = "NO_USABLE_TEXT",
                    Message = $"Không trích xuất được văn bản usable từ SGK (không trang nào đạt tối thiểu {minChars} ký tự)."
                });

                if (hasOcrUnavailable)
                {
                    result.FatalErrors.Add(new TextbookQaIssue
                    {
                        Code = "SCANNED_PDF_OCR_UNAVAILABLE",
                        Message = "SGK này là PDF scan/ảnh và cần OCR để đọc chữ, nhưng dịch vụ OCR hiện chưa khả dụng."
                    });
                }
            }

            result.IsValid = result.FatalErrors.Count == 0;
            return result;
        }

        private static TextbookPageMetadata? ParseMetadata(string? json)
        {
            if (string.IsNullOrWhiteSpace(json)) return null;
            try
            {
                return JsonSerializer.Deserialize<TextbookPageMetadata>(json!, JsonOptions);
            }
            catch
            {
                return null;
            }
        }
    }
}
