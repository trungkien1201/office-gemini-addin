using System;
using System.Collections.Generic;
using System.Text.Json;
using AiOffice.Core.Teacher.Db;

namespace AiOffice.Core.Teacher.Catalog
{
    /// <summary>
    /// Validates lesson catalog integrity: integer bounds, evidence pages, ordering, and inclusive overlaps.
    /// </summary>
    public static class LessonCatalogQa
    {
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true
        };

        public static CatalogQaResult Validate(IReadOnlyList<CatalogLessonRecord>? lessons, int pageCount = 0)
        {
            if (lessons == null || lessons.Count == 0)
            {
                return ValidateEntries(Array.Empty<LessonQaEntry>(), pageCount);
            }

            var entries = new List<LessonQaEntry>(lessons.Count);
            foreach (var l in lessons)
            {
                var hasEv = false;
                double? evPage = null;
                if (!string.IsNullOrWhiteSpace(l.EvidenceJson))
                {
                    try
                    {
                        using var doc = JsonDocument.Parse(l.EvidenceJson!);
                        if (doc.RootElement.ValueKind == JsonValueKind.Object)
                        {
                            hasEv = true;
                            if (doc.RootElement.TryGetProperty("pageNumber", out var pEl) ||
                                doc.RootElement.TryGetProperty("page_number", out pEl))
                            {
                                if (pEl.ValueKind == JsonValueKind.Number && pEl.TryGetDouble(out var pNum))
                                {
                                    evPage = pNum;
                                }
                                else if (pEl.ValueKind == JsonValueKind.String && double.TryParse(pEl.GetString(), out var pStrNum))
                                {
                                    evPage = pStrNum;
                                }
                            }
                        }
                    }
                    catch
                    {
                        // Malformed evidence JSON treated as no structured evidence.
                    }
                }

                entries.Add(new LessonQaEntry
                {
                    Title = l.Title,
                    NormalizedTitle = l.NormalizedTitle,
                    LessonNumber = l.LessonNumber,
                    StartPage = l.StartPage,
                    EndPage = l.EndPage,
                    Confidence = l.Confidence,
                    HasEvidence = hasEv,
                    EvidencePageNumber = evPage
                });
            }

            return ValidateEntries(entries, pageCount);
        }

        public static CatalogQaResult Validate(IReadOnlyList<LessonCandidate>? candidates, int pageCount = 0)
        {
            if (candidates == null || candidates.Count == 0)
            {
                return ValidateEntries(Array.Empty<LessonQaEntry>(), pageCount);
            }

            var entries = new List<LessonQaEntry>(candidates.Count);
            foreach (var c in candidates)
            {
                entries.Add(new LessonQaEntry
                {
                    Title = c.Title,
                    NormalizedTitle = c.NormalizedTitle,
                    LessonNumber = c.LessonNumber,
                    StartPage = c.StartPage,
                    EndPage = c.EndPage,
                    Confidence = c.Confidence,
                    HasEvidence = c.Evidence != null,
                    EvidencePageNumber = c.Evidence?.PageNumber
                });
            }

            return ValidateEntries(entries, pageCount);
        }

        public static CatalogQaResult ValidateEntries(IReadOnlyList<LessonQaEntry>? entries, int pageCount = 0)
        {
            var result = new CatalogQaResult
            {
                Stats = new CatalogQaStats
                {
                    TotalLessons = entries?.Count ?? 0,
                    PageCount = pageCount
                }
            };

            if (entries == null || entries.Count == 0)
            {
                result.IsValid = false;
                result.FatalErrors.Add(new CatalogQaIssue
                {
                    Code = "NO_LESSONS_DETECTED",
                    Message = "Không phát hiện được bài học nào trong giáo trình."
                });
                return result;
            }

            var seenNumbers = new Dictionary<int, string>();
            var seenTitles = new Dictionary<string, string>(StringComparer.Ordinal);

            for (var i = 0; i < entries.Count; i++)
            {
                var entry = entries[i];
                var rawTitle = (entry.Title ?? string.Empty).Trim();
                var normTitle = !string.IsNullOrWhiteSpace(entry.NormalizedTitle)
                    ? entry.NormalizedTitle!.Trim()
                    : (!string.IsNullOrEmpty(rawTitle) ? TeacherUtils.NormalizeLessonTitle(rawTitle) : string.Empty);

                if (string.IsNullOrEmpty(rawTitle))
                {
                    result.FatalErrors.Add(new CatalogQaIssue
                    {
                        Code = "EMPTY_TITLE",
                        Message = $"Bài học ở chỉ mục {i} không có tiêu đề hợp lệ."
                    });
                }

                var start = entry.StartPage;
                var end = entry.EndPage;
                var startIsInt = IsValidInteger(start) && start >= 1;
                var endIsInt = IsValidInteger(end) && end >= start;

                if (!startIsInt)
                {
                    result.FatalErrors.Add(new CatalogQaIssue
                    {
                        Code = "INVALID_PAGE_RANGE",
                        Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có start_page không hợp lệ: {start}"
                    });
                }

                if (!endIsInt)
                {
                    result.FatalErrors.Add(new CatalogQaIssue
                    {
                        Code = "INVALID_PAGE_RANGE",
                        Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có end_page ({end}) nhỏ hơn start_page ({start}) hoặc không phải số nguyên"
                    });
                }

                if (pageCount > 0)
                {
                    if (start > pageCount)
                    {
                        result.FatalErrors.Add(new CatalogQaIssue
                        {
                            Code = "PAGE_OUT_OF_BOUNDS",
                            Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có start_page ({start}) vượt quá tổng số trang ({pageCount})"
                        });
                    }
                    if (end > pageCount)
                    {
                        result.FatalErrors.Add(new CatalogQaIssue
                        {
                            Code = "PAGE_OUT_OF_BOUNDS",
                            Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có end_page ({end}) vượt quá tổng số trang ({pageCount})"
                        });
                    }
                }

                if (entry.Confidence.HasValue)
                {
                    var conf = entry.Confidence.Value;
                    if (double.IsNaN(conf) || conf < 0.0 || conf > 1.0)
                    {
                        result.FatalErrors.Add(new CatalogQaIssue
                        {
                            Code = "INVALID_CONFIDENCE",
                            Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có độ tin cậy không hợp lệ: {conf}"
                        });
                    }
                    else if (conf < 0.60)
                    {
                        result.Warnings.Add(new CatalogQaIssue
                        {
                            Code = "LOW_CONFIDENCE",
                            Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' có độ tin cậy thấp: {conf}"
                        });
                    }
                }

                if (!entry.HasEvidence)
                {
                    result.Warnings.Add(new CatalogQaIssue
                    {
                        Code = "NO_EVIDENCE",
                        Message = $"Bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' không có thông tin bằng chứng phát hiện."
                    });
                }
                else if (entry.EvidencePageNumber.HasValue)
                {
                    var evPage = entry.EvidencePageNumber.Value;
                    if (!IsValidInteger(evPage) || evPage < 1 || (pageCount > 0 && evPage > pageCount))
                    {
                        result.FatalErrors.Add(new CatalogQaIssue
                        {
                            Code = "INVALID_EVIDENCE_PAGE",
                            Message = $"Bằng chứng bài '{(string.IsNullOrEmpty(rawTitle) ? i.ToString() : rawTitle)}' chỉ tới trang ({evPage}) không hợp lệ (phải là số nguyên 1..{(pageCount > 0 ? pageCount.ToString() : "max")})."
                        });
                    }
                }

                if (entry.LessonNumber.HasValue)
                {
                    if (seenNumbers.TryGetValue(entry.LessonNumber.Value, out var prevTitle))
                    {
                        result.Warnings.Add(new CatalogQaIssue
                        {
                            Code = "DUPLICATE_LESSON",
                            Message = $"Số bài '{entry.LessonNumber.Value}' xuất hiện nhiều lần ('{prevTitle}' và '{rawTitle}')"
                        });
                    }
                    else
                    {
                        seenNumbers[entry.LessonNumber.Value] = rawTitle;
                    }
                }

                if (!string.IsNullOrEmpty(normTitle))
                {
                    if (seenTitles.ContainsKey(normTitle))
                    {
                        result.Warnings.Add(new CatalogQaIssue
                        {
                            Code = "DUPLICATE_LESSON",
                            Message = $"Tiêu đề bài '{rawTitle}' bị trùng lặp với bài trước đó."
                        });
                    }
                    else
                    {
                        seenTitles[normTitle] = rawTitle;
                    }
                }

                if (i > 0)
                {
                    var prev = entries[i - 1];
                    if (start < prev.StartPage)
                    {
                        result.Warnings.Add(new CatalogQaIssue
                        {
                            Code = "OUT_OF_ORDER",
                            Message = $"Bài '{rawTitle}' (trang {start}) xuất hiện trước bài '{prev.Title}' (trang {prev.StartPage})"
                        });
                    }

                    if (start <= prev.EndPage)
                    {
                        result.Warnings.Add(new CatalogQaIssue
                        {
                            Code = "OVERLAPPING_LESSONS",
                            Message = $"Bài '{rawTitle}' (bắt đầu trang {start}) chồng lấn với bài trước '{prev.Title}' (kết thúc trang {prev.EndPage})"
                        });
                    }
                }
            }

            result.IsValid = result.FatalErrors.Count == 0;
            return result;
        }

        private static bool IsValidInteger(double value)
        {
            return !double.IsNaN(value) && !double.IsInfinity(value) && Math.Floor(value) == value;
        }
    }
}
