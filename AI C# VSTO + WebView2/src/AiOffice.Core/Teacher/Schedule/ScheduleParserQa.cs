using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Deterministic QA validator for parsed weekly schedules: validates period continuity per day,
    /// empty titles, duplicate periods/items, date consistency, suspicious rows, and computes
    /// overall confidence score and summary diagnostics.
    /// Port of src/teacher/schedule-parser/scheduleParserQa.js.
    /// </summary>
    public static class ScheduleParserQa
    {
        private static readonly Regex RegexIsoDate = new Regex(@"^\d{4}-\d{2}-\d{2}$", RegexOptions.Compiled);
        private static readonly Regex RegexActivityLeak = new Regex(@"hoạt\s*động\s*(?:của\s*)?(?:gv|giáo\s*viên|hs|học\s*sinh)|tiến\s*trình\s*dạy\s*học", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexPunctuationOnly = new Regex(@"^[\p{P}\p{S}\s]+$", RegexOptions.Compiled);

        private static readonly HashSet<string> StructuralPenaltyCodes = new HashSet<string>(StringComparer.Ordinal)
        {
            "PERIOD_CONTINUITY_GAP",
            "DUPLICATE_PERIOD",
            "DUPLICATE_SCHEDULE_ITEM",
            "LESSON_TITLE_MISSING",
            "DAY_DATE_MISMATCH",
            "INVALID_DATE",
            "SUSPICIOUS_ROW"
        };

        public static ScheduleQaReport Validate(ScheduleParseResult result)
        {
            if (result == null) throw new ArgumentNullException(nameof(result));

            var report = Validate(result.Items, result.Schedule);
            result.QaReport = report;
            result.TotalItems = report.Stats.TotalItems;
            result.SpecialistItems = report.Stats.SpecialistItems;
            result.ProcessableItems = report.Stats.ProcessableItems;
            result.DailyCounts = BuildDailyCounts(result.Items);

            if (result.Diagnostics != null)
            {
                result.Diagnostics.TotalRows = report.Stats.TotalItems;
                result.Diagnostics.SpecialistSkipped = report.Stats.SpecialistItems;
                result.Diagnostics.ProcessableCount = report.Stats.ProcessableItems;
                result.Diagnostics.DailyDistribution = new Dictionary<string, int>(result.DailyCounts, StringComparer.Ordinal);
            }

            var combinedIssues = new List<ScheduleIssue>();
            combinedIssues.AddRange(report.FatalErrors);
            combinedIssues.AddRange(report.Warnings);
            result.Issues = combinedIssues;
            result.Success = report.IsValid;

            return report;
        }

        public static ScheduleQaReport Validate(IEnumerable<ScheduleItemV2>? items, ScheduleMetadata? schedule = null)
        {
            var itemList = items != null ? items.Where(i => i != null).ToList() : new List<ScheduleItemV2>();
            var sched = schedule ?? new ScheduleMetadata();
            var fatalErrors = new List<ScheduleIssue>();
            var warnings = new List<ScheduleIssue>();

            // Propagate schedule-level warnings
            if (sched.Warnings != null)
            {
                foreach (var w in sched.Warnings)
                {
                    if (w == null) continue;
                    if (!warnings.Any(existing => string.Equals(existing.Code, w.Code, StringComparison.Ordinal)))
                    {
                        warnings.Add(new ScheduleIssue
                        {
                            Code = w.Code,
                            Message = w.Message,
                            Severity = string.IsNullOrWhiteSpace(w.Severity) ? "warning" : w.Severity
                        });
                    }
                }
            }

            // Week number validation
            if (sched.WeekNumber.HasValue)
            {
                if (sched.WeekNumber.Value < 1 || sched.WeekNumber.Value > 60)
                {
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "INVALID_WEEK_NUMBER",
                        Severity = "warning",
                        Message = $"Số tuần không hợp lệ: {sched.WeekNumber.Value} (chỉ chấp nhận từ 1 đến 60)."
                    });
                }
            }
            else
            {
                warnings.Add(new ScheduleIssue
                {
                    Code = "WEEK_NUMBER_UNKNOWN",
                    Severity = "warning",
                    Message = "Chưa xác định được số tuần trong kế hoạch dạy học."
                });
            }

            if (itemList.Count == 0)
            {
                fatalErrors.Add(new ScheduleIssue
                {
                    Code = "NO_SCHEDULE_ITEMS",
                    Severity = "error",
                    Message = "Không tìm thấy tiết dạy nào trong bảng kế hoạch dạy học."
                });

                return new ScheduleQaReport
                {
                    IsValid = false,
                    FatalErrors = fatalErrors,
                    Errors = new List<ScheduleIssue>(fatalErrors),
                    Warnings = warnings,
                    ConfidenceScore = 0.0,
                    Stats = new ScheduleQaStats
                    {
                        TotalItems = 0,
                        SpecialistItems = 0,
                        ProcessableItems = 0,
                        ReviewItems = 0,
                        AverageConfidence = 0.0
                    }
                };
            }

            var specialistCount = 0;
            var reviewRows = new HashSet<int>();
            var seenItems = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var seenDayPeriods = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var periodsByDay = new Dictionary<string, SortedSet<int>>(StringComparer.Ordinal);
            var confidenceSum = 0.0;

            var schedStart = sched.StartDate ?? string.Empty;
            var schedEnd = sched.EndDate ?? string.Empty;
            var hasValidSchedRange = RegexIsoDate.IsMatch(schedStart) && RegexIsoDate.IsMatch(schedEnd);

            for (var i = 0; i < itemList.Count; i++)
            {
                var item = itemList[i];
                var periodNumber = item.SchedulePeriod;
                var subject = !string.IsNullOrWhiteSpace(item.CanonicalSubject) ? item.CanonicalSubject : item.OriginalSubject;
                var lessonTitle = !string.IsNullOrWhiteSpace(item.NormalizedLessonTitle) ? item.NormalizedLessonTitle : item.OriginalLessonTitle;
                var isSpecialist = item.IsSpecialist ||
                                   string.Equals(item.TeacherOwnership, "specialist", StringComparison.OrdinalIgnoreCase) ||
                                   string.Equals(item.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase);
                var date = item.TeachingDate ?? string.Empty;
                var dayOfWeek = item.DayOfWeek ?? string.Empty;
                var parseConfidence = item.ParseConfidence;
                confidenceSum += parseConfidence;

                // 1. FATAL: INVALID_PERIOD_NUMBER
                if (periodNumber <= 0)
                {
                    fatalErrors.Add(new ScheduleIssue
                    {
                        Code = "INVALID_PERIOD_NUMBER",
                        Severity = "error",
                        RowIndex = i,
                        Message = $"Tiết học ở dòng {i + 1} có số tiết không hợp lệ: {periodNumber}"
                    });
                }

                // 2. FATAL: EMPTY_SUBJECT
                if (string.IsNullOrWhiteSpace(subject))
                {
                    fatalErrors.Add(new ScheduleIssue
                    {
                        Code = "EMPTY_SUBJECT",
                        Severity = "error",
                        RowIndex = i,
                        Message = $"Tiết học ở dòng {i + 1} có môn học để trống."
                    });
                }

                // 3. Specialist vs empty lesson title check
                if (isSpecialist)
                {
                    specialistCount++;
                }
                else if (string.IsNullOrWhiteSpace(lessonTitle))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "LESSON_TITLE_MISSING",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}' chưa có tên bài dạy."
                    });
                }

                // 4. Date & day warnings
                var itemWarnings = item.Warnings ?? new List<string>();
                if (itemWarnings.Contains("INVALID_DATE") || (item.DateInfo != null && item.DateInfo.InvalidDate))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "INVALID_DATE",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}' có ngày lịch không hợp lệ."
                    });
                }

                if (itemWarnings.Contains("DAY_DATE_MISMATCH") || ScheduleRowNormalizer.HasDayDateMismatch(dayOfWeek, item.DateInfo))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "DAY_DATE_MISMATCH",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}': Thứ ({dayOfWeek}) và Ngày ({date}) không khớp theo lịch thực tế."
                    });
                }

                if (string.IsNullOrWhiteSpace(date))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "DATE_MISSING",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}' chưa xác định được ngày học."
                    });
                    if (itemWarnings.Contains("DATE_YEAR_UNKNOWN") ||
                        (item.DateInfo != null && !item.DateInfo.YearKnown && !string.IsNullOrWhiteSpace(item.DateInfo.RawDate)))
                    {
                        warnings.Add(new ScheduleIssue
                        {
                            Code = "DATE_YEAR_UNKNOWN",
                            Severity = "warning",
                            RowIndex = i,
                            Message = $"Tiết {periodNumber} ngày '{item.DateInfo?.RawDate ?? date}' chưa xác định được năm học."
                        });
                    }
                }
                else if (item.DateInfo != null && !item.DateInfo.YearKnown)
                {
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "DATE_YEAR_UNKNOWN",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} ngày '{date}' chưa xác định được năm học."
                    });
                }

                if (string.IsNullOrWhiteSpace(dayOfWeek))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "DAY_MISSING",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}' chưa xác định được thứ trong tuần."
                    });
                }

                if (parseConfidence < 0.75)
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "LOW_PARSE_CONFIDENCE",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Tiết {periodNumber} môn '{subject}' có độ tin cậy trích xuất thấp ({parseConfidence.ToString("0.00", CultureInfo.InvariantCulture)})."
                    });
                }

                // 5. Date outside schedule range
                if (hasValidSchedRange && !string.IsNullOrEmpty(date) && RegexIsoDate.IsMatch(date))
                {
                    if (string.CompareOrdinal(date, schedStart) < 0 || string.CompareOrdinal(date, schedEnd) > 0)
                    {
                        reviewRows.Add(i);
                        warnings.Add(new ScheduleIssue
                        {
                            Code = "DATE_OUTSIDE_SCHEDULE_RANGE",
                            Severity = "warning",
                            RowIndex = i,
                            Message = $"Ngày {date} nằm ngoài khoảng thời gian tuần ({schedStart} đến {schedEnd})."
                        });
                    }
                }

                // 6. Duplicate schedule item & duplicate period per day
                var dedupKey = $"{date}_{dayOfWeek}_{periodNumber}_{subject}_{lessonTitle}".ToLowerInvariant();
                if (!seenItems.Add(dedupKey))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "DUPLICATE_SCHEDULE_ITEM",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Trùng lặp tiết dạy: {dayOfWeek} tiết {periodNumber} môn '{subject}' - '{lessonTitle}'."
                    });
                }

                var dayKey = !string.IsNullOrWhiteSpace(dayOfWeek) ? dayOfWeek : date;
                if (!string.IsNullOrWhiteSpace(dayKey) && periodNumber > 0)
                {
                    var periodKey = $"{dayKey}|{date}|{periodNumber}";
                    if (!seenDayPeriods.Add(periodKey))
                    {
                        reviewRows.Add(i);
                        warnings.Add(new ScheduleIssue
                        {
                            Code = "DUPLICATE_PERIOD",
                            Severity = "warning",
                            RowIndex = i,
                            Message = $"Trùng số tiết {periodNumber} trong ngày {dayKey}."
                        });
                    }

                    if (!periodsByDay.TryGetValue(dayKey, out var periodSet))
                    {
                        periodSet = new SortedSet<int>();
                        periodsByDay[dayKey] = periodSet;
                    }
                    if (periodNumber <= 10)
                    {
                        periodSet.Add(periodNumber);
                    }
                }

                // 7. Suspicious rows
                if (IsSuspiciousRow(periodNumber, subject, item.OriginalLessonTitle, isSpecialist))
                {
                    reviewRows.Add(i);
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "SUSPICIOUS_ROW",
                        Severity = "warning",
                        RowIndex = i,
                        Message = $"Dòng {i + 1} ({dayOfWeek} tiết {periodNumber} - {subject}) có dấu hiệu bất thường cần kiểm tra lại."
                    });
                }
            }

            // 8. Period continuity validation per day (T1..T7 or 1..maxPeriod)
            var dailyPeriodGaps = new Dictionary<string, List<int>>(StringComparer.Ordinal);
            foreach (var kv in periodsByDay)
            {
                if (kv.Value.Count == 0) continue;
                var maxPeriod = kv.Value.Max;
                var missing = new List<int>();
                for (var p = 1; p <= maxPeriod; p++)
                {
                    if (!kv.Value.Contains(p))
                    {
                        missing.Add(p);
                    }
                }

                if (missing.Count > 0)
                {
                    dailyPeriodGaps[kv.Key] = missing;
                    warnings.Add(new ScheduleIssue
                    {
                        Code = "PERIOD_CONTINUITY_GAP",
                        Severity = "warning",
                        Message = $"Ngày {kv.Key} bị gián đoạn thứ tự tiết (thiếu tiết {string.Join(", ", missing)} trong dải T1..T{maxPeriod})."
                    });
                }
            }

            var avgConfidence = Math.Round(confidenceSum / itemList.Count, 2, MidpointRounding.AwayFromZero);
            var structuralWarnings = warnings.Count(w => StructuralPenaltyCodes.Contains(w.Code));
            var confidenceScore = avgConfidence - (fatalErrors.Count * 0.25) - (structuralWarnings * 0.05);
            if (fatalErrors.Count > 0)
            {
                confidenceScore = Math.Min(confidenceScore, 0.40);
            }
            confidenceScore = Math.Round(Math.Max(0.0, Math.Min(1.0, confidenceScore)), 2, MidpointRounding.AwayFromZero);

            return new ScheduleQaReport
            {
                IsValid = fatalErrors.Count == 0,
                FatalErrors = fatalErrors,
                Errors = new List<ScheduleIssue>(fatalErrors),
                Warnings = warnings,
                ConfidenceScore = confidenceScore,
                DailyPeriodGaps = dailyPeriodGaps,
                Stats = new ScheduleQaStats
                {
                    TotalItems = itemList.Count,
                    SpecialistItems = specialistCount,
                    ProcessableItems = itemList.Count - specialistCount,
                    ReviewItems = reviewRows.Count,
                    AverageConfidence = avgConfidence
                }
            };
        }

        public static ScheduleQaReport ValidateNormalizedRows(IEnumerable<NormalizedScheduleRow>? rows, ScheduleMetadata? schedule = null)
        {
            var items = new List<ScheduleItemV2>();
            if (rows != null)
            {
                var idx = 0;
                foreach (var r in rows)
                {
                    if (r == null) continue;
                    items.Add(new ScheduleItemV2
                    {
                        Id = (idx + 1).ToString(CultureInfo.InvariantCulture),
                        SourceRow = idx,
                        TeachingDate = r.Date ?? string.Empty,
                        DayOfWeek = r.DayOfWeek ?? string.Empty,
                        SchedulePeriod = r.PeriodNumber ?? 0,
                        OriginalSubject = r.Subject ?? string.Empty,
                        CanonicalSubject = r.Subject ?? string.Empty,
                        OriginalLessonTitle = r.LessonTitle ?? string.Empty,
                        NormalizedLessonTitle = r.LessonTitle ?? string.Empty,
                        LessonPart = r.LessonPart,
                        IsSpecialist = r.IsSpecialist,
                        TeacherOwnership = r.IsSpecialist ? "specialist" : "homeroom",
                        GenerationPolicy = r.IsSpecialist ? "SKIP_SPECIALIST" : "GENERATE",
                        ShouldGenerate = r.ShouldGenerate,
                        ParseConfidence = r.ParseConfidence,
                        Warnings = r.Warnings != null ? new List<string>(r.Warnings) : new List<string>(),
                        DateInfo = r.DateInfo
                    });
                    idx++;
                }
            }

            return Validate(items, schedule);
        }

        public static Dictionary<string, int> BuildDailyCounts(IEnumerable<ScheduleItemV2>? items)
        {
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            if (items == null) return counts;

            foreach (var item in items)
            {
                if (item == null) continue;
                var key = !string.IsNullOrWhiteSpace(item.DayOfWeek) ? item.DayOfWeek : "Khác";
                if (counts.TryGetValue(key, out var existing))
                {
                    counts[key] = existing + 1;
                }
                else
                {
                    counts[key] = 1;
                }
            }

            return counts;
        }

        private static bool IsSuspiciousRow(int periodNumber, string subject, string? originalTitle, bool isSpecialist)
        {
            if (periodNumber > 10) return true;
            if (!string.IsNullOrWhiteSpace(subject) && RegexActivityLeak.IsMatch(subject)) return true;
            if (!string.IsNullOrWhiteSpace(originalTitle) && RegexActivityLeak.IsMatch(originalTitle!)) return true;
            if (!isSpecialist && !string.IsNullOrWhiteSpace(originalTitle) && RegexPunctuationOnly.IsMatch(originalTitle!.Trim()))
            {
                return true;
            }
            return false;
        }
    }
}
