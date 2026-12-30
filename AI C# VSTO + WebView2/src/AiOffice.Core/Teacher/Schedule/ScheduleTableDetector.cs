using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Scores tables in DOCX/HTML grids to distinguish weekly teaching schedules from
    /// detailed lesson activity tables. Supports both single-row and multi-row headers.
    /// Port of src/teacher/schedule-parser/scheduleTableDetector.js.
    /// </summary>
    public static class ScheduleTableDetector
    {
        public const int DefaultMaxHeaderScanRows = 8;

        private static readonly Regex RegexActGv = new Regex(@"hoạt\s*động\s*(?:của\s*)?gv|hoạt\s*động\s*(?:của\s*)?giáo\s*viên", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexActHs = new Regex(@"hoạt\s*động\s*(?:của\s*)?hs|hoạt\s*động\s*(?:của\s*)?học\s*sinh", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexProgress = new Regex(@"tiến\s*trình\s*(?:dạy\s*học|tiết\s*dạy)", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexActContent = new Regex(@"nội\s*dung\s*hoạt\s*động", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexColCombinedDayDate = new Regex(@"thứ\s*[\-\/]\s*ngày|thứ\-ngày", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColDay = new Regex(@"^thứ\b|^thứ\s*\/\s*ngày", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColDate = new Regex(@"^ngày\b|^ngày\s*tháng", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColPeriod = new Regex(@"^tiết\b|^tiết\s*học|^tiết\s*ppct|^buổi\s*\/\s*tiết", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColPpctOnly = new Regex(@"^tiết\s*(?:theo\s*)?ppct", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColSubject = new Regex(@"^môn\b|^môn\s*học", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColTitle = new Regex(@"tên\s*bài|bài\s*học|tên\s*bài\s*dạy|nội\s*dung", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexColAdjustment = new Regex(@"điều\s*chỉnh|nd\s*điều\s*chỉnh|ghi\s*chú", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexDataDay = new Regex(@"(?:^|\s)(?:thứ\s*(?:hai|ba|tư|năm|sáu|bảy|[2-7])|hai|ba|tư|năm|sáu|bảy)\s*\(?\d{1,2}[\/\-]\d{1,2}", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexDataLesson = new Regex(@"^bài\s*\d+|gvbm", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSingleDigit = new Regex(@"^\d{1,2}$", RegexOptions.Compiled);

        public static bool IsExplicitActivityHeader(IReadOnlyList<string>? row)
        {
            if (row == null || row.Count == 0) return false;
            var sb = new StringBuilder();
            for (var i = 0; i < row.Count; i++)
            {
                if (i > 0) sb.Append(' ');
                sb.Append((row[i] ?? string.Empty).Normalize(NormalizationForm.FormC).ToLowerInvariant().Trim());
            }
            var rowText = sb.ToString();

            var hasGv = RegexActGv.IsMatch(rowText);
            var hasHs = RegexActHs.IsMatch(rowText);
            if (hasGv && hasHs) return true;
            if (RegexProgress.IsMatch(rowText)) return true;
            if (RegexActContent.IsMatch(rowText) && (hasGv || hasHs)) return true;
            return false;
        }

        public static ScheduleTableScore ScoreScheduleTable(
            IReadOnlyList<IReadOnlyList<string>>? tableRows,
            int maxHeaderScanRows = DefaultMaxHeaderScanRows)
        {
            if (tableRows == null || tableRows.Count == 0)
            {
                return new ScheduleTableScore
                {
                    Score = -100,
                    IsScheduleTable = false,
                    HeaderRowIndex = -1,
                    HeaderEndRowIndex = -1,
                    ColumnMap = null
                };
            }

            var scanLimit = Math.Min(maxHeaderScanRows > 0 ? maxHeaderScanRows : DefaultMaxHeaderScanRows, tableRows.Count);

            for (var r = 0; r < scanLimit; r++)
            {
                if (IsExplicitActivityHeader(tableRows[r]))
                {
                    return new ScheduleTableScore
                    {
                        Score = -100,
                        IsScheduleTable = false,
                        HeaderRowIndex = -1,
                        HeaderEndRowIndex = -1,
                        ColumnMap = null
                    };
                }
            }

            var bestScore = -1;
            var bestHeaderIdx = -1;
            var bestHeaderEndIdx = -1;
            ScheduleColumnMap? bestColumnMap = null;

            for (var r = 0; r < scanLimit; r++)
            {
                var singleResult = EvaluateHeaderRows(tableRows, r, r);
                if (singleResult.Score <= 0)
                {
                    continue;
                }

                var chosenScore = singleResult.Score;
                var chosenEndIdx = r;
                var chosenMap = singleResult.Map;

                // Try extending across up to 2 consecutive header sub-rows (multi-row header)
                for (var endR = r + 1; endR < Math.Min(scanLimit, r + 3); endR++)
                {
                    var nextRow = tableRows[endR];
                    if (!IsHeaderContinuationCandidate(nextRow))
                    {
                        break;
                    }

                    var multiResult = EvaluateHeaderRows(tableRows, r, endR);
                    if (multiResult.Score > chosenScore)
                    {
                        chosenScore = multiResult.Score;
                        chosenEndIdx = endR;
                        chosenMap = multiResult.Map;
                    }
                    else
                    {
                        break;
                    }
                }

                if (chosenScore > bestScore)
                {
                    bestScore = chosenScore;
                    bestHeaderIdx = r;
                    bestHeaderEndIdx = chosenEndIdx;
                    bestColumnMap = chosenMap;
                }
            }

            var isScheduleTable = bestScore >= 8 &&
                                  bestColumnMap != null &&
                                  (bestColumnMap.SubjectCol >= 0 || bestColumnMap.TitleCol >= 0);

            return new ScheduleTableScore
            {
                Score = bestScore,
                IsScheduleTable = isScheduleTable,
                HeaderRowIndex = bestHeaderIdx,
                HeaderEndRowIndex = bestHeaderEndIdx,
                ColumnMap = bestColumnMap
            };
        }

        private static bool IsHeaderContinuationCandidate(IReadOnlyList<string>? row)
        {
            if (row == null || row.Count == 0) return false;
            var hasHeaderKeyword = false;

            for (var i = 0; i < row.Count; i++)
            {
                var t = (row[i] ?? string.Empty).Normalize(NormalizationForm.FormC).ToLowerInvariant().Trim();
                if (string.IsNullOrEmpty(t)) continue;

                if (RegexDataDay.IsMatch(t) || RegexDataLesson.IsMatch(t) || RegexSingleDigit.IsMatch(t))
                {
                    return false;
                }

                if (RegexColCombinedDayDate.IsMatch(t) ||
                    RegexColDay.IsMatch(t) ||
                    RegexColDate.IsMatch(t) ||
                    RegexColPeriod.IsMatch(t) ||
                    RegexColSubject.IsMatch(t) ||
                    RegexColTitle.IsMatch(t) ||
                    RegexColAdjustment.IsMatch(t))
                {
                    hasHeaderKeyword = true;
                }
            }

            return hasHeaderKeyword;
        }

        private static (int Score, ScheduleColumnMap Map) EvaluateHeaderRows(
            IReadOnlyList<IReadOnlyList<string>> tableRows,
            int startRow,
            int endRow)
        {
            var colMap = new ScheduleColumnMap();
            var score = 0;
            var hasCombinedBonus = false;
            var hasDayRole = false;
            var hasDateRole = false;
            var hasPeriodRole = false;
            var hasSubjectRole = false;
            var hasTitleRole = false;
            var hasAdjRole = false;

            for (var r = startRow; r <= endRow; r++)
            {
                var row = tableRows[r];
                if (row == null) continue;

                for (var idx = 0; idx < row.Count; idx++)
                {
                    var t = (row[idx] ?? string.Empty).Normalize(NormalizationForm.FormC).ToLowerInvariant().Trim();
                    if (string.IsNullOrEmpty(t)) continue;

                    if (RegexColCombinedDayDate.IsMatch(t))
                    {
                        colMap.DayCol = idx;
                        colMap.DateCol = idx;
                        colMap.CombinedDayDate = true;
                        if (!hasCombinedBonus && !hasDayRole && !hasDateRole)
                        {
                            score += 4;
                            hasCombinedBonus = true;
                        }
                    }
                    else if (RegexColDay.IsMatch(t))
                    {
                        if (colMap.CombinedDayDate && colMap.DayCol == idx)
                        {
                            colMap.CombinedDayDate = false;
                        }
                        colMap.DayCol = idx;
                        if (!hasDayRole)
                        {
                            score += hasCombinedBonus ? 0 : 3;
                            hasDayRole = true;
                        }
                    }
                    else if (RegexColDate.IsMatch(t))
                    {
                        if (colMap.CombinedDayDate)
                        {
                            colMap.CombinedDayDate = false;
                            score += 2;
                        }
                        else if (!hasDateRole)
                        {
                            score += hasCombinedBonus ? 2 : 3;
                        }
                        colMap.DateCol = idx;
                        hasDateRole = true;
                    }

                    if (RegexColPeriod.IsMatch(t))
                    {
                        if (colMap.PeriodCol < 0 || !RegexColPpctOnly.IsMatch(t))
                        {
                            colMap.PeriodCol = idx;
                        }
                        if (!hasPeriodRole)
                        {
                            score += 3;
                            hasPeriodRole = true;
                        }
                    }

                    if (RegexColSubject.IsMatch(t))
                    {
                        if (colMap.TitleCol == idx)
                        {
                            // Sub-header "Môn" overrides a broader parent header such as "Nội dung"
                            colMap.TitleCol = -1;
                            if (hasTitleRole)
                            {
                                score -= 3;
                                hasTitleRole = false;
                            }
                        }
                        colMap.SubjectCol = idx;
                        if (!hasSubjectRole)
                        {
                            score += 3;
                            hasSubjectRole = true;
                        }
                    }

                    if (RegexColTitle.IsMatch(t))
                    {
                        colMap.TitleCol = idx;
                        if (!hasTitleRole)
                        {
                            score += 3;
                            hasTitleRole = true;
                        }
                    }

                    if (RegexColAdjustment.IsMatch(t))
                    {
                        colMap.AdjustmentCol = idx;
                        if (!hasAdjRole)
                        {
                            score += 1;
                            hasAdjRole = true;
                        }
                    }
                }
            }

            return (score, colMap);
        }
    }
}
