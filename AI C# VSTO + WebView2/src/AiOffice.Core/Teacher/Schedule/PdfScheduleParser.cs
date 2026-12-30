using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Gateway;
using UglyToad.PdfPig;
using UglyToad.PdfPig.Content;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Parses PDF teaching schedules using UglyToad.PdfPig word/coordinate grouping
    /// with optional AI fallback via AiGatewayClient when heuristic extraction yields 0 rows.
    /// Port of src/teacher/schedule-parser/pdfScheduleParser.js.
    /// </summary>
    public static class PdfScheduleParser
    {
        private const double LineYTolerancePoints = 3.0;
        private const double ColumnXGapPoints = 14.0;
        private const int MaxAiPromptChars = 24000;

        private static readonly Regex RegexScheduleContext = new Regex(
            @"kế\s*hoạch\s*dạy\s*học|ke\s*hoach\s*day\s*hoc|thời\s*khóa\s*biểu|thoi\s*khoa\s*bieu|lịch\s*báo\s*giảng|lich\s*bao\s*giang|(?:tuần|tuan)\s*\d+",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexStopPlanSection = new Regex(
            @"^(?:kế\s*hoạch\s*bài\s*dạy|ke\s*hoach\s*bai\s*day|bài\s*soạn|bai\s*soan|bài\s*dạy\s*chi\s*tiết|bai\s*day\s*chi\s*tiet|giáo\s*án\s*chi\s*tiết|giao\s*an\s*chi\s*tiet)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexStopActivitySection = new Regex(
            @"^(?:hoạt\s*động\s*của\s*giáo\s*viên|hoat\s*dong\s*cua\s*giao\s*vien|hoạt\s*động\s*dạy\s*học|hoat\s*dong\s*day\s*hoc|tiến\s*trình\s*dạy\s*học|tien\s*trinh\s*day\s*hoc)\b",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexWeekInLine = new Regex(@"(?:tuần|tuan)\s*\d+", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexDayLinePrefix = new Regex(
            @"^((?:(?:thứ|thu)\s+(?:hai|ba|tư|tu|năm|nam|sáu|sau|bảy|bay|[2-7])|(?:thứ|thu)\s*[2-7]|chủ\s*nhật|chu\s*nhat|cn)|(?:hai|ba|tư|tu|năm|nam|sáu|sau|bảy|bay)(?=$|\s*[\(\|:\-–—]|\s+\d{1,2}[\/\-]))(?:\s*\(?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\)?)?",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexDelimitedRow = new Regex(
            @"^(?:(?:tiết|tiet)\s*)?(\d+)\s*[|\-–—:]\s*([^|\-–—:]+)\s*[|\-–—:]\s*(.+)$",
            RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private static readonly Regex RegexPeriodOnly = new Regex(@"^(?:(?:tiết|tiet)\s*)?(\d{1,2})$", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexJsonCodeFence = new Regex(@"```(?:json)?\s*([\s\S]*?)```", RegexOptions.IgnoreCase | RegexOptions.Compiled);

        private sealed class ExtractedPdfLine
        {
            public string Text { get; set; } = string.Empty;
            public int PageNumber { get; set; }
            public double Y { get; set; }
            public List<string> Segments { get; set; } = new List<string>();
        }

        public static Task<ScheduleParseResult> ParseFileAsync(
            string filePath,
            ScheduleParseOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                throw new ScheduleException("SCHEDULE_FILE_NOT_FOUND", $"Không tìm thấy tệp thời khóa biểu: {filePath}");
            }

            cancellationToken.ThrowIfCancellationRequested();
            var bytes = File.ReadAllBytes(filePath);
            return ParseAsync(bytes, options, cancellationToken);
        }

        public static ScheduleParseResult ParseHeuristic(byte[]? buffer, ScheduleParseOptions? options = null)
        {
            var opts = CloneWithoutAi(options);
            return ParseInternalAsync(buffer, opts, CancellationToken.None).GetAwaiter().GetResult();
        }

        public static Task<ScheduleParseResult> ParseAsync(
            byte[]? buffer,
            ScheduleParseOptions? options = null,
            CancellationToken cancellationToken = default)
        {
            return ParseInternalAsync(buffer, options ?? new ScheduleParseOptions(), cancellationToken);
        }

        private static async Task<ScheduleParseResult> ParseInternalAsync(
            byte[]? buffer,
            ScheduleParseOptions opts,
            CancellationToken cancellationToken)
        {
            var maxBufSize = opts.MaxInputBufferSize > 0 ? opts.MaxInputBufferSize : ScheduleParseOptions.DefaultMaxInputBufferBytes;
            if (buffer == null || buffer.Length == 0)
            {
                throw new ScheduleException("INVALID_BUFFER", "Dữ liệu tệp PDF không hợp lệ hoặc thiếu buffer.");
            }
            if (buffer.Length > maxBufSize)
            {
                throw new ScheduleException("FILE_TOO_LARGE", "Tệp PDF vượt quá kích thước an toàn tối đa (50MB).");
            }

            List<ExtractedPdfLine> allLines;
            int numPages;
            int totalTextLength;

            try
            {
                (allLines, numPages, totalTextLength) = ExtractLinesFromPdf(buffer);
            }
            catch (ScheduleException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new ScheduleException("PDF_PARSE_FAILED", "Tệp PDF không hợp lệ hoặc bị hỏng: " + ex.Message, ex);
            }

            if (totalTextLength < 50)
            {
                throw new ScheduleException(
                    "SCHEDULE_OCR_REQUIRED",
                    "Tệp PDF không có văn bản hoặc là bản quét, cần OCR để đọc thời khóa biểu.");
            }

            var headingLines = allLines.Take(25).Select(l => l.Text);
            var scheduleMeta = ScheduleRowNormalizer.ExtractScheduleHeadingMetadata(headingLines);

            var items = ExtractItemsHeuristically(allLines, scheduleMeta, opts.Profile);
            var usedAiFallback = false;

            if (items.Count == 0 && opts.EnableAiFallback && CanRunAiFallback(opts))
            {
                var aiItems = await TryExtractWithAiAsync(allLines, scheduleMeta, opts, cancellationToken).ConfigureAwait(false);
                if (aiItems.Count > 0)
                {
                    items = aiItems;
                    usedAiFallback = true;
                }
            }

            if (items.Count == 0)
            {
                throw new ScheduleException(
                    "NO_SCHEDULE_ITEMS",
                    "Không thể bóc tách tiết dạy nào từ tệp PDF thời khóa biểu.");
            }

            var dailyCounts = ScheduleParserQa.BuildDailyCounts(items);
            var specialistCount = items.Count(i =>
                i.IsSpecialist ||
                string.Equals(i.GenerationPolicy, "SKIP_SPECIALIST", StringComparison.OrdinalIgnoreCase));

            var result = new ScheduleParseResult
            {
                Success = true,
                ParserVersion = "schedule-parser-v2",
                Schedule = scheduleMeta,
                Items = items,
                TotalItems = items.Count,
                SpecialistItems = specialistCount,
                ProcessableItems = items.Count - specialistCount,
                DailyCounts = dailyCounts,
                Diagnostics = new ScheduleDiagnostics
                {
                    TotalRows = items.Count,
                    SpecialistSkipped = specialistCount,
                    ProcessableCount = items.Count - specialistCount,
                    DailyDistribution = new Dictionary<string, int>(dailyCounts, StringComparer.Ordinal),
                    SourceFormat = "pdf",
                    PdfPages = numPages,
                    TotalLines = allLines.Count,
                    UsedAiFallback = usedAiFallback
                }
            };

            if (opts.RunQa)
            {
                ScheduleParserQa.Validate(result);
            }

            return result;
        }

        private static (List<ExtractedPdfLine> Lines, int NumPages, int TotalTextLength) ExtractLinesFromPdf(byte[] buffer)
        {
            using var pdf = PdfDocument.Open(buffer);
            var numPages = pdf.NumberOfPages;
            var allLines = new List<ExtractedPdfLine>();
            var totalTextLength = 0;

            foreach (var page in pdf.GetPages())
            {
                var words = page.GetWords().ToList();
                if (words.Count == 0)
                {
                    var rawPageText = (page.Text ?? string.Empty).Trim();
                    totalTextLength += rawPageText.Length;
                    if (!string.IsNullOrEmpty(rawPageText))
                    {
                        var splitLines = rawPageText.Replace("\r\n", "\n").Replace('\r', '\n')
                            .Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
                        foreach (var l in splitLines)
                        {
                            var trimmed = l.Trim();
                            if (!string.IsNullOrEmpty(trimmed))
                            {
                                allLines.Add(new ExtractedPdfLine
                                {
                                    Text = trimmed,
                                    PageNumber = page.Number,
                                    Segments = new List<string> { trimmed }
                                });
                            }
                        }
                    }
                    continue;
                }

                foreach (var w in words)
                {
                    totalTextLength += (w.Text ?? string.Empty).Length;
                }

                // Group words by Y coordinate descending (top to bottom) with tolerance
                var sortedByY = words.OrderByDescending(w => w.BoundingBox.Bottom).ThenBy(w => w.BoundingBox.Left).ToList();
                var clusters = new List<(double Y, List<UglyToad.PdfPig.Content.Word> Words)>();

                foreach (var word in sortedByY)
                {
                    var wordY = word.BoundingBox.Bottom;
                    var matchedIdx = -1;
                    for (var c = 0; c < clusters.Count; c++)
                    {
                        if (Math.Abs(clusters[c].Y - wordY) <= LineYTolerancePoints)
                        {
                            matchedIdx = c;
                            break;
                        }
                    }

                    if (matchedIdx >= 0)
                    {
                        clusters[matchedIdx].Words.Add(word);
                    }
                    else
                    {
                        clusters.Add((wordY, new List<UglyToad.PdfPig.Content.Word> { word }));
                    }
                }

                foreach (var cluster in clusters.OrderByDescending(c => c.Y))
                {
                    var lineWords = cluster.Words.OrderBy(w => w.BoundingBox.Left).ToList();
                    var lineText = string.Join(" ", lineWords.Select(w => w.Text).Where(t => !string.IsNullOrWhiteSpace(t))).Trim();
                    if (string.IsNullOrEmpty(lineText)) continue;

                    var segments = SplitWordsIntoXSegments(lineWords);
                    allLines.Add(new ExtractedPdfLine
                    {
                        Text = lineText.Normalize(NormalizationForm.FormC),
                        PageNumber = page.Number,
                        Y = cluster.Y,
                        Segments = segments
                    });
                }
            }

            return (allLines, numPages, totalTextLength);
        }

        private static List<string> SplitWordsIntoXSegments(List<UglyToad.PdfPig.Content.Word> sortedWords)
        {
            var segments = new List<string>();
            if (sortedWords.Count == 0) return segments;

            var currentSeg = new List<string> { sortedWords[0].Text };
            var prevRight = sortedWords[0].BoundingBox.Right;

            for (var i = 1; i < sortedWords.Count; i++)
            {
                var w = sortedWords[i];
                var gap = w.BoundingBox.Left - prevRight;
                if (gap >= ColumnXGapPoints)
                {
                    var joined = string.Join(" ", currentSeg).Trim();
                    if (!string.IsNullOrEmpty(joined)) segments.Add(joined);
                    currentSeg.Clear();
                }

                currentSeg.Add(w.Text);
                prevRight = Math.Max(prevRight, w.BoundingBox.Right);
            }

            if (currentSeg.Count > 0)
            {
                var joined = string.Join(" ", currentSeg).Trim();
                if (!string.IsNullOrEmpty(joined)) segments.Add(joined);
            }

            return segments;
        }

        private static List<ScheduleItemV2> ExtractItemsHeuristically(
            List<ExtractedPdfLine> allLines,
            ScheduleMetadata scheduleMeta,
            Profile.TeachingProfileV2? profile)
        {
            var items = new List<ScheduleItemV2>();
            var currentDay = string.Empty;
            var currentDate = string.Empty;
            var inScheduleContext = false;

            for (var idx = 0; idx < allLines.Count; idx++)
            {
                var line = allLines[idx];
                var text = line.Text;
                var trimmed = text.Trim();
                if (string.IsNullOrEmpty(trimmed)) continue;

                if (RegexScheduleContext.IsMatch(trimmed))
                {
                    inScheduleContext = true;
                }

                if (items.Count > 0)
                {
                    if (RegexStopPlanSection.IsMatch(trimmed) && !RegexWeekInLine.IsMatch(trimmed))
                    {
                        break;
                    }
                    if (RegexStopActivitySection.IsMatch(trimmed))
                    {
                        break;
                    }
                }

                var rowCandidate = trimmed;
                var dayMatch = RegexDayLinePrefix.Match(trimmed);
                if (dayMatch.Success)
                {
                    inScheduleContext = true;
                    currentDay = dayMatch.Groups[1].Value.Trim();
                    if (dayMatch.Groups[2].Success && !string.IsNullOrWhiteSpace(dayMatch.Groups[2].Value))
                    {
                        currentDate = dayMatch.Groups[2].Value.Trim();
                    }

                    var afterDay = trimmed.Substring(dayMatch.Length).TrimStart(' ', '\t', '-', '–', '—', ':', '|', ')');
                    if (!string.IsNullOrEmpty(afterDay))
                    {
                        rowCandidate = afterDay;
                    }
                }

                if (!inScheduleContext)
                {
                    continue;
                }

                if (TryParseDelimitedRow(rowCandidate, out var rawPeriod, out var rawSubject, out var rawTitle, out var rawAdjustment) ||
                    TryParseColumnSegments(line.Segments, ref currentDay, ref currentDate, out rawPeriod, out rawSubject, out rawTitle, out rawAdjustment))
                {
                    var dayOfWeek = ScheduleRowNormalizer.NormalizeDayOfWeek(currentDay);
                    var dateInfo = ScheduleRowNormalizer.NormalizeDate(currentDate, scheduleMeta.HeadingYear);

                    if (!int.TryParse(rawPeriod, NumberStyles.Integer, CultureInfo.InvariantCulture, out var periodNum))
                    {
                        periodNum = 1;
                    }

                    var item = ScheduleRowNormalizer.CreateScheduleItemV2(
                        rawCells: line.Segments.Count > 0 ? line.Segments : new List<string> { trimmed },
                        sourceTable: 0,
                        sourceRow: idx,
                        teachingDate: dateInfo.Date,
                        dayOfWeek: dayOfWeek,
                        schedulePeriod: periodNum,
                        rawSubject: rawSubject,
                        rawTitle: rawTitle,
                        rawAdjustment: rawAdjustment,
                        profile: profile,
                        dateInfo: dateInfo,
                        parseReason: "Trích xuất từ tệp PDF bằng phân tích tọa độ dòng",
                        parseConfidence: 0.70);

                    ScheduleRowNormalizer.SetParseConfidence(item, Math.Min(item.ParseConfidence, 0.70));
                    items.Add(item);
                }
            }

            return items;
        }

        private static bool TryParseDelimitedRow(
            string line,
            out string rawPeriod,
            out string rawSubject,
            out string rawTitle,
            out string rawAdjustment)
        {
            rawPeriod = string.Empty;
            rawSubject = string.Empty;
            rawTitle = string.Empty;
            rawAdjustment = string.Empty;

            var match = RegexDelimitedRow.Match(line);
            if (!match.Success) return false;

            rawPeriod = match.Groups[1].Value.Trim();
            rawSubject = match.Groups[2].Value.Trim();
            rawTitle = match.Groups[3].Value.Trim();
            return !string.IsNullOrEmpty(rawSubject) && !string.IsNullOrEmpty(rawTitle);
        }

        private static bool TryParseColumnSegments(
            List<string> segments,
            ref string currentDay,
            ref string currentDate,
            out string rawPeriod,
            out string rawSubject,
            out string rawTitle,
            out string rawAdjustment)
        {
            rawPeriod = string.Empty;
            rawSubject = string.Empty;
            rawTitle = string.Empty;
            rawAdjustment = string.Empty;

            if (segments == null || segments.Count < 3) return false;

            var offset = 0;
            var firstDayMatch = RegexDayLinePrefix.Match(segments[0]);
            if (firstDayMatch.Success)
            {
                currentDay = firstDayMatch.Groups[1].Value.Trim();
                if (firstDayMatch.Groups[2].Success && !string.IsNullOrWhiteSpace(firstDayMatch.Groups[2].Value))
                {
                    currentDate = firstDayMatch.Groups[2].Value.Trim();
                }
                offset = 1;
            }

            if (segments.Count - offset < 3) return false;

            // Optional separate date column
            if (Regex.IsMatch(segments[offset], @"^\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?$"))
            {
                currentDate = segments[offset].Trim();
                offset++;
            }

            if (segments.Count - offset < 3) return false;

            var periodMatch = RegexPeriodOnly.Match(segments[offset].Trim());
            if (!periodMatch.Success) return false;

            rawPeriod = periodMatch.Groups[1].Value.Trim();
            rawSubject = segments[offset + 1].Trim();
            rawTitle = segments[offset + 2].Trim();
            if (segments.Count > offset + 3)
            {
                rawAdjustment = string.Join(" ", segments.Skip(offset + 3)).Trim();
            }

            return !string.IsNullOrEmpty(rawSubject) && !string.IsNullOrEmpty(rawTitle);
        }

        private static bool CanRunAiFallback(ScheduleParseOptions opts)
        {
            if (opts.MockAiFallbackAsync != null) return true;
            return opts.AiClient != null && opts.AiRequestTemplate != null;
        }

        private static async Task<List<ScheduleItemV2>> TryExtractWithAiAsync(
            List<ExtractedPdfLine> allLines,
            ScheduleMetadata scheduleMeta,
            ScheduleParseOptions opts,
            CancellationToken cancellationToken)
        {
            var sb = new StringBuilder();
            for (var i = 0; i < allLines.Count; i++)
            {
                var line = allLines[i].Text;
                if (sb.Length + line.Length + 2 > MaxAiPromptChars) break;
                sb.AppendLine(line);
            }

            var prompt =
                "Trích xuất thời khóa biểu / kế hoạch dạy học tuần từ văn bản PDF sau thành JSON chuẩn.\n" +
                "CHỈ trả về một JSON object duy nhất có cấu trúc:\n" +
                "{\n" +
                "  \"weekNumber\": number|null,\n" +
                "  \"startDate\": \"YYYY-MM-DD\"|\"\",\n" +
                "  \"endDate\": \"YYYY-MM-DD\"|\"\",\n" +
                "  \"gradeHint\": number|null,\n" +
                "  \"teacherName\": string|null,\n" +
                "  \"items\": [\n" +
                "    { \"dayOfWeek\": \"Thứ Hai\", \"teachingDate\": \"YYYY-MM-DD\", \"period\": 1, \"subject\": \"Tiếng Việt\", \"lessonTitle\": \"...\", \"adjustment\": \"\" }\n" +
                "  ]\n" +
                "}\n\n" +
                "Văn bản PDF:\n" + sb.ToString();

            string rawResponse;
            if (opts.MockAiFallbackAsync != null)
            {
                rawResponse = await opts.MockAiFallbackAsync(prompt, cancellationToken).ConfigureAwait(false);
            }
            else
            {
                var tmpl = opts.AiRequestTemplate!;
                var request = new AiChatRequest
                {
                    Provider = tmpl.Provider,
                    ApiKey = tmpl.ApiKey,
                    Model = tmpl.Model,
                    RouterBaseUrl = tmpl.RouterBaseUrl,
                    Temperature = 0.1,
                    SystemInstruction = "Bạn là công cụ bóc tách thời khóa biểu giáo viên Việt Nam. Chỉ trả về JSON hợp lệ.",
                    Prompt = prompt
                };
                var resp = await opts.AiClient!.ChatAsync(request, cancellationToken).ConfigureAwait(false);
                rawResponse = resp.Text;
            }

            return ParseAiFallbackResponse(rawResponse, scheduleMeta, opts.Profile);
        }

        private static List<ScheduleItemV2> ParseAiFallbackResponse(
            string? rawResponse,
            ScheduleMetadata scheduleMeta,
            Profile.TeachingProfileV2? profile)
        {
            var items = new List<ScheduleItemV2>();
            if (string.IsNullOrWhiteSpace(rawResponse)) return items;

            var jsonText = ExtractJsonPayload(rawResponse!);
            if (string.IsNullOrWhiteSpace(jsonText)) return items;

            try
            {
                using var doc = JsonDocument.Parse(jsonText);
                var root = doc.RootElement;

                if (!scheduleMeta.WeekNumber.HasValue && root.TryGetProperty("weekNumber", out var wkEl) && wkEl.ValueKind == JsonValueKind.Number && wkEl.TryGetInt32(out var wk))
                {
                    if (wk >= 1 && wk <= 60) scheduleMeta.WeekNumber = wk;
                }
                if (string.IsNullOrEmpty(scheduleMeta.StartDate) && root.TryGetProperty("startDate", out var sdEl) && sdEl.ValueKind == JsonValueKind.String)
                {
                    scheduleMeta.StartDate = sdEl.GetString() ?? string.Empty;
                }
                if (string.IsNullOrEmpty(scheduleMeta.EndDate) && root.TryGetProperty("endDate", out var edEl) && edEl.ValueKind == JsonValueKind.String)
                {
                    scheduleMeta.EndDate = edEl.GetString() ?? string.Empty;
                }
                if (!scheduleMeta.GradeHint.HasValue && root.TryGetProperty("gradeHint", out var gEl) && gEl.ValueKind == JsonValueKind.Number && gEl.TryGetInt32(out var gh))
                {
                    if (gh >= 1 && gh <= 12) scheduleMeta.GradeHint = gh;
                }
                if (string.IsNullOrWhiteSpace(scheduleMeta.TeacherName) && root.TryGetProperty("teacherName", out var tnEl) && tnEl.ValueKind == JsonValueKind.String)
                {
                    scheduleMeta.TeacherName = tnEl.GetString();
                }

                if (!root.TryGetProperty("items", out var itemsEl) || itemsEl.ValueKind != JsonValueKind.Array)
                {
                    return items;
                }

                var rowIdx = 0;
                foreach (var el in itemsEl.EnumerateArray())
                {
                    var rawDay = GetJsonString(el, "dayOfWeek");
                    var rawDate = GetJsonString(el, "teachingDate");
                    if (string.IsNullOrEmpty(rawDate)) rawDate = GetJsonString(el, "date");
                    var rawSubj = GetJsonString(el, "subject");
                    var rawTitle = GetJsonString(el, "lessonTitle");
                    if (string.IsNullOrEmpty(rawTitle)) rawTitle = GetJsonString(el, "title");
                    var rawAdj = GetJsonString(el, "adjustment");

                    var period = 1;
                    if (el.TryGetProperty("period", out var pEl) && pEl.ValueKind == JsonValueKind.Number && pEl.TryGetInt32(out var pNum))
                    {
                        period = pNum;
                    }
                    else if (el.TryGetProperty("schedulePeriod", out var spEl) && spEl.ValueKind == JsonValueKind.Number && spEl.TryGetInt32(out var spNum))
                    {
                        period = spNum;
                    }

                    if (string.IsNullOrWhiteSpace(rawSubj) && string.IsNullOrWhiteSpace(rawTitle))
                    {
                        rowIdx++;
                        continue;
                    }

                    var dayOfWeek = ScheduleRowNormalizer.NormalizeDayOfWeek(rawDay);
                    if (string.IsNullOrEmpty(dayOfWeek)) dayOfWeek = rawDay;

                    NormalizedDateInfo dateInfo;
                    if (Regex.IsMatch(rawDate, @"^\d{4}-\d{2}-\d{2}$"))
                    {
                        dateInfo = new NormalizedDateInfo
                        {
                            Date = rawDate,
                            YearKnown = true,
                            RawDate = rawDate,
                            InvalidDate = false
                        };
                    }
                    else
                    {
                        dateInfo = ScheduleRowNormalizer.NormalizeDate(rawDate, scheduleMeta.HeadingYear);
                    }

                    var item = ScheduleRowNormalizer.CreateScheduleItemV2(
                        rawCells: new[] { dayOfWeek, dateInfo.Date, period.ToString(CultureInfo.InvariantCulture), rawSubj, rawTitle, rawAdj },
                        sourceTable: 0,
                        sourceRow: rowIdx,
                        teachingDate: dateInfo.Date,
                        dayOfWeek: dayOfWeek,
                        schedulePeriod: period,
                        rawSubject: rawSubj,
                        rawTitle: rawTitle,
                        rawAdjustment: rawAdj,
                        profile: profile,
                        dateInfo: dateInfo,
                        parseReason: "Trích xuất dự phòng bằng AI từ nội dung PDF",
                        parseConfidence: 0.65);

                    ScheduleRowNormalizer.SetParseConfidence(item, 0.65);
                    items.Add(item);
                    rowIdx++;
                }
            }
            catch
            {
                return new List<ScheduleItemV2>();
            }

            return items;
        }

        private static string ExtractJsonPayload(string text)
        {
            var trimmed = text.Trim();
            var fenceMatch = RegexJsonCodeFence.Match(trimmed);
            if (fenceMatch.Success)
            {
                trimmed = fenceMatch.Groups[1].Value.Trim();
            }

            var firstBrace = trimmed.IndexOf('{');
            var lastBrace = trimmed.LastIndexOf('}');
            if (firstBrace >= 0 && lastBrace > firstBrace)
            {
                return trimmed.Substring(firstBrace, lastBrace - firstBrace + 1);
            }

            return trimmed;
        }

        private static string GetJsonString(JsonElement obj, string propName)
        {
            if (obj.TryGetProperty(propName, out var el) && el.ValueKind == JsonValueKind.String)
            {
                return (el.GetString() ?? string.Empty).Trim();
            }
            return string.Empty;
        }

        private static ScheduleParseOptions CloneWithoutAi(ScheduleParseOptions? options)
        {
            if (options == null)
            {
                return new ScheduleParseOptions { EnableAiFallback = false };
            }

            return new ScheduleParseOptions
            {
                Profile = options.Profile,
                MaxInputBufferSize = options.MaxInputBufferSize,
                MaxDocumentXmlSize = options.MaxDocumentXmlSize,
                RunQa = options.RunQa,
                EnableAiFallback = false
            };
        }
    }
}
