using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Core.Teacher.Schedule
{
    /// <summary>
    /// Parses weekly DOCX teaching schedules using DocumentFormat.OpenXml with multi-row header
    /// detection, gridSpan/vMerge propagation, Vietnamese day/date normalization, and ScheduleItemV2 output.
    /// Port of src/teacher/schedule-parser/docxScheduleParserV2.js and docxScheduleParser.js.
    /// </summary>
    public static class DocxScheduleParserV2
    {
        private static readonly Regex RegexNumericDecEntity = new Regex(@"&#(\d+);", RegexOptions.Compiled);
        private static readonly Regex RegexNumericHexEntity = new Regex(@"&#x([0-9a-fA-F]+);", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexSubheader = new Regex(@"^(?:buổi\s*(?:sáng|chiều)|sáng|chiều)\b", RegexOptions.IgnoreCase | RegexOptions.Compiled);
        private static readonly Regex RegexPeriodDigits = new Regex(@"\b(\d+)\b", RegexOptions.Compiled);
        private static readonly Regex RegexInlineDate = new Regex(@"\(?(\d{1,2}[\/\-]\d{1,2}(?:[\/\-]\d{4})?)\)?", RegexOptions.Compiled);

        private sealed class ExpandedCell
        {
            public string Text { get; set; } = string.Empty;
            public string? VMergeType { get; set; }
            public int Span { get; set; } = 1;
            public bool IsSpanned { get; set; }
        }

        private sealed class DayDateState
        {
            public string RawDay { get; set; } = string.Empty;
            public string RawDate { get; set; } = string.Empty;
        }

        public static string DecodeXmlText(string? str)
        {
            if (string.IsNullOrEmpty(str)) return string.Empty;
            var decoded = str!
                .Replace("&amp;", "&")
                .Replace("&lt;", "<")
                .Replace("&gt;", ">")
                .Replace("&quot;", "\"")
                .Replace("&apos;", "'");

            decoded = RegexNumericDecEntity.Replace(decoded, m =>
            {
                if (int.TryParse(m.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var code) && code >= 0 && code <= 0xFFFF)
                {
                    return ((char)code).ToString();
                }
                return m.Value;
            });

            decoded = RegexNumericHexEntity.Replace(decoded, m =>
            {
                if (int.TryParse(m.Groups[1].Value, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var code) && code >= 0 && code <= 0xFFFF)
                {
                    return ((char)code).ToString();
                }
                return m.Value;
            });

            return decoded;
        }

        public static ScheduleMetadata ExtractScheduleHeadingMetadata(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return new ScheduleMetadata();
            var lines = text!.Replace("\r\n", "\n").Replace('\r', '\n').Split(new[] { '\n' }, StringSplitOptions.RemoveEmptyEntries);
            return ScheduleRowNormalizer.ExtractScheduleHeadingMetadata(lines);
        }

        public static ScheduleParseResult ParseFile(string filePath, ScheduleParseOptions? options = null)
        {
            if (string.IsNullOrWhiteSpace(filePath) || !File.Exists(filePath))
            {
                throw new ScheduleException("SCHEDULE_FILE_NOT_FOUND", $"Không tìm thấy tệp thời khóa biểu: {filePath}");
            }

            var bytes = File.ReadAllBytes(filePath);
            return Parse(bytes, options);
        }

        public static Task<ScheduleParseResult> ParseAsync(byte[] buffer, ScheduleParseOptions? options = null, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(Parse(buffer, options));
        }

        public static Task<ScheduleParseResult> ParseFileAsync(string filePath, ScheduleParseOptions? options = null, CancellationToken cancellationToken = default)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(ParseFile(filePath, options));
        }

        public static ScheduleParseResult Parse(byte[]? buffer, ScheduleParseOptions? options = null)
        {
            var opts = options ?? new ScheduleParseOptions();
            var maxBufSize = opts.MaxInputBufferSize > 0 ? opts.MaxInputBufferSize : ScheduleParseOptions.DefaultMaxInputBufferBytes;
            var maxXmlSize = opts.MaxDocumentXmlSize > 0 ? opts.MaxDocumentXmlSize : ScheduleParseOptions.DefaultMaxDocumentXmlBytes;

            if (buffer == null || buffer.Length == 0)
            {
                throw new ScheduleException("INVALID_BUFFER", "Dữ liệu tệp không hợp lệ hoặc thiếu buffer.");
            }

            if (buffer.Length > maxBufSize)
            {
                throw new ScheduleException("FILE_TOO_LARGE", "Tệp DOCX vượt quá kích thước an toàn tối đa (50MB).");
            }

            ValidateDocxZipPackage(buffer, maxXmlSize);

            using var ms = new MemoryStream(buffer, writable: false);
            WordprocessingDocument wordDoc;
            try
            {
                wordDoc = WordprocessingDocument.Open(ms, false);
            }
            catch (Exception ex)
            {
                throw new ScheduleException("DOCX_PARSE_FAILED", "Tệp DOCX không hợp lệ hoặc bị hỏng: " + ex.Message, ex);
            }

            using (wordDoc)
            {
                var mainPart = wordDoc.MainDocumentPart;
                var body = mainPart?.Document?.Body;
                if (body == null)
                {
                    throw new ScheduleException("INVALID_SCHEDULE_FILE", "Tệp DOCX thiếu nội dung word/document.xml.");
                }

                var tables = body.Elements<Table>().ToList();
                if (tables.Count == 0)
                {
                    tables = body.Descendants<Table>().ToList();
                }
                if (tables.Count == 0)
                {
                    throw new ScheduleException("NO_SCHEDULE_TABLE", "Không tìm thấy bảng biểu nào trong tệp DOCX.");
                }

                var selectedTableIdx = -1;
                var selectedScore = -1;
                ScheduleColumnMap? selectedColumnMap = null;
                var selectedHeaderEndIdx = -1;
                List<List<ExpandedCell>>? selectedExpandedRows = null;
                List<List<string>>? selectedRawCellTexts = null;

                for (var tIdx = 0; tIdx < tables.Count; tIdx++)
                {
                    var table = tables[tIdx];
                    var tableRows = table.Elements<TableRow>().ToList();
                    var expandedGrid = new List<List<ExpandedCell>>(tableRows.Count);
                    var rawTextsPerRow = new List<List<string>>(tableRows.Count);
                    var scoreGrid = new List<IReadOnlyList<string>>(tableRows.Count);

                    foreach (var row in tableRows)
                    {
                        var expanded = ExpandTableRow(row, out var rawCellTexts);
                        expandedGrid.Add(expanded);
                        rawTextsPerRow.Add(rawCellTexts);
                        scoreGrid.Add(expanded.Select(c => c.Text).ToList());
                    }

                    var scoreResult = ScheduleTableDetector.ScoreScheduleTable(scoreGrid);
                    if (scoreResult.IsScheduleTable && scoreResult.Score > selectedScore)
                    {
                        selectedScore = scoreResult.Score;
                        selectedTableIdx = tIdx;
                        selectedColumnMap = scoreResult.ColumnMap;
                        selectedHeaderEndIdx = scoreResult.HeaderEndRowIndex >= 0
                            ? scoreResult.HeaderEndRowIndex
                            : scoreResult.HeaderRowIndex;
                        selectedExpandedRows = expandedGrid;
                        selectedRawCellTexts = rawTextsPerRow;
                    }
                }

                if (selectedTableIdx < 0 || selectedExpandedRows == null || selectedRawCellTexts == null || selectedColumnMap == null)
                {
                    throw new ScheduleException("NO_SCHEDULE_TABLE", "Không nhận diện được bảng kế hoạch dạy học hợp lệ trong tệp.");
                }

                var headingLines = CollectHeadingLines(body, mainPart!, tables[selectedTableIdx]);
                var scheduleMeta = ScheduleRowNormalizer.ExtractScheduleHeadingMetadata(headingLines);

                var items = ExtractScheduleItems(
                    selectedTableIdx,
                    selectedHeaderEndIdx,
                    selectedColumnMap,
                    selectedExpandedRows,
                    selectedRawCellTexts,
                    scheduleMeta,
                    opts.Profile);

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
                        SelectedTableIndex = selectedTableIdx,
                        TotalTables = tables.Count,
                        SourceFormat = "docx"
                    }
                };

                if (opts.RunQa)
                {
                    ScheduleParserQa.Validate(result);
                }

                return result;
            }
        }

        private static void ValidateDocxZipPackage(byte[] buffer, long maxXmlSize)
        {
            try
            {
                using var zipStream = new MemoryStream(buffer, writable: false);
                using var archive = new ZipArchive(zipStream, ZipArchiveMode.Read, leaveOpen: false);

                ZipArchiveEntry? docEntry = null;
                foreach (var entry in archive.Entries)
                {
                    var name = entry.FullName ?? string.Empty;
                    if (name.IndexOf("..", StringComparison.Ordinal) >= 0 ||
                        name.StartsWith("/", StringComparison.Ordinal) ||
                        name.StartsWith("\\", StringComparison.Ordinal))
                    {
                        throw new ScheduleException("INVALID_SCHEDULE_FILE", "Tệp DOCX chứa đường dẫn nén không an toàn (Zip Slip).");
                    }

                    if (string.Equals(name.Replace('\\', '/'), "word/document.xml", StringComparison.OrdinalIgnoreCase))
                    {
                        docEntry = entry;
                    }
                }

                if (docEntry == null)
                {
                    throw new ScheduleException("INVALID_SCHEDULE_FILE", "Tệp DOCX thiếu word/document.xml.");
                }

                if (docEntry.Length > maxXmlSize)
                {
                    throw new ScheduleException("INVALID_SCHEDULE_FILE", "Tệp document.xml trong DOCX vượt quá giới hạn an toàn (20MB).");
                }

                // Stream check to protect against spoofed zip entry lengths
                using var entryStream = docEntry.Open();
                var buf = new byte[16384];
                long totalRead = 0;
                int read;
                while ((read = entryStream.Read(buf, 0, buf.Length)) > 0)
                {
                    totalRead += read;
                    if (totalRead > maxXmlSize)
                    {
                        throw new ScheduleException("INVALID_SCHEDULE_FILE", "Tệp document.xml trong DOCX vượt quá giới hạn an toàn (20MB).");
                    }
                }
            }
            catch (ScheduleException)
            {
                throw;
            }
            catch (Exception ex)
            {
                throw new ScheduleException("DOCX_PARSE_FAILED", "Tệp DOCX không hợp lệ hoặc bị hỏng: " + ex.Message, ex);
            }
        }

        private static List<string> CollectHeadingLines(Body body, MainDocumentPart mainPart, Table selectedTable)
        {
            var lines = new List<string>();

            // Collect paragraphs before the selected schedule table (or up to 30 top body paragraphs outside tables)
            var foundSelected = false;
            foreach (var child in body.ChildElements)
            {
                if (ReferenceEquals(child, selectedTable))
                {
                    foundSelected = true;
                    break;
                }

                if (child is Paragraph p)
                {
                    var text = ExtractParagraphText(p);
                    if (!string.IsNullOrWhiteSpace(text)) lines.Add(text);
                }
                else if (child is Table otherTbl)
                {
                    foreach (var cell in otherTbl.Descendants<TableCell>())
                    {
                        var cellText = ExtractCellText(cell);
                        if (!string.IsNullOrWhiteSpace(cellText)) lines.Add(cellText);
                    }
                }
            }

            if (!foundSelected || lines.Count == 0)
            {
                var topParas = body.Elements<Paragraph>().Take(30);
                foreach (var p in topParas)
                {
                    var text = ExtractParagraphText(p);
                    if (!string.IsNullOrWhiteSpace(text)) lines.Add(text);
                }
            }

            if (mainPart.HeaderParts != null)
            {
                foreach (var headerPart in mainPart.HeaderParts)
                {
                    if (headerPart.Header == null) continue;
                    foreach (var p in headerPart.Header.Descendants<Paragraph>())
                    {
                        var text = ExtractParagraphText(p);
                        if (!string.IsNullOrWhiteSpace(text)) lines.Add(text);
                    }
                }
            }

            return lines;
        }

        private static List<ExpandedCell> ExpandTableRow(TableRow row, out List<string> rawCellTexts)
        {
            var expanded = new List<ExpandedCell>();
            rawCellTexts = new List<string>();

            foreach (var cell in row.Elements<TableCell>())
            {
                var text = ExtractCellText(cell);
                rawCellTexts.Add(text);

                var tcPr = cell.TableCellProperties;
                var span = tcPr?.GridSpan?.Val != null && tcPr.GridSpan.Val.HasValue
                    ? tcPr.GridSpan.Val.Value
                    : 1;
                if (span < 1) span = 1;

                string? vMergeType = null;
                var vMerge = tcPr?.VerticalMerge;
                if (vMerge != null)
                {
                    if (vMerge.Val != null && vMerge.Val.HasValue && vMerge.Val.Value == MergedCellValues.Restart)
                    {
                        vMergeType = "restart";
                    }
                    else
                    {
                        vMergeType = "continue";
                    }
                }

                expanded.Add(new ExpandedCell
                {
                    Text = text,
                    VMergeType = vMergeType,
                    Span = span,
                    IsSpanned = false
                });

                for (var s = 1; s < span; s++)
                {
                    expanded.Add(new ExpandedCell
                    {
                        Text = string.Empty,
                        VMergeType = null,
                        Span = 0,
                        IsSpanned = true
                    });
                }
            }

            return expanded;
        }

        private static string ExtractCellText(TableCell cell)
        {
            var paraTexts = new List<string>();
            foreach (var p in cell.Elements<Paragraph>())
            {
                var pText = ExtractParagraphText(p);
                if (!string.IsNullOrEmpty(pText))
                {
                    paraTexts.Add(pText);
                }
            }

            if (paraTexts.Count == 0)
            {
                foreach (var p in cell.Descendants<Paragraph>())
                {
                    var pText = ExtractParagraphText(p);
                    if (!string.IsNullOrEmpty(pText))
                    {
                        paraTexts.Add(pText);
                    }
                }
            }

            return string.Join(" ", paraTexts).Trim();
        }

        private static string ExtractParagraphText(Paragraph paragraph)
        {
            var sb = new StringBuilder();
            foreach (var element in paragraph.Descendants())
            {
                if (element is Text t)
                {
                    sb.Append(t.Text);
                }
                else if (element is TabChar || element is Break || element is CarriageReturn)
                {
                    sb.Append(' ');
                }
            }

            return sb.ToString().Normalize(NormalizationForm.FormC).Trim();
        }

        private static List<ScheduleItemV2> ExtractScheduleItems(
            int selectedTableIdx,
            int headerEndRowIndex,
            ScheduleColumnMap colMap,
            List<List<ExpandedCell>> expandedRows,
            List<List<string>> rawCellTextsPerRow,
            ScheduleMetadata scheduleMeta,
            Profile.TeachingProfileV2? profile)
        {
            var items = new List<ScheduleItemV2>();
            var activeMergeState = new Dictionary<int, DayDateState>();
            var fallbackPeriodByDay = new Dictionary<string, int>(StringComparer.Ordinal);

            for (var rIdx = headerEndRowIndex + 1; rIdx < expandedRows.Count; rIdx++)
            {
                var expandedCells = expandedRows[rIdx];
                if (expandedCells.Count == 0) continue;

                var nonEmptyCells = expandedCells.Count(c => !string.IsNullOrWhiteSpace(c.Text));
                if (nonEmptyCells == 0) continue;

                var combinedRowText = string.Join(" ", expandedCells.Select(c => c.Text).Where(t => !string.IsNullOrWhiteSpace(t))).Trim();
                if (string.IsNullOrEmpty(combinedRowText)) continue;

                if (RegexSubheader.IsMatch(combinedRowText) && nonEmptyCells <= 2)
                {
                    continue;
                }

                var rowDay = string.Empty;
                var rowDate = string.Empty;

                if ((colMap.CombinedDayDate || (colMap.DayCol >= 0 && colMap.DayCol == colMap.DateCol)) &&
                    colMap.DayCol >= 0 && colMap.DayCol < expandedCells.Count)
                {
                    var cell = expandedCells[colMap.DayCol];
                    if (cell.VMergeType == "restart" || (cell.VMergeType == null && !string.IsNullOrWhiteSpace(cell.Text)))
                    {
                        var split = SplitCombinedDayAndDate(cell.Text);
                        activeMergeState[colMap.DayCol] = split;
                        rowDay = split.RawDay;
                        rowDate = split.RawDate;
                    }
                    else if (cell.VMergeType == "continue" ||
                             (string.IsNullOrWhiteSpace(cell.Text) && activeMergeState.TryGetValue(colMap.DayCol, out _)))
                    {
                        if (activeMergeState.TryGetValue(colMap.DayCol, out var prev))
                        {
                            rowDay = prev.RawDay;
                            rowDate = prev.RawDate;
                        }
                    }
                }
                else
                {
                    if (colMap.DayCol >= 0 && colMap.DayCol < expandedCells.Count)
                    {
                        var cell = expandedCells[colMap.DayCol];
                        if (cell.VMergeType == "restart" || (cell.VMergeType == null && !string.IsNullOrWhiteSpace(cell.Text)))
                        {
                            // If DateCol is missing, check whether DayCol cell also carries an inline date
                            if (colMap.DateCol < 0)
                            {
                                var split = SplitCombinedDayAndDate(cell.Text);
                                activeMergeState[colMap.DayCol] = split;
                                rowDay = split.RawDay;
                                rowDate = split.RawDate;
                            }
                            else
                            {
                                activeMergeState[colMap.DayCol] = new DayDateState { RawDay = cell.Text };
                                rowDay = cell.Text;
                            }
                        }
                        else if ((cell.VMergeType == "continue" || string.IsNullOrWhiteSpace(cell.Text)) &&
                                 activeMergeState.TryGetValue(colMap.DayCol, out var prevDay))
                        {
                            rowDay = prevDay.RawDay;
                            if (colMap.DateCol < 0)
                            {
                                rowDate = prevDay.RawDate;
                            }
                        }
                    }

                    if (colMap.DateCol >= 0 && colMap.DateCol < expandedCells.Count)
                    {
                        var cell = expandedCells[colMap.DateCol];
                        if (cell.VMergeType == "restart" || (cell.VMergeType == null && !string.IsNullOrWhiteSpace(cell.Text)))
                        {
                            activeMergeState[colMap.DateCol] = new DayDateState { RawDate = cell.Text };
                            rowDate = cell.Text;
                        }
                        else if ((cell.VMergeType == "continue" || string.IsNullOrWhiteSpace(cell.Text)) &&
                                 activeMergeState.TryGetValue(colMap.DateCol, out var prevDate))
                        {
                            rowDate = prevDate.RawDate;
                        }
                    }
                }

                var rawPeriod = colMap.PeriodCol >= 0 && colMap.PeriodCol < expandedCells.Count ? expandedCells[colMap.PeriodCol].Text : string.Empty;
                var rawSubject = colMap.SubjectCol >= 0 && colMap.SubjectCol < expandedCells.Count ? expandedCells[colMap.SubjectCol].Text : string.Empty;
                var rawTitle = colMap.TitleCol >= 0 && colMap.TitleCol < expandedCells.Count ? expandedCells[colMap.TitleCol].Text : string.Empty;
                var rawAdjustment = colMap.AdjustmentCol >= 0 && colMap.AdjustmentCol < expandedCells.Count ? expandedCells[colMap.AdjustmentCol].Text : string.Empty;

                if (string.IsNullOrWhiteSpace(rawPeriod) && string.IsNullOrWhiteSpace(rawSubject) && string.IsNullOrWhiteSpace(rawTitle))
                {
                    continue;
                }

                var dayOfWeek = ScheduleRowNormalizer.NormalizeDayOfWeek(rowDay);
                var dateInfo = ScheduleRowNormalizer.NormalizeDate(rowDate, scheduleMeta.HeadingYear);
                var teachingDate = dateInfo.Date;

                var schedulePeriod = 1;
                if (colMap.PeriodCol < 0)
                {
                    var dayKey = !string.IsNullOrWhiteSpace(dayOfWeek) ? dayOfWeek : teachingDate;
                    fallbackPeriodByDay.TryGetValue(dayKey, out var lastP);
                    schedulePeriod = lastP + 1;
                    fallbackPeriodByDay[dayKey] = schedulePeriod;
                }
                else
                {
                    var pMatch = RegexPeriodDigits.Match(rawPeriod);
                    if (pMatch.Success && int.TryParse(pMatch.Groups[1].Value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var pNum))
                    {
                        schedulePeriod = pNum;
                    }
                }

                var item = ScheduleRowNormalizer.CreateScheduleItemV2(
                    rawCells: rawCellTextsPerRow[rIdx],
                    sourceTable: selectedTableIdx,
                    sourceRow: rIdx,
                    teachingDate: teachingDate,
                    dayOfWeek: dayOfWeek,
                    schedulePeriod: schedulePeriod,
                    rawSubject: rawSubject,
                    rawTitle: rawTitle,
                    rawAdjustment: rawAdjustment,
                    profile: profile,
                    dateInfo: dateInfo,
                    parseReason: "Tự động trích xuất từ bảng DOCX qua OOXML cell mapping",
                    parseConfidence: 0.95);

                items.Add(item);
            }

            return items;
        }

        private static DayDateState SplitCombinedDayAndDate(string? text)
        {
            if (string.IsNullOrWhiteSpace(text)) return new DayDateState();
            var trimmed = text!.Trim();
            var dateMatch = RegexInlineDate.Match(trimmed);
            if (!dateMatch.Success)
            {
                return new DayDateState { RawDay = trimmed, RawDate = string.Empty };
            }

            var rawDate = dateMatch.Groups[1].Value.Trim();
            var before = trimmed.Substring(0, dateMatch.Index);
            var after = trimmed.Substring(dateMatch.Index + dateMatch.Length);
            var rawDay = Regex.Replace((before + " " + after).Trim(), @"[\s\-\(\),;:/]+$", string.Empty);
            rawDay = Regex.Replace(rawDay, @"\s+", " ").Trim();

            return new DayDateState
            {
                RawDay = string.IsNullOrEmpty(rawDay) ? trimmed : rawDay,
                RawDate = rawDate
            };
        }
    }
}
