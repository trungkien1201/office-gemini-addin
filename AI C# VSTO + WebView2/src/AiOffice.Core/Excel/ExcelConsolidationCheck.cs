using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelConsolidationCell
    {
        public object? Value { get; set; }
        public string? NumberFormat { get; set; }
        public bool IsSourceText { get; set; }
    }

    public static class ExcelConsolidationCheck
    {
        public static List<(bool IsHeader, string SourceLabel, List<string> Cells)> AlignRows(
            IEnumerable<(string Label, List<List<string>> Rows)> sources, bool hasHeaders) =>
            AlignRows(sources, hasHeaders, value => value, header => header, string.Empty);

        public static List<(bool IsHeader, string SourceLabel, List<T> Cells)> AlignRows<T>(
            IEnumerable<(string Label, List<List<T>> Rows)> sources, bool hasHeaders,
            Func<T, string> readText, Func<string, T> createHeader, T empty)
        {
            var columns = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            var headers = new List<string>();
            var result = new List<(bool IsHeader, string SourceLabel, List<T> Cells)>();
            foreach (var (label, input) in sources)
            {
                var rows = input.Where(row => row.Any(cell => !string.IsNullOrWhiteSpace(readText(cell)))).ToList();
                if (rows.Count == 0) continue;
                if (!hasHeaders)
                {
                    result.AddRange(rows.Select(row => (false, label, row)));
                    continue;
                }

                var map = new int[rows[0].Count];
                var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                for (var c = 0; c < map.Length; c++)
                {
                    var header = readText(rows[0][c]).Trim();
                    if (header.Length == 0)
                    {
                        map[c] = -1;
                        continue;
                    }
                    if (!seen.Add(header))
                        throw new InvalidOperationException($"Nguồn “{label}” có tiêu đề trùng “{header}”.");
                    if (!columns.TryGetValue(header, out var target))
                    {
                        target = headers.Count;
                        columns.Add(header, target);
                        headers.Add(header);
                    }
                    map[c] = target;
                }

                foreach (var row in rows.Skip(1))
                {
                    var aligned = Enumerable.Repeat(empty, headers.Count).ToList();
                    for (var c = 0; c < row.Count; c++)
                    {
                        if (c < map.Length && map[c] >= 0)
                            aligned[map[c]] = row[c];
                        else if (!string.IsNullOrWhiteSpace(readText(row[c])))
                            throw new InvalidOperationException($"Nguồn “{label}” có dữ liệu ở cột {c + 1} chưa có tiêu đề.");
                    }
                    result.Add((false, label, aligned));
                }
            }

            if (headers.Count > 0) result.Insert(0, (true, "Nguồn", headers.Select(createHeader).ToList()));
            return result;
        }

        public static string? FindMismatch(object[,] expected, List<List<object?>> actual)
        {
            if (actual.Count != expected.GetLength(0))
                return $"Số dòng đọc lại là {actual.Count}, cần {expected.GetLength(0)}.";

            var width = expected.GetLength(1);
            if (actual.Any(row => row.Count != width))
                return $"Vùng đích không có đủ {width} cột.";

            for (var c = 0; c < width; c++)
            {
                double expectedTotal = 0;
                double actualTotal = 0;
                for (var r = 0; r < actual.Count; r++)
                {
                    var written = expected[r, c];
                    var read = actual[r][c];
                    if (written is double number)
                    {
                        if (!(read is double readNumber) || readNumber != number)
                            return $"Giá trị số sai tại dòng {r + 1}, cột {c + 1} trong vùng đích.";
                        expectedTotal += number;
                        actualTotal += readNumber;
                    }
                    else
                    {
                        var expectedText = Convert.ToString(written, CultureInfo.InvariantCulture) ?? string.Empty;
                        var actualText = Convert.ToString(read, CultureInfo.InvariantCulture) ?? string.Empty;
                        if (read != null && !(read is string) ||
                            !string.Equals(expectedText, actualText, StringComparison.Ordinal) &&
                            !(expectedText.StartsWith("'", StringComparison.Ordinal) && expectedText.Substring(1) == actualText))
                            return $"Nội dung sai tại dòng {r + 1}, cột {c + 1} trong vùng đích.";
                    }
                }

                if (expectedTotal != actualTotal)
                    return $"Tổng số ở cột {c + 1} trong vùng đích không khớp.";
            }

            return null;
        }
    }
}
