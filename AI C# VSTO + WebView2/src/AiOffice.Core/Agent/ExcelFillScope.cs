using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using AiOffice.Core.Excel;

namespace AiOffice.Core.Agent
{
    public static class ExcelFillScope
    {
        private const RegexOptions IgnoreCase = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        private const string Courtesy = @"(?:(?:hãy|vui lòng|giúp tôi|cho tôi|tôi muốn|tôi cần|xin)\s+)*";

        internal static bool IsScopedRequest(string? goal) =>
            Regex.IsMatch(goal ?? "", @"\b(?:sheet|trang tính|bảng tính|file|workbook|excel)\s+(?:hiện tại|đang mở|đang chọn|này)\b|\b(?:bảng|vùng) (?:này|đang chọn)\b", IgnoreCase) &&
            IsFillRequest(goal);

        internal static bool IsFillRequest(string? goal) =>
            Regex.IsMatch(goal ?? "", @"\b(?:điền|nhập|ghi(?!\s+chú\b)|cập nhật|sửa|chèn dữ liệu|thêm (?:(?:dòng|hàng) )?dữ liệu)\b", IgnoreCase) &&
            !Regex.IsMatch(goal?.Trim() ?? "", "^" + Courtesy + @"(?:sửa|cập nhật)\s+(?:biểu đồ|macro|vba|công thức|định dạng|pivot)\b", IgnoreCase);

        public static bool AllowsUpdate(string? goal) =>
            Regex.IsMatch(goal?.Trim() ?? "", "^" + Courtesy + @"(?:cập nhật|sửa(?: đổi)?)\b", IgnoreCase) &&
            !Regex.IsMatch(goal ?? "", @"\b(?:thêm (?:dòng|hàng|mới)|nhập mới|nối tiếp|không (?:được )?(?:ghi đè|thay đổi))\b", IgnoreCase);

        public static bool HasData(object? value) => value != null && value != DBNull.Value &&
            (!(value is string text) || !string.IsNullOrWhiteSpace(text));

        public static bool CanWrite(object? value, bool hasFormula, bool merged, bool allowUpdate) =>
            !hasFormula && !merged && (!HasData(value) || allowUpdate);

        public static int NextRow(int lastInputRow, int firstDataRow) => Math.Max(firstDataRow, lastInputRow + 1);

        public static int FirstSampleRow(int lastInputRow, int firstDataRow) => Math.Max(firstDataRow, lastInputRow - 5);

        public static int LastInputRow(int firstRow, IReadOnlyList<List<object?>> values)
        {
            for (var row = values.Count - 1; row >= 0; row--)
                for (var col = 0; col < values[row].Count; col++)
                    if (HasData(values[row][col])) return firstRow + row;
            return firstRow - 1;
        }

        public static (int First, int Last)? HeaderBounds(IReadOnlyList<ExcelFillCell> headers, IReadOnlyList<string> merges)
        {
            var labeled = headers.Where(cell => HasData(cell.Value)).ToArray();
            if (labeled.Length == 0) return null;
            var first = labeled.Min(cell => cell.Column);
            var last = labeled.Max(cell => cell.Column);
            var lastHeaderRow = headers.Max(cell => cell.Row);
            foreach (var range in merges)
            {
                if (!TryResolveAddress("", null, range, out var start, out var end) ||
                    end.Row != lastHeaderRow ||
                    !labeled.Any(cell => cell.Row == start.Row && cell.Column == start.Column)) continue;
                last = Math.Max(last, end.Column);
            }
            return (first, last);
        }

        public static string ColumnLabel(IReadOnlyList<ExcelFillCell> headers, IReadOnlyList<string> merges, int column)
        {
            var labels = headers.Where(cell => cell.Column == column && HasData(cell.Value))
                .OrderByDescending(cell => cell.Row).Select(cell => cell.Value).ToList();
            var leaf = labels.FirstOrDefault();
            if (leaf != null && ExcelFillValue.ClassifyHeader(leaf) is not (ExcelFillField.Other or ExcelFillField.Date))
                return leaf;
            foreach (var range in merges)
            {
                if (!TryResolveAddress("", null, range, out var start, out var end) ||
                    column <= start.Column || column > end.Column) continue;
                var label = headers.FirstOrDefault(cell => cell.Row == start.Row && cell.Column == start.Column);
                if (label != null && HasData(label.Value)) labels.Add(label.Value);
            }
            var combined = string.Join(" ", labels);
            return leaf == null || ExcelFillValue.ClassifyHeader(combined) is ExcelFillField.PassportExpiry or ExcelFillField.VisaExpiry
                ? combined : leaf;
        }

        public static bool InheritFormula(string? formulaR1C1, object? destinationValue, bool destinationHasFormula) =>
            !string.IsNullOrEmpty(formulaR1C1) && !destinationHasFormula && !HasData(destinationValue);

        public static string CellAddress(int row, int column)
        {
            var name = "";
            for (var number = column; number > 0; number = (number - 1) / 26)
                name = (char)('A' + (number - 1) % 26) + name;
            return name + row.ToString(CultureInfo.InvariantCulture);
        }

        internal static bool TryResolveAddress(string expectedSheet, string? suppliedSheet, string? address,
            out (int Row, int Column) start, out (int Row, int Column) end)
        {
            start = end = default;
            if (!string.IsNullOrWhiteSpace(suppliedSheet) &&
                !string.Equals(expectedSheet, suppliedSheet!.Trim(), StringComparison.OrdinalIgnoreCase)) return false;
            if (string.IsNullOrWhiteSpace(address)) return false;
            var target = address!.Trim();
            var separator = target.LastIndexOf('!');
            if (separator >= 0)
            {
                var prefix = target.Substring(0, separator);
                if (prefix.StartsWith("'", StringComparison.Ordinal) && prefix.EndsWith("'", StringComparison.Ordinal))
                    prefix = prefix.Substring(1, prefix.Length - 2).Replace("''", "'");
                if (!string.Equals(expectedSheet, prefix, StringComparison.OrdinalIgnoreCase)) return false;
                target = target.Substring(separator + 1);
            }
            var parts = target.Split(':');
            if (parts.Length > 2 || !TryParseCell(parts[0], out start)) return false;
            if (parts.Length == 1) { end = start; return true; }
            return TryParseCell(parts[1], out end) && end.Row >= start.Row && end.Column >= start.Column;
        }

        private static bool TryParseCell(string text, out (int Row, int Column) cell)
        {
            cell = default;
            var match = Regex.Match(text, @"^\$?([A-Z]{1,3})\$?([1-9][0-9]{0,6})$", IgnoreCase);
            if (!match.Success || !int.TryParse(match.Groups[2].Value, out var row) || row > 1048576) return false;
            var column = match.Groups[1].Value.ToUpperInvariant().Aggregate(0, (total, letter) => total * 26 + letter - 'A' + 1);
            if (column > 16384) return false;
            cell = (row, column);
            return true;
        }
    }
}
