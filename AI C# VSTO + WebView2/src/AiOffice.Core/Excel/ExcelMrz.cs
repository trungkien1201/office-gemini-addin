using System;
using System.Globalization;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelSourceDocument
    {
        public string Id { get; set; } = "";
        public string[]? Mrz { get; set; }
    }

    public enum ExcelMrzKind { Passport, Visa }

    public sealed class ExcelMrz
    {
        public ExcelMrzKind Kind { get; }
        public string TravelDocumentNumber { get; }
        private readonly string _birth;
        private readonly string _expiry;

        private ExcelMrz(ExcelMrzKind kind, string data)
        {
            Kind = kind;
            TravelDocumentNumber = data.Substring(0, 9).TrimEnd('<');
            _birth = data.Substring(13, 6);
            _expiry = data.Substring(21, 6);
        }

        public static ExcelMrz? Parse(string[]? lines)
        {
            if (lines == null || lines.Length != 2 || string.IsNullOrWhiteSpace(lines[0]) ||
                string.IsNullOrWhiteSpace(lines[1]) || lines[0].Length > 100 || lines[1].Length > 100) return null;
            var first = Clean(lines[0]);
            var data = Clean(lines[1]);
            var passport = first.StartsWith("P<", StringComparison.Ordinal);
            var visa = first.StartsWith("V<", StringComparison.Ordinal);
            if ((!passport && !visa) || first.Length != data.Length || (data.Length != 44 && data.Length != 36) ||
                !Regex.IsMatch(first, "^[A-Z0-9<]+$") || !Regex.IsMatch(data, "^[A-Z0-9<]+$") ||
                !Regex.IsMatch(data.Substring(13, 6), @"^\d{6}$") || !Regex.IsMatch(data.Substring(21, 6), @"^\d{6}$") ||
                !ValidDigit(data.Substring(0, 9), data[9]) ||
                !ValidDigit(data.Substring(13, 6), data[19]) ||
                !ValidDigit(data.Substring(21, 6), data[27])) return null;
            if (passport && data.Length == 44 && (!ValidDigit(data.Substring(28, 14), data[42], allowUnused: true) ||
                !ValidDigit(data.Substring(0, 10) + data.Substring(13, 7) + data.Substring(21, 22), data[43]))) return null;
            if (passport && data.Length == 36 &&
                !ValidDigit(data.Substring(0, 10) + data.Substring(13, 7) + data.Substring(21, 14), data[35])) return null;
            return new ExcelMrz(passport ? ExcelMrzKind.Passport : ExcelMrzKind.Visa, data);
        }

        public bool Supports(ExcelFillField field, string value)
        {
            if (field == ExcelFillField.PassportNumber)
                return ExcelFillValue.MatchKey(value, field, "@", false) == TravelDocumentNumber;
            var expected = field switch
            {
                ExcelFillField.PassportExpiry when Kind == ExcelMrzKind.Passport => _expiry,
                ExcelFillField.VisaExpiry when Kind == ExcelMrzKind.Visa => _expiry,
                ExcelFillField.BirthDate => _birth,
                _ => null
            };
            return expected != null && ExcelFillValue.TryReadDate(value, out var date) &&
                date.ToString("yyMMdd", CultureInfo.InvariantCulture) == expected;
        }

        private static string Clean(string line) => Regex.Replace(line.Trim().ToUpperInvariant(), @"[ \t]", "");

        private static bool ValidDigit(string text, char digit, bool allowUnused = false)
        {
            if (allowUnused && digit == '<' && text.Trim('<').Length == 0) return true;
            if (digit < '0' || digit > '9') return false;
            var total = 0;
            for (var i = 0; i < text.Length; i++)
            {
                var c = text[i];
                var value = c == '<' ? 0 : c >= 'A' && c <= 'Z' ? c - 'A' + 10 : c - '0';
                total += value * (i % 3 == 0 ? 7 : i % 3 == 1 ? 3 : 1);
            }
            return total % 10 == digit - '0';
        }
    }
}
