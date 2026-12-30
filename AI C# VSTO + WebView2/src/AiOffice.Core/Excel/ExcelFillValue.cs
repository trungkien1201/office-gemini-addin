using System;
using System.Globalization;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Excel
{
    public enum ExcelFillField
    {
        Other, Identifier, PassportNumber, VisaNumber, Phone, Date, BirthDate, PassportExpiry, VisaExpiry, Sex, Name
    }

    public static class ExcelFillValue
    {
        private const string DateText = "dd/MM/yyyy";
        private static readonly string[] DatePatterns = { "d/M/yyyy", "d MMM yyyy", "d MMMM yyyy", "yyyy-MM-dd" };
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;

        public static (object Value, string NumberFormat) Convert(string raw, string numberFormat, bool date1904,
            ExcelFillField field = ExcelFillField.Other, string? sample = null)
        {
            if (IsIdentifier(field)) return (raw.Trim(), "@");

            if (field == ExcelFillField.Sex) return (NormalizeSex(raw, sample), numberFormat);
            if (field == ExcelFillField.Name) return (NormalizeName(raw, sample), numberFormat);

            var dateFormat = IsDateFormat(numberFormat);
            if ((dateFormat || IsDateField(field) || IsDateSample(sample)) && TryReadDate(raw, out var date))
            {
                if (dateFormat && date >= (date1904 ? new DateTime(1904, 1, 1) : new DateTime(1900, 1, 1)))
                {
                    var serial = date.ToOADate() - (date1904 ? 1462 : date < new DateTime(1900, 3, 1) ? 1 : 0);
                    return (serial, numberFormat);
                }
                if (numberFormat == "@" || numberFormat.Equals("General", StringComparison.OrdinalIgnoreCase))
                    return (date.ToString(DateText, Invariant), numberFormat);
            }

            if (numberFormat == "@") return (raw, "@");

            if ((raw.Length > 1 && raw[0] == '0' && raw[1] >= '0' && raw[1] <= '9' && !dateFormat) ||
                (raw.Length >= 12 && raw.All(c => c >= '0' && c <= '9')))
                return (raw, "@");

            return double.TryParse(raw, NumberStyles.AllowLeadingSign | NumberStyles.AllowDecimalPoint,
                Invariant, out var number) && !double.IsInfinity(number) &&
                !dateFormat ? ((object)number, numberFormat) : (raw, numberFormat);
        }

        public static ExcelFillField ClassifyHeader(string? header)
        {
            var words = Regex.Replace(header ?? "", @"([a-z])([A-Z])", "$1 $2");
            var label = SemanticLabel(words.Replace('_', ' '));
            var passport = Regex.IsMatch(label, @"\b(?:ho chieu|passport|travel document)\b|护照");
            var visa = Regex.IsMatch(label, @"\b(?:thi thuc|visa)\b|签证");
            var expiry = Regex.IsMatch(label, @"\b(?:het han|het hieu luc|gia tri den|hieu luc den|den ngay|han (?:ho chieu|thi thuc|passport|visa)|expir(?:y|es|ation)|valid (?:until|to))\b|有效期至|到期");
            if (passport != visa && expiry) return passport ? ExcelFillField.PassportExpiry : ExcelFillField.VisaExpiry;
            if (Regex.IsMatch(label, @"\b(?:ngay sinh|date of birth|birth date|dob)\b|出生日期"))
                return ExcelFillField.BirthDate;
            if (Regex.IsMatch(label, @"\b(?:ngay|date|expiry|expiration|valid (?:from|until)|het han)\b|日期|有效期"))
                return ExcelFillField.Date;
            if (Regex.IsMatch(label, @"\b(?:gioi tinh|sex|gender)\b|性别")) return ExcelFillField.Sex;
            if (Regex.IsMatch(label, @"^(?:ho(?: va)? ten|ten day du|ten nguoi|full name|given names?|surname)\b|^(?:ho|ten|name)$|姓名"))
                return ExcelFillField.Name;
            if (passport && !visa && (label == "passport" || label == "ho chieu" ||
                Regex.IsMatch(label, @"\b(?:so|ma|number|no|id)\b|号码"))) return ExcelFillField.PassportNumber;
            if (visa && !passport && Regex.IsMatch(label, @"\b(?:so|ma|number|no|id)\b|号码"))
                return ExcelFillField.VisaNumber;
            if (Regex.IsMatch(label, @"\b(?:sdt|dien thoai|phone|mobile|telephone)\b|电话")) return ExcelFillField.Phone;
            return Regex.IsMatch(label, @"\b(?:cccd|cmnd|id|identifier|code|sku|ma|dinh danh|so (?:the|giay to|tai khoan|chung tu)|account number|serial number)\b|证件号码")
                ? ExcelFillField.Identifier : ExcelFillField.Other;
        }

        public static bool IsIdentifier(ExcelFillField field) => field == ExcelFillField.Identifier ||
            field == ExcelFillField.PassportNumber || field == ExcelFillField.VisaNumber || field == ExcelFillField.Phone;

        internal static bool IsDateField(ExcelFillField field) => field == ExcelFillField.Date || field == ExcelFillField.BirthDate ||
            field == ExcelFillField.PassportExpiry || field == ExcelFillField.VisaExpiry;

        private static bool IsDateSample(string? sample) =>
            sample != null && Regex.IsMatch(sample.Trim(), @"^\d{1,2}/\d{1,2}/\d{4}$") && TryReadDate(sample, out _);

        public static bool TryReadDate(string value, out DateTime date)
        {
            var text = Compact(value);
            var bilingual = Regex.Match(text, @"^(\d{1,2}) (\d{1,2})\s*月\s*/\s*([A-Za-z]{3,9}) (\d{4})$");
            if (!bilingual.Success)
                return DateTime.TryParseExact(text, DatePatterns, Invariant, DateTimeStyles.None, out date);
            if (DateTime.TryParseExact($"{bilingual.Groups[1].Value} {bilingual.Groups[3].Value} {bilingual.Groups[4].Value}",
                    DatePatterns, Invariant, DateTimeStyles.None, out date) &&
                date.Month == int.Parse(bilingual.Groups[2].Value, Invariant)) return true;
            date = default;
            return false;
        }

        public static string MatchKey(object? value, ExcelFillField field, string format, bool date1904)
        {
            if (value == null) return "";
            var text = Compact(System.Convert.ToString(value, Invariant) ?? "");
            if (text.Length == 0) return "";
            if (field == ExcelFillField.Sex) return NormalizeSex(text, null).ToUpperInvariant();
            if (field == ExcelFillField.Name) return Compact(text.Replace(',', ' ')).ToUpperInvariant();
            if (IsIdentifier(field))
            {
                if (value is double number && number >= 0 && number == Math.Floor(number) &&
                    Regex.IsMatch(format, "^0{2,32}$")) text = number.ToString(format, Invariant);
                var separators = field == ExcelFillField.Phone ? @"[\s().\-]" : @"[\s\-]";
                return Regex.Replace(text, separators, "").ToUpperInvariant();
            }
            if (IsDateField(field) || IsDateFormat(format) || value is string)
            {
                if (TryReadDate(text, out var date)) return date.ToString("yyyy-MM-dd", Invariant);
                if (value is double serial && (IsDateFormat(format) || IsDateField(field)) && serial >= 0 && serial < 2957000 &&
                    (date1904 || serial >= 1 && (serial < 60 || serial >= 61)))
                    return DateTime.FromOADate(serial + (date1904 ? 1462 : serial < 60 ? 1 : 0)).ToString("yyyy-MM-dd", Invariant);
            }
            return text.ToUpperInvariant();
        }

        private static string NormalizeSex(string raw, string? sample)
        {
            var value = SemanticLabel(raw);
            var male = Regex.IsMatch(value, @"^(?:m|male|nam|男|男/m|m/男)$");
            var female = Regex.IsMatch(value, @"^(?:f|female|nu|女|女/f|f/女)$");
            if (!male && !female) return raw;
            var pattern = SemanticLabel(sample);
            string result;
            if (Regex.IsMatch(pattern, @"^[mf]$")) result = male ? "M" : "F";
            else if (pattern == "male" || pattern == "female") result = male ? "Male" : "Female";
            else if (pattern == "男" || pattern == "女") result = male ? "男" : "女";
            else if (Regex.IsMatch(pattern, @"^[男女]/[mf]$")) result = male ? "男/M" : "女/F";
            else result = male ? "Nam" : "Nữ";
            return MatchCase(result, sample);
        }

        private static string NormalizeName(string raw, string? sample)
        {
            if (string.IsNullOrWhiteSpace(sample) || !Regex.IsMatch(SemanticLabel(raw), @"^[a-z .,'\-]+$"))
                return raw;
            var name = Compact(sample!.IndexOf(',') < 0 ? raw.Replace(',', ' ') : raw);
            return MatchCase(name, sample);
        }

        private static string MatchCase(string value, string? sample)
        {
            if (string.IsNullOrWhiteSpace(sample)) return value;
            var example = sample!.Trim();
            if (example == example.ToUpperInvariant()) return value.ToUpperInvariant();
            if (example == example.ToLowerInvariant()) return value.ToLowerInvariant();
            return Invariant.TextInfo.ToTitleCase(value.ToLowerInvariant());
        }

        private static string Compact(string text) =>
            Regex.Replace(text.Normalize(NormalizationForm.FormKC).Trim(), @"\s+", " ");

        private static string SemanticLabel(string? value)
        {
            var label = Compact(value ?? "").Normalize(NormalizationForm.FormD);
            return new string(label.Where(c => CharUnicodeInfo.GetUnicodeCategory(c) != UnicodeCategory.NonSpacingMark).ToArray())
                .ToLowerInvariant().Replace('đ', 'd');
        }

        public static bool IsDateFormat(string format)
        {
            var tokens = Regex.Replace(format, "\"[^\"]*\"|\\\\.|\\[[^\\]]*\\]", "");
            return Regex.IsMatch(tokens, "[dy]", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        }
    }
}
