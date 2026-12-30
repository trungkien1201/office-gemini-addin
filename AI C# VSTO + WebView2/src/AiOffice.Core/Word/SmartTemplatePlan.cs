using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;

namespace AiOffice.Core.Word
{
    public static class SmartTemplatePlan
    {
        private static readonly CultureInfo Vietnamese = CultureInfo.GetCultureInfo("vi-VN");
        private static readonly CultureInfo Invariant = CultureInfo.InvariantCulture;
        private static readonly string[] NumberWords = { "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín" };
        private static readonly Regex FileToken = new Regex(@"\{\{\s*([^{}\r\n]{1,120}?)\s*\}\}", RegexOptions.Compiled);
        private static readonly Regex DeviceName = new Regex(@"^(?:CON|PRN|AUX|NUL|COM[0-9¹²³]|LPT[0-9¹²³])(?:\.|$)",
            RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
        public static IReadOnlyList<string> Formats { get; } =
            Array.AsReadOnly(new[] { "original", "upper", "lower", "title", "date", "longDate", "currency", "moneyWords", "decimal", "identifier", "sequence" });

        public static string NormalizeLabel(string name)
        {
            var result = new StringBuilder();
            foreach (var ch in name.Normalize(NormalizationForm.FormD))
            {
                if (ch == 'đ' || ch == 'Đ') result.Append('d');
                else if (char.GetUnicodeCategory(ch) != UnicodeCategory.NonSpacingMark && char.IsLetterOrDigit(ch))
                    result.Append(char.ToLowerInvariant(ch));
            }
            return result.ToString();
        }

        public static List<SmartBinding> Suggest(IReadOnlyList<SmartField> fields, IReadOnlyList<SmartColumn> columns)
        {
            var byLabel = columns.Where(column => column.Name.Length > 0).ToLookup(column => NormalizeLabel(column.Name));
            return fields.Select(field =>
            {
                var matches = byLabel[NormalizeLabel(field.Name)].ToArray();
                var eligible = field.Warning == null && field.Kind != "bracket" && matches.Length == 1;
                var source = eligible ? matches[0] : null;
                var format = source != null && ExcelFillValue.IsIdentifier(ExcelFillValue.ClassifyHeader(source.Name)) ? "identifier" : "original";
                return new SmartBinding { Field = field.Id, Column = source?.Id, Format = format };
            }).ToList();
        }

        public static string Signature<T>(T data) => AgentSelection.Fingerprint(JsonSerializer.Serialize(data));

        public static void Validate(SmartPreset preset)
        {
            if (preset.Mode is not ("docx" or "pdf" or "both") || string.IsNullOrWhiteSpace(preset.FilePattern) ||
                preset.FilePattern.Length > 160 || preset.Bindings == null || preset.Bindings.Count > 300)
                throw new ArgumentException("Chọn định dạng xuất, mẫu tên file và ánh xạ hợp lệ.");
            var fields = new HashSet<string>(StringComparer.Ordinal);
            foreach (var binding in preset.Bindings)
            {
                if (binding == null || string.IsNullOrWhiteSpace(binding.Field) || binding.Field.Length > 140 || !fields.Add(binding.Field) ||
                    !Formats.Contains(binding.Format) || binding.Column?.Length > 8 || binding.Digits < 0 || binding.Digits > 12 ||
                    binding.Default == null || binding.Default.Length > 1000 || binding.Prefix == null || binding.Prefix.Length > 100 ||
                    binding.Suffix == null || binding.Suffix.Length > 100)
                    throw new ArgumentException("Có ánh xạ bị trùng hoặc tùy chọn định dạng không hợp lệ.");
            }
        }

        public static List<SmartRecord> Preview(SmartExcelPage schema, IReadOnlyList<SmartRow> rows, IReadOnlyList<SmartField> fields,
            SmartPreset preset, string folder)
        {
            Validate(preset);
            var columns = schema.Columns.Select((column, i) => (column, i)).ToDictionary(item => item.column.Id, StringComparer.Ordinal);
            var fieldLookup = fields.ToDictionary(field => field.Id, StringComparer.Ordinal);
            foreach (var binding in preset.Bindings)
                if (!fieldLookup.TryGetValue(binding.Field, out var field) ||
                    binding.Column != null && !columns.ContainsKey(binding.Column) ||
                    field.Warning != null && (binding.Required || binding.Column != null || binding.Default.Length != 0 || binding.Format == "sequence"))
                    throw new InvalidOperationException("Mẫu hoặc cột của ánh xạ đã đổi. Hãy kiểm tra lại.");
            if (!preset.Bindings.Any(binding => binding.Column != null || binding.Default.Length > 0 || binding.Format == "sequence"))
                throw new InvalidOperationException("Chọn ít nhất một trường cần điền.");

            var records = new List<SmartRecord>(rows.Count);
            var knownColumns = schema.Columns.Where(column => column.Name.Length > 0)
                .GroupBy(column => NormalizeLabel(column.Name)).ToDictionary(group => group.Key, group => group.ToArray(), StringComparer.Ordinal);
            for (var i = 0; i < rows.Count; i++)
            {
                var row = rows[i];
                var result = new SmartRecord { Row = row.Row };
                var sequence = (i + 1).ToString(Invariant);
                foreach (var binding in preset.Bindings)
                {
                    var field = fieldLookup[binding.Field];
                    var cell = binding.Column == null ? new SmartCell() : row.Cells[columns[binding.Column].i];
                    var raw = string.IsNullOrWhiteSpace(cell.Raw) && !string.IsNullOrWhiteSpace(binding.Default)
                        ? new SmartCell { Raw = binding.Default, Kind = "text" } : cell;
                    var mayWrite = binding.Column != null || binding.Default.Length > 0 || binding.Format == "sequence";
                    if (binding.Required && string.IsNullOrWhiteSpace(raw.Raw) && binding.Format != "sequence")
                        result.Issues.Add(field.Name + " thiếu dữ liệu bắt buộc.");
                    else if (mayWrite)
                    {
                        try
                        {
                            var value = FormatValue(raw, binding.Format, binding.Digits, i + 1, schema.Date1904);
                            result.Values[field.Id] = binding.Prefix + value + binding.Suffix;
                        }
                        catch (FormatException error) { result.Issues.Add(field.Name + ": " + error.Message); }
                    }
                }

                string ResolveName(string token)
                {
                    var name = NormalizeLabel(token);
                    var mapped = fields.Where(field => NormalizeLabel(field.Name) == name && result.Values.ContainsKey(field.Id))
                        .Select(field => result.Values[field.Id]).Distinct(StringComparer.Ordinal).ToArray();
                    if (mapped.Length == 1) return mapped[0];
                    if (mapped.Length > 1) return "";
                    if (name == "stt") return sequence;
                    return knownColumns.TryGetValue(name, out var hits) && hits.Length == 1
                        ? Original(row.Cells[columns[hits[0].Id].i]) : "";
                }
                var fileName = FileToken.Replace(preset.FilePattern, match =>
                {
                    var value = ResolveName(match.Groups[1].Value);
                    if (string.IsNullOrWhiteSpace(value)) result.Issues.Add("Tên file thiếu hoặc không xác định trường " + match.Groups[1].Value + ".");
                    return value;
                }).Normalize(NormalizationForm.FormC);
                if (fileName.Contains("{{") || fileName.Contains("}}") || !IsSafeFileName(fileName))
                    result.Issues.Add("Tên file chứa ký tự không hợp lệ, quá dài hoặc là tên dành riêng.");
                else
                {
                    result.FileName = fileName;
                    foreach (var extension in Extensions(preset.Mode))
                        if (File.Exists(Path.Combine(folder, fileName + extension)) || Directory.Exists(Path.Combine(folder, fileName + extension)))
                            result.Issues.Add("Đích đã tồn tại " + fileName + extension + ".");
                }
                records.Add(result);
            }
            foreach (var duplicate in records.Where(result => result.FileName.Length > 0)
                .GroupBy(result => result.FileName, StringComparer.OrdinalIgnoreCase).Where(group => group.Count() > 1))
                foreach (var result in duplicate) result.Issues.Add("Tên file trùng trong lô " + duplicate.Key + ".");
            return records;
        }

        public static IEnumerable<string> Extensions(string mode)
        {
            if (mode != "pdf") yield return ".docx";
            if (mode != "docx") yield return ".pdf";
        }

        public static bool IsSafeFileName(string value) => !string.IsNullOrWhiteSpace(value) && value.Length <= 120 &&
            value == value.Trim() && !value.EndsWith(".", StringComparison.Ordinal) &&
            !value.Any(ch => char.IsControl(ch) || "<>:\"/\\|?*".IndexOf(ch) >= 0) && !DeviceName.IsMatch(value);

        public static string FormatValue(SmartCell cell, string format, int digits, int index, bool date1904)
        {
            if (format == "sequence") return index.ToString("D" + Math.Max(1, digits), Invariant);
            if (cell.Kind == "error") throw new FormatException("Ô nguồn có lỗi Excel.");
            if (string.IsNullOrWhiteSpace(cell.Raw)) return "";
            var display = Original(cell);
            switch (format)
            {
                case "original": return display;
                case "upper": return display.ToUpper(Vietnamese);
                case "lower": return display.ToLower(Vietnamese);
                case "title": return Vietnamese.TextInfo.ToTitleCase(display.ToLower(Vietnamese));
                case "date":
                case "longDate":
                    var date = ReadDate(cell, date1904);
                    return format == "date" ? date.ToString("dd/MM/yyyy", Invariant) :
                        $"Ngày {date.Day:D2} tháng {date.Month:D2} năm {date.Year:D4}";
                case "currency": return ReadNumber(cell).ToString("N0", Vietnamese) + " ₫";
                case "moneyWords": return ReadMoneyWords(ReadNumber(cell));
                case "decimal": return ReadNumber(cell).ToString("N" + digits, Vietnamese);
                case "identifier":
                    if (cell.Kind != "text" && !(cell.Kind == "number" && Regex.IsMatch(cell.Format, @"^0{2,}$") &&
                        Regex.IsMatch(cell.Raw, @"^[0-9]{1,15}$") && Regex.IsMatch(display, @"^[0-9]{1,128}$")))
                        throw new FormatException("Mã dạng số thiếu định dạng đủ tin cậy để giữ chữ số. Hãy dùng ô Text hoặc định dạng số 0 cố định.");
                    return display;
                default: throw new FormatException("Kiểu định dạng chưa được hỗ trợ.");
            }
        }

        public static string Original(SmartCell cell) => cell.Kind == "text" ? cell.Raw :
            string.IsNullOrWhiteSpace(cell.Display) || Regex.IsMatch(cell.Display!, @"^#+$") ? cell.Raw : cell.Display!;

        private static DateTime ReadDate(SmartCell cell, bool date1904)
        {
            if (cell.Kind == "date" && double.TryParse(cell.Raw, NumberStyles.Float, Invariant, out var serial) &&
                serial >= (date1904 ? 0 : 1) && serial < (date1904 ? 2957004 - 1462 : 2957004) &&
                (date1904 || Math.Floor(serial) != 60))
                return DateTime.FromOADate(serial + (date1904 ? 1462 : serial < 60 ? 1 : 0));
            if (cell.Kind == "text" && ExcelFillValue.TryReadDate(cell.Raw, out var date)) return date;
            throw new FormatException("Ngày không hợp lệ. Dùng ô kiểu ngày hoặc văn bản ngày có định dạng rõ.");
        }

        private static decimal ReadNumber(SmartCell cell)
        {
            if (cell.Kind == "number" && decimal.TryParse(cell.Raw, NumberStyles.Float, Invariant, out var parsed)) return parsed;
            var number = Regex.Replace(cell.Raw.Trim(), @"\s*(?:₫|đ|VND)$", "", RegexOptions.IgnoreCase);
            if (cell.Kind == "text" && Regex.IsMatch(number, @"^-?(?:[0-9]+|[0-9]{1,3}(?:\.[0-9]{3})+)(?:,[0-9]+)?$") &&
                decimal.TryParse(number, NumberStyles.Number, Vietnamese, out parsed)) return parsed;
            throw new FormatException("Số không hợp lệ. Dùng ô kiểu số hoặc chuỗi theo định dạng vi-VN.");
        }

        public static string ReadMoneyWords(decimal value)
        {
            if (value != decimal.Truncate(value) || Math.Abs(value) > 999999999999999m)
                throw new FormatException("Số tiền bằng chữ cần số đồng nguyên có tối đa 15 chữ số.");
            if (value == 0) return "Không đồng";
            var groups = Math.Abs((long)value).ToString(Invariant);
            groups = groups.PadLeft((groups.Length + 2) / 3 * 3, '0');
            var units = new[] { "", " nghìn", " triệu", " tỷ", " nghìn tỷ" };
            var parts = new List<string>();
            for (var offset = 0; offset < groups.Length; offset += 3)
            {
                var hundred = groups[offset] - '0';
                var ten = groups[offset + 1] - '0';
                var one = groups[offset + 2] - '0';
                if (hundred + ten + one == 0) continue;
                var words = new List<string>();
                if (hundred > 0 || offset > 0) words.Add(NumberWords[hundred] + " trăm");
                if (ten == 1) words.Add("mười");
                if (ten > 1) words.Add(NumberWords[ten] + " mươi");
                if (ten == 0 && one > 0 && words.Count > 0) words.Add("lẻ");
                if (one > 0) words.Add(one == 1 && ten > 1 ? "mốt" : one == 5 && ten > 0 ? "lăm" : NumberWords[one]);
                parts.Add(string.Join(" ", words) + units[(groups.Length - offset) / 3 - 1]);
            }
            var text = (value < 0 ? "âm " : "") + string.Join(" ", parts) + " đồng";
            return char.ToUpper(text[0], Vietnamese) + text.Substring(1);
        }
    }
}
