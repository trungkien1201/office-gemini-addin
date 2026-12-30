using System;
using System.Collections.Generic;
using System.Text;
using System.Text.Json.Serialization;
using System.Text.RegularExpressions;

namespace AiOffice.Core.Excel
{
    public sealed class ColumnScanInfo
    {
        [JsonPropertyName("index")]
        public int Index { get; set; }

        [JsonPropertyName("letter")]
        public string Letter { get; set; } = string.Empty;

        [JsonPropertyName("header")]
        public string Header { get; set; } = string.Empty;

        [JsonPropertyName("inferredType")]
        public string InferredType { get; set; } = "text";

        [JsonPropertyName("hasFormulas")]
        public bool HasFormulas { get; set; }

        [JsonPropertyName("sampleValues")]
        public List<string> SampleValues { get; set; } = new List<string>();

        [JsonPropertyName("sampleFormulasR1C1")]
        public List<string> SampleFormulasR1C1 { get; set; } = new List<string>();

        [JsonPropertyName("sampleFormulasA1")]
        public List<string> SampleFormulasA1 { get; set; } = new List<string>();

        [JsonPropertyName("formulaErrors")]
        public List<CellFormulaError> FormulaErrors { get; set; } = new List<CellFormulaError>();
    }

    public sealed class CellFormulaError
    {
        [JsonPropertyName("rowOffset")]
        public int RowOffset { get; set; }

        [JsonPropertyName("cell")]
        public string? Cell { get; set; }

        [JsonPropertyName("error")]
        public string Error { get; set; } = string.Empty;
    }

    public sealed class SheetScanInfo
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("address")]
        public string Address { get; set; } = "A1";

        [JsonPropertyName("isEmpty")]
        public bool IsEmpty { get; set; }

        [JsonPropertyName("isProtected")]
        public bool IsProtected { get; set; }

        [JsonPropertyName("rowCount")]
        public int RowCount { get; set; }

        [JsonPropertyName("columnCount")]
        public int ColumnCount { get; set; }

        [JsonPropertyName("fingerprint")]
        public string Fingerprint { get; set; } = string.Empty;

        [JsonPropertyName("crossSheetRefs")]
        public List<string> CrossSheetRefs { get; set; } = new List<string>();

        [JsonPropertyName("sampleFormulasR1C1")]
        public List<string> SampleFormulasR1C1 { get; set; } = new List<string>();

        [JsonPropertyName("columns")]
        public List<ColumnScanInfo> Columns { get; set; } = new List<ColumnScanInfo>();

        [JsonPropertyName("errors")]
        public List<CellFormulaError> Errors { get; set; } = new List<CellFormulaError>();

        [JsonPropertyName("formulaCount")]
        public int FormulaCount { get; set; }

        [JsonPropertyName("errorCount")]
        public int ErrorCount { get; set; }

        [JsonPropertyName("tables")]
        public List<string> Tables { get; set; } = new List<string>();

        [JsonPropertyName("charts")]
        public List<string> Charts { get; set; } = new List<string>();

        [JsonPropertyName("pivotTables")]
        public List<string> PivotTables { get; set; } = new List<string>();

        [JsonPropertyName("shapeCount")]
        public int ShapeCount { get; set; }

        [JsonPropertyName("shapes")]
        public List<string> Shapes { get; set; } = new List<string>();

        [JsonPropertyName("hasAutoFilter")]
        public bool HasAutoFilter { get; set; }

        [JsonPropertyName("autoFilterRange")]
        public string? AutoFilterRange { get; set; }

        [JsonPropertyName("hasFreezePanes")]
        public bool HasFreezePanes { get; set; }

        [JsonPropertyName("freezeLocation")]
        public string? FreezeLocation { get; set; }

        [JsonPropertyName("pageSetupSummary")]
        public string? PageSetupSummary { get; set; }
    }

    public sealed class WorkbookScanSummary
    {
        [JsonPropertyName("totalSheets")]
        public int TotalSheets { get; set; }

        [JsonPropertyName("totalFormulas")]
        public int TotalFormulas { get; set; }

        [JsonPropertyName("totalErrors")]
        public int TotalErrors { get; set; }
    }

    public sealed class WorkbookScanResult
    {
        [JsonPropertyName("sheets")]
        public List<SheetScanInfo> Sheets { get; set; } = new List<SheetScanInfo>();

        [JsonPropertyName("dependencyGraph")]
        public Dictionary<string, List<string>> DependencyGraph { get; set; } = new Dictionary<string, List<string>>();

        [JsonPropertyName("summary")]
        public WorkbookScanSummary Summary { get; set; } = new WorkbookScanSummary();

        [JsonPropertyName("digest")]
        public string Digest { get; set; } = string.Empty;

        [JsonPropertyName("scannedAt")]
        public string ScannedAt { get; set; } = DateTime.UtcNow.ToString("O");
    }

    /// <summary>
    /// Pure analysis and digest formatting for Excel workbooks.
    /// Port of src/workbookScanner.js helpers.
    /// </summary>
    public static class WorkbookScanAnalyzer
    {
        private static readonly HashSet<string> FormulaErrors = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
        {
            "#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#GETTING_DATA"
        };

        private static readonly Regex CrossSheetRegex = new Regex(@"(?:'([^']+)'|([A-Za-z0-9_\p{L}]+))!", RegexOptions.Compiled);

        public static string InferCellType(object? value)
        {
            if (value == null) return "empty";
            var str = Convert.ToString(value)?.Trim() ?? string.Empty;
            if (str.Length == 0) return "empty";
            if (str.StartsWith("=", StringComparison.Ordinal)) return "formula";
            if (value is bool || Regex.IsMatch(str, "^(true|false)$", RegexOptions.IgnoreCase)) return "boolean";
            if (value is int || value is long || value is float || value is double || value is decimal) return "number";
            if (Regex.IsMatch(str, @"^0\d{8,11}$")) return "phone";
            if (Regex.IsMatch(str, @"^-?\d+(?:\.\d+)?$")) return "number";
            if (Regex.IsMatch(str, @"^\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}$")) return "date";
            return "text";
        }

        public static string InferColumnType(IEnumerable<object?> samples)
        {
            if (samples == null) return "empty";
            var counts = new Dictionary<string, int>(StringComparer.Ordinal);
            foreach (var sample in samples)
            {
                var inferred = InferCellType(sample);
                if (inferred == "empty") continue;
                counts.TryGetValue(inferred, out var curr);
                counts[inferred] = curr + 1;
            }
            if (counts.Count == 0) return "empty";

            var bestType = "text";
            var bestCount = 0;
            foreach (var kv in counts)
            {
                if (kv.Value > bestCount)
                {
                    bestCount = kv.Value;
                    bestType = kv.Key;
                }
            }
            return bestType;
        }

        public static List<string> ExtractCrossSheetRefs(IEnumerable<string?> formulas)
        {
            var refs = new List<string>();
            var seen = new HashSet<string>(StringComparer.Ordinal);
            if (formulas == null) return refs;

            foreach (var formula in formulas)
            {
                if (string.IsNullOrWhiteSpace(formula)) continue;
                foreach (Match match in CrossSheetRegex.Matches(formula!))
                {
                    var name = !string.IsNullOrEmpty(match.Groups[1].Value) ? match.Groups[1].Value : match.Groups[2].Value;
                    if (!string.IsNullOrEmpty(name) && seen.Add(name))
                    {
                        refs.Add(name);
                    }
                }
            }
            return refs;
        }

        public static string ColIndexToLetter(int colIndexZeroBased)
        {
            var num = Math.Max(0, colIndexZeroBased) + 1;
            var sb = new StringBuilder();
            while (num > 0)
            {
                var mod = (num - 1) % 26;
                sb.Insert(0, (char)('A' + mod));
                num = (num - mod - 1) / 26;
            }
            return sb.ToString();
        }

        public static int LetterToColIndex(string? columnLetter)
        {
            if (string.IsNullOrWhiteSpace(columnLetter)) return 0;
            var upper = columnLetter!.Trim().ToUpperInvariant();
            var result = 0;
            foreach (var ch in upper)
            {
                if (ch < 'A' || ch > 'Z') break;
                result = result * 26 + (ch - 'A' + 1);
            }
            return Math.Max(0, result - 1);
        }

        public static bool IsFormulaError(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return false;
            return FormulaErrors.Contains(value!.Trim());
        }

        public static string ComputeSheetFingerprint(string sheetName, string address, int rowCount, int colCount, string? firstVal)
        {
            var raw = $"{sheetName}|{address}|{rowCount}x{colCount}|{firstVal ?? string.Empty}";
            uint hash = 2166136261;
            foreach (var ch in raw)
            {
                hash ^= ch;
                hash *= 16777619;
            }
            return hash.ToString("x8");
        }

        public static string ComputeWriteFingerprint(string workbookKey, string sheetCodeName, string sheetName, string address,
            string rangeFingerprint) => AiOffice.Core.Agent.AgentSelection.Fingerprint(
                System.Text.Json.JsonSerializer.Serialize(new[] { workbookKey, sheetCodeName, sheetName, address, rangeFingerprint }));

        public static string GenerateWorkbookDigest(WorkbookScanResult? scanResult)
        {
            if (scanResult == null || scanResult.Sheets.Count == 0)
            {
                return "Workbook hiện tại không có dữ liệu.";
            }

            var sb = new StringBuilder();
            sb.AppendLine("=== TỔNG QUAN WORKBOOK HIỆN TẠI ===");
            sb.AppendLine($"Số sheet: {scanResult.Sheets.Count} | Tổng công thức: {scanResult.Summary.TotalFormulas} | Lỗi phát hiện: {scanResult.Summary.TotalErrors}");

            foreach (var sh in scanResult.Sheets)
            {
                sb.AppendLine();
                sb.AppendLine($"## Sheet: '{sh.Name}'");
                if (sh.IsEmpty)
                {
                    sb.AppendLine("  Trạng thái: Trống (Không có dữ liệu)");
                    continue;
                }
                if (sh.IsProtected)
                {
                    sb.AppendLine("  CẢNH BÁO: Sheet đang bị khóa bảo vệ (Protected)!");
                }
                sb.AppendLine($"  UsedRange: {sh.Address} ({sh.RowCount} dòng x {sh.ColumnCount} cột)");
                if (!string.IsNullOrEmpty(sh.Fingerprint))
                {
                    sb.AppendLine($"  Fingerprint: {sh.Fingerprint}");
                }
                if (sh.Tables != null && sh.Tables.Count > 0)
                {
                    sb.AppendLine("  Tables: " + string.Join(", ", sh.Tables));
                }
                if (sh.Charts != null && sh.Charts.Count > 0)
                {
                    sb.AppendLine("  Charts: " + string.Join(", ", sh.Charts));
                }
                if (sh.PivotTables != null && sh.PivotTables.Count > 0)
                {
                    sb.AppendLine("  PivotTables: " + string.Join(", ", sh.PivotTables));
                }
                if (sh.ShapeCount > 0 || (sh.Shapes != null && sh.Shapes.Count > 0))
                {
                    var shapeNames = sh.Shapes != null && sh.Shapes.Count > 0
                        ? string.Join(", ", sh.Shapes)
                        : string.Empty;
                    var count = sh.ShapeCount > 0 ? sh.ShapeCount : sh.Shapes!.Count;
                    sb.AppendLine(string.IsNullOrEmpty(shapeNames)
                        ? $"  Shapes: {count}"
                        : $"  Shapes ({count}): {shapeNames}");
                }
                if (sh.HasAutoFilter)
                {
                    sb.AppendLine("  AutoFilter: " + (string.IsNullOrWhiteSpace(sh.AutoFilterRange) ? "Đang bật" : sh.AutoFilterRange));
                }
                if (sh.HasFreezePanes)
                {
                    sb.AppendLine("  FreezePanes: " + (string.IsNullOrWhiteSpace(sh.FreezeLocation) ? "Đang bật" : sh.FreezeLocation));
                }
                if (!string.IsNullOrWhiteSpace(sh.PageSetupSummary))
                {
                    sb.AppendLine($"  PageSetup: {sh.PageSetupSummary}");
                }
                if (sh.CrossSheetRefs.Count > 0)
                {
                    sb.AppendLine("  Tham chiếu đến: " + string.Join(", ", sh.CrossSheetRefs.ConvertAll(r => $"'{r}'")));
                }
                if (sh.SampleFormulasR1C1.Count > 0)
                {
                    sb.AppendLine("  Công thức mẫu R1C1: " + string.Join("; ", sh.SampleFormulasR1C1));
                }
                if (sh.Columns.Count > 0)
                {
                    sb.AppendLine("  Cấu trúc các cột:");
                    foreach (var col in sh.Columns)
                    {
                        var info = new StringBuilder();
                        info.Append($"    - {col.Letter} ({col.Header}): {col.InferredType}");
                        if (col.HasFormulas && col.SampleFormulasR1C1.Count > 0)
                        {
                            info.Append(" | Công thức R1C1: ").Append(string.Join("; ", col.SampleFormulasR1C1));
                        }
                        else if (col.SampleValues.Count > 0)
                        {
                            info.Append(" | Mẫu: ").Append(string.Join(", ", col.SampleValues.GetRange(0, Math.Min(2, col.SampleValues.Count))));
                        }
                        if (col.FormulaErrors.Count > 0)
                        {
                            info.Append(" | Lỗi: ").Append(string.Join(", ", col.FormulaErrors.ConvertAll(e => e.Error)));
                        }
                        sb.AppendLine(info.ToString());
                    }
                }
                if (sh.Errors.Count > 0)
                {
                    sb.AppendLine("  Lỗi công thức phát hiện:");
                    foreach (var err in sh.Errors)
                    {
                        var label = !string.IsNullOrEmpty(err.Cell) ? err.Cell : $"Dòng {err.RowOffset}";
                        sb.AppendLine($"    - {label}: {err.Error}");
                    }
                }
            }

            sb.AppendLine();
            sb.AppendLine("=== HƯỚNG DẪN KẾ HOẠCH CHO AI ===");
            sb.AppendLine("- Bắt buộc dùng R1C1 hoặc địa chỉ A1 chuẩn tiếng Anh (dấu phẩy ',' phân cách đối số).");
            sb.AppendLine("- Tương thích Excel 2019 trở về trước (INDEX/MATCH, VLOOKUP, SUMIFS, IFERROR... Không dùng XLOOKUP/FILTER/LET/LAMBDA).");

            return sb.ToString();
        }
    }
}
