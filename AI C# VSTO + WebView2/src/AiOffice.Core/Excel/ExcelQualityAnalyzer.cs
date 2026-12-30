using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelQualityRequest
    {
        public string Scope { get; set; } = "selection";
        public string? Address { get; set; }
        public int HeaderRow { get; set; }
        public string RequiredColumns { get; set; } = "";
        public string KeyColumns { get; set; } = "";
        public bool FormulaErrors { get; set; } = true;
    }

    public sealed class ExcelQualityIssue
    {
        public string Kind { get; set; } = "";
        public int Row { get; set; }
        public int Column { get; set; }
        public string Address => ExcelFillScope.CellAddress(Row, Column);
        public string Reason { get; set; } = "";
    }

    public sealed class ExcelQualityReport
    {
        public AgentSelection Target { get; set; } = new AgentSelection();
        public string Range { get; set; } = "";
        public string Rules { get; set; } = "";
        public long TotalCells { get; set; }
        public long ScannedCells { get; set; }
        public string? LastBlock { get; set; }
        public string? Error { get; set; }
        public bool Complete { get; set; }
        public Dictionary<string, int> Counts { get; } = new Dictionary<string, int>(StringComparer.Ordinal);
        public List<ExcelQualityIssue> Issues { get; } = new List<ExcelQualityIssue>();
        public string Fingerprint { get; set; } = "";
    }

    public interface IExcelQualityHost
    {
        Task<ExcelQualityReport> ScanQualityAsync(ExcelQualityRequest options, Action<ExcelQualityReport> progress, CancellationToken ct);
        Task<HostActionResult> ApplyQualityAsync(ExcelQualityReport report, string[] kinds, string? summarySheet, CancellationToken ct);
        Task<HostActionResult> NavigateQualityAsync(ExcelQualityReport report, ExcelQualityIssue issue, CancellationToken ct);
    }

    public sealed class ExcelQualityAnalyzer
    {
        public const int DetailLimit = 20_000;
        private readonly ExcelQualityReport _report;
        private readonly HashSet<int> _required;
        private readonly Dictionary<int, Dictionary<string, int>> _keys;
        private readonly HashSet<(int, int)> _reportedDuplicates = new HashSet<(int, int)>();
        private readonly int _header;
        private readonly bool _formulaErrors;

        public ExcelQualityAnalyzer(ExcelQualityReport report, IEnumerable<int> required, IEnumerable<int> keys, int header, bool formulaErrors)
        {
            _report = report;
            _required = new HashSet<int>(required);
            _keys = keys.ToDictionary(column => column, _ => new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase));
            _header = header;
            _formulaErrors = formulaErrors;
        }

        public static int[] ParseColumns(string? value)
        {
            if (string.IsNullOrWhiteSpace(value)) return Array.Empty<int>();
            return value!.Split(',').Select(raw =>
            {
                var part = raw.Trim().ToUpperInvariant();
                if (!Regex.IsMatch(part, "^[A-Z]{1,3}$", RegexOptions.CultureInvariant))
                    throw new ArgumentException("Nhập danh sách cột kiểu A,C,AA.");
                var col = part.Aggregate(0, (index, letter) => index * 26 + letter - 'A' + 1);
                if (col > 16384) throw new ArgumentException("Cột vượt giới hạn Excel.");
                return col;
            }).Distinct().ToArray();
        }

        public void Observe(int row, int column, object? value, bool formula, string? error)
        {
            if (row <= _header) return;
            if (_formulaErrors && formula && error != null)
                Add("formula", row, column, "Công thức trả lỗi " + error);
            if (value == null || value == DBNull.Value || value is string blank && string.IsNullOrWhiteSpace(blank))
            {
                if (_required.Contains(column))
                    Add(formula ? "emptyFormula" : "blank", row, column, formula ? "Công thức trả chuỗi rỗng" : "Ô bắt buộc đang trống");
                return;
            }
            if (error != null || !_keys.TryGetValue(column, out var seen)) return;
            var key = Convert.ToString(value, CultureInfo.InvariantCulture)!.Trim();
            if (seen.TryGetValue(key, out var first))
            {
                if (_reportedDuplicates.Add((first, column))) Add("duplicate", first, column, "Khóa xuất hiện nhiều lần trong cột");
                Add("duplicate", row, column, $"Khóa trùng với {ExcelFillScope.CellAddress(first, column)}");
            }
            else seen.Add(key, row);
        }

        private void Add(string kind, int row, int column, string reason)
        {
            _report.Counts.TryGetValue(kind, out var count);
            _report.Counts[kind] = count + 1;
            if (_report.Issues.Count < DetailLimit)
                _report.Issues.Add(new ExcelQualityIssue { Kind = kind, Row = row, Column = column, Reason = reason });
        }
    }
}
