using System;
using System.Text.RegularExpressions;
using System.Threading;
using AiOffice.Core.Agent;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelWriteScope : IDisposable
    {
        private static readonly AsyncLocal<ExcelWriteScope?> Active = new AsyncLocal<ExcelWriteScope?>();
        private readonly ExcelWriteScope? _previous;
        public AgentSelection Target { get; }
        public bool IncludeHidden { get; }
        public static ExcelWriteScope? Current => Active.Value;
        public const string TargetChanged = "Workbook, sheet hoặc vùng chọn Excel đã thay đổi. Hãy gửi lại yêu cầu từ đúng đích.";

        private ExcelWriteScope(AgentSelection target, bool includeHidden)
        {
            _previous = Active.Value;
            Target = target;
            IncludeHidden = includeHidden;
            Active.Value = this;
        }

        public static ExcelWriteScope? Begin(AgentSelection? target, bool includeHidden = false) =>
            target == null ? null : new ExcelWriteScope(target, includeHidden);

        public static bool Matches(AgentSelection expected, AgentSelection actual) =>
            expected.Areas == 1 && actual.Areas == 1 &&
            !string.IsNullOrEmpty(expected.DocumentKey) && expected.DocumentKey == actual.DocumentKey &&
            !string.IsNullOrWhiteSpace(expected.TargetKey) && expected.TargetKey == actual.TargetKey &&
            !string.IsNullOrWhiteSpace(expected.SheetName) && expected.SheetName == actual.SheetName &&
            !string.IsNullOrWhiteSpace(expected.Address) && expected.Address == actual.Address;

        public static bool RequestsHiddenCells(string? goal)
        {
            if (string.IsNullOrWhiteSpace(goal)) return false;
            var options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
            return !Regex.IsMatch(goal, @"\b(?:không|đừng|bỏ qua|exclude|skip)[^.!?\r\n]{0,60}\b(?:ẩn|hidden)\b", options) &&
                Regex.IsMatch(goal, @"\b(?:bao gồm|kể cả|cả|include|including)\s+(?:(?:các|mọi|all|the)\s+)?(?:(?:ô|hàng|dòng|cột)\s+(?:đang\s+|bị\s+)?)?(?:ẩn|hidden)\b", options);
        }

        public void Dispose() => Active.Value = _previous;
    }

    public sealed class ExcelTargetChangedException : InvalidOperationException
    {
        public ExcelTargetChangedException() : base(ExcelWriteScope.TargetChanged) { }
    }
}
