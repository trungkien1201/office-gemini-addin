using System;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Host;

namespace AiOffice.Core.Agent
{
    public enum ExcelQuickEditKind { Number, Text, Fill, Bold, Center, BoldTableHeader }

    public sealed class ExcelQuickEdit
    {
        public const int MaxLocalStyleCells = 2048;
        private const string Cell = @"\$?[A-Z]{1,3}\$?[1-9][0-9]{0,6}";
        private const string Range = "(?<range>" + Cell + "(?::" + Cell + ")?)";
        private const string Prefix = @"\A(?:hãy\s+|vui lòng\s+)?";
        private const string End = @"[.!]?\z";
        private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;
        private static readonly Regex NumberCommand = new Regex(Prefix +
            @"(?:sửa số liệu Excel:\s*)?(?:đổi|sửa)\s+(?:ô\s+)?" + Range +
            @"\s+thành\s+(?<value>-?(?:0|[1-9][0-9]{0,14}))(?:\.\s+chỉ sửa (?<only>" + Cell +
            @") và giữ nguyên nội dung các ô còn lại)?" + End, Options);
        private static readonly Regex TextCommand = new Regex(Prefix +
            @"ghi (?:chữ|văn bản)\s+(?:""(?<quoted>[^""\r\n]{1,240})""|“(?<quoted>[^”\r\n]{1,240})”|(?<plain>[\p{L}\p{M}\p{N} ]{1,120}))\s+vào\s+(?:ô\s+)?" + Range + End, Options);
        private static readonly Regex StyleCommand = new Regex(Prefix +
            @"(?:(?<bold>in đậm)|(?<center>căn giữa)|tô(?: màu)?\s+(?<color>đỏ|vàng|xanh lá|xanh dương|cam|tím))\s+(?:(?:vùng|ô)\s+)?" + Range + End, Options);
        private static readonly Regex HeaderCommand = new Regex(Prefix + @"in đậm hàng tiêu đề" + End, Options);
        private static readonly Regex BlankFormatCommand = new Regex(Prefix +
            @"(?:chỉ\s+)?tô ô (?:thiếu|trống)\s+(?:trong\s+)?(?:vùng\s+)?" + Range +
            @"(?: bằng định dạng có điều kiện)?(?:, giữ nguyên font và độ rộng cột)?(?:\. Giữ nguyên nội dung mọi ô)?" + End, Options);

        public ExcelQuickEditKind Kind { get; }
        public string Address { get; }
        public string Value { get; }
        public bool IsValue => Kind == ExcelQuickEditKind.Number || Kind == ExcelQuickEditKind.Text;

        private ExcelQuickEdit(ExcelQuickEditKind kind, string address, string value = "")
        { Kind = kind; Address = address; Value = value; }

        internal static ExcelQuickEdit? Parse(string goal)
        {
            var text = goal.Trim();
            if (text.Length > 360 || text.IndexOfAny(new[] { '\r', '\n', '\t' }) >= 0) return null;
            var number = NumberCommand.Match(text);
            var address = AddressOf(number);
            if (address != null && !address.Contains(":") && (!number.Groups["only"].Success ||
                CleanAddress(number.Groups["only"].Value) == address))
                return new ExcelQuickEdit(ExcelQuickEditKind.Number, address, number.Groups["value"].Value);

            var literal = TextCommand.Match(text);
            address = AddressOf(literal);
            if (address != null && !address.Contains(":"))
            {
                var quoted = literal.Groups["quoted"];
                var value = quoted.Success ? quoted.Value : literal.Groups["plain"].Value.Trim();
                // Unquoted text can be a description or an instruction with a second action.
                if (!string.IsNullOrWhiteSpace(value) && (quoted.Success || (!Regex.IsMatch(value,
                    @"\b(?:vào|rồi|sau đó|từ|theo|ở trên|ở dưới|như trên|giống|đã nêu|tiếp theo|và)\b", Options))))
                    return new ExcelQuickEdit(ExcelQuickEditKind.Text, address, value);
            }

            var style = StyleCommand.Match(text);
            address = AddressOf(style);
            if (address != null && CellCount(address) <= MaxLocalStyleCells)
            {
                if (style.Groups["bold"].Success) return new ExcelQuickEdit(ExcelQuickEditKind.Bold, address);
                if (style.Groups["center"].Success) return new ExcelQuickEdit(ExcelQuickEditKind.Center, address);
                var color = style.Groups["color"].Value.ToLowerInvariant() switch
                {
                    "đỏ" => "#FF0000", "vàng" => "#FFFF00", "xanh lá" => "#00B050",
                    "xanh dương" => "#0070C0", "cam" => "#FFA500", _ => "#800080"
                };
                return new ExcelQuickEdit(ExcelQuickEditKind.Fill, address, color);
            }
            return HeaderCommand.IsMatch(text) ? new ExcelQuickEdit(ExcelQuickEditKind.BoldTableHeader, "") : null;
        }

        internal static string? MatchBlankFormatting(string goal) =>
            goal.Length <= 200 ? AddressOf(BlankFormatCommand.Match(goal.Trim())) : null;

        private static string? AddressOf(Match match)
        {
            if (!match.Success) return null;
            var address = CleanAddress(match.Groups["range"].Value);
            foreach (var cell in address.Split(':'))
            {
                var (column, row) = Position(cell);
                if (column > 16384 || row > 1048576) return null;
            }
            return address;
        }

        private static long CellCount(string address)
        {
            var cells = address.Split(':');
            if (cells.Length == 1) return 1;
            var (left, top) = Position(cells[0]);
            var (right, bottom) = Position(cells[1]);
            return (long)(Math.Abs(left - right) + 1) * (Math.Abs(top - bottom) + 1);
        }

        private static (int Column, int Row) Position(string cell)
        {
            var column = 0;
            var i = 0;
            while (cell[i] >= 'A' && cell[i] <= 'Z') column = column * 26 + cell[i++] - 'A' + 1;
            return (column, int.Parse(cell.Substring(i), System.Globalization.CultureInfo.InvariantCulture));
        }

        private static string CleanAddress(string address) => address.Replace("$", "").ToUpperInvariant();
    }

    public interface IExcelQuickEditHost
    {
        Task<HostActionResult> ApplyQuickEditAsync(ExcelQuickEdit operation, AgentSelection selection,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, bool allowAutoApply, CancellationToken ct);
    }
}
