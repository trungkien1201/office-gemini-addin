using System;
using System.Security.Cryptography;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Host;

namespace AiOffice.Core.Agent
{
    public interface IAgentSelectionHost
    {
        Task<AgentSelection> CaptureAgentSelectionAsync(CancellationToken ct);
        Task<string> GetAgentDocumentKeyAsync(CancellationToken ct);
    }

    public sealed class AgentSelection
    {
        public string DocumentKey { get; set; } = string.Empty;
        public string DocumentName { get; set; } = string.Empty;
        public string? SheetName { get; set; }
        public string? Address { get; set; }
        public int Areas { get; set; }
        public int? TableIndex { get; set; }
        public int? Row { get; set; }
        public int? Column { get; set; }
        public int? ColumnSpan { get; set; }

        private object? _documentIdentityReference;
        private object? _partIdentityReference;

        // Retain the source RCWs while a session uses their runtime identities.
        public void RetainComIdentity(object document, object? part)
        {
            _documentIdentityReference = document;
            _partIdentityReference = part;
        }
        public int? Start { get; set; }
        public int? End { get; set; }
        public string? TargetKey { get; set; }

        public static bool IsSelectionRequest(string? goal) => Regex.IsMatch(goal ?? string.Empty,
            @"vùng (?:đang )?(?:bôi đen|chọn)|vùng này|cột này|ô (?:này|đang chọn)|bảng (?:này|đang chọn)|đoạn này|\b(?:selected range|(?:this|selected) column|current selection|this table)\b",
            RegexOptions.IgnoreCase);

        public string ResolveExcel(ref string? sheet, ref string? address)
        {
            var selectedAddress = Address;
            var selectedSheet = SheetName;
            if (Areas != 1 || string.IsNullOrWhiteSpace(selectedSheet) || string.IsNullOrWhiteSpace(selectedAddress))
                return "Hãy chọn một vùng Excel liền nhau rồi gửi lại yêu cầu.";
            if (!string.IsNullOrWhiteSpace(sheet) && !string.Equals(sheet, selectedSheet, StringComparison.OrdinalIgnoreCase) ||
                !string.IsNullOrWhiteSpace(address) && !string.Equals(address!.Replace("$", ""), selectedAddress, StringComparison.OrdinalIgnoreCase))
                return "Đích được nêu khác vùng Excel đã chọn. Hãy xác nhận lại sheet và vùng cần sửa.";
            sheet = selectedSheet;
            address = selectedAddress;
            return string.Empty;
        }

        public string ResolveWord(int? table, int? column, out int tableIndex, out int? columnIndex)
        {
            tableIndex = TableIndex ?? 0;
            columnIndex = Column;
            if (tableIndex < 1 || !Column.HasValue || ColumnSpan != 1)
                return Column.HasValue && ColumnSpan > 1
                    ? $"Ô chọn phủ các cột {Column}–{Column + ColumnSpan - 1}. Hãy chọn đúng một cột hoặc nêu số cột."
                    : "Hãy đặt con trỏ vào một ô thuộc cột cần xóa.";
            if (table.HasValue && table.Value != tableIndex || column.HasValue && column != Column)
                return "Đích được nêu khác cột hoặc bảng đang chọn. Hãy xác nhận lại bảng và cột.";
            return string.Empty;
        }

        public static string ComKey(object target)
        {
            var identity = Marshal.GetIUnknownForObject(target);
            try { return identity.ToInt64().ToString("X"); }
            finally { Marshal.Release(identity); }
        }

        public static string Fingerprint(string state)
        {
            using var hash = SHA256.Create();
            return Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(state)));
        }
    }

    public sealed class AgentEditPreview
    {
        public string Fingerprint { get; set; } = string.Empty;
        public string Summary { get; set; } = string.Empty;
    }
}
