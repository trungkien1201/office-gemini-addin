using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Word;

namespace AiOffice.Core.Host
{
    public sealed class OpenOfficeDocument
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string? Folder { get; set; }
        public string App { get; set; } = string.Empty;
        public int ProcessId { get; set; }
    }

    public sealed class OpenOfficeReadRequest
    {
        public string DocumentId { get; set; } = string.Empty;
        public string? SheetName { get; set; }
        public string? Address { get; set; }
        public int StartRow { get; set; } = 1;
        public int StartColumn { get; set; } = 1;
        public int RowCount { get; set; } = 50;
        public int ColumnCount { get; set; } = 20;
        public int StartItem { get; set; } = 1;
        public int ItemCount { get; set; } = 30;
        public int? TableIndex { get; set; }
        public SmartExcelQuery? SmartTemplate { get; set; }

        public ExcelInspectRequest ToExcelRequest()
        {
            if (!string.IsNullOrWhiteSpace(Address) &&
                (string.IsNullOrWhiteSpace(SheetName) ||
                 !Regex.IsMatch(Address!, @"^\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?$")))
                throw new ArgumentException("Cần tên sheet và địa chỉ vùng A1 hợp lệ.");

            return new ExcelInspectRequest
            {
                SheetName = SheetName, TargetAddress = Address,
                StartRow = Math.Max(1, StartRow), StartCol = Math.Max(1, StartColumn),
                RowCount = Math.Max(1, Math.Min(100, RowCount)),
                ColCount = Math.Max(1, Math.Min(40, ColumnCount))
            };
        }
    }

    public interface IOpenOfficeDocuments
    {
        Task<IReadOnlyList<OpenOfficeDocument>> ListAsync(string app, CancellationToken ct);
        Task<HostActionResult> ReadAsync(OpenOfficeDocument document, OpenOfficeReadRequest request, CancellationToken ct);
    }
}
