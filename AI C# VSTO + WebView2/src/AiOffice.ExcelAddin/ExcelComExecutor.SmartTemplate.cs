#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using Excel = Microsoft.Office.Interop.Excel;

namespace AiOffice.ExcelAddin
{
    public sealed partial class ExcelComExecutor
    {
        private readonly Dictionary<string, (Excel.Workbook Workbook, Excel.Worksheet Sheet, DateTime Used)> _smartSourcePins =
            new Dictionary<string, (Excel.Workbook, Excel.Worksheet, DateTime)>(StringComparer.Ordinal);

        public Task<HostActionResult> ReadSmartTemplateSourceAsync(OpenOfficeReadRequest request, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
            {
                var query = request.SmartTemplate ?? throw new ArgumentException("Thiếu phạm vi đọc mẫu.");
                if (request.DocumentId != query.WorkbookId) return FailExcel("smart_template_read", "Workbook nguồn không khớp.");
                foreach (var stale in _smartSourcePins.Where(item => item.Value.Used < DateTime.UtcNow.AddMinutes(-30)).Select(item => item.Key).ToArray())
                    UnpinSmartSource(stale);
                var books = _app.Workbooks;
                try
                {
                    for (var index = 1; index <= books.Count; index++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var book = books[index];
                        var keepBook = false;
                        try
                        {
                            if (book.IsAddin || AgentWorkbookKey(book) != request.DocumentId) continue;
                            return OkExcel("smart_template_read", "Đã đọc vùng Excel.", DescribeSmartSource(book, query, ct, out keepBook));
                        }
                        finally { if (!keepBook) ReleaseFillCom(book); }
                    }
                    return FailExcel("smart_template_read", "Workbook đã đóng hoặc đổi định danh.");
                }
                finally { ReleaseFillCom(books); }
            }, ct);

        internal void ClearSmartWorkbookPins()
        {
            foreach (var key in _smartSourcePins.Keys.ToArray()) UnpinSmartSource(key);
        }

        private void UnpinSmartSource(string key)
        {
            var pin = _smartSourcePins[key];
            _smartSourcePins.Remove(key);
            ReleaseFillCom(pin.Sheet);
            ReleaseFillCom(pin.Workbook);
        }

        internal void UnpinSmartWorkbook(Excel.Workbook workbook)
        {
            foreach (var key in _smartSourcePins.Where(item => ReferenceEquals(item.Value.Workbook, workbook)).Select(item => item.Key).ToArray())
                UnpinSmartSource(key);
        }

        private SmartExcelPage DescribeSmartSource(Excel.Workbook book, SmartExcelQuery query, CancellationToken ct, out bool keepBook)
        {
            keepBook = false;
            var page = new SmartExcelPage { Protocol = 1, Date1904 = book.Date1904 };
            if (string.IsNullOrWhiteSpace(query.Sheet))
            {
                var sheets = book.Worksheets;
                try
                {
                    for (var i = 1; i <= sheets.Count; i++)
                    {
                        var item = (Excel.Worksheet)sheets[i];
                        try { page.Sheets.Add(item.Name); }
                        finally { ReleaseFillCom(item); }
                    }
                }
                finally { ReleaseFillCom(sheets); }
                return page;
            }

            var sheet = (Excel.Worksheet)book.Worksheets[query.Sheet];
            var pinned = false;
            Excel.ListObjects? tables = null;
            Excel.ListObject? table = null;
            Excel.Range? area = null;
            try
            {
                tables = sheet.ListObjects;
                if (string.IsNullOrWhiteSpace(query.Table) && string.IsNullOrWhiteSpace(query.Address))
                {
                    for (var i = 1; i <= tables.Count; i++)
                    {
                        var item = tables[i];
                        try { page.Tables.Add(item.Name); }
                        finally { ReleaseFillCom(item); }
                    }
                    area = sheet.UsedRange;
                    page.Address = area.Address[false, false];
                    page.HeaderRow = area.Row;
                    return page;
                }
                if (!string.IsNullOrWhiteSpace(query.Table) && !string.IsNullOrWhiteSpace(query.Address))
                    throw new ArgumentException("Chọn Excel Table hoặc vùng A1.");
                int header, first, last, left, width;
                if (!string.IsNullOrWhiteSpace(query.Table))
                {
                    table = tables[query.Table];
                    area = table.Range;
                    if (!table.ShowHeaders) throw new InvalidOperationException("Hãy bật hàng tiêu đề của Excel Table.");
                    header = area.Row;
                    first = header + 1;
                    last = header + area.Rows.Count - 1 - (table.ShowTotals ? 1 : 0);
                }
                else
                {
                    if (!Regex.IsMatch(query.Address ?? "", @"^\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?$"))
                        throw new ArgumentException("Vùng nguồn phải là một địa chỉ A1 trên sheet đã chọn.");
                    area = sheet.Range[query.Address];
                    header = query.HeaderRow ?? area.Row;
                    last = area.Row + area.Rows.Count - 1;
                    if (header < area.Row || header > last) throw new ArgumentException("Hàng tiêu đề nằm ngoài vùng nguồn.");
                    first = header + 1;
                }
                left = area.Column;
                width = area.Columns.Count;
                if (width > 128 || last - first + 1 > 20_000)
                    throw new InvalidOperationException("Chọn vùng tối đa 128 cột và 20.000 dòng mỗi lô.");
                page.Address = area.Address[false, false];
                page.HeaderRow = header;
                var key = query.WorkbookId + ":" + sheet.Name;
                if (!_smartSourcePins.TryGetValue(key, out var pinnedSource) || !ReferenceEquals(pinnedSource.Sheet, sheet))
                {
                    if (_smartSourcePins.ContainsKey(key)) UnpinSmartSource(key);
                    if (_smartSourcePins.Count >= 16) UnpinSmartSource(_smartSourcePins.OrderBy(item => item.Value.Used).First().Key);
                    _smartSourcePins[key] = (book, sheet, DateTime.UtcNow);
                    pinned = true;
                    keepBook = true;
                }
                else _smartSourcePins[key] = (pinnedSource.Workbook, pinnedSource.Sheet, DateTime.UtcNow);
                page.Scope = SmartTemplatePlan.Signature(new { query.WorkbookId, sheet.Name, part = ExcelSheetIdentity(sheet),
                    table = table?.Name, page.Address, header, first, last, query.VisibleOnly, page.Date1904 });

                var labels = ReadSmartCells(sheet, header, header, left, width, ct)[0].Cells;
                for (var col = 0; col < width; col++)
                    page.Columns.Add(new SmartColumn { Id = ExcelFillScope.CellAddress(1, left + col).TrimEnd('1'), Name = labels[col].Raw.Trim() });
                var candidates = SelectedSmartRows(sheet, first, last, query, ct);
                page.Total = candidates.Count;
                var offset = Math.Max(0, Math.Min(query.Offset, candidates.Count));
                var count = Math.Min(Math.Max(1, Math.Min(query.Take, Math.Max(1, 960 / width))), candidates.Count - offset);
                for (var i = offset; i < offset + count;)
                {
                    var end = i + 1;
                    while (end < offset + count && candidates[end] == candidates[end - 1] + 1) end++;
                    page.Records.AddRange(ReadSmartCells(sheet, candidates[i], candidates[end - 1], left, width, ct));
                    i = end;
                }
                for (var col = 0; col < width; col++)
                {
                    var evidence = page.Records.Select(record => record.Cells[col].Kind).Where(kind => kind is not ("blank" or "error")).Distinct().Take(2).ToArray();
                    page.Columns[col].Type = evidence.Length == 1 ? evidence[0] : evidence.Length == 0 ? "unknown" : "mixed";
                }
                while (page.Records.Count > 1 && JsonSerializer.SerializeToUtf8Bytes(page).Length > 820_000)
                    page.Records.RemoveRange((page.Records.Count + 1) / 2, page.Records.Count / 2);
                page.NextOffset = offset + page.Records.Count;
                return page;
            }
            finally
            {
                ReleaseFillCom(area); ReleaseFillCom(table); ReleaseFillCom(tables);
                if (!pinned) ReleaseFillCom(sheet);
            }
        }

        private static List<int> SelectedSmartRows(Excel.Worksheet sheet, int first, int last, SmartExcelQuery query, CancellationToken ct)
        {
            var rows = query.Rows?.Distinct().OrderBy(row => row).ToArray();
            if (rows?.Any(row => row < first || row > last) == true)
                throw new ArgumentException("Hàng được chọn nằm ngoài phần dữ liệu, hoặc là hàng tiêu đề/tổng.");
            var candidates = rows == null ? Enumerable.Range(first, Math.Max(0, last - first + 1)) : rows.AsEnumerable();
            if (!query.VisibleOnly) return candidates.ToList();
            var visible = new List<int>();
            foreach (var row in candidates)
            {
                ct.ThrowIfCancellationRequested();
                Excel.Range entireRow = sheet.Rows[row];
                try { if (false.Equals((object?)entireRow.Hidden)) visible.Add(row); }
                finally { ReleaseFillCom(entireRow); }
            }
            return visible;
        }

        private static List<SmartRow> ReadSmartCells(Excel.Worksheet sheet, int first, int last, int left, int width, CancellationToken ct)
        {
            var a1 = ExcelFillScope.CellAddress(first, left) + ":" + ExcelFillScope.CellAddress(last, left + width - 1);
            var range = sheet.Range[a1];
            try
            {
                var values = ToObjectMatrix((object?)range.Value2);
                var uniform = range.NumberFormat as string;
                var records = new List<SmartRow>(values.Count);
                for (var r = 0; r < values.Count; r++)
                {
                    ct.ThrowIfCancellationRequested();
                    var row = new SmartRow { Row = first + r };
                    for (var c = 0; c < width; c++)
                    {
                        var raw = values[r][c];
                        var kind = raw == null || raw == DBNull.Value ? "blank" : raw is string ? "text" : raw is bool ? "boolean" :
                            raw is int error && TryGetExcelErrorText(error, out _) ? "error" : "number";
                        var format = uniform ?? "";
                        string? display = null;
                        if (uniform == null || kind == "number")
                        {
                            Excel.Range cell = range.Cells[r + 1, c + 1];
                            try
                            {
                                format = uniform ?? cell.NumberFormat as string ?? "";
                                if (kind == "number" && format != "General") display = cell.Text as string;
                            }
                            finally { ReleaseFillCom(cell); }
                        }
                        if (kind == "number" && ExcelFillValue.IsDateFormat(format)) kind = "date";
                        if (kind == "number" && raw is double number && Regex.IsMatch(format, @"^0{2,128}$"))
                            display = number.ToString(format, CultureInfo.InvariantCulture);
                        row.Cells.Add(new SmartCell { Raw = Convert.ToString(raw, CultureInfo.InvariantCulture) ?? "",
                            Kind = kind, Format = format, Display = display });
                    }
                    records.Add(row);
                }
                return records;
            }
            finally { ReleaseFillCom(range); }
        }
    }
}
