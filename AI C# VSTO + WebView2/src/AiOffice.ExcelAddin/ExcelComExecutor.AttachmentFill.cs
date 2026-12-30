#nullable enable
using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using Excel = Microsoft.Office.Interop.Excel;

namespace AiOffice.ExcelAddin
{
    public sealed partial class ExcelComExecutor
    {
        private const int FillRowLimit = 40;
        private const int FillColumnLimit = 128;
        private const string ExcelBusyMessage = "Excel đang bận hoặc đang sửa một ô. Nhấn Enter hoặc Esc rồi gửi lại.";

        private bool ExcelReadyForWrite()
        {
            try { return _app.Ready && _app.Interactive; }
            catch (COMException) { return false; }
        }

        private string? CheckExcelListValidation(Excel.Range cell, object? value)
        {
            Excel.Validation? rule = null;
            Excel.Range? source = null;
            try
            {
                rule = cell.Validation;
                try { if (rule.Type != (int)Excel.XlDVType.xlValidateList) return null; }
                catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800A03EC)) { return null; }
                var formula = rule.Formula1;
                IEnumerable<object?> options;
                if (formula.StartsWith("=", StringComparison.Ordinal))
                {
                    var reference = formula.Substring(1);
                    if (reference.IndexOfAny(new[] { '[', ']', '(', ')' }) >= 0 || reference.Length == 0)
                        return "không xác minh được nguồn danh sách động";
                    var sheet = cell.Worksheet;
                    try { source = sheet.Range[reference]; }
                    finally { ReleaseFillCom(sheet); }
                    if ((double)source.CountLarge > 100000) return "nguồn danh sách quá lớn để xác minh";
                    options = ToObjectMatrix((object?)source.Value2).SelectMany(row => row);
                }
                else
                {
                    var separator = System.Convert.ToString((object?)_app.International[Excel.XlApplicationInternational.xlListSeparator]) ?? ",";
                    if (!formula.Contains(separator) && formula.Contains(",")) separator = ",";
                    options = formula.Split(new[] { separator }, StringSplitOptions.None);
                }
                return ExcelValidationRules.ListAccepts(options, value, rule.IgnoreBlank) ? null : "giá trị nằm ngoài danh sách dropdown";
            }
            catch (COMException) { return "không xác minh được danh sách dropdown"; }
            finally { ReleaseFillComIfNotSame(source, cell); ReleaseFillCom(rule); }
        }

        private static string CsvWriteNotice(Excel.Workbook workbook)
        {
            var format = (int)workbook.FileFormat;
            return format == 6 || format == 22 || format == 23 || format == 24 || format == 62
                ? " CSV chỉ lưu dữ liệu dạng văn bản của một sheet. Dùng XLSX nếu cần giữ công thức, định dạng hoặc nhiều sheet." : "";
        }

        private static bool IsExcelTableTotalCell(Excel.Range cell)
        {
            Excel.ListObject? table = null;
            Excel.Range? totals = null;
            try
            {
                table = cell.ListObject;
                if (table == null || !table.ShowTotals) return false;
                totals = table.TotalsRowRange;
                return totals != null && totals.Row == cell.Row;
            }
            finally { ReleaseFillComIfNotSame(totals, cell); ReleaseFillCom(table); }
        }

        public Task<ExcelFillSnapshot> CaptureExcelFillAsync(CancellationToken ct, string? goal = null) => _sta.InvokeAsync(() =>
        {
            if (!ExcelReadyForWrite()) return new ExcelFillSnapshot { Error = ExcelBusyMessage };
            if (!IsExpectedExcelTargetActive()) return new ExcelFillSnapshot { Error = ExcelWriteScope.TargetChanged };
            var book = _app.ActiveWorkbook;
            if (book == null || !(book.ActiveSheet is Excel.Worksheet sheet)) return new ExcelFillSnapshot();
            if (book.ReadOnly) return new ExcelFillSnapshot { Error = "Sổ Excel chỉ đọc. Hãy mở một bản có quyền ghi." };
            var snapshot = new ExcelFillSnapshot
            {
                DocumentKey = AgentWorkbookKey(book), DocumentName = book.Name, SheetName = sheet.Name,
                SheetCodeName = ExcelSheetIdentity(sheet),
                IncludeHidden = ExcelWriteScope.Current?.IncludeHidden ?? ExcelWriteScope.RequestsHiddenCells(goal)
            };
            var selection = _app.Selection as Excel.Range;
            if (selection == null || selection.Areas.Count != 1 || sheet.ProtectContents)
            {
                snapshot.Error = "Hãy chọn một vùng liền nhau trên sheet Excel cho phép ghi.";
                return snapshot;
            }

            var row = selection.Row;
            var column = selection.Column;
            var allowUpdate = ExcelFillScope.AllowsUpdate(goal);
            Excel.ListObject? table = null;
            Excel.Range? area = null;
            try
            {
                table = FindExcelFillTable(sheet, row, column);
                if (table != null)
                    area = table.Range;
                else
                {
                    area = FindExcelFillFilterRange(sheet, row, column) ?? sheet.Cells[row, column].CurrentRegion;
                    if (!HasExcelFillContent(area) && row > 1)
                    {
                        Excel.Range above = sheet.Cells[row - 1, column].CurrentRegion;
                        if (above.Row + above.Rows.Count == row && HasExcelFillContent(above))
                        {
                            ReleaseFillCom(area);
                            area = above;
                        }
                        else ReleaseFillCom(above);
                    }
                }

                snapshot.CreateTable = table == null && !HasExcelFillContent(area);
                var tableFirstColumn = snapshot.CreateTable ? column : area.Column;
                var tableLastColumn = snapshot.CreateTable ? Math.Min(sheet.Columns.Count, column + FillColumnLimit - 1)
                    : area.Column + area.Columns.Count - 1;
                if (tableLastColumn - tableFirstColumn >= FillColumnLimit)
                {
                    snapshot.Error = $"Vùng bảng quá rộng. Hãy chọn bảng có tối đa {FillColumnLimit} cột.";
                    return snapshot;
                }
                snapshot.TableAddress = snapshot.CreateTable ? "" : area.Address[false, false];
                snapshot.TableName = table?.Name;
                snapshot.NativeTableAddress = table == null ? null : snapshot.TableAddress;

                var top = snapshot.CreateTable ? row : area.Row;
                var end = snapshot.CreateTable ? row : area.Row + area.Rows.Count - 1;
                var firstData = snapshot.CreateTable ? row + 1 : table != null ? area.Row + (table.ShowHeaders ? 1 : 0) :
                    GetExcelFillFirstDataRow(sheet, top, end, tableFirstColumn, tableLastColumn, ct);
                var dataEnd = table?.ShowTotals == true ? end - 1 : end;
                snapshot.TotalRow = table?.ShowTotals == true ? end : 0;
                if (snapshot.TotalRow > 0)
                {
                    var total = FillRange(sheet, end, tableFirstColumn, end, tableLastColumn);
                    try { RememberFillContext(sheet, total, snapshot, ct); }
                    finally { ReleaseFillCom(total); }
                }
                if (!snapshot.CreateTable && firstData > top)
                {
                    var headers = FillRange(sheet, top, tableFirstColumn, firstData - 1, tableLastColumn);
                    var headerRows = firstData - top;
                    try
                    {
                        ReadFillCells(headers, snapshot.Headers, false, ct);
                        snapshot.MergedHeaders.AddRange(ReadMergedAreasInWindow(headers, headerRows, headers.Columns.Count, ct));
                        RememberFillContext(sheet, headers, snapshot, ct);
                    }
                    finally { ReleaseFillCom(headers); }
                }
                if (ExcelFillScope.HeaderBounds(snapshot.Headers, snapshot.MergedHeaders) is { } bounds)
                {
                    tableFirstColumn = bounds.First;
                    tableLastColumn = bounds.Last;
                }
                if (!snapshot.CreateTable)
                    snapshot.TableAddress = ExcelFillScope.CellAddress(top, tableFirstColumn) + ":" +
                        ExcelFillScope.CellAddress(end, tableLastColumn);
                var lastInput = FindExcelFillLastInput(sheet, firstData, dataEnd, tableFirstColumn, tableLastColumn, ct);
                snapshot.FirstDataRow = firstData;
                snapshot.ScanLastRow = dataEnd;
                snapshot.LastDataRow = lastInput;
                snapshot.NextRow = ExcelFillScope.NextRow(lastInput, firstData);
                if (lastInput >= firstData)
                {
                    var sample = FillRange(sheet, ExcelFillScope.FirstSampleRow(lastInput, firstData),
                        tableFirstColumn, lastInput, tableLastColumn);
                    try
                    {
                        ReadFillCells(sample, snapshot.Sample, false, ct);
                        RememberFillContext(sheet, sample, snapshot, ct);
                    }
                    finally { ReleaseFillCom(sample); }
                }

                var firstColumn = tableFirstColumn;
                var lastColumn = tableLastColumn;
                var firstTarget = snapshot.CreateTable ? row : snapshot.NextRow;
                var lastTarget = Math.Min(sheet.Rows.Count, firstTarget + FillRowLimit - 1);
                var bounded = selection.Rows.Count > 1 || selection.Columns.Count > 1;
                if (allowUpdate && !snapshot.CreateTable)
                {
                    firstTarget = Math.Max(firstData, row);
                    lastTarget = Math.Min(lastTarget, row + Math.Min(selection.Rows.Count, FillRowLimit) - 1);
                    firstColumn = Math.Max(firstColumn, column);
                    lastColumn = Math.Min(lastColumn, column + selection.Columns.Count - 1);
                }
                else if (bounded && !(row <= top && row + selection.Rows.Count - 1 >= end &&
                    column <= tableFirstColumn && column + selection.Columns.Count - 1 >= tableLastColumn))
                {
                    firstTarget = Math.Max(firstTarget, row);
                    lastTarget = Math.Min(lastTarget, row + selection.Rows.Count - 1);
                    firstColumn = Math.Max(firstColumn, column);
                    lastColumn = Math.Min(lastColumn, column + selection.Columns.Count - 1);
                }
                if (snapshot.TotalRow > 0)
                    lastTarget = allowUpdate ? Math.Min(lastTarget, dataEnd) : Math.Min(lastTarget, sheet.Rows.Count - 1);
                if (firstTarget > lastTarget || firstColumn > lastColumn)
                {
                    snapshot.Error = $"Không có dòng điền phù hợp trong vùng chọn. Dòng dữ liệu kế tiếp là {snapshot.NextRow}.";
                    return snapshot;
                }

                var target = FillRange(sheet, firstTarget, firstColumn, lastTarget, lastColumn);
                try
                {
                    snapshot.FirstColumn = firstColumn;
                    snapshot.LastColumn = lastColumn;
                    snapshot.AnchorAddress = ExcelFillScope.CellAddress(firstTarget, firstColumn);
                    snapshot.RangeAddress = target.Address[false, false];
                    ReadFillCells(target, snapshot.Cells, allowUpdate, ct);
                    if (snapshot.TotalRow > 0 && !allowUpdate)
                        foreach (var cell in snapshot.Cells.Where(cell => cell.Row >= snapshot.TotalRow))
                        {
                            cell.Value = "";
                            cell.RawValue = null;
                            cell.HasFormula = false;
                            cell.CanWrite = true;
                        }
                    if (!snapshot.IncludeHidden)
                    {
                        var hiddenRows = new HashSet<int>(Enumerable.Range(firstTarget, lastTarget - firstTarget + 1)
                            .Where(r => IsFillAxisHidden(sheet, r, row: true)));
                        var hiddenColumns = new HashSet<int>(Enumerable.Range(firstColumn, lastColumn - firstColumn + 1)
                            .Where(c => IsFillAxisHidden(sheet, c, row: false)));
                        foreach (var cell in snapshot.Cells)
                            if (hiddenRows.Contains(cell.Row) || hiddenColumns.Contains(cell.Column)) cell.CanWrite = false;
                    }
                }
                finally { ReleaseFillCom(target); }

                if (lastInput >= firstData || !snapshot.CreateTable)
                {
                    for (var c = tableFirstColumn; c <= tableLastColumn; c++)
                    {
                        ct.ThrowIfCancellationRequested();
                        Excel.Range template = sheet.Cells[Math.Min(sheet.Rows.Count, Math.Max(firstData, lastInput)), c];
                        try
                        {
                            var format = template.NumberFormat as string ?? "General";
                            var formula = true.Equals((object?)template.HasFormula) && !true.Equals((object?)template.HasArray)
                                ? template.FormulaR1C1 as string : null;
                            snapshot.Columns.Add(new ExcelFillColumn { Column = c, NumberFormat = format,
                                Header = ExcelFillScope.ColumnLabel(snapshot.Headers, snapshot.MergedHeaders, c),
                                HasFormula = formula != null || snapshot.Sample.Any(cell => cell.Column == c && cell.HasFormula),
                                TemplateFormulaR1C1 = formula });
                        }
                        finally { ReleaseFillCom(template); }
                    }
                }
                var calculated = new HashSet<int>(snapshot.Columns.Where(info => info.TemplateFormulaR1C1 != null).Select(info => info.Column));
                foreach (var cell in snapshot.Cells.Where(cell => cell.Row >= snapshot.NextRow && calculated.Contains(cell.Column)))
                {
                    cell.CalculatedColumn = true;
                    cell.CanWrite = false;
                }
                return snapshot;
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException)
            {
                snapshot.Cells.Clear();
                snapshot.Error = "Không đọc được cấu trúc vùng Excel đích. Hãy chọn một bảng hoặc vùng ô liền nhau.";
                return snapshot;
            }
            finally { ReleaseFillCom(area); ReleaseFillCom(table); }
        }, ct);

        private static Excel.Range FillRange(Excel.Worksheet sheet, int r1, int c1, int r2, int c2) =>
            sheet.Range[ExcelFillScope.CellAddress(r1, c1) + ":" + ExcelFillScope.CellAddress(r2, c2)];

        private static void ReleaseFillCom(object? item)
        {
            if (item != null && Marshal.IsComObject(item)) Marshal.ReleaseComObject(item);
        }

        private static void ReleaseFillComIfNotSame(object? item, params object?[] retained)
        {
            if (!retained.Any(other => ReferenceEquals(item, other))) ReleaseFillCom(item);
        }

        private static bool HasExcelFillContent(Excel.Range range) =>
            range.Application.WorksheetFunction.CountA(range) > 0;

        private static Excel.Range? FindExcelFillFilterRange(Excel.Worksheet sheet, int row, int column)
        {
            if (!sheet.AutoFilterMode) return null;
            var filter = sheet.AutoFilter;
            if (filter == null) return null;
            try
            {
                var range = filter.Range;
                if (row >= range.Row && row <= range.Row + range.Rows.Count &&
                    column >= range.Column && column < range.Column + range.Columns.Count) return range;
                ReleaseFillCom(range);
                return null;
            }
            finally { ReleaseFillCom(filter); }
        }

        private static Excel.ListObject? FindExcelFillTable(Excel.Worksheet sheet, int row, int column)
        {
            Excel.ListObject? adjacent = null;
            foreach (Excel.ListObject table in sheet.ListObjects)
            {
                var area = table.Range;
                var bottom = area.Row + area.Rows.Count - 1;
                var withinColumn = column >= area.Column && column < area.Column + area.Columns.Count;
                var within = withinColumn && row >= area.Row && row <= bottom;
                var below = withinColumn && row == bottom + 1;
                ReleaseFillCom(area);
                if (within) { ReleaseFillCom(adjacent); return table; }
                if (below) adjacent = table;
                else ReleaseFillCom(table);
            }
            return adjacent;
        }

        private static int GetExcelFillFirstDataRow(Excel.Worksheet sheet, int top, int bottom, int firstColumn,
            int lastColumn, CancellationToken ct)
        {
            var headerEnd = top;
            for (var row = top; row <= headerEnd && row <= bottom; row++)
            {
                var hasMergedHeader = false;
                for (var col = firstColumn; col <= lastColumn; col++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Range cell = sheet.Cells[row, col];
                    try
                    {
                        if (!true.Equals((object?)cell.MergeCells)) continue;
                        var merge = cell.MergeArea;
                        try
                        {
                            hasMergedHeader |= merge.Row == row && merge.Columns.Count > 1;
                            headerEnd = Math.Max(headerEnd, merge.Row + merge.Rows.Count - 1);
                        }
                        finally { ReleaseFillComIfNotSame(merge, cell); }
                    }
                    finally { ReleaseFillCom(cell); }
                }
                if (hasMergedHeader && row == headerEnd && row < bottom) headerEnd++;
                if (headerEnd - top >= FillRowLimit)
                    throw new InvalidOperationException("Tiêu đề gộp quá dài để xác định an toàn vùng dữ liệu.");
            }
            return headerEnd + 1;
        }

        private static int FindExcelFillLastInput(Excel.Worksheet sheet, int firstData, int lastData, int left, int right,
            CancellationToken ct)
        {
            // Value2 reports the result of a formula, so empty formula results need no special case.
            for (var last = lastData; last >= firstData; last -= 512)
            {
                ct.ThrowIfCancellationRequested();
                var first = Math.Max(firstData, last - 511);
                var range = FillRange(sheet, first, left, last, right);
                try
                {
                    var values = ToObjectMatrix((object?)range.Value2);
                    var found = ExcelFillScope.LastInputRow(first, values);
                    if (found >= first) return found;
                }
                finally { ReleaseFillCom(range); }
            }
            return firstData - 1;
        }

        private void RememberFillContext(Excel.Worksheet sheet, Excel.Range range, ExcelFillSnapshot snapshot, CancellationToken ct) =>
            snapshot.ContextFingerprints[range.Address[false, false]] = ExcelRangeFingerprint(sheet, range, ct);

        private static void ReadFillCells(Excel.Range range, List<ExcelFillCell> result, bool allowUpdate, CancellationToken ct)
        {
            var firstRow = range.Row;
            var firstColumn = range.Column;
            var values = ToObjectMatrix((object?)range.Value2);
            var formulas = ReadTableFormulaMask(range, values.Count, values[0].Count);
            var hasMerges = !false.Equals((object?)range.MergeCells);
            for (var r = 0; r < values.Count; r++)
                for (var c = 0; c < values[r].Count; c++)
                {
                    ct.ThrowIfCancellationRequested();
                    var value = values[r][c];
                    var merged = false;
                    if (hasMerges)
                    {
                        Excel.Range cell = range.Cells[r + 1, c + 1];
                        try { merged = true.Equals((object?)cell.MergeCells); }
                        finally { ReleaseFillComIfNotSame(cell, range); }
                    }
                    result.Add(new ExcelFillCell
                    {
                        Address = ExcelFillScope.CellAddress(firstRow + r, firstColumn + c),
                        Row = firstRow + r, Column = firstColumn + c, RawValue = value, HasFormula = formulas[r, c],
                        Value = Convert.ToString(value, CultureInfo.InvariantCulture) ?? "",
                        CanWrite = (value == null || value is string || value is double || value is bool) &&
                            ExcelFillScope.CanWrite(value, formulas[r, c], merged, allowUpdate)
                    });
                }
        }

        private sealed class FillCellState
        {
            public object? Value { get; set; }
            public string? Formula { get; set; }
            public string NumberFormat { get; set; } = "General";
            public FillCellFormat? Format { get; set; }
        }

        private sealed class FillUndoState
        {
            public string SheetName { get; set; } = "";
            public string SheetCodeName { get; set; } = "";
            public string Address { get; set; } = "";
            public string? TableName { get; set; }
            public string? OriginalTableAddress { get; set; }
            public string? AppliedTableAddress { get; set; }
            public OfficeWriteTarget Target { get; set; } = new OfficeWriteTarget();
            public Dictionary<string, FillCellState> Before { get; } = new Dictionary<string, FillCellState>();
            public Dictionary<string, FillCellState> After { get; } = new Dictionary<string, FillCellState>();
        }

        public Task<HostActionResult> ApplyExcelFillAsync(ExcelFillSnapshot snapshot, IReadOnlyList<ExcelFillEdit> edits,
            CancellationToken ct, bool overwriteConfirmed = false, string? duplicateApproval = null) => _sta.InvokeAsync(() =>
        {
            const string action = "fill_excel_from_attachment";
            if (!ExcelReadyForWrite()) return FailExcel(action, ExcelBusyMessage);
            if (!IsExpectedExcelTargetActive()) return FailExcel(action, ExcelWriteScope.TargetChanged);
            var book = _app.ActiveWorkbook;
            if (book == null || book.ReadOnly || AgentWorkbookKey(book) != snapshot.DocumentKey ||
                !(book.ActiveSheet is Excel.Worksheet sheet) || sheet.Name != snapshot.SheetName ||
                ExcelSheetIdentity(sheet) != snapshot.SheetCodeName || sheet.ProtectContents)
                return FailExcel(action, "Workbook hoặc sheet đích đã thay đổi hoặc bị khóa. Hãy xem trước lại.");
            if (edits.Count == 0 || edits.Count > 40 ||
                edits.Select(edit => edit.Address).Distinct(StringComparer.OrdinalIgnoreCase).Count() != edits.Count)
                return FailExcel(action, "Đề xuất điền Excel không hợp lệ.");

            var targets = new Dictionary<string, (ExcelFillCell Cell, ExcelFillEdit Edit)>();
            var candidates = snapshot.Cells.ToDictionary(cell => cell.Address, StringComparer.Ordinal);
            var columns = snapshot.Columns.ToDictionary(column => column.Column);
            var fields = columns.ToDictionary(column => column.Key, column => ExcelFillValue.ClassifyHeader(column.Value.Header));
            var samples = snapshot.Sample.Where(cell => ExcelFillScope.HasData(cell.Value))
                .GroupBy(cell => cell.Column).ToDictionary(group => group.Key, group => group.OrderBy(cell => cell.Row).Last().Value);
            var undo = new FillUndoState
            {
                SheetName = sheet.Name, SheetCodeName = ExcelSheetIdentity(sheet), TableName = snapshot.TableName,
                OriginalTableAddress = snapshot.NativeTableAddress, AppliedTableAddress = snapshot.NativeTableAddress
            };
            Excel.ListObject? table = null;
            Excel.Range? targetRange = null;
            var started = false;
            try
            {
                foreach (var context in snapshot.ContextFingerprints)
                {
                    Excel.Range range = sheet.Range[context.Key];
                    try
                    {
                        if (ExcelRangeFingerprint(sheet, range, ct) != context.Value)
                            return FailExcel(action, "Tiêu đề hoặc dòng mẫu đã thay đổi. Hãy chạy lại yêu cầu.");
                    }
                    finally { ReleaseFillCom(range); }
                }
                foreach (var edit in edits)
                {
                    if (!candidates.TryGetValue(edit.Address, out var expected) || !expected.CanWrite ||
                        string.IsNullOrWhiteSpace(edit.NewValue) || edit.NewValue.Length > 500 || edit.NewValue.Any(char.IsControl))
                        return FailExcel(action, "Có ô ngoài phạm vi hoặc giá trị không hợp lệ.");
                    targets.Add(edit.Address, (expected, edit));
                }

                var top = targets.Values.Min(target => target.Cell.Row);
                var bottom = targets.Values.Max(target => target.Cell.Row);
                var left = targets.Values.Min(target => target.Cell.Column);
                var right = targets.Values.Max(target => target.Cell.Column);
                var append = !snapshot.CreateTable && top >= snapshot.NextRow;
                if (append)
                {
                    if (top != snapshot.NextRow || targets.Values.Select(target => target.Cell.Row).Distinct().Count() != bottom - top + 1)
                        return FailExcel(action, $"Hãy điền liên tiếp từ dòng {snapshot.NextRow} của bảng.");
                    left = snapshot.FirstColumn;
                    right = snapshot.LastColumn;
                    if ((bottom - top + 1) * (right - left + 1) > 640)
                        return FailExcel(action, "Vùng cần kế thừa định dạng quá lớn. Hãy điền ít dòng hơn.");
                }

                var newTableRows = 0;
                if (snapshot.TableName != null)
                {
                    table = sheet.ListObjects[snapshot.TableName];
                    Excel.Range existingTable = table.Range;
                    try
                    {
                        if (existingTable.Address[false, false] != snapshot.NativeTableAddress ||
                            table.ShowTotals != (snapshot.TotalRow > 0))
                            return FailExcel(action, "Kích thước bảng đã thay đổi. Hãy chạy lại yêu cầu.");
                        var tableBottom = existingTable.Row + existingTable.Rows.Count - 1;
                        if (append && bottom > (table.ShowTotals ? tableBottom - 1 : tableBottom))
                        {
                            if (left != existingTable.Column || right != existingTable.Column + existingTable.Columns.Count - 1)
                                return FailExcel(action, "Hãy chọn cả bảng để mở rộng thêm dòng an toàn.");
                            var newBottom = table.ShowTotals ? bottom + 1 : bottom;
                            if (table.ShowTotals) newTableRows = newBottom - tableBottom;
                            undo.AppliedTableAddress = ExcelFillScope.CellAddress(existingTable.Row, left) + ":" +
                                ExcelFillScope.CellAddress(newBottom, right);
                        }
                    }
                    finally { ReleaseFillCom(existingTable); }
                }

                var templates = new Dictionary<int, FillCellFormat>();
                if (append && snapshot.LastDataRow >= snapshot.FirstDataRow)
                    for (var col = left; col <= right; col++)
                    {
                        Excel.Range sample = sheet.Cells[snapshot.LastDataRow, col];
                        try { templates.Add(col, ReadFillCellFormat(sample)); }
                        finally { ReleaseFillCom(sample); }
                    }

                targetRange = FillRange(sheet, top, left, bottom, right);
                undo.Address = newTableRows == 0 ? targetRange.Address[false, false] :
                    ExcelFillScope.CellAddress(top, left) + ":" + ExcelFillScope.CellAddress(bottom + 1, right);
                if (snapshot.CreateTable && HasExcelFillContent(targetRange))
                    return FailExcel(action, "Vùng tạo tiêu đề đã có dữ liệu. Chưa ghi thay đổi.");
                var rows = bottom - top + 1;
                var cols = right - left + 1;
                var hiddenRows = snapshot.IncludeHidden ? new HashSet<int>() :
                    new HashSet<int>(Enumerable.Range(top, rows).Where(row => IsFillAxisHidden(sheet, row, row: true)));
                var hiddenColumns = snapshot.IncludeHidden ? new HashSet<int>() :
                    new HashSet<int>(Enumerable.Range(left, cols).Where(column => IsFillAxisHidden(sheet, column, row: false)));
                if (undo.AppliedTableAddress != undo.OriginalTableAddress && (hiddenRows.Count > 0 || hiddenColumns.Count > 0))
                    return FailExcel(action, "Chưa mở rộng bảng Excel vì phần mở rộng có dòng hoặc cột ẩn.");
                if (newTableRows > 0)
                {
                    var belowTable = FillRange(sheet, snapshot.TotalRow + 1, left, bottom + 1, right);
                    try
                    {
                        if (HasExcelFillContent(belowTable) || !false.Equals((object?)belowTable.MergeCells) ||
                            (!snapshot.IncludeHidden && IsFillAxisHidden(sheet, bottom + 1, row: true)))
                            return FailExcel(action, "Không thể mở rộng bảng vì có dữ liệu, ô gộp hoặc dòng ẩn dưới Total Row.");
                    }
                    finally { ReleaseFillCom(belowTable); }
                }
                var excluded = new bool[rows, cols];
                var values = new object[rows, cols];
                var wanted = new Dictionary<string, FillCellState>();
                for (var r = top; r <= bottom; r++)
                    for (var c = left; c <= right; c++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var address = ExcelFillScope.CellAddress(r, c);
                        var write = targets.TryGetValue(address, out var edit);
                        if (hiddenRows.Contains(r) || hiddenColumns.Contains(c))
                        {
                            if (write) return FailExcel(action, $"Ô {address} đang ẩn. Hãy xem lại phạm vi.");
                            excluded[r - top, c - left] = true;
                            continue;
                        }
                        if (!append && !write) { excluded[r - top, c - left] = true; continue; }
                        Excel.Range cell = sheet.Cells[r, c];
                        try
                        {
                            var original = ReadFillCellState(cell, append);
                            var insertedTableRow = newTableRows > 0 && r >= snapshot.TotalRow;
                            var before = insertedTableRow ? new FillCellState() : original;
                            var merged = true.Equals((object?)cell.MergeCells);
                            if (write && (!Equals(before.Value, edit.Cell!.RawValue) ||
                                !ExcelFillScope.CanWrite(before.Value, before.Formula != null, merged, overwriteConfirmed)))
                                return FailExcel(action, $"Ô {address} đã có dữ liệu, có công thức, bị gộp hoặc đã thay đổi.");
                            if (append && (merged || (before.Formula == null && ExcelFillScope.HasData(before.Value)) ||
                                (undo.AppliedTableAddress != undo.OriginalTableAddress && before.Formula != null &&
                                 r >= snapshot.NextRow && !string.Equals(before.Formula, columns[c].TemplateFormulaR1C1, StringComparison.Ordinal))))
                                return FailExcel(action, $"Dòng {r} không trống hoặc còn ô gộp. Chưa thêm dữ liệu.");
                            if (append || write) undo.Before.Add(address, original);

                            templates.TryGetValue(c, out var template);
                            columns.TryGetValue(c, out var column);
                            var format = before.NumberFormat != "General" ? before.NumberFormat :
                                template?.NumberFormat ?? before.NumberFormat;
                            if (format == "General" && column != null && before.NumberFormat == "General")
                                format = column.NumberFormat;
                            var after = new FillCellState { Value = before.Value, Formula = before.Formula,
                                NumberFormat = format, Format = insertedTableRow ? null :
                                    before.Formula == null ? template : before.Format };
                            if (write)
                            {
                                fields.TryGetValue(c, out var field);
                                samples.TryGetValue(c, out var sample);
                                (after.Value, after.NumberFormat) = edit.Edit!.IsHeader ? (edit.Edit.NewValue, format) :
                                    ExcelFillValue.Convert(edit.Edit.NewValue, format, book.Date1904, field, sample);
                                if (!insertedTableRow || snapshot.LastDataRow >= snapshot.FirstDataRow)
                                {
                                    Excel.Range? templateCell = insertedTableRow ? sheet.Cells[snapshot.LastDataRow, c] : null;
                                    try
                                    {
                                        var invalid = CheckExcelListValidation(templateCell ?? cell, after.Value);
                                        if (invalid != null) return FailExcel(action, $"Ô {address}: {invalid}. Chưa ghi Excel.");
                                    }
                                    finally { ReleaseFillCom(templateCell); }
                                }
                                values[r - top, c - left] = FillWireValue(after.Value, after.NumberFormat);
                            }
                            else if (ExcelFillScope.InheritFormula(column?.TemplateFormulaR1C1, before.Value, before.Formula != null))
                                after.Formula = column!.TemplateFormulaR1C1;
                            if (before.Formula != null) after.NumberFormat = before.NumberFormat;
                            excluded[r - top, c - left] = !write;
                            wanted.Add(address, after);
                        }
                        finally { ReleaseFillCom(cell); }
                    }
                if (newTableRows > 0)
                    CaptureFillRow(sheet, bottom + 1, left, right, undo.Before);

                var duplicates = CheckExcelFillDuplicates(sheet, snapshot,
                    targets.Values.Where(target => !target.Edit.IsHeader).Select(target => target.Cell),
                    wanted, columns, fields, book.Date1904, ct);
                if (duplicates != null && duplicates.Fingerprint != duplicateApproval)
                    return new HostActionResult { Host = "excel", Action = action, RequiresConfirmation = true,
                        ErrorType = "ExcelFillDuplicate", Error = duplicates.Message, Details = duplicates };

                var blocks = ExcelArrayWritePlan.Build(excluded);
                ct.ThrowIfCancellationRequested();
                WithExcelFillGuard(() =>
                {
                    started = true;
                    if (table != null && newTableRows > 0)
                    {
                        var listRows = table.ListRows;
                        try
                        {
                            for (var i = 0; i < newTableRows; i++)
                            {
                                ct.ThrowIfCancellationRequested();
                                var added = ((dynamic)listRows).Add(Type.Missing, false);
                                ReleaseFillCom((object?)added);
                            }
                        }
                        finally { ReleaseFillCom(listRows); }
                        // Excel moves existing COM ranges with the old totals row.
                        ReleaseFillCom(targetRange);
                        targetRange = null;
                        targetRange = FillRange(sheet, top, left, bottom, right);
                    }
                    else if (table != null && undo.AppliedTableAddress != undo.OriginalTableAddress)
                        ResizeExcelFillTable(table, sheet, undo.AppliedTableAddress!);
                    foreach (var item in wanted)
                    {
                        ct.ThrowIfCancellationRequested();
                        Excel.Range cell = sheet.Range[item.Key];
                        try
                        {
                            if (item.Value.Format != null && undo.Before[item.Key].Formula == null)
                                ApplyFillCellFormat(cell, item.Value.Format);
                            if (!Equals(cell.NumberFormat, item.Value.NumberFormat)) cell.NumberFormat = item.Value.NumberFormat;
                            if (item.Value.Formula != null && !Equals(cell.FormulaR1C1, item.Value.Formula))
                                cell.FormulaR1C1 = item.Value.Formula;
                        }
                        finally { ReleaseFillCom(cell); }
                    }
                    foreach (var block in blocks)
                    {
                        ct.ThrowIfCancellationRequested();
                        WriteExcelBlock(targetRange!, block, values, useFormula: false);
                    }
                    ct.ThrowIfCancellationRequested();
                }, append);

                foreach (var item in wanted)
                {
                    Excel.Range cell = sheet.Range[item.Key];
                    try
                    {
                        var actual = ReadFillCellState(cell, append);
                        var mismatch = actual.Formula != item.Value.Formula ? "công thức" :
                            actual.NumberFormat != item.Value.NumberFormat ? "định dạng số" :
                            actual.Formula == null && !Equals(actual.Value, item.Value.Value) ? "giá trị" :
                            !MatchesFillCellFormat(item.Value.Format, actual.Format, item.Value.NumberFormat) ? "kiểu ô" : null;
                        if (mismatch != null)
                            throw new InvalidOperationException($"Excel ghi {mismatch} khác với kế hoạch tại ô {item.Key}.");
                        undo.After.Add(item.Key, actual);
                    }
                    finally { ReleaseFillCom(cell); }
                }
                if (newTableRows > 0) CaptureFillRow(sheet, bottom + 1, left, right, undo.After);
                var undoRange = sheet.Range[undo.Address];
                try
                {
                    undo.Target = new OfficeWriteTarget { DocumentKey = snapshot.DocumentKey, PartKey = ExcelSheetIdentity(sheet),
                        Address = undo.Address, Fingerprint = ExcelRangeFingerprint(sheet, undoRange, CancellationToken.None) };
                }
                finally { ReleaseFillCom(undoRange); }
                var registered = new ExcelUndoRecord { WorkbookKey = snapshot.DocumentKey, Fill = undo };
                var message = $"Đã điền và kiểm tra {targets.Count} ô trên sheet {undo.SheetName}." + CsvWriteNotice(book);
                return new HostActionResult { Success = true, Host = "excel", Message = message,
                    Details = new { snapshot = RegisterExcelUndo(registered) },
                    WriteCheck = new AppliedWriteCheck { Verified = true, Summary = message } };
            }
            catch (Exception ex) when (ex is COMException || ex is ArgumentException || ex is InvalidOperationException || ex is OperationCanceledException || ex is AggregateException)
            {
                if (!started) return FailExcel(action, "Chưa ghi Excel. " + ex.Message);
                try
                {
                    WithExcelFillGuard(() => RestoreFillCells(sheet, table, undo.OriginalTableAddress, undo.Before), append: true);
                    return FailExcel(action, "Excel chưa ghi đúng đề xuất. Đã khôi phục vùng ghi. " + ex.Message);
                }
                catch (Exception restore) when (restore is COMException || restore is ArgumentException || restore is InvalidOperationException || restore is AggregateException)
                {
                    return new HostActionResult { Host = "excel", PartialWrite = true,
                        Error = "Excel không khôi phục được đầy đủ vùng ghi. " + restore.Message };
                }
            }
            finally { ReleaseFillCom(targetRange); ReleaseFillCom(table); }
        }, ct);

        private static void CaptureFillRow(Excel.Worksheet sheet, int row, int left, int right,
            Dictionary<string, FillCellState> states)
        {
            for (var column = left; column <= right; column++)
            {
                Excel.Range cell = sheet.Cells[row, column];
                try { states.Add(ExcelFillScope.CellAddress(row, column), ReadFillCellState(cell, true)); }
                finally { ReleaseFillCom(cell); }
            }
        }

        private static bool IsFillAxisHidden(Excel.Worksheet sheet, int index, bool row)
        {
            Excel.Range axis = row ? sheet.Rows[index] : sheet.Columns[index];
            try { return true.Equals((object?)axis.Hidden); }
            finally { ReleaseFillCom(axis); }
        }

        private static ExcelFillDuplicateNotice? CheckExcelFillDuplicates(Excel.Worksheet sheet, ExcelFillSnapshot snapshot,
            IEnumerable<ExcelFillCell> edits, IReadOnlyDictionary<string, FillCellState> wanted,
            IReadOnlyDictionary<int, ExcelFillColumn> columns, IReadOnlyDictionary<int, ExcelFillField> fields,
            bool date1904, CancellationToken ct)
        {
            var proposed = edits.GroupBy(cell => cell.Row).Select(group =>
                (Row: group.Key, Cells: (IReadOnlyDictionary<int, string>)group.ToDictionary(cell => cell.Column, cell =>
                    ExcelFillValue.MatchKey(wanted[cell.Address].Value, fields.TryGetValue(cell.Column, out var field) ? field : ExcelFillField.Other,
                        wanted[cell.Address].NumberFormat, date1904)))).OrderBy(row => row.Row).ToArray();
            if (proposed.Length == 0) return null;
            var comparedColumns = proposed.SelectMany(row => row.Cells.Keys).Distinct().OrderBy(column => column).ToArray();
            var identifiers = comparedColumns.Where(column =>
                fields.TryGetValue(column, out var field) && ExcelFillValue.IsIdentifier(field));
            var existing = snapshot.CreateTable
                ? Enumerable.Empty<(int, IReadOnlyDictionary<int, string>)>()
                : ReadExcelFillRows(sheet, snapshot.FirstDataRow, ExcelFillScanEnd(sheet, snapshot), comparedColumns,
                    columns, fields, date1904, ct);
            var matches = ExcelFillDuplicates.Find(proposed, existing, identifiers);
            if (matches.Count == 0) return null;
            var warnings = matches.Take(20).Select(match => match.KeyColumn.HasValue
                ? $"Dòng {match.Proposed} trùng khóa cột {ExcelFillScope.CellAddress(1, match.KeyColumn.Value).TrimEnd('1')} với dòng {match.Existing}."
                : $"Dòng {match.Proposed} khớp toàn bộ trường chuẩn bị điền với dòng {match.Existing}.");
            var message = string.Join("\n", warnings);
            if (matches.Count > 20) message += $"\nCòn {matches.Count - 20} đối chiếu trùng khác.";
            return new ExcelFillDuplicateNotice
            {
                Message = $"Phát hiện dữ liệu trùng trên sheet {snapshot.SheetName}. Chưa ghi dữ liệu.\n" + message,
                Fingerprint = AgentSelection.Fingerprint(JsonSerializer.Serialize(new
                {
                    snapshot.DocumentKey, snapshot.SheetCodeName, snapshot.RangeAddress,
                    Proposed = proposed.Select(row => new { row.Row, row.Cells }),
                    Matches = matches.Select(match => new { match.Proposed, match.Existing, match.KeyColumn })
                }))
            };
        }

        private static int ExcelFillScanEnd(Excel.Worksheet sheet, ExcelFillSnapshot snapshot)
        {
            if (snapshot.NativeTableAddress != null) return snapshot.ScanLastRow;
            var anchor = sheet.Range[snapshot.TableAddress.Split(':')[0]];
            Excel.Range? region = null;
            try
            {
                region = FindExcelFillFilterRange(sheet, anchor.Row, anchor.Column) ?? anchor.CurrentRegion;
                return Math.Max(snapshot.ScanLastRow, region.Row + region.Rows.Count - 1);
            }
            finally
            {
                ReleaseFillComIfNotSame(region, anchor);
                ReleaseFillCom(anchor);
            }
        }

        private static IEnumerable<(int Row, IReadOnlyDictionary<int, string> Cells)> ReadExcelFillRows(Excel.Worksheet sheet,
            int firstRow, int lastRow, int[] comparedColumns, IReadOnlyDictionary<int, ExcelFillColumn> columns,
            IReadOnlyDictionary<int, ExcelFillField> fields, bool date1904, CancellationToken ct)
        {
            var left = comparedColumns[0];
            var right = comparedColumns[comparedColumns.Length - 1];
            for (var first = firstRow; first <= lastRow; first += 512)
            {
                ct.ThrowIfCancellationRequested();
                var block = FillRange(sheet, first, left, Math.Min(first + 511, lastRow), right);
                List<List<object?>> values;
                try { values = ToObjectMatrix((object?)block.Value2); }
                finally { ReleaseFillCom(block); }
                for (var r = 0; r < values.Count; r++)
                {
                    var record = new Dictionary<int, string>();
                    foreach (var col in comparedColumns)
                    {
                        var value = values[r][col - left];
                        if (!ExcelFillScope.HasData(value)) continue;
                        record.Add(col, ExcelFillValue.MatchKey(value,
                            fields.TryGetValue(col, out var field) ? field : ExcelFillField.Other,
                            columns.TryGetValue(col, out var column) ? column.NumberFormat : "General", date1904));
                    }
                    if (record.Count > 0) yield return (first + r, record);
                }
            }
        }

        private static object FillWireValue(object? value, string format) => value is string text
            ? format == "@" && text.Length > 0 && char.IsDigit(text[0]) ? text : "'" + text
            : value ?? string.Empty;

        private static FillCellState ReadFillCellState(Excel.Range cell, bool readFormat) => new FillCellState
        {
            Value = cell.Value2,
            Formula = true.Equals((object?)cell.HasFormula) ? cell.FormulaR1C1 as string : null,
            NumberFormat = cell.NumberFormat as string ?? "General",
            Format = readFormat ? ReadFillCellFormat(cell) : null
        };

        private static void ResizeExcelFillTable(Excel.ListObject table, Excel.Worksheet sheet, string address)
        {
            Excel.Range range = sheet.Range[address];
            Excel.Range? dataRange = null;
            try
            {
                // Excel adds the totals row itself. Resize expects the header and data range.
                dataRange = table.ShowTotals ? range.Resize[range.Rows.Count - 1, range.Columns.Count] : range;
                table.Resize(dataRange);
                Excel.Range actual = table.Range;
                try
                {
                    if (actual.Address[false, false] != address)
                        throw new InvalidOperationException("Kích thước bảng Excel sau khôi phục không khớp.");
                }
                finally { ReleaseFillCom(actual); }
            }
            finally { ReleaseFillComIfNotSame(dataRange, range); ReleaseFillCom(range); }
        }

        private static void RestoreFillCells(Excel.Worksheet sheet, Excel.ListObject? table, string? tableAddress,
            Dictionary<string, FillCellState> states)
        {
            if (table != null && tableAddress != null)
            {
                var area = table.Range;
                try
                {
                    if (area.Address[false, false] != tableAddress)
                        ResizeExcelFillTable(table, sheet, tableAddress);
                }
                finally { ReleaseFillCom(area); }
            }
            foreach (var item in states)
            {
                Excel.Range cell = sheet.Range[item.Key];
                try
                {
                    if (item.Value.Format != null) ApplyFillCellFormat(cell, item.Value.Format);
                    cell.NumberFormat = item.Value.NumberFormat;
                    if (item.Value.Formula != null)
                    {
                        if (!Equals(cell.FormulaR1C1, item.Value.Formula)) cell.FormulaR1C1 = item.Value.Formula;
                    }
                    else if (item.Value.Value == null) cell.ClearContents();
                    else cell.Value2 = FillWireValue(item.Value.Value, item.Value.NumberFormat);
                }
                finally { ReleaseFillCom(cell); }
            }
        }

        private HostActionResult RestoreAttachmentFill(Excel.Workbook book, FillUndoState undo)
        {
            const string action = "restoreSnapshot";
            if (!(book.ActiveSheet is Excel.Worksheet sheet) ||
                sheet.Name != undo.SheetName || ExcelSheetIdentity(sheet) != undo.SheetCodeName)
                return FailExcel(action, "Hãy quay lại đúng sheet để hoàn tác các ô đã điền.");
            if (sheet.ProtectContents) return FailExcel(action, "Sheet được bảo vệ. Chưa hoàn tác thay đổi.");
            Excel.Range target = sheet.Range[undo.Address];
            try
            {
                var error = OfficeWriteSafety.CheckUndoTarget(undo.Target, new OfficeWriteTarget
                {
                    DocumentKey = AgentWorkbookKey(book), PartKey = ExcelSheetIdentity(sheet), Address = target.Address[false, false],
                    Fingerprint = ExcelRangeFingerprint(sheet, target, CancellationToken.None)
                });
                if (error != null) return FailExcel(action, error);
            }
            finally { ReleaseFillCom(target); }
            Excel.ListObject? table = null;
            try
            {
                if (undo.TableName != null)
                {
                    table = sheet.ListObjects[undo.TableName];
                    Excel.Range area = table.Range;
                    try
                    {
                        if (area.Address[false, false] != undo.AppliedTableAddress)
                            return FailExcel(action, "Kích thước bảng đã thay đổi sau khi ghi. Chưa hoàn tác.");
                    }
                    finally { ReleaseFillCom(area); }
                }
                foreach (var item in undo.After)
                {
                    Excel.Range cell = sheet.Range[item.Key];
                    try
                    {
                        var actual = ReadFillCellState(cell, item.Value.Format != null);
                        if (!MatchesFillCellFormat(item.Value.Format, actual.Format, item.Value.NumberFormat))
                            return FailExcel(action, $"Định dạng ô {item.Key} đã đổi sau khi điền. Chưa hoàn tác.");
                    }
                    finally { ReleaseFillCom(cell); }
                }
                try
                {
                    WithExcelFillGuard(() => RestoreFillCells(sheet, table, undo.OriginalTableAddress, undo.Before), append: true);
                }
                catch (Exception ex) when (ex is COMException || ex is ArgumentException || ex is InvalidOperationException || ex is AggregateException)
                {
                    try
                    {
                        WithExcelFillGuard(() => RestoreFillCells(sheet, table, undo.AppliedTableAddress, undo.After), append: true);
                        return FailExcel(action, "Hoàn tác bị lỗi. Đã trả lại dữ liệu trước lúc hoàn tác. " + ex.Message);
                    }
                    catch (Exception recovery) when (recovery is COMException || recovery is ArgumentException ||
                        recovery is InvalidOperationException || recovery is AggregateException)
                    {
                        return new HostActionResult { Host = "excel", PartialWrite = true,
                            Error = "Excel chưa khôi phục được đầy đủ vùng dữ liệu. " + recovery.Message };
                    }
                }
                return OkExcel(action, "Đã hoàn tác dữ liệu, công thức và định dạng của nhóm ô đã điền.");
            }
            finally { ReleaseFillCom(table); }
        }

        private void WithExcelFillGuard(Action action, bool append)
        {
            WithExcelPerformanceGuard(() =>
            {
                Excel.AutoCorrect auto = _app.AutoCorrect;
                try
                {
                    var expand = auto.AutoExpandListRange;
                    var fill = auto.AutoFillFormulasInLists;
                    try
                    {
                        auto.AutoExpandListRange = false;
                        auto.AutoFillFormulasInLists = false;
                        action();
                    }
                    finally
                    {
                        try { auto.AutoFillFormulasInLists = fill; }
                        finally { auto.AutoExpandListRange = expand; }
                    }
                }
                finally { ReleaseFillCom(auto); }
            }, append);
        }

        private sealed class FillCellFormat
        {
            public string NumberFormat { get; set; } = "General";
            public int Horizontal { get; set; }
            public int Vertical { get; set; }
            public bool Wrap { get; set; }
            public int Indent { get; set; }
            public string FontName { get; set; } = "";
            public double FontSize { get; set; }
            public bool Bold { get; set; }
            public bool Italic { get; set; }
            public int Underline { get; set; }
            public bool Strike { get; set; }
            public FillColor FontColor { get; set; } = new FillColor();
            public int FillPattern { get; set; }
            public FillColor? Background { get; set; }
            public List<FillBorder> Borders { get; } = new List<FillBorder>();
        }

        private sealed class FillColor
        {
            public int Rgb { get; set; }
            public int Index { get; set; }
            public int? Theme { get; set; }
            public double Tint { get; set; }
        }

        private sealed class FillBorder
        {
            public int Line { get; set; }
            public int Weight { get; set; }
            public FillColor? Color { get; set; }
        }

        private static FillColor ReadFillColor(dynamic item)
        {
            int? theme = null;
            try
            {
                var value = Convert.ToInt32(item.ThemeColor);
                if (value > 0) theme = value;
            }
            catch (Exception ex) when (ex is COMException || ex is ArgumentException) { }
            var index = Convert.ToInt32(item.ColorIndex);
            return new FillColor
            {
                Rgb = Convert.ToInt32(item.Color), Index = Math.Min(index, 0),
                Theme = theme, Tint = Convert.ToDouble(item.TintAndShade)
            };
        }

        private static void ApplyFillColor(dynamic item, FillColor color)
        {
            if (color.Theme is int theme) item.ThemeColor = (Excel.XlThemeColor)theme;
            else if (color.Index < 0) item.ColorIndex = color.Index;
            else item.Color = color.Rgb;
            item.TintAndShade = color.Tint;
        }

        private static FillCellFormat ReadFillCellFormat(Excel.Range cell)
        {
            Excel.Font font = cell.Font;
            Excel.Interior interior = cell.Interior;
            Excel.Borders borders = cell.Borders;
            try
            {
                var format = new FillCellFormat
                {
                    NumberFormat = cell.NumberFormat as string ?? "General",
                    Horizontal = Convert.ToInt32(cell.HorizontalAlignment), Vertical = Convert.ToInt32(cell.VerticalAlignment),
                    Wrap = Convert.ToBoolean(cell.WrapText), Indent = Convert.ToInt32(cell.IndentLevel),
                    FontName = Convert.ToString(font.Name) ?? "", FontSize = Convert.ToDouble(font.Size),
                    Bold = Convert.ToBoolean(font.Bold), Italic = Convert.ToBoolean(font.Italic),
                    Underline = Convert.ToInt32(font.Underline), Strike = Convert.ToBoolean(font.Strikethrough),
                    FontColor = ReadFillColor(font), FillPattern = Convert.ToInt32(interior.Pattern)
                };
                if (format.FillPattern != (int)Excel.XlPattern.xlPatternNone) format.Background = ReadFillColor(interior);
                for (var i = 7; i <= 10; i++)
                {
                    var border = borders[(Excel.XlBordersIndex)i];
                    try
                    {
                        var line = Convert.ToInt32(border.LineStyle);
                        format.Borders.Add(line == (int)Excel.XlLineStyle.xlLineStyleNone ? new FillBorder { Line = line } :
                            new FillBorder { Line = line, Weight = Convert.ToInt32(border.Weight), Color = ReadFillColor(border) });
                    }
                    finally { ReleaseFillCom(border); }
                }
                return format;
            }
            finally { ReleaseFillCom(font); ReleaseFillCom(interior); ReleaseFillCom(borders); }
        }

        private static bool MatchesFillCellFormat(FillCellFormat? expected, FillCellFormat? actual, string numberFormat)
        {
            if (expected == null) return true;
            if (actual == null || actual.NumberFormat != numberFormat) return false;
            var savedNumberFormat = expected.NumberFormat;
            try
            {
                expected.NumberFormat = numberFormat;
                return JsonSerializer.Serialize(expected) == JsonSerializer.Serialize(actual);
            }
            finally { expected.NumberFormat = savedNumberFormat; }
        }

        private static void ApplyFillCellFormat(Excel.Range cell, FillCellFormat format)
        {
            Excel.Font font = cell.Font;
            Excel.Interior interior = cell.Interior;
            Excel.Borders borders = cell.Borders;
            try
            {
                cell.HorizontalAlignment = format.Horizontal;
                cell.VerticalAlignment = format.Vertical;
                cell.WrapText = format.Wrap;
                cell.IndentLevel = format.Indent;
                font.Name = format.FontName;
                font.Size = format.FontSize;
                font.Bold = format.Bold;
                font.Italic = format.Italic;
                font.Underline = format.Underline;
                font.Strikethrough = format.Strike;
                ApplyFillColor(font, format.FontColor);
                if (format.Background != null) ApplyFillColor(interior, format.Background);
                interior.Pattern = format.FillPattern;
                for (var i = 0; i < format.Borders.Count; i++)
                {
                    var border = borders[(Excel.XlBordersIndex)(i + 7)];
                    try
                    {
                        var state = format.Borders[i];
                        border.LineStyle = state.Line;
                        if (state.Color != null)
                        {
                            border.Weight = state.Weight;
                            ApplyFillColor(border, state.Color);
                        }
                    }
                    finally { ReleaseFillCom(border); }
                }
            }
            finally { ReleaseFillCom(font); ReleaseFillCom(interior); ReleaseFillCom(borders); }
        }
    }
}
