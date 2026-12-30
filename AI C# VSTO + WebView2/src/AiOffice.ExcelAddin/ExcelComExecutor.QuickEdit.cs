#nullable enable
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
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
        private const string QuickAction = "excel_quick_edit";

        private sealed class QuickStyleCell
        {
            public int Setting { get; set; }
            public int Color { get; set; }
            public int? Theme { get; set; }
            public double Tint { get; set; }
        }

        private sealed class QuickStyleUndo
        {
            public string Sheet { get; set; } = "";
            public ExcelQuickEditKind Kind { get; set; }
            public OfficeWriteTarget Applied { get; set; } = new OfficeWriteTarget();
            public List<QuickStyleCell> Before { get; set; } = new List<QuickStyleCell>();
        }

        public async Task<HostActionResult> ApplyQuickEditAsync(ExcelQuickEdit operation, AgentSelection selection,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, bool allowAutoApply, CancellationToken ct)
        {
            if (!allowAutoApply && confirm == null)
                return new HostActionResult { Host = "excel", Action = QuickAction, RequiresConfirmation = true,
                    Error = "Cần xác nhận vùng Excel trước khi áp dụng." };
            try
            {
                using var scope = ExcelWriteScope.Begin(selection);
                return await OfficeWriteSafety.ExecuteAsync("excel", QuickAction, selection.DocumentKey,
                    () => _sta.InvokeAsync(() => UseQuickRange(operation, (book, sheet, range) =>
                    {
                        var state = operation.IsValue ? null : ReadQuickStyle(range, operation.Kind, ct);
                        var target = DescribeQuickRange(book, sheet, range, state, ct);
                        target.ConfirmLocal = !allowAutoApply;
                        if (operation.IsValue) target.Description += " · Giá trị mới: " + operation.Value;
                        else target.Description += operation.Kind == ExcelQuickEditKind.Fill ? " · Tô màu " + operation.Value :
                            operation.Kind == ExcelQuickEditKind.Center ? " · Căn giữa" : " · In đậm";
                        return target;
                    }), ct),
                    approved => _sta.InvokeAsync(() => UseQuickRange(operation, (book, sheet, range) =>
                    {
                        if (operation.IsValue)
                        {
                            return UpdateRangeCore(new List<List<string>> { new List<string> { operation.Value } },
                                approved.Fingerprint, true, approved.Address, sheet.Name, ct, operation.Kind);
                        }
                        var before = ReadQuickStyle(range, operation.Kind, ct);
                        var actual = DescribeQuickRange(book, sheet, range, before, ct);
                        if (OfficeWriteSafety.CheckUndoTarget(approved, actual) != null)
                            return FailExcel(QuickAction, "Đích Excel đã đổi sau bước xem trước. Chưa áp dụng.");
                        return ApplyQuickStyle(book, sheet, range, operation, before, ct);
                    }), ct), confirm, ct).ConfigureAwait(false);
            }
            catch (Exception error) when (error is COMException || error is InvalidOperationException || error is ArgumentException)
            {
                return FailExcel(QuickAction, error.Message);
            }
        }

        private T UseQuickRange<T>(ExcelQuickEdit operation, Func<Excel.Workbook, Excel.Worksheet, Excel.Range, T> use)
        {
            var workbook = EnsureWorkbookOpen();
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            Excel.Range? selection = null;
            Excel.ListObject? table = null;
            Excel.Range? tableRange = null;
            Excel.Range? overlap = null;
            Excel.Range? rows = null;
            Excel.Range? columns = null;
            try
            {
                sheet = (Excel.Worksheet)workbook.ActiveSheet;
                if (operation.Kind == ExcelQuickEditKind.BoldTableHeader)
                {
                    selection = _app.Selection as Excel.Range;
                    table = selection?.ListObject;
                    tableRange = table?.Range;
                    if (selection == null || table == null || tableRange == null ||
                        (overlap = _app.Intersect(selection, tableRange)) == null ||
                        Convert.ToInt64(overlap.CountLarge) != Convert.ToInt64(selection.CountLarge))
                        throw new InvalidOperationException("Đặt con trỏ trong một Excel Table có hàng tiêu đề hoặc ghi rõ vùng cần in đậm.");
                    range = table?.HeaderRowRange ?? throw new InvalidOperationException("Excel Table này chưa hiện hàng tiêu đề.");
                }
                else range = sheet.Range[operation.Address] ?? throw new InvalidOperationException("Không xác định được vùng Excel.");
                rows = range.EntireRow;
                columns = range.EntireColumn;
                if (!false.Equals((object?)range.MergeCells) || !false.Equals((object?)rows.Hidden) || !false.Equals((object?)columns.Hidden))
                    throw new InvalidOperationException("Vùng Excel chứa ô ẩn hoặc ô gộp. Chưa áp dụng.");
                if (operation.IsValue)
                {
                    if (!false.Equals((object?)range.HasFormula))
                        throw new InvalidOperationException("Ô đích chứa công thức. Hãy nêu rõ nếu muốn thay công thức.");
                }
                else
                {
                    if (sheet.ProtectContents) throw new InvalidOperationException("Sheet đang được bảo vệ.");
                    if (Convert.ToInt64(range.CountLarge) > ExcelQuickEdit.MaxLocalStyleCells)
                        throw new InvalidOperationException("Hàng tiêu đề vượt giới hạn định dạng cục bộ. Hãy chỉ rõ một vùng tiêu đề nhỏ hơn.");
                }
                return use(workbook, sheet, range);
            }
            finally
            {
                ReleaseFillCom(columns); ReleaseFillCom(rows); ReleaseFillCom(overlap); ReleaseFillCom(tableRange);
                ReleaseFillCom(table); ReleaseFillCom(selection); ReleaseFillCom(range); ReleaseFillCom(sheet);
            }
        }

        private OfficeWriteTarget DescribeQuickRange(Excel.Workbook book, Excel.Worksheet sheet, Excel.Range range,
            List<QuickStyleCell>? style, CancellationToken ct)
        {
            var fingerprint = ExcelWriteFingerprint(book, sheet, range, ct);
            if (style != null) fingerprint = AgentSelection.Fingerprint(fingerprint + JsonSerializer.Serialize(style));
            var address = range.Address[false, false];
            return new OfficeWriteTarget
            {
                DocumentKey = AgentWorkbookKey(book), PartKey = ExcelSheetIdentity(sheet), Address = address,
                Fingerprint = fingerprint, Description = book.Name + " · " + sheet.Name + "!" + address
            };
        }

        private HostActionResult ApplyQuickStyle(Excel.Workbook book, Excel.Worksheet sheet, Excel.Range range,
            ExcelQuickEdit operation, List<QuickStyleCell> before, CancellationToken ct)
        {
            var desired = new QuickStyleCell
            {
                Setting = operation.Kind == ExcelQuickEditKind.Fill ? (int)Excel.XlPattern.xlPatternSolid :
                    operation.Kind == ExcelQuickEditKind.Center ? (int)Excel.XlHAlign.xlHAlignCenter : 1,
                Color = operation.Kind == ExcelQuickEditKind.Fill ? ColorTranslator.ToOle(ColorTranslator.FromHtml(operation.Value)) : 0
            };
            try
            {
                var verified = new List<QuickStyleCell>();
                WithExcelPerformanceGuard(() =>
                {
                    ct.ThrowIfCancellationRequested();
                    WriteQuickStyle(range, operation.Kind, desired);
                    verified = ReadQuickStyle(range, operation.Kind, ct);
                    if (verified.Exists(cell => cell.Setting != desired.Setting || cell.Color != desired.Color || cell.Tint != 0))
                        throw new InvalidOperationException("Đọc lại định dạng Excel không khớp.");
                });
                var target = DescribeQuickRange(book, sheet, range, verified, ct);
                var token = RegisterExcelUndo(new ExcelUndoRecord { WorkbookKey = target.DocumentKey,
                    TargetIdentity = ExcelWriteScope.Current?.Target,
                    QuickStyle = new QuickStyleUndo { Sheet = sheet.Name, Kind = operation.Kind, Applied = target, Before = before } });
                var message = "Đã định dạng " + target.Description + "." + CsvWriteNotice(book);
                return new HostActionResult
                {
                    Success = true, Host = "excel", Action = QuickAction, Message = message,
                    WriteCheck = new AppliedWriteCheck { Verified = true, Summary = message }, Details = new { snapshot = token }
                };
            }
            catch (Exception error) when (error is COMException || error is InvalidOperationException ||
                error is OperationCanceledException || error is AggregateException)
            {
                return RollBackQuickStyle(range, operation.Kind, before, error);
            }
        }

        private HostActionResult RestoreQuickStyle(Excel.Workbook book, QuickStyleUndo undo, CancellationToken ct)
        {
            var sheet = (Excel.Worksheet)book.Worksheets[undo.Sheet];
            Excel.Range? range = null;
            try
            {
                if (book.ReadOnly || sheet.ProtectContents) return FailExcel("restoreSnapshot", "Đích Excel đang khóa quyền ghi.");
                range = sheet.Range[undo.Applied.Address];
                if (Convert.ToInt64(range.CountLarge) != undo.Before.Count)
                    return FailExcel("restoreSnapshot", "Vùng Excel đã đổi sau khi ghi.");
                var current = ReadQuickStyle(range, undo.Kind, ct);
                var error = OfficeWriteSafety.CheckUndoTarget(undo.Applied, DescribeQuickRange(book, sheet, range, current, ct));
                if (error != null) return FailExcel("restoreSnapshot", error);
                try
                {
                    ct.ThrowIfCancellationRequested();
                    WithExcelPerformanceGuard(() => RestoreQuickCells(range, undo.Kind, undo.Before));
                    return OkExcel("restoreSnapshot", "Đã khôi phục định dạng của lần chỉnh sửa.");
                }
                catch (Exception failure) when (failure is COMException || failure is InvalidOperationException || failure is AggregateException)
                {
                    return RollBackQuickStyle(range, undo.Kind, current, failure);
                }
            }
            finally { ReleaseFillCom(range); ReleaseFillCom(sheet); }
        }

        private HostActionResult RollBackQuickStyle(Excel.Range range, ExcelQuickEditKind kind,
            List<QuickStyleCell> previous, Exception error)
        {
            try
            {
                WithExcelPerformanceGuard(() => RestoreQuickCells(range, kind, previous));
                return new HostActionResult { Host = "excel", Action = QuickAction, Cancelled = error is OperationCanceledException,
                    Error = "Đã khôi phục định dạng trước thao tác. " + error.Message };
            }
            catch (Exception rollback) when (rollback is COMException || rollback is InvalidOperationException || rollback is AggregateException)
            {
                return new HostActionResult { Host = "excel", Action = QuickAction, PartialWrite = true,
                    Error = "Không khôi phục được toàn bộ định dạng Excel. Hãy kiểm tra vùng đích." };
            }
        }

        private static List<QuickStyleCell> ReadQuickStyle(Excel.Range range, ExcelQuickEditKind kind, CancellationToken ct)
        {
            var cells = range.Cells;
            try
            {
                var count = cells.Count;
                var styles = new List<QuickStyleCell>(count);
                for (var i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Range cell = cells[i];
                    try
                    {
                        var value = new QuickStyleCell();
                        if (kind == ExcelQuickEditKind.Fill)
                        {
                            var interior = cell.Interior;
                            try
                            {
                                value.Setting = Convert.ToInt32((object)interior.Pattern, CultureInfo.InvariantCulture);
                                if (value.Setting == (int)Excel.XlPattern.xlPatternSolid)
                                {
                                    value.Color = Convert.ToInt32((object)interior.Color, CultureInfo.InvariantCulture);
                                    value.Tint = interior.TintAndShade;
                                    try { value.Theme = (int)interior.ThemeColor; } catch (COMException) { }
                                }
                                else if (value.Setting != (int)Excel.XlPattern.xlPatternNone)
                                    throw new InvalidOperationException("Vùng có nền hoa văn hoặc chuyển màu. Chưa áp dụng định dạng cục bộ.");
                            }
                            finally { ReleaseFillCom(interior); }
                        }
                        else if (kind == ExcelQuickEditKind.Center)
                            value.Setting = Convert.ToInt32((object)cell.HorizontalAlignment, CultureInfo.InvariantCulture);
                        else
                        {
                            var font = cell.Font;
                            try
                            {
                                if (!((object?)font.Bold is bool bold))
                                    throw new InvalidOperationException("Ô có chữ đậm xen kẽ. Chưa áp dụng để có thể giữ nguyên định dạng.");
                                value.Setting = bold ? 1 : 0;
                            }
                            finally { ReleaseFillCom(font); }
                        }
                        styles.Add(value);
                    }
                    finally { ReleaseFillCom(cell); }
                }
                return styles;
            }
            finally { ReleaseFillCom(cells); }
        }

        private static void RestoreQuickCells(Excel.Range range, ExcelQuickEditKind kind, List<QuickStyleCell> state)
        {
            var cells = range.Cells;
            try
            {
                for (var i = 0; i < state.Count; i++)
                {
                    Excel.Range cell = cells[i + 1];
                    try { WriteQuickStyle(cell, kind, state[i]); }
                    finally { ReleaseFillCom(cell); }
                }
            }
            finally { ReleaseFillCom(cells); }
        }

        private static void WriteQuickStyle(Excel.Range range, ExcelQuickEditKind kind, QuickStyleCell value)
        {
            if (kind == ExcelQuickEditKind.Fill)
            {
                var interior = range.Interior;
                try
                {
                    interior.Pattern = value.Setting;
                    if (value.Setting == (int)Excel.XlPattern.xlPatternSolid)
                    {
                        if (value.Theme is int theme) interior.ThemeColor = (Excel.XlThemeColor)theme;
                        else interior.Color = value.Color;
                        interior.TintAndShade = value.Tint;
                    }
                }
                finally { ReleaseFillCom(interior); }
            }
            else if (kind == ExcelQuickEditKind.Center) range.HorizontalAlignment = value.Setting;
            else
            {
                var font = range.Font;
                try { font.Bold = value.Setting != 0; }
                finally { ReleaseFillCom(font); }
            }
        }
    }
}
