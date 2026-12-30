#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace AiOffice.ExcelAddin
{
    public sealed partial class ExcelComExecutor
    {
        private sealed class ExcelUndoRecord
        {
            public string WorkbookKey { get; set; } = string.Empty;
            public string? Snapshot { get; set; }
            public List<(string Sheet, OfficeWriteTarget Target)> Ranges { get; } = new List<(string, OfficeWriteTarget)>();
            public OfficeWriteTarget? WorkbookState { get; set; }
            public string? RecoveryFile { get; set; }
            public string? RecoveryHash { get; set; }
            public FillUndoState? Fill { get; set; }
            public QualityUndo? Quality { get; set; }
            public QuickStyleUndo? QuickStyle { get; set; }
            public AgentSelection? TargetIdentity { get; set; }
            public string? StructuralFingerprint { get; set; }
        }

        private readonly Dictionary<string, ExcelUndoRecord> _excelUndo = new Dictionary<string, ExcelUndoRecord>();
        private readonly Queue<string> _excelUndoOrder = new Queue<string>();

        public Task<HostActionResult> ExecuteDestructiveExcelWriteAsync(ExcelStructureRequest request,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            if (!OfficeWriteSafety.IsDestructiveExcelAction(request.Action))
                return Task.FromResult(FailExcel("edit_excel_structure", "Thao tác này không thuộc luồng xóa Excel."));
            return OfficeWriteSafety.ExecuteAsync("excel", request.Action!, request.ExpectedDocumentKey,
                () => _sta.InvokeAsync(() => InspectDestructiveExcelWrite(request, ct), ct),
                target => _sta.InvokeAsync(() => ApplyDestructiveExcelWrite(request, target, ct), ct), confirm, ct);
        }

        private OfficeWriteTarget InspectDestructiveExcelWrite(ExcelStructureRequest request, CancellationToken ct)
        {
            var wb = EnsureWorkbookOpen();
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            try
            {
                string address;
                switch (request.Action!.Trim().ToLowerInvariant())
                {
                    case "deleterows":
                        var rows = ResolveRowSpan(wb, request);
                        sheet = rows.Sheet;
                        address = $"{rows.StartRow}:{rows.StartRow + rows.Count - 1}";
                        break;
                    case "deletecolumns":
                        var columns = ResolveColSpan(wb, request);
                        sheet = columns.Sheet;
                        address = $"{WorkbookScanAnalyzer.ColIndexToLetter(columns.StartCol - 1)}:" +
                                  WorkbookScanAnalyzer.ColIndexToLetter(columns.StartCol + columns.Count - 2);
                        break;
                    case "removeduplicates":
                        if (string.IsNullOrWhiteSpace(request.TargetAddress))
                        {
                            sheet = ResolveWorksheet(wb, request.SheetName);
                            range = sheet.UsedRange;
                        }
                        else (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                        address = range.Address[false, false];
                        break;
                    default:
                        sheet = ResolveWorksheet(wb, request.SheetName);
                        address = "toàn bộ sheet";
                        break;
                }
                return new OfficeWriteTarget
                {
                    DocumentKey = AgentWorkbookKey(wb), PartKey = sheet.CodeName, Address = address,
                    Fingerprint = WorkbookContentFingerprint(wb, ct), Destructive = true,
                    Description = $"{wb.Name} · {sheet.Name} · {address} · {request.Action}"
                };
            }
            finally { ReleaseFillCom(range); ReleaseFillCom(sheet); }
        }

        private HostActionResult ApplyDestructiveExcelWrite(ExcelStructureRequest request, OfficeWriteTarget approved, CancellationToken ct)
        {
            var wb = EnsureWorkbookOpen();
            if (approved.DocumentKey != AgentWorkbookKey(wb))
                return FailExcel("edit_excel_structure", "Sổ Excel đã thay đổi sau khi xác nhận. Chưa ghi dữ liệu.");
            var extension = ((int)wb.FileFormat) switch
            {
                50 => ".xlsb", 51 or 61 => ".xlsx", 52 => ".xlsm", 56 or -4143 => ".xls", _ => null
            };
            if (extension == null)
                return FailExcel("edit_excel_structure", "Cần lưu sổ ở định dạng Excel có thể tạo bản sao trước khi xóa.");

            var path = OfficeRuntimeFiles.CreateTemporaryPath(extension);
            string digest;
            try
            {
                wb.SaveCopyAs(path);
                digest = RecoveryFileHash(path);
            }
            catch (Exception ex) when (ex is COMException || ex is IOException || ex is UnauthorizedAccessException)
            {
                TryDeleteFile(path);
                return FailExcel("edit_excel_structure", "Không tạo được bản sao khôi phục. Chưa xóa dữ liệu.");
            }
            try
            {
                ct.ThrowIfCancellationRequested();
                if (OfficeWriteSafety.CheckUndoTarget(approved, InspectDestructiveExcelWrite(request, ct)) != null)
                {
                    TryDeleteFile(path);
                    return FailExcel("edit_excel_structure", "Sổ Excel hoặc phạm vi xóa đã thay đổi sau khi xác nhận. Chưa ghi dữ liệu.");
                }
            }
            catch { TryDeleteFile(path); throw; }

            HostActionResult result;
            try { result = ExecuteExcelStructure(request, ct); }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is ArgumentException || ex is OperationCanceledException)
            {
                result = FailExcel("edit_excel_structure", "Excel không hoàn tất thao tác: " + ex.Message);
            }

            string after;
            try { after = WorkbookContentFingerprint(wb, CancellationToken.None); }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException)
            {
                result.PartialWrite = true;
                result.Success = false;
                result.Error = "Chưa xác minh được trạng thái Excel sau thao tác. Bản sao khôi phục: " + path;
                return result;
            }
            if (!result.Success && after == approved.Fingerprint)
            {
                TryDeleteFile(path);
                return result;
            }
            var undo = new ExcelUndoRecord
            {
                WorkbookKey = approved.DocumentKey, RecoveryFile = path, RecoveryHash = digest,
                WorkbookState = new OfficeWriteTarget
                    { DocumentKey = approved.DocumentKey, PartKey = approved.PartKey, Address = approved.Address, Fingerprint = after }
            };
            if (!result.Success) result.PartialWrite = true;
            SetUndoDetails(result, RegisterExcelUndo(undo));
            return result;
        }

        // A deleted sheet can change formulas on other sheets. Guard the whole recovery copy, not just the deletion span.
        private string WorkbookContentFingerprint(Excel.Workbook wb, CancellationToken ct)
        {
            var hashes = new List<string>();
            foreach (Excel.Worksheet sheet in wb.Worksheets)
            {
                Excel.Range? used = null;
                try
                {
                    used = sheet.UsedRange;
                    var rows = used.Rows.Count;
                    var cols = used.Columns.Count;
                    hashes.Add(JsonSerializer.Serialize(new { sheet.Name, sheet.CodeName, visible = (int)sheet.Visible, address = used.Address[false, false] }));
                    var step = Math.Max(1, 16_384 / cols);
                    for (var row = 0; row < rows; row += step)
                    {
                        ct.ThrowIfCancellationRequested();
                        Excel.Range? first = null;
                        Excel.Range? last = null;
                        Excel.Range? page = null;
                        try
                        {
                            first = (Excel.Range)sheet.Cells[used.Row + row, used.Column];
                            last = (Excel.Range)sheet.Cells[used.Row + Math.Min(rows, row + step) - 1, used.Column + cols - 1];
                            page = sheet.Range[first, last];
                            hashes.Add(AgentSelection.Fingerprint(JsonSerializer.Serialize(new
                                { values = ToObjectMatrix(page.Value2), formulas = ToStringMatrix(page.Formula) })));
                        }
                        finally { ReleaseComSafe(page); ReleaseComIfNotSame(last, first); ReleaseComSafe(first); }
                    }
                }
                finally { ReleaseComSafe(used); ReleaseComSafe(sheet); }
            }
            return AgentSelection.Fingerprint(JsonSerializer.Serialize(hashes));
        }

        private string GuardRangeSnapshot(Excel.Workbook wb, string snapshot, CancellationToken ct)
        {
            using var json = JsonDocument.Parse(snapshot);
            var items = json.RootElement.ValueKind == JsonValueKind.Array
                ? json.RootElement.EnumerateArray().ToArray() : new[] { json.RootElement };
            var undo = new ExcelUndoRecord { WorkbookKey = AgentWorkbookKey(wb), Snapshot = snapshot };
            foreach (var item in items)
            {
                var name = item.GetProperty("sheetName").GetString()!;
                var structural = item.GetProperty("type").GetString() is "insertExcelColumn" or "splitColumn";
                if (structural && undo.StructuralFingerprint == null)
                    undo.StructuralFingerprint = WorkbookContentFingerprint(wb, ct);
                var address = !structural && item.TryGetProperty("address", out var cell) ? cell.GetString() : null;
                undo.Ranges.Add((name, InspectExcelUndoRange(wb, name, address, ct)));
            }
            return RegisterExcelUndo(undo);
        }

        private OfficeWriteTarget InspectExcelUndoRange(Excel.Workbook wb, string name, string? address, CancellationToken ct)
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            try
            {
                sheet = (Excel.Worksheet)wb.Worksheets[name];
                range = address == null ? sheet.UsedRange : sheet.Range[address];
                return DescribeExcelUndoRange(wb, sheet, range, address == null, ct);
            }
            finally { ReleaseFillCom(range); ReleaseFillCom(sheet); }
        }

        private OfficeWriteTarget DescribeExcelUndoRange(Excel.Workbook workbook, Excel.Worksheet sheet,
            Excel.Range range, bool entireSheet, CancellationToken ct) => new OfficeWriteTarget
        {
            DocumentKey = AgentWorkbookKey(workbook), PartKey = ExcelSheetIdentity(sheet),
            Address = entireSheet ? "*" : range.Address[false, false],
            Fingerprint = ExcelRangeFingerprint(sheet, range, ct)
        };

        private void BindStructureSnapshot(Excel.Workbook wb, HostActionResult result, CancellationToken ct)
        {
            if (result.Details == null) return;
            using var doc = JsonDocument.Parse(JsonSerializer.Serialize(result.Details));
            if (doc.RootElement.ValueKind != JsonValueKind.Object ||
                !doc.RootElement.TryGetProperty("snapshot", out var item) || item.ValueKind != JsonValueKind.String) return;
            var snapshot = item.GetString();
            if (string.IsNullOrWhiteSpace(snapshot)) return;
            using var format = JsonDocument.Parse(snapshot!);
            if (format.RootElement.TryGetProperty("guardedDateUndo", out _)) return;
            SetUndoDetails(result, GuardRangeSnapshot(wb, snapshot!, ct));
        }

        private static void SetUndoDetails(HostActionResult result, string token)
        {
            var details = result.Details == null ? new Dictionary<string, object?>() :
                JsonSerializer.Deserialize<Dictionary<string, object?>>(JsonSerializer.Serialize(result.Details))!;
            details["snapshot"] = token;
            result.Details = details;
        }

        private string RegisterExcelUndo(ExcelUndoRecord undo)
        {
            var id = Guid.NewGuid().ToString("N");
            _excelUndo[id] = undo;
            _excelUndoOrder.Enqueue(id);
            if (_excelUndoOrder.Count > 32)
            {
                var old = _excelUndoOrder.Dequeue();
                if (_excelUndo.TryGetValue(old, out var record) && record.RecoveryFile != null)
                    TryDeleteFile(record.RecoveryFile);
                _excelUndo.Remove(old);
            }
            return JsonSerializer.Serialize(new { guardedExcelUndo = id });
        }

        private HostActionResult RestoreGuardedExcelUndo(Excel.Workbook wb, string id, CancellationToken ct)
        {
            if (!_excelUndo.TryGetValue(id, out var entry))
                return FailExcel("restoreSnapshot", "Bản hoàn tác đã dùng hoặc không còn trong phiên Excel.");
            if (entry.WorkbookKey != AgentWorkbookKey(wb))
                return FailExcel("restoreSnapshot", "Hãy mở lại đúng sổ Excel đã chỉnh sửa trước khi hoàn tác.");
            if (entry.TargetIdentity is AgentSelection expected)
            {
                var current = ReadAgentSelection();
                if (expected.SheetName != current.SheetName || expected.TargetKey != current.TargetKey)
                    return FailExcel("restoreSnapshot", "Hãy mở lại đúng sheet Excel đã chỉnh sửa trước khi hoàn tác.");
            }
            try
            {
                if (entry.StructuralFingerprint != null && entry.StructuralFingerprint != WorkbookContentFingerprint(wb, ct))
                    return FailExcel("restoreSnapshot", "Sổ đã thay đổi sau khi ghi. Không hoàn tác thao tác đổi cấu trúc.");
                foreach (var item in entry.Ranges)
                {
                    var actual = InspectExcelUndoRange(wb, item.Sheet, item.Target.Address == "*" ? null : item.Target.Address, ct);
                    var error = OfficeWriteSafety.CheckUndoTarget(item.Target, actual);
                    if (error != null) return FailExcel("restoreSnapshot", error);
                }
                if (entry.WorkbookState != null)
                {
                    if (entry.WorkbookState.Fingerprint != WorkbookContentFingerprint(wb, ct))
                        return FailExcel("restoreSnapshot", "Sổ Excel đã thay đổi sau khi ghi. Bản khôi phục được giữ lại tại " + entry.RecoveryFile);
                    if (entry.RecoveryFile == null || !File.Exists(entry.RecoveryFile) ||
                        RecoveryFileHash(entry.RecoveryFile) != entry.RecoveryHash)
                        return FailExcel("restoreSnapshot", "Bản sao Excel bị thiếu hoặc đã thay đổi.");

                    var security = _app.AutomationSecurity;
                    var events = _app.EnableEvents;
                    try
                    {
                        _app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable;
                        _app.EnableEvents = false;
                        var recovered = _app.Workbooks.Open(entry.RecoveryFile, UpdateLinks: 0, ReadOnly: true);
                        ReleaseComSafe(recovered);
                    }
                    finally
                    {
                        try { _app.AutomationSecurity = security; }
                        finally { _app.EnableEvents = events; }
                    }
                    _excelUndo.Remove(id);
                    return OkExcel("openRecoveryCopy", "Đã mở bản sao đầy đủ trước khi xóa. Dùng Save As để giữ bản khôi phục dưới tên bạn chọn.");
                }

                if (entry.Fill != null)
                {
                    var restored = RestoreAttachmentFill(wb, entry.Fill);
                    if (restored.Success) _excelUndo.Remove(id);
                    return restored;
                }
                if (entry.Quality != null)
                {
                    var restored = RestoreQuality(wb, entry.Quality, ct);
                    if (restored.Success) _excelUndo.Remove(id);
                    return restored;
                }
                if (entry.QuickStyle != null)
                {
                    var restored = RestoreQuickStyle(wb, entry.QuickStyle, ct);
                    if (restored.Success) _excelUndo.Remove(id);
                    return restored;
                }
                _excelUndo.Remove(id);
                using var json = JsonDocument.Parse(entry.Snapshot!);
                WithExcelPerformanceGuard(() =>
                {
                    if (json.RootElement.ValueKind == JsonValueKind.Array)
                        for (var i = json.RootElement.GetArrayLength() - 1; i >= 0; i--)
                            RestoreSingleSnapshotItem(wb, json.RootElement[i]);
                    else RestoreSingleSnapshotItem(wb, json.RootElement);
                });
                return OkExcel("restoreSnapshot", "Đã khôi phục đúng vùng Excel đã ghi.");
            }
            catch (Exception ex) when (ex is COMException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return FailExcel("restoreSnapshot", "Không hoàn tất khôi phục Excel: " + ex.Message);
            }
        }

        private static string RecoveryFileHash(string path)
        {
            using var file = File.OpenRead(path);
            using var sha = SHA256.Create();
            return Convert.ToBase64String(sha.ComputeHash(file));
        }

        private static bool[,] ReadTableFormulaMask(Excel.Range range, int rows, int columns)
        {
            var result = new bool[rows, columns];
            var uniform = range.HasFormula as bool?;
            if (uniform == false) return result;
            if (!uniform.HasValue && (long)rows * columns > 1)
            {
                Excel.Range? formulas = null;
                try
                {
                    formulas = range.SpecialCells(Excel.XlCellType.xlCellTypeFormulas);
                    var firstRow = range.Row;
                    var firstColumn = range.Column;
                    foreach (Excel.Range area in formulas.Areas)
                    {
                        try
                        {
                            var rowStart = Math.Max(0, area.Row - firstRow);
                            var rowEnd = Math.Min(rows, area.Row - firstRow + area.Rows.Count);
                            var colStart = Math.Max(0, area.Column - firstColumn);
                            var colEnd = Math.Min(columns, area.Column - firstColumn + area.Columns.Count);
                            for (var r = rowStart; r < rowEnd; r++)
                                for (var c = colStart; c < colEnd; c++) result[r, c] = true;
                        }
                        finally { ReleaseComIfNotSame(area, formulas, range); }
                    }
                    return result;
                }
                catch (COMException) { /* Fall back to checking each cell when SpecialCells is unavailable. */ }
                finally { ReleaseComIfNotSame(formulas, range); }
            }
            for (var row = 0; row < rows; row++)
                for (var col = 0; col < columns; col++)
                {
                    if (uniform == true) { result[row, col] = true; continue; }
                    var cell = (Excel.Range)range.Cells[row + 1, col + 1];
                    try { result[row, col] = (bool?)cell.HasFormula == true; }
                    finally { ReleaseComIfNotSame(cell, range); }
                }
            return result;
        }

        private static void RestoreFailedTableWrite(Excel.Range range, List<List<object?>> values,
            List<List<object?>> formulas, bool[,] hasFormula, List<List<string>> formats)
        {
            var matrix = new object[values.Count, values[0].Count];
            for (var row = 0; row < values.Count; row++)
            {
                for (var col = 0; col < values[row].Count; col++)
                {
                    var value = values[row][col];
                    matrix[row, col] = hasFormula[row, col] ? formulas[row][col]! :
                        value is string literal ? "'" + literal : value!;
                }
            }
            if (matrix.Length == 1) range.Formula = matrix[0, 0];
            else range.Formula = matrix;
            for (var row = 0; row < formats.Count; row++)
                for (var col = 0; col < formats[row].Count; col++)
                {
                    var cell = (Excel.Range)range.Cells[row + 1, col + 1];
                    try { if (formats[row][col].Length > 0) cell.NumberFormat = formats[row][col]; }
                    finally { ReleaseComIfNotSame(cell, range); }
                }
        }
    }
}
