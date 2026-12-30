#nullable enable
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Security;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using AiOffice.Core.Schema;
using AiOffice.VstoCommon;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;

namespace AiOffice.ExcelAddin
{
    /// <summary>
    /// Native Excel COM Interop executor implementing workbook scanning, range reads/writes,
    /// Excel 2019 safe formula plans, dropdown Data Validation, ListObject tables, and snapshot undo.
    /// </summary>
    public sealed partial class ExcelComExecutor : IOfficeHostContext, IExcelHostAdapter, IVbaHostAdapter, IAgentSelectionHost, IExcelReconciliationHost, IOpenExcelWorkbookHost, IExcelAttachmentFillHost, IScopedExcelWriteHost, IExcelQualityHost, IExcelQuickEditHost, IExcelApplicationState<Excel.XlCalculation>
    {
        private const string SettingsXmlNamespace = "urn:aioffice:vsto:settings";
        private readonly Excel.Application _app;
        private readonly StaThreadInvoker _sta;

        public ExcelComExecutor(Excel.Application app, StaThreadInvoker sta)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            _sta = sta ?? throw new ArgumentNullException(nameof(sta));
        }

        private sealed class DateUndoCell
        {
            public int Row { get; set; }
            public int Column { get; set; }
            public object? Value { get; set; }
            public string Format { get; set; } = string.Empty;
        }

        private sealed class DateUndoRecord
        {
            public string WorkbookKey { get; set; } = string.Empty;
            public string SheetName { get; set; } = string.Empty;
            public string SheetKey { get; set; } = string.Empty;
            public string Address { get; set; } = string.Empty;
            public string AppliedFingerprint { get; set; } = string.Empty;
            public List<DateUndoCell> Cells { get; set; } = new List<DateUndoCell>();
        }

        private readonly Dictionary<string, DateUndoRecord> _dateUndoRecords = new Dictionary<string, DateUndoRecord>();
        private readonly Queue<string> _dateUndoOrder = new Queue<string>();

        public string HostName => "Excel";

        public Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default) =>
            GetDocumentIdentityForWindowAsync(null, ct);

        public Task<OfficeDocumentIdentity> GetDocumentIdentityForWindowAsync(object? targetWindow, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            Excel.Workbook? wb = null;
            try
            {
                if (targetWindow is Excel.Window ew)
                {
                    wb = ew.Parent as Excel.Workbook;
                }
                else
                {
                    if (_app.Workbooks.Count == 0)
                    {
                        return OfficeDocumentIdentity.Empty(HostName);
                    }
                    wb = _app.ActiveWorkbook;
                }
            }
            catch
            {
                return OfficeDocumentIdentity.Empty(HostName);
            }

            if (wb == null)
            {
                return OfficeDocumentIdentity.Empty(HostName);
            }

            // Do NOT write to CustomXMLParts when inspecting an unsaved workbook,
            // otherwise Excel marks the blank workbook dirty and prompts to save on close.
            return OfficeDocumentIdentity.FromComDocument(
                HostName,
                wb,
                () => wb.Path,
                () => wb.Name,
                () => wb.FullName);
        }, ct);

        private static string AgentWorkbookKey(Excel.Workbook workbook) =>
            OfficeDocumentIdentity.ComputePathDocumentKey("Excel", workbook.FullName) + ":" + AgentSelection.ComKey(workbook);

        public Task<string> GetAgentDocumentKeyAsync(CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var workbook = _app.ActiveWorkbook;
            return workbook == null ? string.Empty : AgentWorkbookKey(workbook);
        }, ct);

        public Task<AgentSelection> CaptureAgentSelectionAsync(CancellationToken ct) => _sta.InvokeAsync(() => ReadAgentSelection(true), ct);

        private AgentSelection ReadAgentSelection(bool retainIdentity = false)
        {
            var selected = new AgentSelection();
            var workbook = _app.ActiveWorkbook;
            if (workbook == null) return selected;
            try
            {
                selected.DocumentKey = AgentWorkbookKey(workbook);
                selected.DocumentName = workbook.Name;
                if (retainIdentity) selected.RetainComIdentity(workbook, null);
                if (_app.Selection is Excel.Range range)
                {
                    Excel.Worksheet? sheet = null;
                    try
                    {
                        sheet = range.Worksheet;
                        selected.Areas = range.Areas.Count;
                        selected.Address = range.Address[false, false];
                        selected.SheetName = sheet.Name;
                        selected.TargetKey = ExcelSheetIdentity(sheet);
                        if (retainIdentity && selected.TargetKey.StartsWith("com:", StringComparison.Ordinal))
                        {
                            selected.RetainComIdentity(workbook, sheet);
                            sheet = null; // The session keeps this reference alive while the worksheet has no CodeName.
                        }
                    }
                    finally { ReleaseFillCom(sheet); ReleaseFillCom(range); }
                }
                return selected;
            }
            finally { if (!retainIdentity) ReleaseFillCom(workbook); }
        }

        private bool IsExpectedExcelTargetActive() =>
            ExcelWriteScope.Current == null || ExcelWriteScope.Matches(ExcelWriteScope.Current.Target, ReadAgentSelection());

        private static string ExcelSheetIdentity(Excel.Worksheet sheet)
        {
            // Some new, unsaved sheets have no VBA code name yet.
            var codeName = sheet.CodeName;
            return string.IsNullOrWhiteSpace(codeName) ? "com:" + AgentSelection.ComKey(sheet) : codeName;
        }

        private string ExcelRangeFingerprint(Excel.Worksheet sheet, Excel.Range range, CancellationToken ct) =>
            AgentSelection.Fingerprint(JsonSerializer.Serialize(new
            {
                code = sheet.CodeName,
                addr = range.Address[false, false],
                values = ToObjectMatrix((object?)range.Value2),
                formulas = ToStringMatrix((object?)range.Formula),
                formats = ReadNumberFormatsMatrix(range, range.Rows.Count, range.Columns.Count, ct)
            }));

        private HostActionResult RestoreGuardedDates(Excel.Workbook wb, string? id, CancellationToken ct)
        {
            if (id == null || !_dateUndoRecords.TryGetValue(id, out var undo))
                return FailExcel("restoreSnapshot", "Lần hoàn tác này đã dùng hoặc không còn trong phiên Excel.");
            if (undo.WorkbookKey != AgentWorkbookKey(wb))
                return FailExcel("restoreSnapshot", "Hãy mở lại đúng sổ Excel đã chỉnh sửa trước khi hoàn tác.");

            var (sheet, range) = ResolveTargetRange(wb, undo.Address, undo.SheetName);
            try
            {
                if (sheet.CodeName != undo.SheetKey || ExcelRangeFingerprint(sheet, range, ct) != undo.AppliedFingerprint)
                    return FailExcel("restoreSnapshot", "Vùng Excel đã đổi sau khi Agent ghi. Đã giữ nguyên chỉnh sửa hiện tại.");

                // Consume before writing so a partially failed restore cannot repeat changes.
                _dateUndoRecords.Remove(id);
                var restored = 0;
                try
                {
                    foreach (var original in undo.Cells)
                    {
                        var cell = (Excel.Range)range.Cells[original.Row, original.Column];
                        try
                        {
                            cell.Value2 = original.Value is string text ? "'" + text : original.Value;
                            cell.NumberFormat = original.Format;
                            restored++;
                        }
                        finally { ReleaseComIfNotSame(cell, range); }
                    }
                    return OkExcel("restoreSnapshot", $"Đã khôi phục {restored} ô ngày tại {sheet.Name}!{undo.Address}.");
                }
                catch (COMException)
                {
                    return FailExcel("restoreSnapshot", $"Đã khôi phục {restored}/{undo.Cells.Count} ô. Kiểm tra lại vùng trước khi sửa tiếp.");
                }
            }
            finally
            {
                ReleaseComSafe(range);
                ReleaseComSafe(sheet);
            }
        }

        public Task<string> GetSelectedTextAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.ActiveWorkbook == null || !(_app.Selection is Excel.Range range)) return string.Empty;
            var matrix = ToStringMatrix((object?)range.Value2);
            return FormatMatrixAsTsv(matrix);
        }, ct);

        public Task<string> GetFullDocumentTextAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.ActiveWorkbook == null || !(_app.ActiveSheet is Excel.Worksheet sheet)) return string.Empty;
            var used = sheet.UsedRange;
            var clampedRows = Math.Min(used.Rows.Count, 200);
            var clampedCols = Math.Min(used.Columns.Count, 40);
            if (clampedRows <= 0 || clampedCols <= 0) return string.Empty;
            var target = sheet.Range[used.Cells[1, 1], used.Cells[clampedRows, clampedCols]];
            var matrix = ToStringMatrix((object?)target.Value2);
            return FormatMatrixAsTsv(matrix);
        }, ct);

        public Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.ActiveWorkbook == null) return false;
            var rows = ParseDelimitedTextToMatrix(text);
            return UpdateRangeCore(rows, null, true, null, null, ct).Success;
        }, ct);

        public Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default) => _sta.InvokeAsync<string?>(() =>
        {
            if (OfficePaneBoundary.IsLegacyChatKey(key)) return null;
            if (string.IsNullOrWhiteSpace(key) || _app.ActiveWorkbook == null) return null;
            try
            {
                foreach (Office.CustomXMLPart part in _app.ActiveWorkbook.CustomXMLParts)
                {
                    if (!string.Equals(part.NamespaceURI, SettingsXmlNamespace, StringComparison.Ordinal)) continue;
                    var xdoc = XDocument.Parse(part.XML);
                    var kAttr = xdoc.Root?.Attribute("key")?.Value;
                    if (string.Equals(kAttr, key, StringComparison.Ordinal))
                    {
                        return xdoc.Root?.Element(XName.Get("Value", SettingsXmlNamespace))?.Value;
                    }
                }
            }
            catch
            {
                // Ignore corrupt/unavailable part
            }
            return null;
        }, ct);

        public Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (OfficePaneBoundary.IsLegacyChatKey(key)) return true;
            if (string.IsNullOrWhiteSpace(key) || _app.ActiveWorkbook == null) return true;
            try
            {
                RemoveCustomXmlSettingInternal(key);
                var xml = new XDocument(
                    new XElement(XName.Get("AiOfficeSetting", SettingsXmlNamespace),
                        new XAttribute("key", key),
                        new XElement(XName.Get("Value", SettingsXmlNamespace), value ?? string.Empty))).ToString();
                _app.ActiveWorkbook.CustomXMLParts.Add(xml);
            }
            catch
            {
                // Ignored in protected/unsaved edge cases
            }
            return true;
        }, ct);

        public Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (!string.IsNullOrWhiteSpace(key) && _app.ActiveWorkbook != null)
            {
                try { RemoveCustomXmlSettingInternal(key); } catch { }
            }
            return true;
        }, ct);

        public Task<WorkbookScanResult> ScanWorkbookAsync(int sampleRows = 5, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var result = new WorkbookScanResult { ScannedAt = DateTime.UtcNow.ToString("O") };
            var wb = _app.ActiveWorkbook;
            if (wb == null)
            {
                result.Digest = WorkbookScanAnalyzer.GenerateWorkbookDigest(result);
                return result;
            }

            const int maxSampleCols = 80;
            const int maxErrorScanRows = 5000;
            const int maxErrorScanCols = 200;
            const int chunkRowSize = 500;
            const int maxDetailedErrors = 50;

            var sampleLimit = Math.Max(1, Math.Min(sampleRows, 20));
            var totalFormulas = 0;
            var totalErrors = 0;

            Excel.Sheets? worksheets = null;
            try
            {
                worksheets = wb.Worksheets;
                foreach (Excel.Worksheet sheet in worksheets)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Range? used = null;
                    Excel.Range? sampleRange = null;
                    try
                    {
                        used = sheet.UsedRange;
                        var rowCount = used.Rows.Count;
                        var colCount = used.Columns.Count;
                        var startRow = used.Row;
                        var startCol = used.Column;
                        var address = used.Address[false, false];

                        var isSingleEmpty = rowCount == 1 && colCount == 1 && used.Value2 == null;
                        var sheetInfo = new SheetScanInfo
                        {
                            Name = sheet.Name,
                            Address = address,
                            IsEmpty = isSingleEmpty,
                            IsProtected = sheet.ProtectContents,
                            RowCount = isSingleEmpty ? 0 : rowCount,
                            ColumnCount = isSingleEmpty ? 0 : colCount
                        };

                        PopulateSheetExtendedMetadata(sheet, sheetInfo, ct);

                        if (!isSingleEmpty)
                        {
                            var sampleTotalRows = Math.Min(rowCount, sampleLimit + 1);
                            var clampedSampleCols = Math.Min(colCount, maxSampleCols);
                            sampleRange = sheet.Range[used.Cells[1, 1], used.Cells[sampleTotalRows, clampedSampleCols]];
                            var valMatrix = ToObjectMatrix(SafeGetRangeProperty(() => sampleRange.Value2));
                            var formMatrix = ToStringMatrix(SafeGetRangeProperty(() => sampleRange.Formula));
                            var r1c1Matrix = ToStringMatrix(SafeGetRangeProperty(() => sampleRange.FormulaR1C1));

                            var firstValStr = valMatrix.Count > 1 && valMatrix[1].Count > 0
                                ? FormatCellValueToString(valMatrix[1][0])
                                : (valMatrix.Count > 0 && valMatrix[0].Count > 0 ? FormatCellValueToString(valMatrix[0][0]) : string.Empty);

                            sheetInfo.Fingerprint = WorkbookScanAnalyzer.ComputeSheetFingerprint(sheet.Name, address, rowCount, colCount, firstValStr);

                            var sampleFormulasForRefs = new List<string?>();
                            var dataStartIdx = rowCount > 1 ? 1 : 0;

                            for (var c = 0; c < clampedSampleCols; c++)
                            {
                                var headerText = valMatrix.Count > 0 && c < valMatrix[0].Count
                                    ? FormatCellValueToString(valMatrix[0][c]).Trim()
                                    : string.Empty;
                                if (string.IsNullOrEmpty(headerText)) headerText = $"Cột {c + 1}";

                                var samples = new List<object?>();
                                var sampleStrings = new List<string>();
                                var r1c1Samples = new List<string>();
                                var a1Samples = new List<string>();
                                var colErrors = new List<CellFormulaError>();
                                var hasFormulas = false;

                                for (var r = dataStartIdx; r < valMatrix.Count; r++)
                                {
                                    var cellVal = c < valMatrix[r].Count ? valMatrix[r][c] : null;
                                    var cellFormula = r < formMatrix.Count && c < formMatrix[r].Count ? formMatrix[r][c] : string.Empty;
                                    var cellR1C1 = r < r1c1Matrix.Count && c < r1c1Matrix[r].Count ? r1c1Matrix[r][c] : string.Empty;

                                    var cellValStr = FormatCellValueToString(cellVal);
                                    if (cellVal != null && !string.IsNullOrWhiteSpace(cellValStr))
                                    {
                                        samples.Add(cellVal);
                                        if (sampleStrings.Count < 3) sampleStrings.Add(cellValStr);
                                    }

                                    if (!string.IsNullOrEmpty(cellFormula) && cellFormula.StartsWith("=", StringComparison.Ordinal))
                                    {
                                        hasFormulas = true;
                                        sampleFormulasForRefs.Add(cellFormula);
                                        if (a1Samples.Count < 2 && !a1Samples.Contains(cellFormula)) a1Samples.Add(cellFormula);
                                        if (!string.IsNullOrEmpty(cellR1C1) && r1c1Samples.Count < 2 && !r1c1Samples.Contains(cellR1C1))
                                        {
                                            r1c1Samples.Add(cellR1C1);
                                            if (!sheetInfo.SampleFormulasR1C1.Contains(cellR1C1) && sheetInfo.SampleFormulasR1C1.Count < 5)
                                            {
                                                sheetInfo.SampleFormulasR1C1.Add(cellR1C1);
                                            }
                                        }
                                    }

                                    if (TryGetExcelErrorText(cellVal, out var sampleErr))
                                    {
                                        colErrors.Add(new CellFormulaError
                                        {
                                            RowOffset = r + 1,
                                            Cell = WorkbookScanAnalyzer.ColIndexToLetter(startCol - 1 + c) + (startRow + r),
                                            Error = sampleErr
                                        });
                                    }
                                }

                                var colLetter = WorkbookScanAnalyzer.ColIndexToLetter(startCol - 1 + c);
                                sheetInfo.Columns.Add(new ColumnScanInfo
                                {
                                    Index = c,
                                    Letter = colLetter,
                                    Header = headerText,
                                    InferredType = hasFormulas ? "formula" : WorkbookScanAnalyzer.InferColumnType(samples),
                                    HasFormulas = hasFormulas,
                                    SampleValues = sampleStrings,
                                    SampleFormulasR1C1 = r1c1Samples,
                                    SampleFormulasA1 = a1Samples,
                                    FormulaErrors = colErrors
                                });
                            }

                            // Full UsedRange scan in chunks (up to maxErrorScanRows x maxErrorScanCols) for real formula/error counts & cross-sheet refs
                            var scanRows = Math.Min(rowCount, maxErrorScanRows);
                            var scanCols = Math.Min(colCount, maxErrorScanCols);
                            var seenCrossRefs = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                            foreach (var rName in WorkbookScanAnalyzer.ExtractCrossSheetRefs(sampleFormulasForRefs))
                            {
                                if (!string.Equals(rName, sheet.Name, StringComparison.OrdinalIgnoreCase))
                                {
                                    seenCrossRefs.Add(rName);
                                }
                            }

                            var formulaSampleForRefs = new List<string?>();
                            var seenFormulasForRefs = new HashSet<string>(StringComparer.Ordinal);

                            for (var rBase = 1; rBase <= scanRows; rBase += chunkRowSize)
                            {
                                ct.ThrowIfCancellationRequested();
                                var rEnd = Math.Min(scanRows, rBase + chunkRowSize - 1);
                                Excel.Range? chunkRange = null;
                                try
                                {
                                    chunkRange = sheet.Range[used.Cells[rBase, 1], used.Cells[rEnd, scanCols]];
                                    var chunkVals = ToObjectMatrix(SafeGetRangeProperty(() => chunkRange.Value2));
                                    var chunkForms = ToStringMatrix(SafeGetRangeProperty(() => chunkRange.Formula));

                                    for (var rOff = 0; rOff < chunkVals.Count; rOff++)
                                    {
                                        var rowVals = chunkVals[rOff];
                                        var rowForms = rOff < chunkForms.Count ? chunkForms[rOff] : null;
                                        var absRow = startRow + (rBase - 1) + rOff;

                                        for (var cOff = 0; cOff < rowVals.Count; cOff++)
                                        {
                                            var absCol = startCol + cOff;
                                            var valObj = rowVals[cOff];
                                            var formStr = rowForms != null && cOff < rowForms.Count ? rowForms[cOff] : string.Empty;

                                            if (!string.IsNullOrEmpty(formStr) && formStr.StartsWith("=", StringComparison.Ordinal))
                                            {
                                                sheetInfo.FormulaCount++;
                                                totalFormulas++;
                                                if (formStr.IndexOf('!') >= 0 && seenFormulasForRefs.Count < 200 && seenFormulasForRefs.Add(formStr))
                                                {
                                                    formulaSampleForRefs.Add(formStr);
                                                }
                                            }

                                            if (TryGetExcelErrorText(valObj, out var errText))
                                            {
                                                sheetInfo.ErrorCount++;
                                                totalErrors++;
                                                if (sheetInfo.Errors.Count < maxDetailedErrors)
                                                {
                                                    sheetInfo.Errors.Add(new CellFormulaError
                                                    {
                                                        RowOffset = rBase + rOff,
                                                        Cell = WorkbookScanAnalyzer.ColIndexToLetter(absCol - 1) + absRow,
                                                        Error = errText
                                                    });
                                                }
                                            }
                                        }
                                    }
                                }
                                finally
                                {
                                    ReleaseComSafe(chunkRange);
                                }
                            }

                            if (sheetInfo.ErrorCount > maxDetailedErrors)
                            {
                                sheetInfo.Errors.Add(new CellFormulaError
                                {
                                    RowOffset = 0,
                                    Cell = "Cảnh báo",
                                    Error = $"Phát hiện tổng cộng {sheetInfo.ErrorCount} lỗi công thức trên sheet '{sheet.Name}' (chỉ lưu {maxDetailedErrors} lỗi chi tiết đầu tiên)."
                                });
                            }

                            foreach (var rName in WorkbookScanAnalyzer.ExtractCrossSheetRefs(formulaSampleForRefs))
                            {
                                if (!string.Equals(rName, sheet.Name, StringComparison.OrdinalIgnoreCase))
                                {
                                    seenCrossRefs.Add(rName);
                                }
                            }

                            sheetInfo.CrossSheetRefs = seenCrossRefs.ToList();
                            if (sheetInfo.CrossSheetRefs.Count > 0)
                            {
                                result.DependencyGraph[sheet.Name] = sheetInfo.CrossSheetRefs;
                            }
                        }

                        result.Sheets.Add(sheetInfo);
                    }
                    finally
                    {
                        ReleaseFillCom(sampleRange);
                        ReleaseFillCom(used);
                        ReleaseFillCom(sheet);
                    }
                }
            }
            finally
            {
                ReleaseFillCom(worksheets);
            }

            result.Summary = new WorkbookScanSummary
            {
                TotalSheets = result.Sheets.Count,
                TotalFormulas = totalFormulas,
                TotalErrors = totalErrors
            };
            result.Digest = WorkbookScanAnalyzer.GenerateWorkbookDigest(result);
            return result;
        }, ct);

        public Task<HostActionResult> InspectRangeAsync(string? targetAddress, string? sheetName, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            return InspectWorkbookRange(EnsureWorkbookOpen(),
                new ExcelInspectRequest { TargetAddress = targetAddress, SheetName = sheetName,
                    RowCount = 500, ColCount = 120, CompactFormulas = false }, ct, useSelection: true);
        }, ct);

        public Task<IReadOnlyList<OpenExcelWorkbook>> ListOpenWorkbooksAsync(CancellationToken ct) =>
            _sta.InvokeAsync<IReadOnlyList<OpenExcelWorkbook>>(() =>
        {
            var active = _app.ActiveWorkbook;
            var activeId = active == null ? null : AgentWorkbookKey(active);
            var result = new List<OpenExcelWorkbook>();
            foreach (Excel.Workbook book in _app.Workbooks)
            {
                ct.ThrowIfCancellationRequested();
                if (book.IsAddin) continue;
                var id = AgentWorkbookKey(book);
                result.Add(new OpenExcelWorkbook { Id = id, Name = book.Name, Folder = book.Path, IsActive = id == activeId });
            }
            return result;
        }, ct);

        public Task<HostActionResult> ReadOpenWorkbookAsync(string id, ExcelInspectRequest request, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
        {
            foreach (Excel.Workbook book in _app.Workbooks)
            {
                ct.ThrowIfCancellationRequested();
                if (book.IsAddin || AgentWorkbookKey(book) != id) continue;
                if (string.IsNullOrWhiteSpace(request.SheetName))
                {
                    var names = new List<string>();
                    foreach (Excel.Worksheet sheet in book.Worksheets) names.Add(sheet.Name);
                    return OkExcel("read_open_excel_workbook", $"Các sheet trong {book.Name}.",
                        new { workbookId = id, workbookName = book.Name, sheets = names });
                }
                return InspectWorkbookRange(book, request, ct);
            }
            return new HostActionResult { Host = "excel", Action = "read_open_excel_workbook",
                Error = "Workbook không còn mở trong phiên Excel này. Hãy liệt kê lại workbook." };
        }, ct);

        public Task<HostActionResult> InspectRangeWithOptionsAsync(ExcelInspectRequest request, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => InspectWorkbookRange(EnsureWorkbookOpen(), request, ct), ct);

        private HostActionResult InspectWorkbookRange(Excel.Workbook wb, ExcelInspectRequest request, CancellationToken ct, bool useSelection = false)
        {
            request ??= new ExcelInspectRequest();

            var parsedSheet = request.SheetName;
            var parsedAddr = request.TargetAddress?.Trim();
            if (!string.IsNullOrWhiteSpace(parsedAddr) && parsedAddr!.Contains("!"))
            {
                var bang = parsedAddr.IndexOf('!');
                parsedSheet = parsedAddr.Substring(0, bang).Trim('\'');
                parsedAddr = parsedAddr.Substring(bang + 1);
            }

            Excel.Worksheet? sheet = null;
            Excel.Range? sourceRange = null;
            Excel.Range? windowRange = null;
            try
            {
                sheet = ResolveWorksheet(wb, parsedSheet);
                var selection = ReadSelection(wb);
                sourceRange = !string.IsNullOrWhiteSpace(parsedAddr)
                    ? sheet.Range[parsedAddr]
                    : useSelection && selection != null && selection.Areas == 1 &&
                      string.Equals(selection.SheetName, sheet.Name, StringComparison.OrdinalIgnoreCase)
                        ? sheet.Range[selection.Address]
                        : sheet.UsedRange;

                var totalRows = sourceRange.Rows.Count;
                var totalCols = sourceRange.Columns.Count;
                var sourceAddress = sourceRange.Address[false, false];

                var startRow = Math.Max(1, request.StartRow);
                var rowCount = Math.Max(1, Math.Min(request.RowCount <= 0 ? 100 : request.RowCount, 500));
                var startCol = Math.Max(1, request.StartCol);
                var colCount = Math.Max(1, Math.Min(request.ColCount <= 0 ? 40 : request.ColCount, 120));

                if (startRow > totalRows || startCol > totalCols)
                {
                    return new HostActionResult
                    {
                        Success = true,
                        Host = "excel",
                        Action = "inspect_range",
                        Message = $"Vị trí phân trang (startRow={startRow}, startCol={startCol}) vượt ngoài vùng {sheet.Name}!{sourceAddress} ({totalRows}x{totalCols}).",
                        Details = new
                        {
                            sheetName = sheet.Name,
                            address = sourceAddress,
                            totalRows,
                            totalColumns = totalCols,
                            startRow,
                            startCol,
                            returnedRows = 0,
                            returnedColumns = 0,
                            hasMore = false,
                            hasFormulas = false,
                            fingerprint = string.Empty,
                            selection,
                            mergedCells = Array.Empty<string>(),
                            mergedAreas = Array.Empty<string>(),
                            values = new List<List<string>>(),
                            formulas = (object?)null,
                            formulasR1C1 = (object?)null
                        }
                    };
                }

                var endRow = Math.Min(totalRows, startRow + rowCount - 1);
                var endCol = Math.Min(totalCols, startCol + colCount - 1);
                var returnedRows = endRow - startRow + 1;
                var returnedColumns = endCol - startCol + 1;
                var hasMore = (endRow < totalRows) || (endCol < totalCols);

                windowRange = sheet.Range[sourceRange.Cells[startRow, startCol], sourceRange.Cells[endRow, endCol]];
                var windowAddress = windowRange.Address[false, false];

                var vals = ToStringMatrix(SafeGetRangeProperty(() => windowRange.Value2));
                var formulas = ToStringMatrix(SafeGetRangeProperty(() => windowRange.Formula));
                var r1c1 = ToStringMatrix(SafeGetRangeProperty(() => windowRange.FormulaR1C1));
                var hasAnyFormula = HasAnyFormula(formulas);
                var fp = ExcelWriteFingerprint(wb, sheet, windowRange, ct);
                var merged = ReadMergedAreasInWindow(windowRange, returnedRows, returnedColumns, ct);

                var details = new Dictionary<string, object?>
                {
                    ["sheetName"] = sheet.Name,
                    ["address"] = windowAddress,
                    ["sourceAddress"] = sourceAddress,
                    ["totalRows"] = totalRows,
                    ["totalColumns"] = totalCols,
                    ["startRow"] = startRow,
                    ["startCol"] = startCol,
                    ["returnedRows"] = returnedRows,
                    ["returnedColumns"] = returnedColumns,
                    ["rowCount"] = returnedRows,
                    ["columnCount"] = returnedColumns,
                    ["hasMore"] = hasMore,
                    ["hasFormulas"] = hasAnyFormula,
                    ["fingerprint"] = fp,
                    ["selection"] = selection,
                    ["mergedCells"] = merged,
                    ["mergedAreas"] = merged,
                    ["values"] = vals
                };

                var formulaSummaryHint = string.Empty;
                if (!hasAnyFormula)
                {
                    details["formulas"] = null;
                    details["formulasR1C1"] = null;
                }
                else if (request.CompactFormulas)
                {
                    var baseRow = windowRange.Row;
                    var baseCol = windowRange.Column;
                    var sparseFormulas = new List<object>();
                    for (var r = 0; r < formulas.Count; r++)
                    {
                        for (var c = 0; c < formulas[r].Count; c++)
                        {
                            var f = formulas[r][c];
                            if (!string.IsNullOrEmpty(f) && f.StartsWith("=", StringComparison.Ordinal))
                            {
                                var cellAddr = WorkbookScanAnalyzer.ColIndexToLetter(baseCol - 1 + c) + (baseRow + r);
                                var r1c1Val = r < r1c1.Count && c < r1c1[r].Count ? r1c1[r][c] : string.Empty;
                                sparseFormulas.Add(new { cell = cellAddr, formula = f, r1c1 = r1c1Val });
                            }
                        }
                    }

                    details["sparseFormulas"] = sparseFormulas;
                    details["formulas"] = null;
                    details["formulasR1C1"] = null;
                    formulaSummaryHint = $" Dùng 'sparseFormulas' ({sparseFormulas.Count} ô) để xem các ô công thức, hoặc truyền compactFormulas: false để lấy đầy đủ ma trận.";
                }
                else
                {
                    details["formulas"] = formulas;
                    details["formulasR1C1"] = r1c1;
                }

                if (request.IncludeMetadata)
                {
                    details["numberFormats"] = ReadNumberFormatsMatrix(windowRange, returnedRows, returnedColumns, ct);
                    details["comments"] = ReadSheetComments(sheet, ct);
                    details["dataValidations"] = ReadDataValidationsInWindow(windowRange, ct);
                    details["shapes"] = ReadExcelShapesSafe(sheet, ct);
                }

                return new HostActionResult
                {
                    Success = true,
                    Host = "excel",
                    Action = "inspect_range",
                    Message = $"Đã đọc cửa sổ {sheet.Name}!{windowAddress} ({returnedRows}x{returnedColumns} / tổng {totalRows}x{totalCols}, hasMore={hasMore}).{formulaSummaryHint}",
                    Details = details
                };
            }
            finally
            {
                ReleaseFillCom(windowRange);
                ReleaseFillCom(sourceRange);
                ReleaseFillCom(sheet);
            }
        }

        public Task<HostActionResult> UpdateRangeAsync(List<List<string>> values, string? expectedFingerprint,
            bool preserveFormulas, string? targetAddress, string? sheetName, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => UpdateRangeCore(values, expectedFingerprint, preserveFormulas, targetAddress, sheetName, ct), ct);

        private HostActionResult UpdateRangeCore(List<List<string>> values, string? expectedFingerprint,
            bool preserveFormulas, string? targetAddress, string? sheetName, CancellationToken ct, ExcelQuickEditKind? literalKind = null)
        {
            const string action = "updateExcelRange";
            if (!ExcelReadyForWrite()) return FailExcel(action, ExcelBusyMessage);
            if (!IsExpectedExcelTargetActive())
                return new HostActionResult { Host = "excel", Action = action, ErrorType = "AgentTargetBlocked", Error = ExcelWriteScope.TargetChanged };
            if (values == null || values.Count == 0 || values[0] == null || values[0].Count == 0 ||
                values.Any(row => row == null || row.Count != values[0].Count))
                return FailExcel(action, "Ma trận Excel phải có dữ liệu và các hàng phải cùng số cột.");
            var wb = EnsureWorkbookOpen();
            if (wb.ReadOnly) return FailExcel(action, "Sổ Excel chỉ đọc. Hãy mở một bản có quyền ghi.");
            if (string.IsNullOrWhiteSpace(targetAddress))
                targetAddress = ExcelWriteScope.Current?.Target.Address;

            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            Excel.Range? writeRange = null;
            try
            {
                (sheet, range) = ResolveTargetRange(wb, targetAddress, sheetName);
                var rows = values.Count;
                var cols = values[0].Count;
                if (range.Areas.Count != 1 || rows > range.Rows.Count || cols > range.Columns.Count)
                    return FailExcel(action, "Ma trận vượt vùng Excel được chỉ định. Hãy nêu một vùng liền nhau bao đủ dữ liệu.");
                if (!string.IsNullOrWhiteSpace(expectedFingerprint) &&
                    !string.Equals(expectedFingerprint, ExcelWriteFingerprint(wb, sheet, range, ct), StringComparison.Ordinal))
                    return FailExcel(action, "Workbook, sheet hoặc dữ liệu vùng Excel đã thay đổi sau khi đọc.");

                writeRange = range.Resize[rows, cols];
                var protectedCells = ReadTableFormulaMask(writeRange, rows, cols);
                var excluded = preserveFormulas ? (bool[,])protectedCells.Clone() : new bool[rows, cols];
                var hidden = 0;
                var firstRow = writeRange.Row;
                var firstColumn = writeRange.Column;
                var checkHidden = ExcelWriteScope.Current?.IncludeHidden != true;
                var hiddenRows = new bool[rows];
                var hiddenColumns = new bool[cols];
                if (checkHidden)
                {
                    for (var r = 0; r < rows; r++)
                    {
                        ct.ThrowIfCancellationRequested();
                        Excel.Range row = sheet.Rows[firstRow + r];
                        try { hiddenRows[r] = true.Equals((object?)row.Hidden); }
                        finally { ReleaseFillCom(row); }
                    }
                    for (var c = 0; c < cols; c++)
                    {
                        Excel.Range col = sheet.Columns[firstColumn + c];
                        try { hiddenColumns[c] = true.Equals((object?)col.Hidden); }
                        finally { ReleaseFillCom(col); }
                    }
                }

                var sheetProtected = sheet.ProtectContents;
                var allUnlocked = !sheetProtected || false.Equals((object?)writeRange.Locked);
                if (!allUnlocked)
                    return FailExcel(action, "Chưa ghi Excel. Vùng đích chứa ô bị khóa trên sheet đang bảo vệ.");
                var noMerge = false.Equals((object?)writeRange.MergeCells);
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < cols; c++)
                    {
                        if (excluded[r, c]) continue;
                        if (hiddenRows[r] || hiddenColumns[c])
                        {
                            excluded[r, c] = true;
                            hidden++;
                            continue;
                        }
                        if (noMerge) continue;
                        ct.ThrowIfCancellationRequested();
                        Excel.Range cell = writeRange.Cells[r + 1, c + 1];
                        try
                        {
                            if (true.Equals((object?)cell.MergeCells))
                                return FailExcel(action, $"Chưa ghi Excel. Ô {cell.Address[false, false]} nằm trong vùng gộp.");
                        }
                        finally { ReleaseFillComIfNotSame(cell, range, writeRange); }
                    }

                var blocks = ExcelArrayWritePlan.Build(excluded);
                if (blocks.Count == 0) return OkExcel(action, "Không có ô cần ghi. Các ô công thức hoặc ô ẩn được giữ nguyên.");
                var oldValues = ToObjectMatrix((object?)writeRange.Value2);
                var oldFormulas = ToStringMatrix(writeRange.Formula);
                var oldFormats = ReadNumberFormatsMatrix(writeRange, rows, cols, ct);
                var arr = new object[rows, cols];
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < cols; c++)
                        arr[r, c] = literalKind switch
                        {
                            ExcelQuickEditKind.Number => double.Parse(values[r][c], System.Globalization.CultureInfo.InvariantCulture),
                            ExcelQuickEditKind.Text => "'" + values[r][c],
                            _ => SafeCellValue(values[r][c], allowFormula: false)
                        };
                for (var r = 0; r < rows; r++)
                    for (var c = 0; c < cols; c++)
                    {
                        if (excluded[r, c]) continue;
                        ct.ThrowIfCancellationRequested();
                        Excel.Range cell = writeRange.Cells[r + 1, c + 1];
                        try
                        {
                            var invalid = CheckExcelListValidation(cell,
                                literalKind == ExcelQuickEditKind.Text ? values[r][c] : arr[r, c]);
                            if (invalid != null) return FailExcel(action, $"Ô {cell.Address[false, false]}: {invalid}. Chưa ghi Excel.");
                            if (IsExcelTableTotalCell(cell)) return FailExcel(action, "Dòng tổng của Excel Table không phải vùng nhập dữ liệu.");
                        }
                        finally { ReleaseFillComIfNotSame(cell, range, writeRange); }
                    }

                var attempted = new List<ExcelWriteBlock>();
                string? undo = null;
                try
                {
                    WithExcelPerformanceGuard(() =>
                    {
                        foreach (var block in blocks)
                        {
                            ct.ThrowIfCancellationRequested();
                            attempted.Add(block);
                            WriteExcelBlock(writeRange, block, arr, useFormula: false);
                        }
                        ct.ThrowIfCancellationRequested();
                        var readValues = ToObjectMatrix((object?)writeRange.Value2);
                        var readFormulas = ToStringMatrix(writeRange.Formula);
                        var readMask = ReadTableFormulaMask(writeRange, rows, cols);
                        for (var r = 0; r < rows; r++)
                            for (var c = 0; c < cols; c++)
                                if (excluded[r, c] ? protectedCells[r, c] != readMask[r, c] ||
                                    (protectedCells[r, c] ? oldFormulas[r][c] != readFormulas[r][c] :
                                        !Equals(oldValues[r][c], readValues[r][c])) :
                                    readMask[r, c] || !ExcelArrayWritePlan.MatchesValue(arr[r, c], readValues[r][c]))
                                    throw new InvalidOperationException("Dữ liệu hoặc công thức Excel đọc lại không khớp.");

                        var snapshot = JsonSerializer.Serialize(new
                        {
                            type = "writeRange", sheetName = sheet.Name, address = writeRange.Address[false, false],
                            oldValues, oldFormulas, oldNumberFormats = oldFormats, blocks
                        });
                        // The write owns these RCWs. Record the fingerprint without reacquiring or releasing them.
                        var record = new ExcelUndoRecord { WorkbookKey = AgentWorkbookKey(wb), Snapshot = snapshot };
                        if (literalKind.HasValue) record.TargetIdentity = ExcelWriteScope.Current?.Target;
                        record.Ranges.Add((sheet.Name, DescribeExcelUndoRange(wb, sheet, writeRange, false, CancellationToken.None)));
                        undo = RegisterExcelUndo(record);
                    }, (long)rows * cols >= LargeExcelWriteCells);
                }
                catch (Exception ex) when (ex is COMException || ex is OperationCanceledException ||
                    ex is InvalidOperationException || ex is ArgumentException || ex is AggregateException)
                {
                    var rollbackOk = attempted.Count == 0;
                    if (!rollbackOk)
                        try
                        {
                            WithExcelPerformanceGuard(() => rollbackOk = RollbackExcelBlocks(writeRange, attempted,
                                oldValues, oldFormulas, oldFormats, protectedCells));
                        }
                        catch (Exception rollbackError) when (rollbackError is COMException || rollbackError is InvalidOperationException ||
                            rollbackError is ArgumentException || rollbackError is AggregateException)
                        { rollbackOk = false; }

                    return new HostActionResult
                    {
                        Host = "excel", Action = action, PartialWrite = !rollbackOk, Cancelled = ex is OperationCanceledException,
                        Error = (rollbackOk ? "Excel đã giữ hoặc khôi phục dữ liệu trước khi ghi. " :
                            "Excel chưa khôi phục được đầy đủ vùng ghi. Hãy kiểm tra sổ tính. ") + ex.Message
                    };
                }

                var message = $"Đã ghi và đối chiếu {blocks.Sum(block => block.Rows * block.Columns)} ô." +
                    (hidden > 0 ? $" Đã bỏ qua {hidden} ô ở dòng hoặc cột ẩn." : "") + CsvWriteNotice(wb);
                return new HostActionResult { Success = true, Host = "excel", Action = action, Message = message,
                    WriteCheck = new AppliedWriteCheck { Verified = true, Summary = message },
                    Details = new { sheetName = sheet.Name, address = writeRange.Address[false, false], snapshot = undo } };
            }
            catch (ExcelTargetChangedException)
            {
                return new HostActionResult { Host = "excel", Action = action, ErrorType = "AgentTargetBlocked", Error = ExcelWriteScope.TargetChanged };
            }
            finally
            {
                ReleaseFillComIfNotSame(writeRange, range);
                ReleaseFillCom(range);
                ReleaseFillCom(sheet);
            }
        }

        private string ExcelWriteFingerprint(Excel.Workbook workbook, Excel.Worksheet sheet, Excel.Range range, CancellationToken ct) =>
            WorkbookScanAnalyzer.ComputeWriteFingerprint(AgentWorkbookKey(workbook), ExcelSheetIdentity(sheet), sheet.Name,
                range.Address[false, false], ExcelRangeFingerprint(sheet, range, ct));

        private static bool RollbackExcelBlocks(Excel.Range range, List<ExcelWriteBlock> attempted, List<List<object?>> oldValues,
            List<List<string>> oldFormulas, List<List<string>> oldFormats, bool[,] formulaMask)
        {
            var restored = true;
            for (var i = attempted.Count - 1; i >= 0; i--)
            {
                var block = attempted[i];
                for (var r = block.Row; r < block.Row + block.Rows; r++)
                    for (var c = block.Column; c < block.Column + block.Columns; c++)
                    {
                        Excel.Range? cell = null;
                        try
                        {
                            cell = range.Cells[r + 1, c + 1];
                            var currentFormula = true.Equals((object?)cell.HasFormula);
                            if (!Equals(cell.NumberFormat, oldFormats[r][c])) cell.NumberFormat = oldFormats[r][c];
                            if (formulaMask[r, c])
                            {
                                if (!currentFormula || !Equals(cell.Formula, oldFormulas[r][c])) cell.Formula = oldFormulas[r][c];
                                restored &= true.Equals((object?)cell.HasFormula) && Equals(cell.Formula, oldFormulas[r][c]);
                            }
                            else
                            {
                                if (currentFormula || !Equals(cell.Value2, oldValues[r][c]))
                                {
                                    if (oldValues[r][c] == null) cell.ClearContents();
                                    else cell.Value2 = FillWireValue(oldValues[r][c], oldFormats[r][c]);
                                }
                                restored &= !true.Equals((object?)cell.HasFormula) && Equals(cell.Value2, oldValues[r][c]);
                            }
                        }
                        catch (Exception ex) when (ex is COMException || ex is ArgumentException || ex is InvalidOperationException)
                        { restored = false; }
                        finally { ReleaseFillComIfNotSame(cell, range); }
                    }
            }
            return restored;
        }

        public Task<HostActionResult> PreflightFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (actions == null || actions.Count == 0)
            {
                return new HostActionResult { Success = false, Host = "excel", Error = "Danh sách công thức trống." };
            }

            var wb = EnsureWorkbookOpen();
            var errors = new List<string>();
            foreach (var act in actions)
            {
                ResolveWorksheet(wb, act.SheetName);
                if (act.Type == "writeFormulaPlan" || act.Type == "insertExcelColumn")
                {
                    var check = ActionSchemaValidator.ValidateSafeFormula(act.FormulasR1C1);
                    if (!check.IsValid) errors.Add(check.Error ?? "Công thức không hợp lệ.");
                }
            }

            return new HostActionResult
            {
                Success = errors.Count == 0,
                Host = "excel",
                Action = "preflight",
                Error = errors.Count > 0 ? string.Join("; ", errors) : null,
                Message = errors.Count == 0 ? "Tất cả công thức đạt kiểm tra an toàn Office 2019." : null
            };
        }, ct);

        public Task<HostActionResult> ApplyFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (actions == null || actions.Count == 0)
            {
                return new HostActionResult { Success = false, Host = "excel", Error = "Danh sách hành động công thức trống." };
            }

            var wb = EnsureWorkbookOpen();
            if (actions.Count == 1 && (actions[0].PreviewOnly || actions[0].ExpectedFingerprint != null))
            {
                var step = actions[0];
                if (step.ExpectedDocumentKey != AgentWorkbookKey(wb))
                    return new HostActionResult { Host = "excel", ErrorType = "AgentTargetBlocked", Error = "Sổ Excel đã thay đổi." };
                var (previewSheet, previewRange) = ResolveTargetRange(wb, step.TargetAddress, step.SheetName!);
                try
                {
                    var rows = previewRange.Rows.Count;
                    var cols = previewRange.Columns.Count;
                    if (previewRange.Areas.Count != 1 || (long)rows * cols > 10000)
                        return new HostActionResult { Host = "excel", ErrorType = "AgentTargetBlocked",
                            Error = "Chỉ xem trước công thức cho một vùng liền nhau, tối đa 10.000 ô." };
                    var fingerprint = ExcelRangeFingerprint(previewSheet, previewRange, ct);
                    if (step.ExpectedFingerprint != null && fingerprint != step.ExpectedFingerprint)
                        return new HostActionResult { Host = "excel", ErrorType = "AgentTargetBlocked",
                            Error = "Vùng công thức đã thay đổi sau khi xem trước. Hãy tạo lại bản xem trước." };
                    if (step.PreviewOnly)
                    {
                        var count = rows * cols;
                        if (step.OverwriteMode != "all")
                        {
                            count = 0;
                            for (var r = 1; r <= rows; r++)
                                for (var c = 1; c <= cols; c++)
                                {
                                    var cell = (Excel.Range)previewRange.Cells[r, c];
                                    try { if (ShouldWriteFormula(cell, step.OverwriteMode)) count++; }
                                    finally { ReleaseComIfNotSame(cell, previewRange); }
                                }
                        }
                        var summary = $"{wb.Name} · {previewSheet.Name}!{previewRange.Address[false, false]}\n" +
                            $"Dự kiến ghi {count} ô: {step.FormulasR1C1}\nKết quả công thức chưa được tính.";
                        return OkExcel("previewFormulaPlan", summary, new AgentEditPreview { Fingerprint = fingerprint, Summary = summary });
                    }
                }
                finally
                {
                    ReleaseComSafe(previewRange);
                    ReleaseComSafe(previewSheet);
                }
            }

            var warnings = new List<string>();
            var snapshots = new List<object>();
            var checkedFormulaRanges = new List<string>();
            var unreadFormulaRanges = new List<string>();

            WithExcelPerformanceGuard(() =>
            {
                foreach (var act in actions)
                {
                    var sheet = ResolveWorksheet(wb, act.SheetName);
                    if (act.Type == "writeFormulaPlan")
                    {
                        var check = ActionSchemaValidator.ValidateSafeFormula(act.FormulasR1C1);
                        if (!check.IsValid) throw new InvalidOperationException(check.Error);

                        var (_, target) = ResolveTargetRange(wb, act.TargetAddress, sheet.Name);
                        var oldValues = ToObjectMatrix((object?)target.Value2);
                        var oldFormulas = ToStringMatrix(target.Formula);
                        snapshots.Add(new { type = "writeFormulaPlan", sheetName = sheet.Name, address = target.Address[false, false], oldValues, oldFormulas });

                        var formulaStr = check.Formula!;
                        var isR1C1 = Regex.IsMatch(formulaStr, @"R(?:-?\d+|\[[-+]?\d+\])?C(?:-?\d+|\[[-+]?\d+\])?", RegexOptions.IgnoreCase);
                        var overwriteMode = act.OverwriteMode ?? "all";

                        if (overwriteMode == "all" && target.Rows.Count * target.Columns.Count == 1)
                        {
                            if (isR1C1) target.FormulaR1C1 = formulaStr;
                            else target.Formula = formulaStr;
                        }
                        else if (overwriteMode == "all")
                        {
                            if (isR1C1)
                            {
                                target.FormulaR1C1 = formulaStr;
                            }
                            else
                            {
                                target.Formula = formulaStr;
                            }
                        }
                        else
                        {
                            for (var r = 1; r <= target.Rows.Count; r++)
                            {
                                for (var c = 1; c <= target.Columns.Count; c++)
                                {
                                    var cell = (Excel.Range)target.Cells[r, c];
                                    try
                                    {
                                        if (!ShouldWriteFormula(cell, overwriteMode)) continue;
                                        if (isR1C1) cell.FormulaR1C1 = formulaStr;
                                        else cell.Formula = formulaStr;
                                    }
                                    finally { ReleaseComIfNotSame(cell, target); }
                                }
                            }
                        }

                        VerifyFormulaRange(wb, target, sheet.Name, warnings, checkedFormulaRanges, unreadFormulaRanges);
                    }
                    else if (act.Type == "insertExcelColumn")
                    {
                        var check = ActionSchemaValidator.ValidateSafeFormula(act.FormulasR1C1);
                        if (!check.IsValid) throw new InvalidOperationException(check.Error);

                        var used = sheet.UsedRange;
                        var insertCol = act.InsertIndex.HasValue
                            ? act.InsertIndex.Value + 1
                            : (!string.IsNullOrWhiteSpace(act.InsertAfterColumn)
                                ? WorkbookScanAnalyzer.LetterToColIndex(act.InsertAfterColumn) + 2
                                : used.Column + used.Columns.Count);

                        ((Excel.Range)sheet.Columns[insertCol]).Insert(Excel.XlInsertShiftDirection.xlShiftToRight);
                        var startRow = used.Row;
                        var endRow = used.Row + used.Rows.Count - 1;
                        ((Excel.Range)sheet.Cells[startRow, insertCol]).Value2 = act.Header ?? "Cột mới";

                        if (endRow > startRow)
                        {
                            var colDataRange = sheet.Range[sheet.Cells[startRow + 1, insertCol], sheet.Cells[endRow, insertCol]];
                            var isR1C1 = Regex.IsMatch(check.Formula!, @"R(?:-?\d+|\[[-+]?\d+\])?C(?:-?\d+|\[[-+]?\d+\])?", RegexOptions.IgnoreCase);
                            if (isR1C1) colDataRange.FormulaR1C1 = check.Formula!;
                            else colDataRange.Formula = check.Formula!;
                            VerifyFormulaRange(wb, colDataRange, sheet.Name, warnings, checkedFormulaRanges, unreadFormulaRanges);
                        }

                        snapshots.Add(new { type = "insertExcelColumn", sheetName = sheet.Name, insertedColumn = insertCol });
                    }
                    else if (act.Type == "setDataValidation")
                    {
                        var (_, target) = ResolveTargetRange(wb, act.TargetAddress, sheet.Name);
                        target.Validation.Delete();
                        target.Validation.Add(
                            Excel.XlDVType.xlValidateList,
                            Excel.XlDVAlertStyle.xlValidAlertStop,
                            Excel.XlFormatConditionOperator.xlBetween,
                            act.Source ?? "Có, Không");
                        target.Validation.IgnoreBlank = true;
                        target.Validation.InCellDropdown = true;
                    }
                }
            }, IsLargeFormulaBatch(wb, actions));

            return new HostActionResult
            {
                Success = true,
                Host = "excel",
                Action = "applyFormulaBatch",
                Warnings = warnings,
                Message = $"Đã thực thi {actions.Count} thao tác công thức/validation trên Excel.",
                Details = new { snapshot = snapshots.Count == 0 ? null :
                    GuardRangeSnapshot(wb, JsonSerializer.Serialize(snapshots), CancellationToken.None) },
                WriteCheck = checkedFormulaRanges.Count == 0 && unreadFormulaRanges.Count == 0 ? null : new AppliedWriteCheck
                {
                    Verified = warnings.Count > 0 ? false : unreadFormulaRanges.Count > 0 ? (bool?)null : true,
                    Summary = warnings.Count > 0 ? "Lỗi công thức sau khi ghi: " + string.Join("; ", warnings) :
                        unreadFormulaRanges.Count > 0 ? "Chưa đọc lại được: " + string.Join(", ", unreadFormulaRanges) :
                        "Đã đọc lại và kiểm tra lỗi công thức tại " + string.Join(", ", checkedFormulaRanges) + ".",
                    Undo = "Dùng nút Hoàn tác thao tác Excel dưới kết quả."
                }
            };
        }, ct);

        public Task<HostActionResult> RestoreSnapshotAsync(string snapshotJson, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var wb = EnsureWorkbookOpen();
            using var doc = JsonDocument.Parse(string.IsNullOrWhiteSpace(snapshotJson) ? "{}" : snapshotJson);
            var root = doc.RootElement;
            if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("guardedDateUndo", out var guarded))
                return RestoreGuardedDates(wb, guarded.GetString(), ct);
            if (root.ValueKind == JsonValueKind.Object && root.TryGetProperty("guardedExcelUndo", out var undo) &&
                undo.ValueKind == JsonValueKind.String)
                return RestoreGuardedExcelUndo(wb, undo.GetString()!, ct);
            return FailExcel("restoreSnapshot", "Bản hoàn tác cũ không có định danh và dấu kiểm tra đích. Chưa ghi vào Excel.");
        }, ct);

        public Task<HostActionResult> StandardFormatExcelAsync(ExcelFormatOptions options, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            options ??= new ExcelFormatOptions();
            var wb = EnsureWorkbookOpen();
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            try
            {
                if (string.IsNullOrWhiteSpace(options.TargetAddress))
                {
                    sheet = ResolveWorksheet(wb, options.SheetName);
                    range = sheet.UsedRange;
                }
                else
                {
                    (sheet, range) = ResolveTargetRange(wb, options.TargetAddress, options.SheetName);
                }

                var targetSheet = sheet;
                var targetRange = range;
                if (options.ConditionalOnly)
                    return ApplyOnlyExcelCondition(wb, sheet, range, options, ct);
                WithExcelPerformanceGuard(() =>
                {
                    if (options.Unmerge == true)
                    {
                        targetRange.UnMerge();
                    }

                    var fontName = !string.IsNullOrWhiteSpace(options.FontName) ? options.FontName : "Times New Roman";
                    var fontSize = options.FontSize > 0 ? options.FontSize : 11;
                    targetRange.Font.Name = fontName;
                    targetRange.Font.Size = fontSize;
                    if (options.Bold.HasValue) targetRange.Font.Bold = options.Bold.Value;
                    if (options.Italic.HasValue) targetRange.Font.Italic = options.Italic.Value;

                    if (!string.IsNullOrWhiteSpace(options.FontColor))
                    {
                        targetRange.Font.Color = ColorTranslator.ToOle(ParseColor(options.FontColor!, Color.Black));
                    }
                    if (!string.IsNullOrWhiteSpace(options.FillColor))
                    {
                        targetRange.Interior.Color = ColorTranslator.ToOle(ParseColor(options.FillColor!, Color.FromArgb(242, 244, 247)));
                    }

                    // Default header polish when formatting the whole table
                    if (string.IsNullOrWhiteSpace(options.TargetAddress) && targetRange.Rows.Count >= 1)
                    {
                        Excel.Range? header = null;
                        try
                        {
                            header = (Excel.Range)targetRange.Rows[1];
                            header.Font.Bold = true;
                            header.Interior.Color = ColorTranslator.ToOle(Color.FromArgb(242, 244, 247));
                        }
                        finally
                        {
                            ReleaseComIfNotSame(header, targetRange);
                        }
                    }

                    if (options.CleanSpaces)
                    {
                        for (var r = 1; r <= targetRange.Rows.Count; r++)
                        {
                            ct.ThrowIfCancellationRequested();
                            for (var c = 1; c <= targetRange.Columns.Count; c++)
                            {
                                Excel.Range? cell = null;
                                try
                                {
                                    cell = (Excel.Range)targetRange.Cells[r, c];
                                    var formula = Convert.ToString(cell.Formula) ?? string.Empty;
                                    if (formula.StartsWith("=", StringComparison.Ordinal)) continue;
                                    if (cell.Value2 is string strVal)
                                    {
                                        var cleaned = Regex.Replace(strVal.Trim(), @"\s{2,}", " ");
                                        if (!string.Equals(cleaned, strVal, StringComparison.Ordinal))
                                        {
                                            cell.Value2 = SafeCellValue(cleaned, allowFormula: false);
                                        }
                                    }
                                }
                                finally
                                {
                                    ReleaseComIfNotSame(cell, targetRange);
                                }
                            }
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(options.NumberFormat))
                    {
                        try
                        {
                            targetRange.NumberFormat = options.NumberFormat!.Trim();
                        }
                        catch (Exception ex)
                        {
                            throw new InvalidOperationException($"Định dạng số (NumberFormat) '{options.NumberFormat}' không hợp lệ: {ex.Message}", ex);
                        }
                    }

                    var hAlignRaw = !string.IsNullOrWhiteSpace(options.HorizontalAlign)
                        ? options.HorizontalAlign
                        : options.Align;
                    if (!string.IsNullOrWhiteSpace(hAlignRaw))
                    {
                        targetRange.HorizontalAlignment = ParseHorizontalAlignment(hAlignRaw!);
                    }

                    if (!string.IsNullOrWhiteSpace(options.VerticalAlign))
                    {
                        targetRange.VerticalAlignment = ParseVerticalAlignment(options.VerticalAlign!);
                    }

                    if (options.WrapText.HasValue)
                    {
                        targetRange.WrapText = options.WrapText.Value;
                    }

                    ApplyRangeBorders(targetRange, options.BorderStyle);

                    if (options.Merge == true)
                    {
                        targetRange.Merge();
                    }

                    if (options.ColumnWidth.HasValue && options.ColumnWidth.Value > 0)
                    {
                        targetRange.ColumnWidth = options.ColumnWidth.Value;
                    }
                    else
                    {
                        targetRange.Columns.AutoFit();
                    }

                    if (options.RowHeight.HasValue && options.RowHeight.Value > 0)
                    {
                        targetRange.RowHeight = options.RowHeight.Value;
                    }
                    else
                    {
                        targetRange.Rows.AutoFit();
                    }

                    if (!string.IsNullOrWhiteSpace(options.ConditionalFormatType))
                    {
                        ApplyConditionalFormatting(targetRange, options);
                    }
                });

                var formattedAddress = range.Address[false, false];
                return new HostActionResult
                {
                    Success = true,
                    Host = "excel",
                    Action = "standardizeFormatting",
                    Message = $"Đã chuẩn hóa định dạng bảng '{sheet.Name}!{formattedAddress}'."
                };
            }
            finally
            {
                ReleaseFillCom(range);
                ReleaseFillCom(sheet);
            }
        }, ct);

        public Task<HostActionResult> CreateTableAsync(List<string> headers, List<List<object?>> rows, string? tableName, string? sheetName, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var wb = EnsureWorkbookOpen();
            var sheet = ResolveWorksheet(wb, sheetName);
            var colCount = Math.Max(headers?.Count ?? 0, rows?.Count > 0 ? rows[0].Count : 0);
            if (colCount <= 0)
            {
                return new HostActionResult { Success = false, Host = "excel", Error = "Bảng cần ít nhất 1 cột tiêu đề." };
            }

            var totalRows = 1 + (rows?.Count ?? 0);
            var anchor = (_app.Selection is Excel.Range sel && string.Equals(sel.Worksheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                ? (Excel.Range)sel.Cells[1, 1]
                : (Excel.Range)sheet.Cells[1, 1];

            var tableRange = anchor.Resize[totalRows, colCount];
            var arr = new object[totalRows, colCount];
            for (var c = 0; c < colCount; c++)
            {
                arr[0, c] = headers != null && c < headers.Count ? headers[c] : $"Cột {c + 1}";
            }
            if (rows != null)
            {
                for (var r = 0; r < rows.Count; r++)
                {
                    for (var c = 0; c < colCount; c++)
                    {
                        var v = c < rows[r].Count ? rows[r][c] : string.Empty;
                        arr[r + 1, c] = v is string s ? SafeCellValue(s, allowFormula: true) : (v ?? string.Empty);
                    }
                }
            }

            var mergeState = SafeGetRangeProperty(() => tableRange.MergeCells);
            if (sheet.ProtectContents || !(mergeState is bool merged) || merged)
                return FailExcel("createTable", "Không thể tạo bảng trên sheet bị bảo vệ hoặc vùng chứa ô gộp.");
            if (!(SafeGetRangeProperty(() => tableRange.HasArray) is bool containsArray) || containsArray)
                return FailExcel("createTable", "Vùng tạo bảng chứa hoặc giao với công thức mảng. Chưa ghi dữ liệu.");
            foreach (Excel.ListObject existing in sheet.ListObjects)
            {
                Excel.Range? overlap = null;
                try
                {
                    overlap = _app.Intersect(tableRange, existing.Range);
                    if (overlap != null) return FailExcel("createTable", "Vùng đích chồng lên một Excel Table hiện có. Chưa ghi dữ liệu.");
                }
                finally { ReleaseComSafe(overlap); ReleaseComSafe(existing); }
            }

            var beforeValues = ToObjectMatrix((object?)tableRange.Value2);
            var beforeFormulas = ToObjectMatrix((object?)tableRange.Formula);
            var formulaMask = ReadTableFormulaMask(tableRange, totalRows, colCount);
            var beforeFormats = ReadNumberFormatsMatrix(tableRange, totalRows, colCount, ct);
            Excel.ListObject? listObj = null;
            try
            {
                WithExcelPerformanceGuard(() =>
                {
                    OfficeWriteSafety.ApplyTableWithRollback(
                        () => tableRange.Value2 = arr,
                        () => listObj = sheet.ListObjects.Add(Excel.XlListObjectSourceType.xlSrcRange,
                            tableRange, Type.Missing, Excel.XlYesNoGuess.xlYes),
                        () =>
                        {
                            // The preflight found no existing table here. Unlist one left by a failed Add.
                            var failedTable = SafeGetRangeProperty(() => anchor.ListObject) as Excel.ListObject;
                            try { failedTable?.Unlist(); }
                            finally
                            {
                                ReleaseComSafe(failedTable);
                                RestoreFailedTableWrite(tableRange, beforeValues, beforeFormulas, formulaMask, beforeFormats);
                            }
                        });

                    try
                    {
                        if (!string.IsNullOrWhiteSpace(tableName)) listObj!.Name = tableName!;
                        listObj!.TableStyle = "TableStyleMedium2";
                        tableRange.Columns.AutoFit();
                    }
                    catch (COMException) { }
                }, arr.Length >= LargeExcelWriteCells);
            }
            catch (AggregateException ex)
            {
                var failure = FailExcel("createTable", "Tạo bảng thất bại và Excel chưa hoàn tất rollback: " + ex.GetBaseException().Message);
                failure.PartialWrite = true;
                return failure;
            }
            catch (COMException ex)
            {
                return FailExcel("createTable", "Không tạo được bảng Excel: " + ex.Message);
            }

            return new HostActionResult
            {
                Success = true,
                Host = "excel",
                Action = "createTable",
                Message = $"Đã tạo Excel Table '{tableName ?? "Table"}' tại {sheet.Name}!{tableRange.Address[false, false]}."
            };
        }, ct);

        public Task<HostActionResult> ManageWorksheetAsync(string actionType, string? sheetName, string? newSheetName, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var wb = EnsureWorkbookOpen();
            if (string.Equals(actionType, "createSheet", StringComparison.OrdinalIgnoreCase))
            {
                var created = (Excel.Worksheet)wb.Worksheets.Add();
                var targetName = !string.IsNullOrWhiteSpace(newSheetName) ? newSheetName! : sheetName;
                if (!string.IsNullOrWhiteSpace(targetName))
                {
                    created.Name = targetName!.Trim();
                }
                return new HostActionResult { Success = true, Host = "excel", Action = "createSheet", Message = $"Đã tạo sheet '{created.Name}'." };
            }

            if (string.Equals(actionType, "renameSheet", StringComparison.OrdinalIgnoreCase))
            {
                var sheet = ResolveWorksheet(wb, sheetName);
                if (string.IsNullOrWhiteSpace(newSheetName))
                {
                    return new HostActionResult { Success = false, Host = "excel", Error = "Thiếu tên sheet mới (newSheetName)." };
                }
                sheet.Name = newSheetName!.Trim();
                return new HostActionResult { Success = true, Host = "excel", Action = "renameSheet", Message = $"Đã đổi tên sheet thành '{sheet.Name}'." };
            }

            return new HostActionResult { Success = false, Host = "excel", Error = $"Không hỗ trợ thao tác sheet: {actionType}" };
        }, ct);

        public Task<HostActionResult> ExecuteExcelStructureAsync(ExcelStructureRequest request, CancellationToken ct = default) =>
            OfficeWriteSafety.IsDestructiveExcelAction(request?.Action)
                ? ExecuteDestructiveExcelWriteAsync(request!, null, ct)
                : _sta.InvokeAsync(() => ExecuteExcelStructure(request!, ct), ct);

        private HostActionResult ExecuteExcelStructure(ExcelStructureRequest request, CancellationToken ct)
        {
            request ??= new ExcelStructureRequest();
            var wb = EnsureWorkbookOpen();
            if (request.ExpectedDocumentKey != null && request.ExpectedDocumentKey != AgentWorkbookKey(wb))
                return FailExcel("edit_excel_structure", "Sổ Excel đã thay đổi. Hãy gửi lại yêu cầu trên sổ đích.");
            var action = (request.Action ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(action))
            {
                return FailExcel("edit_excel_structure", "Thiếu tên thao tác (action).");
            }

            HostActionResult? result = null;
            WithExcelPerformanceGuard(() =>
            {
                switch (action.ToLowerInvariant())
                {
                    case "insertrows":
                    case "deleterows":
                    {
                        var isDelete = action.Equals("deleteRows", StringComparison.OrdinalIgnoreCase);
                        var (sheet, startRow, count) = ResolveRowSpan(wb, request);
                        Excel.Range? rowRange = null;
                        try
                        {
                            rowRange = sheet.Range[sheet.Rows[startRow], sheet.Rows[startRow + count - 1]];
                            if (isDelete)
                            {
                                rowRange.Delete(Excel.XlDeleteShiftDirection.xlShiftUp);
                                result = OkExcel("edit_excel_structure", $"Đã xóa {count} dòng từ dòng {startRow} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startRow, count });
                            }
                            else
                            {
                                rowRange.Insert(Excel.XlInsertShiftDirection.xlShiftDown, Type.Missing);
                                result = OkExcel("edit_excel_structure", $"Đã chèn {count} dòng tại dòng {startRow} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startRow, count });
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(rowRange);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "insertcolumns":
                    case "deletecolumns":
                    {
                        var isDelete = action.Equals("deleteColumns", StringComparison.OrdinalIgnoreCase);
                        var (sheet, startCol, count) = ResolveColSpan(wb, request);
                        Excel.Range? colRange = null;
                        try
                        {
                            colRange = sheet.Range[sheet.Columns[startCol], sheet.Columns[startCol + count - 1]];
                            var startLetter = WorkbookScanAnalyzer.ColIndexToLetter(startCol - 1);
                            if (isDelete)
                            {
                                colRange.Delete(Excel.XlDeleteShiftDirection.xlShiftToLeft);
                                result = OkExcel("edit_excel_structure", $"Đã xóa {count} cột từ cột {startLetter} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startCol, count });
                            }
                            else
                            {
                                colRange.Insert(Excel.XlInsertShiftDirection.xlShiftToRight, Type.Missing);
                                result = OkExcel("edit_excel_structure", $"Đã chèn {count} cột tại cột {startLetter} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startCol, count });
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(colRange);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "hiderows":
                    case "showrows":
                    {
                        var hide = action.Equals("hideRows", StringComparison.OrdinalIgnoreCase);
                        var (sheet, startRow, count) = ResolveRowSpan(wb, request);
                        Excel.Range? rowRange = null;
                        try
                        {
                            rowRange = sheet.Range[sheet.Rows[startRow], sheet.Rows[startRow + count - 1]];
                            rowRange.EntireRow.Hidden = hide;
                            result = OkExcel("edit_excel_structure", $"Đã {(hide ? "ẩn" : "hiện")} {count} dòng từ dòng {startRow} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startRow, count, hidden = hide });
                        }
                        finally
                        {
                            ReleaseComSafe(rowRange);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "hidecolumns":
                    case "showcolumns":
                    {
                        var hide = action.Equals("hideColumns", StringComparison.OrdinalIgnoreCase);
                        var (sheet, startCol, count) = ResolveColSpan(wb, request);
                        Excel.Range? colRange = null;
                        try
                        {
                            colRange = sheet.Range[sheet.Columns[startCol], sheet.Columns[startCol + count - 1]];
                            colRange.EntireColumn.Hidden = hide;
                            var startLetter = WorkbookScanAnalyzer.ColIndexToLetter(startCol - 1);
                            result = OkExcel("edit_excel_structure", $"Đã {(hide ? "ẩn" : "hiện")} {count} cột từ cột {startLetter} trên '{sheet.Name}'.", new { sheetName = sheet.Name, startCol, count, hidden = hide });
                        }
                        finally
                        {
                            ReleaseComSafe(colRange);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "copysheet":
                    {
                        Excel.Worksheet? sourceSheet = null;
                        Excel.Worksheet? copiedSheet = null;
                        try
                        {
                            sourceSheet = ResolveWorksheet(wb, request.SheetName);
                            var srcName = sourceSheet.Name;
                            sourceSheet.Copy(After: sourceSheet);
                            copiedSheet = (Excel.Worksheet)wb.ActiveSheet;
                            if (!string.IsNullOrWhiteSpace(request.NewSheetName))
                            {
                                copiedSheet.Name = request.NewSheetName!.Trim();
                            }
                            result = OkExcel("edit_excel_structure", $"Đã sao chép sheet '{srcName}' thành '{copiedSheet.Name}'.", new { sourceSheet = srcName, newSheetName = copiedSheet.Name });
                        }
                        finally
                        {
                            ReleaseComSafe(copiedSheet);
                            ReleaseComSafe(sourceSheet);
                        }
                        break;
                    }

                    case "deletesheet":
                    {
                        Excel.Sheets? sheets = null;
                        Excel.Worksheet? targetSheet = null;
                        try
                        {
                            sheets = wb.Worksheets;
                            if (sheets.Count <= 1)
                            {
                                result = FailExcel("edit_excel_structure", "Không thể xóa sheet duy nhất còn lại trong Workbook.");
                                break;
                            }

                            targetSheet = ResolveWorksheet(wb, request.SheetName);
                            var deletedName = targetSheet.Name;
                            if (targetSheet.Visible == Excel.XlSheetVisibility.xlSheetVisible && CountVisibleSheets(sheets, targetSheet) <= 1)
                            {
                                result = FailExcel("edit_excel_structure", $"Không thể xóa sheet '{deletedName}' vì đây là sheet hiển thị duy nhất còn lại.");
                                break;
                            }

                            targetSheet.Delete();
                            result = OkExcel("edit_excel_structure", $"Đã xóa sheet '{deletedName}'.", new { deletedSheet = deletedName });
                        }
                        finally
                        {
                            ReleaseComSafe(targetSheet);
                            ReleaseComSafe(sheets);
                        }
                        break;
                    }

                    case "setsheetvisibility":
                    {
                        Excel.Sheets? sheets = null;
                        Excel.Worksheet? targetSheet = null;
                        try
                        {
                            targetSheet = ResolveWorksheet(wb, request.SheetName);
                            var visRaw = (request.Visibility ?? string.Empty).Trim().ToLowerInvariant();
                            var vis = visRaw switch
                            {
                                "visible" => Excel.XlSheetVisibility.xlSheetVisible,
                                "hidden" => Excel.XlSheetVisibility.xlSheetHidden,
                                "veryhidden" or "very_hidden" => Excel.XlSheetVisibility.xlSheetVeryHidden,
                                _ => throw new InvalidOperationException($"Trạng thái hiển thị '{request.Visibility}' không hợp lệ (visible, hidden, veryHidden).")
                            };

                            if (vis != Excel.XlSheetVisibility.xlSheetVisible && targetSheet.Visible == Excel.XlSheetVisibility.xlSheetVisible)
                            {
                                sheets = wb.Worksheets;
                                if (CountVisibleSheets(sheets, targetSheet) <= 1)
                                {
                                    result = FailExcel("edit_excel_structure", $"Không thể ẩn sheet '{targetSheet.Name}' vì Workbook phải có ít nhất 1 sheet hiển thị.");
                                    break;
                                }
                            }

                            targetSheet.Visible = vis;
                            result = OkExcel("edit_excel_structure", $"Đã đặt trạng thái hiển thị sheet '{targetSheet.Name}' thành '{visRaw}'.", new { sheetName = targetSheet.Name, visibility = visRaw });
                        }
                        finally
                        {
                            ReleaseComSafe(targetSheet);
                            ReleaseComSafe(sheets);
                        }
                        break;
                    }

                    case "autofilter":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var enable = request.Enable ?? true;
                            if (!enable)
                            {
                                if (sheet.AutoFilterMode) sheet.AutoFilterMode = false;
                                result = OkExcel("edit_excel_structure", $"Đã tắt AutoFilter trên '{sheet.Name}'.", new { sheetName = sheet.Name, enabled = false });
                            }
                            else
                            {
                                if (sheet.AutoFilterMode) sheet.AutoFilterMode = false;
                                range.AutoFilter(1, Type.Missing, Excel.XlAutoFilterOperator.xlAnd, Type.Missing, true);
                                var afAddr = range.Address[false, false];
                                result = OkExcel("edit_excel_structure", $"Đã bật AutoFilter cho '{sheet.Name}!{afAddr}'.", new { sheetName = sheet.Name, address = afAddr, enabled = true });
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "freezepanes":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Worksheet? prevSheet = null;
                        Excel.Window? win = null;
                        Excel.Range? cell = null;
                        var switchedSheet = false;
                        try
                        {
                            sheet = ResolveWorksheet(wb, request.SheetName);
                            if (sheet.Visible != Excel.XlSheetVisibility.xlSheetVisible)
                            {
                                result = FailExcel("edit_excel_structure", $"Sheet '{sheet.Name}' đang bị ẩn nên không thể đặt Freeze Panes.");
                                break;
                            }

                            prevSheet = wb.ActiveSheet as Excel.Worksheet;
                            if (prevSheet == null || !string.Equals(prevSheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                            {
                                switchedSheet = true;
                                sheet.Activate();
                            }

                            win = _app.ActiveWindow;
                            if (win == null)
                            {
                                result = FailExcel("edit_excel_structure", "Không tìm thấy cửa sổ Excel đang hoạt động để đặt Freeze Panes.");
                                break;
                            }

                            var enable = request.Enable ?? true;
                            if (!enable)
                            {
                                win.FreezePanes = false;
                                win.SplitRow = 0;
                                win.SplitColumn = 0;
                                result = OkExcel("edit_excel_structure", $"Đã bỏ Freeze Panes trên '{sheet.Name}'.", new { sheetName = sheet.Name, enabled = false });
                                break;
                            }

                            win.FreezePanes = false;
                            int splitRow;
                            int splitCol;
                            if (request.FreezeRow.HasValue || request.FreezeCol.HasValue)
                            {
                                splitRow = Math.Max(0, request.FreezeRow ?? 0);
                                splitCol = Math.Max(0, request.FreezeCol ?? 0);
                            }
                            else if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (_, cell) = ResolveTargetRange(wb, request.TargetAddress, sheet.Name);
                                splitRow = Math.Max(0, cell.Row - 1);
                                splitCol = Math.Max(0, cell.Column - 1);
                            }
                            else
                            {
                                splitRow = 1;
                                splitCol = 0;
                            }

                            win.SplitRow = splitRow;
                            win.SplitColumn = splitCol;
                            win.FreezePanes = splitRow > 0 || splitCol > 0;
                            result = OkExcel("edit_excel_structure", $"Đã cố định {splitRow} dòng, {splitCol} cột trên '{sheet.Name}'.", new { sheetName = sheet.Name, freezeRow = splitRow, freezeCol = splitCol, enabled = win.FreezePanes });
                        }
                        finally
                        {
                            if (switchedSheet && prevSheet != null)
                            {
                                try { prevSheet.Activate(); } catch { }
                            }
                            ReleaseComSafe(cell);
                            ReleaseComSafe(win);
                            ReleaseComIfNotSame(prevSheet, sheet);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "sortrange":
                    {
                        if (request.SortKeys == null || request.SortKeys.Count == 0)
                        {
                            result = FailExcel("edit_excel_structure", "Thao tác sortRange cần ít nhất 1 khóa trong sortKeys.");
                            break;
                        }

                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        Excel.Sort? sort = null;
                        Excel.SortFields? sortFields = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var hasHeaders = request.HasHeaders ?? true;
                            var dataStartRow = hasHeaders ? range.Row + 1 : range.Row;
                            var dataEndRow = range.Row + range.Rows.Count - 1;
                            if (dataEndRow < dataStartRow)
                            {
                                result = FailExcel("edit_excel_structure", "Vùng dữ liệu không đủ dòng để sắp xếp.");
                                break;
                            }

                            var addr = range.Address[false, false];
                            var oldValues = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
                            var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => range.Formula));
                            var oldNumberFormats = ReadNumberFormatsMatrix(range, range.Rows.Count, range.Columns.Count, ct);

                            sort = sheet.Sort;
                            sortFields = sort.SortFields;
                            sortFields.Clear();

                            foreach (var sk in request.SortKeys)
                            {
                                ct.ThrowIfCancellationRequested();
                                var colIdx = ResolveColumnIndexInRange(sheet, range, sk.Column, hasHeaders);
                                Excel.Range? keyRange = null;
                                try
                                {
                                    keyRange = sheet.Range[sheet.Cells[dataStartRow, colIdx], sheet.Cells[dataEndRow, colIdx]];
                                    sortFields.Add(
                                        Key: keyRange,
                                        SortOn: Excel.XlSortOn.xlSortOnValues,
                                        Order: sk.Descending ? Excel.XlSortOrder.xlDescending : Excel.XlSortOrder.xlAscending,
                                        DataOption: Excel.XlSortDataOption.xlSortNormal);
                                }
                                finally
                                {
                                    ReleaseComSafe(keyRange);
                                }
                            }

                            sort.SetRange(range);
                            sort.Header = hasHeaders ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo;
                            sort.MatchCase = false;
                            sort.Orientation = Excel.XlSortOrientation.xlSortColumns;
                            sort.Apply();

                            var snapshotJson = JsonSerializer.Serialize(new
                            {
                                type = "sortRange",
                                sheetName = sheet.Name,
                                address = addr,
                                oldValues,
                                oldFormulas,
                                oldNumberFormats
                            });
                            result = OkExcel("edit_excel_structure", $"Đã sắp xếp vùng '{sheet.Name}!{addr}' theo {request.SortKeys.Count} khóa.", new { sheetName = sheet.Name, address = addr, hasHeaders, snapshot = snapshotJson });
                        }
                        finally
                        {
                            ReleaseComSafe(sortFields);
                            ReleaseComSafe(sort);
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "removeduplicates":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var hasHeaders = request.HasHeaders ?? true;
                            var relCols = new List<int>();
                            if (request.DuplicateColumns != null && request.DuplicateColumns.Count > 0)
                            {
                                foreach (var colSpec in request.DuplicateColumns)
                                {
                                    var absCol = ResolveColumnIndexInRange(sheet, range, colSpec, hasHeaders);
                                    var relCol = absCol - range.Column + 1;
                                    if (relCol < 1 || relCol > range.Columns.Count)
                                    {
                                        throw new ArgumentException($"Cột '{colSpec}' nằm ngoài phạm vi vùng '{sheet.Name}!{range.Address[false, false]}'.");
                                    }
                                    if (!relCols.Contains(relCol)) relCols.Add(relCol);
                                }
                            }
                            else
                            {
                                for (var c = 1; c <= range.Columns.Count; c++) relCols.Add(c);
                            }

                            var beforeCount = CountNonEmptyRows(range);
                            object colsArg = relCols.ToArray();
                            range.RemoveDuplicates(colsArg, hasHeaders ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo);
                            var afterCount = CountNonEmptyRows(range);
                            var removed = Math.Max(0, beforeCount - afterCount);
                            var addr = range.Address[false, false];
                            result = OkExcel("edit_excel_structure", $"Đã xử lý xóa trùng lặp trên '{sheet.Name}!{addr}' (đã loại bỏ {removed} dòng trùng).", new { sheetName = sheet.Name, address = addr, removedRows = removed });
                        }
                        finally
                        {
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "findreplace":
                    {
                        if (string.IsNullOrEmpty(request.FindText))
                        {
                            result = FailExcel("edit_excel_structure", "Thiếu chuỗi cần tìm (findText) cho findReplace.");
                            break;
                        }

                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var addr = range.Address[false, false];
                            var oldValues = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
                            var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => range.Formula));
                            var oldNumberFormats = ReadNumberFormatsMatrix(range, range.Rows.Count, range.Columns.Count, ct);

                            var findText = request.FindText!;
                            var replaceText = request.ReplaceText ?? string.Empty;
                            var matchCase = request.MatchCase ?? false;
                            var matchEntire = request.MatchEntireCell ?? false;
                            var lookAt = matchEntire ? Excel.XlLookAt.xlWhole : Excel.XlLookAt.xlPart;

                            var estimatedMatches = CountTextMatchesInRange(range, findText, matchCase, matchEntire);
                            var replaced = range.Replace(
                                What: findText,
                                Replacement: replaceText,
                                LookAt: lookAt,
                                SearchOrder: Excel.XlSearchOrder.xlByRows,
                                MatchCase: matchCase,
                                MatchByte: false,
                                SearchFormat: false,
                                ReplaceFormat: false);

                            var snapshotJson = JsonSerializer.Serialize(new
                            {
                                type = "findReplace",
                                sheetName = sheet.Name,
                                address = addr,
                                oldValues,
                                oldFormulas,
                                oldNumberFormats
                            });
                            result = OkExcel(
                                "edit_excel_structure",
                                replaced
                                    ? $"Đã tìm và thay thế '{findText}' -> '{replaceText}' tại '{sheet.Name}!{addr}' ({estimatedMatches} ô khớp)."
                                    : $"Không tìm thấy '{findText}' trong '{sheet.Name}!{addr}'.",
                                new { sheetName = sheet.Name, address = addr, replaced, matchedCells = estimatedMatches, snapshot = snapshotJson });
                        }
                        finally
                        {
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "convertvietnameseencoding":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var encoding = string.IsNullOrWhiteSpace(request.Encoding) ? "auto" : request.Encoding!.Trim();
                            var addr = range.Address[false, false];
                            var rowCount = range.Rows.Count;
                            var colCount = range.Columns.Count;

                            var rawValues = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
                            var oldValues = rawValues;
                            var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => range.Formula));
                            var oldNumberFormats = ReadNumberFormatsMatrix(range, rowCount, colCount, ct);

                            var newMatrix = new object[rowCount, colCount];
                            var convertedCount = 0;
                            for (var r = 0; r < rowCount; r++)
                            {
                                ct.ThrowIfCancellationRequested();
                                for (var c = 0; c < colCount; c++)
                                {
                                    var oldFormula = r < oldFormulas.Count && c < oldFormulas[r].Count ? oldFormulas[r][c] : string.Empty;
                                    if (!string.IsNullOrEmpty(oldFormula) && oldFormula.StartsWith("=", StringComparison.Ordinal))
                                    {
                                        newMatrix[r, c] = oldFormula;
                                        continue;
                                    }

                                    var valObj = r < rawValues.Count && c < rawValues[r].Count ? rawValues[r][c] : null;
                                    if (valObj is string strVal && !string.IsNullOrEmpty(strVal))
                                    {
                                        var converted = VietnameseEncodingConverter.ConvertToUnicode(strVal, encoding);
                                        if (!string.Equals(converted, strVal, StringComparison.Ordinal))
                                        {
                                            convertedCount++;
                                        }
                                        newMatrix[r, c] = converted.TrimStart().StartsWith("=", StringComparison.Ordinal)
                                            ? "'" + converted
                                            : converted;
                                    }
                                    else
                                    {
                                        newMatrix[r, c] = valObj ?? string.Empty;
                                    }
                                }
                            }

                            if (convertedCount > 0)
                            {
                                WriteMatrixToRange(range, newMatrix, rowCount, colCount);
                            }

                            var snapshotJson = JsonSerializer.Serialize(new
                            {
                                type = "convertVietnameseEncoding",
                                sheetName = sheet.Name,
                                address = addr,
                                oldValues,
                                oldFormulas,
                                oldNumberFormats
                            });

                            result = OkExcel(
                                "edit_excel_structure",
                                $"Đã chuyển mã tiếng Việt sang Unicode cho {convertedCount} ô tại '{sheet.Name}!{addr}' (bảng mã: {encoding}).",
                                new { sheetName = sheet.Name, address = addr, encoding, convertedCount, snapshot = snapshotJson });
                        }
                        finally
                        {
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "normalizedates":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = sheet.UsedRange;
                            }

                            var targetDateFormat = string.IsNullOrWhiteSpace(request.TargetDateFormat)
                                ? "dd/mm/yyyy"
                                : request.TargetDateFormat!.Trim();
                            var addr = range.Address[false, false];
                            var dateOffset = wb.Date1904 ? 1462d : 0d;
                            var rowCount = range.Rows.Count;
                            var colCount = range.Columns.Count;

                            if (request.ExpectedTargetKey != null && request.ExpectedTargetKey != sheet.CodeName ||
                                (request.PreviewOnly || request.ExpectedFingerprint != null) &&
                                (range.Areas.Count != 1 || (long)rowCount * colCount > 10000))
                            {
                                result = FailExcel("edit_excel_structure", "Đích không còn khớp hoặc vượt giới hạn xem trước 10.000 ô liền nhau.");
                                break;
                            }

                            var rawValues = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
                            var oldValues = rawValues;
                            var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => range.Formula));
                            var oldNumberFormats = ReadNumberFormatsMatrix(range, rowCount, colCount, ct);

                            var fingerprint = AgentSelection.Fingerprint(JsonSerializer.Serialize(new
                            {
                                code = sheet.CodeName, addr, values = rawValues, formulas = oldFormulas, formats = oldNumberFormats
                            }));
                            if (request.ExpectedFingerprint != null && request.ExpectedFingerprint != fingerprint)
                            {
                                result = FailExcel("edit_excel_structure", "Dữ liệu hoặc định dạng đã đổi sau khi xem trước. Hãy tạo lại bản xem trước.");
                                break;
                            }
                            var newMatrix = new object[rowCount, colCount];
                            var convertedCells = new List<(int Row, int Col)>();
                            var ambiguousCount = 0;
                            var convertedCount = 0;

                            for (var r = 0; r < rowCount; r++)
                            {
                                ct.ThrowIfCancellationRequested();
                                for (var c = 0; c < colCount; c++)
                                {
                                    var oldFormula = r < oldFormulas.Count && c < oldFormulas[r].Count ? oldFormulas[r][c] : string.Empty;
                                    if (!string.IsNullOrEmpty(oldFormula) && oldFormula.StartsWith("=", StringComparison.Ordinal))
                                    {
                                        newMatrix[r, c] = oldFormula;
                                        continue;
                                    }

                                    var valObj = r < rawValues.Count && c < rawValues[r].Count ? rawValues[r][c] : null;
                                    if (valObj is string ambiguous && VietnameseEncodingConverter.IsAmbiguousNumericDate(ambiguous))
                                    {
                                        ambiguousCount++;
                                        continue;
                                    }
                                    if (valObj is string strVal && VietnameseEncodingConverter.TryParseVietnameseDate(strVal, out var parsedDate))
                                    {
                                        newMatrix[r, c] = parsedDate.ToOADate() - dateOffset;
                                        convertedCells.Add((r + 1, c + 1));
                                        convertedCount++;
                                    }
                                    else if (valObj is DateTime dtVal)
                                    {
                                        newMatrix[r, c] = dtVal.ToOADate() - dateOffset;
                                        convertedCells.Add((r + 1, c + 1));
                                        convertedCount++;
                                    }
                                    else if (valObj is double oaVal && oaVal >= 1 && oaVal < 2958466)
                                    {
                                        newMatrix[r, c] = oaVal;
                                        var oldFmt = r < oldNumberFormats.Count && c < oldNumberFormats[r].Count
                                            ? oldNumberFormats[r][c]
                                            : string.Empty;
                                        if (IsDateNumberFormat(oldFmt) && !string.Equals(oldFmt, targetDateFormat, StringComparison.Ordinal))
                                        {
                                            convertedCells.Add((r + 1, c + 1));
                                            convertedCount++;
                                        }
                                    }
                                    else
                                    {
                                        newMatrix[r, c] = valObj ?? string.Empty;
                                    }
                                }
                            }

                            if (request.PreviewOnly)
                            {
                                var samples = convertedCells.Take(5).Select(cell =>
                                    $"{rawValues[cell.Row - 1][cell.Col - 1]} → {DateTime.FromOADate(Convert.ToDouble(newMatrix[cell.Row - 1, cell.Col - 1]) + dateOffset):yyyy-MM-dd}");
                                var summary = $"{wb.Name} · {sheet.Name}!{addr}\nDự kiến thay đổi {convertedCount} ô. Định dạng: {targetDateFormat}." +
                                    "\n" + string.Join("\n", samples);
                                if (ambiguousCount > 0) summary += $"\nBỏ qua {ambiguousCount} ô có ngày mơ hồ.";
                                result = OkExcel("previewNormalizeDates", summary, new AgentEditPreview { Fingerprint = fingerprint, Summary = summary });
                                break;
                            }

                            foreach (var (r1, c1) in convertedCells)
                            {
                                Excel.Range? cell = null;
                                try
                                {
                                    cell = (Excel.Range)range.Cells[r1, c1];
                                    if (!(rawValues[r1 - 1][c1 - 1] is double))
                                        cell.Value2 = newMatrix[r1 - 1, c1 - 1];
                                    cell.NumberFormat = targetDateFormat;
                                }
                                finally
                                {
                                    ReleaseComIfNotSame(cell, range);
                                }
                            }

                            var snapshotJson = JsonSerializer.Serialize(new
                            {
                                type = "normalizeDates",
                                sheetName = sheet.Name,
                                address = addr,
                                oldValues,
                                oldFormulas,
                                oldNumberFormats
                            });

                            if (request.ExpectedFingerprint != null && convertedCount > 0)
                            {
                                var id = Guid.NewGuid().ToString("N");
                                _dateUndoRecords.Add(id, new DateUndoRecord
                                {
                                    WorkbookKey = AgentWorkbookKey(wb),
                                    SheetName = sheet.Name,
                                    SheetKey = sheet.CodeName,
                                    Address = addr,
                                    AppliedFingerprint = ExcelRangeFingerprint(sheet, range, CancellationToken.None),
                                    Cells = convertedCells.Select(cell => new DateUndoCell
                                    {
                                        Row = cell.Row, Column = cell.Col,
                                        Value = rawValues[cell.Row - 1][cell.Col - 1],
                                        Format = oldNumberFormats[cell.Row - 1][cell.Col - 1]
                                    }).ToList()
                                });
                                _dateUndoOrder.Enqueue(id);
                                if (_dateUndoOrder.Count > 128) _dateUndoRecords.Remove(_dateUndoOrder.Dequeue());
                                snapshotJson = JsonSerializer.Serialize(new { guardedDateUndo = id });
                            }

                            result = OkExcel(
                                "edit_excel_structure",
                                $"Đã chuẩn hóa {convertedCount} ô ngày tháng sang định dạng '{targetDateFormat}' tại '{sheet.Name}!{addr}'.",
                                new { sheetName = sheet.Name, address = addr, targetDateFormat, convertedCount, snapshot = convertedCount > 0 ? snapshotJson : null });
                            if (ambiguousCount > 0)
                                result.Warnings = new List<string> { $"Bỏ qua {ambiguousCount} ô có ngày mơ hồ. Hãy xác nhận cách đọc ngày/tháng." };
                            if (request.ExpectedFingerprint != null)
                            {
                                var actualValues = ToObjectMatrix((object?)range.Value2);
                                var actualFormats = ReadNumberFormatsMatrix(range, rowCount, colCount, ct);
                                var mismatch = convertedCells.FirstOrDefault(cell =>
                                    !Equals(actualValues[cell.Row - 1][cell.Col - 1], newMatrix[cell.Row - 1, cell.Col - 1]) ||
                                    actualFormats[cell.Row - 1][cell.Col - 1] != targetDateFormat);
                                result.WriteCheck = new AppliedWriteCheck
                                {
                                    Verified = mismatch.Row == 0 && ambiguousCount == 0,
                                    Summary = mismatch.Row != 0
                                        ? $"Ô dòng {mismatch.Row}, cột {mismatch.Col} trong {sheet.Name}!{addr} chưa khớp bản xem trước."
                                        : result.Message + (ambiguousCount > 0 ? $" Bỏ qua {ambiguousCount} ô có ngày mơ hồ." : " Đã đọc lại vùng đích."),
                                    Undo = convertedCount > 0 ? "Dùng nút Hoàn tác thao tác Excel dưới kết quả." : null
                                };
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "splitcolumn":
                    {
                        Excel.Worksheet? sheet = null;
                        Excel.Range? range = null;
                        Excel.Range? intersected = null;
                        Excel.Range? insertColsRange = null;
                        Excel.Range? destRange = null;
                        Excel.Range? destC1 = null;
                        Excel.Range? destC2 = null;
                        try
                        {
                            if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                            {
                                (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                            }
                            else
                            {
                                sheet = ResolveWorksheet(wb, request.SheetName);
                                range = _app.Selection is Excel.Range sel && string.Equals(sel.Worksheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase)
                                    ? sel
                                    : sheet.UsedRange;
                            }

                            if (range.Rows.Count >= sheet.Rows.Count)
                            {
                                Excel.Range? used = null;
                                try
                                {
                                    used = sheet.UsedRange;
                                    intersected = _app.Intersect(range, used);
                                    if (intersected != null)
                                    {
                                        ReleaseComSafe(range);
                                        range = intersected;
                                        intersected = null;
                                    }
                                }
                                finally
                                {
                                    ReleaseComSafe(used);
                                }
                            }

                            if (range.Columns.Count > 1)
                            {
                                result = FailExcel("edit_excel_structure", "Thao tác splitColumn chỉ áp dụng cho 1 cột nguồn (ví dụ: A1:A20).");
                                break;
                            }

                            var rawDelim = string.IsNullOrEmpty(request.Delimiter) ? "," : request.Delimiter!;
                            var delimiter = string.Equals(rawDelim, "\\t", StringComparison.OrdinalIgnoreCase) ? "\t" : rawDelim;
                            var hasHeaders = request.HasHeaders ?? true;

                            var srcAddr = range.Address[false, false];
                            var rowCount = range.Rows.Count;
                            var startRow = range.Row;
                            var srcCol = range.Column;

                            var rawValues = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
                            var oldValues = rawValues.Select(row => row.Select(FormatCellValueToString).ToList()).ToList();
                            var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => range.Formula));
                            var oldNumberFormats = ReadNumberFormatsMatrix(range, rowCount, 1, ct);

                            var splitRows = new string[rowCount][];
                            var maxParts = 1;
                            for (var r = 0; r < rowCount; r++)
                            {
                                ct.ThrowIfCancellationRequested();
                                var valStr = r < oldValues.Count && oldValues[r].Count > 0 ? oldValues[r][0] : string.Empty;
                                var fStr = r < oldFormulas.Count && oldFormulas[r].Count > 0 ? oldFormulas[r][0] : string.Empty;

                                if ((hasHeaders && r == 0) || (!string.IsNullOrEmpty(fStr) && fStr.StartsWith("=", StringComparison.Ordinal)))
                                {
                                    splitRows[r] = new[] { valStr };
                                    continue;
                                }

                                var parts = valStr.Split(new[] { delimiter }, StringSplitOptions.None);
                                splitRows[r] = parts;
                                if (parts.Length > maxParts)
                                {
                                    maxParts = parts.Length;
                                }
                            }

                            if (maxParts <= 1)
                            {
                                result = OkExcel(
                                    "edit_excel_structure",
                                    $"Không có giá trị nào cần tách theo '{rawDelim}' trong '{sheet.Name}!{srcAddr}'.",
                                    new { sheetName = sheet.Name, sourceAddress = srcAddr, address = srcAddr, splitColumns = 1, rowCount });
                                break;
                            }

                            var extraCols = maxParts - 1;
                            insertColsRange = sheet.Range[sheet.Columns[srcCol + 1], sheet.Columns[srcCol + extraCols]];
                            insertColsRange.Insert(Excel.XlInsertShiftDirection.xlShiftToRight, Type.Missing);

                            var matrix = new object[rowCount, maxParts];
                            for (var r = 0; r < rowCount; r++)
                            {
                                var fStr = r < oldFormulas.Count && oldFormulas[r].Count > 0 ? oldFormulas[r][0] : string.Empty;
                                if (hasHeaders && r == 0)
                                {
                                    var baseHeader = oldValues.Count > 0 && oldValues[0].Count > 0 ? oldValues[0][0] : string.Empty;
                                    matrix[0, 0] = baseHeader;
                                    for (var p = 1; p < maxParts; p++)
                                    {
                                        matrix[0, p] = string.IsNullOrWhiteSpace(baseHeader) ? $"Cột tách {p + 1}" : $"{baseHeader}_{p + 1}";
                                    }
                                    continue;
                                }

                                if (!string.IsNullOrEmpty(fStr) && fStr.StartsWith("=", StringComparison.Ordinal))
                                {
                                    matrix[r, 0] = fStr;
                                    for (var p = 1; p < maxParts; p++)
                                    {
                                        matrix[r, p] = string.Empty;
                                    }
                                    continue;
                                }

                                var parts = splitRows[r];
                                for (var p = 0; p < maxParts; p++)
                                {
                                    matrix[r, p] = p < parts.Length
                                        ? SafeCellValue(parts[p].Trim(), allowFormula: false)
                                        : string.Empty;
                                }
                            }

                            destC1 = (Excel.Range)sheet.Cells[startRow, srcCol];
                            destC2 = (Excel.Range)sheet.Cells[startRow + rowCount - 1, srcCol + maxParts - 1];
                            destRange = sheet.Range[destC1, destC2];
                            WriteMatrixToRange(destRange, matrix, rowCount, maxParts);
                            var destAddr = destRange.Address[false, false];

                            var snapshotJson = JsonSerializer.Serialize(new
                            {
                                type = "splitColumn",
                                sheetName = sheet.Name,
                                address = srcAddr,
                                insertedStartCol = srcCol + 1,
                                insertedCount = extraCols,
                                oldValues = rawValues,
                                oldFormulas,
                                oldNumberFormats
                            });

                            result = OkExcel(
                                "edit_excel_structure",
                                $"Đã tách cột '{sheet.Name}!{srcAddr}' thành {maxParts} cột tại '{sheet.Name}!{destAddr}'.",
                                new { sheetName = sheet.Name, sourceAddress = srcAddr, address = destAddr, splitColumns = maxParts, rowCount, snapshot = snapshotJson });
                        }
                        finally
                        {
                            ReleaseComSafe(destRange);
                            ReleaseComSafe(destC2);
                            ReleaseComSafe(destC1);
                            ReleaseComSafe(insertColsRange);
                            ReleaseComSafe(intersected);
                            ReleaseComSafe(range);
                            ReleaseComSafe(sheet);
                        }
                        break;
                    }

                    case "consolidatedata":
                    {
                        var hasSheets = request.SourceSheets != null && request.SourceSheets.Count > 0;
                        var hasFiles = request.SourceFiles != null && request.SourceFiles.Count > 0;
                        if (!hasSheets && !hasFiles)
                        {
                            result = FailExcel("edit_excel_structure", "Action 'consolidateData' cần ít nhất 'sourceSheets' hoặc 'sourceFiles'.");
                            break;
                        }

                        var sources = new List<(string Label, List<List<ExcelConsolidationCell>> Rows)>();
                        if (hasSheets)
                        {
                            foreach (var rawSheet in request.SourceSheets!)
                            {
                                ct.ThrowIfCancellationRequested();
                                if (string.IsNullOrWhiteSpace(rawSheet)) continue;
                                Excel.Worksheet? srcSheet = null;
                                Excel.Range? srcUsed = null;
                                try
                                {
                                    srcSheet = ResolveWorksheet(wb, rawSheet);
                                    srcUsed = srcSheet.UsedRange;
                                    var sourceValues = ToObjectMatrix((object?)srcUsed.Value2);
                                    var sourceFormats = ReadNumberFormatsMatrix(srcUsed, srcUsed.Rows.Count, srcUsed.Columns.Count, ct);
                                    var rows = sourceValues.Select((row, r) => row.Select((value, c) => new ExcelConsolidationCell
                                    {
                                        Value = value is int && TryGetExcelErrorText(value, out var error) ? error : value,
                                        IsSourceText = value is string,
                                        NumberFormat = value is double && IsDateNumberFormat(sourceFormats[r][c]) ? sourceFormats[r][c] : null
                                    }).ToList()).ToList();
                                    sources.Add((srcSheet.Name, rows));
                                }
                                finally
                                {
                                    ReleaseComSafe(srcUsed);
                                    ReleaseComSafe(srcSheet);
                                }
                            }
                        }

                        if (hasFiles)
                        {
                            var wbDir = GetWorkbookDir(wb);
                            foreach (var rawFile in request.SourceFiles!)
                            {
                                ct.ThrowIfCancellationRequested();
                                if (string.IsNullOrWhiteSpace(rawFile)) continue;
                                var pathCheck = WordPathGuard.ValidateSafeInputPath(
                                    rawFile,
                                    wbDir,
                                    Environment.CurrentDirectory,
                                    ".xlsx", ".xlsm", ".csv", ".txt");
                                if (!pathCheck.IsValid)
                                {
                                    result = FailExcel("edit_excel_structure", pathCheck.Error ?? $"Đường dẫn file nguồn không hợp lệ: '{rawFile}'.");
                                    break;
                                }

                                var ext = Path.GetExtension(pathCheck.FullPath);
                                List<List<string>> fileRows;
                                if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                                    string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
                                {
                                    fileRows = VietnameseEncodingConverter.ReadSpreadsheetRowsFromXlsx(ReadFileBytesShared(pathCheck.FullPath));
                                }
                                else
                                {
                                    var content = ReadFileTextShared(pathCheck.FullPath);
                                    fileRows = VietnameseEncodingConverter.ParseDelimitedRows(content, request.Delimiter);
                                }
                                sources.Add((Path.GetFileName(pathCheck.FullPath), fileRows.Select(row =>
                                    row.Select(value => new ExcelConsolidationCell { Value = value }).ToList()).ToList()));
                            }

                            if (result != null) break;
                        }

                        var hasHeaders = request.HasHeaders ?? true;
                        List<(bool IsHeader, string SourceLabel, List<ExcelConsolidationCell> Cells)> combined;
                        try
                        {
                            combined = ExcelConsolidationCheck.AlignRows(sources, hasHeaders, cell => FormatCellValueToString(cell.Value),
                                title => new ExcelConsolidationCell { Value = title, IsSourceText = true }, new ExcelConsolidationCell());
                        }
                        catch (InvalidOperationException ex)
                        {
                            result = FailExcel("edit_excel_structure", ex.Message);
                            break;
                        }

                        var maxDataCols = combined.Count == 0 ? 0 : combined.Max(entry => entry.Cells.Count);
                        if (combined.Count == 0 || maxDataCols == 0)
                        {
                            result = FailExcel("edit_excel_structure", "Không có dữ liệu hợp lệ để gộp từ các nguồn đã chọn.");
                            break;
                        }

                        var totalRows = combined.Count;
                        var totalCols = maxDataCols + (request.IncludeSourceColumn ? 1 : 0);
                        var arr = new object[totalRows, totalCols];
                        for (var r = 0; r < totalRows; r++)
                        {
                            var entry = combined[r];
                            for (var c = 0; c < maxDataCols; c++)
                            {
                                var cell = c < entry.Cells.Count ? entry.Cells[c] : null;
                                var input = cell?.Value;
                                if (input is string raw)
                                {
                                    arr[r, c] = entry.IsHeader || cell!.IsSourceText
                                        ? "'" + raw
                                        : double.TryParse(raw, System.Globalization.NumberStyles.Float,
                                            System.Globalization.CultureInfo.InvariantCulture, out var number) &&
                                          !double.IsNaN(number) && !double.IsInfinity(number) &&
                                          !(raw.Length > 1 && raw[0] == '0' && char.IsDigit(raw[1]))
                                            ? (object)number
                                            : SafeCellValue(raw, allowFormula: false);
                                }
                                else
                                {
                                    arr[r, c] = input!;
                                }
                            }

                            if (request.IncludeSourceColumn)
                            {
                                arr[r, totalCols - 1] = entry.IsHeader ? "Nguồn" : entry.SourceLabel;
                            }
                        }

                        Excel.Worksheet? destSheet = null;
                        Excel.Range? anchorCell = null;
                        Excel.Range? writeRange = null;
                        Excel.Range? writeC1 = null;
                        Excel.Range? writeC2 = null;
                        try
                        {
                            var createdNewSheet = false;
                            if (string.IsNullOrWhiteSpace(request.DestinationSheet))
                            {
                                destSheet = (Excel.Worksheet)wb.ActiveSheet;
                            }
                            else
                            {
                                (destSheet, createdNewSheet) = ResolveOrCreateWorksheet(wb, request.DestinationSheet!);
                            }

                            var destCellAddr = string.IsNullOrWhiteSpace(request.DestinationCell) ? "A1" : request.DestinationCell!.Trim();
                            anchorCell = destSheet.Range[destCellAddr];
                            writeC1 = (Excel.Range)anchorCell.Cells[1, 1];
                            writeC2 = (Excel.Range)destSheet.Cells[anchorCell.Row + totalRows - 1, anchorCell.Column + totalCols - 1];
                            writeRange = destSheet.Range[writeC1, writeC2];

                            var writeAddr = writeRange.Address[false, false];
                            string? snapshotJson = null;
                            if (!createdNewSheet)
                            {
                                var oldValues = ToObjectMatrix(SafeGetRangeProperty(() => writeRange.Value2));
                                var oldFormulas = ToStringMatrix(SafeGetRangeProperty(() => writeRange.Formula));
                                var oldNumberFormats = ReadNumberFormatsMatrix(writeRange, totalRows, totalCols, ct);
                                snapshotJson = JsonSerializer.Serialize(new
                                {
                                    type = "writeRange",
                                    sheetName = destSheet.Name,
                                    address = writeAddr,
                                    oldValues,
                                    oldFormulas,
                                    oldNumberFormats
                                });
                            }

                            WriteMatrixToRange(writeRange, arr, totalRows, totalCols);
                            for (var r = 0; r < totalRows; r++)
                            {
                                for (var c = 0; c < combined[r].Cells.Count; c++)
                                {
                                    var dateFormat = combined[r].Cells[c].NumberFormat;
                                    if (string.IsNullOrEmpty(dateFormat)) continue;
                                    var dateCell = (Excel.Range)writeRange.Cells[r + 1, c + 1];
                                    try { dateCell.NumberFormat = dateFormat; }
                                    finally { ReleaseComIfNotSame(dateCell, writeRange); }
                                }
                            }
                            result = OkExcel(
                                "edit_excel_structure",
                                $"Đã gộp dữ liệu từ {sources.Count} nguồn ({totalRows} dòng x {totalCols} cột) vào '{destSheet.Name}!{writeAddr}'.",
                                new
                                {
                                    sheetName = destSheet.Name,
                                    destinationSheet = destSheet.Name,
                                    address = writeAddr,
                                    rowCount = totalRows,
                                    columnCount = totalCols,
                                    sourceCount = sources.Count,
                                    snapshot = snapshotJson
                                });
                            var writeCheck = new AppliedWriteCheck
                            {
                                Undo = snapshotJson == null ? "Lần ghi này tạo sheet mới và không có bản sao hoàn tác tự động." : "Dùng nút Hoàn tác thao tác Excel dưới kết quả.",
                                Summary = $"Đã ghi vào {destSheet.Name}!{writeAddr}. Chưa đọc lại được vùng đích."
                            };
                            result.WriteCheck = writeCheck;
                            try
                            {
                                if (ReferenceEquals(_app.ActiveWorkbook, wb))
                                {
                                    var mismatch = ExcelConsolidationCheck.FindMismatch(arr, ToObjectMatrix((object?)writeRange.Value2));
                                    if (mismatch == null && combined.Any(row => row.Cells.Any(cell => cell.NumberFormat != null)))
                                    {
                                        var formats = ReadNumberFormatsMatrix(writeRange, totalRows, totalCols, ct);
                                        for (var r = 0; r < totalRows && mismatch == null; r++)
                                            for (var c = 0; c < combined[r].Cells.Count && mismatch == null; c++)
                                                if (combined[r].Cells[c].NumberFormat is string format && formats[r][c] != format)
                                                    mismatch = $"Định dạng ngày chưa khớp tại dòng {r + 1}, cột {c + 1}.";
                                    }
                                    writeCheck.Verified = mismatch == null;
                                    writeCheck.Summary = mismatch == null
                                        ? $"Đã kiểm tra {destSheet.Name}!{writeAddr}: {totalRows - (hasHeaders ? 1 : 0)} dòng dữ liệu, nội dung và tổng các cột số khớp nguồn."
                                        : $"Đã ghi vào {destSheet.Name}!{writeAddr}. {mismatch}";
                                }
                                else
                                {
                                    writeCheck.Summary += " Sổ làm việc đang hoạt động đã thay đổi.";
                                }
                            }
                            catch (COMException) { }
                        }
                        finally
                        {
                            ReleaseComSafe(writeRange);
                            ReleaseComSafe(writeC2);
                            ReleaseComSafe(writeC1);
                            ReleaseComSafe(anchorCell);
                            ReleaseComSafe(destSheet);
                        }
                        break;
                    }

                    default:
                        result = FailExcel("edit_excel_structure", $"Không hỗ trợ action cấu trúc Excel: '{action}'.");
                        break;
                }
            });

            var completed = result ?? FailExcel("edit_excel_structure", "Không thể thực hiện thao tác cấu trúc Excel.");
            if (!OfficeWriteSafety.IsDestructiveExcelAction(action))
                BindStructureSnapshot(wb, completed, CancellationToken.None);
            return completed;
        }

        public Task<HostActionResult> InsertExcelChartAsync(ExcelChartRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            request ??= new ExcelChartRequest();
            var wb = EnsureWorkbookOpen();
            if (!TryParseExcelChartType(request.ChartType, out var xlChartType, out var isCombo))
            {
                return FailExcel("insert_excel_chart", $"Loại biểu đồ '{request.ChartType}' không hợp lệ.");
            }

            if (string.IsNullOrWhiteSpace(request.SourceRange) && (request.Series == null || request.Series.Count == 0))
            {
                return FailExcel("insert_excel_chart", "Biểu đồ cần 'sourceRange' hoặc danh sách 'series'.");
            }

            Excel.Worksheet? sheet = null;
            Excel.Range? anchorCell = null;
            Excel.Range? sourceRange = null;
            Excel.Shape? chartShape = null;
            Excel.ChartObjects? chartObjects = null;
            Excel.ChartObject? chartObj = null;
            Excel.Chart? chart = null;
            Excel.SeriesCollection? seriesCollection = null;
            Excel.Shapes? shapes = null;

            try
            {
                sheet = ResolveWorksheet(wb, request.SheetName);
                var widthPts = CmToPoints(request.WidthCm > 0 ? request.WidthCm : 14.0);
                var heightPts = CmToPoints(request.HeightCm > 0 ? request.HeightCm : 8.5);
                double leftPts;
                double topPts;

                if (!string.IsNullOrWhiteSpace(request.TargetCell))
                {
                    (_, anchorCell) = ResolveTargetRange(wb, request.TargetCell, sheet.Name);
                    leftPts = Convert.ToDouble(anchorCell.Left);
                    topPts = Convert.ToDouble(anchorCell.Top);
                }
                else
                {
                    leftPts = request.LeftCm.HasValue ? CmToPoints(request.LeftCm.Value) : 20.0;
                    topPts = request.TopCm.HasValue ? CmToPoints(request.TopCm.Value) : 20.0;
                }

                HostActionResult? actionResult = null;
                WithExcelPerformanceGuard(() =>
                {
                    shapes = sheet.Shapes;
                    try
                    {
                        chartShape = shapes.AddChart2(-1, xlChartType, (float)leftPts, (float)topPts, (float)widthPts, (float)heightPts, Type.Missing);
                        chart = chartShape.Chart;
                    }
                    catch
                    {
                        chartObjects = (Excel.ChartObjects)sheet.ChartObjects(Type.Missing);
                        chartObj = chartObjects.Add(leftPts, topPts, widthPts, heightPts);
                        chart = chartObj.Chart;
                        chart.ChartType = xlChartType;
                    }

                    if (!string.IsNullOrWhiteSpace(request.SourceRange))
                    {
                        (_, sourceRange) = ResolveTargetRange(wb, request.SourceRange, sheet.Name);
                        chart.SetSourceData(sourceRange, Type.Missing);
                    }
                    else if (request.Series != null && request.Series.Count > 0)
                    {
                        seriesCollection = (Excel.SeriesCollection)chart.SeriesCollection(Type.Missing);
                        while (seriesCollection.Count > 0)
                        {
                            var existing = seriesCollection.Item(seriesCollection.Count);
                            try { existing.Delete(); }
                            finally { ReleaseComSafe(existing); }
                        }

                        foreach (var s in request.Series)
                        {
                            ct.ThrowIfCancellationRequested();
                            Excel.Series? ser = null;
                            Excel.Range? valRange = null;
                            Excel.Range? catRange = null;
                            try
                            {
                                ser = seriesCollection.NewSeries();
                                ser.Name = s.Name;
                                (_, valRange) = ResolveTargetRange(wb, s.ValuesRange, sheet.Name);
                                ser.Values = valRange;
                                if (!string.IsNullOrWhiteSpace(s.CategoriesRange))
                                {
                                    (_, catRange) = ResolveTargetRange(wb, s.CategoriesRange, sheet.Name);
                                    ser.XValues = catRange;
                                }
                            }
                            finally
                            {
                                ReleaseComSafe(catRange);
                                ReleaseComSafe(valRange);
                                ReleaseComSafe(ser);
                            }
                        }
                    }

                    if (isCombo)
                    {
                        Excel.SeriesCollection? comboSc = null;
                        Excel.Series? lastSeries = null;
                        try
                        {
                            comboSc = (Excel.SeriesCollection)chart.SeriesCollection(Type.Missing);
                            if (comboSc.Count >= 2)
                            {
                                lastSeries = comboSc.Item(comboSc.Count);
                                lastSeries.ChartType = Excel.XlChartType.xlLine;
                                try { lastSeries.AxisGroup = Excel.XlAxisGroup.xlSecondary; } catch { }
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(lastSeries);
                            ReleaseComSafe(comboSc);
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(request.Title))
                    {
                        chart.HasTitle = true;
                        chart.ChartTitle.Text = request.Title!.Trim();
                    }
                    else
                    {
                        chart.HasTitle = false;
                    }

                    chart.HasLegend = request.ShowLegend;

                    if (request.ShowDataLabels)
                    {
                        Excel.SeriesCollection? dlSc = null;
                        try
                        {
                            dlSc = (Excel.SeriesCollection)chart.SeriesCollection(Type.Missing);
                            for (var i = 1; i <= dlSc.Count; i++)
                            {
                                var ser = dlSc.Item(i);
                                try { ser.ApplyDataLabels(Excel.XlDataLabelsType.xlDataLabelsShowValue); }
                                catch { }
                                finally { ReleaseComSafe(ser); }
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(dlSc);
                        }
                    }

                    if (xlChartType != Excel.XlChartType.xlPie && xlChartType != Excel.XlChartType.xlDoughnut)
                    {
                        if (!string.IsNullOrWhiteSpace(request.CategoryAxisTitle))
                        {
                            Excel.Axis? catAxis = null;
                            try
                            {
                                catAxis = (Excel.Axis)chart.Axes(Excel.XlAxisType.xlCategory, Excel.XlAxisGroup.xlPrimary);
                                catAxis.HasTitle = true;
                                catAxis.AxisTitle.Text = request.CategoryAxisTitle!.Trim();
                            }
                            catch { }
                            finally { ReleaseComSafe(catAxis); }
                        }
                        if (!string.IsNullOrWhiteSpace(request.ValueAxisTitle))
                        {
                            Excel.Axis? valAxis = null;
                            try
                            {
                                valAxis = (Excel.Axis)chart.Axes(Excel.XlAxisType.xlValue, Excel.XlAxisGroup.xlPrimary);
                                valAxis.HasTitle = true;
                                valAxis.AxisTitle.Text = request.ValueAxisTitle!.Trim();
                            }
                            catch { }
                            finally { ReleaseComSafe(valAxis); }
                        }
                    }

                    var chartName = chartShape != null ? SafeGet(() => chartShape.Name, "Chart") : SafeGet(() => chartObj!.Name, "Chart");
                    actionResult = OkExcel(
                        "insert_excel_chart",
                        $"Đã chèn biểu đồ '{request.ChartType}' ({chartName}) trên sheet '{sheet.Name}'.",
                        new { sheetName = sheet.Name, chartName, chartType = request.ChartType });
                });

                return actionResult ?? FailExcel("insert_excel_chart", "Không thể chèn biểu đồ Excel.");
            }
            catch (COMException ex)
            {
                return FailExcel("insert_excel_chart", $"Lỗi Excel COM khi chèn biểu đồ: {ex.Message}");
            }
            finally
            {
                if (chartObj != null || chartShape != null) RestoreAnalysisSelection(wb, sheet);
                ReleaseFillCom(seriesCollection);
                ReleaseFillCom(chart);
                ReleaseFillCom(chartObj);
                ReleaseFillCom(chartObjects);
                ReleaseFillCom(chartShape);
                ReleaseFillCom(shapes);
                ReleaseFillCom(sourceRange);
                ReleaseFillCom(anchorCell);
                ReleaseFillCom(sheet);
            }
        }, ct);

        public Task<HostActionResult> InsertExcelPivotAsync(ExcelPivotRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            request ??= new ExcelPivotRequest();
            var wb = EnsureWorkbookOpen();
            if (string.IsNullOrWhiteSpace(request.SourceRange) && string.IsNullOrWhiteSpace(request.TableName))
            {
                return FailExcel("insert_excel_pivot", "PivotTable cần chỉ định 'sourceRange' hoặc 'tableName'.");
            }

            Excel.Worksheet? sourceSheet = null;
            Excel.Range? sourceRange = null;
            Excel.Worksheet? destSheet = null;
            Excel.Range? destRange = null;
            Excel.PivotCaches? pivotCaches = null;
            Excel.PivotCache? pivotCache = null;
            Excel.PivotTable? pivotTable = null;

            try
            {
                if (!string.IsNullOrWhiteSpace(request.TableName))
                {
                    sourceRange = FindListObjectRange(wb, request.TableName!.Trim(), request.SourceSheetName);
                    if (sourceRange == null)
                    {
                        return FailExcel("insert_excel_pivot", $"Không tìm thấy Excel Table '{request.TableName}'.");
                    }
                    sourceSheet = sourceRange.Worksheet;
                }
                else
                {
                    (sourceSheet, sourceRange) = ResolveTargetRange(wb, request.SourceRange, request.SourceSheetName);
                }

                HostActionResult? actionResult = null;
                WithExcelPerformanceGuard(() =>
                {
                    if (!string.IsNullOrWhiteSpace(request.DestinationSheetName))
                    {
                        destSheet = FindWorksheetOptional(wb, request.DestinationSheetName!.Trim());
                        if (destSheet == null)
                        {
                            Excel.Sheets? sheets = null;
                            try
                            {
                                sheets = wb.Worksheets;
                                destSheet = (Excel.Worksheet)sheets.Add(After: sheets[sheets.Count]);
                                destSheet.Name = request.DestinationSheetName!.Trim();
                            }
                            finally
                            {
                                ReleaseComSafe(sheets);
                            }
                        }
                    }
                    else
                    {
                        Excel.Sheets? sheets = null;
                        try
                        {
                            sheets = wb.Worksheets;
                            destSheet = (Excel.Worksheet)sheets.Add(After: sourceSheet);
                        }
                        finally
                        {
                            ReleaseComSafe(sheets);
                        }
                    }

                    var destCellAddr = string.IsNullOrWhiteSpace(request.DestinationCell) ? "A3" : request.DestinationCell.Trim();
                    destRange = destSheet.Range[destCellAddr];

                    pivotCaches = wb.PivotCaches();
                    var sourceExternalRef = sourceRange!.Address[true, true, Excel.XlReferenceStyle.xlA1, true];
                    pivotCache = pivotCaches.Create(Excel.XlPivotTableSourceType.xlDatabase, sourceExternalRef, Type.Missing);
                    var ptName = string.IsNullOrWhiteSpace(request.PivotTableName)
                        ? $"PivotTable_{DateTime.UtcNow:HHmmss}"
                        : request.PivotTableName!.Trim();
                    pivotTable = pivotCache.CreatePivotTable(TableDestination: destRange, TableName: ptName);

                    AssignPivotOrientationFields(pivotTable, request.RowFields, Excel.XlPivotFieldOrientation.xlRowField, ct);
                    AssignPivotOrientationFields(pivotTable, request.ColumnFields, Excel.XlPivotFieldOrientation.xlColumnField, ct);
                    AssignPivotOrientationFields(pivotTable, request.FilterFields, Excel.XlPivotFieldOrientation.xlPageField, ct);

                    if (request.DataFields != null)
                    {
                        foreach (var df in request.DataFields)
                        {
                            ct.ThrowIfCancellationRequested();
                            if (string.IsNullOrWhiteSpace(df.FieldName)) continue;
                            Excel.PivotField? pf = null;
                            Excel.PivotField? addedDf = null;
                            try
                            {
                                pf = (Excel.PivotField)pivotTable.PivotFields(df.FieldName.Trim());
                                var xlFunc = ParsePivotFunction(df.Function);
                                var caption = !string.IsNullOrWhiteSpace(df.Caption)
                                    ? df.Caption!.Trim()
                                    : $"{df.Function ?? "Sum"} of {df.FieldName.Trim()}";
                                addedDf = pivotTable.AddDataField(pf, caption, xlFunc);
                                if (!string.IsNullOrWhiteSpace(df.NumberFormat))
                                {
                                    addedDf.NumberFormat = df.NumberFormat!.Trim();
                                }
                            }
                            finally
                            {
                                ReleaseComSafe(addedDf);
                                ReleaseComSafe(pf);
                            }
                        }
                    }

                    actionResult = OkExcel(
                        "insert_excel_pivot",
                        $"Đã tạo PivotTable '{pivotTable.Name}' tại '{destSheet.Name}!{destCellAddr}'.",
                        new { pivotTableName = pivotTable.Name, destinationSheet = destSheet.Name, destinationCell = destCellAddr });
                });

                return actionResult ?? FailExcel("insert_excel_pivot", "Không thể tạo PivotTable.");
            }
            catch (COMException ex)
            {
                return FailExcel("insert_excel_pivot", $"Lỗi Excel COM khi tạo PivotTable: {ex.Message}");
            }
            finally
            {
                if (destSheet != null) RestoreAnalysisSelection(wb, destSheet);
                ReleaseFillCom(pivotTable);
                ReleaseFillCom(pivotCache);
                ReleaseFillCom(pivotCaches);
                ReleaseFillCom(destRange);
                ReleaseFillCom(destSheet);
                ReleaseFillCom(sourceRange);
                ReleaseFillCom(sourceSheet);
            }
        }, ct);

        // Creating a PivotTable or chart can move Excel's selection during this STA action.
        private void RestoreAnalysisSelection(Excel.Workbook workbook, Excel.Worksheet? destination)
        {
            var expected = ExcelWriteScope.Current?.Target;
            if (expected == null || destination == null || string.IsNullOrWhiteSpace(expected.Address)) return;
            Excel.Workbook? activeWorkbook = null;
            Excel.Worksheet? activeSheet = null;
            Excel.Worksheet? originalSheet = null;
            Excel.Range? originalRange = null;
            try
            {
                activeWorkbook = _app.ActiveWorkbook;
                activeSheet = activeWorkbook?.ActiveSheet as Excel.Worksheet;
                if (activeWorkbook == null || activeSheet == null || AgentWorkbookKey(activeWorkbook) != expected.DocumentKey ||
                    ExcelSheetIdentity(activeSheet) != ExcelSheetIdentity(destination) || IsExpectedExcelTargetActive()) return;
                originalSheet = (Excel.Worksheet)workbook.Worksheets[expected.SheetName];
                if (ExcelSheetIdentity(originalSheet) != expected.TargetKey) return;
                originalRange = originalSheet.Range[expected.Address];
                _app.Goto(originalRange, false);
            }
            catch (COMException)
            {
                // A subsequent Agent write will still validate the original workbook, sheet and selection.
            }
            finally
            {
                ReleaseFillCom(originalRange);
                ReleaseFillCom(originalSheet);
                ReleaseFillCom(activeSheet);
                ReleaseFillCom(activeWorkbook);
            }
        }

        public Task<HostActionResult> ManageExcelShapesAsync(ExcelManageShapesRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            request ??= new ExcelManageShapesRequest();
            var wb = EnsureWorkbookOpen();
            var action = (request.Action ?? "list").Trim().ToLowerInvariant();
            Excel.Worksheet? sheet = null;
            try
            {
                sheet = ResolveWorksheet(wb, request.SheetName);

                if (action == "list")
                {
                    var shapes = ReadExcelShapesSafe(sheet, ct);
                    return OkExcel(
                        "manage_excel_shapes",
                        $"Sheet '{sheet.Name}' hiện có {shapes.Count} Shape.",
                        new { sheetName = sheet.Name, shapeCount = shapes.Count, shapes });
                }

                HostActionResult? result = null;
                WithExcelPerformanceGuard(() =>
                {
                    switch (action)
                    {
                        case "insertshape":
                            result = ExecuteInsertExcelShape(wb, sheet, request);
                            break;
                        case "insertimage":
                            result = ExecuteInsertExcelImage(wb, sheet, request);
                            break;
                        case "update":
                            result = ExecuteUpdateExcelShapes(sheet, request, ct);
                            break;
                        case "delete":
                            result = ExecuteDeleteExcelShapes(sheet, request, ct);
                            break;
                        default:
                            result = FailExcel("manage_excel_shapes", $"Action '{request.Action}' không hợp lệ cho manage_excel_shapes.");
                            break;
                    }
                });

                return result ?? FailExcel("manage_excel_shapes", "Không thể thực hiện thao tác Shape trên Excel.");
            }
            catch (COMException ex)
            {
                return FailExcel("manage_excel_shapes", $"Lỗi Excel COM khi xử lý Shape: {ex.Message}");
            }
            finally
            {
                ReleaseComSafe(sheet);
            }
        }, ct);

        public Task<HostActionResult> ExecuteExcelReviewOrExportAsync(ExcelReviewExportRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            request ??= new ExcelReviewExportRequest();
            var wb = EnsureWorkbookOpen();
            var action = (request.Action ?? "listComments").Trim().ToLowerInvariant();
            Excel.Worksheet? sheet = null;

            try
            {
                sheet = ResolveWorksheet(wb, request.SheetName);

                switch (action)
                {
                    case "listcomments":
                    {
                        var comments = ReadSheetComments(sheet, ct);
                        return OkExcel(
                            "excel_review_and_export",
                            $"Sheet '{sheet.Name}' có {comments.Count} ghi chú (Comment).",
                            new { sheetName = sheet.Name, count = comments.Count, comments });
                    }

                    case "addcomment":
                    {
                        if (string.IsNullOrWhiteSpace(request.CellAddress) || string.IsNullOrWhiteSpace(request.Text))
                        {
                            return FailExcel("excel_review_and_export", "Action 'addComment' yêu cầu cả 'cellAddress' và 'text'.");
                        }

                        Excel.Worksheet? cellSheet = null;
                        Excel.Range? targetRange = null;
                        Excel.Range? singleCell = null;
                        Excel.Comment? comment = null;
                        try
                        {
                            (cellSheet, targetRange) = ResolveTargetRange(wb, request.CellAddress, sheet.Name);
                            singleCell = (Excel.Range)targetRange.Cells[1, 1];
                            WithExcelPerformanceGuard(() =>
                            {
                                try { singleCell.ClearComments(); } catch { }
                                comment = singleCell.AddComment(request.Text!.Trim());
                            });
                            var addr = singleCell.Address[false, false];
                            return OkExcel("excel_review_and_export", $"Đã gắn ghi chú vào '{cellSheet.Name}!{addr}'.", new { sheetName = cellSheet.Name, cellAddress = addr });
                        }
                        finally
                        {
                            ReleaseComSafe(comment);
                            ReleaseComSafe(singleCell);
                            ReleaseComSafe(targetRange);
                            ReleaseComSafe(cellSheet);
                        }
                    }

                    case "deletecomment":
                    {
                        if (!string.IsNullOrWhiteSpace(request.CellAddress))
                        {
                            Excel.Worksheet? cellSheet = null;
                            Excel.Range? targetRange = null;
                            Excel.Range? singleCell = null;
                            try
                            {
                                (cellSheet, targetRange) = ResolveTargetRange(wb, request.CellAddress, sheet.Name);
                                singleCell = (Excel.Range)targetRange.Cells[1, 1];
                                WithExcelPerformanceGuard(() => singleCell.ClearComments());
                                var addr = singleCell.Address[false, false];
                                return OkExcel("excel_review_and_export", $"Đã xóa ghi chú tại '{cellSheet.Name}!{addr}'.", new { sheetName = cellSheet.Name, cellAddress = addr });
                            }
                            finally
                            {
                                ReleaseComSafe(singleCell);
                                ReleaseComSafe(targetRange);
                                ReleaseComSafe(cellSheet);
                            }
                        }

                        Excel.Comments? comments = null;
                        var deletedCount = 0;
                        try
                        {
                            comments = sheet.Comments;
                            deletedCount = comments.Count;
                            WithExcelPerformanceGuard(() =>
                            {
                                for (var i = deletedCount; i >= 1; i--)
                                {
                                    Excel.Comment? c = null;
                                    try
                                    {
                                        c = comments[i];
                                        c.Delete();
                                    }
                                    finally
                                    {
                                        ReleaseComSafe(c);
                                    }
                                }
                            });
                            return OkExcel("excel_review_and_export", $"Đã xóa toàn bộ {deletedCount} ghi chú trên '{sheet.Name}'.", new { sheetName = sheet.Name, deletedCount });
                        }
                        finally
                        {
                            ReleaseComSafe(comments);
                        }
                    }

                    case "pagesetup":
                    {
                        Excel.PageSetup? ps = null;
                        try
                        {
                            ps = sheet.PageSetup;
                            WithExcelPerformanceGuard(() =>
                            {
                                if (!string.IsNullOrWhiteSpace(request.PaperSize))
                                {
                                    ps.PaperSize = ParsePaperSize(request.PaperSize!);
                                }
                                if (!string.IsNullOrWhiteSpace(request.Orientation))
                                {
                                    ps.Orientation = string.Equals(request.Orientation!.Trim(), "landscape", StringComparison.OrdinalIgnoreCase)
                                        ? Excel.XlPageOrientation.xlLandscape
                                        : Excel.XlPageOrientation.xlPortrait;
                                }
                                if (request.MarginTopCm.HasValue) ps.TopMargin = CmToPoints(request.MarginTopCm.Value);
                                if (request.MarginBottomCm.HasValue) ps.BottomMargin = CmToPoints(request.MarginBottomCm.Value);
                                if (request.MarginLeftCm.HasValue) ps.LeftMargin = CmToPoints(request.MarginLeftCm.Value);
                                if (request.MarginRightCm.HasValue) ps.RightMargin = CmToPoints(request.MarginRightCm.Value);

                                if (request.FitToPagesWide.HasValue || request.FitToPagesTall.HasValue)
                                {
                                    ps.Zoom = false;
                                    if (request.FitToPagesWide.HasValue)
                                    {
                                        ps.FitToPagesWide = request.FitToPagesWide.Value <= 0 ? (object)false : request.FitToPagesWide.Value;
                                    }
                                    if (request.FitToPagesTall.HasValue)
                                    {
                                        ps.FitToPagesTall = request.FitToPagesTall.Value <= 0 ? (object)false : request.FitToPagesTall.Value;
                                    }
                                }

                                if (!string.IsNullOrWhiteSpace(request.PrintTitleRows))
                                {
                                    ps.PrintTitleRows = request.PrintTitleRows!.Trim();
                                }
                                if (request.HeaderText != null)
                                {
                                    ps.CenterHeader = request.HeaderText;
                                }
                                if (request.FooterText != null)
                                {
                                    ps.CenterFooter = request.FooterText;
                                }
                                if (request.PrintGridlines.HasValue)
                                {
                                    ps.PrintGridlines = request.PrintGridlines.Value;
                                }
                            });

                            var summary = TryReadPageSetupSummary(sheet);
                            return OkExcel("excel_review_and_export", $"Đã cập nhật PageSetup cho '{sheet.Name}': {summary}.", new { sheetName = sheet.Name, pageSetupSummary = summary });
                        }
                        finally
                        {
                            ReleaseComSafe(ps);
                        }
                    }

                    case "saveworkbook":
                    {
                        if (string.IsNullOrWhiteSpace(request.OutputPath))
                        {
                            if (string.IsNullOrWhiteSpace(GetWorkbookDir(wb)))
                            {
                                return FailExcel("excel_review_and_export", "Workbook chưa từng được lưu trên đĩa. Vui lòng truyền outputPath.");
                            }
                            WithExcelPerformanceGuard(() => wb.Save());
                            return OkExcel("excel_review_and_export", $"Đã lưu workbook: {wb.FullName}", new { path = wb.FullName });
                        }

                        var pathCheck = WordPathGuard.ValidateSafeOutputPath(
                            request.OutputPath,
                            GetWorkbookDir(wb),
                            Environment.CurrentDirectory,
                            ".xlsx", ".xlsm", ".csv");
                        if (!pathCheck.IsValid)
                        {
                            return FailExcel("excel_review_and_export", pathCheck.Error ?? "Đường dẫn lưu workbook không hợp lệ.");
                        }

                        var parentDir = Path.GetDirectoryName(pathCheck.FullPath);
                        if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                        {
                            Directory.CreateDirectory(parentDir!);
                        }

                        var ext = Path.GetExtension(pathCheck.FullPath).ToLowerInvariant();
                        var fileFormat = ext switch
                        {
                            ".xlsm" => Excel.XlFileFormat.xlOpenXMLWorkbookMacroEnabled,
                            ".csv" => Excel.XlFileFormat.xlCSV,
                            _ => Excel.XlFileFormat.xlOpenXMLWorkbook
                        };

                        WithExcelPerformanceGuard(() => wb.SaveAs(pathCheck.FullPath, fileFormat));
                        return OkExcel("excel_review_and_export", $"Đã lưu workbook tại: {pathCheck.FullPath}", new { path = pathCheck.FullPath });
                    }

                    case "exportpdf":
                    {
                        var pathCheck = WordPathGuard.ValidateSafeOutputPath(
                            request.OutputPath,
                            GetWorkbookDir(wb),
                            Environment.CurrentDirectory,
                            ".pdf");
                        if (!pathCheck.IsValid)
                        {
                            return FailExcel("excel_review_and_export", pathCheck.Error ?? "Đường dẫn xuất PDF không hợp lệ.");
                        }

                        var parentDir = Path.GetDirectoryName(pathCheck.FullPath);
                        if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                        {
                            Directory.CreateDirectory(parentDir!);
                        }

                        WithExcelPerformanceGuard(() =>
                        {
                            if (request.ExportAllSheets)
                            {
                                wb.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, pathCheck.FullPath);
                            }
                            else
                            {
                                sheet.ExportAsFixedFormat(Excel.XlFixedFormatType.xlTypePDF, pathCheck.FullPath);
                            }
                        });

                        return OkExcel(
                            "excel_review_and_export",
                            $"Đã xuất PDF thành công: {pathCheck.FullPath}",
                            new { path = pathCheck.FullPath, exportAllSheets = request.ExportAllSheets, sheetName = request.ExportAllSheets ? null : sheet.Name });
                    }

                    default:
                        return FailExcel("excel_review_and_export", $"Action '{request.Action}' không hợp lệ cho excel_review_and_export.");
                }
            }
            catch (COMException ex)
            {
                return FailExcel("excel_review_and_export", $"Lỗi Excel COM khi thực hiện '{request.Action}': {ex.Message}");
            }
            finally
            {
                ReleaseComSafe(sheet);
            }
        }, ct);

        public Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetAddress = null, string? sheetName = null, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Workbooks.Count == 0 || _app.ActiveWorkbook == null)
            {
                return new VisualPreviewResult
                {
                    Success = false,
                    Host = "excel",
                    Error = "Chưa có Workbook Excel nào đang mở."
                };
            }

            var wb = _app.ActiveWorkbook;
            Excel.Worksheet? sheet = null;
            Excel.Range? usedRange = null;
            Excel.Range? topLeftCell = null;
            Excel.Range? bottomRightCell = null;
            Excel.Range? targetRange = null;
            Image? rawImage = null;
            Bitmap? outputBmp = null;

            try
            {
                ct.ThrowIfCancellationRequested();

                var parsedSheet = sheetName;
                var parsedAddr = targetAddress?.Trim();
                if (!string.IsNullOrWhiteSpace(parsedAddr) && parsedAddr!.Contains("!"))
                {
                    var bang = parsedAddr.IndexOf('!');
                    parsedSheet = parsedAddr.Substring(0, bang).Trim('\'');
                    parsedAddr = parsedAddr.Substring(bang + 1);
                }

                sheet = ResolveWorksheet(wb, parsedSheet);
                if (!string.IsNullOrWhiteSpace(parsedAddr))
                {
                    targetRange = sheet.Range[parsedAddr];
                }
                else
                {
                    usedRange = sheet.UsedRange;
                    var maxRows = Math.Max(1, Math.Min(usedRange.Rows.Count, 60));
                    var maxCols = Math.Max(1, Math.Min(usedRange.Columns.Count, 20));
                    topLeftCell = (Excel.Range)usedRange.Cells[1, 1];
                    bottomRightCell = (Excel.Range)usedRange.Cells[maxRows, maxCols];
                    targetRange = sheet.Range[topLeftCell, bottomRightCell];
                }

                var sheetTitle = sheet.Name;
                var addr = targetRange.Address[false, false];

                try { System.Windows.Forms.Clipboard.Clear(); } catch { }
                targetRange.CopyPicture(Excel.XlPictureAppearance.xlScreen, Excel.XlCopyPictureFormat.xlBitmap);

                rawImage = System.Windows.Forms.Clipboard.GetImage();
                if (rawImage == null && System.Windows.Forms.Clipboard.ContainsData(System.Windows.Forms.DataFormats.EnhancedMetafile))
                {
                    rawImage = System.Windows.Forms.Clipboard.GetData(System.Windows.Forms.DataFormats.EnhancedMetafile) as Image;
                }

                if (rawImage == null)
                {
                    return new VisualPreviewResult
                    {
                        Success = false,
                        Host = "excel",
                        Error = $"Không thể lấy ảnh từ Clipboard cho vùng {sheetTitle}!{addr}."
                    };
                }

                const int maxWidth = 1280;
                var srcW = Math.Max(1, rawImage.Width);
                var srcH = Math.Max(1, rawImage.Height);
                var targetW = srcW > maxWidth ? maxWidth : srcW;
                var targetH = srcW > maxWidth ? Math.Max(1, (int)Math.Round(srcH * (maxWidth / (double)srcW))) : srcH;

                string base64;
                if (rawImage is Bitmap srcBmp && targetW == srcW && targetH == srcH)
                {
                    using var ms = new MemoryStream();
                    srcBmp.Save(ms, ImageFormat.Png);
                    base64 = Convert.ToBase64String(ms.ToArray());
                }
                else
                {
                    outputBmp = new Bitmap(targetW, targetH, PixelFormat.Format32bppArgb);
                    using (var g = Graphics.FromImage(outputBmp))
                    {
                        g.Clear(Color.White);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(rawImage, 0, 0, targetW, targetH);
                    }

                    using var ms = new MemoryStream();
                    outputBmp.Save(ms, ImageFormat.Png);
                    base64 = Convert.ToBase64String(ms.ToArray());
                }

                return new VisualPreviewResult
                {
                    Success = true,
                    Host = "excel",
                    Message = $"Đã chụp ảnh xem trước vùng {sheetTitle}!{addr} ({targetW}x{targetH}px).",
                    MimeType = "image/png",
                    Base64Image = base64,
                    WidthPx = targetW,
                    HeightPx = targetH,
                    ScopeDescription = $"{sheetTitle}!{addr}"
                };
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                return new VisualPreviewResult
                {
                    Success = false,
                    Host = "excel",
                    Error = $"Lỗi khi chụp ảnh xem trước Excel: {ex.Message}"
                };
            }
            finally
            {
                try { System.Windows.Forms.Clipboard.Clear(); } catch { }
                outputBmp?.Dispose();
                rawImage?.Dispose();
                ReleaseComSafe(bottomRightCell);
                ReleaseComSafe(topLeftCell);
                ReleaseComSafe(targetRange);
                ReleaseComSafe(usedRange);
                ReleaseComSafe(sheet);
            }
        }, ct);

        private void PopulateSheetExtendedMetadata(Excel.Worksheet sheet, SheetScanInfo sheetInfo, CancellationToken ct)
        {
            // Tables (ListObjects)
            Excel.ListObjects? listObjects = null;
            try
            {
                listObjects = sheet.ListObjects;
                for (var i = 1; i <= listObjects.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.ListObject? lo = null;
                    try
                    {
                        lo = listObjects[i];
                        if (!string.IsNullOrWhiteSpace(lo.Name)) sheetInfo.Tables.Add(lo.Name);
                    }
                    finally
                    {
                        ReleaseComSafe(lo);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(listObjects); }

            // Charts (ChartObjects)
            Excel.ChartObjects? chartObjects = null;
            try
            {
                chartObjects = (Excel.ChartObjects)sheet.ChartObjects(Type.Missing);
                for (var i = 1; i <= chartObjects.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.ChartObject? co = null;
                    try
                    {
                        co = (Excel.ChartObject)chartObjects.Item(i);
                        if (!string.IsNullOrWhiteSpace(co.Name)) sheetInfo.Charts.Add(co.Name);
                    }
                    finally
                    {
                        ReleaseComSafe(co);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(chartObjects); }

            // PivotTables
            Excel.PivotTables? pivotTables = null;
            try
            {
                pivotTables = (Excel.PivotTables)sheet.PivotTables(Type.Missing);
                for (var i = 1; i <= pivotTables.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.PivotTable? pt = null;
                    try
                    {
                        pt = pivotTables.Item(i);
                        if (!string.IsNullOrWhiteSpace(pt.Name)) sheetInfo.PivotTables.Add(pt.Name);
                    }
                    finally
                    {
                        ReleaseComSafe(pt);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(pivotTables); }

            // Shapes (max 50 names)
            Excel.Shapes? shapes = null;
            try
            {
                shapes = sheet.Shapes;
                var totalShapes = shapes.Count;
                sheetInfo.ShapeCount = totalShapes;
                var cap = Math.Min(totalShapes, 50);
                for (var i = 1; i <= cap; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Shape? sh = null;
                    try
                    {
                        sh = shapes.Item(i);
                        if (!string.IsNullOrWhiteSpace(sh.Name)) sheetInfo.Shapes.Add(sh.Name);
                    }
                    finally
                    {
                        ReleaseComSafe(sh);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(shapes); }

            // AutoFilter
            try
            {
                sheetInfo.HasAutoFilter = sheet.AutoFilterMode;
                if (sheetInfo.HasAutoFilter)
                {
                    Excel.AutoFilter? af = null;
                    Excel.Range? afRange = null;
                    try
                    {
                        af = sheet.AutoFilter;
                        if (af != null)
                        {
                            afRange = af.Range;
                            sheetInfo.AutoFilterRange = afRange.Address[false, false];
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(afRange);
                        ReleaseComSafe(af);
                    }
                }
            }
            catch { }

            // FreezePanes
            TryReadFreezeInfo(sheet, out var hasFreeze, out var freezeLoc);
            sheetInfo.HasFreezePanes = hasFreeze;
            sheetInfo.FreezeLocation = freezeLoc;

            // PageSetupSummary
            sheetInfo.PageSetupSummary = TryReadPageSetupSummary(sheet);
        }

        private void TryReadFreezeInfo(Excel.Worksheet sheet, out bool hasFreezePanes, out string? freezeLocation)
        {
            hasFreezePanes = false;
            freezeLocation = null;

            Excel.Window? win = null;
            Excel.Worksheet? activeSheet = null;
            try
            {
                win = _app.ActiveWindow;
                if (win == null) return;
                activeSheet = _app.ActiveSheet as Excel.Worksheet;
                if (activeSheet == null || !string.Equals(activeSheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                {
                    return;
                }

                if (win.FreezePanes)
                {
                    hasFreezePanes = true;
                    var splitRow = win.SplitRow;
                    var splitCol = win.SplitColumn;
                    var cellRef = WorkbookScanAnalyzer.ColIndexToLetter(Math.Max(0, splitCol)) + (splitRow + 1);
                    freezeLocation = $"{cellRef} (SplitRow={splitRow}, SplitCol={splitCol})";
                }
            }
            catch
            {
                // Ignore inaccessible window state
            }
            finally
            {
                ReleaseComIfNotSame(activeSheet, sheet);
                ReleaseComSafe(win);
            }
        }

        private static string? TryReadPageSetupSummary(Excel.Worksheet sheet)
        {
            Excel.PageSetup? ps = null;
            try
            {
                ps = sheet.PageSetup;
                var paper = ps.PaperSize switch
                {
                    Excel.XlPaperSize.xlPaperA4 => "A4",
                    Excel.XlPaperSize.xlPaperA3 => "A3",
                    Excel.XlPaperSize.xlPaperA5 => "A5",
                    Excel.XlPaperSize.xlPaperLetter => "Letter",
                    Excel.XlPaperSize.xlPaperLegal => "Legal",
                    _ => ps.PaperSize.ToString().Replace("xlPaper", string.Empty)
                };
                var orient = ps.Orientation == Excel.XlPageOrientation.xlLandscape ? "Landscape" : "Portrait";

                var zoomRaw = SafeGetRangeProperty(() => ps.Zoom);
                if (zoomRaw is bool zBool && !zBool)
                {
                    var fitWideRaw = SafeGetRangeProperty(() => ps.FitToPagesWide);
                    var fitWide = fitWideRaw is bool fb && !fb ? 0 : Convert.ToInt32(fitWideRaw ?? 0);
                    return $"{paper}, {orient}, FitToPagesWide={fitWide}";
                }

                var zoomPct = zoomRaw != null ? Convert.ToInt32(zoomRaw) : 100;
                return $"{paper}, {orient}, Zoom={zoomPct}%";
            }
            catch
            {
                return null;
            }
            finally
            {
                ReleaseComSafe(ps);
            }
        }

        private static List<List<string>> ReadNumberFormatsMatrix(Excel.Range windowRange, int rowCount, int colCount, CancellationToken ct)
        {
            var matrix = new List<List<string>>(rowCount);
            var bulkFmt = SafeGetRangeProperty(() => windowRange.NumberFormat);
            if (bulkFmt is string uniformFmt)
            {
                for (var r = 0; r < rowCount; r++)
                {
                    var row = new List<string>(colCount);
                    for (var c = 0; c < colCount; c++) row.Add(uniformFmt);
                    matrix.Add(row);
                }
                return matrix;
            }

            for (var r = 1; r <= rowCount; r++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.Range? rowRng = null;
                try
                {
                    rowRng = (Excel.Range)windowRange.Rows[r];
                    var rowFmt = SafeGetRangeProperty(() => rowRng.NumberFormat);
                    var rowList = new List<string>(colCount);
                    if (rowFmt is string rowUniform)
                    {
                        for (var c = 0; c < colCount; c++) rowList.Add(rowUniform);
                    }
                    else
                    {
                        for (var c = 1; c <= colCount; c++)
                        {
                            Excel.Range? cell = null;
                            try
                            {
                                cell = (Excel.Range)windowRange.Cells[r, c];
                                rowList.Add(Convert.ToString(SafeGetRangeProperty(() => cell.NumberFormat)) ?? "General");
                            }
                            finally
                            {
                                ReleaseComIfNotSame(cell, rowRng, windowRange);
                            }
                        }
                    }
                    matrix.Add(rowList);
                }
                finally
                {
                    ReleaseComIfNotSame(rowRng, windowRange);
                }
            }
            return matrix;
        }

        private static List<string> ReadMergedAreasInWindow(Excel.Range windowRange, int rowCount, int colCount, CancellationToken ct)
        {
            var merged = new List<string>();
            var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            var bulkMerge = SafeGetRangeProperty(() => windowRange.MergeCells);
            if (bulkMerge is bool allFalse && !allFalse)
            {
                return merged;
            }

            if (bulkMerge is bool allTrue && allTrue)
            {
                Excel.Range? firstCell = null;
                Excel.Range? area = null;
                try
                {
                    firstCell = (Excel.Range)windowRange.Cells[1, 1];
                    area = firstCell.MergeArea;
                    merged.Add(area.Address[false, false]);
                }
                catch { }
                finally
                {
                    ReleaseComIfNotSame(area, windowRange);
                    ReleaseComIfNotSame(firstCell, windowRange);
                }
                return merged;
            }

            for (var r = 1; r <= rowCount; r++)
            {
                ct.ThrowIfCancellationRequested();
                Excel.Range? rowRng = null;
                try
                {
                    rowRng = (Excel.Range)windowRange.Rows[r];
                    var rowMerge = SafeGetRangeProperty(() => rowRng.MergeCells);
                    if (rowMerge is bool rmFalse && !rmFalse) continue;

                    for (var c = 1; c <= colCount; c++)
                    {
                        Excel.Range? cell = null;
                        Excel.Range? mergeArea = null;
                        try
                        {
                            cell = (Excel.Range)windowRange.Cells[r, c];
                            if (SafeGetRangeProperty(() => cell.MergeCells) is bool isMerged && isMerged)
                            {
                                mergeArea = cell.MergeArea;
                                var addr = mergeArea.Address[false, false];
                                if (seen.Add(addr)) merged.Add(addr);
                            }
                        }
                        finally
                        {
                            ReleaseComIfNotSame(mergeArea, windowRange, rowRng);
                            ReleaseComIfNotSame(cell, windowRange, rowRng);
                        }
                    }
                }
                finally
                {
                    ReleaseComIfNotSame(rowRng, windowRange);
                }
            }
            return merged;
        }

        private static List<ExcelCommentInfo> ReadSheetComments(Excel.Worksheet sheet, CancellationToken ct)
        {
            var list = new List<ExcelCommentInfo>();
            Excel.Comments? comments = null;
            try
            {
                comments = sheet.Comments;
                for (var i = 1; i <= comments.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Comment? comment = null;
                    Excel.Range? parentCell = null;
                    try
                    {
                        comment = comments[i];
                        parentCell = comment.Parent as Excel.Range;
                        list.Add(new ExcelCommentInfo
                        {
                            SheetName = sheet.Name,
                            CellAddress = parentCell != null ? parentCell.Address[false, false] : string.Empty,
                            Author = SafeGet(() => comment.Author, string.Empty) ?? string.Empty,
                            Text = SafeGet(() => comment.Text(), string.Empty) ?? string.Empty
                        });
                    }
                    finally
                    {
                        ReleaseComSafe(parentCell);
                        ReleaseComSafe(comment);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(comments); }
            return list;
        }

        private static List<object> ReadDataValidationsInWindow(Excel.Range windowRange, CancellationToken ct)
        {
            var validations = new List<object>();
            Excel.Range? valRange = null;
            Excel.Areas? areas = null;
            try
            {
                valRange = windowRange.SpecialCells(Excel.XlCellType.xlCellTypeAllValidation, Type.Missing);
                areas = valRange.Areas;
                for (var i = 1; i <= areas.Count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Range? area = null;
                    Excel.Validation? validation = null;
                    try
                    {
                        area = areas[i];
                        validation = area.Validation;
                        var dvType = SafeGet(() => validation.Type, -1);
                        validations.Add(new
                        {
                            address = area.Address[false, false],
                            type = DescribeValidationType(dvType),
                            formula1 = SafeGet(() => validation.Formula1, string.Empty),
                            formula2 = SafeGet(() => validation.Formula2, string.Empty)
                        });
                    }
                    catch { }
                    finally
                    {
                        ReleaseComSafe(validation);
                        ReleaseComSafe(area);
                    }
                }
            }
            catch
            {
                // No cells with validation in window
            }
            finally
            {
                ReleaseComSafe(areas);
                ReleaseComSafe(valRange);
            }
            return validations;
        }

        private static string DescribeValidationType(int dvType)
        {
            return dvType switch
            {
                (int)Excel.XlDVType.xlValidateInputOnly => "inputOnly",
                (int)Excel.XlDVType.xlValidateWholeNumber => "wholeNumber",
                (int)Excel.XlDVType.xlValidateDecimal => "decimal",
                (int)Excel.XlDVType.xlValidateList => "list",
                (int)Excel.XlDVType.xlValidateDate => "date",
                (int)Excel.XlDVType.xlValidateTime => "time",
                (int)Excel.XlDVType.xlValidateTextLength => "textLength",
                (int)Excel.XlDVType.xlValidateCustom => "custom",
                _ => dvType.ToString()
            };
        }

        private static List<ExcelShapeInfo> ReadExcelShapesSafe(Excel.Worksheet sheet, CancellationToken ct)
        {
            var list = new List<ExcelShapeInfo>();
            Excel.Shapes? shapes = null;
            try
            {
                shapes = sheet.Shapes;
                var total = shapes.Count;
                for (var i = 1; i <= total; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Shape? sh = null;
                    try
                    {
                        sh = shapes.Item(i);
                        var isChart = SafeGet(() => sh.HasChart == Office.MsoTriState.msoTrue, false);
                        var text = ReadExcelShapeTextSafe(sh);
                        list.Add(new ExcelShapeInfo
                        {
                            Index = i,
                            Name = SafeGet(() => sh.Name, string.Empty) ?? string.Empty,
                            ShapeType = DescribeExcelShapeType(sh),
                            IsChart = isChart,
                            HasText = !string.IsNullOrEmpty(text),
                            Text = text,
                            LeftCm = PointsToCentimeters(SafeGet(() => (double)sh.Left, 0.0)),
                            TopCm = PointsToCentimeters(SafeGet(() => (double)sh.Top, 0.0)),
                            WidthCm = PointsToCentimeters(SafeGet(() => (double)sh.Width, 0.0)),
                            HeightCm = PointsToCentimeters(SafeGet(() => (double)sh.Height, 0.0))
                        });
                    }
                    finally
                    {
                        ReleaseComSafe(sh);
                    }
                }
            }
            catch { }
            finally { ReleaseComSafe(shapes); }
            return list;
        }

        private static string ReadExcelShapeTextSafe(Excel.Shape sh)
        {
            try
            {
                if (sh.TextFrame2 != null && sh.TextFrame2.HasText == Office.MsoTriState.msoTrue)
                {
                    return (sh.TextFrame2.TextRange.Text ?? string.Empty).Trim();
                }
            }
            catch { }
            try
            {
                var tf = sh.TextFrame;
                var chars = tf?.Characters(Type.Missing, Type.Missing);
                var txt = chars?.Text;
                if (!string.IsNullOrEmpty(txt))
                {
                    return txt!.Trim();
                }
            }
            catch { }
            return string.Empty;
        }

        private static string DescribeExcelShapeType(Excel.Shape sh)
        {
            try
            {
                if (sh.HasChart == Office.MsoTriState.msoTrue) return "chart";
                return sh.Type switch
                {
                    Office.MsoShapeType.msoAutoShape => $"autoShape({sh.AutoShapeType})",
                    Office.MsoShapeType.msoPicture => "picture",
                    Office.MsoShapeType.msoLinkedPicture => "linkedPicture",
                    Office.MsoShapeType.msoTextBox => "textbox",
                    Office.MsoShapeType.msoLine => "line",
                    Office.MsoShapeType.msoGroup => "group",
                    Office.MsoShapeType.msoComment => "comment",
                    _ => sh.Type.ToString()
                };
            }
            catch
            {
                return "unknown";
            }
        }

        private static Excel.XlHAlign ParseHorizontalAlignment(string raw)
        {
            return raw.Trim().ToLowerInvariant() switch
            {
                "left" or "trái" => Excel.XlHAlign.xlHAlignLeft,
                "center" or "middle" or "giữa" => Excel.XlHAlign.xlHAlignCenter,
                "right" or "phải" => Excel.XlHAlign.xlHAlignRight,
                "justify" or "đều" => Excel.XlHAlign.xlHAlignJustify,
                "general" => Excel.XlHAlign.xlHAlignGeneral,
                _ => throw new InvalidOperationException($"Căn lề ngang '{raw}' không hợp lệ (left, center, right, justify).")
            };
        }

        private static Excel.XlVAlign ParseVerticalAlignment(string raw)
        {
            return raw.Trim().ToLowerInvariant() switch
            {
                "top" or "trên" => Excel.XlVAlign.xlVAlignTop,
                "middle" or "center" or "giữa" => Excel.XlVAlign.xlVAlignCenter,
                "bottom" or "dưới" => Excel.XlVAlign.xlVAlignBottom,
                "justify" => Excel.XlVAlign.xlVAlignJustify,
                _ => throw new InvalidOperationException($"Căn lề dọc '{raw}' không hợp lệ (top, middle, bottom, justify).")
            };
        }

        private static void ApplyRangeBorders(Excel.Range range, string? borderStyle)
        {
            Excel.Borders? borders = null;
            try
            {
                borders = range.Borders;
                if (string.IsNullOrWhiteSpace(borderStyle))
                {
                    borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                    borders.Weight = Excel.XlBorderWeight.xlThin;
                    return;
                }

                switch (borderStyle!.Trim().ToLowerInvariant())
                {
                    case "none":
                        borders.LineStyle = Excel.XlLineStyle.xlLineStyleNone;
                        break;
                    case "thin":
                        borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                        borders.Weight = Excel.XlBorderWeight.xlThin;
                        break;
                    case "medium":
                        borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                        borders.Weight = Excel.XlBorderWeight.xlMedium;
                        break;
                    case "double":
                        borders.LineStyle = Excel.XlLineStyle.xlDouble;
                        borders.Weight = Excel.XlBorderWeight.xlThick;
                        break;
                    case "thick":
                        borders.LineStyle = Excel.XlLineStyle.xlContinuous;
                        borders.Weight = Excel.XlBorderWeight.xlThick;
                        break;
                    default:
                        throw new InvalidOperationException($"Kiểu viền '{borderStyle}' không hợp lệ (none, thin, medium, double).");
                }
            }
            finally
            {
                ReleaseComSafe(borders);
            }
        }

        private static void ApplyConditionalFormatting(Excel.Range range, ExcelFormatOptions options)
        {
            var cfType = options.ConditionalFormatType!.Trim().ToLowerInvariant();
            Excel.FormatConditions? fcs = null;
            object? created = null;
            try
            {
                fcs = range.FormatConditions;
                var f1 = options.ConditionalFormula1 ?? string.Empty;
                var f2 = options.ConditionalFormula2 ?? string.Empty;

                switch (cfType)
                {
                    case "blank":
                    {
                        var formula = "=LEN(TRIM(" + range.Cells[1, 1].Address[false, false] + "&\"\"))=0";
                        var fc = (Excel.FormatCondition)fcs.Add(Excel.XlFormatConditionType.xlExpression, Type.Missing, formula);
                        created = fc;
                        ApplyConditionalColors(fc.Interior, fc.Font, options);
                        break;
                    }
                    case "greaterthan":
                    case "lessthan":
                    case "equal":
                    case "between":
                    {
                        var op = cfType switch
                        {
                            "greaterthan" => Excel.XlFormatConditionOperator.xlGreater,
                            "lessthan" => Excel.XlFormatConditionOperator.xlLess,
                            "equal" => Excel.XlFormatConditionOperator.xlEqual,
                            _ => Excel.XlFormatConditionOperator.xlBetween
                        };
                        var val1 = string.IsNullOrWhiteSpace(f1) ? "0" : f1;
                        var fc = cfType == "between"
                            ? (Excel.FormatCondition)fcs.Add(Excel.XlFormatConditionType.xlCellValue, op, val1, string.IsNullOrWhiteSpace(f2) ? "100" : f2)
                            : (Excel.FormatCondition)fcs.Add(Excel.XlFormatConditionType.xlCellValue, op, val1, Type.Missing);
                        created = fc;
                        ApplyConditionalColors(fc.Interior, fc.Font, options);
                        break;
                    }

                    case "textcontains":
                    {
                        if (string.IsNullOrWhiteSpace(options.ConditionalFormula1))
                        {
                            throw new ArgumentException("Thiếu conditionalFormula1 cho textContains.");
                        }
                        var fc = (Excel.FormatCondition)fcs.Add(
                            Excel.XlFormatConditionType.xlTextString,
                            Type.Missing,
                            Type.Missing,
                            Type.Missing,
                            f1,
                            Excel.XlContainsOperator.xlContains,
                            Type.Missing,
                            Type.Missing);
                        created = fc;
                        ApplyConditionalColors(fc.Interior, fc.Font, options);
                        break;
                    }

                    case "duplicatevalues":
                    {
                        var uv = (Excel.UniqueValues)fcs.AddUniqueValues();
                        created = uv;
                        uv.DupeUnique = Excel.XlDupeUnique.xlDuplicate;
                        ApplyConditionalColors(uv.Interior, uv.Font, options);
                        break;
                    }

                    case "top":
                    case "top10":
                    case "bottom":
                    {
                        var top10 = (Excel.Top10)fcs.AddTop10();
                        created = top10;
                        top10.TopBottom = cfType == "bottom" ? Excel.XlTopBottom.xlTop10Bottom : Excel.XlTopBottom.xlTop10Top;
                        if (int.TryParse(f1, out var rank) && rank > 0)
                        {
                            top10.Rank = rank;
                        }
                        ApplyConditionalColors(top10.Interior, top10.Font, options);
                        break;
                    }

                    case "databar":
                    {
                        var db = (Excel.Databar)fcs.AddDatabar();
                        created = db;
                        if (!string.IsNullOrWhiteSpace(options.ConditionalFillColor))
                        {
                            Excel.FormatColor? barColor = null;
                            try
                            {
                                barColor = db.BarColor as Excel.FormatColor;
                                if (barColor != null)
                                {
                                    barColor.Color = ColorTranslator.ToOle(ParseColor(options.ConditionalFillColor!, Color.FromArgb(99, 142, 198)));
                                }
                            }
                            finally
                            {
                                ReleaseComSafe(barColor);
                            }
                        }
                        break;
                    }

                    case "colorscale":
                    {
                        created = fcs.AddColorScale(3);
                        break;
                    }

                    case "clear":
                    {
                        fcs.Delete();
                        return;
                    }

                    default:
                        throw new InvalidOperationException($"ConditionalFormatType '{options.ConditionalFormatType}' không được hỗ trợ.");
                }
            }
            finally
            {
                ReleaseComSafe(created);
                ReleaseComSafe(fcs);
            }
        }

        private static void ApplyConditionalColors(Excel.Interior interior, Excel.Font font, ExcelFormatOptions options)
        {
            try
            {
                if (!string.IsNullOrWhiteSpace(options.ConditionalFillColor))
                {
                    interior.Color = ColorTranslator.ToOle(ParseColor(options.ConditionalFillColor!, Color.LightYellow));
                }
                if (!string.IsNullOrWhiteSpace(options.ConditionalFontColor))
                {
                    font.Color = ColorTranslator.ToOle(ParseColor(options.ConditionalFontColor!, Color.DarkRed));
                }
            }
            finally
            {
                ReleaseComSafe(font);
                ReleaseComSafe(interior);
            }
        }

        private (Excel.Worksheet Sheet, int StartRow, int Count) ResolveRowSpan(Excel.Workbook wb, ExcelStructureRequest request)
        {
            Excel.Worksheet sheet;
            Excel.Range? range = null;
            try
            {
                if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                {
                    (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                    var startRow = request.StartIndex ?? range.Row;
                    var count = Math.Max(1, request.Count ?? range.Rows.Count);
                    return (sheet, Math.Max(1, startRow), count);
                }

                sheet = ResolveWorksheet(wb, request.SheetName);
                var defaultRow = (_app.Selection is Excel.Range sel && string.Equals(sel.Worksheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                    ? sel.Row
                    : 1;
                return (sheet, Math.Max(1, request.StartIndex ?? defaultRow), Math.Max(1, request.Count ?? 1));
            }
            finally
            {
                ReleaseComSafe(range);
            }
        }

        private (Excel.Worksheet Sheet, int StartCol, int Count) ResolveColSpan(Excel.Workbook wb, ExcelStructureRequest request)
        {
            Excel.Worksheet sheet;
            Excel.Range? range = null;
            try
            {
                if (!string.IsNullOrWhiteSpace(request.TargetAddress))
                {
                    (sheet, range) = ResolveTargetRange(wb, request.TargetAddress, request.SheetName);
                    var startCol = request.StartIndex ?? range.Column;
                    var count = Math.Max(1, request.Count ?? range.Columns.Count);
                    return (sheet, Math.Max(1, startCol), count);
                }

                sheet = ResolveWorksheet(wb, request.SheetName);
                var defaultCol = (_app.Selection is Excel.Range sel && string.Equals(sel.Worksheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase))
                    ? sel.Column
                    : 1;
                return (sheet, Math.Max(1, request.StartIndex ?? defaultCol), Math.Max(1, request.Count ?? 1));
            }
            finally
            {
                ReleaseComSafe(range);
            }
        }

        private static int CountVisibleSheets(Excel.Sheets sheets, Excel.Worksheet? keepAlive = null)
        {
            var visible = 0;
            foreach (Excel.Worksheet sh in sheets)
            {
                try
                {
                    if (sh.Visible == Excel.XlSheetVisibility.xlSheetVisible) visible++;
                }
                finally
                {
                    ReleaseComIfNotSame(sh, keepAlive);
                }
            }
            return visible;
        }

        private static int ResolveColumnIndexInRange(Excel.Worksheet sheet, Excel.Range range, string columnSpec, bool hasHeaders)
        {
            var spec = (columnSpec ?? string.Empty).Trim();
            if (string.IsNullOrEmpty(spec))
            {
                throw new InvalidOperationException("Tên hoặc chữ cái cột không được để trống.");
            }

            if (hasHeaders)
            {
                Excel.Range? headerRow = null;
                try
                {
                    headerRow = (Excel.Range)range.Rows[1];
                    var headers = ToStringMatrix(SafeGetRangeProperty(() => headerRow.Value2));
                    if (headers.Count > 0)
                    {
                        for (var c = 0; c < headers[0].Count; c++)
                        {
                            if (string.Equals(headers[0][c].Trim(), spec, StringComparison.OrdinalIgnoreCase))
                            {
                                return range.Column + c;
                            }
                        }
                    }
                }
                finally
                {
                    ReleaseComSafe(headerRow);
                }
            }

            var colMatch = Regex.Match(spec, @"^(?:([A-Za-z]{1,3})|\$?([A-Za-z]{1,3})\$?\d+)$");
            if (colMatch.Success)
            {
                var colLetters = colMatch.Groups[1].Success ? colMatch.Groups[1].Value : colMatch.Groups[2].Value;
                var absCol = WorkbookScanAnalyzer.LetterToColIndex(colLetters) + 1;
                var relCol = absCol - range.Column + 1;
                if (relCol < 1 || relCol > range.Columns.Count)
                {
                    throw new ArgumentException($"Cột '{columnSpec}' nằm ngoài phạm vi vùng '{sheet.Name}!{range.Address[false, false]}'.");
                }
                return absCol;
            }

            if (int.TryParse(spec, out var colNum) && colNum >= 1)
            {
                if (colNum >= range.Column && colNum < range.Column + range.Columns.Count)
                {
                    return colNum;
                }
                if (colNum <= range.Columns.Count)
                {
                    return range.Column + colNum - 1;
                }
            }

            throw new InvalidOperationException($"Không tìm thấy cột '{columnSpec}' trong vùng '{sheet.Name}!{range.Address[false, false]}'.");
        }

        private static int CountNonEmptyRows(Excel.Range range)
        {
            var vals = ToObjectMatrix(SafeGetRangeProperty(() => range.Value2));
            var count = 0;
            foreach (var row in vals)
            {
                if (row.Any(cell => cell != null && !string.IsNullOrWhiteSpace(Convert.ToString(cell))))
                {
                    count++;
                }
            }
            return count;
        }

        private static int CountTextMatchesInRange(Excel.Range range, string findText, bool matchCase, bool matchEntireCell)
        {
            var matrix = ToStringMatrix(SafeGetRangeProperty(() => range.Value2));
            var cmp = matchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
            var matches = 0;
            foreach (var row in matrix)
            {
                foreach (var cell in row)
                {
                    if (string.IsNullOrEmpty(cell)) continue;
                    var isMatch = matchEntireCell
                        ? string.Equals(cell, findText, cmp)
                        : cell.IndexOf(findText, cmp) >= 0;
                    if (isMatch) matches++;
                }
            }
            return matches;
        }

        private static bool TryParseExcelChartType(string? raw, out Excel.XlChartType chartType, out bool isCombo)
        {
            isCombo = false;
            switch ((raw ?? "column").Trim().ToLowerInvariant())
            {
                case "column":
                    chartType = Excel.XlChartType.xlColumnClustered;
                    return true;
                case "bar":
                    chartType = Excel.XlChartType.xlBarClustered;
                    return true;
                case "line":
                    chartType = Excel.XlChartType.xlLine;
                    return true;
                case "pie":
                    chartType = Excel.XlChartType.xlPie;
                    return true;
                case "area":
                    chartType = Excel.XlChartType.xlArea;
                    return true;
                case "scatter":
                    chartType = Excel.XlChartType.xlXYScatter;
                    return true;
                case "doughnut":
                    chartType = Excel.XlChartType.xlDoughnut;
                    return true;
                case "combo":
                    chartType = Excel.XlChartType.xlColumnClustered;
                    isCombo = true;
                    return true;
                default:
                    chartType = Excel.XlChartType.xlColumnClustered;
                    return false;
            }
        }

        public Task<HostActionResult> ReconcileAsync(
            ExcelReconciliationSource left, ExcelReconciliationSource right, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var workbook = EnsureWorkbookOpen();
            var leftResult = ReadReconciliationSource(workbook, left, ct);
            var rightResult = ReadReconciliationSource(workbook, right, ct);
            return new HostActionResult
            {
                Success = true,
                Host = "excel",
                Action = "reconcile_excel_tables",
                Message = "Đã đối chiếu hai nguồn. Kiểm tra trường verified và các sai lệch trước khi kết luận.",
                Details = ExcelReconciliationSide.Compare(leftResult, rightResult, !string.IsNullOrEmpty(left.AmountColumn))
            };
        }, ct);

        private ExcelReconciliationSide ReadReconciliationSource(
            Excel.Workbook workbook, ExcelReconciliationSource source, CancellationToken ct)
        {
            if (!string.IsNullOrEmpty(source.WorkbookId) && source.WorkbookId != AgentWorkbookKey(workbook))
            {
                var openBooks = _app.Workbooks;
                try
                {
                    for (var index = 1; index <= openBooks.Count; index++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var candidate = openBooks[index];
                        try
                        {
                            if (!candidate.IsAddin && AgentWorkbookKey(candidate) == source.WorkbookId)
                                return ReadReconciliationRange(candidate, source, ct);
                        }
                        finally { ReleaseFillCom(candidate); }
                    }
                    throw new InvalidOperationException("Workbook nguồn đã đóng hoặc đổi định danh. Liệt kê lại workbook.");
                }
                finally { ReleaseFillCom(openBooks); }
            }
            return ReadReconciliationRange(workbook, source, ct);
        }

        private ExcelReconciliationSide ReadReconciliationRange(
            Excel.Workbook workbook, ExcelReconciliationSource source, CancellationToken ct)
        {
            Excel.Worksheet? sheet = null;
            Excel.Range? range = null;
            Excel.Range? rows = null;
            Excel.Range? columns = null;
            Excel.Range? cells = null;
            try
            {
                if (!string.IsNullOrEmpty(source.TableName))
                    range = FindListObjectRange(workbook, source.TableName!, null, excludeTotals: true);
                else
                {
                    if (!Regex.IsMatch(source.Address ?? string.Empty, @"^\$?[A-Za-z]{1,3}\$?[1-9]\d*(?::\$?[A-Za-z]{1,3}\$?[1-9]\d*)?$"))
                        throw new ArgumentException("Vùng đối chiếu phải là địa chỉ A1 hình chữ nhật trên sheet đã chọn.");
                    sheet = ResolveWorksheet(workbook, source.SheetName);
                    range = sheet.Range[source.Address];
                }

                if (range == null) throw new ArgumentException($"Không tìm thấy bảng {source.TableName}.");
                rows = range.Rows;
                columns = range.Columns;
                var rowCount = rows.Count;
                var columnCount = columns.Count;
                if ((long)rowCount * columnCount > 500000)
                    throw new ArgumentException("Mỗi vùng đối chiếu hỗ trợ tối đa 500.000 ô.");

                var raw = range.Value2;
                var matrix = raw as Array;
                var firstRow = matrix?.GetLowerBound(0) ?? 0;
                var firstColumn = matrix?.GetLowerBound(1) ?? 0;
                object? ValueAt(int row, int column) =>
                    matrix == null ? raw : matrix.GetValue(firstRow + row - 1, firstColumn + column - 1);

                int FindColumn(string name)
                {
                    var index = 0;
                    for (var column = 1; column <= columnCount; column++)
                    {
                        if (!string.Equals((ValueAt(1, column) as string)?.Trim(), name, StringComparison.OrdinalIgnoreCase))
                            continue;
                        if (index != 0) throw new ArgumentException($"Tiêu đề cột bị trùng: {name}.");
                        index = column;
                    }
                    return index != 0 ? index : throw new ArgumentException($"Không tìm thấy cột {name}.");
                }

                var keyColumn = FindColumn(source.KeyColumn);
                var amountColumn = string.IsNullOrEmpty(source.AmountColumn) ? 0 : FindColumn(source.AmountColumn!);
                var result = new ExcelReconciliationSide();
                var keyColumnName = ReconciliationColumnName(range.Column + keyColumn - 1);
                var amountColumnName = amountColumn == 0 ? null : ReconciliationColumnName(range.Column + amountColumn - 1);
                var headerRow = range.Row;
                cells = range.Cells;
                for (var row = 2; row <= rowCount; row++)
                {
                    ct.ThrowIfCancellationRequested();
                    var value = ValueAt(row, keyColumn);
                    var key = value == null ? string.Empty : value as string;
                    if (value is double number)
                    {
                        Excel.Range? cell = null;
                        try
                        {
                            cell = (Excel.Range)cells[row, keyColumn];
                            var format = cell.NumberFormat as string;
                            key = format != null && Regex.IsMatch(format, "^0+$")
                                ? number.ToString(format, System.Globalization.CultureInfo.InvariantCulture)
                                : number.ToString("G17", System.Globalization.CultureInfo.InvariantCulture);
                        }
                        finally { ReleaseComIfNotSame(cell, cells, range); }
                    }
                    var sheetRow = headerRow + row - 1;
                    result.Add(key, keyColumnName + sheetRow,
                        amountColumnName == null ? null : amountColumnName + sheetRow,
                        amountColumn == 0 ? null : ValueAt(row, amountColumn));
                }
                return result;
            }
            finally
            {
                ReleaseFillCom(cells);
                ReleaseFillCom(rows);
                ReleaseFillCom(columns);
                ReleaseFillCom(range);
                ReleaseFillCom(sheet);
            }
        }

        private static string ReconciliationColumnName(int column)
        {
            var result = string.Empty;
            while (column > 0)
            {
                column--;
                result = (char)('A' + column % 26) + result;
                column /= 26;
            }
            return result;
        }

        private Excel.Range? FindListObjectRange(Excel.Workbook wb, string tableName, string? preferredSheetName, bool excludeTotals = false)
        {
            Excel.Sheets? sheets = null;
            try
            {
                if (!string.IsNullOrWhiteSpace(preferredSheetName))
                {
                    var sh = ResolveWorksheet(wb, preferredSheetName);
                    try
                    {
                        var found = FindListObjectOnSheet(sh, tableName, excludeTotals);
                        if (found != null) return found;
                    }
                    finally
                    {
                        ReleaseComSafe(sh);
                    }
                }

                sheets = wb.Worksheets;
                foreach (Excel.Worksheet sh in sheets)
                {
                    try
                    {
                        var found = FindListObjectOnSheet(sh, tableName, excludeTotals);
                        if (found != null) return found;
                    }
                    finally
                    {
                        ReleaseComSafe(sh);
                    }
                }
            }
            finally
            {
                ReleaseComSafe(sheets);
            }
            return null;
        }

        private static Excel.Range? FindListObjectOnSheet(Excel.Worksheet sh, string tableName, bool excludeTotals)
        {
            Excel.ListObjects? los = null;
            try
            {
                los = sh.ListObjects;
                for (var i = 1; i <= los.Count; i++)
                {
                    Excel.ListObject? lo = null;
                    try
                    {
                        lo = los[i];
                        if (string.Equals(lo.Name, tableName, StringComparison.OrdinalIgnoreCase))
                        {
                            if (!excludeTotals || !lo.ShowTotals) return lo.Range;
                            var fullRange = lo.Range;
                            Excel.Range? fullRows = null;
                            Excel.Range? dataRange = null;
                            try
                            {
                                fullRows = fullRange.Rows;
                                dataRange = fullRange.Resize[fullRows.Count - 1, Type.Missing];
                                return dataRange;
                            }
                            finally
                            {
                                ReleaseComIfNotSame(fullRows, dataRange, fullRange);
                                ReleaseComIfNotSame(fullRange, dataRange);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(lo);
                    }
                }
            }
            finally
            {
                ReleaseComSafe(los);
            }
            return null;
        }

        private Excel.Worksheet? FindWorksheetOptional(Excel.Workbook wb, string sheetName)
        {
            Excel.Sheets? sheets = null;
            try
            {
                sheets = wb.Worksheets;
                foreach (Excel.Worksheet sh in sheets)
                {
                    if (string.Equals(sh.Name, sheetName, StringComparison.OrdinalIgnoreCase))
                    {
                        return sh;
                    }
                    ReleaseComSafe(sh);
                }
            }
            finally
            {
                ReleaseComSafe(sheets);
            }
            return null;
        }

        private static void AssignPivotOrientationFields(
            Excel.PivotTable pivotTable,
            List<string>? fieldNames,
            Excel.XlPivotFieldOrientation orientation,
            CancellationToken ct)
        {
            if (fieldNames == null) return;
            var pos = 1;
            foreach (var fieldName in fieldNames)
            {
                ct.ThrowIfCancellationRequested();
                if (string.IsNullOrWhiteSpace(fieldName)) continue;
                Excel.PivotField? pf = null;
                try
                {
                    pf = (Excel.PivotField)pivotTable.PivotFields(fieldName.Trim());
                    pf.Orientation = orientation;
                    pf.Position = pos++;
                }
                finally
                {
                    ReleaseComSafe(pf);
                }
            }
        }

        private static Excel.XlConsolidationFunction ParsePivotFunction(string? func)
        {
            return (func ?? "sum").Trim().ToLowerInvariant() switch
            {
                "sum" => Excel.XlConsolidationFunction.xlSum,
                "count" => Excel.XlConsolidationFunction.xlCount,
                "average" or "avg" => Excel.XlConsolidationFunction.xlAverage,
                "max" => Excel.XlConsolidationFunction.xlMax,
                "min" => Excel.XlConsolidationFunction.xlMin,
                "product" => Excel.XlConsolidationFunction.xlProduct,
                _ => Excel.XlConsolidationFunction.xlSum
            };
        }

        private HostActionResult ExecuteInsertExcelShape(Excel.Workbook wb, Excel.Worksheet sheet, ExcelManageShapesRequest request)
        {
            var kind = (request.ShapeType ?? "rectangle").Trim().ToLowerInvariant();
            var (leftPts, topPts) = ResolveShapePositionPts(wb, sheet, request.TargetCell, request.LeftCm, request.TopCm);
            var widthPts = (float)CmToPoints(request.WidthCm ?? 5.0);
            var heightPts = (float)CmToPoints(request.HeightCm ?? 2.5);

            Excel.Shapes? shapes = null;
            Excel.Shape? shape = null;
            try
            {
                shapes = sheet.Shapes;
                var isLine = kind == "line" || kind == "connector";
                if (kind == "textbox" || kind == "text_box")
                {
                    shape = shapes.AddTextbox(Office.MsoTextOrientation.msoTextOrientationHorizontal, leftPts, topPts, widthPts, heightPts);
                }
                else if (isLine)
                {
                    var endLeft = request.EndLeftCm.HasValue ? (float)CmToPoints(request.EndLeftCm.Value) : leftPts + widthPts;
                    var endTop = request.EndTopCm.HasValue ? (float)CmToPoints(request.EndTopCm.Value) : topPts;
                    shape = shapes.AddLine(leftPts, topPts, endLeft, endTop);
                }
                else
                {
                    if (!TryParseAutoShapeType(kind, out var autoType))
                    {
                        return FailExcel("manage_excel_shapes", $"ShapeType '{request.ShapeType}' không được hỗ trợ.");
                    }
                    shape = shapes.AddShape(autoType, leftPts, topPts, widthPts, heightPts);
                }

                if (!string.IsNullOrWhiteSpace(request.ShapeName))
                {
                    try { shape.Name = request.ShapeName!.Trim(); } catch { }
                }

                if (!isLine)
                {
                    ApplyExcelShapeTextAndStyle(shape, request.Text, request.FillHex, request.LineHex, request.FontColorHex, request.FontSize);
                }
                else if (!string.IsNullOrWhiteSpace(request.LineHex))
                {
                    ApplyExcelShapeLine(shape, request.LineHex!);
                }

                var createdName = SafeGet(() => shape.Name, kind);
                return OkExcel("manage_excel_shapes", $"Đã chèn Shape '{createdName}' trên '{sheet.Name}'.", new { sheetName = sheet.Name, shapeName = createdName });
            }
            finally
            {
                ReleaseComSafe(shape);
                ReleaseComSafe(shapes);
            }
        }

        private HostActionResult ExecuteInsertExcelImage(Excel.Workbook wb, Excel.Worksheet sheet, ExcelManageShapesRequest request)
        {
            string imgPath;
            string? tempImgPath = null;

            if (!string.IsNullOrWhiteSpace(request.ImagePath))
            {
                var pathCheck = WordPathGuard.ValidateSafeInputPath(
                    request.ImagePath,
                    GetWorkbookDir(wb),
                    Environment.CurrentDirectory,
                    ".png", ".jpg", ".jpeg", ".bmp", ".gif");
                if (!pathCheck.IsValid)
                {
                    return FailExcel("manage_excel_shapes", pathCheck.Error ?? "Đường dẫn ảnh không hợp lệ.");
                }
                imgPath = pathCheck.FullPath;
            }
            else if (!string.IsNullOrWhiteSpace(request.Base64Image))
            {
                var rawB64 = request.Base64Image!.Trim();
                var cleanB64 = Regex.Replace(rawB64, "^data:[^;]+;base64,", string.Empty, RegexOptions.IgnoreCase);
                byte[] imgBytes;
                try
                {
                    imgBytes = Convert.FromBase64String(cleanB64);
                }
                catch (FormatException ex)
                {
                    return FailExcel("manage_excel_shapes", $"Dữ liệu ảnh base64 không hợp lệ: {ex.Message}");
                }

                var ext = DetectImageExtensionFromDataUri(rawB64);
                tempImgPath = OfficeRuntimeFiles.CreateTemporaryPath(ext);
                File.WriteAllBytes(tempImgPath, imgBytes);
                imgPath = tempImgPath;
            }
            else
            {
                return FailExcel("manage_excel_shapes", "Cần truyền base64Image hoặc imagePath cho insertImage.");
            }

            Excel.Shapes? shapes = null;
            Excel.Shape? picture = null;
            try
            {
                var (leftPts, topPts) = ResolveShapePositionPts(wb, sheet, request.TargetCell, request.LeftCm, request.TopCm);
                var hasBothDims = request.WidthCm.HasValue && request.WidthCm.Value > 0 && request.HeightCm.HasValue && request.HeightCm.Value > 0;
                var initWidth = hasBothDims ? (float)CmToPoints(request.WidthCm!.Value) : -1f;
                var initHeight = hasBothDims ? (float)CmToPoints(request.HeightCm!.Value) : -1f;

                shapes = sheet.Shapes;
                picture = shapes.AddPicture(
                    imgPath,
                    Office.MsoTriState.msoFalse,
                    Office.MsoTriState.msoTrue,
                    leftPts,
                    topPts,
                    initWidth,
                    initHeight);

                picture.LockAspectRatio = request.LockAspectRatio
                    ? Office.MsoTriState.msoTrue
                    : Office.MsoTriState.msoFalse;

                if (!hasBothDims)
                {
                    if (request.WidthCm.HasValue && request.WidthCm.Value > 0)
                    {
                        picture.Width = (float)CmToPoints(request.WidthCm.Value);
                    }
                    if (request.HeightCm.HasValue && request.HeightCm.Value > 0)
                    {
                        picture.Height = (float)CmToPoints(request.HeightCm.Value);
                    }
                }

                if (!string.IsNullOrWhiteSpace(request.ShapeName))
                {
                    try { picture.Name = request.ShapeName!.Trim(); } catch { }
                }

                var picName = SafeGet(() => picture.Name, "Picture");
                return OkExcel("manage_excel_shapes", $"Đã chèn hình ảnh '{picName}' vào '{sheet.Name}'.", new { sheetName = sheet.Name, shapeName = picName });
            }
            finally
            {
                ReleaseComSafe(picture);
                ReleaseComSafe(shapes);
                if (!string.IsNullOrEmpty(tempImgPath))
                {
                    TryDeleteFile(tempImgPath!);
                }
            }
        }

        private HostActionResult ExecuteUpdateExcelShapes(Excel.Worksheet sheet, ExcelManageShapesRequest request, CancellationToken ct)
        {
            var updatedNames = new List<string>();
            if (request.Updates != null && request.Updates.Count > 0)
            {
                foreach (var item in request.Updates)
                {
                    ct.ThrowIfCancellationRequested();
                    if (item == null) continue;
                    var shape = ResolveExcelShape(sheet, item.ShapeIndex, item.ShapeName, out var err);
                    if (shape == null) return FailExcel("manage_excel_shapes", err!);
                    try
                    {
                        ApplyExcelShapeUpdateItem(shape, item);
                        updatedNames.Add(SafeGet(() => shape.Name, $"#{item.ShapeIndex}"));
                    }
                    finally
                    {
                        ReleaseComSafe(shape);
                    }
                }
                return OkExcel("manage_excel_shapes", $"Đã cập nhật {updatedNames.Count} Shape trên '{sheet.Name}'.", new { sheetName = sheet.Name, updatedCount = updatedNames.Count, updatedShapes = updatedNames });
            }

            var target = ResolveExcelShape(sheet, request.ShapeIndex, request.ShapeName, out var resolveErr);
            if (target == null) return FailExcel("manage_excel_shapes", resolveErr!);
            try
            {
                ApplyExcelShapeUpdateItem(target, new ExcelShapeUpdateItem
                {
                    ShapeIndex = request.ShapeIndex,
                    ShapeName = request.ShapeName,
                    Text = request.Text,
                    LeftCm = request.LeftCm,
                    TopCm = request.TopCm,
                    WidthCm = request.WidthCm,
                    HeightCm = request.HeightCm,
                    FillHex = request.FillHex,
                    LineHex = request.LineHex,
                    FontColorHex = request.FontColorHex,
                    FontSize = request.FontSize
                });
                var name = SafeGet(() => target.Name, request.ShapeName ?? $"#{request.ShapeIndex}");
                return OkExcel("manage_excel_shapes", $"Đã cập nhật Shape '{name}' trên '{sheet.Name}'.", new { sheetName = sheet.Name, updatedCount = 1, updatedShapes = new[] { name } });
            }
            finally
            {
                ReleaseComSafe(target);
            }
        }

        private HostActionResult ExecuteDeleteExcelShapes(Excel.Worksheet sheet, ExcelManageShapesRequest request, CancellationToken ct)
        {
            Excel.Shapes? shapes = null;
            try
            {
                shapes = sheet.Shapes;
                var total = shapes.Count;
                var indices = new List<int>();

                if (request.ShapeIndices != null && request.ShapeIndices.Count > 0)
                {
                    foreach (var idx in request.ShapeIndices)
                    {
                        if (idx < 1 || idx > total)
                        {
                            return FailExcel("manage_excel_shapes", $"ShapeIndex {idx} không hợp lệ (1..{total}).");
                        }
                        if (!indices.Contains(idx)) indices.Add(idx);
                    }
                }
                else if (request.ShapeIndex.HasValue)
                {
                    if (request.ShapeIndex.Value < 1 || request.ShapeIndex.Value > total)
                    {
                        return FailExcel("manage_excel_shapes", $"ShapeIndex {request.ShapeIndex.Value} không hợp lệ (1..{total}).");
                    }
                    indices.Add(request.ShapeIndex.Value);
                }
                else if (!string.IsNullOrWhiteSpace(request.ShapeName))
                {
                    var targetName = request.ShapeName!.Trim();
                    for (var i = 1; i <= total; i++)
                    {
                        Excel.Shape? s = null;
                        try
                        {
                            s = shapes.Item(i);
                            if (string.Equals(SafeGet(() => s.Name, string.Empty), targetName, StringComparison.OrdinalIgnoreCase))
                            {
                                indices.Add(i);
                            }
                        }
                        finally
                        {
                            ReleaseComSafe(s);
                        }
                    }
                    if (indices.Count == 0)
                    {
                        return FailExcel("manage_excel_shapes", $"Không tìm thấy Shape có tên '{request.ShapeName}'.");
                    }
                }
                else
                {
                    for (var i = 1; i <= total; i++) indices.Add(i);
                }

                indices.Sort((a, b) => b.CompareTo(a));
                foreach (var idx in indices)
                {
                    ct.ThrowIfCancellationRequested();
                    Excel.Shape? s = null;
                    try
                    {
                        s = shapes.Item(idx);
                        s.Delete();
                    }
                    finally
                    {
                        ReleaseComSafe(s);
                    }
                }

                return OkExcel("manage_excel_shapes", $"Đã xóa {indices.Count} Shape trên '{sheet.Name}'.", new { sheetName = sheet.Name, deletedCount = indices.Count });
            }
            finally
            {
                ReleaseComSafe(shapes);
            }
        }

        private (float LeftPts, float TopPts) ResolveShapePositionPts(Excel.Workbook wb, Excel.Worksheet sheet, string? targetCell, double? leftCm, double? topCm)
        {
            if (!string.IsNullOrWhiteSpace(targetCell))
            {
                Excel.Worksheet? cellSheet = null;
                Excel.Range? cell = null;
                try
                {
                    (cellSheet, cell) = ResolveTargetRange(wb, targetCell, sheet.Name);
                    return ((float)Convert.ToDouble(cell.Left), (float)Convert.ToDouble(cell.Top));
                }
                finally
                {
                    ReleaseComSafe(cell);
                    ReleaseComIfNotSame(cellSheet, sheet);
                }
            }
            return ((float)CmToPoints(leftCm ?? 2.0), (float)CmToPoints(topCm ?? 2.0));
        }

        private static Excel.Shape? ResolveExcelShape(Excel.Worksheet sheet, int? shapeIndex, string? shapeName, out string? error)
        {
            Excel.Shapes? shapes = null;
            try
            {
                shapes = sheet.Shapes;
                var total = shapes.Count;
                if (shapeIndex.HasValue)
                {
                    if (shapeIndex.Value < 1 || shapeIndex.Value > total)
                    {
                        error = $"ShapeIndex {shapeIndex.Value} không hợp lệ (1..{total}).";
                        return null;
                    }
                    error = null;
                    return shapes.Item(shapeIndex.Value);
                }

                if (!string.IsNullOrWhiteSpace(shapeName))
                {
                    var targetName = shapeName!.Trim();
                    for (var i = 1; i <= total; i++)
                    {
                        var s = shapes.Item(i);
                        if (string.Equals(SafeGet(() => s.Name, string.Empty), targetName, StringComparison.OrdinalIgnoreCase))
                        {
                            error = null;
                            return s;
                        }
                        ReleaseComSafe(s);
                    }
                    error = $"Không tìm thấy Shape có tên '{shapeName}'.";
                    return null;
                }

                error = "Cần cung cấp shapeIndex hoặc shapeName.";
                return null;
            }
            finally
            {
                ReleaseComSafe(shapes);
            }
        }

        private void ApplyExcelShapeUpdateItem(Excel.Shape shape, ExcelShapeUpdateItem item)
        {
            if (item.LeftCm.HasValue)
            {
                try { shape.Left = (float)CmToPoints(item.LeftCm.Value); } catch { }
            }
            if (item.TopCm.HasValue)
            {
                try { shape.Top = (float)CmToPoints(item.TopCm.Value); } catch { }
            }
            if (item.WidthCm.HasValue && item.WidthCm.Value > 0)
            {
                try { shape.Width = (float)CmToPoints(item.WidthCm.Value); } catch { }
            }
            if (item.HeightCm.HasValue && item.HeightCm.Value > 0)
            {
                try { shape.Height = (float)CmToPoints(item.HeightCm.Value); } catch { }
            }

            var isLine = SafeGet(() => shape.Type == Office.MsoShapeType.msoLine, false);
            if (!isLine)
            {
                ApplyExcelShapeTextAndStyle(shape, item.Text, item.FillHex, item.LineHex, item.FontColorHex, item.FontSize);
            }
            else if (!string.IsNullOrWhiteSpace(item.LineHex))
            {
                ApplyExcelShapeLine(shape, item.LineHex!);
            }
        }

        private static void ApplyExcelShapeTextAndStyle(
            Excel.Shape shape,
            string? text,
            string? fillHex,
            string? lineHex,
            string? fontColorHex,
            double? fontSize)
        {
            if (text != null || !string.IsNullOrWhiteSpace(fontColorHex) || (fontSize.HasValue && fontSize.Value > 0))
            {
                try
                {
                    var tf2 = shape.TextFrame2;
                    var tr = tf2.TextRange;
                    if (text != null) tr.Text = text;
                    if (fontSize.HasValue && fontSize.Value > 0) tr.Font.Size = (float)fontSize.Value;
                    if (!string.IsNullOrWhiteSpace(fontColorHex))
                    {
                        tr.Font.Fill.Visible = Office.MsoTriState.msoTrue;
                        tr.Font.Fill.ForeColor.RGB = ColorTranslator.ToOle(ParseColor(fontColorHex!, Color.Black));
                    }
                }
                catch { }
            }

            if (!string.IsNullOrWhiteSpace(fillHex))
            {
                try
                {
                    var trim = fillHex!.Trim();
                    if (string.Equals(trim, "none", StringComparison.OrdinalIgnoreCase) ||
                        string.Equals(trim, "transparent", StringComparison.OrdinalIgnoreCase))
                    {
                        shape.Fill.Visible = Office.MsoTriState.msoFalse;
                    }
                    else
                    {
                        shape.Fill.Visible = Office.MsoTriState.msoTrue;
                        shape.Fill.ForeColor.RGB = ColorTranslator.ToOle(ParseColor(trim, Color.White));
                    }
                }
                catch { }
            }

            if (!string.IsNullOrWhiteSpace(lineHex))
            {
                ApplyExcelShapeLine(shape, lineHex!);
            }
        }

        private static void ApplyExcelShapeLine(Excel.Shape shape, string lineHex)
        {
            try
            {
                var trim = lineHex.Trim();
                if (string.Equals(trim, "none", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(trim, "transparent", StringComparison.OrdinalIgnoreCase))
                {
                    shape.Line.Visible = Office.MsoTriState.msoFalse;
                }
                else
                {
                    shape.Line.Visible = Office.MsoTriState.msoTrue;
                    shape.Line.ForeColor.RGB = ColorTranslator.ToOle(ParseColor(trim, Color.Black));
                }
            }
            catch { }
        }

        private static bool TryParseAutoShapeType(string kind, out Office.MsoAutoShapeType shapeType)
        {
            switch (kind)
            {
                case "rectangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeRectangle;
                    return true;
                case "roundedrectangle":
                case "rounded_rectangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeRoundedRectangle;
                    return true;
                case "oval":
                case "circle":
                case "ellipse":
                    shapeType = Office.MsoAutoShapeType.msoShapeOval;
                    return true;
                case "diamond":
                    shapeType = Office.MsoAutoShapeType.msoShapeDiamond;
                    return true;
                case "triangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeIsoscelesTriangle;
                    return true;
                case "rightarrow":
                case "right_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeRightArrow;
                    return true;
                case "leftarrow":
                case "left_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeLeftArrow;
                    return true;
                case "uparrow":
                case "up_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeUpArrow;
                    return true;
                case "downarrow":
                case "down_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeDownArrow;
                    return true;
                case "callout":
                    shapeType = Office.MsoAutoShapeType.msoShapeRoundedRectangularCallout;
                    return true;
                case "flowchartprocess":
                case "flowchart_process":
                    shapeType = Office.MsoAutoShapeType.msoShapeFlowchartProcess;
                    return true;
                case "flowchartdecision":
                case "flowchart_decision":
                    shapeType = Office.MsoAutoShapeType.msoShapeFlowchartDecision;
                    return true;
                default:
                    shapeType = Office.MsoAutoShapeType.msoShapeRectangle;
                    return false;
            }
        }

        private static Excel.XlPaperSize ParsePaperSize(string raw)
        {
            return raw.Trim().ToLowerInvariant() switch
            {
                "a4" => Excel.XlPaperSize.xlPaperA4,
                "a3" => Excel.XlPaperSize.xlPaperA3,
                "a5" => Excel.XlPaperSize.xlPaperA5,
                "letter" => Excel.XlPaperSize.xlPaperLetter,
                "legal" => Excel.XlPaperSize.xlPaperLegal,
                _ => throw new InvalidOperationException($"Khổ giấy '{raw}' không được hỗ trợ (A4, A3, A5, Letter, Legal).")
            };
        }

        private static string DetectImageExtensionFromDataUri(string raw)
        {
            if (raw.IndexOf("image/jpeg", StringComparison.OrdinalIgnoreCase) >= 0 ||
                raw.IndexOf("image/jpg", StringComparison.OrdinalIgnoreCase) >= 0) return ".jpg";
            if (raw.IndexOf("image/gif", StringComparison.OrdinalIgnoreCase) >= 0) return ".gif";
            if (raw.IndexOf("image/bmp", StringComparison.OrdinalIgnoreCase) >= 0) return ".bmp";
            return ".png";
        }

        private static void TryDeleteFile(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }

        private static string? GetWorkbookDir(Excel.Workbook wb)
        {
            try
            {
                return string.IsNullOrWhiteSpace(wb.Path) ? null : wb.Path;
            }
            catch
            {
                return null;
            }
        }

        private double CmToPoints(double cm)
        {
            try { return _app.CentimetersToPoints(cm); }
            catch { return cm * 72.0 / 2.54; }
        }

        private static double PointsToCentimeters(double points) =>
            Math.Round(points * 2.54 / 72.0, 2);

        private static HostActionResult OkExcel(string action, string message, object? details = null) => new HostActionResult
        {
            Success = true,
            Host = "excel",
            Action = action,
            Message = message,
            Details = details
        };

        private static HostActionResult FailExcel(string action, string error) => new HostActionResult
        {
            Success = false,
            Host = "excel",
            Action = action,
            Error = error
        };

        private static T SafeGet<T>(Func<T> getter, T fallback)
        {
            try { return getter(); }
            catch { return fallback; }
        }

        private void RestoreSingleSnapshotItem(Excel.Workbook wb, JsonElement item)
        {
            var type = item.TryGetProperty("type", out var tEl) ? (tEl.GetString() ?? string.Empty).Trim() : string.Empty;
            var sheetName = item.TryGetProperty("sheetName", out var sEl) ? sEl.GetString() : null;

            switch (type.ToLowerInvariant())
            {
                case "insertexcelcolumn":
                {
                    if (!item.TryGetProperty("insertedColumn", out var colEl) || !colEl.TryGetInt32(out var insertedCol) || insertedCol < 1)
                    {
                        return;
                    }

                    Excel.Worksheet? sheet = null;
                    Excel.Range? colRange = null;
                    try
                    {
                        sheet = ResolveWorksheet(wb, sheetName);
                        colRange = (Excel.Range)sheet.Columns[insertedCol];
                        colRange.Delete(Excel.XlDeleteShiftDirection.xlShiftToLeft);
                    }
                    finally
                    {
                        ReleaseComSafe(colRange);
                        ReleaseComSafe(sheet);
                    }
                    return;
                }

                case "deleterows":
                {
                    if (!item.TryGetProperty("startRow", out var srEl) || !srEl.TryGetInt32(out var startRow) || startRow < 1 ||
                        !item.TryGetProperty("count", out var cntEl) || !cntEl.TryGetInt32(out var count) || count < 1)
                    {
                        return;
                    }

                    var startCol = item.TryGetProperty("startCol", out var scEl) && scEl.TryGetInt32(out var parsedSc) && parsedSc >= 1
                        ? parsedSc
                        : 1;

                    Excel.Worksheet? sheet = null;
                    Excel.Range? rowRange = null;
                    Excel.Range? anchorCell = null;
                    try
                    {
                        sheet = ResolveWorksheet(wb, sheetName);
                        rowRange = sheet.Range[sheet.Rows[startRow], sheet.Rows[startRow + count - 1]];
                        rowRange.Insert(Excel.XlInsertShiftDirection.xlShiftDown, Type.Missing);
                        anchorCell = (Excel.Range)sheet.Cells[startRow, startCol];
                        RestoreRangeValuesAndFormats(anchorCell, item);
                    }
                    finally
                    {
                        ReleaseComSafe(anchorCell);
                        ReleaseComSafe(rowRange);
                        ReleaseComSafe(sheet);
                    }
                    return;
                }

                case "splitcolumn":
                {
                    Excel.Worksheet? sheet = null;
                    Excel.Range? delRange = null;
                    Excel.Range? target = null;
                    try
                    {
                        if (item.TryGetProperty("insertedStartCol", out var iscEl) && iscEl.TryGetInt32(out var insStart) && insStart >= 1 &&
                            item.TryGetProperty("insertedCount", out var icEl) && icEl.TryGetInt32(out var insCount) && insCount >= 1)
                        {
                            sheet = ResolveWorksheet(wb, sheetName);
                            delRange = sheet.Range[sheet.Columns[insStart], sheet.Columns[insStart + insCount - 1]];
                            delRange.Delete(Excel.XlDeleteShiftDirection.xlShiftToLeft);
                        }

                        var address = item.TryGetProperty("address", out var aEl) ? aEl.GetString() : null;
                        if (!string.IsNullOrWhiteSpace(address))
                        {
                            Excel.Worksheet? resolvedSheet = null;
                            try
                            {
                                (resolvedSheet, target) = ResolveTargetRange(wb, address, sheetName);
                                RestoreRangeValuesAndFormats(target, item);
                            }
                            finally
                            {
                                ReleaseComSafe(target);
                                ReleaseComIfNotSame(resolvedSheet, sheet);
                            }
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(delRange);
                        ReleaseComSafe(sheet);
                    }
                    return;
                }

                default:
                {
                    var address = item.TryGetProperty("address", out var aEl) ? aEl.GetString() : null;
                    if (string.IsNullOrWhiteSpace(address)) return;

                    Excel.Worksheet? sheet = null;
                    Excel.Range? target = null;
                    try
                    {
                        (sheet, target) = ResolveTargetRange(wb, address, sheetName);
                        RestoreRangeValuesAndFormats(target, item);
                    }
                    finally
                    {
                        ReleaseFillCom(target);
                        ReleaseFillCom(sheet);
                    }
                    return;
                }
            }
        }

        private static void RestoreRangeValuesAndFormats(Excel.Range anchorOrTarget, JsonElement item)
        {
            var hasValues = item.TryGetProperty("oldValues", out var valsEl) && valsEl.ValueKind == JsonValueKind.Array;
            var hasFormulas = item.TryGetProperty("oldFormulas", out var formulasEl) && formulasEl.ValueKind == JsonValueKind.Array;
            if (!hasValues && !hasFormulas) return;

            var primaryEl = hasValues ? valsEl : formulasEl;
            var rows = primaryEl.GetArrayLength();
            var cols = rows > 0 && primaryEl[0].ValueKind == JsonValueKind.Array ? primaryEl[0].GetArrayLength() : 0;
            if (rows == 0 || cols == 0) return;

            var arr = new object[rows, cols];
            for (var r = 0; r < rows; r++)
            {
                for (var c = 0; c < cols; c++)
                {
                    var value = hasValues && r < valsEl.GetArrayLength() &&
                        valsEl[r].ValueKind == JsonValueKind.Array && c < valsEl[r].GetArrayLength()
                        ? valsEl[r][c] : default;
                    if (hasFormulas && r < formulasEl.GetArrayLength() &&
                        formulasEl[r].ValueKind == JsonValueKind.Array && c < formulasEl[r].GetArrayLength())
                    {
                        var fStr = JsonElementToString(formulasEl[r][c]);
                        if (!string.IsNullOrEmpty(fStr) && fStr.StartsWith("=", StringComparison.Ordinal) &&
                            !(value.ValueKind == JsonValueKind.String && value.GetString() == fStr))
                        {
                            arr[r, c] = fStr;
                            continue;
                        }
                    }

                    arr[r, c] = value.ValueKind switch
                    {
                        JsonValueKind.Number => value.GetDouble(),
                        JsonValueKind.True => true,
                        JsonValueKind.False => false,
                        JsonValueKind.String => "'" + value.GetString(),
                        _ => null!
                    };
                }
            }

            Excel.Range? writeTarget = null;
            try
            {
                writeTarget = anchorOrTarget.Resize[rows, cols];
                if (item.TryGetProperty("blocks", out var written) && written.ValueKind == JsonValueKind.Array)
                {
                    foreach (var block in written.EnumerateArray())
                        WriteExcelBlock(writeTarget, new ExcelWriteBlock(block.GetProperty("Row").GetInt32(),
                            block.GetProperty("Column").GetInt32(), block.GetProperty("Rows").GetInt32(),
                            block.GetProperty("Columns").GetInt32()), arr, useFormula: true);
                }
                else if (arr.Length == 1) writeTarget.Formula = arr[0, 0];
                else writeTarget.Formula = arr;

                if (item.TryGetProperty("oldNumberFormats", out var fmtsEl) && fmtsEl.ValueKind == JsonValueKind.Array)
                {
                    string? firstFmt = null;
                    var allUniform = true;
                    for (var r = 0; r < rows && r < fmtsEl.GetArrayLength(); r++)
                    {
                        if (fmtsEl[r].ValueKind != JsonValueKind.Array) { allUniform = false; break; }
                        for (var c = 0; c < cols && c < fmtsEl[r].GetArrayLength(); c++)
                        {
                            var fmt = JsonElementToString(fmtsEl[r][c]);
                            if (firstFmt == null) firstFmt = fmt;
                            else if (!string.Equals(firstFmt, fmt, StringComparison.Ordinal))
                            {
                                allUniform = false;
                                break;
                            }
                        }
                        if (!allUniform) break;
                    }

                    if (allUniform && !string.IsNullOrEmpty(firstFmt))
                    {
                        try { writeTarget.NumberFormat = firstFmt; } catch { }
                    }
                    else
                    {
                        for (var r = 0; r < rows && r < fmtsEl.GetArrayLength(); r++)
                        {
                            if (fmtsEl[r].ValueKind != JsonValueKind.Array) continue;
                            for (var c = 0; c < cols && c < fmtsEl[r].GetArrayLength(); c++)
                            {
                                var fmt = JsonElementToString(fmtsEl[r][c]);
                                if (string.IsNullOrEmpty(fmt)) continue;
                                Excel.Range? cell = null;
                                try
                                {
                                    cell = (Excel.Range)writeTarget.Cells[r + 1, c + 1];
                                    cell.NumberFormat = fmt;
                                }
                                catch { }
                                finally
                                {
                                    ReleaseComIfNotSame(cell, writeTarget);
                                }
                            }
                        }
                    }
                }
            }
            finally
            {
                ReleaseComIfNotSame(writeTarget, anchorOrTarget);
            }
        }

        private static string JsonElementToString(JsonElement el) => el.ValueKind switch
        {
            JsonValueKind.Null or JsonValueKind.Undefined => string.Empty,
            JsonValueKind.String => el.GetString() ?? string.Empty,
            _ => el.ToString()
        };

        private static byte[] ReadFileBytesShared(string path)
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            return ms.ToArray();
        }

        private static string ReadFileTextShared(string path)
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var reader = new StreamReader(fs, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return reader.ReadToEnd();
        }

        private static bool IsDateNumberFormat(string? numberFormat)
        {
            if (string.IsNullOrWhiteSpace(numberFormat)) return false;
            var trimmed = numberFormat!.Trim();
            if (string.Equals(trimmed, "General", StringComparison.OrdinalIgnoreCase) || trimmed == "@")
            {
                return false;
            }

            var sb = new StringBuilder(trimmed.Length);
            var inQuotes = false;
            var inBrackets = false;
            for (var i = 0; i < trimmed.Length; i++)
            {
                var ch = trimmed[i];
                if (inQuotes)
                {
                    if (ch == '"') inQuotes = false;
                    continue;
                }
                if (inBrackets)
                {
                    if (ch == ']') inBrackets = false;
                    continue;
                }
                if (ch == '"') { inQuotes = true; continue; }
                if (ch == '[') { inBrackets = true; continue; }
                if (ch == '\\') { i++; continue; }
                sb.Append(ch);
            }

            var cleaned = sb.ToString();
            var hasDateToken = false;
            foreach (var ch in cleaned)
            {
                var lower = char.ToLowerInvariant(ch);
                if (lower == 'y' || lower == 'd')
                {
                    hasDateToken = true;
                    break;
                }
            }
            return hasDateToken;
        }

        private static bool HasAnyFormula(List<List<string>> formulas)
        {
            foreach (var row in formulas)
            {
                foreach (var cell in row)
                {
                    if (!string.IsNullOrEmpty(cell) && cell.StartsWith("=", StringComparison.Ordinal))
                    {
                        return true;
                    }
                }
            }
            return false;
        }

        private static void WriteMatrixToRange(Excel.Range target, object[,] matrix, int rows, int cols)
        {
            if (rows == 1 && cols == 1)
            {
                target.Value2 = matrix[0, 0];
            }
            else
            {
                target.Value2 = matrix;
            }
        }

        private static (Excel.Worksheet Sheet, bool CreatedNew) ResolveOrCreateWorksheet(Excel.Workbook wb, string sheetName)
        {
            var target = sheetName.Trim();
            Excel.Sheets? worksheets = null;
            try
            {
                worksheets = wb.Worksheets;
                foreach (Excel.Worksheet sh in worksheets)
                {
                    if (string.Equals(sh.Name, target, StringComparison.OrdinalIgnoreCase))
                    {
                        return (sh, false);
                    }
                    ReleaseComSafe(sh);
                }

                var last = worksheets[worksheets.Count];
                var created = (Excel.Worksheet)worksheets.Add(After: last);
                ReleaseComSafe(last);
                created.Name = target;
                return (created, true);
            }
            finally
            {
                ReleaseComSafe(worksheets);
            }
        }

        private void RemoveCustomXmlSettingInternal(string key)
        {
            var toDelete = new List<Office.CustomXMLPart>();
            foreach (Office.CustomXMLPart part in _app.ActiveWorkbook.CustomXMLParts)
            {
                if (!string.Equals(part.NamespaceURI, SettingsXmlNamespace, StringComparison.Ordinal)) continue;
                try
                {
                    var xdoc = XDocument.Parse(part.XML);
                    var storedKey = xdoc.Root?.Attribute("key")?.Value;
                    if (string.Equals(storedKey, key, StringComparison.Ordinal) ||
                        (OfficePaneBoundary.IsLegacyChatKey(key) && OfficePaneBoundary.IsLegacyChatKey(storedKey)))
                    {
                        toDelete.Add(part);
                    }
                }
                catch { }
            }
            foreach (var part in toDelete) part.Delete();
        }

        private Excel.Workbook EnsureWorkbookOpen()
        {
            if (!IsExpectedExcelTargetActive()) throw new ExcelTargetChangedException();
            if (ExcelWriteScope.Current != null && !ExcelReadyForWrite()) throw new InvalidOperationException(ExcelBusyMessage);
            if (_app.ActiveWorkbook == null)
            {
                throw new InvalidOperationException("Chưa có Workbook Excel nào đang mở.");
            }
            var workbook = _app.ActiveWorkbook;
            if (ExcelWriteScope.Current != null && workbook.ReadOnly)
                throw new InvalidOperationException("Sổ Excel chỉ đọc. Hãy mở một bản có quyền ghi.");
            return workbook;
        }

        private Excel.Worksheet ResolveWorksheet(Excel.Workbook wb, string? sheetName)
        {
            var expected = ExcelWriteScope.Current?.Target;
            if (expected != null && !string.IsNullOrWhiteSpace(sheetName) &&
                !string.Equals(expected.SheetName, sheetName!.Trim(), StringComparison.OrdinalIgnoreCase))
                throw new ExcelTargetChangedException();
            if (string.IsNullOrWhiteSpace(sheetName))
            {
                return (Excel.Worksheet)wb.ActiveSheet;
            }
            var target = sheetName!.Trim();
            foreach (Excel.Worksheet sh in wb.Worksheets)
            {
                if (string.Equals(sh.Name, target, StringComparison.OrdinalIgnoreCase))
                {
                    return sh;
                }
                ReleaseComSafe(sh);
            }
            throw new InvalidOperationException($"Không tìm thấy Sheet '{target}' trong Workbook.");
        }

        private (Excel.Worksheet Sheet, Excel.Range Range) ResolveTargetRange(Excel.Workbook wb, string? targetAddress, string? sheetName)
        {
            var parsedSheet = sheetName;
            if (ExcelWriteScope.Current is ExcelWriteScope scope && !string.IsNullOrWhiteSpace(sheetName) &&
                !string.Equals(scope.Target.SheetName, sheetName!.Trim(), StringComparison.OrdinalIgnoreCase))
                throw new ExcelTargetChangedException();
            var parsedAddr = targetAddress?.Trim();
            if (!string.IsNullOrWhiteSpace(parsedAddr) && parsedAddr!.Contains("!"))
            {
                var bang = parsedAddr.IndexOf('!');
                parsedSheet = parsedAddr.Substring(0, bang).Trim('\'');
                parsedAddr = parsedAddr.Substring(bang + 1);
            }

            var sheet = ResolveWorksheet(wb, parsedSheet);
            Excel.Range range;
            if (!string.IsNullOrWhiteSpace(parsedAddr))
            {
                range = sheet.Range[parsedAddr];
            }
            else if (_app.Selection is Excel.Range sel &&
                     (string.IsNullOrWhiteSpace(parsedSheet) || string.Equals(sel.Worksheet.Name, sheet.Name, StringComparison.OrdinalIgnoreCase)))
            {
                range = sel;
                if (!ReferenceEquals(sheet, sel.Worksheet))
                {
                    ReleaseComSafe(sheet);
                    sheet = sel.Worksheet;
                }
            }
            else
            {
                range = sheet.UsedRange;
            }
            return (sheet, range);
        }

        private const int LargeExcelWriteCells = 5_000;

        bool IExcelApplicationState<Excel.XlCalculation>.ScreenUpdating { get => _app.ScreenUpdating; set => _app.ScreenUpdating = value; }
        bool IExcelApplicationState<Excel.XlCalculation>.EnableEvents { get => _app.EnableEvents; set => _app.EnableEvents = value; }
        bool IExcelApplicationState<Excel.XlCalculation>.DisplayAlerts { get => _app.DisplayAlerts; set => _app.DisplayAlerts = value; }
        Excel.XlCalculation IExcelApplicationState<Excel.XlCalculation>.Calculation { get => _app.Calculation; set => _app.Calculation = value; }

        private void WithExcelPerformanceGuard(Action action, bool suppressCalculation = false) =>
            ExcelApplicationGuard.Run(this, action, Excel.XlCalculation.xlCalculationManual, suppressCalculation);

        private bool IsLargeFormulaBatch(Excel.Workbook workbook, List<ExcelFormulaAction> actions)
        {
            long cells = 0;
            foreach (var action in actions)
            {
                if (action.Type != "writeFormulaPlan" && action.Type != "insertExcelColumn") continue;
                Excel.Worksheet? sheet = null;
                Excel.Range? range = null;
                try
                {
                    if (action.Type == "insertExcelColumn")
                    {
                        sheet = ResolveWorksheet(workbook, action.SheetName);
                        range = sheet.UsedRange;
                        cells += range.Rows.Count;
                    }
                    else
                    {
                        (sheet, range) = ResolveTargetRange(workbook, action.TargetAddress, action.SheetName);
                        cells += (long)range.Rows.Count * range.Columns.Count;
                    }
                    if (cells >= LargeExcelWriteCells) return true;
                }
                finally { ReleaseComSafe(range); ReleaseComSafe(sheet); }
            }
            return false;
        }

        private sealed class SelectionInfo
        {
            public string SheetName { get; set; } = string.Empty;
            public string Address { get; set; } = string.Empty;
            public int Areas { get; set; }
        }

        private SelectionInfo? ReadSelection(Excel.Workbook workbook)
        {
            var active = _app.ActiveWorkbook;
            if (active == null || AgentWorkbookKey(active) != AgentWorkbookKey(workbook) ||
                !(_app.Selection is Excel.Range range)) return null;
            return new SelectionInfo { SheetName = range.Worksheet.Name, Address = range.Address[false, false], Areas = range.Areas.Count };
        }

        private static void WriteExcelBlock(Excel.Range range, ExcelWriteBlock block, object[,] source, bool useFormula)
        {
            Excel.Range? anchor = null;
            Excel.Range? target = null;
            try
            {
                anchor = (Excel.Range)range.Cells[block.Row + 1, block.Column + 1];
                target = anchor.Resize[block.Rows, block.Columns];
                var data = new object[block.Rows, block.Columns];
                for (var r = 0; r < block.Rows; r++)
                    for (var c = 0; c < block.Columns; c++) data[r, c] = source[block.Row + r, block.Column + c];
                if (useFormula) target.Formula = data.Length == 1 ? data[0, 0] : data;
                else WriteMatrixToRange(target, data, block.Rows, block.Columns);
            }
            finally
            {
                ReleaseComIfNotSame(target, range, anchor);
                ReleaseComIfNotSame(anchor, range);
            }
        }

        private static void ReleaseComIfNotSame(object? comObj, params object?[] keepAlive)
        {
            if (comObj == null) return;
            if (keepAlive != null)
            {
                foreach (var alive in keepAlive)
                {
                    if (ReferenceEquals(comObj, alive)) return;
                }
            }
            ReleaseComSafe(comObj);
        }

        private static void ReleaseComSafe(object? comObj)
        {
            if (comObj == null) return;
            try
            {
                if (Marshal.IsComObject(comObj))
                {
                    Marshal.FinalReleaseComObject(comObj);
                }
            }
            catch
            {
                // Ignore already disconnected RCWs
            }
        }

        private static bool TryGetExcelErrorText(object? value2, out string errorText)
        {
            if (value2 is int errCode)
            {
                switch (errCode)
                {
                    case -2146826288: errorText = "#NULL!"; return true;
                    case -2146826281: errorText = "#DIV/0!"; return true;
                    case -2146826273: errorText = "#VALUE!"; return true;
                    case -2146826265: errorText = "#REF!"; return true;
                    case -2146826259: errorText = "#NAME?"; return true;
                    case -2146826252: errorText = "#NUM!"; return true;
                    case -2146826246: errorText = "#N/A"; return true;
                    case -2146826245: errorText = "#GETTING_DATA"; return true;
                }
            }

            if (value2 is string str && WorkbookScanAnalyzer.IsFormulaError(str))
            {
                errorText = str.Trim();
                return true;
            }

            errorText = string.Empty;
            return false;
        }

        private static string FormatCellValueToString(object? val)
        {
            if (val == null) return string.Empty;
            if (TryGetExcelErrorText(val, out var errText)) return errText;
            return Convert.ToString(val) ?? string.Empty;
        }

        private static bool ShouldWriteFormula(Excel.Range cell, string? overwriteMode)
        {
            var text = Convert.ToString(cell.Text) ?? string.Empty;
            return overwriteMode == "emptyOnly"
                ? string.IsNullOrWhiteSpace(text) && string.IsNullOrWhiteSpace(Convert.ToString(cell.Formula))
                : WorkbookScanAnalyzer.IsFormulaError(text);
        }

        private void VerifyFormulaRange(Excel.Workbook workbook, Excel.Range range, string sheetName, List<string> warnings,
            List<string> checkedRanges, List<string> unreadRanges)
        {
            var label = sheetName;
            try
            {
                label += "!" + range.Address[false, false];
                if (ReferenceEquals(_app.ActiveWorkbook, workbook))
                {
                    range.Calculate();
                    CollectFormulaErrorWarnings(range, sheetName, warnings);
                    checkedRanges.Add(label);
                    return;
                }
            }
            catch (COMException) { }
            unreadRanges.Add(label);
        }

        private static void CollectFormulaErrorWarnings(Excel.Range range, string sheetName, List<string> warnings)
        {
            for (var r = 1; r <= range.Rows.Count; r++)
            {
                for (var c = 1; c <= range.Columns.Count; c++)
                {
                    Excel.Range? cell = null;
                    try
                    {
                        cell = (Excel.Range)range.Cells[r, c];
                        if (TryGetExcelErrorText((object?)cell.Value2, out var txt))
                        {
                            var formula = Convert.ToString(cell.Formula) ?? string.Empty;
                            var diagnostic = $"{sheetName}!{cell.Address[false, false]}: {txt}" +
                                (formula.StartsWith("=", StringComparison.Ordinal) ? " · " + formula : string.Empty);
                            if (txt == "#DIV/0!")
                            {
                                var denominator = Regex.Match(formula,
                                    @"^=\s*(?:[+-]?\d+(?:\.\d+)?|\$?[A-Z]{1,3}\$?\d+)\s*/\s*(\$?[A-Z]{1,3}\$?\d+)\s*$",
                                    RegexOptions.IgnoreCase);
                                if (denominator.Success)
                                {
                                    Excel.Range? source = null;
                                    try
                                    {
                                        source = range.Worksheet.Range[denominator.Groups[1].Value];
                                        if ((object?)source.Value2 is double divisor && divisor == 0)
                                            diagnostic += $" · Mẫu số {sheetName}!{source.Address[false, false]} = 0.";
                                    }
                                    finally { ReleaseComIfNotSame(source, cell); }
                                }
                            }
                            warnings.Add(diagnostic);
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(cell);
                    }
                }
            }
        }

        private static object SafeCellValue(string? raw, bool allowFormula)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            var str = raw!;
            if (allowFormula && str.TrimStart().StartsWith("=", StringComparison.Ordinal)) return str.TrimStart();
            if (Regex.IsMatch(str, @"^[\t\r\n ]*[=+\-@]")) return "'" + str;
            if (double.TryParse(str, System.Globalization.NumberStyles.Any, System.Globalization.CultureInfo.InvariantCulture, out var num))
            {
                // Preserve leading zeros like Vietnamese phone numbers "0912345678"
                if (!(str.Length > 1 && str[0] == '0' && char.IsDigit(str[1]))) return num;
            }
            return str;
        }

        private static List<List<object?>> ToObjectMatrix(object? raw)
        {
            var matrix = new List<List<object?>>();
            if (raw is object[,] arr)
            {
                var rLow = arr.GetLowerBound(0);
                var rHigh = arr.GetUpperBound(0);
                var cLow = arr.GetLowerBound(1);
                var cHigh = arr.GetUpperBound(1);
                for (var r = rLow; r <= rHigh; r++)
                {
                    var row = new List<object?>(cHigh - cLow + 1);
                    for (var c = cLow; c <= cHigh; c++) row.Add(arr[r, c]);
                    matrix.Add(row);
                }
            }
            else
            {
                matrix.Add(new List<object?> { raw });
            }
            return matrix;
        }

        private static List<List<string>> ToStringMatrix(object? raw)
        {
            var objMatrix = ToObjectMatrix(raw);
            var res = new List<List<string>>(objMatrix.Count);
            foreach (var r in objMatrix)
            {
                var row = new List<string>(r.Count);
                foreach (var c in r) row.Add(FormatCellValueToString(c));
                res.Add(row);
            }
            return res;
        }

        private static string FormatMatrixAsTsv(List<List<string>> matrix)
        {
            var sb = new StringBuilder();
            for (var r = 0; r < matrix.Count; r++)
            {
                if (r > 0) sb.AppendLine();
                sb.Append(string.Join("\t", matrix[r]));
            }
            return sb.ToString();
        }

        private static List<List<string>> ParseDelimitedTextToMatrix(string? text)
        {
            var rows = new List<List<string>>();
            if (string.IsNullOrWhiteSpace(text)) return rows;
            foreach (var line in text!.Split(new[] { "\r\n", "\n" }, StringSplitOptions.RemoveEmptyEntries))
            {
                rows.Add(new List<string>(line.Split('\t')));
            }
            return rows;
        }

        private static Color ParseColor(string raw, Color fallback)
        {
            var clean = raw.Trim().ToLowerInvariant();
            if (clean == "black" || clean == "đen") return Color.Black;
            if (clean == "red" || clean == "đỏ") return Color.Red;
            if (clean == "yellow" || clean == "vàng") return Color.Yellow;
            if (clean == "blue" || clean == "xanh") return Color.FromArgb(0, 112, 192);
            if (clean == "white" || clean == "trắng") return Color.White;
            if (clean == "green" || clean == "xanh lá") return Color.Green;
            try
            {
                var hex = clean.StartsWith("#", StringComparison.Ordinal)
                    ? clean
                    : (Regex.IsMatch(clean, "^[0-9a-f]{6}$") ? "#" + clean : null);
                if (hex != null) return ColorTranslator.FromHtml(hex);
            }
            catch { }
            return fallback;
        }

        public Task<VbaProjectScanResult> ListVbaModulesAsync(bool includeCode = false, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => VbaProjectComHelper.ListModules(GetActiveWorkbookForVba, HostName, includeCode), ct);

        public Task<VbaModuleReadResult> ReadVbaModuleAsync(string moduleName, int? startLine = null, int? endLine = null, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => VbaProjectComHelper.ReadModule(GetActiveWorkbookForVba, HostName, moduleName, startLine, endLine), ct);

        public Task<HostActionResult> WriteVbaModuleAsync(VbaWriteRequest request, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => IsExpectedExcelTargetActive()
                ? VbaProjectComHelper.WriteModule(GetActiveWorkbookForVba, HostName, request)
                : FailExcel("vba_write_module", ExcelWriteScope.TargetChanged), ct);

        public Task<HostActionResult> RestoreVbaSnapshotAsync(VbaBackupSnapshot snapshot, CancellationToken ct = default) =>
            _sta.InvokeAsync(() =>
            {
                if (snapshot.ExpectedDocumentKey != null &&
                    (_app.ActiveWorkbook == null || AgentWorkbookKey(_app.ActiveWorkbook) != snapshot.ExpectedDocumentKey))
                    return FailExcel("vba_restore_snapshot", "Sổ Excel hiện tại khác đích đã chỉnh sửa.");
                return VbaProjectComHelper.RestoreSnapshot(GetActiveWorkbookForVba, HostName, snapshot);
            }, ct);

        private static object? SafeGetRangeProperty(Func<object?> getter)
        {
            try { return getter(); } catch { return null; }
        }

        private static string SafeGetRangeText(Excel.Range range, int row1Based, int col1Based)
        {
            try { return Convert.ToString(((Excel.Range)range.Cells[row1Based, col1Based]).Text) ?? string.Empty; }
            catch { return string.Empty; }
        }

        private object? GetActiveWorkbookForVba() =>
            _app.Workbooks.Count > 0 ? _app.ActiveWorkbook : null;
    }
}
