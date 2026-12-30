#nullable enable
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using Excel = Microsoft.Office.Interop.Excel;

namespace AiOffice.ExcelAddin
{
    public sealed partial class ExcelComExecutor
    {
        private const int QualityTileRows = 256;
        private const int QualityTileColumns = 128;
        private static readonly string[] QualityKinds = { "formula", "blank", "emptyFormula", "duplicate" };

        private sealed class QualityBounds
        {
            public int Top, Left, Rows, Columns;
        }

        private Excel.Worksheet QualitySheet(AgentSelection target, out Excel.Workbook workbook)
        {
            workbook = _app.ActiveWorkbook ?? throw new ExcelTargetChangedException();
            var sheet = workbook.ActiveSheet as Excel.Worksheet;
            if (sheet == null || AgentWorkbookKey(workbook) != target.DocumentKey ||
                sheet.Name != target.SheetName || ExcelSheetIdentity(sheet) != target.TargetKey)
            {
                ReleaseFillCom(sheet);
                throw new ExcelTargetChangedException();
            }
            return sheet;
        }

        public async Task<ExcelQualityReport> ScanQualityAsync(ExcelQualityRequest options, Action<ExcelQualityReport> progress,
            CancellationToken ct)
        {
            var report = new ExcelQualityReport();
            try
            {
                var required = ExcelQualityAnalyzer.ParseColumns(options.RequiredColumns);
                var keys = ExcelQualityAnalyzer.ParseColumns(options.KeyColumns);
                var bounds = await _sta.InvokeAsync(() =>
                {
                    report.Target = ReadAgentSelection(true);
                    var sheet = QualitySheet(report.Target, out _);
                    Excel.Range? range = null;
                    try
                    {
                        switch (options.Scope)
                        {
                            case "sheet": range = sheet.UsedRange; break;
                            case "selection":
                                if (report.Target.Areas != 1 || string.IsNullOrEmpty(report.Target.Address))
                                    throw new ArgumentException("Chọn một vùng Excel liền nhau.");
                                range = sheet.Range[report.Target.Address];
                                break;
                            case "range":
                                if (!Regex.IsMatch(options.Address ?? "", @"^\$?[A-Z]{1,3}\$?\d{1,7}(?::\$?[A-Z]{1,3}\$?\d{1,7})?$",
                                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant))
                                    throw new ArgumentException("Nhập địa chỉ A1, ví dụ A1:D50.");
                                range = sheet.Range[options.Address];
                                break;
                            default: throw new ArgumentException("Phạm vi quét Excel không hợp lệ.");
                        }
                        report.Range = range.Address[false, false];
                        return new QualityBounds { Top = range.Row, Left = range.Column,
                            Rows = range.Rows.Count, Columns = range.Columns.Count };
                    }
                    finally { ReleaseFillCom(range); ReleaseFillCom(sheet); }
                }, ct).ConfigureAwait(false);
                if (required.Concat(keys).Any(column => column < bounds.Left || column >= bounds.Left + bounds.Columns))
                    throw new ArgumentException("Các cột bắt buộc và cột khóa phải nằm trong vùng quét.");
                if (options.HeaderRow != 0 && (options.HeaderRow < bounds.Top || options.HeaderRow >= bounds.Top + bounds.Rows))
                    throw new ArgumentException("Dòng tiêu đề phải nằm trong vùng quét. Dùng 0 nếu vùng không có tiêu đề.");
                report.TotalCells = (long)bounds.Rows * bounds.Columns;
                report.Rules = $"Tiêu đề: {options.HeaderRow}. Công thức: {(options.FormulaErrors ? "kiểm tra" : "bỏ qua")}. " +
                    $"Cột bắt buộc: {options.RequiredColumns}. Khóa riêng từng cột: {options.KeyColumns}.";
                var analyzer = new ExcelQualityAnalyzer(report, required, keys, options.HeaderRow, options.FormulaErrors);
                var hashes = new List<string>();
                foreach (var tile in QualityTiles(bounds))
                {
                    ct.ThrowIfCancellationRequested();
                    await Task.Delay(1, ct).ConfigureAwait(false);
                    hashes.Add(await _sta.InvokeAsync(() =>
                    {
                        var sheet = QualitySheet(report.Target, out _);
                        try { return InspectQualityTile(sheet, tile, analyzer, report, ct); }
                        finally { ReleaseFillCom(sheet); }
                    }, ct).ConfigureAwait(false));
                    progress(report);
                }
                report.Fingerprint = AgentSelection.Fingerprint(string.Join("|", hashes));
                report.Complete = report.ScannedCells == report.TotalCells;
            }
            catch (OperationCanceledException) when (ct.IsCancellationRequested) { report.Error = "Đã dừng quét Excel."; }
            catch (Exception error) when (error is COMException || error is ArgumentException || error is InvalidOperationException)
            { report.Error = error.Message; }
            return report;
        }

        private static IEnumerable<QualityBounds> QualityTiles(QualityBounds bounds)
        {
            for (var r = 0; r < bounds.Rows; r += QualityTileRows)
                for (var c = 0; c < bounds.Columns; c += QualityTileColumns)
                    yield return new QualityBounds { Top = bounds.Top + r, Left = bounds.Left + c,
                        Rows = Math.Min(QualityTileRows, bounds.Rows - r), Columns = Math.Min(QualityTileColumns, bounds.Columns - c) };
        }

        private string InspectQualityTile(Excel.Worksheet sheet, QualityBounds tile, ExcelQualityAnalyzer? analyzer,
            ExcelQualityReport? report, CancellationToken ct)
        {
            var address = ExcelFillScope.CellAddress(tile.Top, tile.Left) + ":" +
                ExcelFillScope.CellAddress(tile.Top + tile.Rows - 1, tile.Left + tile.Columns - 1);
            Excel.Range range = sheet.Range[address];
            try
            {
                var values = ToObjectMatrix((object?)range.Value2);
                var formulas = ToStringMatrix(range.Formula);
                if (analyzer != null)
                {
                    var mask = ReadTableFormulaMask(range, tile.Rows, tile.Columns);
                    for (var r = 0; r < tile.Rows; r++)
                    {
                        ct.ThrowIfCancellationRequested();
                        for (var c = 0; c < tile.Columns; c++)
                        {
                            var value = values[r][c];
                            var error = mask[r, c] && TryGetExcelErrorText(value, out var detail) ? detail : null;
                            analyzer.Observe(tile.Top + r, tile.Left + c, value, mask[r, c], error);
                            report!.ScannedCells++;
                        }
                    }
                    report!.LastBlock = address;
                }
                return AgentSelection.Fingerprint(JsonSerializer.Serialize(new { address, values, formulas }));
            }
            finally { ReleaseFillCom(range); }
        }

        public Task<HostActionResult> NavigateQualityAsync(ExcelQualityReport report, ExcelQualityIssue issue, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
            {
                var sheet = QualitySheet(report.Target, out _);
                Excel.Range cell = sheet.Range[issue.Address];
                try
                {
                    if (IsFillAxisHidden(sheet, issue.Row, true) || IsFillAxisHidden(sheet, issue.Column, false))
                        return FailExcel("qualityNavigate", "Ô đang ẩn. Hãy bỏ bộ lọc hoặc hiện dòng/cột trong Excel.");
                    _app.Goto(cell, true);
                    return OkExcel("qualityNavigate", issue.Address);
                }
                finally { ReleaseFillCom(cell); ReleaseFillCom(sheet); }
            }, ct);

        private sealed class QualityUndo
        {
            public AgentSelection Source { get; set; } = new AgentSelection();
            public List<QualityRule> Rules { get; } = new List<QualityRule>();
            public string? SummaryName { get; set; }
            public string? SummaryMarker { get; set; }
            public string? SummaryFingerprint { get; set; }
        }

        private sealed class QualityRule
        {
            public string Address { get; set; } = "";
            public string Formula { get; set; } = "";
            public int Color { get; set; }
        }

        public Task<HostActionResult> ApplyQualityAsync(ExcelQualityReport report, string[] kinds, string? summarySheet, CancellationToken ct) =>
            ApplyQualityCoreAsync(report, kinds, summarySheet, CreateQualityChart, ct);

        private Task<HostActionResult> ApplyQualityCoreAsync(ExcelQualityReport report, string[] kinds, string? summarySheet,
            Action<Excel.ChartObjects, Excel.Range> createChart, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
            {
                const string action = "excelQualityApply";
                if (!report.Complete || string.IsNullOrWhiteSpace(report.Fingerprint))
                    return FailExcel(action, "Cần quét hết vùng trước khi áp dụng.");
                if (kinds.Any(kind => !QualityKinds.Contains(kind)) || kinds.Length == 0 && string.IsNullOrWhiteSpace(summarySheet))
                    return FailExcel(action, "Chọn loại lỗi cần tô hoặc chọn tạo báo cáo.");
                if (kinds.Any(kind => report.Counts.TryGetValue(kind, out var total) &&
                    total != report.Issues.Count(item => item.Kind == kind)))
                    return FailExcel(action, "Danh sách chi tiết đã đạt giới hạn. Hãy quét một vùng nhỏ hơn để tô đầy đủ.");
                if (!ExcelReadyForWrite()) return FailExcel(action, ExcelBusyMessage);
                Excel.Workbook? workbook = null;
                Excel.Worksheet? sheet = null;
                Excel.Range? range = null;
                Excel.Worksheet? summary = null;
                var undo = new QualityUndo { Source = report.Target };
                try
                {
                    sheet = QualitySheet(report.Target, out workbook);
                    if (workbook.ReadOnly || sheet.ProtectContents || workbook.ProtectStructure && !string.IsNullOrWhiteSpace(summarySheet))
                        return FailExcel(action, "Sổ hoặc sheet đang khóa quyền ghi.");
                    range = sheet.Range[report.Range];
                    var bounds = new QualityBounds { Top = range.Row, Left = range.Column, Rows = range.Rows.Count, Columns = range.Columns.Count };
                    if (AgentSelection.Fingerprint(string.Join("|", QualityTiles(bounds)
                        .Select(tile => InspectQualityTile(sheet, tile, null, null, ct)))) != report.Fingerprint)
                        return FailExcel(action, "Dữ liệu đã đổi sau khi xem trước. Hãy quét lại.");
                    var bands = report.Issues.Where(issue => kinds.Contains(issue.Kind))
                        .GroupBy(issue => (issue.Kind, issue.Column))
                        .SelectMany(group => QualityBands(group.Select(issue => issue.Row)).Select(band => new
                        {
                            group.Key.Kind,
                            Address = ExcelFillScope.CellAddress(band.First, group.Key.Column) + ":" +
                                ExcelFillScope.CellAddress(band.Last, group.Key.Column)
                        })).Take(257).ToList();
                    if (bands.Count > 256)
                        return FailExcel(action, "Vùng có hơn 256 dải lỗi rời nhau. Hãy chọn vùng nhỏ hơn hoặc chỉ tạo báo cáo.");
                    if (!string.IsNullOrWhiteSpace(summarySheet))
                    {
                        ValidateQualitySheetName(workbook, summarySheet!);
                        if (!IsModernQualityWorkbook(workbook))
                            return FailExcel(action, "Tạo sheet và biểu đồ cần workbook Excel lưu được nhiều sheet.");
                    }

                    try
                    {
                        WithExcelPerformanceGuard(() =>
                        {
                            foreach (var band in bands)
                            {
                                ct.ThrowIfCancellationRequested();
                                AddQualityRule(sheet, band.Address, band.Kind, undo);
                            }
                            if (!string.IsNullOrWhiteSpace(summarySheet))
                            {
                                ct.ThrowIfCancellationRequested();
                                summary = (Excel.Worksheet)workbook.Worksheets.Add();
                                summary.Name = summarySheet!;
                                BuildQualitySummary(summary, report, createChart);
                                undo.SummaryName = summary.Name;
                                undo.SummaryMarker = Guid.NewGuid().ToString("N");
                                var properties = summary.CustomProperties;
                                try { ReleaseFillCom(properties.Add("AiOfficeQualityReport", undo.SummaryMarker)); }
                                finally { ReleaseFillCom(properties); }
                                sheet.Activate();
                            }
                            ct.ThrowIfCancellationRequested();
                        });
                        if (summary != null) undo.SummaryFingerprint = QualitySummaryFingerprint(workbook, summary, ct);
                    }
                    catch (Exception error) when (error is COMException || error is InvalidOperationException ||
                        error is ArgumentException || error is OperationCanceledException || error is AggregateException || error is IOException)
                    {
                        var failed = RollBackQualityApply(sheet, undo, summary);
                        return new HostActionResult { Host = "excel", Action = action, PartialWrite = failed,
                            Cancelled = error is OperationCanceledException,
                            Error = failed ? "Không khôi phục được toàn bộ thay đổi. Hãy kiểm tra quy tắc hoặc sheet báo cáo." :
                                "Chưa áp dụng báo cáo. Các thay đổi đã được khôi phục. " + error.Message };
                    }

                    if (undo.Rules.Count == 0 && summary == null) return OkExcel(action, "Các quy tắc đã tồn tại hoặc vùng không có lỗi cần tô.");
                    var token = RegisterExcelUndo(new ExcelUndoRecord { WorkbookKey = report.Target.DocumentKey, Quality = undo });
                    return OkExcel(action, $"Đã thêm {undo.Rules.Count} quy tắc." +
                        (summary != null ? " Đã tạo sheet " + undo.SummaryName + " và biểu đồ." : ""), new { snapshot = token });
                }
                catch (Exception error) when (error is COMException || error is ArgumentException || error is InvalidOperationException)
                { return FailExcel(action, error.Message); }
                finally { ReleaseFillCom(summary); ReleaseFillCom(range); ReleaseFillCom(sheet); ReleaseFillCom(workbook); }
            }, ct);

        private static bool IsModernQualityWorkbook(Excel.Workbook workbook) =>
            (int)workbook.FileFormat is 51 or 52 or 61;

        private static void ValidateQualitySheetName(Excel.Workbook workbook, string name)
        {
            if (name.Length > 31 || name.IndexOfAny(new[] { '[', ']', ':', '*', '?', '\\', '/' }) >= 0 ||
                name.StartsWith("'", StringComparison.Ordinal) || name.EndsWith("'", StringComparison.Ordinal))
                throw new ArgumentException("Tên sheet báo cáo không hợp lệ.");
            var sheets = workbook.Sheets;
            try
            {
                for (var i = 1; i <= sheets.Count; i++)
                {
                    object sheet = sheets[i];
                    try
                    {
                        if (string.Equals((string)((dynamic)sheet).Name, name, StringComparison.OrdinalIgnoreCase))
                            throw new ArgumentException("Tên sheet báo cáo đã tồn tại. Hãy chọn tên khác.");
                    }
                    finally { ReleaseFillCom(sheet); }
                }
            }
            finally { ReleaseFillCom(sheets); }
        }

        private static IEnumerable<(int First, int Last)> QualityBands(IEnumerable<int> rows)
        {
            var first = 0;
            var last = 0;
            foreach (var row in rows.Distinct().OrderBy(row => row))
            {
                if (first == 0) first = row;
                else if (row != last + 1) { yield return (first, last); first = row; }
                last = row;
            }
            if (first != 0) yield return (first, last);
        }

        private static void AddQualityRule(Excel.Worksheet sheet, string address, string kind, QualityUndo undo)
        {
            var marker = "AiOfficeQuality:" + kind;
            Excel.Range range = sheet.Range[address];
            var rules = range.FormatConditions;
            try
            {
                address = range.Address[false, false];
                for (var i = 1; i <= rules.Count; i++)
                {
                    object current = rules.Item(i);
                    try
                    {
                        if (current is Excel.FormatCondition condition && condition.Type == (int)Excel.XlFormatConditionType.xlExpression &&
                            ((string)condition.Formula1).IndexOf(marker + ":", StringComparison.Ordinal) >= 0 && ConditionAddress(condition) == address)
                            return;
                    }
                    finally { ReleaseFillCom(current); }
                }
                var entry = new QualityRule
                {
                    Address = address, Formula = "=N(\"" + marker + ":" + Guid.NewGuid().ToString("N") + "\")=0",
                    Color = ColorTranslator.ToOle(kind == "formula" ? Color.MistyRose : kind == "duplicate" ? Color.Lavender : Color.LemonChiffon)
                };
                AddQualityCondition(rules, entry, undo.Rules);
            }
            finally { ReleaseFillCom(rules); ReleaseFillCom(range); }
        }

        private static void AddQualityCondition(Excel.FormatConditions rules, QualityRule entry, List<QualityRule>? added = null)
        {
            var rule = (Excel.FormatCondition)rules.Add(Excel.XlFormatConditionType.xlExpression, Type.Missing, entry.Formula);
            try
            {
                added?.Add(entry);
                rule.SetLastPriority();
                rule.StopIfTrue = false;
                var interior = rule.Interior;
                try { interior.Color = entry.Color; }
                finally { ReleaseFillCom(interior); }
            }
            finally { ReleaseFillCom(rule); }
        }

        private static string ConditionAddress(Excel.FormatCondition condition)
        {
            var appliesTo = condition.AppliesTo;
            try { return appliesTo.Address[false, false]; }
            finally { ReleaseFillCom(appliesTo); }
        }

        private static Excel.FormatCondition? FindQualityCondition(Excel.FormatConditions rules, QualityRule entry)
        {
            for (var i = 1; i <= rules.Count; i++)
            {
                object candidate = rules.Item(i);
                if (candidate is Excel.FormatCondition rule && rule.Type == (int)Excel.XlFormatConditionType.xlExpression &&
                    (string)rule.Formula1 == entry.Formula)
                    return rule;
                ReleaseFillCom(candidate);
            }
            return null;
        }

        private static void BuildQualitySummary(Excel.Worksheet summary, ExcelQualityReport report,
            Action<Excel.ChartObjects, Excel.Range> createChart)
        {
            var values = new object[QualityKinds.Length + 1, 2];
            values[0, 0] = "Loại lỗi"; values[0, 1] = "Số ô";
            for (var i = 0; i < QualityKinds.Length; i++)
            {
                values[i + 1, 0] = new[] { "Lỗi công thức", "Ô thiếu", "Công thức rỗng", "Khóa trùng" }[i];
                report.Counts.TryGetValue(QualityKinds[i], out var count);
                values[i + 1, 1] = count;
            }
            Excel.Range range = summary.Range["A1:B5"];
            Excel.ChartObjects? charts = null;
            try
            {
                range.Value2 = values;
                charts = (Excel.ChartObjects)summary.ChartObjects(Type.Missing);
                createChart(charts, range);
            }
            finally { ReleaseFillCom(charts); ReleaseFillCom(range); }
        }

        private static void CreateQualityChart(Excel.ChartObjects charts, Excel.Range range)
        {
            Excel.ChartObject? chartObject = null;
            Excel.Chart? chart = null;
            try
            {
                chartObject = charts.Add(190, 15, 360, 220);
                chart = chartObject.Chart;
                chart.ChartType = Excel.XlChartType.xlColumnClustered;
                chart.SetSourceData(range, Excel.XlRowCol.xlColumns);
            }
            finally { ReleaseFillCom(chart); ReleaseFillCom(chartObject); }
        }

        private string QualitySummaryFingerprint(Excel.Workbook workbook, Excel.Worksheet sheet, CancellationToken ct)
        {
            var used = sheet.UsedRange;
            var path = OfficeRuntimeFiles.CreateTemporaryPath((int)workbook.FileFormat == 52 ? ".xlsm" : ".xlsx");
            try
            {
                if ((long)used.Rows.Count * used.Columns.Count > 10_000) return "outside-report";
                ct.ThrowIfCancellationRequested();
                workbook.SaveCopyAs(path);
                using var archive = ZipFile.OpenRead(path);
                var hashes = new List<string> { ExcelRangeFingerprint(sheet, used, ct), sheet.Visible.ToString() };
                XNamespace relationship = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
                XDocument ReadPart(string name)
                {
                    using var stream = (archive.GetEntry(name) ?? throw new InvalidDataException("Thiếu thành phần báo cáo Excel.")).Open();
                    return XDocument.Load(stream);
                }
                var sheetId = ReadPart("xl/workbook.xml").Descendants().Single(element => element.Name.LocalName == "sheet" &&
                    (string?)element.Attribute("name") == sheet.Name).Attribute(relationship + "id")!.Value;
                var sheetTarget = ReadPart("xl/_rels/workbook.xml.rels").Root!.Elements()
                    .Single(element => (string?)element.Attribute("Id") == sheetId).Attribute("Target")!.Value;
                var seen = new HashSet<string>(StringComparer.Ordinal);
                string Resolve(string origin, string target) => new Uri(new Uri("https://xlsx.invalid/" + origin), target).AbsolutePath.TrimStart('/');
                void AddPart(string name)
                {
                    ct.ThrowIfCancellationRequested();
                    if (!seen.Add(name)) return;
                    var part = archive.GetEntry(name) ?? throw new InvalidDataException("Thiếu thành phần báo cáo Excel.");
                    if (name.EndsWith(".xml", StringComparison.OrdinalIgnoreCase))
                    {
                        var xml = ReadPart(name);
                        // Opening or scrolling the generated sheet is not an edit to its contents.
                        xml.Descendants().Where(element => element.Name.LocalName == "sheetViews").Remove();
                        hashes.Add(AgentSelection.Fingerprint(xml.ToString(SaveOptions.DisableFormatting)));
                    }
                    else
                    {
                        using var source = part.Open();
                        using var hash = System.Security.Cryptography.SHA256.Create();
                        hashes.Add(Convert.ToBase64String(hash.ComputeHash(source)));
                    }
                    var position = name.LastIndexOf('/');
                    var rel = name.Substring(0, position + 1) + "_rels/" + name.Substring(position + 1) + ".rels";
                    if (archive.GetEntry(rel) == null) return;
                    var links = ReadPart(rel);
                    hashes.Add(AgentSelection.Fingerprint(links.ToString(SaveOptions.DisableFormatting)));
                    foreach (var link in links.Root!.Elements())
                        if (!string.Equals((string?)link.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase))
                            AddPart(Resolve(name, link.Attribute("Target")!.Value));
                }
                AddPart(Resolve("xl/workbook.xml", sheetTarget));
                if (archive.GetEntry("xl/styles.xml") != null) AddPart("xl/styles.xml");
                return AgentSelection.Fingerprint(string.Join("|", hashes));
            }
            finally { ReleaseFillCom(used); TryDeleteFile(path); }
        }

        private bool RollBackQualityApply(Excel.Worksheet sheet, QualityUndo undo, Excel.Worksheet? summary)
        {
            bool failed = false;
            try
            {
                WithExcelPerformanceGuard(() =>
                {
                    if (summary != null)
                        try { summary.Delete(); } catch (COMException) { failed = true; }
                    foreach (var entry in undo.Rules)
                        try { DeleteQualityRule(sheet, entry, false); } catch (COMException) { failed = true; }
                });
            }
            catch (Exception) { failed = true; }
            return failed;
        }

        private static void DeleteQualityRule(Excel.Worksheet sheet, QualityRule entry, bool verifyOnly)
        {
            Excel.Range range = sheet.Range[entry.Address];
            var rules = range.FormatConditions;
            Excel.FormatCondition? rule = null;
            try
            {
                rule = FindQualityCondition(rules, entry);
                if (verifyOnly)
                {
                    if (rule == null || ConditionAddress(rule) != entry.Address ||
                        Convert.ToInt32((object)rule.Interior.Color) != entry.Color || rule.StopIfTrue)
                        throw new InvalidOperationException("Quy tắc tô đã thay đổi. Không hoàn tác để giữ chỉnh sửa mới.");
                }
                else rule?.Delete();
            }
            finally { ReleaseFillCom(rule); ReleaseFillCom(rules); ReleaseFillCom(range); }
        }

        private HostActionResult RestoreQuality(Excel.Workbook workbook, QualityUndo undo, CancellationToken ct)
        {
            Excel.Worksheet? sheet = null;
            Excel.Worksheet? summary = null;
            var removed = new List<QualityRule>();
            try
            {
                sheet = (Excel.Worksheet)workbook.Worksheets[undo.Source.SheetName];
                if (ExcelSheetIdentity(sheet) != undo.Source.TargetKey || workbook.ReadOnly || sheet.ProtectContents)
                    return FailExcel("restoreSnapshot", "Sheet nguồn đã đổi hoặc đang khóa. Không hoàn tác báo cáo.");
                if (undo.SummaryName != null)
                {
                    summary = (Excel.Worksheet)workbook.Worksheets[undo.SummaryName];
                    if (workbook.ProtectStructure || summary.ProtectContents || !HasQualitySummaryMarker(summary, undo.SummaryMarker) ||
                        QualitySummaryFingerprint(workbook, summary, ct) != undo.SummaryFingerprint)
                        return FailExcel("restoreSnapshot", "Sheet báo cáo đã đổi sau khi áp dụng. Không xóa chỉnh sửa mới.");
                }
                foreach (var entry in undo.Rules) DeleteQualityRule(sheet, entry, true);
                ct.ThrowIfCancellationRequested();
                WithExcelPerformanceGuard(() =>
                {
                    foreach (var entry in undo.Rules) { DeleteQualityRule(sheet, entry, false); removed.Add(entry); }
                    summary?.Delete();
                });
                return OkExcel("restoreSnapshot", "Đã hoàn tác quy tắc tô và báo cáo chất lượng của lần áp dụng.");
            }
            catch (Exception error) when (error is COMException || error is InvalidOperationException || error is AggregateException || error is IOException)
            {
                if (removed.Count == 0) return FailExcel("restoreSnapshot", error.Message);
                try
                {
                    WithExcelPerformanceGuard(() =>
                    {
                        foreach (var entry in removed)
                        {
                            Excel.Range range = sheet!.Range[entry.Address];
                            var conditions = range.FormatConditions;
                            try { AddQualityCondition(conditions, entry); }
                            finally { ReleaseFillCom(conditions); ReleaseFillCom(range); }
                        }
                    });
                    return FailExcel("restoreSnapshot", "Undo lỗi; đã khôi phục các quy tắc bị gỡ. " + error.Message);
                }
                catch (Exception) { return new HostActionResult { Host = "excel", PartialWrite = true, Error = "Undo lỗi và không khôi phục được một số quy tắc tô." }; }
            }
            finally { ReleaseFillCom(summary); ReleaseFillCom(sheet); }
        }

        private static bool HasQualitySummaryMarker(Excel.Worksheet sheet, string? marker)
        {
            if (string.IsNullOrEmpty(marker)) return false;
            var properties = sheet.CustomProperties;
            try
            {
                for (var i = 1; i <= properties.Count; i++)
                {
                    var item = properties[i];
                    try { if (item.Name == "AiOfficeQualityReport" && Equals(item.Value, marker)) return true; }
                    finally { ReleaseFillCom(item); }
                }
                return false;
            }
            finally { ReleaseFillCom(properties); }
        }

        private HostActionResult ApplyOnlyExcelCondition(Excel.Workbook workbook, Excel.Worksheet sheet, Excel.Range range,
            ExcelFormatOptions options, CancellationToken ct)
        {
            if (sheet.ProtectContents || workbook.ReadOnly || range.Areas.Count != 1)
                return FailExcel("apply_styling", "Vùng Excel phải liền nhau và cho phép thêm định dạng.");
            ct.ThrowIfCancellationRequested();
            var cell = ExcelFillScope.CellAddress(range.Row, range.Column);
            var absolute = range.Address[true, true];
            var relative = range.Address[false, false];
            var separator = (string)_app.International[Excel.XlApplicationInternational.xlListSeparator];
            var decimalSeparator = (string)_app.International[Excel.XlApplicationInternational.xlDecimalSeparator];
            string Number(string? text)
            {
                if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var value) ||
                    double.IsNaN(value) || double.IsInfinity(value))
                    throw new ArgumentException("Ngưỡng định dạng Excel phải là số.");
                return value.ToString("R", CultureInfo.InvariantCulture).Replace(".", decimalSeparator);
            }
            var condition = options.ConditionalFormatType?.ToLowerInvariant() switch
            {
                "blank" => $"LEN(TRIM({cell}&\"\"))=0",
                "duplicatevalues" => $"AND({cell}<>\"\"{separator}COUNTIF({absolute}{separator}{cell})>1)",
                "greaterthan" => $"{cell}>{Number(options.ConditionalFormula1)}",
                "lessthan" => $"{cell}<{Number(options.ConditionalFormula1)}",
                "equal" => $"{cell}={Number(options.ConditionalFormula1)}",
                "between" => $"AND({cell}>={Number(options.ConditionalFormula1)}{separator}{cell}<={Number(options.ConditionalFormula2)})",
                "textcontains" when options.ConditionalFormula1?.Length is > 0 and <= 120 =>
                    $"ISNUMBER(SEARCH(\"{options.ConditionalFormula1.Replace("\"", "\"\"")}\"{separator}{cell}))",
                "textequals" when options.ConditionalFormula1?.Length is > 0 and <= 120 =>
                    $"EXACT({cell}&\"\"{separator}\"{options.ConditionalFormula1.Replace("\"", "\"\"")}\")",
                _ => throw new ArgumentException("Chọn quy tắc tô có điều kiện được hỗ trợ.")
            };
            var entry = new QualityRule { Address = relative, Color = ColorTranslator.ToOle(ParseColor(
                options.ConditionalFillColor ?? "#FFF2CC", Color.LemonChiffon)) };
            var signature = Regex.Replace(AgentSelection.Fingerprint(condition + ":" + relative + ":" + entry.Color),
                "[^A-Za-z0-9]", "");
            entry.Formula = $"=AND(N(\"AiOfficeQuality:condition:{signature}\")=0{separator}{condition})";
            var undo = new QualityUndo { Source = ReadAgentSelection(true) };
            var rules = range.FormatConditions;
            try
            {
                var existing = FindQualityCondition(rules, entry);
                if (existing != null)
                {
                    ReleaseFillCom(existing);
                    try { DeleteQualityRule(sheet, entry, verifyOnly: true); }
                    catch (InvalidOperationException error) { return FailExcel("apply_styling", error.Message); }
                    return new HostActionResult { Success = true, Host = "excel", Action = "apply_styling",
                        Message = "Quy tắc đã có.", WriteCheck = new AppliedWriteCheck { Verified = true, Summary = "Quy tắc đã có." } };
                }
                try
                {
                    WithExcelPerformanceGuard(() => AddQualityCondition(rules, entry, undo.Rules));
                    DeleteQualityRule(sheet, entry, verifyOnly: true);
                }
                catch (Exception error) when (error is COMException || error is ArgumentException || error is InvalidOperationException || error is AggregateException)
                {
                    var incomplete = RollBackQualityApply(sheet, undo, null);
                    return new HostActionResult { Host = "excel", PartialWrite = incomplete, Error = error.Message };
                }
                var token = RegisterExcelUndo(new ExcelUndoRecord { WorkbookKey = AgentWorkbookKey(workbook), Quality = undo });
                var message = "Đã thêm định dạng có điều kiện vào vùng " + relative + ".";
                return new HostActionResult { Success = true, Host = "excel", Action = "apply_styling", Message = message,
                    WriteCheck = new AppliedWriteCheck { Verified = true, Summary = message }, Details = new { snapshot = token } };
            }
            finally { ReleaseFillCom(rules); }
        }
    }
}
