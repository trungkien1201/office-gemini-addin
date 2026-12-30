using System;
using System.IO;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Threading;
using Xunit;

namespace AiOffice.Tests;

public class LiveOfficeComSmokeTests
{
    private static void RunOnStaThread(Action action)
    {
        ExceptionDispatchInfo? captured = null;
        var thread = new Thread(() =>
        {
            try
            {
                action();
            }
            catch (Exception ex)
            {
                captured = ExceptionDispatchInfo.Capture(ex);
            }
        });
        if (OperatingSystem.IsWindows())
        {
            thread.SetApartmentState(ApartmentState.STA);
        }
        thread.Start();
        thread.Join();
        captured?.Throw();
    }

    private static void ReleaseCom(object? comObj)
    {
        if (OperatingSystem.IsWindows() && comObj != null && Marshal.IsComObject(comObj))
        {
            try
            {
                Marshal.FinalReleaseComObject(comObj);
            }
            catch
            {
                // Ignore COM teardown races
            }
        }
    }

    [Fact]
    [Trait("Category", "LiveOfficeCom")]
    public void WordLiveCom_SortMergedRowsKeepsTheOtherTableAndUndo()
    {
        if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException();
        var path = Path.Combine(Path.GetTempPath(), $"aioffice_sort_{Guid.NewGuid():N}.docx");
        try
        {
            WordTableSortTests.WriteSortDocx(path);
            RunOnStaThread(() =>
            {
                if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException();
                dynamic app = Activator.CreateInstance(Type.GetTypeFromProgID("Word.Application")!)!;
                dynamic? doc = null;
                try
                {
                    app.Visible = false;
                    app.DisplayAlerts = 0;
                    doc = app.Documents.Open(path, AddToRecentFiles: false);
                    dynamic table = doc.Tables[1];
                    int start = table.Range.Start;
                    int end = table.Range.End;
                    string outside = (string)doc.Range(0, start).Text + "|" + (string)doc.Range(end, doc.Content.End).Text;
                    string initialXml = table.Range.WordOpenXML;
                    string otherXml = doc.Tables[2].Range.WordOpenXML;
                    var original = AiOffice.Core.Word.WordTableGrid.Parse(initialXml, 1);
                    var originalFingerprint = original.SortFingerprint;
                    var otherFingerprint = AiOffice.Core.Word.WordTableGrid.Parse(otherXml, 2).SortFingerprint;
                    var expected = original.Sort(new AiOffice.Core.Host.WordTableEditRequest
                    {
                        Row = 2, EndRow = 8, SortUnit = "contents", SortColumns = new() { 3, 4, 5 },
                        SortOrder = new() { 3, 2, 4, 5, 6, 7, 8 }
                    });
                    Assert.True(expected.Changed);
                    app.UndoRecord.StartCustomRecord("Gemini AI sắp xếp");
                    try
                    {
                        table.Delete();
                        doc.Range(start, start).InsertXML(expected.Xml);
                    }
                    finally { app.UndoRecord.EndCustomRecord(); }

                    Assert.Equal(2, (int)doc.Tables.Count);
                    dynamic sorted = doc.Tables[1].Range;
                    string actualXml = sorted.WordOpenXML;
                    var actual = AiOffice.Core.Word.WordTableGrid.Parse(actualXml, 1);
                    Assert.Equal(AiOffice.Core.Word.WordTableGrid.Parse(expected.Xml, 1).SortFingerprint, actual.SortFingerprint);
                    Assert.Equal("Bài A", actual.Data.Rows[1][3]);
                    Assert.Equal(outside, (string)doc.Range(0, sorted.Start).Text + "|" + (string)doc.Range(sorted.End, doc.Content.End).Text);
                    otherXml = doc.Tables[2].Range.WordOpenXML;
                    Assert.Equal(otherFingerprint, AiOffice.Core.Word.WordTableGrid.Parse(otherXml, 2).SortFingerprint);
                    Assert.True((bool)doc.Undo(1));
                    string restored = doc.Tables[1].Range.WordOpenXML;
                    Assert.Equal(originalFingerprint, AiOffice.Core.Word.WordTableGrid.Parse(restored, 1).SortFingerprint);
                }
                finally
                {
                    if (doc != null) doc.Close(false);
                    app.Quit(false);
                    ReleaseCom(doc);
                    ReleaseCom(app);
                }
            });
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    [Trait("Category", "LiveOfficeCom")]
    public void WordLiveCom_DeletesShiftColumnAndOneUndoRestoresMergedTable()
    {
        if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException();
        var path = Path.Combine(Path.GetTempPath(), $"aioffice_grid_{Guid.NewGuid():N}.docx");
        try
        {
            WordTableGridTests.WriteDocx(path);
            RunOnStaThread(() =>
            {
                if (!OperatingSystem.IsWindows()) throw new PlatformNotSupportedException();
                var progId = Type.GetTypeFromProgID("Word.Application");
                Assert.NotNull(progId);
                dynamic app = Activator.CreateInstance(progId!)!;
                dynamic? doc = null;
                try
                {
                    app.Visible = false;
                    app.DisplayAlerts = 0;
                    doc = app.Documents.Open(path, AddToRecentFiles: false);
                    dynamic sourceTable = doc.Tables[1];
                    dynamic range = sourceTable.Range;
                    string originalXml = range.WordOpenXML;
                    var grid = AiOffice.Core.Word.WordTableGrid.Parse(originalXml, 1);
                    Assert.Equal(6, grid.Data.ColCount);
                    Assert.False((bool)sourceTable.Uniform);
                    var column = AiOffice.Core.Word.WordTableGrid.ResolveColumn(grid.Data, "sáng/chiều");
                    Assert.Equal(2, column);
                    var updated = grid.DeleteColumn(column);
                    app.UndoRecord.StartCustomRecord("Gemini AI Xóa Cột Word");
                    try
                    {
                        int start = range.Start;
                        sourceTable.Delete();
                        doc.Range(start, start).InsertXML(updated);
                    }
                    finally { app.UndoRecord.EndCustomRecord(); }

                    Assert.Equal(2, (int)doc.Tables.Count);
                    string surroundingText = doc.Content.Text;
                    Assert.Contains("Nội dung trước bảng", surroundingText);
                    Assert.Contains("Nội dung sau bảng", surroundingText);
                    string nextTableText = doc.Tables[2].Range.Text;
                    Assert.Contains("Bảng kế tiếp", nextTableText);
                    string appliedXml = doc.Tables[1].Range.WordOpenXML;
                    var applied = AiOffice.Core.Word.WordTableGrid.Parse(appliedXml, 1).Data;
                    Assert.Equal(5, applied.ColCount);
                    Assert.Contains(applied.Cells, c => c.VerticalMerge == "restart" && c.Text == "Hai");
                    Assert.DoesNotContain(applied.Cells, c => c.Text == "sáng" || c.Text == "chiều");
                    Assert.Contains(applied.Cells, c => c.Text == "Điều chỉnh bổ sung");
                    Assert.Contains("EAF2F8", appliedXml, StringComparison.OrdinalIgnoreCase);
                    Assert.True((bool)doc.Undo(1));
                    Assert.Equal(2, (int)doc.Tables.Count);

                    string restoredXml = doc.Tables[1].Range.WordOpenXML;
                    var restored = AiOffice.Core.Word.WordTableGrid.Parse(restoredXml, 1).Data;
                    Assert.Equal(grid.Data.ColCount, restored.ColCount);
                    Assert.Equal(grid.Data.Cells.ConvertAll(c => (c.Row, c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text)),
                        restored.Cells.ConvertAll(c => (c.Row, c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text)));
                }
                finally
                {
                    if (doc != null) doc.Close(false);
                    app.Quit(false);
                    ReleaseCom(doc);
                    ReleaseCom(app);
                }
            });
        }
        finally
        {
            File.Delete(path);
        }
    }

    [Fact]
    [Trait("Category", "LiveOfficeCom")]
    public void WordLiveCom_SmokeTest_TableSmartArtShapeAndExportPdf()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var wordProgId = Type.GetTypeFromProgID("Word.Application");
        Assert.NotNull(wordProgId);

        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_livecom_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        var pdfPath = Path.Combine(tempDir, "word_smoke.pdf");

        try
        {
            RunOnStaThread(() =>
            {
                dynamic? wordApp = null;
                dynamic? docs = null;
                dynamic? doc = null;
                dynamic? content = null;
                dynamic? tableRange = null;
                dynamic? tables = null;
                dynamic? table = null;
                dynamic? shapes = null;
                dynamic? shape = null;
                dynamic? textFrame = null;
                dynamic? textRange = null;

                try
                {
                    wordApp = Activator.CreateInstance(wordProgId!);
                    Assert.NotNull(wordApp);
                    wordApp!.Visible = false;
                    wordApp.DisplayAlerts = 0; // wdAlertsNone

                    docs = wordApp.Documents;
                    doc = docs.Add();

                    content = doc.Content;
                    content.Text = "Kiểm thử LiveOfficeCom Word\r\n";

                    tableRange = doc.Content;
                    tableRange.Collapse(0); // wdCollapseEnd
                    tables = doc.Tables;
                    table = tables.Add(tableRange, 2, 2);
                    table.Cell(1, 1).Range.Text = "Hạng mục";
                    table.Cell(1, 2).Range.Text = "Trạng thái";
                    table.Cell(2, 1).Range.Text = "COM Interop";
                    table.Cell(2, 2).Range.Text = "Đạt";

                    shapes = doc.Shapes;
                    shape = shapes.AddShape(1, 72f, 200f, 180f, 60f); // msoShapeRectangle
                    shape.Left = 90f;
                    shape.Top = 220f;
                    textFrame = shape.TextFrame;
                    textRange = textFrame.TextRange;
                    textRange.Text = "Khối kiểm thử COM";

                    doc.ExportAsFixedFormat(pdfPath, 17); // wdExportFormatPDF
                }
                finally
                {
                    if (doc != null)
                    {
                        try { doc.Close(false); } catch { }
                    }
                    if (wordApp != null)
                    {
                        try { wordApp.Quit(false); } catch { }
                    }

                    ReleaseCom(textRange);
                    ReleaseCom(textFrame);
                    ReleaseCom(shape);
                    ReleaseCom(shapes);
                    ReleaseCom(table);
                    ReleaseCom(tables);
                    ReleaseCom(tableRange);
                    ReleaseCom(content);
                    ReleaseCom(doc);
                    ReleaseCom(docs);
                    ReleaseCom(wordApp);
                }
            });

            Assert.True(File.Exists(pdfPath), $"Expected PDF file at {pdfPath}");
            Assert.True(new FileInfo(pdfPath).Length > 0, "Expected exported Word PDF to be non-empty.");
        }
        finally
        {
            try
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
            catch
            {
                // Ignore temp cleanup locks
            }
        }
    }

    [Fact]
    [Trait("Category", "LiveOfficeCom")]
    public void ExcelLiveCom_SmokeTest_FormatChartPivotAndExportPdf()
    {
        if (!OperatingSystem.IsWindows())
        {
            return;
        }

        var excelProgId = Type.GetTypeFromProgID("Excel.Application");
        Assert.NotNull(excelProgId);

        var tempDir = Path.Combine(Path.GetTempPath(), "aioffice_livecom_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(tempDir);
        var pdfPath = Path.Combine(tempDir, "excel_smoke.pdf");

        try
        {
            RunOnStaThread(() =>
            {
                dynamic? excelApp = null;
                dynamic? workbooks = null;
                dynamic? wb = null;
                dynamic? sheet = null;
                dynamic? shapes = null;
                dynamic? chartShape = null;
                dynamic? chart = null;
                dynamic? sheets = null;
                dynamic? pivotSheet = null;
                dynamic? sourceRange = null;
                dynamic? pivotCaches = null;
                dynamic? pivotCache = null;
                dynamic? pivotTable = null;
                dynamic? rowField = null;
                dynamic? valField = null;
                dynamic? dataField = null;

                try
                {
                    excelApp = Activator.CreateInstance(excelProgId!);
                    Assert.NotNull(excelApp);
                    excelApp!.Visible = false;
                    excelApp.DisplayAlerts = false;

                    workbooks = excelApp.Workbooks;
                    wb = workbooks.Add();
                    sheet = wb.ActiveSheet;

                    sheet.Range["A1"].Value2 = "SanPham";
                    sheet.Range["B1"].Value2 = "SoLuong";
                    sheet.Range["C1"].Value2 = "DonGia";
                    sheet.Range["D1"].Value2 = "ThanhTien";

                    sheet.Range["A2"].Value2 = "Laptop";
                    sheet.Range["B2"].Value2 = 2;
                    sheet.Range["C2"].Value2 = 15000000;
                    sheet.Range["D2"].Formula = "=B2*C2";

                    sheet.Range["A3"].Value2 = "Chuot";
                    sheet.Range["B3"].Value2 = 5;
                    sheet.Range["C3"].Value2 = 300000;
                    sheet.Range["D3"].Formula = "=B3*C3";

                    sheet.Range["C2:D3"].NumberFormat = "#,##0";

                    shapes = sheet.Shapes;
                    chartShape = shapes.AddChart2(-1, 51, 300f, 20f, 360f, 220f); // xlColumnClustered
                    chart = chartShape.Chart;
                    sourceRange = sheet.Range["A1:D3"];
                    chart.SetSourceData(sourceRange);

                    sheets = wb.Worksheets;
                    pivotSheet = sheets.Add();
                    pivotSheet.Name = "Pivot";

                    string sourceRef = sourceRange.Address[true, true, 1, true];
                    pivotCaches = wb.PivotCaches();
                    pivotCache = pivotCaches.Create(1, sourceRef); // xlDatabase
                    pivotTable = pivotCache.CreatePivotTable(pivotSheet.Range["A3"], "LivePivotSmoke");

                    rowField = pivotTable.PivotFields("SanPham");
                    rowField.Orientation = 1; // xlRowField
                    valField = pivotTable.PivotFields("ThanhTien");
                    dataField = pivotTable.AddDataField(valField, "Tong ThanhTien", -4157); // xlSum

                    wb.ExportAsFixedFormat(0, pdfPath); // xlTypePDF
                }
                finally
                {
                    if (wb != null)
                    {
                        try { wb.Close(false); } catch { }
                    }
                    if (excelApp != null)
                    {
                        try { excelApp.Quit(); } catch { }
                    }

                    ReleaseCom(dataField);
                    ReleaseCom(valField);
                    ReleaseCom(rowField);
                    ReleaseCom(pivotTable);
                    ReleaseCom(pivotCache);
                    ReleaseCom(pivotCaches);
                    ReleaseCom(pivotSheet);
                    ReleaseCom(sheets);
                    ReleaseCom(sourceRange);
                    ReleaseCom(chart);
                    ReleaseCom(chartShape);
                    ReleaseCom(shapes);
                    ReleaseCom(sheet);
                    ReleaseCom(wb);
                    ReleaseCom(workbooks);
                    ReleaseCom(excelApp);
                }
            });

            Assert.True(File.Exists(pdfPath), $"Expected PDF file at {pdfPath}");
            Assert.True(new FileInfo(pdfPath).Length > 0, "Expected exported Excel PDF to be non-empty.");
        }
        finally
        {
            try
            {
                if (Directory.Exists(tempDir))
                {
                    Directory.Delete(tempDir, recursive: true);
                }
            }
            catch
            {
                // Ignore temp cleanup locks
            }
        }
    }
}
