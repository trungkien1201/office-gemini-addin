using System.Collections.Generic;
using AiOffice.Core.Excel;
using Xunit;

namespace AiOffice.Tests;

public class WorkbookScanAnalyzerTests
{
    [Theory]
    [InlineData(null, "empty")]
    [InlineData("", "empty")]
    [InlineData("=SUM(A1:A5)", "formula")]
    [InlineData("true", "boolean")]
    [InlineData("123.45", "number")]
    [InlineData("2026-11-27", "date")]
    [InlineData("0912345678", "phone")]
    [InlineData("Nguyễn Văn A", "text")]
    public void InferCellType_ClassifiesExpectedTypes(object? input, string expected)
    {
        Assert.Equal(expected, WorkbookScanAnalyzer.InferCellType(input));
    }

    [Fact]
    public void ColIndexAndLetterConversions_RoundTripCleanly()
    {
        Assert.Equal("A", WorkbookScanAnalyzer.ColIndexToLetter(0));
        Assert.Equal("Z", WorkbookScanAnalyzer.ColIndexToLetter(25));
        Assert.Equal("AA", WorkbookScanAnalyzer.ColIndexToLetter(26));
        Assert.Equal(0, WorkbookScanAnalyzer.LetterToColIndex("A"));
        Assert.Equal(26, WorkbookScanAnalyzer.LetterToColIndex("AA"));
    }

    [Fact]
    public void ExtractCrossSheetRefs_DetectsQuotedAndUnquotedSheets()
    {
        var refs = WorkbookScanAnalyzer.ExtractCrossSheetRefs(new[]
        {
            "=VLOOKUP(A2, 'Doanh thu T1'!A:D, 3, FALSE)",
            "=SUM(SanPham!C2:C10)"
        });
        Assert.Contains("Doanh thu T1", refs);
        Assert.Contains("SanPham", refs);
    }

    [Fact]
    public void GenerateWorkbookDigest_SummarizesSheetsAndErrors()
    {
        var scan = new WorkbookScanResult
        {
            Summary = new WorkbookScanSummary { TotalSheets = 1, TotalFormulas = 2, TotalErrors = 1 },
            Sheets = new List<SheetScanInfo>
            {
                new SheetScanInfo
                {
                    Name = "BanHang",
                    Address = "A1:D10",
                    RowCount = 10,
                    ColumnCount = 4,
                    Fingerprint = "abcd1234",
                    Columns = new List<ColumnScanInfo>
                    {
                        new ColumnScanInfo { Letter = "D", Header = "ThanhTien", InferredType = "formula", HasFormulas = true, SampleFormulasR1C1 = new List<string> { "=RC[-2]*RC[-1]" } }
                    },
                    Errors = new List<CellFormulaError>
                    {
                        new CellFormulaError { Cell = "D5", Error = "#DIV/0!" }
                    }
                }
            }
        };

        var digest = WorkbookScanAnalyzer.GenerateWorkbookDigest(scan);
        Assert.Contains("BanHang", digest);
        Assert.Contains("#DIV/0!", digest);
        Assert.Contains("=RC[-2]*RC[-1]", digest);
    }

    [Fact]
    public void GenerateWorkbookDigest_IncludesRichSheetMetadataWhenPresent()
    {
        var scan = new WorkbookScanResult
        {
            Summary = new WorkbookScanSummary { TotalSheets = 1, TotalFormulas = 0, TotalErrors = 0 },
            Sheets = new List<SheetScanInfo>
            {
                new SheetScanInfo
                {
                    Name = "Dashboard",
                    Address = "A1:H50",
                    RowCount = 50,
                    ColumnCount = 8,
                    Tables = new List<string> { "tblSales(A1:D50)" },
                    Charts = new List<string> { "Chart 1 (Column)" },
                    PivotTables = new List<string> { "PivotSales" },
                    ShapeCount = 2,
                    Shapes = new List<string> { "Logo", "NoteBox" },
                    HasAutoFilter = true,
                    AutoFilterRange = "A1:D50",
                    HasFreezePanes = true,
                    FreezeLocation = "B2",
                    PageSetupSummary = "A4 Landscape"
                }
            }
        };

        var digest = WorkbookScanAnalyzer.GenerateWorkbookDigest(scan);
        Assert.Contains("tblSales(A1:D50)", digest);
        Assert.Contains("Chart 1 (Column)", digest);
        Assert.Contains("PivotSales", digest);
        Assert.Contains("Shapes (2): Logo, NoteBox", digest);
        Assert.Contains("AutoFilter: A1:D50", digest);
        Assert.Contains("FreezePanes: B2", digest);
        Assert.Contains("PageSetup: A4 Landscape", digest);
    }
}
