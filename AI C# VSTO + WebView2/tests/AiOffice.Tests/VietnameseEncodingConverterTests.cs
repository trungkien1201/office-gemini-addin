using System;
using System.Collections.Generic;
using System.IO;
using AiOffice.Core.Excel;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using Xunit;

namespace AiOffice.Tests;

public class VietnameseEncodingConverterTests
{
    [Fact]
    public void ConvertTcvn3ToUnicode_ConvertsVietnameseLegacyCharactersAccurately()
    {
        var tcvn3 = "C\u00ABng h\u00DFa x\u00B7 h\u00E9i Vi\u00D6t Nam - \u00A7\u00E8ng \u00B8p";
        var converted = VietnameseEncodingConverter.ConvertTcvn3ToUnicode(tcvn3);
        Assert.Equal("Công hòa xã hội Việt Nam - Đống áp", converted);

        Assert.Equal(string.Empty, VietnameseEncodingConverter.ConvertTcvn3ToUnicode(null));
        Assert.Equal("ASCII 123", VietnameseEncodingConverter.ConvertTcvn3ToUnicode("ASCII 123"));
    }

    [Fact]
    public void ConvertVniToUnicode_ConvertsVniWindowsPairsAndSinglesAccurately()
    {
        var vni = "Nguye\u00E3n Va\u00EAn A - \u00D1a\u00F8 La\u00EFt - Co\u00E2ng nghie\u00E4p";
        var converted = VietnameseEncodingConverter.ConvertVniToUnicode(vni);
        Assert.Equal("Nguyễn Văn A - Đà Lạt - Công nghiệp", converted);

        Assert.Equal(string.Empty, VietnameseEncodingConverter.ConvertVniToUnicode(string.Empty));
    }

    [Fact]
    public void DetectEncodingAndConvertToUnicodeAuto_HandlesTcvn3VniAndUnicode()
    {
        var tcvn3 = "C\u00ABng h\u00DFa x\u00B7 h\u00E9i Vi\u00D6t Nam";
        Assert.Equal("tcvn3", VietnameseEncodingConverter.DetectEncoding(tcvn3));
        Assert.Equal("Công hòa xã hội Việt Nam", VietnameseEncodingConverter.ConvertToUnicode(tcvn3, "auto"));

        var vni = "Nguye\u00E3n Va\u00EAn A - \u00D1a\u00F8 La\u00EFt";
        Assert.Equal("vni", VietnameseEncodingConverter.DetectEncoding(vni));
        Assert.Equal("Nguyễn Văn A - Đà Lạt", VietnameseEncodingConverter.ConvertToUnicode(vni, "auto"));

        var unicode = "Cộng hòa xã hội chủ nghĩa Việt Nam";
        Assert.Equal("unicode", VietnameseEncodingConverter.DetectEncoding(unicode));
        Assert.Equal(unicode, VietnameseEncodingConverter.ConvertToUnicode(unicode, "auto"));
    }

    [Theory]
    [InlineData("Hoàng Văn A")]
    [InlineData("Toàn bộ kế hoạch")]
    [InlineData("Toán học ứng dụng")]
    [InlineData("Hóa đơn bán hàng")]
    [InlineData("Hoá đơn GTGT")]
    [InlineData("Tôi cô Hoàng đi làm")]
    public void DetectEncodingAndAutoConvert_DoesNotMisclassifyUnicodeWordsAsVni(string unicodeText)
    {
        Assert.Equal("unicode", VietnameseEncodingConverter.DetectEncoding(unicodeText));
        Assert.Equal(unicodeText, VietnameseEncodingConverter.ConvertToUnicode(unicodeText, "auto"));
    }

    [Fact]
    public void DetectEncodingAndAutoConvert_StillDetectsRealVniWithSameBaseLetters()
    {
        Assert.Equal("vni", VietnameseEncodingConverter.DetectEncoding("Hoaøng Vaên A"));
        Assert.Equal("Hoàng Văn A", VietnameseEncodingConverter.ConvertToUnicode("Hoaøng Vaên A", "auto"));

        Assert.Equal("vni", VietnameseEncodingConverter.DetectEncoding("Coäng hoøa"));
        Assert.Equal("Cộng hòa", VietnameseEncodingConverter.ConvertToUnicode("Coäng hoøa", "auto"));
    }

    [Theory]
    [InlineData("25/12/2026", 2026, 12, 25)]
    [InlineData("5-1-2026", 2026, 1, 5)]
    [InlineData("2026-03-15", 2026, 3, 15)]
    [InlineData("25/12/2026 14:30", 2026, 12, 25)]
    public void TryParseVietnameseDate_ParsesValidDates(string input, int year, int month, int day)
    {
        var ok = VietnameseEncodingConverter.TryParseVietnameseDate(input, out var parsed);
        Assert.True(ok);
        Assert.Equal(year, parsed.Year);
        Assert.Equal(month, parsed.Month);
        Assert.Equal(day, parsed.Day);
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("31/02/2026")]
    [InlineData("not-a-date")]
    [InlineData("2026.12.25")]
    public void TryParseVietnameseDate_ReturnsFalseForInvalidStrings(string? input)
    {
        Assert.False(VietnameseEncodingConverter.TryParseVietnameseDate(input, out _));
    }

    [Fact]
    public void ParseDelimitedRows_HandlesQuotedCsvSemicolonAndTab()
    {
        var csv = "\"Nguyễn, Văn A\",\"Phòng \"\"Kỹ thuật\"\"\",1500\r\n\"Trần Thị B\",Hà Nội,2000\r\n";
        var csvRows = VietnameseEncodingConverter.ParseDelimitedRows(csv, ",");
        Assert.Equal(2, csvRows.Count);
        Assert.Equal(new[] { "Nguyễn, Văn A", "Phòng \"Kỹ thuật\"", "1500" }, csvRows[0]);
        Assert.Equal(new[] { "Trần Thị B", "Hà Nội", "2000" }, csvRows[1]);

        var semi = "Ma;Ten;Gia\nSP01;Bút bi;5000";
        var semiRows = VietnameseEncodingConverter.ParseDelimitedRows(semi);
        Assert.Equal(2, semiRows.Count);
        Assert.Equal(new[] { "SP01", "Bút bi", "5000" }, semiRows[1]);

        var tsv = "Cot1\tCot2\nVal1\tVal2";
        var tsvRows = VietnameseEncodingConverter.ParseDelimitedRows(tsv, "\\t");
        Assert.Equal(2, tsvRows.Count);
        Assert.Equal(new[] { "Val1", "Val2" }, tsvRows[1]);
    }

    [Fact]
    public void ReadSpreadsheetRowsFromXlsx_ReadsSharedStringsInlineStringsNumbersBooleansAndNamedSheet()
    {
        var xlsxBytes = CreateTestXlsxBytes();

        // Default first sheet ("DoanhThu")
        var sheet1Rows = VietnameseEncodingConverter.ReadSpreadsheetRowsFromXlsx(xlsxBytes);
        Assert.Equal(2, sheet1Rows.Count);
        Assert.Equal(new[] { "SanPham", "", "ThanhTien", "Active" }, sheet1Rows[0]); // B1 skipped -> padded empty
        Assert.Equal(new[] { "Laptop", "2", "30000000", "TRUE" }, sheet1Rows[1]);

        // Named second sheet ("NhanSu")
        var sheet2Rows = VietnameseEncodingConverter.ReadSpreadsheetRowsFromXlsx(xlsxBytes, "NhanSu");
        Assert.Single(sheet2Rows);
        Assert.Equal(new[] { "Nguyễn Văn An", "Kế toán" }, sheet2Rows[0]);
    }

    private static byte[] CreateTestXlsxBytes()
    {
        using var ms = new MemoryStream();
        using (var doc = SpreadsheetDocument.Create(ms, SpreadsheetDocumentType.Workbook))
        {
            var wbPart = doc.AddWorkbookPart();
            wbPart.Workbook = new Workbook();

            var sstPart = wbPart.AddNewPart<SharedStringTablePart>();
            sstPart.SharedStringTable = new SharedStringTable(
                new SharedStringItem(new DocumentFormat.OpenXml.Spreadsheet.Text("SanPham")),
                new SharedStringItem(new DocumentFormat.OpenXml.Spreadsheet.Text("ThanhTien")),
                new SharedStringItem(new DocumentFormat.OpenXml.Spreadsheet.Text("Laptop")));
            sstPart.SharedStringTable.Save();

            var wsPart1 = wbPart.AddNewPart<WorksheetPart>();
            wsPart1.Worksheet = new Worksheet(new SheetData(
                new Row(
                    new Cell { CellReference = "A1", DataType = CellValues.SharedString, CellValue = new CellValue("0") },
                    // Skip B1 intentionally to test sparse column padding
                    new Cell { CellReference = "C1", DataType = CellValues.SharedString, CellValue = new CellValue("1") },
                    new Cell { CellReference = "D1", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Active")) })
                { RowIndex = 1 },
                new Row(
                    new Cell { CellReference = "A2", DataType = CellValues.SharedString, CellValue = new CellValue("2") },
                    new Cell { CellReference = "B2", CellValue = new CellValue("2") },
                    new Cell { CellReference = "C2", CellValue = new CellValue("30000000") },
                    new Cell { CellReference = "D2", DataType = CellValues.Boolean, CellValue = new CellValue("1") })
                { RowIndex = 2 }));
            wsPart1.Worksheet.Save();

            var wsPart2 = wbPart.AddNewPart<WorksheetPart>();
            wsPart2.Worksheet = new Worksheet(new SheetData(
                new Row(
                    new Cell { CellReference = "A1", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Nguyễn Văn An")) },
                    new Cell { CellReference = "B1", DataType = CellValues.InlineString, InlineString = new InlineString(new DocumentFormat.OpenXml.Spreadsheet.Text("Kế toán")) })
                { RowIndex = 1 }));
            wsPart2.Worksheet.Save();

            var sheets = wbPart.Workbook.AppendChild(new Sheets());
            sheets.Append(
                new Sheet { Id = wbPart.GetIdOfPart(wsPart1), SheetId = 1, Name = "DoanhThu" },
                new Sheet { Id = wbPart.GetIdOfPart(wsPart2), SheetId = 2, Name = "NhanSu" });
            wbPart.Workbook.Save();
        }
        return ms.ToArray();
    }
}
