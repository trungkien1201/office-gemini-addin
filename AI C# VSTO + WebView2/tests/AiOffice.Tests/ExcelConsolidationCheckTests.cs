using AiOffice.Core.Excel;
using Xunit;

namespace AiOffice.Tests;

public class ExcelConsolidationCheckTests
{
    [Fact]
    public void AlignsReorderedSheetsAndDetectsReadBackMismatch()
    {
        var rows = ExcelConsolidationCheck.AlignRows(new[]
        {
            ("Tháng 1", new List<List<string>> { new() { "Mã", "Tiền" }, new() { "A", "100" } }),
            ("Tháng 2", new List<List<string>> { new() { " tiền ", "MÃ" }, new() { "-20", "B" } })
        }, true);
        Assert.Equal(new[] { "Mã", "Tiền" }, rows[0].Cells);
        Assert.Equal(new[] { "B", "-20" }, rows[2].Cells);
        var expected = new object[,] { { "Mã", "Tiền" }, { "A", 100d }, { "B", -20d } };
        var actual = new List<List<object?>> { new() { "Mã", "Tiền" }, new() { "A", 100d }, new() { "B", -20d } };
        Assert.Null(ExcelConsolidationCheck.FindMismatch(expected, actual));
        actual[2][1] = 20d;
        Assert.Contains("dòng 3, cột 2", ExcelConsolidationCheck.FindMismatch(expected, actual));
        actual.RemoveAt(2);
        Assert.Contains("Số dòng", ExcelConsolidationCheck.FindMismatch(expected, actual));
    }

    [Fact]
    public void MovesTypedCellsWithTheirSourceColumn()
    {
        ExcelConsolidationCell Text(string value) => new() { Value = value, IsSourceText = true };
        var sources = new[]
        {
            ("S1", new List<List<ExcelConsolidationCell>> { new() { Text("Mã"), Text("Ngày"), Text("Tiền") },
                new() { Text("00123"), new() { Value = 46000d, NumberFormat = "dd/mm/yyyy" }, new() { Value = -20d } } }),
            ("S2", new List<List<ExcelConsolidationCell>> { new() { Text("Tiền"), Text("Mã"), Text("Ngày") },
                new() { new() { Value = 8d }, Text("00012"), new() } })
        };
        var result = ExcelConsolidationCheck.AlignRows(sources, true, cell => cell.Value?.ToString() ?? "",
            Text, new ExcelConsolidationCell());
        Assert.Equal("00123", result[1].Cells[0].Value);
        Assert.Equal("dd/mm/yyyy", result[1].Cells[1].NumberFormat);
        Assert.Equal(-20d, result[1].Cells[2].Value);
        Assert.Equal("00012", result[2].Cells[0].Value);
        Assert.Null(result[2].Cells[1].Value);
        Assert.True(AiOffice.Core.Excel.VietnameseEncodingConverter.IsAmbiguousNumericDate("03/04/2026"));
        Assert.False(AiOffice.Core.Excel.VietnameseEncodingConverter.IsAmbiguousNumericDate("13/04/2026"));
    }

    [Fact]
    public void AmbiguousHeadersFailBeforeAnyWrite()
    {
        var sources = new[] { ("Sheet 1", new List<List<string>> { new() { "Tiền", " tiền " }, new() { "1", "2" } }) };
        Assert.Contains("tiêu đề trùng", Assert.Throws<InvalidOperationException>(() =>
            ExcelConsolidationCheck.AlignRows(sources, true)).Message);
    }
}
