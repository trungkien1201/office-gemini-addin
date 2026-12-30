using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Excel;
using Xunit;

namespace AiOffice.Tests;

public class ExcelReconciliationTests
{
    [Fact]
    public void ReportsMissingKeysDuplicatesAndDifference()
    {
        var left = new ExcelReconciliationSide();
        var right = new ExcelReconciliationSide();
        left.Add(" 001 ", "A2", "B2", 10d);
        left.Add("001", "A3", "B3", 5d);
        left.Add("A", "A4", "B4", 4d);
        right.Add("001", "D2", "E2", 13d);
        right.Add("a", "D3", "E3", 5d);

        using var result = JsonDocument.Parse(JsonSerializer.Serialize(ExcelReconciliationSide.Compare(left, right, true)));
        var root = result.RootElement;
        Assert.Equal("A", root.GetProperty("onlyLeft")[0].GetString());
        Assert.Equal("a", root.GetProperty("onlyRight")[0].GetString());
        Assert.Equal(1, root.GetProperty("left").GetProperty("DuplicateRows").GetInt32());
        Assert.Equal(1m, root.GetProperty("difference").GetDecimal());
        Assert.False(root.GetProperty("verified").GetBoolean());
    }

    [Fact]
    public void RejectsNonNumericAmountAndVerifiesEqualTables()
    {
        var left = new ExcelReconciliationSide();
        var right = new ExcelReconciliationSide();
        left.Add("001", "A2", "B2", 10d);
        right.Add("001", "D2", "E2", 10d);
        using var equal = JsonDocument.Parse(JsonSerializer.Serialize(ExcelReconciliationSide.Compare(left, right, true)));
        Assert.True(equal.RootElement.GetProperty("verified").GetBoolean());

        right.Add("002", "D3", "E3", "#VALUE!");
        using var invalid = JsonDocument.Parse(JsonSerializer.Serialize(ExcelReconciliationSide.Compare(left, right, true)));
        Assert.Equal(JsonValueKind.Null, invalid.RootElement.GetProperty("difference").ValueKind);
        Assert.Equal("E3", invalid.RootElement.GetProperty("right").GetProperty("invalidAmounts")[0].GetString());
        Assert.False(invalid.RootElement.GetProperty("verified").GetBoolean());
    }

    [Fact]
    public void ToolIsPublishedOnlyToExcelHosts()
    {
        Assert.Contains(OfficeAgentTools.GetOpenAiToolsDeclaration("excel"), tool => tool.Function?.Name == "reconcile_excel_tables");
        Assert.DoesNotContain(OfficeAgentTools.GetOpenAiToolsDeclaration("word"), tool => tool.Function?.Name == "reconcile_excel_tables");
    }
}
