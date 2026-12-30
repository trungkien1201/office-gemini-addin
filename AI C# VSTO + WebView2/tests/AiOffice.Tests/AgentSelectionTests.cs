using AiOffice.Core.Agent;
using Xunit;

namespace AiOffice.Tests;

public sealed class AgentSelectionTests
{
    [Fact]
    public void ExcelPinsSheetWithTheSameAddressOnAnotherSheet()
    {
        var selection = new AgentSelection { SheetName = "Tháng 2", Address = "B2:B5", Areas = 1 };
        string? sheet = null;
        string? address = "$B$2:$B$5";
        Assert.Empty(selection.ResolveExcel(ref sheet, ref address));
        Assert.Equal("Tháng 2", sheet);
        sheet = "Tháng 1";
        Assert.NotEmpty(selection.ResolveExcel(ref sheet, ref address));
        selection.Areas = 2;
        sheet = null;
        Assert.NotEmpty(selection.ResolveExcel(ref sheet, ref address));
    }

    [Fact]
    public void WordPinsTableTwoAndRejectsAColumnSpanningSelection()
    {
        var selection = new AgentSelection { TableIndex = 2, Column = 2, ColumnSpan = 1 };
        Assert.Empty(selection.ResolveWord(null, null, out var table, out var column));
        Assert.Equal(2, table);
        Assert.Equal(2, column);
        Assert.NotEmpty(selection.ResolveWord(1, 2, out _, out _));
        selection.ColumnSpan = 2;
        Assert.Contains("2–3", selection.ResolveWord(null, null, out _, out _));
    }

    [Theory]
    [InlineData("xóa cột này")]
    [InlineData("chỉ chuẩn hóa ngày trong vùng này")]
    public void RecognizesSelectionRequests(string goal) => Assert.True(AgentSelection.IsSelectionRequest(goal));
}
