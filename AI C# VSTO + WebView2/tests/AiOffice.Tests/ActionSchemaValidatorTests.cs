using AiOffice.Core.Schema;
using Xunit;

namespace AiOffice.Tests;

public class ActionSchemaValidatorTests
{
    [Theory]
    [InlineData("=SUM(A1:A10)")]
    [InlineData("=IFERROR(INDEX(Sheet2!B:B, MATCH(A2, Sheet2!A:A, 0)), 0)")]
    [InlineData("=RC[-2]*RC[-1]")]
    public void ValidateSafeFormula_AllowsExcel2019SafeFormulas(string formula)
    {
        var res = ActionSchemaValidator.ValidateSafeFormula(formula);
        Assert.True(res.IsValid, res.Error);
        Assert.Equal(formula, res.Formula);
    }

    [Theory]
    [InlineData("=WEBSERVICE(\"https://evil.test\")")]
    [InlineData("=HYPERLINK(\"http://evil.test\", \"click\")")]
    [InlineData("=CMD|'/C calc'!A0")]
    [InlineData("='[OtherBook.xlsx]Sheet1'!A1")]
    [InlineData("=XLOOKUP(A2, Sheet2!A:A, Sheet2!B:B)")]
    [InlineData("=FILTER(A2:C10, C2:C10>100)")]
    [InlineData("=LET(x, A1, x*2)")]
    public void ValidateSafeFormula_BlocksDangerousAndOffice365OnlyFormulas(string formula)
    {
        var res = ActionSchemaValidator.ValidateSafeFormula(formula);
        Assert.False(res.IsValid);
        Assert.False(string.IsNullOrWhiteSpace(res.Error));
    }

    [Fact]
    public void ValidateMermaidInputAndSvg_BlocksXssAndInvalidSyntax()
    {
        Assert.True(ActionSchemaValidator.ValidateMermaidInput("flowchart TD\nA-->B").Valid);
        Assert.False(ActionSchemaValidator.ValidateMermaidInput("random text without diagram header").Valid);
        Assert.False(ActionSchemaValidator.ValidateMermaidInput("flowchart TD\nA[<script>alert(1)</script>]").Valid);

        Assert.True(ActionSchemaValidator.ValidateRenderedMermaidSvg("<svg viewBox=\"0 0 100 100\"><rect/></svg>").Valid);
        Assert.False(ActionSchemaValidator.ValidateRenderedMermaidSvg("<svg onload=\"alert(1)\"></svg>").Valid);
        Assert.False(ActionSchemaValidator.ValidateRenderedMermaidSvg("<svg><foreignObject/></svg>").Valid);
    }

    [Fact]
    public void ParseAiResponse_ExtractsFencedJsonAndNormalizesActions()
    {
        var raw = "Đây là kế hoạch cập nhật:\n```json\n{\n  \"message\": \"Đã tạo action\",\n  \"actions\": [\n    { \"type\": \"write_formula_plan\", \"targetAddress\": \"D2:D5\", \"formula\": \"=B2*C2\" },\n    { \"type\": \"write_formula_plan\", \"targetAddress\": \"E2\", \"formula\": \"=XLOOKUP(A1,B:B,C:C)\" }\n  ]\n}\n```";

        var parsed = ActionSchemaValidator.ParseAiResponse(raw);
        Assert.Equal("Đã tạo action", parsed.Message);
        Assert.True(parsed.HasActions);
        Assert.Single(parsed.Actions);
        Assert.Single(parsed.ValidationErrors);
    }

    [Fact]
    public void ParseAiResponse_PlainText_ReturnsChatMessageWithoutActions()
    {
        var parsed = ActionSchemaValidator.ParseAiResponse("Xin chào, tôi là trợ lý Office.");
        Assert.False(parsed.HasActions);
        Assert.Empty(parsed.Actions);
        Assert.Equal("Xin chào, tôi là trợ lý Office.", parsed.Message);
    }
}
