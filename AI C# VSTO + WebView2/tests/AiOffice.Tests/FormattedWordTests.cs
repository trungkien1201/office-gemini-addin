using System.Text.Json;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace AiOffice.Tests;

public class FormattedWordTests
{
    [Fact]
    public void RichFragmentKeepsSizesInlineFormattingNativeListAndMergedBorderlessTable()
    {
        var blocks = JsonSerializer.Deserialize<List<SemanticDocxBlock>>("""
        [
          {"type":"heading","level":1,"fontSizePt":18,"text":"Kế hoạch"},
          {"type":"heading","level":2,"fontSizePt":14,"text":"Nội dung"},
          {"type":"paragraph","align":"justify","firstLinePt":25,"runs":[
            {"text":"quan trọng","letterCase":"upper","bold":true},
            {"text":" — ghi chú","italic":true,"underline":true,"fontSizePt":10}]},
          {"type":"list","numbered":true,"items":["Mục A","Mục B"]},
          {"type":"list","items":["Một mục bullet"]},
          {"type":"table","borders":false,"columnWidths":[40,30,30],"headerFill":"E5EDF7","rows":[
            [{"text":"Nhóm","colSpan":2},{"text":"Đơn vị"}],
            [{"text":"Loại","rowSpan":2},{"text":"A"},{"text":"1"}],
            [{"text":"B"},{"text":"2"}]
          ]},
          {"type":"table","borders":true,"rows":[[{"text":"Mục"},{"text":"Kết quả"}]]},
          {"type":"rule"}
        ]
        """, new JsonSerializerOptions { PropertyNameCaseInsensitive = true })!;
        var bytes = WordDocxRenderer.RenderDocxBytes(blocks, includePageSetup: false, strictBlocks: true);
        var layout = WordLayoutReadback.ReadDocx(bytes);
        Assert.Equal(new[] { 1, 2 }, layout.HeadingLevels);
        Assert.Equal(new[] { 3, 2 }, layout.TableColumns);
        Assert.Equal(1, layout.BorderlessTables);
        Assert.Equal(2, layout.MergedCells);
        Assert.Equal(3, layout.ListItems);
        Assert.Contains(36, layout.FontSizesHalfPt);
        Assert.Contains(20, layout.FontSizesHalfPt);
        Assert.True(layout.BoldRuns > 0 && layout.ItalicRuns > 0 && layout.UnderlinedRuns > 0);

        using var stream = new MemoryStream(bytes);
        using var document = WordprocessingDocument.Open(stream, false);
        var body = document.MainDocumentPart!.Document.Body!;
        Assert.Empty(body.Elements<SectionProperties>());
        Assert.Contains("QUAN TRỌNG", body.InnerText);
        Assert.Contains(body.Descendants<Shading>(), shading => shading.Fill?.Value == "E5EDF7");
        Assert.Contains(body.Descendants<ParagraphBorders>(), borders => borders.BottomBorder != null);
        Assert.Contains(document.MainDocumentPart.NumberingDefinitionsPart!.Numbering!.Descendants<NumberingFormat>(),
            format => format.Val?.Value == NumberFormatValues.Bullet);
        Assert.Contains(document.MainDocumentPart.NumberingDefinitionsPart!.Numbering!.Descendants<NumberingFormat>(),
            format => format.Val?.Value == NumberFormatValues.Decimal);
        Assert.Empty(layout.DifferencesFrom(WordLayoutReadback.ReadWordXml(body.OuterXml)));
    }

    [Fact]
    public void RichTableRejectsOverlappingSpansBeforeWriting()
    {
        var blocks = JsonSerializer.Deserialize<List<SemanticDocxBlock>>("""
        [{"type":"table","columnWidths":[50,50],"rows":[
          [{"text":"A"},{"text":"B","rowSpan":2}],
          [{"text":"C","colSpan":2}]
        ]}]
        """, new JsonSerializerOptions { PropertyNameCaseInsensitive = true });
        Assert.Throws<ArgumentException>(() => WordDocxRenderer.RenderDocxBytes(blocks, strictBlocks: true));
    }
}
