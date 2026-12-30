using System.Collections.Generic;
using System.IO;
using System.Linq;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;

namespace AiOffice.Tests;

public class WordDocxRendererTests
{
    [Fact]
    public void RenderDocxBytes_ProducesValidA4OpenXmlWithDotTabStops()
    {
        var blocks = new List<SemanticDocxBlock>
        {
            new SemanticDocxBlock { Type = "header_table", QuocHieu = "CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM", TieuNgu = "Độc lập - Tự do - Hạnh phúc" },
            new SemanticDocxBlock { Type = "date_line", Text = "Hà Nội, ngày 20 tháng 11 năm 2026" },
            new SemanticDocxBlock { Type = "title", Text = "ĐƠN XIN NGHỈ PHÉP" },
            new SemanticDocxBlock { Type = "recipient_list", Header = "Kính gửi:", Items = new List<string> { "Ban Giám đốc Công ty", "Phòng Hành chính Nhân sự" } },
            new SemanticDocxBlock { Type = "form_field", Label = "Tôi tên là:" },
            new SemanticDocxBlock
            {
                Type = "form_field",
                Fields = new List<DocxFormFieldItem>
                {
                    new DocxFormFieldItem { Label = "Sinh ngày" },
                    new DocxFormFieldItem { Label = "CCCD" }
                }
            },
            new SemanticDocxBlock { Type = "body_paragraph", Text = "Nay tôi làm đơn này kính đề nghị **Ban Giám đốc** xem xét chấp thuận." },
            new SemanticDocxBlock { Type = "signature_table", SignerTitle = "Người làm đơn", SignerNote = "(Ký, ghi rõ họ tên)", SignerName = "Nguyễn Văn A" }
        };

        var bytes = WordDocxRenderer.RenderDocxBytes(blocks);
        Assert.True(bytes.Length > 500);
        Assert.Equal((byte)'P', bytes[0]);
        Assert.Equal((byte)'K', bytes[1]);

        using var ms = new MemoryStream(bytes);
        using var wordDoc = WordprocessingDocument.Open(ms, false);
        var body = wordDoc.MainDocumentPart!.Document!.Body!;

        var sectPr = body.Elements<SectionProperties>().Single();
        var pageSize = sectPr.GetFirstChild<PageSize>()!;
        Assert.Equal(WordDocxRenderer.A4PageWidth, pageSize.Width!.Value);
        Assert.Equal(WordDocxRenderer.A4PageHeight, pageSize.Height!.Value);

        var pageMargin = sectPr.GetFirstChild<PageMargin>()!;
        Assert.Equal(WordDocxRenderer.MarginLeft, pageMargin.Left!.Value);

        // Verify dot leader tab stops exist (no hardcoded '.....' strings)
        var tabStops = body.Descendants<TabStop>().ToList();
        Assert.Contains(tabStops, t => t.Leader != null && t.Leader.Value == TabStopLeaderCharValues.Dot);
        var allTexts = string.Join(" ", body.Descendants<Text>().Select(t => t.Text));
        Assert.DoesNotContain(".....", allTexts);
        Assert.Contains("ĐƠN XIN NGHỈ PHÉP", allTexts);
        Assert.Contains("Nguyễn Văn A", allTexts);
    }

    [Fact]
    public void ParseTextToSemanticBlocks_ParsesVietnamesePetitionStructure()
    {
        var raw = @"CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM
Độc lập - Tự do - Hạnh phúc
Hà Nội, ngày 01 tháng 02 năm 2026
ĐƠN ĐỀ NGHỊ
Kính gửi:
- Ủy ban nhân dân phường
Tôi là: .................
Sinh ngày: ...... CCCD: ..........
Tôi viết đơn này để trình bày sự việc.
Người làm đơn
(Ký, ghi rõ họ tên)
Trần Thị B";

        var blocks = WordDocxRenderer.ParseTextToSemanticBlocks(raw);
        Assert.Contains(blocks, b => b.Type == "header_table");
        Assert.Contains(blocks, b => b.Type == "date_line");
        Assert.Contains(blocks, b => b.Type == "title" && b.Text == "ĐƠN ĐỀ NGHỊ");
        Assert.Contains(blocks, b => b.Type == "recipient_list");
        Assert.Contains(blocks, b => b.Type == "form_field" && b.Fields != null && b.Fields.Count == 2);
        Assert.Contains(blocks, b => b.Type == "body_paragraph");
        Assert.Contains(blocks, b => b.Type == "signature_table" && b.SignerName == "Trần Thị B");
    }
}
