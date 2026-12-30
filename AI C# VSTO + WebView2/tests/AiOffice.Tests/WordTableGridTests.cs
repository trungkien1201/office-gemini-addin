using System.Text;
using System.Xml.Linq;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace AiOffice.Tests;

public class WordTableGridTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    [Fact]
    public void FingerprintIgnoresExportSessionIdsButDetectsTextAndStyleChanges()
    {
        var doc = Fixture();
        var before = WordTableGrid.Parse(FlatOpc(doc), 1).StructuralFingerprint;
        var firstRow = doc.Descendants(W + "tr").First();
        firstRow.SetAttributeValue(W + "rsidR", "00001234");
        Assert.Equal(before, WordTableGrid.Parse(FlatOpc(doc), 1).StructuralFingerprint);
        firstRow.Descendants(W + "shd").First().SetAttributeValue(W + "fill", "ABC123");
        var changedStyle = WordTableGrid.Parse(FlatOpc(doc), 1).StructuralFingerprint;
        Assert.NotEqual(before, changedStyle);
        firstRow.Descendants(W + "t").First().Value = "Changed";
        Assert.NotEqual(changedStyle, WordTableGrid.Parse(FlatOpc(doc), 1).StructuralFingerprint);
    }

    [Fact]
    public void DeletesShiftColumnAndPreservesOtherCellsAndVerticalMerges()
    {
        var document = Fixture();
        var originalRows = document.Descendants(W + "tr").ToArray();
        var grid = WordTableGrid.Parse(FlatOpc(document), 1);
        Assert.Equal(6, grid.Data.ColCount);
        Assert.Equal(2, WordTableGrid.ResolveColumn(grid.Data, "sáng/chiều"));

        var editedXml = grid.DeleteColumn(2);
        var edited = WordTableGrid.Parse(editedXml, 1);
        Assert.Equal(5, edited.Data.ColCount);
        Assert.Equal(5, edited.Data.RowCount);
        Assert.DoesNotContain(edited.Data.Cells, c => c.Text == "sáng" || c.Text == "chiều");
        Assert.Contains(edited.Data.Cells, c => c.Row == 1 && c.StartColumn == 1 && c.ColumnSpan == 1 && c.Text == "Thứ");
        Assert.Contains(edited.Data.Cells, c => c.Row == 5 && c.StartColumn == 1 && c.VerticalMerge == "continue");

        var remainingRows = XDocument.Parse(editedXml).Descendants(W + "tr").ToArray();
        for (var index = 0; index < remainingRows.Length; index++)
        {
            var sourceCells = originalRows[index].Elements(W + "tc").Where((_, i) => index == 0 ? i != 0 : i != 1);
            var targetCells = remainingRows[index].Elements(W + "tc").Where((_, i) => index != 0 || i != 0);
            Assert.Equal(sourceCells.Select(cell => cell.ToString()), targetCells.Select(cell => cell.ToString()));
        }
    }

    [Fact]
    public void DeletesColumnFromUniformGridAndLeavesOnlyTargetTableInPayload()
    {
        var document = Fixture();
        var table = document.Descendants(W + "tbl").Single();
        var header = table.Elements(W + "tr").First();
        header.ReplaceNodes(Cell("Ngày"), Cell("Buổi"), Cell("Tiết"), Cell("Môn"), Cell("Tên bài dạy"), Cell("Điều chỉnh bổ sung"));
        table.Descendants(W + "vMerge").Remove();
        table.AddBeforeSelf(new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", "Ngoài bảng"))));
        var result = WordTableGrid.Parse(FlatOpc(document), 1).DeleteColumn(2);
        Assert.DoesNotContain("Ngoài bảng", result);
        Assert.Equal(5, WordTableGrid.Parse(result, 1).Data.ColCount);
    }

    [Fact]
    public void AmbiguousLabelReturnsTheCandidateColumns()
    {
        var document = Fixture();
        var headerCells = document.Descendants(W + "tr").First().Elements(W + "tc").ToArray();
        headerCells[2].Descendants(W + "t").Single().Value = "sáng/chiều";

        var grid = WordTableGrid.Parse(FlatOpc(document), 1);
        var error = Assert.Throws<InvalidOperationException>(() => WordTableGrid.ResolveColumn(grid.Data, "sáng/chiều"));
        Assert.Contains("2, 4", error.Message);
    }

    [Fact]
    public void RejectsRaggedRowsAndBrokenVerticalMerges()
    {
        var ragged = Fixture();
        var row = ragged.Descendants(W + "tr").Last();
        row.Elements(W + "tc").Last().Remove();
        row.AddFirst(new XElement(W + "trPr", new XElement(W + "gridAfter", new XAttribute(W + "val", 1))));
        var grid = WordTableGrid.Parse(FlatOpc(ragged), 1);
        Assert.Contains("lưới khuyết", Assert.Throws<InvalidOperationException>(() => grid.DeleteColumn(2)).Message);

        var broken = Fixture();
        broken.Descendants(W + "vMerge").First().Remove();
        var brokenGrid = WordTableGrid.Parse(FlatOpc(broken), 1);
        Assert.Contains("gộp dọc", Assert.Throws<InvalidOperationException>(() => brokenGrid.DeleteColumn(2)).Message);
    }

    internal static void WriteDocx(string path)
    {
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var document = Fixture();
        var table = document.Descendants(W + "tbl").Single();
        table.AddBeforeSelf(Paragraph("Nội dung trước bảng"));
        table.AddAfterSelf(Paragraph("Nội dung sau bảng"),
            new XElement(W + "tbl", new XElement(W + "tblPr"),
                new XElement(W + "tblGrid", new XElement(W + "gridCol", new XAttribute(W + "w", 1200))),
                new XElement(W + "tr", Cell("Bảng kế tiếp"))));
        using var xml = new MemoryStream(Encoding.UTF8.GetBytes(document.ToString(SaveOptions.DisableFormatting)));
        doc.AddMainDocumentPart().FeedData(xml);
    }

    private static XElement Fixture()
    {
        var table = new XElement(W + "tbl", new XElement(W + "tblPr"),
            new XElement(W + "tblGrid", new[] { 900, 600, 900, 1100, 2900, 1600 }
                .Select(width => new XElement(W + "gridCol", new XAttribute(W + "w", width)))),
            new XElement(W + "tr", Cell("Thứ", span: 2), Cell("Tiết"), Cell("Môn"), Cell("Tên bài dạy"), Cell("Điều chỉnh bổ sung")));

        for (var period = 1; period <= 4; period++)
        {
            table.Add(new XElement(W + "tr",
                Cell(period == 1 ? "Hai" : "", merge: period == 1 ? "restart" : "continue"),
                Cell(period == 1 ? "sáng" : period == 3 ? "chiều" : "", merge: period % 2 == 1 ? "restart" : "continue",
                    verticalText: true),
                Cell(period.ToString()), Cell("Tiếng Việt"), Cell("Đọc và trả lời câu hỏi"), Cell("Giữ định dạng")));
        }
        return new XElement(W + "document", new XAttribute(XNamespace.Xmlns + "w", W), new XElement(W + "body", table));
    }

    private static XElement Paragraph(string text) =>
        new XElement(W + "p", new XElement(W + "r", new XElement(W + "t", text)));

    private static XElement Cell(string text, int span = 1, string? merge = null, bool verticalText = false) =>
        new XElement(W + "tc",
            new XElement(W + "tcPr",
                span > 1 ? new XElement(W + "gridSpan", new XAttribute(W + "val", span)) : null,
                merge != null ? new XElement(W + "vMerge", new XAttribute(W + "val", merge)) : null,
                new XElement(W + "shd", new XAttribute(W + "fill", "EAF2F8")),
                verticalText ? new XElement(W + "textDirection", new XAttribute(W + "val", "btLr")) : null),
            new XElement(W + "p", new XElement(W + "r", new XElement(W + "rPr", new XElement(W + "b")), new XElement(W + "t", text))));

    private static string FlatOpc(XElement document) => new XElement(Pkg + "package",
        new XElement(Pkg + "part", new XAttribute(Pkg + "name", "/word/document.xml"),
            new XElement(Pkg + "xmlData", document))).ToString();
}
