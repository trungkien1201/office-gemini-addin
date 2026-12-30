using System.Text;
using System.Xml.Linq;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using Xunit;

namespace AiOffice.Tests;

public class WordTableSortTests
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace Pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";

    [Fact]
    public void SortsRowsStablyWithHeaderDuplicatesAndBlank()
    {
        var table = Table(
            Row(Cell("Cost"), Cell("Code")),
            Row(Cell("2"), Cell("first")), Row(Cell(""), Cell("blank")),
            Row(Cell("1"), Cell("lowest")), Row(Cell("2"), Cell("second")));
        table.Elements(W + "tr").First().AddFirst(new XElement(W + "trPr", new XElement(W + "tblHeader")));
        var original = Grid(table);
        var plan = original.Sort(new WordTableEditRequest
            { Row = 2, EndRow = 5, Column = 1, SortDirection = "asc", SortKeyType = "number", SortUnit = "rows" });
        var after = WordTableGrid.Parse(plan.Xml, 1);
        Assert.Equal(new[] { "Code", "lowest", "first", "second", "blank" }, after.Data.Rows.Select(r => r[1]));
        Assert.NotNull(XDocument.Parse(plan.Xml).Descendants(W + "tblHeader").Single());
        var same = after.Sort(new WordTableEditRequest
            { Row = 2, EndRow = 5, Column = 1, SortDirection = "asc", SortKeyType = "number", SortUnit = "rows" });
        Assert.False(same.Changed);
    }

    [Fact]
    public void MovesLessonContentTogetherAndKeepsMergedDayAndSlotFormatting()
    {
        var table = WeeklyTable();
        var original = Grid(table);
        var result = original.Sort(new WordTableEditRequest
            { Row = 2, EndRow = 8, SortUnit = "contents", SortColumns = new() { 3, 4, 5 }, SortOrder = new() { 3, 2, 4, 5, 6, 7, 8 } });
        var data = WordTableGrid.Parse(result.Xml, 1).Data;
        Assert.Equal(new[] { "Thứ Hai", "1", "Tiếng Việt", "Bài A", "Ghi chú A" }, data.Rows[1]);
        Assert.Equal(new[] { "", "2", "HĐTN", "Sinh hoạt", "Ghi chú B" }, data.Rows[2]);
        Assert.Equal(1, data.Cells.Count(cell => cell.StartColumn == 1 && cell.VerticalMerge == "restart"));
        Assert.Equal(6, data.Cells.Count(cell => cell.StartColumn == 1 && cell.VerticalMerge == "continue"));
        var updated = XDocument.Parse(result.Xml).Descendants(W + "tbl").Single();
        Assert.Equal(table.Descendants(W + "tcPr").Select(node => node.ToString()), updated.Descendants(W + "tcPr").Select(node => node.ToString()));
        Assert.Equal(table.Descendants(W + "pPr").Select(node => node.ToString()), updated.Descendants(W + "pPr").Select(node => node.ToString()));
        Assert.Equal(table.Element(W + "tblGrid")!.ToString(), updated.Element(W + "tblGrid")!.ToString());
        Assert.Contains(updated.Elements(W + "tr").ElementAt(1).Elements(W + "tc").ElementAt(3).Descendants(W + "b"), _ => true);
    }

    [Fact]
    public void MovesWholeGroupsAndRejectsCutsAcrossMergedCells()
    {
        var grid = Grid(Table(Row(Cell("Batch"), Cell("Note")),
            Row(Cell("B", merge: "restart"), Cell("B1")), Row(Cell("", merge: "continue"), Cell("B2")),
            Row(Cell("A", merge: "restart"), Cell("A1")), Row(Cell("", merge: "continue"), Cell("A2"))));
        var result = grid.Sort(new WordTableEditRequest
            { Row = 2, EndRow = 5, Column = 1, SortUnit = "groups", SortDirection = "asc", SortKeyType = "text" });
        var after = WordTableGrid.Parse(result.Xml, 1);
        Assert.Equal(new[] { "Note", "A1", "A2", "B1", "B2" }, after.Data.Rows.Select(row => row[1]));
        Assert.Equal(new[] { "restart", "continue", "restart", "continue" },
            after.Data.Cells.Where(cell => cell.StartColumn == 1 && cell.Row > 1).Select(cell => cell.VerticalMerge));
        var error = Assert.Throws<InvalidOperationException>(() =>
            after.Sort(new WordTableEditRequest { Row = 3, EndRow = 5, SortUnit = "groups", SortOrder = new() { 3, 4 } }));
        Assert.Contains("cắt ngang", error.Message);
    }

    [Fact]
    public void PreservesHorizontalHeaderAndMovesNativeHyperlinkWithContent()
    {
        XNamespace r = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
        XNamespace rel = "http://schemas.openxmlformats.org/package/2006/relationships";
        var table = Table(Row(Cell("Station"), Cell("Code")), Row(Cell("Z"), Cell("other")), Row(Cell("A"), Cell("source")));
        var header = table.Elements(W + "tr").First();
        header.Elements(W + "tc").Last().Remove();
        header.Element(W + "tc")!.Element(W + "tcPr")!.Add(new XElement(W + "gridSpan", new XAttribute(W + "val", 2)));
        var paragraph = table.Elements(W + "tr").Last().Elements(W + "tc").Last().Element(W + "p")!;
        paragraph.ReplaceNodes(new XElement(W + "hyperlink", new XAttribute(r + "id", "rId1"),
            new XElement(W + "r", new XElement(W + "t", "source"))));
        var relationships = new XElement(Pkg + "part", new XAttribute(Pkg + "name", "/word/_rels/document.xml.rels"),
            new XElement(Pkg + "xmlData", new XElement(rel + "Relationships", new XElement(rel + "Relationship",
                new XAttribute("Id", "rId1"), new XAttribute("Type", r.NamespaceName + "/hyperlink"),
                new XAttribute("Target", "https://example.com"), new XAttribute("TargetMode", "External")))));
        var package = new XElement(Pkg + "package", relationships,
            new XElement(Pkg + "part", new XAttribute(Pkg + "name", "/word/document.xml"),
                new XElement(Pkg + "xmlData", Document(new XElement(W + "body", table)))));
        var grid = WordTableGrid.Parse(package.ToString(), 1);
        var result = grid.Sort(new WordTableEditRequest
            { Row = 2, EndRow = 3, SortColumns = new() { 1, 2 }, SortUnit = "contents", SortOrder = new() { 3, 2 } });
        var output = XDocument.Parse(result.Xml);
        var rows = output.Descendants(W + "tr").ToArray();
        Assert.Equal("2", rows[0].Descendants(W + "gridSpan").Single().Attribute(W + "val")!.Value);
        Assert.Equal("rId1", rows[1].Descendants(W + "hyperlink").Single().Attribute(r + "id")!.Value);
        Assert.Equal("https://example.com", output.Descendants(rel + "Relationship").Single().Attribute("Target")!.Value);
    }

    internal static void WriteSortDocx(string path)
    {
        using var doc = WordprocessingDocument.Create(path, WordprocessingDocumentType.Document);
        var otherTable = Table(Row(Cell("Inventory"), Cell("Identifier")), Row(Cell("Box"), Cell("B2")));
        var body = new XElement(W + "body", Paragraph("Trước bảng"), WeeklyTable(), Paragraph("Giữa hai bảng"),
            otherTable, Paragraph("Sau bảng"));
        using var xml = new MemoryStream(Encoding.UTF8.GetBytes(Document(body).ToString(SaveOptions.DisableFormatting)));
        doc.AddMainDocumentPart().FeedData(xml);
    }

    private static XElement WeeklyTable()
    {
        var table = Table(Row(Cell("Thứ"), Cell("Tiết"), Cell("Môn"), Cell("Tên bài"), Cell("Ghi chú")));
        for (var period = 1; period <= 7; period++)
        {
            table.Add(Row(Cell(period == 1 ? "Thứ Hai" : "", merge: period == 1 ? "restart" : "continue"),
                Cell(period.ToString()), Cell(period == 1 ? "HĐTN" : "Tiếng Việt"),
                Cell(period == 1 ? "Sinh hoạt" : "Bài A", bold: period == 2, centered: period == 1),
                Cell(period == 1 ? "Ghi chú B" : "Ghi chú A")));
        }
        return table;
    }

    private static WordTableGrid Grid(XElement table) => WordTableGrid.Parse(new XElement(Pkg + "package",
        new XElement(Pkg + "part", new XAttribute(Pkg + "name", "/word/document.xml"),
            new XElement(Pkg + "xmlData", Document(new XElement(W + "body", table))))).ToString(), 1);

    private static XElement Document(XElement body) =>
        new XElement(W + "document", new XAttribute(XNamespace.Xmlns + "w", W), body);

    private static XElement Table(params XElement[] rows) => new XElement(W + "tbl",
        new XElement(W + "tblPr",
            new XElement(W + "tblBorders", new XElement(W + "insideH", new XAttribute(W + "val", "dashed")))),
        new XElement(W + "tblGrid", rows[0].Elements(W + "tc").Select(_ => new XElement(W + "gridCol", new XAttribute(W + "w", 1600)))), rows);

    private static XElement Row(params XElement[] cells) => new XElement(W + "tr", cells);

    private static XElement Paragraph(string text, bool bold = false, bool centered = false) =>
        new XElement(W + "p", centered ? new XElement(W + "pPr", new XElement(W + "jc", new XAttribute(W + "val", "center"))) : null,
            new XElement(W + "r", bold ? new XElement(W + "rPr", new XElement(W + "b")) : null, new XElement(W + "t", text)));

    private static XElement Cell(string text, string? merge = null, bool bold = false, bool centered = false) =>
        new XElement(W + "tc", new XElement(W + "tcPr",
            new XElement(W + "tcW", new XAttribute(W + "w", 1600), new XAttribute(W + "type", "dxa")),
            merge != null ? new XElement(W + "vMerge", new XAttribute(W + "val", merge)) : null),
            Paragraph(text, bold, centered));
}
