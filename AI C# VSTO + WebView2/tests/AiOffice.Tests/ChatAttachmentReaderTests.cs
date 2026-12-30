using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using DocumentFormat.OpenXml.Packaging;
using Xunit;
using S = DocumentFormat.OpenXml.Spreadsheet;
using W = DocumentFormat.OpenXml.Wordprocessing;

namespace AiOffice.Tests;

public class ChatAttachmentReaderTests
{
    [Fact]
    public async Task ReportsPdfPageOmittedByVisualPageBudget()
    {
        var pdf = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
        for (var page = 1; page <= 7; page++) pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var result = await ChatAttachmentReader.ReadAsync(new[]
        {
            new AiFileAttachment { Name = "synthetic.pdf", MimeType = "application/pdf", Base64 = Convert.ToBase64String(pdf.Build()) }
        }, (_, _, _) => Task.FromResult("aW1hZ2U="), CancellationToken.None);
        Assert.Equal(6, result.Media.Count);
        Assert.Contains("synthetic.pdf · trang 7", Assert.Single(result.MediaWarnings));
    }
    [Fact]
    public async Task ReadsWordExcelAndQuotedCsvInOneBatch()
    {
        using var wordBytes = new MemoryStream();
        using (var document = WordprocessingDocument.Create(wordBytes, DocumentFormat.OpenXml.WordprocessingDocumentType.Document))
        {
            var main = document.AddMainDocumentPart();
            main.Document = new W.Document(new W.Body(new W.Paragraph(new W.Run(new W.Text("Báo giá"))),
                new W.Table(new W.TableRow(new W.TableCell(new W.Paragraph(new W.Run(new W.Text("Cabin"))))))));
        }
        using var excelBytes = new MemoryStream();
        using (var document = SpreadsheetDocument.Create(excelBytes, DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook))
        {
            var workbook = document.AddWorkbookPart();
            var sheet = workbook.AddNewPart<WorksheetPart>();
            sheet.Worksheet = new S.Worksheet(new S.SheetData(new S.Row(new S.Cell
            {
                CellReference = "B2", CellValue = new S.CellValue("200"), CellFormula = new S.CellFormula("100*2")
            }) { RowIndex = 2 }));
            workbook.Workbook = new S.Workbook(new S.Sheets(new S.Sheet { Name = "Giá", SheetId = 1, Id = workbook.GetIdOfPart(sheet) }));
        }
        var result = await ChatAttachmentReader.ReadAsync(new[]
        {
            new AiFileAttachment { Name = "nguon.docx", Base64 = Convert.ToBase64String(wordBytes.ToArray()) },
            new AiFileAttachment { Name = "bang.xlsx", Base64 = Convert.ToBase64String(excelBytes.ToArray()) },
            new AiFileAttachment { Name = "data.csv", TextContent = "Name,Description\r\nTruck,\"Cabin, large\"" }
        }, null, CancellationToken.None);
        Assert.True(result.HasText);
        Assert.Contains("Cabin", result.Context);
        Assert.Contains("B2: 200 (công thức: =100*2)", result.Context);
        Assert.Contains("[\"Truck\",\"Cabin, large\"]", result.Context);
        Assert.Empty(result.Media);
    }

    [Fact]
    public async Task RendersBlankOrScannedPdfPageWithoutLosingTextOnOtherPage()
    {
        var pdf = new UglyToad.PdfPig.Writer.PdfDocumentBuilder();
        var font = pdf.AddStandard14Font(UglyToad.PdfPig.Fonts.Standard14Fonts.Standard14Font.Helvetica);
        pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4)
            .AddText("Truck 200", 12, new UglyToad.PdfPig.Core.PdfPoint(50, 700), font);
        pdf.AddPage(UglyToad.PdfPig.Content.PageSize.A4);
        var pages = new List<int>();
        var result = await ChatAttachmentReader.ReadAsync(new[]
        {
            new AiFileAttachment { Name = "quote.pdf", MimeType = "application/pdf", Base64 = Convert.ToBase64String(pdf.Build()) }
        }, (_, page, _) =>
        {
            pages.Add(page);
            return Task.FromResult("aW1hZ2U=");
        }, CancellationToken.None);
        Assert.Equal(new[] { 2 }, pages);
        Assert.Contains("Truck 200", result.Context);
        Assert.Equal("image/png", Assert.Single(result.Media).MimeType);
    }

    [Fact]
    public async Task ExcelPreviewsVerifiedPartialProposalOnce()
    {
        var host = new FillHost();
        var requests = 0;
        var result = await ExcelAttachmentFill.RunAsync("Điền báo giá", "Trang 1: Truck 200", host, messages =>
        {
            requests++;
            Assert.Contains("Model", messages[1].Content);
            Assert.Contains("Trang 1", messages[1].Content);
            return Task.FromResult(new AiChatResponse { Text = """
                {"edits":[{"address":"A2","newValue":"Truck","source":"Trang 1: Truck"},
                 {"address":"A1","newValue":"Truck","source":"Trang 1: Truck"}],"missing":["kích thước trang 3"]}
                """ });
        }, preview =>
        {
            Assert.Contains("A2", preview.PreviewText);
            Assert.DoesNotContain("A1  Model →", preview.PreviewText);
            Assert.Contains("kích thước trang 3", preview.PreviewText);
            return Task.FromResult(true);
        }, CancellationToken.None);
        Assert.Equal(1, requests);
        Assert.True(result.Success);
    }

    [Fact]
    public async Task AttachmentMapsOriginalEvidenceAndSkipsExpiryForTheWrongDocument()
    {
        var host = new FillHost();
        var result = await ExcelAttachmentFill.RunAsync("Điền tài liệu mẫu", "", host, _ =>
            Task.FromResult(new AiChatResponse
            {
                Text = System.Text.Json.JsonSerializer.Serialize(new
                {
                    documents = new[] { new { id = "demo-visa", mrz = ExcelFillPolicyTests.SyntheticMrz('V') } },
                    edits = new[]
                    {
                        new { address = "A2", rawValue = "19 1月/JAN 2030", newValue = "giá trị do model suy ra",
                            source = "Thị thực mẫu: 19 1月/JAN 2030", sourceField = "Visa expiry", documentId = "demo-visa" },
                        new { address = "B2", rawValue = "19 1月/JAN 2030", newValue = "19/01/2030",
                            source = "Thị thực mẫu: 19 1月/JAN 2030", sourceField = "Passport expiry", documentId = "demo-visa" }
                    },
                    missing = Array.Empty<string>()
                })
            }), _ => Task.FromResult(true), CancellationToken.None, () => true, target: new ExcelFillSnapshot
            {
                Columns = {
                    new ExcelFillColumn { Column = 1, Header = "Ngày hết hạn thị thực" },
                    new ExcelFillColumn { Column = 2, Header = "Ngày hết hạn hộ chiếu" }
                },
                Cells = { new ExcelFillCell { Address = "A2", Column = 1, CanWrite = true },
                    new ExcelFillCell { Address = "B2", Column = 2, CanWrite = true } }
            });
        Assert.True(result.Success);
        Assert.Contains("B2 (trường nguồn không khớp", result.FinalMessage);
        var edit = Assert.Single(host.Edits!);
        Assert.Equal("19 1月/JAN 2030", edit.RawValue);
        Assert.Equal(edit.RawValue, edit.NewValue);
        Assert.Contains("19 1月/JAN 2030", edit.Source);
    }

    private sealed class FillHost : IExcelAttachmentFillHost
    {
        public IReadOnlyList<ExcelFillEdit>? Edits { get; private set; }
        public Task<ExcelFillSnapshot> CaptureExcelFillAsync(CancellationToken ct, string? goal = null)
        {
            var snapshot = new ExcelFillSnapshot { DocumentKey = "quote", SheetName = "Quote" };
            snapshot.Headers.Add(new ExcelFillCell { Address = "A1", Value = "Model" });
            snapshot.Cells.Add(new ExcelFillCell { Address = "A1", Value = "Model" });
            snapshot.Cells.Add(new ExcelFillCell { Address = "A2", CanWrite = true });
            return Task.FromResult(snapshot);
        }

        public Task<HostActionResult> ApplyExcelFillAsync(ExcelFillSnapshot snapshot, IReadOnlyList<ExcelFillEdit> edits,
            CancellationToken ct, bool overwriteConfirmed = false, string? duplicateApproval = null)
        {
            Assert.Equal("A2", Assert.Single(edits).Address);
            Edits = edits;
            return Task.FromResult(new HostActionResult { Success = true, Message = "Đã ghi." });
        }
    }

    [Theory]
    [InlineData("A1", 1, 1, true, true, true)]
    [InlineData("D5", 5, 4, true, true, true)]
    [InlineData("A1", 1, 1, true, false, false)]
    [InlineData("A1", 1, 1, false, true, false)]
    public async Task BlankExcelBuildsHeadersAndRequiresEvidenceAndApproval(
        string origin, int row, int column, bool hasEvidence, bool approved, bool shouldWrite)
    {
        var host = new BlankFillHost(origin, row, column);
        var previews = 0;
        var result = await ExcelAttachmentFill.RunAsync("đọc dữ liệu trong PDF rồi điền vào đây",
            hasEvidence ? "Trang 1: Truck" : "Trang 1: unclear", host, messages =>
            {
                Assert.Contains(origin, messages[0].Content);
                return Task.FromResult(new AiChatResponse { Text = System.Text.Json.JsonSerializer.Serialize(new
                {
                    edits = new[] {
                        new { address = origin, newValue = "Tên xe", source = "", isHeader = true },
                        new { address = host.DataAddress, newValue = "Truck", source = "Trang 1: Truck", isHeader = false }
                    },
                    missing = new[] { "Giá" }
                }) });
            }, request =>
            {
                previews++;
                Assert.Contains(origin + ":" + host.DataAddress, request.Title);
                Assert.Contains("Tên xe", request.PreviewText);
                Assert.Contains("Giá", request.PreviewText);
                return Task.FromResult(approved);
            }, CancellationToken.None);
        Assert.Equal(hasEvidence ? 1 : 0, previews);
        Assert.Equal(shouldWrite, result.Success);
        Assert.Equal(shouldWrite ? 1 : 0, host.Writes);
    }

    private sealed class BlankFillHost(string origin, int row, int column) : IExcelAttachmentFillHost
    {
        public string DataAddress => origin.TrimEnd('0','1','2','3','4','5','6','7','8','9') + (row + 1);
        public int Writes { get; private set; }
        public Task<ExcelFillSnapshot> CaptureExcelFillAsync(CancellationToken ct, string? goal = null)
        {
            var snapshot = new ExcelFillSnapshot { CreateTable = true, AnchorAddress = origin };
            snapshot.Cells.Add(new ExcelFillCell { Address = origin, Row = row, Column = column, CanWrite = true });
            snapshot.Cells.Add(new ExcelFillCell { Address = DataAddress, Row = row + 1, Column = column, CanWrite = true });
            return Task.FromResult(snapshot);
        }
        public Task<HostActionResult> ApplyExcelFillAsync(ExcelFillSnapshot snapshot, IReadOnlyList<ExcelFillEdit> edits,
            CancellationToken ct, bool overwriteConfirmed = false, string? duplicateApproval = null)
        {
            Assert.Equal(2, edits.Count);
            Assert.True(edits[0].IsHeader);
            Assert.Equal(DataAddress, edits[1].Address);
            Writes++;
            return Task.FromResult(new HostActionResult { Success = true });
        }
    }
}
