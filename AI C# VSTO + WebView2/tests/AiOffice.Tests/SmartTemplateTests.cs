using System.Diagnostics;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using AiOffice.Core.Bridge;
using AiOffice.Core.Config;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using Xunit.Abstractions;

namespace AiOffice.Tests;

public sealed class SmartTemplateTests(ITestOutputHelper log)
{
    private static byte[] Fixture()
    {
        using var memory = new MemoryStream();
        using (var package = WordprocessingDocument.Create(memory, WordprocessingDocumentType.Document))
        {
            var main = package.AddMainDocumentPart();
            var header = main.AddNewPart<HeaderPart>();
            var footer = main.AddNewPart<FooterPart>();
            var logo = main.AddImagePart(ImagePartType.Png);
            using var image = new MemoryStream(Convert.FromBase64String(
                "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jPioAAAAASUVORK5CYII="));
            logo.FeedData(image);
            header.Header = new Header(new Paragraph(new Run(new Text("{{HoTen}}"))));
            footer.Footer = new Footer(new Paragraph(new Run(new Text("<<HoTen>>")),
                new SimpleField(new Run(new Text("1"))) { Instruction = "PAGE" }));
            main.Document = new Document(new Body(
                new Paragraph(new Run(new RunProperties(new Bold(), new Color { Val = "123456" }), new Text("{{Ho")),
                    new ProofError { Type = ProofingErrorValues.SpellStart },
                    new Run(new LastRenderedPageBreak(), new Text("Ten}} [Chú thích] «Mã»")),
                    new ProofError { Type = ProofingErrorValues.SpellEnd }),
                new Table(new TableRow(new TableCell(new Paragraph(new Run(new Text("[HoTen]")))))),
                new Paragraph(new BookmarkStart { Id = "1", Name = "NhanVien" }, new Run(new Text("mẫu")), new BookmarkEnd { Id = "1" }),
                new Paragraph(new SdtRun(new SdtProperties(new Tag { Val = "PhongBan" }),
                    new SdtContentRun(new Run(new RunProperties(new Italic()), new Text("mẫu"))))),
                new Paragraph(new SimpleField(new Run(new Text("mẫu"))) { Instruction = "MERGEFIELD HoTen" }),
                new Paragraph(new Run(new FieldChar { FieldCharType = FieldCharValues.Begin }),
                    new Run(new FieldCode(" MERGEFIELD PhongBan ")), new Run(new FieldChar { FieldCharType = FieldCharValues.Separate }),
                    new Run(new Text("mẫu")), new Run(new FieldChar { FieldCharType = FieldCharValues.End })),
                new Paragraph(new ParagraphProperties(new SectionProperties(new HeaderReference { Id = main.GetIdOfPart(header), Type = HeaderFooterValues.Default }))),
                new Paragraph(new Run(new Text("Giữ nguyên đoạn này"))),
                new SectionProperties(new FooterReference { Id = main.GetIdOfPart(footer), Type = HeaderFooterValues.Default })));
        }
        return memory.ToArray();
    }

    [Fact]
    public void FillsSevenFieldFormsWithoutRebuildingThePackage()
    {
        var template = Fixture();
        var hash = SHA256.HashData(template);
        var fields = WordMailMergeEngine.InspectSmartTemplate(template);
        Assert.Equal(7, fields.Select(field => field.Kind).Distinct().Count());
        var values = fields.Where(field => field.Name != "Chú thích").ToDictionary(field => field.Id, _ => "Nguyễn An");
        var output = WordMailMergeEngine.RenderSmartRecord(template, values);
        using var before = WordprocessingDocument.Open(new MemoryStream(template), false);
        using var after = WordprocessingDocument.Open(new MemoryStream(output), false);
        var main = after.MainDocumentPart!;
        Assert.Contains("[Chú thích]", main.Document.InnerText);
        Assert.DoesNotContain("[HoTen]", main.Document.InnerText);
        Assert.Contains("Giữ nguyên đoạn này", main.Document.InnerText);
        Assert.Contains("Nguyễn An", main.HeaderParts.Single().Header.InnerText);
        Assert.Contains("Nguyễn An", main.FooterParts.Single().Footer.InnerText);
        Assert.Contains(main.FooterParts.Single().Footer.Descendants<SimpleField>(), field => field.Instruction == "PAGE");
        Assert.Equal(2, main.Document.Descendants<SectionProperties>().Count());
        Assert.Equal("123456", main.Document.Descendants<Color>().First().Val!.Value);
        Assert.Single(main.Document.Descendants<LastRenderedPageBreak>());
        Assert.Single(main.Document.Descendants<BookmarkStart>());
        Assert.Single(main.Document.Descendants<SdtRun>());
        using var firstLogo = before.MainDocumentPart!.ImageParts.Single().GetStream();
        using var nextLogo = main.ImageParts.Single().GetStream();
        Assert.Equal(SHA256.HashData(firstLogo), SHA256.HashData(nextLogo));
        Assert.Equal(hash, SHA256.HashData(template));
    }

    [Fact]
    public async Task CancellationWhileRenderingPdfFinishesCurrentRecordAndStartsNoOtherRecord()
    {
        var folder = Directory.CreateTempSubdirectory();
        using var stop = new CancellationTokenSource();
        try
        {
            var rows = new[] { new SmartRecord { Row = 1, FileName = "First" }, new SmartRecord { Row = 2, FileName = "Second" } };
            var results = rows.ToDictionary(record => record.Row, record => new SmartExportResult { Row = record.Row });
            var renderCount = 0;
            await SmartTemplateExport.RunAsync(Fixture(), rows, results, folder.FullName, "both", null,
                async (_, stage, token) =>
                {
                    renderCount++;
                    stop.Cancel();
                    token.ThrowIfCancellationRequested();
                    await File.WriteAllTextAsync(stage, "%PDF-1.7", token);
                }, _ => { }, stop.Token);
            Assert.Equal(1, renderCount);
            Assert.Equal("done", results[1].Status);
            Assert.Equal("pending", results[2].Status);
            Assert.Equal(new[] { "First.docx", "First.pdf" }, folder.GetFiles().Select(file => file.Name).OrderBy(name => name));
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public void MapsVietnameseAliasesWithoutGuessingAndFormatsTypedValues()
    {
        var fields = new[] { new SmartField { Id = "brace:HoTen", Name = "Họ tên", Kind = "brace" },
            new SmartField { Id = "merge:HoTen", Name = "HoTen", Kind = "merge" },
            new SmartField { Id = "bracket:HoTen", Name = "HoTen", Kind = "bracket" } };
        var once = new[] { new SmartColumn { Id = "A", Name = "HO_TEN" } };
        Assert.Equal(new string?[] { "A", "A", null }, SmartTemplatePlan.Suggest(fields, once).Select(binding => binding.Column));
        var twice = once.Append(new SmartColumn { Id = "B", Name = "Họ tên" }).ToArray();
        Assert.All(SmartTemplatePlan.Suggest(fields, twice), binding => Assert.Null(binding.Column));
        Assert.Equal("Một nghìn không trăm lẻ năm đồng", SmartTemplatePlan.ReadMoneyWords(1005));
        Assert.Equal("Hai mươi mốt đồng", SmartTemplatePlan.ReadMoneyWords(21));
        Assert.Equal("Âm mười lăm đồng", SmartTemplatePlan.ReadMoneyWords(-15));
        Assert.Equal("01/01/1904", SmartTemplatePlan.FormatValue(new SmartCell { Kind = "date", Raw = "0" }, "date", 2, 1, true));
        Assert.Equal("09001234", SmartTemplatePlan.FormatValue(new SmartCell { Kind = "text", Raw = "09001234" }, "identifier", 2, 1, false));
        Assert.Throws<FormatException>(() =>
            SmartTemplatePlan.FormatValue(new SmartCell { Kind = "number", Raw = "9001234", Format = "General" }, "identifier", 2, 1, false));
        Assert.Equal("001", SmartTemplatePlan.FormatValue(new SmartCell(), "sequence", 3, 1, false));
    }

    [Fact]
    public void LeavesLockedAndXmlBoundControlsIntact()
    {
        using var stream = new MemoryStream();
        var template = Fixture();
        stream.Write(template, 0, template.Length);
        stream.Position = 0;
        using (var package = WordprocessingDocument.Open(stream, true))
        {
            var paragraph = new Paragraph(new SdtRun(new SdtProperties(new Tag { Val = "Protected" },
                new DocumentFormat.OpenXml.Wordprocessing.Lock { Val = LockingValues.ContentLocked }),
                new SdtContentRun(new Run(new Text("Keep {{DoNotWrite}}")))));
            package.MainDocumentPart!.Document.Body!.PrependChild(paragraph);
            package.MainDocumentPart.Document.Save();
        }
        var input = stream.ToArray();
        var fields = WordMailMergeEngine.InspectSmartTemplate(input);
        Assert.NotNull(fields.Single(field => field.Id == "control:Protected").Warning);
        Assert.DoesNotContain(fields, field => field.Name == "DoNotWrite");
        var rendered = WordMailMergeEngine.RenderSmartRecord(input, new Dictionary<string, string> { ["control:Protected"] = "Wrong" });
        using var verify = WordprocessingDocument.Open(new MemoryStream(rendered), false);
        Assert.Contains("Keep {{DoNotWrite}}", verify.MainDocumentPart!.Document.InnerText);
    }

    [Theory]
    [InlineData(1)]
    [InlineData(10)]
    [InlineData(100)]
    [InlineData(500)]
    public async Task ExportsBatchWithoutAiAndPreservesOriginal(int count)
    {
        var folder = Directory.CreateTempSubdirectory();
        var template = Fixture();
        var hash = SHA256.HashData(template);
        var rows = Enumerable.Range(1, count).Select(row => new SmartRecord
            { Row = row, FileName = "Fixture_" + row, Values = new() { ["brace:HoTen"] = "Bản ghi " + row } }).ToArray();
        var results = rows.ToDictionary(row => row.Row, row => new SmartExportResult { Row = row.Row });
        try
        {
            var allocated = GC.GetTotalAllocatedBytes(true);
            var watch = Stopwatch.StartNew();
            await SmartTemplateExport.RunAsync(template, rows, results, folder.FullName, "docx", null,
                (_, _, _) => throw new InvalidOperationException("DOCX-only requested PDF."), _ => { }, CancellationToken.None);
            watch.Stop();
            Assert.All(results.Values, item => Assert.Equal("done", item.Status));
            Assert.Equal(count, folder.GetFiles("*.docx").Length);
            Assert.Equal(hash, SHA256.HashData(template));
            Assert.Empty(folder.GetFiles(".aioffice-*"));
            log.WriteLine($"rows={count}; elapsedMs={watch.ElapsedMilliseconds}; allocatedBytes={GC.GetTotalAllocatedBytes(true) - allocated}; ai=0; renderer=OpenXML");
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public async Task KeepsDocxWhenPdfFailsAndRetriesOnlyUnfinishedOutputs()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var rows = Enumerable.Range(1, 3).Select(row => new SmartRecord { Row = row, FileName = "Record_" + row }).ToArray();
            var results = rows.ToDictionary(row => row.Row, row => new SmartExportResult { Row = row.Row });
            var template = Fixture();
            using var cancel = new CancellationTokenSource();
            await SmartTemplateExport.RunAsync(template, rows, results, folder.FullName, "both", null,
                (_, _, _) => throw new IOException("Fixture PDF failure"), result => cancel.Cancel(), cancel.Token);
            Assert.Equal("failed", results[1].Status);
            Assert.Equal("pending", results[2].Status);
            Assert.NotNull(results[1].Docx);
            var docx = File.ReadAllBytes(results[1].Docx!);
            File.WriteAllText(Path.Combine(folder.FullName, "Record_2.docx"), "existing");
            await SmartTemplateExport.RunAsync(template, rows, results, folder.FullName, "both", null,
                (_, path, _) => File.WriteAllBytesAsync(path, Encoding.ASCII.GetBytes("%PDF-1.7")), _ => { }, CancellationToken.None);
            Assert.Equal(docx, File.ReadAllBytes(results[1].Docx!));
            Assert.Equal("done", results[1].Status);
            Assert.Equal("failed", results[2].Status);
            Assert.Equal("existing", File.ReadAllText(Path.Combine(folder.FullName, "Record_2.docx")));
            Assert.Equal("done", results[3].Status);
            Assert.Empty(folder.GetFiles(".aioffice-*"));
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public async Task RefusesAFileCreatedWhilePdfIsRendering()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var record = new SmartRecord { Row = 2, FileName = "race" };
            var result = new SmartExportResult { Row = 2 };
            var target = Path.Combine(folder.FullName, "race.pdf");
            await SmartTemplateExport.RunAsync(Fixture(), new[] { record }, new Dictionary<int, SmartExportResult> { [2] = result },
                folder.FullName, "pdf", null, async (_, stage, _) =>
                {
                    await File.WriteAllTextAsync(stage, "%PDF-1.7");
                    await File.WriteAllTextAsync(target, "outside writer");
                }, _ => { }, CancellationToken.None);
            Assert.Equal("failed", result.Status);
            Assert.Equal("outside writer", File.ReadAllText(target));
            Assert.Empty(folder.GetFiles(".aioffice-*"));
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public void DetectsMissingAndCollidingFileNamesWithoutChangingThePlan()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var schema = new SmartExcelPage { Columns = new() { new SmartColumn { Id = "A", Name = "Họ tên" } } };
            var rows = new[] { "An", "AN", "" }.Select((text, i) => new SmartRow { Row = i + 2,
                Cells = new() { new SmartCell { Kind = "text", Raw = text } } }).ToArray();
            var fields = new[] { new SmartField { Id = "brace:HoTen", Name = "HoTen", Kind = "brace" } };
            var preset = new SmartPreset { FilePattern = "{{HoTen}}", Bindings = new() {
                new SmartBinding { Field = fields[0].Id, Column = "A", Required = true } } };
            var preview = SmartTemplatePlan.Preview(schema, rows, fields, preset, folder.FullName);
            Assert.All(preview.Take(2), item => Assert.Contains(item.Issues, text => text.Contains("trùng")));
            Assert.Contains(preview[2].Issues, text => text.Contains("bắt buộc"));
            Assert.False(SmartTemplatePlan.IsSafeFileName("COM1"));
            Assert.False(SmartTemplatePlan.IsSafeFileName("../An"));
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public void SmartTemplateRevisionIgnoresWordCaptureIdsButDetectsFormatAndTextChanges()
    {
        const string xml = "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'>" +
            "<w:body><w:p w:rsidRDefault='OLD'><w:r><w:rPr><w:b/></w:rPr><w:t>Example</w:t></w:r></w:p></w:body></w:document>";
        var revision = WordMailMergeEngine.SmartTemplateFlatRevision(xml);
        Assert.Equal(revision, WordMailMergeEngine.SmartTemplateFlatRevision(xml.Replace("OLD", "NEW")));
        Assert.Equal(revision, WordMailMergeEngine.SmartTemplateFlatRevision(xml.Replace("<w:t>", "<w:lastRenderedPageBreak/><w:t>")));
        Assert.NotEqual(revision, WordMailMergeEngine.SmartTemplateFlatRevision(xml.Replace("<w:t>", "<w:br w:type='page'/><w:t>")));
        Assert.NotEqual(revision, WordMailMergeEngine.SmartTemplateFlatRevision(xml.Replace("<w:b/>", "<w:i/>")));
        Assert.NotEqual(revision, WordMailMergeEngine.SmartTemplateFlatRevision(xml.Replace("Example", "Changed")));
    }

    [Theory]
    [InlineData("upper", "đặng văn an", 1, "ĐẶNG VĂN AN")]
    [InlineData("lower", "ĐẶNG VĂN AN", 1, "đặng văn an")]
    [InlineData("title", "đẶNG VĂN AN", 1, "Đặng Văn An")]
    [InlineData("longDate", "18/12/2026", 1, "Ngày 18 tháng 12 năm 2026")]
    [InlineData("sequence", "", 1, "1")]
    [InlineData("sequence", "", 2, "01")]
    [InlineData("sequence", "", 3, "001")]
    public void SmartFormattingUsesVietnameseConventions(string format, string input, int digits, string expected)
    {
        Assert.Equal(expected, SmartTemplatePlan.FormatValue(new SmartCell { Kind = "text", Raw = input }, format, digits, 1, false));
    }

    [Fact]
    public void PreviewFillsMultipleFieldsFromOneColumnAndFlagsOnlyMissingRequiredValues()
    {
        var folder = Directory.CreateTempSubdirectory();
        try
        {
            var schema = new SmartExcelPage { Columns = new() { new SmartColumn { Id = "A", Name = "Test Name" } } };
            var row = new SmartRow { Row = 2, Cells = new() { new SmartCell { Kind = "text", Raw = "  ví dụ  " } } };
            var fields = new[] { "First", "Second", "Defaulted", "Missing" }.Select(id => new SmartField { Id = id, Name = id }).ToArray();
            var preset = new SmartPreset { Bindings = new()
            {
                new SmartBinding { Field = "First", Column = "A", Prefix = "[", Suffix = "]" },
                new SmartBinding { Field = "Second", Column = "A", Format = "upper" },
                new SmartBinding { Field = "Defaulted", Required = true, Default = "Fallback" },
                new SmartBinding { Field = "Missing", Required = true }
            } };
            var result = Assert.Single(SmartTemplatePlan.Preview(schema, new[] { row }, fields, preset, folder.FullName));
            Assert.Equal("[  ví dụ  ]", result.Values["First"]);
            Assert.Equal("  VÍ DỤ  ", result.Values["Second"]);
            Assert.Equal("Fallback", result.Values["Defaulted"]);
            Assert.False(result.Values.ContainsKey("Missing"));
            Assert.Contains("Missing", Assert.Single(result.Issues));
        }
        finally { folder.Delete(true); }
    }

    [Fact]
    public async Task BridgeRequiresSourceApprovalProtectsSnapshotsAndSendsOnlyLabelsToAi()
    {
        var folder = Directory.CreateTempSubdirectory();
        var host = new FixtureWordHost(folder.FullName);
        var source = new FixtureExcelSource();
        using var handler = new FixtureGateway();
        using var gateway = new AiGatewayClient(handler);
        var renderedPages = new List<int>();
        using var bridge = new WebViewBridgeDispatcher(new SharedConfigService(folder.FullName), gateway, wordAdapter: host)
        {
            OpenOfficeDocuments = source,
            RenderSmartPreviewPage = (_, page, _) =>
            {
                renderedPages.Add(page);
                return Task.FromResult((Convert.ToBase64String(new[] { (byte)page }), 3));
            }
        };
        async Task<JsonElement> Call(string action, object payload, bool expected = true, string pane = "fixture-word")
        {
            var json = await bridge.DispatchPaneJsonAsync(JsonSerializer.Serialize(new { id = Guid.NewGuid().ToString("N"),
                action = "smart_template_" + action, payload }), pane, _ => { });
            using var result = JsonDocument.Parse(json);
            Assert.Equal(expected, result.RootElement.GetProperty("ok").GetBoolean());
            return expected ? result.RootElement.GetProperty("data").Clone() : result.RootElement.GetProperty("error").Clone();
        }
        try
        {
            var sources = await Call("sources", new { });
            Assert.Single(sources.GetProperty("sources").EnumerateArray());
            await Call("open", new { workbookId = "fixture", processId = 900, approved = false }, expected: false);
            Assert.Equal(0, source.Reads);
            var opened = await Call("open", new { workbookId = "fixture", processId = 900, approved = true });
            var sessionId = opened.GetProperty("sessionId").GetString();
            await Call("scope", new { sessionId, sheet = "Nhân viên", address = "A1:B3", headerRow = 1 }, pane: "wrong", expected: false);
            await Call("scope", new { sessionId, sheet = "Nhân viên", address = "A1:B3", headerRow = 1 });
            var model = await Call("template", new { sessionId, file = false });
            await Call("folder", new { sessionId });
            var bindings = model.GetProperty("bindings").EnumerateArray().Select(item =>
                JsonSerializer.Deserialize<SmartBinding>(item.GetRawText(), new JsonSerializerOptions { PropertyNameCaseInsensitive = true })!)
                .Where(item => item.Column != null).ToList();
            var preset = new SmartPreset { Name = "Fixture", Bindings = bindings, FilePattern = "{{STT}}" };
            var saved = await Call("save", new { sessionId, preset });
            preset.Id = saved[0].GetProperty("id").GetString()!;
            var copied = await Call("save", new { sessionId, preset = new SmartPreset { Name = "Copy", Bindings = bindings } });
            var copyId = copied[1].GetProperty("id").GetString();
            Assert.NotEqual(preset.Id, copyId);
            using (var restarted = new WebViewBridgeDispatcher(new SharedConfigService(folder.FullName), gateway, wordAdapter: host)
                { OpenOfficeDocuments = source })
            {
                var reload = await restarted.DispatchPaneJsonAsync("{\"id\":\"reload\",\"action\":\"smart_template_sources\",\"payload\":{}}", "fresh-pane", _ => { });
                using var parsed = JsonDocument.Parse(reload);
                Assert.Equal(2, parsed.RootElement.GetProperty("data").GetProperty("presets").GetArrayLength());
            }
            var remaining = await Call("delete", new { sessionId, presetId = copyId });
            Assert.Equal(preset.Id, Assert.Single(remaining.EnumerateArray()).GetProperty("id").GetString());
            Assert.DoesNotContain(source.Person, File.ReadAllText(Path.Combine(folder.FullName, "smart_template_mappings.json")));
            var preview = await Call("preview", new { sessionId, preset, rows = new[] { 2, 3 } });
            var previewId = preview.GetProperty("previewId").GetString();
            Assert.Equal(2, preview.GetProperty("valid").GetInt32());
            await Call("record", new { sessionId, previewId, index = 0, pdf = false });
            Assert.Equal(0, host.PdfExports);
            var secondPage = await Call("record", new { sessionId, previewId, index = 0, pdf = true, page = 2 });
            Assert.Equal(2, secondPage.GetProperty("page").GetInt32());
            Assert.Equal(3, secondPage.GetProperty("pageCount").GetInt32());
            await Call("record", new { sessionId, previewId, index = 0, pdf = true, page = 2 });
            Assert.Equal(new[] { 2 }, renderedPages);
            await Call("record", new { sessionId, previewId, index = 0, pdf = true, page = 3 });
            Assert.Equal(1, host.PdfExports);
            await Call("record", new { sessionId, previewId, index = 1, pdf = true, page = 1 });
            Assert.Equal(new[] { 2, 3, 1 }, renderedPages);
            Assert.Equal(2, host.PdfExports);
            preset.Name = "Fixture changed";
            await Call("save", new { sessionId, preset });
            var mappingStale = await Call("export", new { sessionId, previewId, approved = true }, expected: false);
            Assert.Contains("ánh xạ đã đổi", mappingStale.GetString());
            preview = await Call("preview", new { sessionId, preset, rows = new[] { 2 } });
            previewId = preview.GetProperty("previewId").GetString();
            source.Person += " changed";
            var stale = await Call("export", new { sessionId, previewId, approved = true }, expected: false);
            Assert.Contains("đã đổi", stale.GetString());
            Assert.False(File.Exists(Path.Combine(folder.FullName, "1.docx")));
            preview = await Call("preview", new { sessionId, preset, rows = new[] { 2 } });
            previewId = preview.GetProperty("previewId").GetString();
            host.Revision = "new";
            await Call("export", new { sessionId, previewId, approved = true }, expected: false);
            host.Revision = "original";
            var exported = await Call("export", new { sessionId, previewId, approved = true });
            Assert.Equal("done", exported.GetProperty("results")[0].GetProperty("status").GetString());
            Assert.True(File.Exists(Path.Combine(folder.FullName, "1.docx")));
            Assert.Equal(0, handler.Calls);
            var suggestions = await Call("ai", new { sessionId });
            Assert.Equal(1, handler.Calls);
            Assert.DoesNotContain("PRIVATE_PERSON_VALUE", handler.Body);
            Assert.DoesNotContain("09001234", handler.Body);
            Assert.Equal("A", suggestions[0].GetProperty("column").GetString());
        }
        finally { folder.Delete(true); }
    }

    private sealed class FixtureExcelSource : IOpenOfficeDocuments
    {
        public string Person { get; set; } = "PRIVATE_PERSON_VALUE";
        public int Reads { get; private set; }
        public Task<IReadOnlyList<OpenOfficeDocument>> ListAsync(string app, CancellationToken ct) =>
            Task.FromResult<IReadOnlyList<OpenOfficeDocument>>(new[] { new OpenOfficeDocument
                { App = "excel", Id = "fixture", ProcessId = 900, Name = "Fixture.xlsm" } });
        public Task<HostActionResult> ReadAsync(OpenOfficeDocument document, OpenOfficeReadRequest request, CancellationToken ct)
        {
            Reads++;
            var query = request.SmartTemplate!;
            var page = new SmartExcelPage { Protocol = 1, Sheets = new() { "Nhân viên" }, Scope = "fixed" };
            if (query.Sheet != null)
            {
                page.Columns = new() { new SmartColumn { Id = "A", Name = "Họ tên", Type = "text" },
                    new SmartColumn { Id = "B", Name = "SĐT", Type = "text" } };
                page.Records = (query.Rows ?? new[] { 2, 3 }).Select(row => new SmartRow { Row = row,
                    Cells = new() { new SmartCell { Kind = "text", Raw = Person }, new SmartCell { Kind = "text", Raw = "09001234" } } }).ToList();
                page.Total = page.NextOffset = page.Records.Count;
            }
            return Task.FromResult(new HostActionResult { Success = true, Details = page });
        }
    }

    private sealed class FixtureGateway : HttpMessageHandler
    {
        public int Calls { get; private set; }
        public string Body { get; private set; } = "";
        protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct)
        {
            Calls++;
            Body = await request.Content!.ReadAsStringAsync(ct);
            var message = JsonSerializer.Serialize(new { choices = new[] {
                new { message = new { content = "[{\"field\":\"brace:HoTen\",\"column\":\"A\"}]" } } } });
            return new HttpResponseMessage(System.Net.HttpStatusCode.OK) { Content = new StringContent(message) };
        }
    }

    private sealed class FixtureWordHost(string folder) : WordMailMergeEngineTests.StubMailMergeWordHost, ISmartTemplateWordHost
    {
        public string Revision { get; set; } = "original";
        public int PdfExports { get; private set; }
        public Task<string?> PickSmartTemplateAsync(bool chooseFolder, CancellationToken ct) => Task.FromResult<string?>(folder);
        public Task<bool> ConfirmSmartTemplateAsync(string title, string message, CancellationToken ct) => Task.FromResult(true);
        public Task<SmartTemplateSnapshot> CaptureSmartTemplateAsync(string? path, CancellationToken ct) =>
            Task.FromResult(new SmartTemplateSnapshot { Identity = "fixture", Name = "Fixture.docx", Revision = Revision, Bytes = Fixture() });
        public Task ExportSmartTemplatePdfAsync(byte[] docx, string outputPath, CancellationToken ct)
        {
            PdfExports++;
            return File.WriteAllTextAsync(outputPath, "%PDF-1.7", ct);
        }
    }
}
