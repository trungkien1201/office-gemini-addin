using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using AiOffice.Core.Teacher.Templates;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using Xunit;
using Xunit.Abstractions;

namespace AiOffice.Tests.Teacher;

public sealed class WordTemplateAnalyzerTests : IDisposable
{
    private readonly ITestOutputHelper _output;
    private readonly string _sandboxDir;

    public WordTemplateAnalyzerTests(ITestOutputHelper output)
    {
        _output = output;
        _sandboxDir = Path.Combine(Path.GetTempPath(), "AiOfficeWordTemplateTests_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_sandboxDir);
    }

    public void Dispose()
    {
        try
        {
            if (Directory.Exists(_sandboxDir))
            {
                Directory.Delete(_sandboxDir, recursive: true);
            }
        }
        catch
        {
            // Ignore temp cleanup lock
        }
    }

    private static byte[] CreateSyntheticDocx(
        string? bodyXml = null,
        string? sectPrXml = null,
        bool hasStyles = false,
        string? stylesXml = null,
        bool hasNumbering = false,
        bool hasHeader = false,
        bool hasFooter = false,
        Dictionary<string, string>? extraEntries = null)
    {
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, leaveOpen: true))
        {
            var stylesOverride = hasStyles ? "<Override PartName=\"/word/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml\"/>" : string.Empty;
            var numberingOverride = hasNumbering ? "<Override PartName=\"/word/numbering.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml\"/>" : string.Empty;
            var headerOverride = hasHeader ? "<Override PartName=\"/word/header1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml\"/>" : string.Empty;
            var footerOverride = hasFooter ? "<Override PartName=\"/word/footer1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml\"/>" : string.Empty;

            var ctXml = $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types"">
  <Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/>
  <Default Extension=""xml"" ContentType=""application/xml""/>
  <Override PartName=""/word/document.xml"" ContentType=""application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml""/>
  {stylesOverride}
  {numberingOverride}
  {headerOverride}
  {footerOverride}
</Types>";
            WriteZipText(zip, "[Content_Types].xml", ctXml);

            WriteZipText(zip, "_rels/.rels", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  <Relationship Id=""rId1"" Type=""http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"" Target=""word/document.xml""/>
</Relationships>");

            var stylesRel = hasStyles ? "<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>" : string.Empty;
            var numberingRel = hasNumbering ? "<Relationship Id=\"rId3\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering\" Target=\"numbering.xml\"/>" : string.Empty;
            var headerRel = hasHeader ? "<Relationship Id=\"rId4\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/header\" Target=\"header1.xml\"/>" : string.Empty;
            var footerRel = hasFooter ? "<Relationship Id=\"rId5\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer\" Target=\"footer1.xml\"/>" : string.Empty;

            var relsXml = $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">
  {stylesRel}
  {numberingRel}
  {headerRel}
  {footerRel}
</Relationships>";
            WriteZipText(zip, "word/_rels/document.xml.rels", relsXml);

            var effectiveBody = bodyXml ?? @"
    <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Môn: Toán</w:t></w:r></w:p>
    <w:p><w:r><w:t>Bài: Phép cộng có nhớ</w:t></w:r></w:p>
    <w:p><w:r><w:t>Lớp: 3</w:t></w:r></w:p>
    <w:p><w:r><w:t>Thời lượng: 35 phút</w:t></w:r></w:p>
    <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
    <w:p><w:r><w:t>Học sinh nắm vững phép cộng có nhớ trong phạm vi 1000.</w:t></w:r></w:p>
    <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
    <w:p><w:r><w:t>Que tính, thẻ số, bảng phụ.</w:t></w:r></w:p>
    <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
    <w:tbl>
      <w:tr>
        <w:trPr><w:tblHeader/></w:trPr>
        <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
      </w:tr>
      <w:tr>
        <w:tc><w:p><w:r><w:t>GV nêu vấn đề và ghi bảng</w:t></w:r></w:p></w:tc>
        <w:tc><w:p><w:r><w:t>HS quan sát và thảo luận nhóm</w:t></w:r></w:p></w:tc>
      </w:tr>
    </w:tbl>
    <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
    <w:p><w:r><w:t>Cần rèn thêm cho học sinh chậm tính toán.</w:t></w:r></w:p>";

            var effectiveSectPr = sectPrXml ?? @"
    <w:sectPr>
      <w:pgSz w:w=""11906"" w:h=""16838"" w:orient=""portrait""/>
      <w:pgMar w:top=""1440"" w:right=""1440"" w:bottom=""1440"" w:left=""1440""/>
    </w:sectPr>";

            WriteZipText(zip, "word/document.xml", $@"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:document xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"" xmlns:r=""http://schemas.openxmlformats.org/officeDocument/2006/relationships"">
  <w:body>
    {effectiveBody}
    {effectiveSectPr}
  </w:body>
</w:document>");

            if (hasStyles)
            {
                WriteZipText(zip, "word/styles.xml", stylesXml ?? @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:docDefaults>
    <w:rPrDefault>
      <w:rPr>
        <w:rFonts w:ascii=""Arial"" w:hAnsi=""Arial""/>
        <w:sz w:val=""26""/>
      </w:rPr>
    </w:rPrDefault>
  </w:docDefaults>
</w:styles>");
            }

            if (hasNumbering)
            {
                WriteZipText(zip, "word/numbering.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:numbering xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:abstractNum w:abstractNumId=""0"">
    <w:lvl w:ilvl=""0""><w:start w:val=""1""/><w:numFmt w:val=""decimal""/></w:lvl>
  </w:abstractNum>
  <w:num w:numId=""1""><w:abstractNumId w:val=""0""/></w:num>
</w:numbering>");
            }

            if (hasHeader)
            {
                WriteZipText(zip, "word/header1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:hdr xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:p><w:r><w:t>Trường Tiểu Học Kim Đồng - Tiêu đề đầu trang</w:t></w:r></w:p>
</w:hdr>");
            }

            if (hasFooter)
            {
                WriteZipText(zip, "word/footer1.xml", @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
<w:ftr xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:p><w:r><w:t>Trang 1 / Chân trang</w:t></w:r></w:p>
</w:ftr>");
            }

            if (extraEntries != null)
            {
                foreach (var kv in extraEntries)
                {
                    WriteZipText(zip, kv.Key, kv.Value);
                }
            }
        }
        return ms.ToArray();
    }

    private static void WriteZipText(ZipArchive zip, string entryName, string content)
    {
        var entry = zip.CreateEntry(entryName, CompressionLevel.Optimal);
        using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
        writer.Write(content);
    }

    private static LessonPlanRenderInput CreateSampleLessonPlan() => new LessonPlanRenderInput
    {
        SchemaVersion = "lesson-plan-v1",
        Identity = new LessonPlanIdentity
        {
            Subject = "Toán",
            Grade = 3,
            BookSeriesId = "ket-noi-tri-thuc",
            LessonTitle = "Phép cộng trong phạm vi 10 000",
            LessonPart = "Tiết 1",
            LessonNumber = "42",
            SchoolName = "Trường Tiểu học Kim Đồng",
            TeacherName = "Nguyễn Thị Lan",
            TotalDurationMinutes = 35
        },
        Requirements = new LessonPlanRequirements
        {
            Competencies = new List<LessonPlanCompetency>
            {
                new LessonPlanCompetency { Id = "OBJ-1", Category = "specific", Description = "Thực hiện được phép cộng có nhớ trong phạm vi 10 000." },
                new LessonPlanCompetency { Id = "OBJ-2", Category = "general", Description = "Phát triển năng lực tự chủ, tự học và giao tiếp hợp tác." }
            },
            Qualities = new List<string> { "Chăm chỉ", "Trách nhiệm" }
        },
        Materials = new LessonPlanMaterials
        {
            Teacher = new List<string> { "SGK Toán 3 tập 2", "Bảng phụ" },
            Students = new List<string> { "SGK Toán 3 tập 2", "Vở ô li", "Bảng con" }
        },
        Activities = new List<LessonPlanActivity>
        {
            new LessonPlanActivity
            {
                Id = "ACT-1",
                ActivityNumber = 1,
                Name = "Khởi động",
                Phase = "Khởi động",
                DurationMinutes = 5,
                ObjectiveIds = new List<string> { "OBJ-1" },
                TeacherActions = "GV tổ chức trò chơi Bắn tên ôn tập phép cộng trong phạm vi 1000.",
                StudentActions = "HS tham gia trò chơi, trả lời nhanh kết quả.",
                Questions = new List<string> { "450 + 250 bằng bao nhiêu?" },
                ExpectedProducts = "HS trả lời đúng 700."
            },
            new LessonPlanActivity
            {
                Id = "ACT-2",
                ActivityNumber = 2,
                Name = "Khám phá",
                Phase = "Hình thành kiến thức",
                DurationMinutes = 15,
                ObjectiveIds = new List<string> { "OBJ-1", "OBJ-2" },
                TeacherActions = "GV nêu ví dụ 4528 + 2315 và hướng dẫn đặt tính theo cột dọc.",
                StudentActions = "HS thảo luận nhóm đôi và thực hiện đặt tính vào bảng con.",
                Questions = new List<string> { "Khi cộng các số có 4 chữ số ta thực hiện từ hàng nào?" },
                ExpectedProducts = "Bảng con ghi đúng kết quả 6843."
            },
            new LessonPlanActivity
            {
                Id = "ACT-3",
                ActivityNumber = 3,
                Name = "Luyện tập",
                Phase = "Luyện tập",
                DurationMinutes = 10,
                ObjectiveIds = new List<string> { "OBJ-1" },
                TeacherActions = "GV giao bài tập 1, 2 trang 14 cho HS làm vào vở.",
                StudentActions = "HS làm bài độc lập vào vở và chữa bài.",
                ExpectedProducts = "Hoàn thành bài tập 1 và 2."
            },
            new LessonPlanActivity
            {
                Id = "ACT-4",
                ActivityNumber = 4,
                Name = "Vận dụng",
                Phase = "Vận dụng",
                DurationMinutes = 5,
                ObjectiveIds = new List<string> { "OBJ-1" },
                TeacherActions = "GV tổ chức bài toán thực tế về tính tổng số cây trồng của hai lớp.",
                StudentActions = "HS vận dụng phép cộng để giải quyết tình huống thực tế.",
                ExpectedProducts = "HS trình bày lời giải đúng."
            }
        },
        Homework = "Hoàn thành bài tập 3 trong vở bài tập Toán.",
        AdjustmentsAfterLesson = "HS nắm chắc quy tắc đặt tính, tiếp tục rèn tính nhẩm."
    };

    private static string? FindRepoRoot()
    {
        foreach (var start in new[] { AppContext.BaseDirectory, Directory.GetCurrentDirectory() })
        {
            var dir = new DirectoryInfo(start);
            while (dir != null)
            {
                if (Directory.Exists(Path.Combine(dir.FullName, "src", "teacher")) &&
                    Directory.Exists(Path.Combine(dir.FullName, "test", "fixtures")))
                {
                    return dir.FullName;
                }
                dir = dir.Parent;
            }
        }
        return null;
    }

    [Fact]
    public void Analyze_ValidDocxPackage_ReturnsCanonicalProfileAndOrderedBlocks()
    {
        var bytes = CreateSyntheticDocx();
        var analysis = WordTemplateAnalyzer.Analyze(bytes, new TemplateAnalyzeOptions { Filename = "test_template.docx" });

        Assert.Equal("word-template-analysis-v1", analysis.SchemaVersion);
        Assert.Equal(WordTemplateAnalyzer.Version, analysis.AnalyzerVersion);
        Assert.Empty(analysis.FatalErrors);
        Assert.Equal("portrait", analysis.Document.Orientation);
        Assert.True(analysis.Headings.Count >= 4);
        Assert.True(analysis.Tables.Count >= 1);
        Assert.NotEmpty(analysis.OrderedBlocks);
        Assert.Equal("table_2col", analysis.LayoutMode);
        Assert.NotNull(analysis.Mappings.ActivityTable);
        Assert.Equal(0, analysis.Mappings.ActivityTable!.TeacherColumn);
        Assert.Equal(1, analysis.Mappings.ActivityTable.StudentColumn);
        Assert.Equal(1.0, analysis.CoverageScore);

        var profile = analysis.ToProfile();
        Assert.Equal("word-template-analysis-v1", profile.SchemaVersion);
        Assert.Equal("table_2col", profile.LayoutMode);
        Assert.Equal(4, profile.Sections.Count);
        Assert.NotNull(profile.ActivityTableSchema);
        Assert.Equal("Toán", profile.HeaderMetadata.Subject);
        Assert.Equal("3", profile.HeaderMetadata.Grade);
    }

    [Fact]
    public void ReadPackage_RejectsInvalidDocx_CorruptOle2_AndMissingDocumentXml()
    {
        var invalidEx = Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(Encoding.UTF8.GetBytes("not a docx file at all")));
        Assert.Equal("INVALID_DOCX", invalidEx.Code);

        var emptyEx = Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(Array.Empty<byte>()));
        Assert.Equal("INVALID_DOCX", emptyEx.Code);

        var ole2Bytes = new byte[] { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0x00, 0x00 };
        var oleEx = Assert.Throws<DocxPackageException>(() => WordTemplateAnalyzer.Analyze(ole2Bytes));
        Assert.Equal("INVALID_DOCX", oleEx.Code);

        // Corrupt ZIP with PK signature
        var corruptZip = new byte[] { 0x50, 0x4B, 0x03, 0x04, 0xFF, 0xFF, 0x00, 0x00 };
        var corruptEx = Assert.Throws<DocxPackageException>(() => WordTemplateAnalyzer.Analyze(corruptZip));
        Assert.Equal("INVALID_DOCX", corruptEx.Code);

        // Valid ZIP missing word/document.xml
        using var ms = new MemoryStream();
        using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
        {
            WriteZipText(zip, "dummy.txt", "hello");
        }
        var missingDocEx = Assert.Throws<DocxPackageException>(() => WordTemplateAnalyzer.Analyze(ms.ToArray()));
        Assert.Equal("DOCUMENT_XML_MISSING", missingDocEx.Code);
    }

    [Fact]
    public void ReadPackage_AndInventory_EnforceZipSlipZipBombAndDtdProhibition()
    {
        // 1. Zip Slip traversal rejected by both ReadPackage and InventoryPackage
        using (var ms = new MemoryStream())
        {
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Create, true))
            {
                WriteZipText(zip, "test.xml", "normal");
                WriteZipText(zip, "../outside.txt", "slip");
            }
            var slipBytes = ms.ToArray();

            var ex1 = Assert.Throws<DocxPackageException>(() => DocxPackageReader.ReadPackage(slipBytes));
            Assert.Equal("INVALID_DOCX", ex1.Code);
            Assert.Contains("Zip Slip", ex1.Message);

            var ex2 = Assert.Throws<DocxPackageException>(() => WordTemplateAnalyzer.InventoryDocxPackage(slipBytes));
            Assert.Equal("INVALID_DOCX", ex2.Code);
            Assert.Contains("Zip Slip", ex2.Message);
        }

        // 2. ZIP bomb / oversized XML part rejected by streaming limit
        var largeStyles = "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                          new string(' ', 50000) + "</w:styles>";
        var zipBombBytes = CreateSyntheticDocx(hasStyles: true, stylesXml: largeStyles);
        var bombEx = Assert.Throws<DocxPackageException>(() =>
            DocxPackageReader.ReadPackage(zipBombBytes, new DocxReadOptions { MaxXmlPartSize = 1024 }));
        Assert.Equal("INVALID_DOCX", bombEx.Code);

        // 3. Max entries check
        var maxEntryEx = Assert.Throws<DocxPackageException>(() =>
            DocxPackageReader.ReadPackage(zipBombBytes, new DocxReadOptions { MaxEntries = 2 }));
        Assert.Equal("INVALID_DOCX", maxEntryEx.Code);

        // 4. XML DTD / entity expansion rejected (DtdProcessing.Prohibit)
        using (var dtdMs = new MemoryStream())
        {
            using (var zip = new ZipArchive(dtdMs, ZipArchiveMode.Create, true))
            {
                WriteZipText(zip, "word/document.xml",
                    "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                    "<!DOCTYPE foo [<!ENTITY xxe \"boom\">]>" +
                    "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body><w:p><w:r><w:t>&xxe;</w:t></w:r></w:p></w:body></w:document>");
            }
            var dtdEx = Assert.Throws<DocxPackageException>(() => DocxPackageReader.ReadPackage(dtdMs.ToArray()));
            Assert.Equal("INVALID_DOCX", dtdEx.Code);
        }
    }

    [Fact]
    public void StructureDetector_DetectsVietnameseHeadingsItoIV_AndActivitySubheadings()
    {
        var bytes = CreateSyntheticDocx(bodyXml: @"
            <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
            <w:p><w:r><w:t>- Nắm được kiến thức cơ bản.</w:t></w:r></w:p>
            <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>- Bảng phụ, thẻ từ.</w:t></w:r></w:p>
            <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC CHỦ YẾU</w:t></w:r></w:p>
            <w:p><w:r><w:t>1. Hoạt động Khởi động</w:t></w:r></w:p>
            <w:p><w:r><w:t>2. Hoạt động Khám phá</w:t></w:r></w:p>
            <w:p><w:r><w:t>3. Luyện tập</w:t></w:r></w:p>
            <w:p><w:r><w:t>4. Vận dụng</w:t></w:r></w:p>
            <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>");

        var analysis = WordTemplateAnalyzer.Analyze(bytes);
        Assert.NotNull(analysis.DetectedSections.Requirements);
        Assert.NotNull(analysis.DetectedSections.Materials);
        Assert.NotNull(analysis.DetectedSections.Activities);
        Assert.NotNull(analysis.DetectedSections.Adjustments);

        Assert.Equal("linear", analysis.LayoutMode);
        Assert.Equal(4, analysis.ActivitySubheadings.Count);
        Assert.Equal("warm_up", analysis.ActivitySubheadings[0].PhaseKey);
        Assert.Equal("explore", analysis.ActivitySubheadings[1].PhaseKey);
        Assert.Equal("practice", analysis.ActivitySubheadings[2].PhaseKey);
        Assert.Equal("apply", analysis.ActivitySubheadings[3].PhaseKey);
    }

    [Fact]
    public void StructureDetector_DetectsPlaceholders_AndSplitRunTags_InParagraphsAndCells()
    {
        var bytes = CreateSyntheticDocx(bodyXml: @"
            <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY: {ten_</w:t></w:r><w:r><w:t>bai}</w:t></w:r></w:p>
            <w:p><w:r><w:t>Môn: {{mon}} - Lớp: {lop} - Thời lượng: {thoi_luong}</w:t></w:r></w:p>
            <w:p><w:r><w:t>Ngày dạy: .........   Ghi chú: [Nội dung ghi chú]</w:t></w:r></w:p>
            <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
            <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Bài: {ten_</w:t></w:r><w:r><w:t>bai_cell}</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>[HS thực hiện/trả lời]</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>");

        var analysis = WordTemplateAnalyzer.Analyze(bytes);
        Assert.Contains("ten_bai", analysis.DetectedTags);
        Assert.Contains("mon", analysis.DetectedTags);
        Assert.Contains("lop", analysis.DetectedTags);
        Assert.Contains("thoi_luong", analysis.DetectedTags);
        Assert.Contains("ten_bai_cell", analysis.DetectedTags);
        Assert.Contains("ten_bai_cell", analysis.Tables[0].Rows[1].Cells[0].Tags);

        Assert.Contains(analysis.Placeholders, p => p.Kind == "mustache" && p.Key == "mon");
        Assert.Contains(analysis.Placeholders, p => p.Kind == "brace_tag" && p.Key == "ten_bai");
        Assert.Contains(analysis.Placeholders, p => p.Kind == "bracket" && p.Key == "Nội dung ghi chú");
        Assert.Contains(analysis.Placeholders, p => p.Kind == "ellipsis");

        Assert.Equal("tag", analysis.Mappings.LessonTitle?.Type);
        Assert.Equal(1.0, analysis.Mappings.LessonTitle?.Confidence);
    }

    [Fact]
    public void MappingEngine_Detects2Col_3Col_DisambiguatesTables_AndHandlesMergesAndSlotRoles()
    {
        // 3-column table (Tiến trình | GV | HS) + Metadata + Signature
        var bytes3Col = CreateSyntheticDocx(bodyXml: @"
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Trường Tiểu học Thăng Long</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Năm học: 2026 - 2027</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
            <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>III. TIẾN TRÌNH DẠY HỌC</w:t></w:r></w:p>
            <w:tbl>
              <w:tr>
                <w:trPr><w:tblHeader/></w:trPr>
                <w:tc><w:p><w:r><w:t>Tiến trình hoạt động</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>1. Khởi động</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>GV tổ chức hát</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>HS vỗ tay hát theo</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn (Ký duyệt)</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hiệu trưởng (Ký tên)</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>");

        var a3 = WordTemplateAnalyzer.Analyze(bytes3Col);
        Assert.Equal(3, a3.Tables.Count);
        Assert.Equal(1, a3.Mappings.ActivityTable?.TableIndex);
        Assert.Equal(0, a3.Mappings.ActivityTable?.PhaseColumn);
        Assert.Equal(1, a3.Mappings.ActivityTable?.TeacherColumn);
        Assert.Equal(2, a3.Mappings.ActivityTable?.StudentColumn);

        // Merged header + gridSpan + vMerge + trailing signature row inside activity table
        var mergeBytes = CreateSyntheticDocx(bodyXml: @"
            <w:tbl>
              <w:tr><w:tc><w:p><w:r><w:t>Mục tiêu</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Ghi chú</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:p><w:r><w:t>Thiết bị</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Chuẩn bị</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:p><w:r><w:t>Phương pháp</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Thảo luận</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr><w:tc><w:p><w:r><w:t>Tiến trình</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Chi tiết</w:t></w:r></w:p></w:tc></w:tr>
              <w:tr>
                <w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>
                <w:tc><w:tcPr><w:gridSpan w:val=""2""/></w:tcPr><w:p><w:r><w:t>Tiến trình hoạt động</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:tcPr><w:gridSpan w:val=""4""/></w:tcPr><w:p><w:r><w:t>1. Khởi động</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:tcPr><w:vMerge w:val=""restart""/></w:tcPr><w:p><w:r><w:t>1</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Khởi động</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>GV hướng dẫn</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>HS làm theo</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:tcPr><w:vMerge w:val=""continue""/></w:tcPr><w:p><w:r><w:t></w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Tiếp theo</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Giáo viên soạn bài</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>");

        var mAnalysis = WordTemplateAnalyzer.Analyze(mergeBytes);
        Assert.Equal(4, mAnalysis.Mappings.ActivityTable?.HeaderRowIndex);
        Assert.Equal(2, mAnalysis.Mappings.ActivityTable?.TeacherColumn);
        Assert.Equal(3, mAnalysis.Mappings.ActivityTable?.StudentColumn);
        Assert.Equal(6, mAnalysis.Mappings.ActivityTable?.PrototypeRowIndex);
        Assert.Equal("activity_header", mAnalysis.Tables[0].Rows[5].Cells[0].SlotRole);
        Assert.Equal("teacher_column", mAnalysis.Tables[0].Rows[6].Cells[2].SlotRole);
        Assert.Equal("student_column", mAnalysis.Tables[0].Rows[6].Cells[3].SlotRole);
        Assert.Equal("restart", mAnalysis.Tables[0].Rows[6].Cells[0].VMerge);
        Assert.Equal("continue", mAnalysis.Tables[0].Rows[7].Cells[0].VMerge);
        Assert.True(mAnalysis.Tables[0].Rows[4].IsHeader);
        Assert.True(mAnalysis.Tables[0].Rows[4].CantSplit);
    }

    [Fact]
    public void StructureDetector_ClassifiesHybridAndBannerTableModes_AndSingleColumnSlotRole()
    {
        var hybridBytes = CreateSyntheticDocx(bodyXml: @"
            <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
            <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>1. Hoạt động Khởi động</w:t></w:r></w:p>
            <w:p><w:r><w:t>Hát tập thể đầu giờ.</w:t></w:r></w:p>
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>GV hướng dẫn</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>HS thực hành</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>");
        Assert.Equal("hybrid", WordTemplateAnalyzer.Analyze(hybridBytes).LayoutMode);

        var bannerBytes = CreateSyntheticDocx(bodyXml: @"
            <w:tbl>
              <w:tr>
                <w:tc><w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY</w:t></w:r></w:p></w:tc>
              </w:tr>
              <w:tr>
                <w:tc><w:p><w:r><w:t>Môn: Toán - Lớp: 3</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>
            <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
            <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
            <w:p><w:r><w:t>1. Khởi động</w:t></w:r></w:p>");
        var bannerAnalysis = WordTemplateAnalyzer.Analyze(bannerBytes);
        Assert.Equal("banner_table", bannerAnalysis.LayoutMode);
        Assert.Equal("single_column", bannerAnalysis.Tables[0].Rows[0].Cells[0].SlotRole);
    }

    [Fact]
    public void StructureDetector_ExtractsMultiSectionOrientationMarginsTypographyHeadersAndNumbering()
    {
        var bodyXml = @"
            <w:p>
              <w:pPr>
                <w:spacing w:before=""120"" w:after=""240"" w:line=""360"" w:lineRule=""auto""/>
                <w:jc w:val=""center""/>
                <w:keepNext/>
                <w:keepLines/>
                <w:sectPr>
                  <w:pgSz w:w=""11906"" w:h=""16838"" w:orient=""portrait""/>
                  <w:pgMar w:top=""1000"" w:right=""1100"" w:bottom=""1200"" w:left=""1300""/>
                  <w:headerReference r:id=""rId4"" w:type=""default""/>
                </w:sectPr>
              </w:pPr>
              <w:r><w:t>Phần 1</w:t></w:r>
            </w:p>
            <w:p><w:r><w:t>Phần 2</w:t></w:r></w:p>";

        var sectPrXml = @"
            <w:sectPr>
              <w:pgSz w:w=""16838"" w:h=""11906"" w:orient=""landscape""/>
              <w:pgMar w:top=""500"" w:right=""600"" w:bottom=""700"" w:left=""800""/>
              <w:footerReference r:id=""rId5"" w:type=""default""/>
            </w:sectPr>";

        var stylesXml = @"<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?>
            <w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
              <w:docDefaults>
                <w:rPrDefault>
                  <w:rPr>
                    <w:rFonts w:ascii=""Calibri"" w:hAnsi=""Calibri""/>
                    <w:sz w:val=""28""/>
                  </w:rPr>
                </w:rPrDefault>
              </w:docDefaults>
            </w:styles>";

        var bytes = CreateSyntheticDocx(
            bodyXml: bodyXml,
            sectPrXml: sectPrXml,
            hasStyles: true,
            stylesXml: stylesXml,
            hasNumbering: true,
            hasHeader: true,
            hasFooter: true);

        var hashBefore = WordTemplateAnalyzer.ComputeBufferHash(bytes);
        var analysis = WordTemplateAnalyzer.Analyze(bytes);
        var hashAfter = WordTemplateAnalyzer.ComputeBufferHash(bytes);

        Assert.Equal(hashBefore, hashAfter);
        Assert.Equal(hashBefore, analysis.Template.FileHash);
        Assert.Equal(2, analysis.Document.Sections.Count);
        Assert.Equal("portrait", analysis.Document.Sections[0].Orientation);
        Assert.Equal(1000, analysis.Document.Sections[0].Margins.TopTwips);
        Assert.Equal("word/header1.xml", analysis.Document.Sections[0].HeaderReferences[0].Target);

        Assert.Equal("landscape", analysis.Document.Sections[1].Orientation);
        Assert.Equal(500, analysis.Document.Sections[1].Margins.TopTwips);
        Assert.Equal("word/footer1.xml", analysis.Document.Sections[1].FooterReferences[0].Target);

        Assert.Equal("Calibri", analysis.Document.DefaultFont);
        Assert.Equal(14.0, analysis.Document.DefaultFontSize);
        Assert.Equal(360, analysis.Typography.LineSpacingTwips);
        Assert.Equal(1.5, analysis.Typography.LineSpacingMultiplier);

        Assert.Equal(120, analysis.Paragraphs[0].Spacing?.Before);
        Assert.Equal(240, analysis.Paragraphs[0].Spacing?.After);
        Assert.True(analysis.Paragraphs[0].KeepNext);
        Assert.True(analysis.Paragraphs[0].KeepLines);
        Assert.Equal("center", analysis.Paragraphs[0].Alignment);

        Assert.Single(analysis.Headers);
        Assert.Single(analysis.Footers);

        var inv = WordTemplateAnalyzer.InventoryDocxPackage(bytes);
        Assert.True(inv.HasNumbering);
        Assert.True(inv.HasStyles);
        Assert.Equal(1, inv.HeaderCount);
        Assert.Equal(1, inv.FooterCount);
    }

    [Fact]
    public void Analyzer_Staleness_Overrides_AndQaValidation_WorkAsSpecified()
    {
        var bytes1 = CreateSyntheticDocx();
        var analysis1 = WordTemplateAnalyzer.Analyze(bytes1);

        Assert.False(WordTemplateAnalyzer.IsTemplateAnalysisStale(analysis1, bytes1).IsStale);

        var bytes2 = CreateSyntheticDocx(bodyXml: "<w:p><w:r><w:t>Changed</w:t></w:r></w:p>");
        var stale = WordTemplateAnalyzer.IsTemplateAnalysisStale(analysis1, bytes2);
        Assert.True(stale.IsStale);
        Assert.Equal("TEMPLATE_ANALYSIS_STALE", stale.Reason);

        Assert.Equal("TEMPLATE_FILE_MISSING", WordTemplateAnalyzer.IsTemplateAnalysisStale(analysis1, null, fileMissing: true).Reason);
        Assert.Equal("TEMPLATE_ANALYSIS_MISSING", WordTemplateAnalyzer.IsTemplateAnalysisStale((WordTemplateAnalysis?)null, bytes1).Reason);

        // Manual override success
        var overridden = WordTemplateAnalyzer.Analyze(bytes1, new TemplateAnalyzeOptions
        {
            ManualOverrides = new ManualMappingOverrides
            {
                ActivityTable = new ManualActivityTableOverride
                {
                    TableIndex = 0,
                    TeacherColumn = 1,
                    StudentColumn = 0
                }
            }
        });
        Assert.Equal(1, overridden.Mappings.ActivityTable?.TeacherColumn);
        Assert.Equal(0, overridden.Mappings.ActivityTable?.StudentColumn);
        Assert.True(overridden.Mappings.ActivityTable?.IsManualOverride);
        Assert.Equal(1.0, overridden.Mappings.ActivityTable?.Confidence);

        // Invalid overrides rejected with exact error codes
        Assert.Equal("MAPPING_TABLE_OUT_OF_RANGE", Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(bytes1, new TemplateAnalyzeOptions
            {
                ManualOverrides = new ManualMappingOverrides
                {
                    ActivityTable = new ManualActivityTableOverride { TableIndex = 99 }
                }
            })).Code);

        Assert.Equal("INVALID_TEMPLATE_MAPPING", Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(bytes1, new TemplateAnalyzeOptions
            {
                ManualOverrides = new ManualMappingOverrides
                {
                    ActivityTable = new ManualActivityTableOverride { TableIndex = 0, TeacherColumn = 1, StudentColumn = 1 }
                }
            })).Code);

        Assert.Equal("MAPPING_COLUMN_OUT_OF_RANGE", Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(bytes1, new TemplateAnalyzeOptions
            {
                ManualOverrides = new ManualMappingOverrides
                {
                    ActivityTable = new ManualActivityTableOverride { TableIndex = 0, TeacherColumn = -1, StudentColumn = 99 }
                }
            })).Code);

        Assert.Equal("INVALID_TEMPLATE_MAPPING", Assert.Throws<DocxPackageException>(() =>
            WordTemplateAnalyzer.Analyze(bytes1, new TemplateAnalyzeOptions
            {
                ManualOverrides = new ManualMappingOverrides
                {
                    RequirementsSection = new ManualSectionOverride { StartParagraphIndex = 10, EndParagraphIndex = 5 }
                }
            })).Code);

        // Header-only table triggers ACTIVITY_PROTOTYPE_ROW_NOT_FOUND
        var headerOnlyBytes = CreateSyntheticDocx(bodyXml: @"
            <w:tbl>
              <w:tr>
                <w:trPr><w:tblHeader/></w:trPr>
                <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
              </w:tr>
            </w:tbl>");
        var headerOnlyAnalysis = WordTemplateAnalyzer.Analyze(headerOnlyBytes);
        Assert.Null(headerOnlyAnalysis.Mappings.ActivityTable?.PrototypeRowIndex);
        Assert.Contains(headerOnlyAnalysis.Warnings, w => w.Code == "ACTIVITY_PROTOTYPE_ROW_NOT_FOUND");
        Assert.True(headerOnlyAnalysis.NeedsReview);

        // Empty body triggers NO_USABLE_STRUCTURE
        var emptyAnalysis = WordTemplateAnalyzer.Analyze(CreateSyntheticDocx(bodyXml: " "));
        Assert.Contains(emptyAnalysis.FatalErrors, e => e.Code == "NO_USABLE_STRUCTURE");
        Assert.True(emptyAnalysis.NeedsReview);
    }

    [Fact]
    public void RenderLessonPlanUsingTemplate_FallbackA4_AndCustomTemplate_ProduceValidDocxBytes()
    {
        var input = CreateSampleLessonPlan();

        // 1. Fallback A4 standard (when template & templateDocxPath are null)
        var fallbackBytes = TemplateMappingEngine.RenderLessonPlanUsingTemplate(null, (string?)null, input);
        Assert.True(fallbackBytes.Length > 500);
        Assert.True(DocxPackageReader.ValidateZipMagic(fallbackBytes));

        var roundTrip = WordTemplateAnalyzer.Analyze(fallbackBytes);
        Assert.Empty(roundTrip.FatalErrors);
        Assert.Equal("table_2col", roundTrip.LayoutMode);
        Assert.NotNull(roundTrip.DetectedSections.Requirements);
        Assert.NotNull(roundTrip.DetectedSections.Materials);
        Assert.NotNull(roundTrip.DetectedSections.Activities);
        Assert.NotNull(roundTrip.DetectedSections.Adjustments);
        Assert.NotNull(roundTrip.Mappings.ActivityTable);

        using (var ms = new MemoryStream(fallbackBytes))
        using (var doc = WordprocessingDocument.Open(ms, false))
        {
            var body = doc.MainDocumentPart!.Document!.Body!;
            var allText = string.Join(" ", body.Descendants<Text>().Select(t => t.Text));
            Assert.Contains("Phép cộng trong phạm vi 10 000", allText);
            Assert.Contains("Khởi động", allText);
            Assert.Contains("Vận dụng", allText);
            Assert.Contains("Hoàn thành bài tập 3", allText);
        }

        // 2. Custom DOCX template with split-run tags + prototype cloning + trailing signature row
        var templateBytes = CreateSyntheticDocx(
            hasStyles: true,
            hasHeader: true,
            bodyXml: @"
                <w:p><w:r><w:t>KẾ HOẠCH BÀI DẠY: {ten_</w:t></w:r><w:r><w:t>bai}</w:t></w:r></w:p>
                <w:p><w:r><w:t>Môn: {{mon}} | Lớp: {lop} | Thời lượng: {thoi_luong}</w:t></w:r></w:p>
                <w:p><w:r><w:t>I. YÊU CẦU CẦN ĐẠT</w:t></w:r></w:p>
                <w:p><w:r><w:t>Mẫu yêu cầu cũ</w:t></w:r></w:p>
                <w:p><w:r><w:t>II. ĐỒ DÙNG DẠY HỌC</w:t></w:r></w:p>
                <w:p><w:r><w:t>Mẫu đồ dùng cũ</w:t></w:r></w:p>
                <w:p><w:r><w:t>III. CÁC HOẠT ĐỘNG DẠY HỌC</w:t></w:r></w:p>
                <w:tbl>
                  <w:tr>
                    <w:trPr><w:tblHeader/></w:trPr>
                    <w:tc><w:p><w:r><w:t>Hoạt động của giáo viên</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>Hoạt động của học sinh</w:t></w:r></w:p></w:tc>
                  </w:tr>
                  <w:tr>
                    <w:tc><w:p><w:r><w:t>GV mẫu cũ</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>HS mẫu cũ</w:t></w:r></w:p></w:tc>
                  </w:tr>
                  <w:tr>
                    <w:tc><w:p><w:r><w:t>Tổ trưởng chuyên môn ký duyệt</w:t></w:r></w:p></w:tc>
                    <w:tc><w:p><w:r><w:t>Giáo viên soạn bài</w:t></w:r></w:p></w:tc>
                  </w:tr>
                </w:tbl>
                <w:p><w:r><w:t>IV. ĐIỀU CHỈNH SAU BÀI DẠY</w:t></w:r></w:p>
                <w:p><w:r><w:t>Mẫu điều chỉnh cũ</w:t></w:r></w:p>");

        var tplPath = Path.Combine(_sandboxDir, "custom_tpl.docx");
        File.WriteAllBytes(tplPath, templateBytes);
        var origHash = WordTemplateAnalyzer.ComputeBufferHash(File.ReadAllBytes(tplPath));

        var profile = WordTemplateAnalyzer.AnalyzeFileProfile(tplPath);
        var renderedBytes = TemplateMappingEngine.RenderLessonPlanUsingTemplate(profile, tplPath, input);

        // Original template file remains byte-for-byte untouched
        Assert.Equal(origHash, WordTemplateAnalyzer.ComputeBufferHash(File.ReadAllBytes(tplPath)));

        using (var ms = new MemoryStream(renderedBytes))
        using (var doc = WordprocessingDocument.Open(ms, false))
        {
            var body = doc.MainDocumentPart!.Document!.Body!;
            var allText = string.Join(" ", body.Descendants<Text>().Select(t => t.Text));

            Assert.DoesNotContain("{ten_bai}", allText);
            Assert.DoesNotContain("{{mon}}", allText);
            Assert.DoesNotContain("GV mẫu cũ", allText);
            Assert.Contains("Phép cộng trong phạm vi 10 000", allText);
            Assert.Contains("Thực hiện được phép cộng có nhớ", allText);
            Assert.Contains("GV tổ chức trò chơi Bắn tên", allText);
            Assert.Contains("Tổ trưởng chuyên môn ký duyệt", allText);
            Assert.NotNull(doc.MainDocumentPart.StyleDefinitionsPart);
            Assert.True(doc.MainDocumentPart.HeaderParts.Any());
        }
    }

    [Fact]
    public void LessonPlanRenderInput_FromJson_ParsesCanonicalJsonAndRenders()
    {
        var json = @"{
          ""schemaVersion"": ""lesson-plan-v1"",
          ""identity"": {
            ""subject"": ""Tiếng Việt"",
            ""grade"": 2,
            ""bookSeriesId"": ""ket-noi-tri-thuc"",
            ""lessonTitle"": ""Ngày gặp lại"",
            ""lessonPart"": ""Tiết 1"",
            ""totalDurationMinutes"": 35
          },
          ""requirements"": {
            ""competencies"": [{ ""id"": ""OBJ-1"", ""category"": ""specific"", ""description"": ""Đọc trôi chảy bài Ngày gặp lại."" }],
            ""qualities"": [""Nhân ái""]
          },
          ""materials"": {
            ""teacher"": [""Tranh minh họa SGK""],
            ""students"": [""SGK Tiếng Việt 2""]
          },
          ""activities"": [
            {
              ""id"": ""ACT-1"",
              ""name"": ""Khởi động"",
              ""phase"": ""Khởi động"",
              ""durationMinutes"": 5,
              ""objectiveIds"": [""OBJ-1""],
              ""teacherActions"": ""GV cho HS chia sẻ cảm xúc ngày đầu năm học."",
              ""studentActions"": ""HS chia sẻ trước lớp.""
            }
          ],
          ""adjustmentsAfterLesson"": ""Phù hợp trình độ lớp.""
        }";

        var input = LessonPlanRenderInput.FromJson(json);
        Assert.Equal("Tiếng Việt", input.Identity.Subject);
        Assert.Equal(2, input.Identity.Grade);
        Assert.Single(input.Activities);

        var bytes = TemplateMappingEngine.RenderLessonPlanUsingTemplate(null, (string?)null, input);
        Assert.True(DocxPackageReader.ValidateZipMagic(bytes));
    }

    [Fact]
    public void RealVietnameseTemplates_UnderOutputDir_PassStructuralAnalysisAndRender()
    {
        var repoRoot = FindRepoRoot();
        var templatesDir = repoRoot != null
            ? Path.Combine(repoRoot, "output", "Mau_tung_mon_theo_KHBD_Thu_Trang")
            : null;

        if (templatesDir == null || !Directory.Exists(templatesDir))
        {
            _output.WriteLine("SKIPPED gracefully: Real template folder output\\Mau_tung_mon_theo_KHBD_Thu_Trang not found.");
            return;
        }

        var docxFiles = Directory.GetFiles(templatesDir, "*.docx")
            .Where(f => !Path.GetFileName(f).StartsWith("~$", StringComparison.Ordinal))
            .OrderBy(f => f, StringComparer.OrdinalIgnoreCase)
            .ToList();

        if (docxFiles.Count == 0)
        {
            _output.WriteLine("SKIPPED gracefully: No .docx templates found in " + templatesDir);
            return;
        }

        var samplePlan = CreateSampleLessonPlan();
        foreach (var file in docxFiles)
        {
            var analysis = WordTemplateAnalyzer.AnalyzeFile(file);
            _output.WriteLine($"{Path.GetFileName(file)}: layout={analysis.LayoutMode}, coverage={analysis.CoverageScore}, warnings={string.Join(",", analysis.Warnings.Select(w => w.Code))}");

            Assert.Empty(analysis.FatalErrors);
            Assert.NotNull(analysis.DetectedSections.Requirements);
            Assert.NotNull(analysis.DetectedSections.Materials);
            Assert.NotNull(analysis.DetectedSections.Activities);
            Assert.NotNull(analysis.DetectedSections.Adjustments);
            Assert.NotNull(analysis.Mappings.ActivityTable);
            Assert.NotNull(analysis.Mappings.ActivityTable!.TeacherColumn);
            Assert.NotNull(analysis.Mappings.ActivityTable.StudentColumn);
            Assert.Equal("table_2col", analysis.LayoutMode);
            Assert.Equal("Times New Roman", analysis.Typography.DefaultFont);

            // Also verify non-destructive rendering into the real template produces valid OpenXML bytes
            var rendered = TemplateMappingEngine.RenderLessonPlanUsingTemplate(analysis.ToProfile(), file, samplePlan);
            Assert.True(DocxPackageReader.ValidateZipMagic(rendered));
            using var ms = new MemoryStream(rendered);
            using var doc = WordprocessingDocument.Open(ms, false);
            Assert.NotNull(doc.MainDocumentPart?.Document?.Body);
        }
    }

    [Fact]
    public void RealFixture_KhbdTuan1Sample_AnalyzesCleanlyIfPresent()
    {
        var repoRoot = FindRepoRoot();
        var fixturePath = repoRoot != null
            ? Path.Combine(repoRoot, "test", "fixtures", "lesson-plan", "KHBD_TUAN_1_SAMPLE.docx")
            : null;

        if (fixturePath == null || !File.Exists(fixturePath))
        {
            _output.WriteLine("SKIPPED gracefully: Fixture test\\fixtures\\lesson-plan\\KHBD_TUAN_1_SAMPLE.docx not found.");
            return;
        }

        var analysis = WordTemplateAnalyzer.AnalyzeFile(fixturePath);
        Assert.Empty(analysis.FatalErrors);
        Assert.True(analysis.Tables.Count >= 20);
        Assert.NotNull(analysis.DetectedSections.Requirements);
        Assert.NotNull(analysis.DetectedSections.Materials);
        Assert.NotNull(analysis.DetectedSections.Activities);
        Assert.NotNull(analysis.DetectedSections.Adjustments);
        Assert.NotNull(analysis.Mappings.ActivityTable);
        Assert.Equal("Times New Roman", analysis.Typography.DefaultFont);
    }
}
