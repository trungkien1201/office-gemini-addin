using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Text.Json.Serialization;

namespace AiOffice.Core.Teacher.Templates
{
    public static class TemplateConstants
    {
        public const string AnalyzerVersion = "1.1.0";
        public const string SchemaVersion = "word-template-analysis-v1";
        public const int MaxDocxBufferSize = 50 * 1024 * 1024;
        public const int MaxDocumentXmlSize = 20 * 1024 * 1024;
        public const int MaxXmlPartSize = 10 * 1024 * 1024;
        public const int MaxTotalXmlUncompressedBytes = 60 * 1024 * 1024;
        public const int MaxZipEntries = 500;
        public const int MaxActivityHeaderScanRows = 8;
    }

    public sealed class DocxPackageException : Exception
    {
        public string Code { get; }
        public List<TemplateIssue> ValidationErrors { get; }

        public DocxPackageException(string code, string message, Exception? innerException = null, List<TemplateIssue>? validationErrors = null)
            : base(message, innerException)
        {
            Code = code ?? "INVALID_DOCX";
            ValidationErrors = validationErrors ?? new List<TemplateIssue>();
        }
    }

    public class DocxReadOptions
    {
        public int MaxBufferSize { get; set; } = TemplateConstants.MaxDocxBufferSize;
        public int MaxDocumentXmlSize { get; set; } = TemplateConstants.MaxDocumentXmlSize;
        public int MaxXmlPartSize { get; set; } = TemplateConstants.MaxXmlPartSize;
        public int MaxTotalXmlBytes { get; set; } = TemplateConstants.MaxTotalXmlUncompressedBytes;
        public int MaxEntries { get; set; } = TemplateConstants.MaxZipEntries;
    }

    public sealed class TemplateAnalyzeOptions : DocxReadOptions
    {
        public string? TemplateId { get; set; }
        public string? Filename { get; set; }
        public ManualMappingOverrides? ManualOverrides { get; set; }
    }

    public sealed class DocxPartContent
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("xml")]
        public string Xml { get; set; } = string.Empty;

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;
    }

    public sealed class DocxMediaEntry
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;
    }

    public sealed class DocxPageSize
    {
        [JsonPropertyName("widthTwips")]
        public int WidthTwips { get; set; } = 11906;

        [JsonPropertyName("heightTwips")]
        public int HeightTwips { get; set; } = 16838;

        [JsonPropertyName("widthPt")]
        public double WidthPt { get; set; } = 595.3;

        [JsonPropertyName("heightPt")]
        public double HeightPt { get; set; } = 841.9;

        [JsonPropertyName("widthMm")]
        public double WidthMm { get; set; } = 210.0;

        [JsonPropertyName("heightMm")]
        public double HeightMm { get; set; } = 297.0;
    }

    public sealed class DocxPageMargins
    {
        [JsonPropertyName("topTwips")]
        public int TopTwips { get; set; } = 1440;

        [JsonPropertyName("rightTwips")]
        public int RightTwips { get; set; } = 1440;

        [JsonPropertyName("bottomTwips")]
        public int BottomTwips { get; set; } = 1440;

        [JsonPropertyName("leftTwips")]
        public int LeftTwips { get; set; } = 1440;

        [JsonPropertyName("topMm")]
        public double TopMm { get; set; } = 25.4;

        [JsonPropertyName("rightMm")]
        public double RightMm { get; set; } = 25.4;

        [JsonPropertyName("bottomMm")]
        public double BottomMm { get; set; } = 25.4;

        [JsonPropertyName("leftMm")]
        public double LeftMm { get; set; } = 25.4;
    }

    public sealed class DocxHeaderFooterRef
    {
        [JsonPropertyName("type")]
        public string Type { get; set; } = "default";

        [JsonPropertyName("relationshipId")]
        public string? RelationshipId { get; set; }

        [JsonPropertyName("target")]
        public string? Target { get; set; }
    }

    public sealed class DocxSectionProperties
    {
        [JsonPropertyName("sectionIndex")]
        public int SectionIndex { get; set; }

        [JsonPropertyName("pageSize")]
        public DocxPageSize PageSize { get; set; } = new DocxPageSize();

        [JsonPropertyName("orientation")]
        public string Orientation { get; set; } = "portrait";

        [JsonPropertyName("margins")]
        public DocxPageMargins Margins { get; set; } = new DocxPageMargins();

        [JsonPropertyName("headerDistance")]
        public int HeaderDistance { get; set; } = 720;

        [JsonPropertyName("footerDistance")]
        public int FooterDistance { get; set; } = 720;

        [JsonPropertyName("sectionType")]
        public string SectionType { get; set; } = "nextPage";

        [JsonPropertyName("headerReferences")]
        public List<DocxHeaderFooterRef> HeaderReferences { get; set; } = new List<DocxHeaderFooterRef>();

        [JsonPropertyName("footerReferences")]
        public List<DocxHeaderFooterRef> FooterReferences { get; set; } = new List<DocxHeaderFooterRef>();
    }

    public sealed class DocxPageSetup
    {
        [JsonPropertyName("sectionCount")]
        public int SectionCount { get; set; } = 1;

        [JsonPropertyName("sections")]
        public List<DocxSectionProperties> Sections { get; set; } = new List<DocxSectionProperties>();

        [JsonPropertyName("pageSize")]
        public DocxPageSize PageSize { get; set; } = new DocxPageSize();

        [JsonPropertyName("orientation")]
        public string Orientation { get; set; } = "portrait";

        [JsonPropertyName("margins")]
        public DocxPageMargins Margins { get; set; } = new DocxPageMargins();
    }

    public sealed class DocxHeaderFooterInfo
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("relationshipIds")]
        public List<string> RelationshipIds { get; set; } = new List<string>();

        [JsonPropertyName("sectionIndexes")]
        public List<int> SectionIndexes { get; set; } = new List<int>();

        [JsonPropertyName("logicalTextSample")]
        public string LogicalTextSample { get; set; } = string.Empty;

        [JsonPropertyName("containsTables")]
        public bool ContainsTables { get; set; }

        [JsonPropertyName("containsImages")]
        public bool ContainsImages { get; set; }

        [JsonPropertyName("partExists")]
        public bool PartExists { get; set; } = true;
    }

    public sealed class DocxParagraphSpacing
    {
        [JsonPropertyName("before")]
        public int? Before { get; set; }

        [JsonPropertyName("after")]
        public int? After { get; set; }

        [JsonPropertyName("line")]
        public int? Line { get; set; }

        [JsonPropertyName("lineRule")]
        public string? LineRule { get; set; }
    }

    public sealed class TemplatePlaceholderInfo
    {
        [JsonPropertyName("kind")]
        public string Kind { get; set; } = string.Empty;

        [JsonPropertyName("rawText")]
        public string RawText { get; set; } = string.Empty;

        [JsonPropertyName("key")]
        public string Key { get; set; } = string.Empty;

        [JsonPropertyName("paragraphIndex")]
        public int ParagraphIndex { get; set; }

        [JsonPropertyName("insideTable")]
        public bool InsideTable { get; set; }

        [JsonPropertyName("tableIndex")]
        public int? TableIndex { get; set; }

        [JsonPropertyName("rowIndex")]
        public int? RowIndex { get; set; }

        [JsonPropertyName("cellIndex")]
        public int? CellIndex { get; set; }
    }

    public sealed class DocxParagraphInfo
    {
        [JsonPropertyName("index")]
        public int Index { get; set; }

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("rawLength")]
        public int RawLength { get; set; }

        [JsonPropertyName("pStyle")]
        public string? PStyle { get; set; }

        [JsonPropertyName("headingLevel")]
        public int? HeadingLevel { get; set; }

        [JsonPropertyName("alignment")]
        public string? Alignment { get; set; }

        [JsonPropertyName("spacing")]
        public DocxParagraphSpacing? Spacing { get; set; }

        [JsonPropertyName("keepNext")]
        public bool KeepNext { get; set; }

        [JsonPropertyName("keepLines")]
        public bool KeepLines { get; set; }

        [JsonPropertyName("isBold")]
        public bool IsBold { get; set; }

        [JsonPropertyName("isItalic")]
        public bool IsItalic { get; set; }

        [JsonPropertyName("fontSize")]
        public double? FontSize { get; set; }

        [JsonPropertyName("fonts")]
        public List<string> Fonts { get; set; } = new List<string>();

        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();

        [JsonPropertyName("placeholders")]
        public List<TemplatePlaceholderInfo> Placeholders { get; set; } = new List<TemplatePlaceholderInfo>();

        [JsonPropertyName("insideTable")]
        public bool InsideTable { get; set; }

        [JsonPropertyName("tableIndex")]
        public int? TableIndex { get; set; }

        [JsonPropertyName("insideContentControl")]
        public bool InsideContentControl { get; set; }

        [JsonPropertyName("directBodyParagraph")]
        public bool DirectBodyParagraph { get; set; } = true;
    }

    public sealed class DocxGridCol
    {
        [JsonPropertyName("widthTwips")]
        public int WidthTwips { get; set; }
    }

    public sealed class DocxTableWidth
    {
        [JsonPropertyName("widthTwips")]
        public int WidthTwips { get; set; }

        [JsonPropertyName("type")]
        public string Type { get; set; } = "dxa";
    }

    public sealed class DocxTableCellInfo
    {
        [JsonPropertyName("cellIndex")]
        public int CellIndex { get; set; }

        [JsonPropertyName("logicalStartColumn")]
        public int LogicalStartColumn { get; set; }

        [JsonPropertyName("logicalEndColumn")]
        public int LogicalEndColumn { get; set; }

        [JsonPropertyName("gridSpan")]
        public int GridSpan { get; set; } = 1;

        [JsonPropertyName("vMerge")]
        public string? VMerge { get; set; }

        [JsonPropertyName("widthTwips")]
        public int? WidthTwips { get; set; }

        [JsonPropertyName("shading")]
        public string? Shading { get; set; }

        [JsonPropertyName("verticalAlignment")]
        public string? VerticalAlignment { get; set; }

        [JsonPropertyName("isBold")]
        public bool IsBold { get; set; }

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("paragraphs")]
        public List<string> Paragraphs { get; set; } = new List<string>();

        [JsonPropertyName("nestedParagraphs")]
        public List<DocxParagraphInfo> NestedParagraphs { get; set; } = new List<DocxParagraphInfo>();

        [JsonPropertyName("tags")]
        public List<string> Tags { get; set; } = new List<string>();

        [JsonPropertyName("placeholders")]
        public List<TemplatePlaceholderInfo> Placeholders { get; set; } = new List<TemplatePlaceholderInfo>();

        [JsonPropertyName("slotRole")]
        public string? SlotRole { get; set; }
    }

    public sealed class DocxTableRowInfo
    {
        [JsonPropertyName("rowIndex")]
        public int RowIndex { get; set; }

        [JsonPropertyName("isHeader")]
        public bool IsHeader { get; set; }

        [JsonPropertyName("cantSplit")]
        public bool CantSplit { get; set; }

        [JsonPropertyName("height")]
        public int? Height { get; set; }

        [JsonPropertyName("heightRule")]
        public string? HeightRule { get; set; }

        [JsonPropertyName("cells")]
        public List<DocxTableCellInfo> Cells { get; set; } = new List<DocxTableCellInfo>();

        [JsonPropertyName("rawXmlLength")]
        public int RawXmlLength { get; set; }
    }

    public sealed class DocxTableInfo
    {
        [JsonPropertyName("tableIndex")]
        public int TableIndex { get; set; }

        [JsonPropertyName("rowCount")]
        public int RowCount { get; set; }

        [JsonPropertyName("logicalColumnCount")]
        public int LogicalColumnCount { get; set; }

        [JsonPropertyName("gridCols")]
        public List<DocxGridCol> GridCols { get; set; } = new List<DocxGridCol>();

        [JsonPropertyName("tblStyle")]
        public string? TblStyle { get; set; }

        [JsonPropertyName("tblWidth")]
        public DocxTableWidth? TblWidth { get; set; }

        [JsonPropertyName("tblLayout")]
        public string? TblLayout { get; set; }

        [JsonPropertyName("alignment")]
        public string? Alignment { get; set; }

        [JsonPropertyName("hasBorders")]
        public bool HasBorders { get; set; }

        [JsonPropertyName("rows")]
        public List<DocxTableRowInfo> Rows { get; set; } = new List<DocxTableRowInfo>();
    }

    public sealed class DocxOrderedBlock
    {
        [JsonPropertyName("kind")]
        public string Kind { get; set; } = "paragraph";

        [JsonPropertyName("blockIndex")]
        public int BlockIndex { get; set; }

        [JsonPropertyName("paragraph")]
        public DocxParagraphInfo? Paragraph { get; set; }

        [JsonPropertyName("table")]
        public DocxTableInfo? Table { get; set; }
    }

    public sealed class TemplateTypography
    {
        [JsonPropertyName("defaultFont")]
        public string DefaultFont { get; set; } = "Times New Roman";

        [JsonPropertyName("defaultFontSizePt")]
        public double DefaultFontSizePt { get; set; } = 12.0;

        [JsonPropertyName("lineSpacingTwips")]
        public int? LineSpacingTwips { get; set; }

        [JsonPropertyName("lineSpacingMultiplier")]
        public double? LineSpacingMultiplier { get; set; }

        [JsonPropertyName("lineRule")]
        public string? LineRule { get; set; }

        [JsonPropertyName("spaceBeforeTwips")]
        public int? SpaceBeforeTwips { get; set; }

        [JsonPropertyName("spaceAfterTwips")]
        public int? SpaceAfterTwips { get; set; }

        [JsonPropertyName("detectedFonts")]
        public List<string> DetectedFonts { get; set; } = new List<string>();

        [JsonPropertyName("detectedFontSizesPt")]
        public List<double> DetectedFontSizesPt { get; set; } = new List<double>();
    }

    public sealed class DocxPackage
    {
        public string FileHash { get; set; } = string.Empty;
        public int FileSizeBytes { get; set; }
        public string DocumentXml { get; set; } = string.Empty;
        public string StylesXml { get; set; } = string.Empty;
        public string NumberingXml { get; set; } = string.Empty;
        public string SettingsXml { get; set; } = string.Empty;
        public string ContentTypesXml { get; set; } = string.Empty;
        public string DocumentRelsXml { get; set; } = string.Empty;
        public List<DocxPartContent> Headers { get; set; } = new List<DocxPartContent>();
        public List<DocxPartContent> Footers { get; set; } = new List<DocxPartContent>();
        public List<DocxPartContent> Themes { get; set; } = new List<DocxPartContent>();
        public List<DocxMediaEntry> Media { get; set; } = new List<DocxMediaEntry>();
        public List<string> AllEntries { get; set; } = new List<string>();
        public List<DocxOrderedBlock> OrderedBlocks { get; set; } = new List<DocxOrderedBlock>();
        public List<DocxParagraphInfo> Paragraphs { get; set; } = new List<DocxParagraphInfo>();
        public List<DocxTableInfo> Tables { get; set; } = new List<DocxTableInfo>();
        public DocxPageSetup PageSetup { get; set; } = new DocxPageSetup();
        public TemplateTypography Typography { get; set; } = new TemplateTypography();
    }

    public sealed class DocxPackageInventory
    {
        [JsonPropertyName("fileHash")]
        public string FileHash { get; set; } = string.Empty;

        [JsonPropertyName("fileSizeBytes")]
        public int FileSizeBytes { get; set; }

        [JsonPropertyName("entryCount")]
        public int EntryCount { get; set; }

        [JsonPropertyName("entries")]
        public List<string> Entries { get; set; } = new List<string>();

        [JsonPropertyName("hasDocumentXml")]
        public bool HasDocumentXml { get; set; }

        [JsonPropertyName("hasStyles")]
        public bool HasStyles { get; set; }

        [JsonPropertyName("hasNumbering")]
        public bool HasNumbering { get; set; }

        [JsonPropertyName("headerCount")]
        public int HeaderCount { get; set; }

        [JsonPropertyName("footerCount")]
        public int FooterCount { get; set; }

        [JsonPropertyName("mediaCount")]
        public int MediaCount { get; set; }
    }

    public sealed class TemplateHeadingInfo
    {
        [JsonPropertyName("sectionKey")]
        public string SectionKey { get; set; } = string.Empty;

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;

        [JsonPropertyName("paragraphIndex")]
        public int ParagraphIndex { get; set; }
    }

    public sealed class ActivitySubheadingInfo
    {
        [JsonPropertyName("paragraphIndex")]
        public int ParagraphIndex { get; set; }

        [JsonPropertyName("insideTable")]
        public bool InsideTable { get; set; }

        [JsonPropertyName("tableIndex")]
        public int? TableIndex { get; set; }

        [JsonPropertyName("rowIndex")]
        public int? RowIndex { get; set; }

        [JsonPropertyName("phaseKey")]
        public string PhaseKey { get; set; } = "activity";

        [JsonPropertyName("activityNumber")]
        public int? ActivityNumber { get; set; }

        [JsonPropertyName("title")]
        public string Title { get; set; } = string.Empty;

        [JsonPropertyName("text")]
        public string Text { get; set; } = string.Empty;
    }

    public sealed class SectionRangeInfo
    {
        [JsonPropertyName("startParagraphIndex")]
        public int StartParagraphIndex { get; set; }

        [JsonPropertyName("endParagraphIndex")]
        public int EndParagraphIndex { get; set; }

        [JsonPropertyName("headingText")]
        public string HeadingText { get; set; } = string.Empty;
    }

    public sealed class DetectedSectionsInfo
    {
        [JsonPropertyName("requirements")]
        public SectionRangeInfo? Requirements { get; set; }

        [JsonPropertyName("materials")]
        public SectionRangeInfo? Materials { get; set; }

        [JsonPropertyName("activities")]
        public SectionRangeInfo? Activities { get; set; }

        [JsonPropertyName("adjustments")]
        public SectionRangeInfo? Adjustments { get; set; }
    }

    public sealed class TemplateHeaderMetadata
    {
        [JsonPropertyName("school")]
        public string? School { get; set; }

        [JsonPropertyName("teacher")]
        public string? Teacher { get; set; }

        [JsonPropertyName("week")]
        public string? Week { get; set; }

        [JsonPropertyName("date")]
        public string? Date { get; set; }

        [JsonPropertyName("subject")]
        public string? Subject { get; set; }

        [JsonPropertyName("grade")]
        public string? Grade { get; set; }

        [JsonPropertyName("period")]
        public string? Period { get; set; }

        [JsonPropertyName("lessonTitle")]
        public string? LessonTitle { get; set; }

        [JsonPropertyName("duration")]
        public string? Duration { get; set; }

        [JsonPropertyName("bookSeries")]
        public string? BookSeries { get; set; }

        [JsonPropertyName("rawHeaderLines")]
        public List<string> RawHeaderLines { get; set; } = new List<string>();
    }

    public sealed class DocumentMetadata
    {
        [JsonPropertyName("sectionCount")]
        public int SectionCount { get; set; }

        [JsonPropertyName("sections")]
        public List<DocxSectionProperties> Sections { get; set; } = new List<DocxSectionProperties>();

        [JsonPropertyName("pageSize")]
        public DocxPageSize PageSize { get; set; } = new DocxPageSize();

        [JsonPropertyName("orientation")]
        public string Orientation { get; set; } = "portrait";

        [JsonPropertyName("pageMargins")]
        public DocxPageMargins PageMargins { get; set; } = new DocxPageMargins();

        [JsonPropertyName("defaultFont")]
        public string DefaultFont { get; set; } = "Times New Roman";

        [JsonPropertyName("defaultFontSize")]
        public double DefaultFontSize { get; set; } = 12.0;

        [JsonPropertyName("typography")]
        public TemplateTypography Typography { get; set; } = new TemplateTypography();
    }

    public sealed class TemplateStructure
    {
        public DocumentMetadata Document { get; set; } = new DocumentMetadata();
        public List<DocxHeaderFooterInfo> DetailedHeaders { get; set; } = new List<DocxHeaderFooterInfo>();
        public List<DocxHeaderFooterInfo> DetailedFooters { get; set; } = new List<DocxHeaderFooterInfo>();
        public List<DocxParagraphInfo> Paragraphs { get; set; } = new List<DocxParagraphInfo>();
        public List<DocxOrderedBlock> OrderedBlocks { get; set; } = new List<DocxOrderedBlock>();
        public List<TemplateHeadingInfo> Headings { get; set; } = new List<TemplateHeadingInfo>();
        public List<ActivitySubheadingInfo> ActivitySubheadings { get; set; } = new List<ActivitySubheadingInfo>();
        public DetectedSectionsInfo DetectedSections { get; set; } = new DetectedSectionsInfo();
        public List<DocxTableInfo> Tables { get; set; } = new List<DocxTableInfo>();
        public List<string> DetectedTags { get; set; } = new List<string>();
        public List<TemplatePlaceholderInfo> Placeholders { get; set; } = new List<TemplatePlaceholderInfo>();
        public string LayoutMode { get; set; } = "table_2col";
        public TemplateTypography Typography { get; set; } = new TemplateTypography();
        public TemplateHeaderMetadata HeaderMetadata { get; set; } = new TemplateHeaderMetadata();
        public DocxPageSetup PageSetup { get; set; } = new DocxPageSetup();
        public bool HasNumbering { get; set; }
        public int HeaderCount { get; set; }
        public int FooterCount { get; set; }
    }

    public sealed class TableScoreInfo
    {
        [JsonPropertyName("tableIndex")]
        public int TableIndex { get; set; }

        [JsonPropertyName("rowCount")]
        public int RowCount { get; set; }

        [JsonPropertyName("logicalColumnCount")]
        public int LogicalColumnCount { get; set; }

        [JsonPropertyName("score")]
        public int Score { get; set; }

        [JsonPropertyName("isSignature")]
        public bool IsSignature { get; set; }

        [JsonPropertyName("isMetadata")]
        public bool IsMetadata { get; set; }

        [JsonPropertyName("headerRowIndex")]
        public int HeaderRowIndex { get; set; } = -1;

        [JsonPropertyName("teacherColumn")]
        public int? TeacherColumn { get; set; }

        [JsonPropertyName("studentColumn")]
        public int? StudentColumn { get; set; }

        [JsonPropertyName("phaseColumn")]
        public int? PhaseColumn { get; set; }

        [JsonPropertyName("expectedProductColumn")]
        public int? ExpectedProductColumn { get; set; }
    }

    public sealed class ParagraphMappingEntry
    {
        [JsonPropertyName("type")]
        public string? Type { get; set; }

        [JsonPropertyName("strategy")]
        public string? Strategy { get; set; }

        [JsonPropertyName("label")]
        public string? Label { get; set; }

        [JsonPropertyName("tag")]
        public string? Tag { get; set; }

        [JsonPropertyName("paragraphIndex")]
        public int? ParagraphIndex { get; set; }

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; }

        [JsonPropertyName("evidence")]
        public string? Evidence { get; set; }

        [JsonPropertyName("isManualOverride")]
        public bool? IsManualOverride { get; set; }
    }

    public sealed class SectionMappingEntry
    {
        [JsonPropertyName("startParagraphIndex")]
        public int? StartParagraphIndex { get; set; }

        [JsonPropertyName("endParagraphIndex")]
        public int? EndParagraphIndex { get; set; }

        [JsonPropertyName("headingText")]
        public string? HeadingText { get; set; }

        [JsonPropertyName("targetType")]
        public string? TargetType { get; set; }

        [JsonPropertyName("insideTable")]
        public bool? InsideTable { get; set; }

        [JsonPropertyName("tableIndex")]
        public int? TableIndex { get; set; }

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; }

        [JsonPropertyName("isManualOverride")]
        public bool? IsManualOverride { get; set; }
    }

    public sealed class PrototypeCellInfo
    {
        [JsonPropertyName("cellIndex")]
        public int CellIndex { get; set; }

        [JsonPropertyName("logicalStartColumn")]
        public int LogicalStartColumn { get; set; }

        [JsonPropertyName("logicalEndColumn")]
        public int LogicalEndColumn { get; set; }

        [JsonPropertyName("gridSpan")]
        public int GridSpan { get; set; } = 1;

        [JsonPropertyName("vMerge")]
        public string? VMerge { get; set; }

        [JsonPropertyName("widthTwips")]
        public int? WidthTwips { get; set; }

        [JsonPropertyName("shading")]
        public string? Shading { get; set; }

        [JsonPropertyName("slotRole")]
        public string? SlotRole { get; set; }
    }

    public sealed class PrototypeRowInfo
    {
        [JsonPropertyName("rowIndex")]
        public int RowIndex { get; set; }

        [JsonPropertyName("isHeader")]
        public bool IsHeader { get; set; }

        [JsonPropertyName("cantSplit")]
        public bool CantSplit { get; set; }

        [JsonPropertyName("cells")]
        public List<PrototypeCellInfo> Cells { get; set; } = new List<PrototypeCellInfo>();
    }

    public sealed class ActivityTableMapping
    {
        [JsonPropertyName("tableIndex")]
        public int? TableIndex { get; set; }

        [JsonPropertyName("headerRowIndex")]
        public int? HeaderRowIndex { get; set; }

        [JsonPropertyName("prototypeRowIndex")]
        public int? PrototypeRowIndex { get; set; }

        [JsonPropertyName("activityStartRow")]
        public int? ActivityStartRow { get; set; }

        [JsonPropertyName("activityEndRow")]
        public int? ActivityEndRow { get; set; }

        [JsonPropertyName("teacherColumn")]
        public int? TeacherColumn { get; set; }

        [JsonPropertyName("studentColumn")]
        public int? StudentColumn { get; set; }

        [JsonPropertyName("phaseColumn")]
        public int? PhaseColumn { get; set; }

        [JsonPropertyName("expectedProductColumn")]
        public int? ExpectedProductColumn { get; set; }

        [JsonPropertyName("logicalColumnCount")]
        public int LogicalColumnCount { get; set; }

        [JsonPropertyName("hasMergedActivityHeaders")]
        public bool HasMergedActivityHeaders { get; set; }

        [JsonPropertyName("slotRoles")]
        public List<string> SlotRoles { get; set; } = new List<string>();

        [JsonPropertyName("prototypeRow")]
        public PrototypeRowInfo? PrototypeRow { get; set; }

        [JsonPropertyName("confidence")]
        public double Confidence { get; set; }

        [JsonPropertyName("isManualOverride")]
        public bool? IsManualOverride { get; set; }
    }

    public sealed class TemplateMappings
    {
        [JsonPropertyName("lessonTitle")]
        public ParagraphMappingEntry? LessonTitle { get; set; }

        [JsonPropertyName("subject")]
        public ParagraphMappingEntry? Subject { get; set; }

        [JsonPropertyName("grade")]
        public ParagraphMappingEntry? Grade { get; set; }

        [JsonPropertyName("duration")]
        public ParagraphMappingEntry? Duration { get; set; }

        [JsonPropertyName("requirementsSection")]
        public SectionMappingEntry? RequirementsSection { get; set; }

        [JsonPropertyName("materialsSection")]
        public SectionMappingEntry? MaterialsSection { get; set; }

        [JsonPropertyName("activityTable")]
        public ActivityTableMapping? ActivityTable { get; set; }

        [JsonPropertyName("adjustmentsSection")]
        public SectionMappingEntry? AdjustmentsSection { get; set; }

        [JsonPropertyName("homeworkSection")]
        public SectionMappingEntry? HomeworkSection { get; set; }
    }

    public sealed class ManualActivityTableOverride
    {
        public int? TableIndex { get; set; }
        public int? HeaderRowIndex { get; set; }
        public int? PrototypeRowIndex { get; set; }
        public int? ActivityStartRow { get; set; }
        public int? ActivityEndRow { get; set; }
        public int? TeacherColumn { get; set; }
        public int? StudentColumn { get; set; }
        public int? PhaseColumn { get; set; }
        public int? ExpectedProductColumn { get; set; }
    }

    public sealed class ManualParagraphOverride
    {
        public int? ParagraphIndex { get; set; }
        public string? Strategy { get; set; }
        public string? Label { get; set; }
        public string? Tag { get; set; }
    }

    public sealed class ManualSectionOverride
    {
        public int? StartParagraphIndex { get; set; }
        public int? EndParagraphIndex { get; set; }
        public string? HeadingText { get; set; }
    }

    public sealed class ManualMappingOverrides
    {
        public ManualActivityTableOverride? ActivityTable { get; set; }
        public ManualParagraphOverride? LessonTitle { get; set; }
        public ManualParagraphOverride? Subject { get; set; }
        public ManualParagraphOverride? Grade { get; set; }
        public ManualParagraphOverride? Duration { get; set; }
        public ManualSectionOverride? RequirementsSection { get; set; }
        public ManualSectionOverride? MaterialsSection { get; set; }
        public ManualSectionOverride? AdjustmentsSection { get; set; }

        public bool HasAnyOverride() =>
            ActivityTable != null ||
            LessonTitle != null ||
            Subject != null ||
            Grade != null ||
            Duration != null ||
            RequirementsSection != null ||
            MaterialsSection != null ||
            AdjustmentsSection != null;
    }

    public sealed class TemplateIssue
    {
        [JsonPropertyName("code")]
        public string Code { get; set; } = string.Empty;

        [JsonPropertyName("message")]
        public string Message { get; set; } = string.Empty;
    }

    public sealed class OverrideValidationResult
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("errors")]
        public List<TemplateIssue> Errors { get; set; } = new List<TemplateIssue>();
    }

    public sealed class TemplateQaResult
    {
        [JsonPropertyName("isValid")]
        public bool IsValid { get; set; }

        [JsonPropertyName("fatalErrors")]
        public List<TemplateIssue> FatalErrors { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("warnings")]
        public List<TemplateIssue> Warnings { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("needsReview")]
        public bool NeedsReview { get; set; }

        [JsonPropertyName("coverageScore")]
        public double CoverageScore { get; set; }

        [JsonPropertyName("foundSections")]
        public List<string> FoundSections { get; set; } = new List<string>();

        [JsonPropertyName("missingSections")]
        public List<string> MissingSections { get; set; } = new List<string>();
    }

    public sealed class TemplateMappingResult
    {
        public TemplateMappings Mappings { get; set; } = new TemplateMappings();
        public Dictionary<string, double> Confidence { get; set; } = new Dictionary<string, double>(StringComparer.Ordinal);
        public List<TableScoreInfo> ScoredTables { get; set; } = new List<TableScoreInfo>();
        public string LayoutMode { get; set; } = "table_2col";
        public ActivityTableMapping? ActivityTableSchema { get; set; }
    }

    public sealed class TemplateSectionSummary
    {
        [JsonPropertyName("sectionKey")]
        public string SectionKey { get; set; } = string.Empty;

        [JsonPropertyName("headingText")]
        public string HeadingText { get; set; } = string.Empty;

        [JsonPropertyName("startParagraphIndex")]
        public int StartParagraphIndex { get; set; }

        [JsonPropertyName("endParagraphIndex")]
        public int EndParagraphIndex { get; set; }
    }

    public sealed class TemplateAnalysisProfile
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = TemplateConstants.SchemaVersion;

        [JsonPropertyName("analyzerVersion")]
        public string AnalyzerVersion { get; set; } = TemplateConstants.AnalyzerVersion;

        [JsonPropertyName("layoutMode")]
        public string LayoutMode { get; set; } = "table_2col";

        [JsonPropertyName("sections")]
        public List<TemplateSectionSummary> Sections { get; set; } = new List<TemplateSectionSummary>();

        [JsonPropertyName("detectedSections")]
        public DetectedSectionsInfo DetectedSections { get; set; } = new DetectedSectionsInfo();

        [JsonPropertyName("activitySubheadings")]
        public List<ActivitySubheadingInfo> ActivitySubheadings { get; set; } = new List<ActivitySubheadingInfo>();

        [JsonPropertyName("activityTableSchema")]
        public ActivityTableMapping? ActivityTableSchema { get; set; }

        [JsonPropertyName("placeholders")]
        public List<TemplatePlaceholderInfo> Placeholders { get; set; } = new List<TemplatePlaceholderInfo>();

        [JsonPropertyName("detectedTags")]
        public List<string> DetectedTags { get; set; } = new List<string>();

        [JsonPropertyName("headerMetadata")]
        public TemplateHeaderMetadata HeaderMetadata { get; set; } = new TemplateHeaderMetadata();

        [JsonPropertyName("typography")]
        public TemplateTypography Typography { get; set; } = new TemplateTypography();

        [JsonPropertyName("pageSetup")]
        public DocxPageSetup PageSetup { get; set; } = new DocxPageSetup();

        [JsonPropertyName("mappings")]
        public TemplateMappings Mappings { get; set; } = new TemplateMappings();

        [JsonPropertyName("confidence")]
        public Dictionary<string, double> Confidence { get; set; } = new Dictionary<string, double>(StringComparer.Ordinal);

        [JsonPropertyName("scoredTables")]
        public List<TableScoreInfo> ScoredTables { get; set; } = new List<TableScoreInfo>();

        [JsonPropertyName("fileHash")]
        public string FileHash { get; set; } = string.Empty;

        [JsonPropertyName("filename")]
        public string? Filename { get; set; }

        [JsonPropertyName("coverageScore")]
        public double CoverageScore { get; set; }

        [JsonPropertyName("warnings")]
        public List<TemplateIssue> Warnings { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("fatalErrors")]
        public List<TemplateIssue> FatalErrors { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("needsReview")]
        public bool NeedsReview { get; set; }
    }

    public sealed class TemplateFileInfo
    {
        [JsonPropertyName("templateId")]
        public string? TemplateId { get; set; }

        [JsonPropertyName("filename")]
        public string? Filename { get; set; }

        [JsonPropertyName("fileHash")]
        public string FileHash { get; set; } = string.Empty;

        [JsonPropertyName("fileSizeBytes")]
        public int FileSizeBytes { get; set; }
    }

    public sealed class NamedPartRef
    {
        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;
    }

    public sealed class TemplateStalenessResult
    {
        [JsonPropertyName("isStale")]
        public bool IsStale { get; set; }

        [JsonPropertyName("reason")]
        public string? Reason { get; set; }

        [JsonPropertyName("existingFileHash")]
        public string? ExistingFileHash { get; set; }

        [JsonPropertyName("currentFileHash")]
        public string? CurrentFileHash { get; set; }

        [JsonPropertyName("analysisVersion")]
        public string? AnalysisVersion { get; set; }

        [JsonPropertyName("currentVersion")]
        public string? CurrentVersion { get; set; }
    }

    public sealed class WordTemplateAnalysis
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = TemplateConstants.SchemaVersion;

        [JsonPropertyName("analyzerVersion")]
        public string AnalyzerVersion { get; set; } = TemplateConstants.AnalyzerVersion;

        [JsonPropertyName("template")]
        public TemplateFileInfo Template { get; set; } = new TemplateFileInfo();

        [JsonPropertyName("document")]
        public DocumentMetadata Document { get; set; } = new DocumentMetadata();

        [JsonPropertyName("headers")]
        public List<DocxHeaderFooterInfo> Headers { get; set; } = new List<DocxHeaderFooterInfo>();

        [JsonPropertyName("footers")]
        public List<DocxHeaderFooterInfo> Footers { get; set; } = new List<DocxHeaderFooterInfo>();

        [JsonPropertyName("themes")]
        public List<NamedPartRef> Themes { get; set; } = new List<NamedPartRef>();

        [JsonPropertyName("media")]
        public List<DocxMediaEntry> Media { get; set; } = new List<DocxMediaEntry>();

        [JsonPropertyName("headings")]
        public List<TemplateHeadingInfo> Headings { get; set; } = new List<TemplateHeadingInfo>();

        [JsonPropertyName("activitySubheadings")]
        public List<ActivitySubheadingInfo> ActivitySubheadings { get; set; } = new List<ActivitySubheadingInfo>();

        [JsonPropertyName("paragraphs")]
        public List<DocxParagraphInfo> Paragraphs { get; set; } = new List<DocxParagraphInfo>();

        [JsonPropertyName("orderedBlocks")]
        public List<DocxOrderedBlock> OrderedBlocks { get; set; } = new List<DocxOrderedBlock>();

        [JsonPropertyName("tables")]
        public List<DocxTableInfo> Tables { get; set; } = new List<DocxTableInfo>();

        [JsonPropertyName("detectedSections")]
        public DetectedSectionsInfo DetectedSections { get; set; } = new DetectedSectionsInfo();

        [JsonPropertyName("detectedTags")]
        public List<string> DetectedTags { get; set; } = new List<string>();

        [JsonPropertyName("placeholders")]
        public List<TemplatePlaceholderInfo> Placeholders { get; set; } = new List<TemplatePlaceholderInfo>();

        [JsonPropertyName("layoutMode")]
        public string LayoutMode { get; set; } = "table_2col";

        [JsonPropertyName("headerMetadata")]
        public TemplateHeaderMetadata HeaderMetadata { get; set; } = new TemplateHeaderMetadata();

        [JsonPropertyName("typography")]
        public TemplateTypography Typography { get; set; } = new TemplateTypography();

        [JsonPropertyName("activityTableSchema")]
        public ActivityTableMapping? ActivityTableSchema { get; set; }

        [JsonPropertyName("mappings")]
        public TemplateMappings Mappings { get; set; } = new TemplateMappings();

        [JsonPropertyName("confidence")]
        public Dictionary<string, double> Confidence { get; set; } = new Dictionary<string, double>(StringComparer.Ordinal);

        [JsonPropertyName("scoredTables")]
        public List<TableScoreInfo> ScoredTables { get; set; } = new List<TableScoreInfo>();

        [JsonPropertyName("warnings")]
        public List<TemplateIssue> Warnings { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("fatalErrors")]
        public List<TemplateIssue> FatalErrors { get; set; } = new List<TemplateIssue>();

        [JsonPropertyName("needsReview")]
        public bool NeedsReview { get; set; }

        [JsonPropertyName("coverageScore")]
        public double CoverageScore { get; set; }

        [JsonPropertyName("foundSections")]
        public List<string> FoundSections { get; set; } = new List<string>();

        [JsonPropertyName("missingSections")]
        public List<string> MissingSections { get; set; } = new List<string>();

        [JsonPropertyName("analyzedAt")]
        public string AnalyzedAt { get; set; } = DateTime.UtcNow.ToString("O");

        [JsonIgnore]
        public TemplateAnalysisProfile? Profile { get; set; }

        public TemplateAnalysisProfile ToProfile()
        {
            if (Profile != null)
            {
                return Profile;
            }

            var sections = new List<TemplateSectionSummary>();
            if (DetectedSections.Requirements != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "requirements",
                    HeadingText = DetectedSections.Requirements.HeadingText,
                    StartParagraphIndex = DetectedSections.Requirements.StartParagraphIndex,
                    EndParagraphIndex = DetectedSections.Requirements.EndParagraphIndex
                });
            }
            if (DetectedSections.Materials != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "materials",
                    HeadingText = DetectedSections.Materials.HeadingText,
                    StartParagraphIndex = DetectedSections.Materials.StartParagraphIndex,
                    EndParagraphIndex = DetectedSections.Materials.EndParagraphIndex
                });
            }
            if (DetectedSections.Activities != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "activities",
                    HeadingText = DetectedSections.Activities.HeadingText,
                    StartParagraphIndex = DetectedSections.Activities.StartParagraphIndex,
                    EndParagraphIndex = DetectedSections.Activities.EndParagraphIndex
                });
            }
            if (DetectedSections.Adjustments != null)
            {
                sections.Add(new TemplateSectionSummary
                {
                    SectionKey = "adjustments",
                    HeadingText = DetectedSections.Adjustments.HeadingText,
                    StartParagraphIndex = DetectedSections.Adjustments.StartParagraphIndex,
                    EndParagraphIndex = DetectedSections.Adjustments.EndParagraphIndex
                });
            }

            return new TemplateAnalysisProfile
            {
                SchemaVersion = SchemaVersion,
                AnalyzerVersion = AnalyzerVersion,
                LayoutMode = LayoutMode,
                Sections = sections,
                DetectedSections = DetectedSections,
                ActivitySubheadings = ActivitySubheadings,
                ActivityTableSchema = ActivityTableSchema ?? Mappings.ActivityTable,
                Placeholders = Placeholders,
                DetectedTags = DetectedTags,
                HeaderMetadata = HeaderMetadata,
                Typography = Typography,
                PageSetup = new DocxPageSetup
                {
                    SectionCount = Document.SectionCount,
                    Sections = Document.Sections,
                    PageSize = Document.PageSize,
                    Orientation = Document.Orientation,
                    Margins = Document.PageMargins
                },
                Mappings = Mappings,
                Confidence = Confidence,
                ScoredTables = ScoredTables,
                FileHash = Template.FileHash,
                Filename = Template.Filename,
                CoverageScore = CoverageScore,
                Warnings = Warnings,
                FatalErrors = FatalErrors,
                NeedsReview = NeedsReview
            };
        }
    }

    public sealed class LessonPlanIdentity
    {
        [JsonPropertyName("subject")]
        public string Subject { get; set; } = string.Empty;

        [JsonPropertyName("grade")]
        public int Grade { get; set; } = 3;

        [JsonPropertyName("bookSeriesId")]
        public string BookSeriesId { get; set; } = string.Empty;

        [JsonPropertyName("lessonTitle")]
        public string LessonTitle { get; set; } = string.Empty;

        [JsonPropertyName("lessonPart")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("lessonNumber")]
        public string? LessonNumber { get; set; }

        [JsonPropertyName("className")]
        public string? ClassName { get; set; }

        [JsonPropertyName("schoolYear")]
        public string? SchoolYear { get; set; }

        [JsonPropertyName("schoolName")]
        public string? SchoolName { get; set; }

        [JsonPropertyName("teacherName")]
        public string? TeacherName { get; set; }

        [JsonPropertyName("totalDurationMinutes")]
        public int TotalDurationMinutes { get; set; } = 35;
    }

    public sealed class LessonPlanSourceRef
    {
        [JsonPropertyName("textbook")]
        public string? Textbook { get; set; }

        [JsonPropertyName("pdfPage")]
        public int? PdfPage { get; set; }

        [JsonPropertyName("page")]
        public int? Page { get; set; }

        [JsonPropertyName("sourceType")]
        public string? SourceType { get; set; }

        [JsonPropertyName("evidenceId")]
        public string? EvidenceId { get; set; }

        [JsonPropertyName("evidence")]
        public string? Evidence { get; set; }

        [JsonPropertyName("quote")]
        public string? Quote { get; set; }
    }

    public sealed class LessonPlanSourceMetadata
    {
        [JsonPropertyName("textbookId")]
        public string? TextbookId { get; set; }

        [JsonPropertyName("catalogLessonId")]
        public string? CatalogLessonId { get; set; }

        [JsonPropertyName("startPage")]
        public int? StartPage { get; set; }

        [JsonPropertyName("endPage")]
        public int? EndPage { get; set; }

        [JsonPropertyName("revision")]
        public int Revision { get; set; }
    }

    public sealed class LessonPlanCompetency
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("category")]
        public string Category { get; set; } = "specific";

        [JsonPropertyName("description")]
        public string Description { get; set; } = string.Empty;
    }

    public sealed class LessonPlanRequirements
    {
        [JsonPropertyName("competencies")]
        public List<LessonPlanCompetency> Competencies { get; set; } = new List<LessonPlanCompetency>();

        [JsonPropertyName("qualities")]
        public List<string> Qualities { get; set; } = new List<string>();
    }

    public sealed class LessonPlanMaterials
    {
        [JsonPropertyName("teacher")]
        public List<string> Teacher { get; set; } = new List<string>();

        [JsonPropertyName("students")]
        public List<string> Students { get; set; } = new List<string>();
    }

    public sealed class LessonPlanActivity
    {
        [JsonPropertyName("id")]
        public string Id { get; set; } = string.Empty;

        [JsonPropertyName("activityNumber")]
        public int? ActivityNumber { get; set; }

        [JsonPropertyName("name")]
        public string Name { get; set; } = string.Empty;

        [JsonPropertyName("title")]
        public string? Title { get; set; }

        [JsonPropertyName("phase")]
        public string Phase { get; set; } = string.Empty;

        [JsonPropertyName("durationMinutes")]
        public int DurationMinutes { get; set; }

        [JsonPropertyName("objectiveIds")]
        public List<string> ObjectiveIds { get; set; } = new List<string>();

        [JsonPropertyName("objectives")]
        public string? Objectives { get; set; }

        [JsonPropertyName("teacherActions")]
        public string TeacherActions { get; set; } = string.Empty;

        [JsonPropertyName("teacherActivity")]
        public string? TeacherActivity { get; set; }

        [JsonPropertyName("studentActions")]
        public string StudentActions { get; set; } = string.Empty;

        [JsonPropertyName("studentActivity")]
        public string? StudentActivity { get; set; }

        [JsonPropertyName("questions")]
        public List<string> Questions { get; set; } = new List<string>();

        [JsonPropertyName("answers")]
        public List<string> Answers { get; set; } = new List<string>();

        [JsonPropertyName("expectedProducts")]
        public string ExpectedProducts { get; set; } = string.Empty;

        [JsonPropertyName("expectedProduct")]
        public string? ExpectedProduct { get; set; }

        [JsonPropertyName("assessment")]
        public string Assessment { get; set; } = string.Empty;

        [JsonPropertyName("differentiationActions")]
        public string? DifferentiationActions { get; set; }

        [JsonPropertyName("sourceReferences")]
        public List<LessonPlanSourceRef> SourceReferences { get; set; } = new List<LessonPlanSourceRef>();

        [JsonPropertyName("isAiSupplemented")]
        public bool IsAiSupplemented { get; set; }
    }

    public sealed class ScheduleRenderContext
    {
        [JsonPropertyName("week_number")]
        public int? WeekNumber { get; set; }

        [JsonPropertyName("date")]
        public string? Date { get; set; }

        [JsonPropertyName("day_of_week")]
        public string? DayOfWeek { get; set; }

        [JsonPropertyName("period_number")]
        public int? PeriodNumber { get; set; }

        [JsonPropertyName("lesson_part")]
        public string? LessonPart { get; set; }

        [JsonPropertyName("lesson_number")]
        public string? LessonNumber { get; set; }
    }

    public sealed class LessonPlanRenderOptions
    {
        public bool IncludeSourceReferences { get; set; }
        public string? Semester { get; set; }
        public int? WeekNumber { get; set; }
        public int? PeriodNumber { get; set; }
        public string? Date { get; set; }
        public string? SchoolName { get; set; }
        public string? TeacherName { get; set; }
    }

    public sealed class LessonPlanRenderInput
    {
        [JsonPropertyName("schemaVersion")]
        public string SchemaVersion { get; set; } = "lesson-plan-v1";

        [JsonPropertyName("identity")]
        public LessonPlanIdentity Identity { get; set; } = new LessonPlanIdentity();

        [JsonPropertyName("source")]
        public LessonPlanSourceMetadata? Source { get; set; }

        [JsonPropertyName("requirements")]
        public LessonPlanRequirements Requirements { get; set; } = new LessonPlanRequirements();

        [JsonPropertyName("materials")]
        public LessonPlanMaterials Materials { get; set; } = new LessonPlanMaterials();

        [JsonPropertyName("activities")]
        public List<LessonPlanActivity> Activities { get; set; } = new List<LessonPlanActivity>();

        [JsonPropertyName("homework")]
        public string? Homework { get; set; }

        [JsonPropertyName("adjustmentsAfterLesson")]
        public string AdjustmentsAfterLesson { get; set; } = string.Empty;

        [JsonPropertyName("schedule")]
        public ScheduleRenderContext? Schedule { get; set; }

        [JsonPropertyName("options")]
        public LessonPlanRenderOptions? Options { get; set; }

        public static LessonPlanRenderInput FromJson(string json)
        {
            if (string.IsNullOrWhiteSpace(json))
            {
                throw new ArgumentException("Lesson plan JSON cannot be empty.", nameof(json));
            }

            using var doc = JsonDocument.Parse(json);
            var root = doc.RootElement;
            if (root.ValueKind != JsonValueKind.Object)
            {
                throw new FormatException("Lesson plan JSON root must be a JSON object.");
            }

            var result = new LessonPlanRenderInput();
            if (TryGetProp(root, "schemaVersion", out var sv) && sv.ValueKind == JsonValueKind.String)
            {
                result.SchemaVersion = sv.GetString() ?? "lesson-plan-v1";
            }

            if (TryGetProp(root, "identity", out var idEl) && idEl.ValueKind == JsonValueKind.Object)
            {
                result.Identity.Subject = GetString(idEl, "subject") ?? string.Empty;
                result.Identity.Grade = GetInt(idEl, "grade") ?? 3;
                result.Identity.BookSeriesId = GetString(idEl, "bookSeriesId") ?? string.Empty;
                result.Identity.LessonTitle = GetString(idEl, "lessonTitle") ?? string.Empty;
                result.Identity.LessonPart = GetString(idEl, "lessonPart");
                result.Identity.LessonNumber = GetString(idEl, "lessonNumber");
                result.Identity.ClassName = GetString(idEl, "className");
                result.Identity.SchoolYear = GetString(idEl, "schoolYear");
                result.Identity.SchoolName = GetString(idEl, "schoolName");
                result.Identity.TeacherName = GetString(idEl, "teacherName");
                result.Identity.TotalDurationMinutes = GetInt(idEl, "totalDurationMinutes") ?? 35;
            }
            else
            {
                result.Identity.Subject = GetString(root, "subject") ?? string.Empty;
                result.Identity.Grade = GetInt(root, "grade") ?? 3;
                result.Identity.BookSeriesId = GetString(root, "book_series_id") ?? GetString(root, "bookSeriesId") ?? string.Empty;
                result.Identity.LessonTitle = GetString(root, "lesson_title") ?? GetString(root, "topic") ?? GetString(root, "title") ?? string.Empty;
                result.Identity.LessonPart = GetString(root, "lesson_part") ?? GetString(root, "lessonPart");
                result.Identity.TotalDurationMinutes = GetInt(root, "totalDuration") ?? GetInt(root, "duration_minutes") ?? 35;
            }

            if (TryGetProp(root, "source", out var srcEl) && srcEl.ValueKind == JsonValueKind.Object)
            {
                result.Source = new LessonPlanSourceMetadata
                {
                    TextbookId = GetString(srcEl, "textbookId"),
                    CatalogLessonId = GetString(srcEl, "catalogLessonId"),
                    StartPage = GetInt(srcEl, "startPage"),
                    EndPage = GetInt(srcEl, "endPage"),
                    Revision = GetInt(srcEl, "revision") ?? 0
                };
            }

            if (TryGetProp(root, "requirements", out var reqEl) && reqEl.ValueKind == JsonValueKind.Object)
            {
                if (TryGetProp(reqEl, "competencies", out var compArr) && compArr.ValueKind == JsonValueKind.Array)
                {
                    foreach (var item in compArr.EnumerateArray())
                    {
                        if (item.ValueKind == JsonValueKind.Object)
                        {
                            result.Requirements.Competencies.Add(new LessonPlanCompetency
                            {
                                Id = GetString(item, "id") ?? string.Empty,
                                Category = GetString(item, "category") ?? "specific",
                                Description = GetString(item, "description") ?? string.Empty
                            });
                        }
                        else if (item.ValueKind == JsonValueKind.String)
                        {
                            result.Requirements.Competencies.Add(new LessonPlanCompetency
                            {
                                Category = "specific",
                                Description = item.GetString() ?? string.Empty
                            });
                        }
                    }
                }
                if (TryGetProp(reqEl, "qualities", out var qualArr) && qualArr.ValueKind == JsonValueKind.Array)
                {
                    foreach (var q in qualArr.EnumerateArray())
                    {
                        var qs = q.ValueKind == JsonValueKind.String ? q.GetString() : q.ToString();
                        if (!string.IsNullOrWhiteSpace(qs))
                        {
                            result.Requirements.Qualities.Add(qs!.Trim());
                        }
                    }
                }
            }
            else if (TryGetProp(root, "objectives", out var objEl) && objEl.ValueKind == JsonValueKind.Object)
            {
                AddStringListAsCompetencies(objEl, "knowledge", "specific", result.Requirements.Competencies);
                AddStringListAsCompetencies(objEl, "skills", "general", result.Requirements.Competencies);
                if (TryGetProp(objEl, "qualities", out var qArr) && qArr.ValueKind == JsonValueKind.Array)
                {
                    foreach (var q in qArr.EnumerateArray())
                    {
                        if (q.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(q.GetString()))
                        {
                            result.Requirements.Qualities.Add(q.GetString()!.Trim());
                        }
                    }
                }
            }

            if (TryGetProp(root, "materials", out var matEl) && matEl.ValueKind == JsonValueKind.Object)
            {
                ReadStringList(matEl, "teacher", result.Materials.Teacher);
                ReadStringList(matEl, "students", result.Materials.Students);
            }

            if (TryGetProp(root, "activities", out var actArr) && actArr.ValueKind == JsonValueKind.Array)
            {
                var idx = 0;
                foreach (var actEl in actArr.EnumerateArray())
                {
                    if (actEl.ValueKind != JsonValueKind.Object) continue;
                    idx++;
                    var act = new LessonPlanActivity
                    {
                        Id = GetString(actEl, "id") ?? ("ACT-" + idx),
                        ActivityNumber = GetInt(actEl, "activityNumber") ?? idx,
                        Name = GetString(actEl, "name") ?? GetString(actEl, "title") ?? ("Hoạt động " + idx),
                        Title = GetString(actEl, "title"),
                        Phase = GetString(actEl, "phase") ?? string.Empty,
                        DurationMinutes = GetInt(actEl, "durationMinutes") ?? 0,
                        Objectives = GetString(actEl, "objectives"),
                        TeacherActions = GetString(actEl, "teacherActions") ?? GetString(actEl, "teacherActivity") ?? string.Empty,
                        TeacherActivity = GetString(actEl, "teacherActivity"),
                        StudentActions = GetString(actEl, "studentActions") ?? GetString(actEl, "studentActivity") ?? string.Empty,
                        StudentActivity = GetString(actEl, "studentActivity"),
                        ExpectedProducts = GetString(actEl, "expectedProducts") ?? GetString(actEl, "expectedProduct") ?? string.Empty,
                        ExpectedProduct = GetString(actEl, "expectedProduct"),
                        Assessment = GetString(actEl, "assessment") ?? string.Empty,
                        DifferentiationActions = GetString(actEl, "differentiationActions"),
                        IsAiSupplemented = TryGetProp(actEl, "isAiSupplemented", out var aiEl) && aiEl.ValueKind == JsonValueKind.True
                    };

                    ReadStringList(actEl, "objectiveIds", act.ObjectiveIds);
                    ReadStringList(actEl, "questions", act.Questions);
                    ReadStringList(actEl, "answers", act.Answers);

                    if (TryGetProp(actEl, "sourceReferences", out var refArr) && refArr.ValueKind == JsonValueKind.Array)
                    {
                        foreach (var rEl in refArr.EnumerateArray())
                        {
                            if (rEl.ValueKind != JsonValueKind.Object) continue;
                            act.SourceReferences.Add(new LessonPlanSourceRef
                            {
                                Textbook = GetString(rEl, "textbook"),
                                PdfPage = GetInt(rEl, "pdfPage"),
                                Page = GetInt(rEl, "page"),
                                SourceType = GetString(rEl, "sourceType"),
                                EvidenceId = GetString(rEl, "evidenceId"),
                                Evidence = GetString(rEl, "evidence"),
                                Quote = GetString(rEl, "quote")
                            });
                        }
                    }

                    result.Activities.Add(act);
                }
            }

            if (TryGetProp(root, "homework", out var hwEl))
            {
                if (hwEl.ValueKind == JsonValueKind.String)
                {
                    result.Homework = hwEl.GetString();
                }
                else if (hwEl.ValueKind == JsonValueKind.Object)
                {
                    result.Homework = GetString(hwEl, "description") ?? GetString(hwEl, "content") ?? hwEl.GetRawText();
                }
                else if (hwEl.ValueKind == JsonValueKind.Array)
                {
                    var items = new List<string>();
                    foreach (var it in hwEl.EnumerateArray())
                    {
                        var s = it.ValueKind == JsonValueKind.String
                            ? it.GetString()
                            : (GetString(it, "description") ?? GetString(it, "content") ?? it.GetRawText());
                        if (!string.IsNullOrWhiteSpace(s)) items.Add(s!.Trim());
                    }
                    result.Homework = string.Join("; ", items);
                }
            }

            result.AdjustmentsAfterLesson = GetString(root, "adjustmentsAfterLesson") ?? string.Empty;
            return result;
        }

        private static bool TryGetProp(JsonElement obj, string name, out JsonElement value)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(name, out value))
            {
                return true;
            }
            value = default;
            return false;
        }

        private static string? GetString(JsonElement obj, string name)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(name, out var el))
            {
                if (el.ValueKind == JsonValueKind.String) return el.GetString();
                if (el.ValueKind == JsonValueKind.Number) return el.ToString();
            }
            return null;
        }

        private static int? GetInt(JsonElement obj, string name)
        {
            if (obj.ValueKind == JsonValueKind.Object && obj.TryGetProperty(name, out var el))
            {
                if (el.ValueKind == JsonValueKind.Number && el.TryGetInt32(out var iv)) return iv;
                if (el.ValueKind == JsonValueKind.String && int.TryParse(el.GetString(), out var parsed)) return parsed;
            }
            return null;
        }

        private static void ReadStringList(JsonElement obj, string name, List<string> target)
        {
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(name, out var arr) || arr.ValueKind != JsonValueKind.Array)
                return;
            foreach (var item in arr.EnumerateArray())
            {
                if (item.ValueKind == JsonValueKind.String)
                {
                    var s = item.GetString();
                    if (!string.IsNullOrWhiteSpace(s)) target.Add(s!);
                }
            }
        }

        private static void AddStringListAsCompetencies(JsonElement obj, string name, string category, List<LessonPlanCompetency> target)
        {
            if (obj.ValueKind != JsonValueKind.Object || !obj.TryGetProperty(name, out var arr) || arr.ValueKind != JsonValueKind.Array)
                return;
            foreach (var item in arr.EnumerateArray())
            {
                if (item.ValueKind == JsonValueKind.String && !string.IsNullOrWhiteSpace(item.GetString()))
                {
                    target.Add(new LessonPlanCompetency
                    {
                        Id = "OBJ-" + (target.Count + 1),
                        Category = category,
                        Description = item.GetString()!.Trim()
                    });
                }
            }
        }
    }

    public sealed class ActivitySlotAssignment
    {
        public int ActivityNumber { get; set; }
        public string Title { get; set; } = string.Empty;
        public string Phase { get; set; } = string.Empty;
        public string HeaderText { get; set; } = string.Empty;
        public string TeacherContent { get; set; } = string.Empty;
        public string StudentContent { get; set; } = string.Empty;
        public string ExpectedProductContent { get; set; } = string.Empty;
    }

    public sealed class TemplateSlotAssignment
    {
        public Dictionary<string, string> Placeholders { get; set; } = new Dictionary<string, string>(StringComparer.Ordinal);
        public string LessonTitle { get; set; } = string.Empty;
        public string Subject { get; set; } = string.Empty;
        public string Grade { get; set; } = string.Empty;
        public string Duration { get; set; } = string.Empty;
        public List<string> RequirementsLines { get; set; } = new List<string>();
        public List<string> MaterialsLines { get; set; } = new List<string>();
        public List<string> AdjustmentsLines { get; set; } = new List<string>();
        public string HomeworkText { get; set; } = string.Empty;
        public List<ActivitySlotAssignment> Activities { get; set; } = new List<ActivitySlotAssignment>();
        public int? ActivityTableIndex { get; set; }
        public int? TeacherColumn { get; set; }
        public int? StudentColumn { get; set; }
        public int? PhaseColumn { get; set; }
        public int? ExpectedProductColumn { get; set; }
    }
}
