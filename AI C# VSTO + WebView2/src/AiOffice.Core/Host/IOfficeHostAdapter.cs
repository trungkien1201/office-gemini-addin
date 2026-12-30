using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.CompilerServices;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;
using System.Threading.Tasks;

namespace AiOffice.Core.Host
{
    public interface IWordAgentContext
    {
        Task<string> GetAgentContextAsync(CancellationToken ct);
    }
    /// <summary>
    /// Stable identity of the currently active Word document or Excel workbook.
    /// </summary>
    public sealed class OfficeDocumentIdentity
    {
        public string Host { get; set; } = string.Empty;
        public string DocumentKey { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string FullName { get; set; } = string.Empty;
        public bool IsSaved { get; set; }

        public static OfficeDocumentIdentity Empty(string host) => new OfficeDocumentIdentity
        {
            Host = host ?? string.Empty,
            DocumentKey = string.Empty,
            Name = string.Empty,
            FullName = string.Empty,
            IsSaved = false
        };

        public static OfficeDocumentIdentity CreateSaved(string host, string name, string fullName)
        {
            var safeHost = host ?? string.Empty;
            var safeFullName = fullName ?? string.Empty;
            return new OfficeDocumentIdentity
            {
                Host = safeHost,
                DocumentKey = ComputePathDocumentKey(safeHost, safeFullName),
                Name = name ?? string.Empty,
                FullName = safeFullName,
                IsSaved = true
            };
        }

        public static OfficeDocumentIdentity CreateUnsaved(string host, string name, string fullName, long comIdentity)
        {
            var hostPrefix = NormalizeHostPrefix(host);
            return new OfficeDocumentIdentity
            {
                Host = host ?? string.Empty,
                DocumentKey = $"{hostPrefix}:unsaved:{comIdentity:X}",
                Name = name ?? string.Empty,
                FullName = fullName ?? string.Empty,
                IsSaved = false
            };
        }

        public static string ComputePathDocumentKey(string host, string fullName)
        {
            var normalized = NormalizeFullName(fullName);
            if (string.IsNullOrEmpty(normalized))
            {
                return string.Empty;
            }

            using var sha = SHA256.Create();
            var hashBytes = sha.ComputeHash(Encoding.UTF8.GetBytes(normalized));
            var sb = new StringBuilder(24);
            for (var i = 0; i < 12; i++)
            {
                sb.Append(hashBytes[i].ToString("x2"));
            }

            return $"{NormalizeHostPrefix(host)}:path:{sb}";
        }

        public static string NormalizeFullName(string? fullName)
        {
            var trimmed = (fullName ?? string.Empty).Trim();
            if (trimmed.Length == 0)
            {
                return string.Empty;
            }

            if (Uri.TryCreate(trimmed, UriKind.Absolute, out var uri))
            {
                if (uri.IsFile)
                {
                    trimmed = uri.LocalPath;
                }
                else if (string.Equals(uri.Scheme, Uri.UriSchemeHttp, StringComparison.OrdinalIgnoreCase) ||
                         string.Equals(uri.Scheme, Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
                {
                    return uri.AbsoluteUri.Trim().ToLowerInvariant();
                }
            }

            try
            {
                return Path.GetFullPath(trimmed)
                    .TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar)
                    .ToLowerInvariant();
            }
            catch
            {
                return trimmed.ToLowerInvariant();
            }
        }

        private static string NormalizeHostPrefix(string? host)
        {
            return string.IsNullOrWhiteSpace(host) ? "office" : host!.Trim().ToLowerInvariant();
        }

        public static OfficeDocumentIdentity FromComDocument(
            string host,
            object? docObj,
            Func<string?> getPath,
            Func<string?> getName,
            Func<string?> getFullName)
        {
            if (docObj == null)
            {
                return Empty(host);
            }

            var path = SafeReadString(getPath);
            var name = SafeReadString(getName);
            var fullName = SafeReadString(getFullName);

            if (!string.IsNullOrWhiteSpace(path))
            {
                var effectiveFullName = !string.IsNullOrWhiteSpace(fullName)
                    ? fullName
                    : CombinePathSafe(path, name);
                return CreateSaved(host, name, effectiveFullName);
            }

            var comId = TryGetComIdentity(docObj);
            return CreateUnsaved(host, name, fullName, comId);
        }

        private static string SafeReadString(Func<string?> getter)
        {
            try
            {
                return getter() ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private static string CombinePathSafe(string path, string name)
        {
            if (path.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith("https://", StringComparison.OrdinalIgnoreCase))
            {
                return string.IsNullOrEmpty(name) ? path : $"{path.TrimEnd('/')}/{name.TrimStart('/')}";
            }

            try
            {
                return Path.Combine(path, name);
            }
            catch
            {
                return $"{path}\\{name}";
            }
        }

        private static long TryGetComIdentity(object comObj)
        {
            if (Marshal.IsComObject(comObj))
            {
                var pUnk = IntPtr.Zero;
                try
                {
                    pUnk = Marshal.GetIUnknownForObject(comObj);
                    if (pUnk != IntPtr.Zero)
                    {
                        return pUnk.ToInt64();
                    }
                }
                catch
                {
                    // Fallback below
                }
                finally
                {
                    if (pUnk != IntPtr.Zero)
                    {
                        Marshal.Release(pUnk);
                    }
                }
            }

            return RuntimeHelpers.GetHashCode(comObj);
        }
    }

    /// <summary>
    /// Host capabilities shared across Word and Excel VSTO add-ins.
    /// </summary>
    public interface IOfficeHostContext
    {
        string HostName { get; }
        Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default);
        Task<string> GetSelectedTextAsync(CancellationToken ct = default);
        Task<string> GetFullDocumentTextAsync(CancellationToken ct = default);
        Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default);
        Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default);
        Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default);
        Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default);
    }

    /// <summary>
    /// Word COM execution contract abstracted for unit testability and VSTO execution.
    /// </summary>
    public interface IWordHostAdapter
    {
        Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default);
        Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default);
        Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default);
        Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default);
        Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default);
        Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default);
        Task<HostActionResult> ReplaceExactMatchAsync(string findText, string replaceText, int occurrenceIndex = 0, CancellationToken ct = default);
        Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default);
        Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default);
        Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default);
        Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default);
        Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default);
        Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default);
        Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default);
        Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertImageAsync(string base64Image, string? altTextTitle = null, CancellationToken ct = default);
        Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default);
        Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default);
        Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertTableAsync(List<string> headers, List<List<string>> rows, string? title = null, CancellationToken ct = default);
        Task<HostActionResult> InsertProcessDiagramAsync(string? title, List<ProcessDiagramStep> steps, CancellationToken ct = default);
        Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default);
        Task<WordLayoutAuditResult> AuditWordLayoutAsync(string fontName = "Times New Roman", CancellationToken ct = default);
        Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string fontName = "Times New Roman", CancellationToken ct = default);
        Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? originalText, string fontName = "Times New Roman", CancellationToken ct = default);
        Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetPageOrRange = null, CancellationToken ct = default);
        Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default);
    }

    /// <summary>
    /// Excel COM execution contract abstracted for unit testability and VSTO execution.
    /// </summary>
    public sealed class OpenExcelWorkbook
    {
        public string Id { get; set; } = string.Empty;
        public string Name { get; set; } = string.Empty;
        public string? Folder { get; set; }
        public bool IsActive { get; set; }
    }

    public interface IOpenExcelWorkbookHost
    {
        Task<IReadOnlyList<OpenExcelWorkbook>> ListOpenWorkbooksAsync(CancellationToken ct);
        Task<HostActionResult> ReadOpenWorkbookAsync(string id, ExcelInspectRequest request, CancellationToken ct);
    }

    public interface IExcelHostAdapter
    {
        Task<Excel.WorkbookScanResult> ScanWorkbookAsync(int sampleRows = 5, CancellationToken ct = default);
        Task<HostActionResult> InspectRangeAsync(string? targetAddress, string? sheetName, CancellationToken ct = default);
        Task<HostActionResult> InspectRangeWithOptionsAsync(ExcelInspectRequest request, CancellationToken ct = default);
        Task<HostActionResult> UpdateRangeAsync(List<List<string>> values, string? expectedFingerprint, bool preserveFormulas, string? targetAddress, string? sheetName, CancellationToken ct = default);
        Task<HostActionResult> PreflightFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default);
        Task<HostActionResult> ApplyFormulaBatchAsync(List<ExcelFormulaAction> actions, CancellationToken ct = default);
        Task<HostActionResult> RestoreSnapshotAsync(string snapshotJson, CancellationToken ct = default);
        Task<HostActionResult> StandardFormatExcelAsync(ExcelFormatOptions options, CancellationToken ct = default);
        Task<HostActionResult> CreateTableAsync(List<string> headers, List<List<object?>> rows, string? tableName, string? sheetName, CancellationToken ct = default);
        Task<HostActionResult> ManageWorksheetAsync(string actionType, string? sheetName, string? newSheetName, CancellationToken ct = default);
        Task<HostActionResult> ExecuteExcelStructureAsync(ExcelStructureRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertExcelChartAsync(ExcelChartRequest request, CancellationToken ct = default);
        Task<HostActionResult> InsertExcelPivotAsync(ExcelPivotRequest request, CancellationToken ct = default);
        Task<HostActionResult> ManageExcelShapesAsync(ExcelManageShapesRequest request, CancellationToken ct = default);
        Task<HostActionResult> ExecuteExcelReviewOrExportAsync(ExcelReviewExportRequest request, CancellationToken ct = default);
        Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetAddress = null, string? sheetName = null, CancellationToken ct = default);
    }

    /// <summary>
    /// Shared VBA project inspection, editing, and backup/restore contract for Excel &amp; Word VSTO hosts.
    /// </summary>
    public interface IVbaHostAdapter
    {
        Task<VbaProjectScanResult> ListVbaModulesAsync(bool includeCode = false, CancellationToken ct = default);
        Task<VbaModuleReadResult> ReadVbaModuleAsync(string moduleName, int? startLine = null, int? endLine = null, CancellationToken ct = default);
        Task<HostActionResult> WriteVbaModuleAsync(VbaWriteRequest request, CancellationToken ct = default);
        Task<HostActionResult> RestoreVbaSnapshotAsync(VbaBackupSnapshot snapshot, CancellationToken ct = default);
    }

    public sealed class VbaModuleInfo
    {
        public string Name { get; set; } = string.Empty;
        public string ComponentType { get; set; } = string.Empty;
        public int LineCount { get; set; }
        public List<string> Procedures { get; set; } = new List<string>();
        public string? Code { get; set; }
    }

    public sealed class VbaProjectScanResult
    {
        public bool Success { get; set; }
        public string Host { get; set; } = string.Empty;
        public string ProjectName { get; set; } = string.Empty;
        public bool IsLocked { get; set; }
        public bool TrustAccessRequired { get; set; }
        public List<VbaModuleInfo> Modules { get; set; } = new List<VbaModuleInfo>();
        public string? Error { get; set; }
        public string? ErrorType { get; set; }
        public string? Recommendation { get; set; }
    }

    public sealed class VbaModuleReadResult
    {
        public bool Success { get; set; }
        public string Host { get; set; } = string.Empty;
        public string ModuleName { get; set; } = string.Empty;
        public string ComponentType { get; set; } = string.Empty;
        public int LineCount { get; set; }
        public int StartLine { get; set; } = 1;
        public int EndLine { get; set; }
        public string Code { get; set; } = string.Empty;
        public List<string> Procedures { get; set; } = new List<string>();
        public bool IsLocked { get; set; }
        public bool TrustAccessRequired { get; set; }
        public string? Error { get; set; }
        public string? ErrorType { get; set; }
        public string? Recommendation { get; set; }
    }

    public sealed class VbaWriteRequest
    {
        public string ModuleName { get; set; } = string.Empty;
        public string Mode { get; set; } = "replace";
        public string Code { get; set; } = string.Empty;
        public int? StartLine { get; set; }
        public int? LineCount { get; set; }
        public bool CreateIfMissing { get; set; }
    }

    public sealed class VbaBackupSnapshot
    {
        [JsonIgnore] public string? ExpectedDocumentKey { get; set; }
        public string ModuleName { get; set; } = string.Empty;
        public string ComponentType { get; set; } = "StandardModule";
        public string PreviousCode { get; set; } = string.Empty;
        public bool ExistedBefore { get; set; }
        public int NewLineCount { get; set; }
        public string TimestampUtc { get; set; } = string.Empty;
    }

    public sealed class AppliedWriteCheck
    {
        // Null means the write applied but the read-back could not be completed.
        public bool? Verified { get; set; }
        public string Summary { get; set; } = string.Empty;
        public string? Undo { get; set; }
    }

    public class HostActionResult
    {
        [JsonIgnore] public List<AiOffice.Core.Gateway.AiFileAttachment>? TransientPreviews { get; set; }
        public string? WordUndoId { get; set; }
        public bool Success { get; set; }
        public string? Host { get; set; }
        public string? Action { get; set; }
        public string? Message { get; set; }
        public string? Error { get; set; }
        public string? ErrorType { get; set; }
        public string? ErrorSummary { get; set; }
        public string? Recommendation { get; set; }
        public bool SelfCorrectionNeeded { get; set; }
        public bool Cancelled { get; set; }
        public bool RequiresConfirmation { get; set; }
        public List<string>? Warnings { get; set; }
        public object? Details { get; set; }
        public bool SupportsWordNativeUndo { get; set; }
        public AppliedWriteCheck? WriteCheck { get; set; }
        public bool PartialWrite { get; set; }
        [JsonIgnore] public string? ContinuationFingerprint { get; set; }
        public WordLayoutAuditSummary? Audit { get; set; }

        [JsonIgnore]
        public string? TransientImageBase64 { get; set; }

        [JsonIgnore]
        public string? TransientImageMimeType { get; set; }
    }

    public sealed class VisualPreviewResult
    {
        public bool Success { get; set; }
        public string Host { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
        public string? Error { get; set; }
        public string MimeType { get; set; } = "image/png";
        public string? Base64Image { get; set; }
        public int WidthPx { get; set; }
        public int HeightPx { get; set; }
        public int? PageNumber { get; set; }
        public string? ScopeDescription { get; set; }
    }

    public sealed class WordHeadingInfo
    {
        public int ParagraphIndex { get; set; }
        public int Level { get; set; }
        public string StyleName { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordTableSummary
    {
        public int TableIndex { get; set; }
        public int RowCount { get; set; }
        public int ColCount { get; set; }
        public List<string> HeaderPreview { get; set; } = new List<string>();
    }

    public sealed class WordParagraphInfo
    {
        public int Index { get; set; }
        public string Style { get; set; } = string.Empty;
        public string Alignment { get; set; } = string.Empty;
        public bool IsInTable { get; set; }
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordTableData
    {
        public int TableIndex { get; set; }
        public int RowCount { get; set; }
        public int ColCount { get; set; }
        public List<List<string>> Rows { get; set; } = new List<List<string>>();
        public List<WordTableCellData> Cells { get; set; } = new List<WordTableCellData>();
        public string? GridWarning { get; set; }
    }

    public sealed class WordTableCellData
    {
        public int Row { get; set; }
        public int StartColumn { get; set; }
        public int ColumnSpan { get; set; }
        public string? VerticalMerge { get; set; }
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordHeaderFooterInfo
    {
        public int SectionIndex { get; set; }
        public string Kind { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordWorkspaceScanResult
    {
        public bool Success { get; set; }
        public int ParagraphCount { get; set; }
        public int TableCount { get; set; }
        public int SectionCount { get; set; }
        public int CommentCount { get; set; }
        public int RevisionCount { get; set; }
        public int ShapeCount { get; set; }
        public int InlineShapeCount { get; set; }
        public bool TrackRevisions { get; set; }
        public string PageSetupSummary { get; set; } = string.Empty;
        public string HeaderSummary { get; set; } = string.Empty;
        public string FooterSummary { get; set; } = string.Empty;
        public string Summary { get; set; } = string.Empty;
        public string SampleText { get; set; } = string.Empty;
        public List<WordHeadingInfo> Headings { get; set; } = new List<WordHeadingInfo>();
        public List<WordTableSummary> Tables { get; set; } = new List<WordTableSummary>();
    }

    public sealed class WordInspectRequest
    {
        public int StartParagraph { get; set; } = 1;
        public int ParagraphCount { get; set; } = 50;
        public int? TableIndex { get; set; }
        public bool IncludeTables { get; set; }
        public bool IncludeHeadersFooters { get; set; }
        public bool IncludeShapes { get; set; }
    }

    public sealed class WordShapeItemInfo
    {
        public int Index { get; set; }
        public string Name { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;
        public bool IsConnector { get; set; }
        public double LeftCm { get; set; }
        public double TopCm { get; set; }
        public double WidthCm { get; set; }
        public double HeightCm { get; set; }
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordShapeInfo
    {
        public int Index { get; set; }
        public string Name { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;
        public bool IsGroup { get; set; }
        public bool IsConnector { get; set; }
        public bool HasText { get; set; }
        public string Text { get; set; } = string.Empty;
        public double LeftCm { get; set; }
        public double TopCm { get; set; }
        public double WidthCm { get; set; }
        public double HeightCm { get; set; }
        public int PageNumber { get; set; }
        public int GroupItemsCount { get; set; }
        public string? BeginConnectedShape { get; set; }
        public string? EndConnectedShape { get; set; }
        public int? BeginConnectionSite { get; set; }
        public int? EndConnectionSite { get; set; }
        public List<WordShapeItemInfo> GroupItems { get; set; } = new List<WordShapeItemInfo>();
    }

    public sealed class WordSmartArtNodeInfo
    {
        public int Index { get; set; }
        public int Level { get; set; }
        public string Text { get; set; } = string.Empty;
    }

    public sealed class WordInlineShapeInfo
    {
        public int Index { get; set; }
        public string Type { get; set; } = string.Empty;
        public bool HasSmartArt { get; set; }
        public bool HasChart { get; set; }
        public string Title { get; set; } = string.Empty;
        public List<WordSmartArtNodeInfo> Nodes { get; set; } = new List<WordSmartArtNodeInfo>();
    }

    public sealed class WordShapeUpdateItem
    {
        public int? ShapeIndex { get; set; }
        public string? ShapeName { get; set; }
        public string? Text { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public string? FillHex { get; set; }
        public string? LineHex { get; set; }
        public string? FontColorHex { get; set; }
        public double? FontSize { get; set; }
    }

    public sealed class WordManageShapesRequest
    {
        public string Action { get; set; } = "list";
        public int? ShapeIndex { get; set; }
        public string? ShapeName { get; set; }
        public List<int>? ShapeIndices { get; set; }
        public string? Text { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public double? DeltaXCm { get; set; }
        public double? DeltaYCm { get; set; }
        public int? TargetPage { get; set; }
        public int? AnchorParagraphIndex { get; set; }
        public string? FillHex { get; set; }
        public string? LineHex { get; set; }
        public string? FontColorHex { get; set; }
        public double? FontSize { get; set; }
        public int? BeginShapeIndex { get; set; }
        public string? BeginShapeName { get; set; }
        public int? EndShapeIndex { get; set; }
        public string? EndShapeName { get; set; }
        public int? BeginSite { get; set; }
        public int? EndSite { get; set; }
        public int? InlineShapeIndex { get; set; }
        public int? NodeIndex { get; set; }
        public string? NodeText { get; set; }
        public string? Position { get; set; }
        public List<WordShapeUpdateItem>? Updates { get; set; }
    }

    public sealed class WordMailMergeRequest
    {
        public string? TemplatePath { get; set; }
        public string? DataFilePath { get; set; }
        public List<Dictionary<string, string>>? Records { get; set; }
        public string OutputMode { get; set; } = "combinedDocx";
        public string? OutputPath { get; set; }
        public string? OutputDirectory { get; set; }
        public string? FileNamePattern { get; set; }
        public string SeparatorType { get; set; } = "sectionBreak";
        public bool OverwriteExisting { get; set; }
    }

    public sealed class WordInspectResult
    {
        public bool Success { get; set; }
        public string SelectionText { get; set; } = string.Empty;
        public bool HasSelection { get; set; }
        public int ParagraphCount { get; set; }
        public int StartParagraph { get; set; } = 1;
        public int ReturnedParagraphCount { get; set; }
        public bool HasMore { get; set; }
        public int TableCount { get; set; }
        public int ShapeCount { get; set; }
        public int InlineShapeCount { get; set; }
        public int DocumentLength { get; set; }
        public string BodyText { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
        public List<WordParagraphInfo> Paragraphs { get; set; } = new List<WordParagraphInfo>();
        public List<WordTableData> Tables { get; set; } = new List<WordTableData>();
        public List<WordHeaderFooterInfo> HeadersFooters { get; set; } = new List<WordHeaderFooterInfo>();
        public List<WordShapeInfo> Shapes { get; set; } = new List<WordShapeInfo>();
        public List<WordInlineShapeInfo> InlineShapes { get; set; } = new List<WordInlineShapeInfo>();
    }

    public sealed class WordParagraphEditRequest
    {
        [JsonIgnore] public int? SelectedStart { get; set; }
        [JsonIgnore] public int? SelectedEnd { get; set; }
        public string Action { get; set; } = "read";
        public int ParagraphIndex { get; set; } = 1;
        public int? EndParagraphIndex { get; set; }
        public string? Text { get; set; }
        public string? StyleName { get; set; }
        public string? Align { get; set; }
    }

    public sealed class WordTableEditRequest
    {
        [JsonIgnore] public bool PreviewOnly { get; set; }
        [JsonIgnore] public string? ExpectedDocumentKey { get; set; }
        [JsonIgnore] public string? ExpectedFingerprint { get; set; }
        [JsonIgnore] public string? ExpectedTargetKey { get; set; }
        [JsonIgnore] public string? ExpectedCheckpointFingerprint { get; set; }
        public string Action { get; set; } = "read";
        public int TableIndex { get; set; } = 1;
        public int? Row { get; set; }
        public int? Column { get; set; }
        public string? ColumnText { get; set; }
        public int? EndRow { get; set; }
        public int? EndColumn { get; set; }
        public string? SortUnit { get; set; }
        public string? SortDirection { get; set; }
        public string? SortKeyType { get; set; }
        public List<int>? SortColumns { get; set; }
        public List<int>? SortOrder { get; set; }
        public int? SplitRows { get; set; }
        public int? SplitColumns { get; set; }
        public string? Text { get; set; }
        public List<string>? RowValues { get; set; }
        public double? ColumnWidthCm { get; set; }
        public string? Align { get; set; }
        public bool? Borders { get; set; }
        public string? ShadingHex { get; set; }
        public bool? Bold { get; set; }
        public bool? HeaderRow { get; set; }
    }

    public sealed class WordBorderRequest
    {
        public string Target { get; set; } = "";
        public string Operation { get; set; } = "";
        public List<string>? Edges { get; set; }
        public string? Scope { get; set; }
        public int? TableIndex { get; set; }
        public int? Row { get; set; }
        public int? Column { get; set; }
        public int? ShapeIndex { get; set; }
        public string? Style { get; set; }
        public string? DashStyle { get; set; }
        public string? Color { get; set; }
        public double? WidthPt { get; set; }
        public int? DistanceTopPt { get; set; }
        public int? DistanceBottomPt { get; set; }
        public int? DistanceLeftPt { get; set; }
        public int? DistanceRightPt { get; set; }
        public string? DistanceFrom { get; set; }
        public string? Art { get; set; }
    }

    public sealed class WordLayoutActionRequest
    {
        public WordBorderRequest? Border { get; set; }
        [JsonIgnore]
        public Agent.AgentSelection? BorderSelection { get; set; }
        public string Action { get; set; } = "pageSetup";
        public int? SectionIndex { get; set; }
        public string? PaperSize { get; set; }
        public string? Orientation { get; set; }
        public double? MarginTopCm { get; set; }
        public double? MarginBottomCm { get; set; }
        public double? MarginLeftCm { get; set; }
        public double? MarginRightCm { get; set; }
        public string? Target { get; set; }
        public string? Text { get; set; }
        public string? Align { get; set; }
        public bool? AddPageNumber { get; set; }
        public bool? DifferentFirstPage { get; set; }
        public string? BreakType { get; set; }
        public int? ParagraphIndex { get; set; }
        public int? EndParagraphIndex { get; set; }
        public string? StyleName { get; set; }
        public string? ListType { get; set; }
        public string? DisplayText { get; set; }
        public string? Url { get; set; }
        public string? BookmarkName { get; set; }
        public string? ActionMode { get; set; }
        public int? MaxHeadingLevel { get; set; }
    }

    public sealed class WordReviewActionRequest
    {
        public string Action { get; set; } = "listComments";
        public int? ParagraphIndex { get; set; }
        public string? Text { get; set; }
        public string? Author { get; set; }
        public int? CommentIndex { get; set; }
        public bool? Enabled { get; set; }
        public string? Decision { get; set; }
        public int? RevisionIndex { get; set; }
        public string? OutputPath { get; set; }
        public bool OverwriteExisting { get; set; }
    }

    public sealed class WordFormatOptions
    {
        public string FontName { get; set; } = "Times New Roman";
        public double? FontSize { get; set; }
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public string? Align { get; set; }
        public string? FontColor { get; set; }
        public string Scope { get; set; } = "document";
        public double? LineSpacing { get; set; }
        public bool CleanSpaces { get; set; }
    }

    public sealed class ProcessDiagramStep
    {
        public string? Step { get; set; }
        public string? Title { get; set; }
        public string? Actor { get; set; }
        public string? Action { get; set; }
        public string? Outcome { get; set; }
    }

    public sealed class WordLayoutIssue
    {
        public string Type { get; set; } = string.Empty;
        public string? Severity { get; set; }
        public int? Index { get; set; }
        public string? Text { get; set; }
        public string Message { get; set; } = string.Empty;
    }

    public sealed class WordLayoutAuditSummary
    {
        public bool Clean { get; set; }
        public List<WordLayoutIssue> FixedIssues { get; set; } = new List<WordLayoutIssue>();
        public List<WordLayoutIssue> Issues { get; set; } = new List<WordLayoutIssue>();
    }

    public sealed class WordLayoutAuditResult
    {
        public bool IsClean { get; set; }
        public string ActualText { get; set; } = string.Empty;
        public List<WordLayoutIssue> Issues { get; set; } = new List<WordLayoutIssue>();
        public List<WordLayoutIssue> FixedIssues { get; set; } = new List<WordLayoutIssue>();
        public Dictionary<string, object>? Stats { get; set; }
    }

    public sealed class WordInspectAuditResult
    {
        public bool IsClean { get; set; }
        public string CurrentText { get; set; } = string.Empty;
        public List<WordLayoutIssue> Issues { get; set; } = new List<WordLayoutIssue>();
        public List<WordLayoutIssue> MechanicalIssues { get; set; } = new List<WordLayoutIssue>();
        public Dictionary<string, object>? Stats { get; set; }
    }

    public sealed class WordInsertDocxSectionRequest
    {
        public string? Base64Docx { get; set; }
        public string? FilePath { get; set; }
        public string InsertLocation { get; set; } = "End";
        public string DividerType { get; set; } = "none";
        public bool AddPageBreak { get; set; }
        public string? DayHeader { get; set; }
        public bool InsertSignatureOnly { get; set; }
        public string FontName { get; set; } = "Times New Roman";
        public float FontSize { get; set; } = 14f;
    }

    public sealed class WordInsertImageRequest
    {
        public string? Base64Image { get; set; }
        public string? ImagePath { get; set; }
        public string? AltTextTitle { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public bool LockAspectRatio { get; set; } = true;
        public string? Align { get; set; }
        public string WrapType { get; set; } = "inline";
        public int? ParagraphIndex { get; set; }
    }

    public sealed class WordChartSeries
    {
        public string Name { get; set; } = "Chuỗi 1";
        public List<double> Values { get; set; } = new List<double>();
    }

    public sealed class WordChartRequest
    {
        public string ChartType { get; set; } = "column";
        public string? Title { get; set; }
        public List<string> Categories { get; set; } = new List<string>();
        public List<WordChartSeries> Series { get; set; } = new List<WordChartSeries>();
        public bool ShowLegend { get; set; } = true;
        public bool ShowDataLabels { get; set; }
        public string? CategoryAxisTitle { get; set; }
        public string? ValueAxisTitle { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public int? ParagraphIndex { get; set; }
    }

    public sealed class WordSmartArtNode
    {
        public string Id { get; set; } = string.Empty;
        public string Label { get; set; } = string.Empty;
        public string? ParentId { get; set; }
        public List<WordSmartArtNode>? Children { get; set; }
    }

    public sealed class WordSmartArtRequest
    {
        public string Layout { get; set; } = "hierarchy";
        public string? Title { get; set; }
        public List<WordSmartArtNode> Nodes { get; set; } = new List<WordSmartArtNode>();
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public int? ParagraphIndex { get; set; }
    }

    public sealed class WordShapeRequest
    {
        public string ShapeType { get; set; } = "rectangle";
        public string? Text { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public double? EndLeftCm { get; set; }
        public double? EndTopCm { get; set; }
        public string? FillHex { get; set; }
        public string? LineHex { get; set; }
        public string? FontColorHex { get; set; }
        public double? FontSize { get; set; }
        public string? Align { get; set; }
        public string WrapType { get; set; } = "inFront";
        public int? ParagraphIndex { get; set; }
    }

    public sealed class WordInsertUtilityRequest
    {
        public string Action { get; set; } = "blankPage";
        public int? ParagraphIndex { get; set; }
        public int? EndParagraphIndex { get; set; }
        public string? Text { get; set; }
        public string? Title { get; set; }
        public string? Subtitle { get; set; }
        public string? Author { get; set; }
        public string? Organization { get; set; }
        public string? Year { get; set; }
        public string? RoleTitle { get; set; }
        public string? SignerName { get; set; }
        public string? Separator { get; set; }
        public string? ReferenceType { get; set; }
        public string? ReferenceKind { get; set; }
        public int? ReferenceItem { get; set; }
        public string? BookmarkName { get; set; }
        public int? SymbolCode { get; set; }
        public string? FontName { get; set; }
        public string? FilePath { get; set; }
    }

    public sealed class ExcelFormatOptions
    {
        [System.Text.Json.Serialization.JsonIgnore]
        public bool ConditionalOnly { get; set; }
        public string FontName { get; set; } = "Times New Roman";
        public double FontSize { get; set; } = 11;
        public bool? Bold { get; set; }
        public bool? Italic { get; set; }
        public string? FontColor { get; set; }
        public string? FillColor { get; set; }
        public string? TargetAddress { get; set; }
        public string? Align { get; set; }
        public bool CleanSpaces { get; set; }
        public string? SheetName { get; set; }
        public string? NumberFormat { get; set; }
        public string? HorizontalAlign { get; set; }
        public string? VerticalAlign { get; set; }
        public bool? WrapText { get; set; }
        public double? ColumnWidth { get; set; }
        public double? RowHeight { get; set; }
        public string? BorderStyle { get; set; }
        public bool? Merge { get; set; }
        public bool? Unmerge { get; set; }
        public string? ConditionalFormatType { get; set; }
        public string? ConditionalFormula1 { get; set; }
        public string? ConditionalFormula2 { get; set; }
        public string? ConditionalFillColor { get; set; }
        public string? ConditionalFontColor { get; set; }
    }

    public sealed class ExcelInspectRequest
    {
        public string? SheetName { get; set; }
        public string? TargetAddress { get; set; }
        public int StartRow { get; set; } = 1;
        public int RowCount { get; set; } = 100;
        public int StartCol { get; set; } = 1;
        public int ColCount { get; set; } = 40;
        public bool IncludeMetadata { get; set; } = false;
        public bool CompactFormulas { get; set; } = true;
    }

    public sealed class ExcelShapeInfo
    {
        public int Index { get; set; }
        public string Name { get; set; } = string.Empty;
        public string ShapeType { get; set; } = string.Empty;
        public bool IsChart { get; set; }
        public bool HasText { get; set; }
        public string Text { get; set; } = string.Empty;
        public double LeftCm { get; set; }
        public double TopCm { get; set; }
        public double WidthCm { get; set; }
        public double HeightCm { get; set; }
    }

    public sealed class ExcelCommentInfo
    {
        public string SheetName { get; set; } = string.Empty;
        public string CellAddress { get; set; } = string.Empty;
        public string Author { get; set; } = string.Empty;
        public string Text { get; set; } = string.Empty;
    }

    public sealed class ExcelSortKey
    {
        public string Column { get; set; } = string.Empty;
        public bool Descending { get; set; }
    }

    public sealed class ExcelStructureRequest
    {
        [JsonIgnore] public bool PreviewOnly { get; set; }
        [JsonIgnore] public string? ExpectedDocumentKey { get; set; }
        [JsonIgnore] public string? ExpectedFingerprint { get; set; }
        [JsonIgnore] public string? ExpectedTargetKey { get; set; }
        public string Action { get; set; } = string.Empty;
        public string? SheetName { get; set; }
        public string? NewSheetName { get; set; }
        public string? TargetAddress { get; set; }
        public int? StartIndex { get; set; }
        public int? Count { get; set; }
        public string? Visibility { get; set; }
        public bool? Enable { get; set; }
        public int? FreezeRow { get; set; }
        public int? FreezeCol { get; set; }
        public bool? HasHeaders { get; set; }
        public List<ExcelSortKey>? SortKeys { get; set; }
        public List<string>? DuplicateColumns { get; set; }
        public string? FindText { get; set; }
        public string? ReplaceText { get; set; }
        public bool? MatchCase { get; set; }
        public bool? MatchEntireCell { get; set; }
        public string? Encoding { get; set; }
        public string? TargetDateFormat { get; set; }
        public string? Delimiter { get; set; }
        public List<string>? SourceSheets { get; set; }
        public List<string>? SourceFiles { get; set; }
        public string? DestinationSheet { get; set; }
        public string? DestinationCell { get; set; }
        public bool IncludeSourceColumn { get; set; }
    }

    public sealed class ExcelChartSeries
    {
        public string Name { get; set; } = string.Empty;
        public string ValuesRange { get; set; } = string.Empty;
        public string? CategoriesRange { get; set; }
    }

    public sealed class ExcelChartRequest
    {
        public string ChartType { get; set; } = "column";
        public string? SheetName { get; set; }
        public string? SourceRange { get; set; }
        public string? TargetCell { get; set; }
        public string? Title { get; set; }
        public string? CategoryAxisTitle { get; set; }
        public string? ValueAxisTitle { get; set; }
        public bool ShowLegend { get; set; } = true;
        public bool ShowDataLabels { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double WidthCm { get; set; } = 14.0;
        public double HeightCm { get; set; } = 8.5;
        public List<ExcelChartSeries>? Series { get; set; }
    }

    public sealed class ExcelPivotDataField
    {
        public string FieldName { get; set; } = string.Empty;
        public string Function { get; set; } = "sum";
        public string? Caption { get; set; }
        public string? NumberFormat { get; set; }
    }

    public sealed class ExcelPivotRequest
    {
        public string? SourceSheetName { get; set; }
        public string? SourceRange { get; set; }
        public string? TableName { get; set; }
        public string? DestinationSheetName { get; set; }
        public string DestinationCell { get; set; } = "A3";
        public string? PivotTableName { get; set; }
        public List<string> RowFields { get; set; } = new List<string>();
        public List<string> ColumnFields { get; set; } = new List<string>();
        public List<string> FilterFields { get; set; } = new List<string>();
        public List<ExcelPivotDataField> DataFields { get; set; } = new List<ExcelPivotDataField>();
    }

    public sealed class ExcelShapeUpdateItem
    {
        public int? ShapeIndex { get; set; }
        public string? ShapeName { get; set; }
        public string? Text { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public string? FillHex { get; set; }
        public string? LineHex { get; set; }
        public string? FontColorHex { get; set; }
        public double? FontSize { get; set; }
    }

    public sealed class ExcelManageShapesRequest
    {
        public string Action { get; set; } = "list";
        public string? SheetName { get; set; }
        public string? ShapeType { get; set; }
        public int? ShapeIndex { get; set; }
        public string? ShapeName { get; set; }
        public List<int>? ShapeIndices { get; set; }
        public string? Text { get; set; }
        public string? TargetCell { get; set; }
        public double? LeftCm { get; set; }
        public double? TopCm { get; set; }
        public double? WidthCm { get; set; }
        public double? HeightCm { get; set; }
        public double? EndLeftCm { get; set; }
        public double? EndTopCm { get; set; }
        public string? FillHex { get; set; }
        public string? LineHex { get; set; }
        public string? FontColorHex { get; set; }
        public double? FontSize { get; set; }
        public string? Base64Image { get; set; }
        public string? ImagePath { get; set; }
        public bool LockAspectRatio { get; set; } = true;
        public List<ExcelShapeUpdateItem>? Updates { get; set; }
    }

    public sealed class ExcelReviewExportRequest
    {
        public string Action { get; set; } = "listComments";
        public string? SheetName { get; set; }
        public string? CellAddress { get; set; }
        public string? Text { get; set; }
        public string? PaperSize { get; set; }
        public string? Orientation { get; set; }
        public double? MarginTopCm { get; set; }
        public double? MarginBottomCm { get; set; }
        public double? MarginLeftCm { get; set; }
        public double? MarginRightCm { get; set; }
        public int? FitToPagesWide { get; set; }
        public int? FitToPagesTall { get; set; }
        public string? PrintTitleRows { get; set; }
        public string? HeaderText { get; set; }
        public string? FooterText { get; set; }
        public bool? PrintGridlines { get; set; }
        public string? OutputPath { get; set; }
        public bool ExportAllSheets { get; set; }
    }

    public sealed class ExcelFormulaAction
    {
        [JsonIgnore] public bool PreviewOnly { get; set; }
        [JsonIgnore] public string? ExpectedDocumentKey { get; set; }
        [JsonIgnore] public string? ExpectedFingerprint { get; set; }
        public string Type { get; set; } = "writeFormulaPlan";
        public string? SheetName { get; set; }
        public string? TargetAddress { get; set; }
        public string? FormulasR1C1 { get; set; }
        public string? OverwriteMode { get; set; } = "all";
        public string? Header { get; set; }
        public string? InsertAfterColumn { get; set; }
        public int? InsertIndex { get; set; }
        public string? ValidationType { get; set; } = "list";
        public string? Source { get; set; }
    }
}
