#nullable enable
using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Bridge;
using AiOffice.Core.Excel;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using AiOffice.VstoCommon;
using Office = Microsoft.Office.Core;
using Word = Microsoft.Office.Interop.Word;

namespace AiOffice.WordAddin
{
    /// <summary>
    /// Native Word COM Interop executor implementing document read/write, ND30/2020 styling,
    /// OpenXML .docx re-assembly, and mechanical layout auditing on the STA thread.
    /// </summary>
    public sealed partial class WordComExecutor : IOfficeHostContext, IWordHostAdapter, IVbaHostAdapter, IAgentSelectionHost, IWordImageFillHost, IScopedWordWriteHost, IFormattedWordHost, IWordAgentContext
    {
        private readonly Word.Application _app;
        private readonly StaThreadInvoker _sta;

        public WordComExecutor(Word.Application app, StaThreadInvoker sta)
        {
            _app = app ?? throw new ArgumentNullException(nameof(app));
            _sta = sta ?? throw new ArgumentNullException(nameof(sta));
        }

        public string HostName => "Word";

        public Task<OfficeDocumentIdentity> GetDocumentIdentityAsync(CancellationToken ct = default) =>
            GetDocumentIdentityForWindowAsync(null, ct);

        public Task<OfficeDocumentIdentity> GetDocumentIdentityForWindowAsync(object? targetWindow, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            Word.Document? doc = null;
            try
            {
                if (targetWindow is Word.Window w)
                {
                    doc = w.Document;
                }
                else
                {
                    if (_app.Documents.Count == 0)
                    {
                        return OfficeDocumentIdentity.Empty(HostName);
                    }
                    doc = _app.ActiveDocument;
                }
            }
            catch
            {
                return OfficeDocumentIdentity.Empty(HostName);
            }

            if (doc == null)
            {
                return OfficeDocumentIdentity.Empty(HostName);
            }

            // Do NOT write to doc.Variables when inspecting an unsaved document,
            // otherwise Word marks the blank document dirty and prompts to save on close.
            return OfficeDocumentIdentity.FromComDocument(
                HostName,
                doc,
                () => doc.Path,
                () => doc.Name,
                () => doc.FullName);
        }, ct);

        private static string AgentDocumentKey(Word.Document doc) =>
            OfficeDocumentIdentity.ComputePathDocumentKey("Word", doc.FullName) + ":" + AgentSelection.ComKey(doc);

        public Task<string> GetAgentDocumentKeyAsync(CancellationToken ct) => _sta.InvokeAsync(() =>
            _app.Documents.Count == 0 ? string.Empty : AgentDocumentKey(_app.ActiveDocument), ct);

        public Task<AgentSelection> CaptureAgentSelectionAsync(CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var captured = new AgentSelection();
            if (_app.Documents.Count == 0) return captured;
            var doc = _app.ActiveDocument;
            captured.DocumentKey = AgentDocumentKey(doc);
            captured.DocumentName = doc.Name;
            try
            {
                var range = _app.Selection.Range;
                captured.Start = range.Start;
                captured.End = range.End;
                if (range.Tables.Count != 1) return captured;
                var selectedTable = range.Tables[1];
                if (selectedTable.NestingLevel != 1) return captured;
                var tableStart = selectedTable.Range.Start;
                for (var i = 1; i <= doc.Tables.Count; i++)
                {
                    if (doc.Tables[i].Range.Start == tableStart)
                    {
                        captured.TableIndex = i;
                        captured.TargetKey = tableStart.ToString();
                        break;
                    }
                }
                if (!captured.TableIndex.HasValue || range.Cells.Count != 1) return captured;

                var cell = range.Cells[1];
                var grid = WordTableGrid.Parse(selectedTable.Range.WordOpenXML, captured.TableIndex.Value).Data;
                var text = NormalizeWordText(cell.Range.Text).Trim();
                var matches = grid.Cells.Where(item => item.Row == cell.RowIndex &&
                    string.Equals(item.Text, text, StringComparison.Ordinal)).ToArray();
                if (matches.Length == 1)
                {
                    captured.Row = matches[0].Row;
                    captured.Column = matches[0].StartColumn;
                    captured.ColumnSpan = matches[0].ColumnSpan;
                }
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException) { }
            return captured;
        }, ct);

        public Task<string> GetSelectedTextAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.Selection == null) return string.Empty;
            return NormalizeWordText(_app.Selection.Text);
        }, ct);

        public Task<string> GetFullDocumentTextAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null) return string.Empty;
            return NormalizeWordText(_app.ActiveDocument.Content.Text);
        }, ct);

        public Task<string> GetAgentContextAsync(CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0) return string.Empty;
            var doc = _app.ActiveDocument;
            var body = doc.Content;
            Word.Range? selection = null;
            Word.Range? window = null;
            try
            {
                if (body.End - body.Start <= 24_000) return NormalizeWordText(body.Text);
                selection = _app.Selection.Range;
                var anchor = selection.StoryType == Word.WdStoryType.wdMainTextStory ? selection.Start : body.Start;
                var start = Math.Max(body.Start, anchor - 6000);
                var end = Math.Min(body.End, Math.Max(anchor + 12000, Math.Min(start + 18000, selection.End)));
                window = doc.Range(start, end);
                return "Trích vùng quanh con trỏ Word. Dùng inspect_range nếu cần phần khác.\n" + NormalizeWordText(window.Text);
            }
            finally { ReleaseWordReference(window); ReleaseWordReference(selection); ReleaseWordReference(body); ReleaseWordReference(doc); }
        }, ct);

        public Task<bool> SetSelectedContentAsync(string text, bool asHtml = false, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.Selection == null) return false;
            var selected = _app.Selection.Range;
            var body = _app.ActiveDocument.Content;
            if (OfficeWriteSafety.CoversWordBody(selected.StoryType == Word.WdStoryType.wdMainTextStory,
                selected.Start, selected.End, body.Start, body.End))
                return false; // Use the scoped Word write route for whole-document replacement.
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Chèn Nội Dung");
            try
            {
                if (asHtml && !string.IsNullOrWhiteSpace(text))
                {
                    var tmpHtml = OfficeRuntimeFiles.CreateTemporaryPath(".html");
                    try
                    {
                        var wrapped = text.Contains("<html")
                            ? text
                            : $"<!DOCTYPE html><html><head><meta charset=\"utf-8\"></head><body style=\"font-family:'Times New Roman',serif;font-size:13pt;\">{text}</body></html>";
                        File.WriteAllText(tmpHtml, wrapped, Encoding.UTF8);
                        _app.Selection.Range.InsertFile(tmpHtml, Link: false, Attachment: false);
                        return true;
                    }
                    finally
                    {
                        TryDeleteFile(tmpHtml);
                    }
                }

                _app.Selection.Text = CleanTextForWord(text);
                return true;
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<string?> GetDocumentSettingAsync(string key, CancellationToken ct = default) => _sta.InvokeAsync<string?>(() =>
        {
            if (OfficePaneBoundary.IsLegacyChatKey(key)) return null;
            if (string.IsNullOrWhiteSpace(key) || _app.Documents.Count == 0 || _app.ActiveDocument == null) return null;
            try
            {
                foreach (Word.Variable v in _app.ActiveDocument.Variables)
                {
                    if (string.Equals(v.Name, key, StringComparison.Ordinal))
                    {
                        return v.Value;
                    }
                }
            }
            catch
            {
                // Variable unavailable
            }
            return null;
        }, ct);

        public Task SetDocumentSettingAsync(string key, string value, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (OfficePaneBoundary.IsLegacyChatKey(key)) return true;
            if (string.IsNullOrWhiteSpace(key) || _app.Documents.Count == 0 || _app.ActiveDocument == null) return true;
            try
            {
                var doc = _app.ActiveDocument;
                foreach (Word.Variable v in doc.Variables)
                {
                    if (string.Equals(v.Name, key, StringComparison.Ordinal) ||
                        (OfficePaneBoundary.IsLegacyChatKey(key) && OfficePaneBoundary.IsLegacyChatKey(v.Name)))
                    {
                        v.Value = value ?? string.Empty;
                        return true;
                    }
                }
                doc.Variables.Add(key, value ?? string.Empty);
            }
            catch
            {
                // Read-only / unsaved state fallback ignored
            }
            return true;
        }, ct);

        public Task RemoveDocumentSettingAsync(string key, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (string.IsNullOrWhiteSpace(key) || _app.Documents.Count == 0 || _app.ActiveDocument == null) return true;
            try
            {
                foreach (Word.Variable v in _app.ActiveDocument.Variables)
                {
                    if (string.Equals(v.Name, key, StringComparison.Ordinal) ||
                        (OfficePaneBoundary.IsLegacyChatKey(key) && OfficePaneBoundary.IsLegacyChatKey(v.Name)))
                    {
                        v.Delete();
                        break;
                    }
                }
            }
            catch
            {
                // Ignored
            }
            return true;
        }, ct);

        public Task<WordWorkspaceScanResult> ScanDocumentAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                return new WordWorkspaceScanResult
                {
                    Success = false,
                    Summary = "Chưa có tài liệu Word nào đang mở."
                };
            }

            var doc = _app.ActiveDocument;
            var pCount = doc.Paragraphs.Count;
            var tCount = doc.Tables.Count;
            var sectionCount = doc.Sections.Count;
            var commentCount = doc.Comments.Count;
            var revisionCount = doc.Revisions.Count;
            var shapeCount = SafeCount(() => doc.Shapes.Count);
            var inlineShapeCount = SafeCount(() => doc.InlineShapes.Count);
            var trackRevisions = doc.TrackRevisions;

            var pageSetupSummary = sectionCount > 0 ? BuildPageSetupSummary(doc.Sections[1]) : string.Empty;
            var headerSummary = SummarizeHeadersFooters(doc, isHeader: true);
            var footerSummary = SummarizeHeadersFooters(doc, isHeader: false);

            var samples = new List<string>();
            var headings = new List<WordHeadingInfo>();
            const int maxSamples = 20;
            const int maxHeadings = 60;

            var idx = 0;
            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                ct.ThrowIfCancellationRequested();
                idx++;
                var text = NormalizeWordText(p.Range.Text).Trim();
                if (string.IsNullOrEmpty(text)) continue;

                if (samples.Count < maxSamples)
                {
                    samples.Add($"[P{idx}] {text}");
                }

                if (headings.Count < maxHeadings)
                {
                    var styleName = GetParagraphStyleName(p);
                    var level = DetectHeadingLevel(p, styleName);
                    if (level > 0)
                    {
                        headings.Add(new WordHeadingInfo
                        {
                            ParagraphIndex = idx,
                            Level = level,
                            StyleName = styleName,
                            Text = text.Length > 200 ? text.Substring(0, 200) : text
                        });
                    }
                }

                if (samples.Count >= maxSamples && headings.Count >= maxHeadings)
                {
                    break;
                }
            }

            var tables = new List<WordTableSummary>();
            for (var t = 1; t <= tCount; t++)
            {
                ct.ThrowIfCancellationRequested();
                var tbl = doc.Tables[t];
                var tableData = ReadTableData(tbl, t, ct, maxTextRows: 1);
                var rowCount = tableData.RowCount;
                var colCount = tableData.ColCount;
                var headerPreview = tableData.Rows.FirstOrDefault()?.Take(12).ToList() ?? new List<string>();
                tables.Add(new WordTableSummary
                {
                    TableIndex = t,
                    RowCount = rowCount,
                    ColCount = colCount,
                    HeaderPreview = headerPreview
                });
            }

            var summary = $"Tài liệu Word: {pCount} đoạn, {tCount} bảng, {sectionCount} section, {shapeCount} shape, {inlineShapeCount} inlineShape, {commentCount} comment, {revisionCount} revision (TrackChanges={(trackRevisions ? "ON" : "OFF")}). Bố cục: {pageSetupSummary}. Gọi inspect_range (startParagraph/paragraphCount, tableIndex/includeTables, includeHeadersFooters, includeShapes) để đọc chi tiết.";

            return new WordWorkspaceScanResult
            {
                Success = true,
                ParagraphCount = pCount,
                TableCount = tCount,
                SectionCount = sectionCount,
                CommentCount = commentCount,
                RevisionCount = revisionCount,
                ShapeCount = shapeCount,
                InlineShapeCount = inlineShapeCount,
                TrackRevisions = trackRevisions,
                PageSetupSummary = pageSetupSummary,
                HeaderSummary = headerSummary,
                FooterSummary = footerSummary,
                Summary = summary,
                SampleText = string.Join("\n", samples),
                Headings = headings,
                Tables = tables
            };
        }, ct);

        public Task<WordInspectResult> InspectSelectionAndBodyAsync(CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                return new WordInspectResult { Success = false, Message = "Chưa mở tài liệu Word." };
            }

            var doc = _app.ActiveDocument;
            var selText = NormalizeWordText(_app.Selection?.Text).Trim();
            var fullText = NormalizeWordText(doc.Content.Text);
            return new WordInspectResult
            {
                Success = true,
                SelectionText = selText,
                HasSelection = selText.Length > 0,
                ParagraphCount = doc.Paragraphs.Count,
                TableCount = doc.Tables.Count,
                ShapeCount = SafeCount(() => doc.Shapes.Count),
                InlineShapeCount = SafeCount(() => doc.InlineShapes.Count),
                DocumentLength = fullText.Length,
                Message = "Đã kiểm tra tài liệu Word thành công."
            };
        }, ct);

        public Task<IReadOnlyList<OpenOfficeDocument>> ListOpenDocumentsAsync(CancellationToken ct) =>
            _sta.InvokeAsync<IReadOnlyList<OpenOfficeDocument>>(() =>
        {
            var result = new List<OpenOfficeDocument>();
            foreach (Word.Document document in _app.Documents)
            {
                ct.ThrowIfCancellationRequested();
                result.Add(new OpenOfficeDocument { Id = AgentDocumentKey(document), Name = document.Name, Folder = document.Path });
            }
            return result;
        }, ct);

        public Task<HostActionResult> ReadOpenDocumentAsync(OpenOfficeReadRequest request, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
        {
            foreach (Word.Document document in _app.Documents)
            {
                ct.ThrowIfCancellationRequested();
                if (AgentDocumentKey(document) != request.DocumentId) continue;
                var start = Math.Max(1, request.StartItem);
                var count = Math.Max(1, Math.Min(60, request.ItemCount));
                var paragraphs = new List<object>();
                var cells = new List<object>();
                var paragraphCount = document.Paragraphs.Count;
                var tableCount = document.Tables.Count;
                var totalItems = paragraphCount;
                if (request.TableIndex.HasValue)
                {
                    var tableIndex = request.TableIndex.Value;
                    if (tableIndex < 1 || tableIndex > tableCount)
                        return new HostActionResult { Error = $"Tài liệu có {tableCount} bảng. Chỉ số bảng không hợp lệ." };
                    var tableCells = document.Tables[tableIndex].Range.Cells;
                    totalItems = tableCells.Count;
                    for (var i = start; i <= totalItems && i - start < count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var cell = tableCells[i];
                        cells.Add(new { index = i, row = cell.RowIndex, column = cell.ColumnIndex, text = SourceText(cell.Range.Text) });
                    }
                }
                else
                {
                    for (var i = start; i <= totalItems && i - start < count; i++)
                    {
                        ct.ThrowIfCancellationRequested();
                        paragraphs.Add(new { index = i, text = SourceText(document.Paragraphs[i].Range.Text) });
                    }
                }

                return new HostActionResult
                {
                    Success = true, Host = "word", Message = $"Đã đọc {document.Name}.",
                    Details = new { documentName = document.Name, paragraphCount, tableCount, request.TableIndex,
                        startItem = start, hasMore = (long)start + count <= totalItems, paragraphs, cells }
                };
            }
            return new HostActionResult { Host = "word", Error = "Tài liệu Word nguồn không còn mở. Hãy liệt kê lại." };
        }, ct);

        private static string SourceText(string text)
        {
            var normalized = NormalizeWordText(text).Trim();
            return normalized.Length <= 4000 ? normalized : normalized.Substring(0, 4000) + " [… đã cắt]";
        }

        public Task<WordInspectResult> InspectDocumentRangeAsync(WordInspectRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                return new WordInspectResult { Success = false, Message = "Chưa mở tài liệu Word." };
            }

            request ??= new WordInspectRequest();
            var doc = _app.ActiveDocument;
            var totalParagraphs = doc.Paragraphs.Count;
            var totalTables = doc.Tables.Count;
            var shapeCount = SafeCount(() => doc.Shapes.Count);
            var inlineShapeCount = SafeCount(() => doc.InlineShapes.Count);
            var selText = NormalizeWordText(_app.Selection?.Text).Trim();
            var docLength = NormalizeWordText(doc.Content.Text).Length;

            var startParagraph = Math.Max(1, request.StartParagraph);
            var pageSize = Math.Max(1, Math.Min(120, request.ParagraphCount <= 0 ? 50 : request.ParagraphCount));

            var paragraphs = new List<WordParagraphInfo>();
            var bodyLines = new List<string>();
            var hasMore = false;

            if (totalParagraphs > 0 && startParagraph <= totalParagraphs)
            {
                var endParagraph = Math.Min(totalParagraphs, startParagraph + pageSize - 1);
                hasMore = endParagraph < totalParagraphs;

                for (var i = startParagraph; i <= endParagraph; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var p = doc.Paragraphs[i];
                    var text = NormalizeWordText(p.Range.Text).Trim();
                    paragraphs.Add(new WordParagraphInfo
                    {
                        Index = i,
                        Style = GetParagraphStyleName(p),
                        Alignment = FormatAlignmentName(p.Format.Alignment),
                        IsInTable = IsParagraphInTable(p),
                        Text = text
                    });
                    bodyLines.Add($"[P{i}] {text}");
                }
            }

            var tables = new List<WordTableData>();
            if (request.TableIndex.HasValue && request.TableIndex.Value > 0)
            {
                if (request.TableIndex.Value <= totalTables)
                {
                    tables.Add(ReadTableData(doc.Tables[request.TableIndex.Value], request.TableIndex.Value, ct));
                }
            }
            else if (request.IncludeTables)
            {
                for (var t = 1; t <= totalTables; t++)
                {
                    ct.ThrowIfCancellationRequested();
                    tables.Add(ReadTableData(doc.Tables[t], t, ct));
                }
            }

            var headersFooters = new List<WordHeaderFooterInfo>();
            if (request.IncludeHeadersFooters)
            {
                var secCount = doc.Sections.Count;
                for (var s = 1; s <= secCount; s++)
                {
                    ct.ThrowIfCancellationRequested();
                    var sec = doc.Sections[s];
                    headersFooters.Add(new WordHeaderFooterInfo
                    {
                        SectionIndex = s,
                        Kind = "Header",
                        Text = ReadHeaderFooterTextSafe(sec, isHeader: true)
                    });
                    headersFooters.Add(new WordHeaderFooterInfo
                    {
                        SectionIndex = s,
                        Kind = "Footer",
                        Text = ReadHeaderFooterTextSafe(sec, isHeader: false)
                    });
                }
            }

            var shapes = request.IncludeShapes
                ? ReadWordShapesSafe(doc, ct)
                : new List<WordShapeInfo>();
            var inlineShapes = request.IncludeShapes
                ? ReadWordInlineShapesSafe(doc, ct)
                : new List<WordInlineShapeInfo>();

            var endDisplay = paragraphs.Count > 0 ? startParagraph + paragraphs.Count - 1 : startParagraph;
            var msg = totalParagraphs == 0 && !request.IncludeShapes
                ? "Tài liệu chưa có đoạn văn bản nào."
                : $"Đã đọc {paragraphs.Count} đoạn ({startParagraph}..{endDisplay}/{totalParagraphs}), {tables.Count} bảng, {headersFooters.Count} header/footer" +
                  (request.IncludeShapes ? $", {shapes.Count}/{shapeCount} shape, {inlineShapes.Count}/{inlineShapeCount} inlineShape." : ".");

            return new WordInspectResult
            {
                Success = true,
                SelectionText = selText,
                HasSelection = selText.Length > 0,
                ParagraphCount = totalParagraphs,
                StartParagraph = startParagraph,
                ReturnedParagraphCount = paragraphs.Count,
                HasMore = hasMore,
                TableCount = totalTables,
                ShapeCount = shapeCount,
                InlineShapeCount = inlineShapeCount,
                DocumentLength = docLength,
                BodyText = string.Join("\n", bodyLines),
                Message = msg,
                Paragraphs = paragraphs,
                Tables = tables,
                HeadersFooters = headersFooters,
                Shapes = shapes,
                InlineShapes = inlineShapes
            };
        }, ct);

        public Task<HostActionResult> ReplaceSelectionAsync(string text, CancellationToken ct = default) =>
            ExecuteScopedWordWriteAsync(new WordScopedWrite { Operation = WordWriteOperation.ReplaceSelection, Text = text }, null, null, ct);

        private HostActionResult ReplaceSelectedContent(string text)
        {
            EnsureDocumentOpen();
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Thay Vùng Chọn");
            try
            {
                var range = _app.Selection.Range;
                if (LooksLikeHtml(text))
                {
                    var tmpHtml = OfficeRuntimeFiles.CreateTemporaryPath(".html");
                    try
                    {
                        File.WriteAllText(tmpHtml, WrapHtmlBody(text), Encoding.UTF8);
                        range.Text = string.Empty;
                        range.InsertFile(tmpHtml, Link: false, Attachment: false);
                    }
                    finally
                    {
                        TryDeleteFile(tmpHtml);
                    }
                }
                else
                {
                    range.Text = CleanTextForWord(text);
                    range.Font.Name = "Times New Roman";
                }
                return new HostActionResult { Success = true, Host = "word", Action = "replaceSelection", Message = "Đã thay thế đoạn văn bản đang chọn." };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        public Task<HostActionResult> InsertAfterSelectionAsync(string text, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Chèn Tiếp");
            try
            {
                var range = _app.Selection.Range.Duplicate;
                range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                range.InsertParagraphAfter();
                range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                range.Text = CleanTextForWord(text);
                range.Font.Name = "Times New Roman";
                return new HostActionResult { Success = true, Host = "word", Action = "insertAfterSelection", Message = "Đã chèn nội dung vào sau vùng chọn." };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<HostActionResult> ReplaceDocumentAsync(string text, CancellationToken ct = default) =>
            ExecuteScopedWordWriteAsync(new WordScopedWrite { Operation = WordWriteOperation.ReplaceDocument, Text = text }, null, null, ct);

        private HostActionResult ReplaceEntireDocument(string text)
        {
            EnsureDocumentOpen();
            var doc = _app.ActiveDocument;

            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Thay Toàn Bộ Tài Liệu");
            try
            {
                if (LooksLikeHtml(text))
                {
                    var tmpHtml = OfficeRuntimeFiles.CreateTemporaryPath(".html");
                    try
                    {
                        File.WriteAllText(tmpHtml, WrapHtmlBody(text), Encoding.UTF8);
                        doc.Content.Delete();
                        doc.Content.InsertFile(tmpHtml, Link: false, Attachment: false);
                    }
                    finally
                    {
                        TryDeleteFile(tmpHtml);
                    }
                }
                else
                {
                    doc.Content.Text = CleanTextForWord(text);
                    doc.Content.Font.Name = "Times New Roman";
                }

                return new HostActionResult { Success = true, Host = "word", Action = "replaceDocument", Message = "Đã cập nhật toàn bộ tài liệu Word." };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }

        public Task<HostActionResult> ReplaceExactMatchAsync(string findText, string replaceText, int occurrenceIndex = 0, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            if (string.IsNullOrEmpty(findText))
            {
                return new HostActionResult { Success = false, Host = "word", Error = "findText không được rỗng." };
            }

            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Tìm Và Thay Thế");
            try
            {
                var doc = _app.ActiveDocument;
                var replaced = 0;
                var idx = 0;
                var range = doc.Content.Duplicate;
                var find = range.Find;
                find.ClearFormatting();
                find.Text = findText;
                find.Forward = true;
                find.Wrap = Word.WdFindWrap.wdFindStop;

                while (find.Execute())
                {
                    idx++;
                    if (occurrenceIndex == 0 || occurrenceIndex == idx)
                    {
                        range.Text = CleanTextForWord(replaceText);
                        replaced++;
                        if (occurrenceIndex > 0) break;
                    }
                    range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                }

                return new HostActionResult
                {
                    Success = replaced > 0,
                    Host = "word",
                    Action = "replaceExactMatch",
                    Message = replaced > 0 ? $"Đã thay thế {replaced} vị trí khớp." : $"Không tìm thấy cụm từ '{findText}'."
                };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<WordFillSnapshot> CaptureWordFillAsync(CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var snapshot = new WordFillSnapshot();
            if (_app.Documents.Count == 0) return snapshot;
            var document = _app.ActiveDocument;
            if (document == null) return snapshot;
            snapshot.DocumentKey = AgentDocumentKey(document);
            snapshot.DocumentName = document.Name;
            var selection = _app.Selection.Range;
            if (selection.StoryType != Word.WdStoryType.wdMainTextStory) return snapshot;
            var limited = selection.Start < selection.End;
            var first = 1;
            if (limited)
            {
                var preceding = document.Range(document.Content.Start, selection.Start).Paragraphs.Count;
                first = Math.Max(1, preceding - 1);
            }
            var last = Math.Min(document.Paragraphs.Count, first + 99);
            var budget = 16000;
            for (var ordinal = first; ordinal <= last && budget > 0; ordinal++)
            {
                ct.ThrowIfCancellationRequested();
                var paragraph = document.Paragraphs[ordinal];
                if (IsParagraphInTable(paragraph)) continue;
                var range = GetEditableParagraphRange(paragraph);
                if (limited && range.Start >= selection.End) break;
                var text = range.Text ?? "";
                if (string.IsNullOrWhiteSpace(text) || text.Length > 800 || text.Length > budget) continue;
                var start = limited ? Math.Max(range.Start, selection.Start) : range.Start;
                var end = limited ? Math.Min(range.End, selection.End) : range.End;
                if (end <= start) continue;
                snapshot.Paragraphs.Add(new WordFillParagraph
                {
                    Index = ordinal, Text = text, AllowedStart = start - range.Start, AllowedLength = end - start
                });
                budget -= text.Length;
            }
            return snapshot;
        }, ct);

        public Task<HostActionResult> ApplyWordFillAsync(WordFillSnapshot snapshot, IReadOnlyList<WordFillEdit> edits, CancellationToken ct) =>
            _sta.InvokeAsync(() =>
        {
            var document = _app.Documents.Count > 0 ? _app.ActiveDocument : null;
            if (document == null || AgentDocumentKey(document) != snapshot.DocumentKey)
                return new HostActionResult { Error = "Tài liệu đích đã thay đổi. Hãy tạo lại bản xem trước." };

            var targets = new List<(int Start, WordFillEdit Edit)>();
            foreach (var edit in edits)
            {
                var before = snapshot.Paragraphs.Find(p => p.Index == edit.Paragraph);
                if (before == null || edit.Paragraph > document.Paragraphs.Count ||
                    !WordImageFill.TryLocate(before, edit, out var offset))
                    return new HostActionResult { Error = "Có trường không khớp bản xem trước. Chưa ghi thay đổi." };
                var paragraph = document.Paragraphs[edit.Paragraph];
                var range = GetEditableParagraphRange(paragraph);
                var start = range.Start + offset;
                if (IsParagraphInTable(paragraph) || !string.Equals(range.Text, before.Text, StringComparison.Ordinal) ||
                    start + edit.OldValue.Length > range.End ||
                    !string.Equals(document.Range(start, start + edit.OldValue.Length).Text, edit.OldValue, StringComparison.Ordinal))
                    return new HostActionResult { Error = "Nội dung đã đổi sau khi xem trước. Chưa ghi thay đổi." };
                targets.Add((start, edit));
            }

            if (targets.Count == 0 || targets.Select(target => target.Edit.Paragraph).Distinct().Count() != targets.Count)
                return new HostActionResult { Error = "Có trường đích bị trùng. Chưa ghi thay đổi." };

            var verified = new List<string>();
            var attempted = false;
            var result = ExecuteWithUndo("Gemini AI Điền Mẫu Word", () =>
            {
                foreach (var target in targets.OrderByDescending(target => target.Start))
                {
                    try
                    {
                        var position = target.Start;
                        var edit = target.Edit;
                        var field = document.Range(position, position + edit.OldValue.Length);
                        attempted = true;
                        field.Text = edit.NewValue;
                        var actual = document.Range(position, position + edit.NewValue.Length).Text;
                        if (!string.Equals(actual, edit.NewValue, StringComparison.Ordinal))
                            return FailedFill(verified, edit.Label);
                        verified.Add(edit.Label);
                    }
                    catch (COMException) { return FailedFill(verified, target.Edit.Label); }
                }
                var message = "Đã điền và kiểm tra " + string.Join(", ", verified) + ".";
                return new HostActionResult { Success = true, Message = message,
                    WriteCheck = new AppliedWriteCheck { Verified = true, Summary = message } };
            });
            result.SupportsWordNativeUndo = attempted;
            return result;
        }, ct);

        private static HostActionResult FailedFill(List<string> verified, string label) =>
            new HostActionResult
            {
                PartialWrite = true,
                Error = $"Chưa xác minh được trường {label}. " +
                    (verified.Count == 0 ? "Chưa có trường nào được xác minh." : "Đã xác minh " + string.Join(", ", verified) + ".") +
                    " Dùng Ctrl+Z một lần trong Word để hoàn tác nhóm thay đổi."
            };

        public Task<HostActionResult> EditWordParagraphsAsync(WordParagraphEditRequest request, CancellationToken ct = default) =>
            ExecuteScopedWordWriteAsync(new WordScopedWrite { Operation = WordWriteOperation.EditParagraphs, Paragraphs = request }, null, null, ct);

        private HostActionResult EditParagraphs(WordParagraphEditRequest request, CancellationToken ct)
        {
            EnsureDocumentOpen();
            request ??= new WordParagraphEditRequest();
            var action = (request.Action ?? "read").Trim();
            var doc = _app.ActiveDocument;
            var pCount = doc.Paragraphs.Count;

            if (pCount == 0)
            {
                return new HostActionResult { Success = false, Host = "word", Action = action, Error = "Tài liệu chưa có đoạn văn bản nào." };
            }

            if (request.ParagraphIndex < 1 || request.ParagraphIndex > pCount)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = action,
                    Error = $"ParagraphIndex {request.ParagraphIndex} không hợp lệ (hợp lệ: 1..{pCount})."
                };
            }

            if (request.EndParagraphIndex.HasValue &&
                (request.EndParagraphIndex.Value < request.ParagraphIndex || request.EndParagraphIndex.Value > pCount))
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = action,
                    Error = $"EndParagraphIndex {request.EndParagraphIndex.Value} không hợp lệ (hợp lệ: {request.ParagraphIndex}..{pCount})."
                };
            }

            if (string.Equals(action, "read", StringComparison.OrdinalIgnoreCase))
            {
                var endIdx = request.EndParagraphIndex ?? request.ParagraphIndex;
                var items = new List<WordParagraphInfo>();
                var lines = new List<string>();
                for (var i = request.ParagraphIndex; i <= endIdx; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var p = doc.Paragraphs[i];
                    var txt = NormalizeWordText(p.Range.Text).Trim();
                    items.Add(new WordParagraphInfo
                    {
                        Index = i,
                        Style = GetParagraphStyleName(p),
                        Alignment = FormatAlignmentName(p.Format.Alignment),
                        IsInTable = IsParagraphInTable(p),
                        Text = txt
                    });
                    lines.Add($"[P{i}] {txt}");
                }

                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "read",
                    Message = string.Join("\n", lines),
                    Details = new { startParagraph = request.ParagraphIndex, endParagraph = endIdx, paragraphs = items }
                };
            }

            return ExecuteWithUndo("Gemini AI Chỉnh Đoạn Word", () =>
            {
                var cleanText = CleanTextForWord(request.Text);
                switch (action.ToLowerInvariant())
                {
                    case "replace":
                    {
                        var p = doc.Paragraphs[request.ParagraphIndex];
                        var targetRange = GetEditableParagraphRange(p);
                        InvokeComWithRetry(() => targetRange.Text = cleanText);
                        ApplyOptionalParagraphStyleAndAlign(doc, targetRange, request.StyleName, request.Align);
                        return new HostActionResult
                        {
                            Success = true,
                            Host = "word",
                            Action = "replace",
                            Message = $"Đã thay thế nội dung đoạn [P{request.ParagraphIndex}]."
                        };
                    }
                    case "insertbefore":
                    {
                        var p = doc.Paragraphs[request.ParagraphIndex];
                        var insRange = p.Range.Duplicate;
                        insRange.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                        var insStart = insRange.Start;
                        InvokeComWithRetry(() => insRange.Text = cleanText + "\r");
                        var fmtRange = doc.Range(insStart, Math.Max(insStart, insRange.End - 1));
                        ApplyOptionalParagraphStyleAndAlign(doc, fmtRange, request.StyleName, request.Align);
                        return new HostActionResult
                        {
                            Success = true,
                            Host = "word",
                            Action = "insertBefore",
                            Message = $"Đã chèn đoạn mới trước [P{request.ParagraphIndex}]."
                        };
                    }
                    case "insertafter":
                    {
                        var p = doc.Paragraphs[request.ParagraphIndex];
                        var raw = p.Range.Text ?? string.Empty;
                        var endsCell = raw.EndsWith("\r\a", StringComparison.Ordinal);
                        var isLastPara = request.ParagraphIndex == doc.Paragraphs.Count;
                        Word.Range fmtRange;

                        if (endsCell || isLastPara)
                        {
                            var pos = Math.Max(0, p.Range.End - (endsCell ? 2 : 1));
                            var insRange = doc.Range(pos, pos);
                            InvokeComWithRetry(() => insRange.Text = "\r" + cleanText);
                            var fmtStart = Math.Min(doc.Content.End, pos + 1);
                            var fmtEnd = Math.Max(fmtStart, insRange.End);
                            fmtRange = doc.Range(fmtStart, fmtEnd);
                        }
                        else
                        {
                            var insRange = p.Range.Duplicate;
                            insRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            var insStart = insRange.Start;
                            InvokeComWithRetry(() => insRange.Text = cleanText + "\r");
                            fmtRange = doc.Range(insStart, Math.Max(insStart, insRange.End - 1));
                        }

                        ApplyOptionalParagraphStyleAndAlign(doc, fmtRange, request.StyleName, request.Align);
                        return new HostActionResult
                        {
                            Success = true,
                            Host = "word",
                            Action = "insertAfter",
                            Message = $"Đã chèn đoạn mới sau [P{request.ParagraphIndex}]."
                        };
                    }
                    case "delete":
                    {
                        var startIdx = request.ParagraphIndex;
                        var endIdx = request.EndParagraphIndex ?? startIdx;
                        var total = doc.Paragraphs.Count;
                        InvokeComWithRetry(() =>
                        {
                            if (startIdx == 1 && endIdx == total)
                            {
                                doc.Content.Text = string.Empty;
                            }
                            else if (endIdx < total)
                            {
                                var delStart = doc.Paragraphs[startIdx].Range.Start;
                                var delEnd = doc.Paragraphs[endIdx].Range.End;
                                doc.Range(delStart, delEnd).Delete();
                            }
                            else if (startIdx > 1 && !IsParagraphInTable(doc.Paragraphs[startIdx - 1]))
                            {
                                var delStart = Math.Max(0, doc.Paragraphs[startIdx - 1].Range.End - 1);
                                var delEnd = Math.Max(delStart, doc.Content.End - 1);
                                doc.Range(delStart, delEnd).Delete();
                            }
                            else
                            {
                                var delStart = doc.Paragraphs[startIdx].Range.Start;
                                var delEnd = Math.Max(delStart, doc.Content.End - 1);
                                doc.Range(delStart, delEnd).Delete();
                            }
                        });
                        return new HostActionResult
                        {
                            Success = true,
                            Host = "word",
                            Action = "delete",
                            Message = startIdx == endIdx
                                ? $"Đã xóa đoạn [P{startIdx}]."
                                : $"Đã xóa các đoạn [P{startIdx}..P{endIdx}]."
                        };
                    }
                    default:
                        return new HostActionResult
                        {
                            Success = false,
                            Host = "word",
                            Action = action,
                            Error = $"Hành động đoạn văn bản '{action}' không được hỗ trợ."
                        };
                }
            });
        }

        public Task<HostActionResult> EditWordTableAsync(WordTableEditRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordTableEditRequest();
            var action = (request.Action ?? "read").Trim();
            var doc = _app.ActiveDocument;
            var tCount = doc.Tables.Count;
            if (request.ExpectedDocumentKey != null && request.ExpectedDocumentKey != AgentDocumentKey(doc))
                return new HostActionResult { Host = "word", ErrorType = "AgentTargetBlocked",
                    Error = "Tài liệu Word đã thay đổi. Hãy gửi lại yêu cầu trên tài liệu đích." };

            if (request.TableIndex < 1 || request.TableIndex > tCount)
            {
                return new HostActionResult
                {
                    Success = false,
                    Host = "word",
                    Action = action,
                    Error = tCount == 0
                        ? "Tài liệu không có bảng biểu nào."
                        : $"TableIndex {request.TableIndex} không hợp lệ (hợp lệ: 1..{tCount})."
                };
            }

            var tbl = doc.Tables[request.TableIndex];
            string TableFingerprint() => AgentSelection.Fingerprint(tbl.Range.Start + ":" +
                WordTableGrid.Parse(tbl.Range.WordOpenXML, request.TableIndex).StructuralFingerprint);
            HostActionResult TrackTable(HostActionResult result)
            {
                try { result.ContinuationFingerprint = TableFingerprint(); }
                catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException) { }
                return result;
            }
            if (action.Equals("sortRows", StringComparison.OrdinalIgnoreCase))
                return SortWordTable(doc, tbl, request, ct);
            if (request.ExpectedFingerprint != null && !action.Equals("deleteColumn", StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(TableFingerprint(), request.ExpectedFingerprint, StringComparison.Ordinal))
                return FailWord(action, "Bảng đã thay đổi sau khi đối chiếu. Hãy kiểm tra lại trước khi ghi.");

            if (string.Equals(action, "read", StringComparison.OrdinalIgnoreCase))
            {
                var tableData = ReadTableData(tbl, request.TableIndex, ct);
                return TrackTable(new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "read",
                    Message = $"Đã đọc bảng #{request.TableIndex} ({tableData.RowCount}x{tableData.ColCount}).",
                    Details = tableData
                });
            }

            if (string.Equals(action, "deleteColumn", StringComparison.OrdinalIgnoreCase))
                return DeleteWordTableColumn(doc, tbl, request, ct);

            if (action.Equals("formatTable", StringComparison.OrdinalIgnoreCase))
            {
                var table = ReadTableData(tbl, request.TableIndex, ct);
                if (table.GridWarning != null || table.Cells.Any(cell => cell.VerticalMerge != null))
                {
                    var blocked = FailWord(action, $"Giữ nguyên bảng #{request.TableIndex}: định dạng toàn bảng chưa hỗ trợ cấu trúc ô gộp dọc hoặc lưới không đọc được.");
                    blocked.ErrorType = "WordVerticalMergeFormat";
                    return blocked;
                }
            }

            return TrackTable(ExecuteWithUndo("Gemini AI Sửa Bảng Word", () =>
            {
                try
                {
                    var guardedGrid = request.ExpectedFingerprint != null
                        ? WordTableGrid.Parse(tbl.Range.WordOpenXML, request.TableIndex).Data : null;
                    var rowsCount = guardedGrid?.RowCount ?? tbl.Rows.Count;
                    var colsCount = guardedGrid?.ColCount ?? tbl.Columns.Count;
                    var textOnly = string.IsNullOrWhiteSpace(request.Align) && !request.Bold.HasValue &&
                        string.IsNullOrWhiteSpace(request.ShadingHex) && !request.ColumnWidthCm.HasValue;
                    bool CanWriteGuardedCell(int row, int col) => guardedGrid == null ||
                        guardedGrid.Cells.Any(cell => cell.Row == row && cell.StartColumn == col &&
                            cell.ColumnSpan == 1 && cell.VerticalMerge == null) &&
                        !guardedGrid.Cells.Any(cell => cell.Row == row && cell.ColumnSpan > 1);

                    switch (action.ToLowerInvariant())
                    {
                        case "setcell":
                        {
                            if (!ValidateTableCellBounds(request.Row, request.Column, rowsCount, colsCount, out var err))
                                return FailWord("setCell", err!);

                            var targetRow = request.Row!.Value;
                            var targetColumn = request.Column!.Value;
                            if (!CanWriteGuardedCell(targetRow, targetColumn))
                                return FailWord("setCell", "Giữ nguyên ô gộp và dòng có ô gộp ngang.");
                            var cell = tbl.Cell(targetRow, targetColumn);
                            var text = CleanTextForWord(request.Text);
                            InvokeComWithRetry(() => cell.Range.Text = text);
                            ApplyCellFormatting(cell, request);
                            var updated = OkWord("setCell", $"Đã cập nhật ô ({request.Row}, {request.Column}) bảng #{request.TableIndex}.");
                            if (textOnly && VerifyCellText(cell, text))
                                updated.WriteCheck = new AppliedWriteCheck
                                {
                                    Verified = true,
                                    Summary = $"Đã đọc lại nội dung ô ({targetRow}, {targetColumn}) bảng #{request.TableIndex}.",
                                    Undo = "Dùng Ctrl+Z để hoàn tác nhóm chỉnh sửa vừa áp dụng trong Word."
                                };
                            return updated;
                        }
                        case "setrow":
                        {
                            if (!request.Row.HasValue || request.Row.Value < 1 || request.Row.Value > rowsCount)
                                return FailWord("setRow", $"Row {request.Row} không hợp lệ (hợp lệ: 1..{rowsCount}).");
                            if (request.RowValues == null)
                                return FailWord("setRow", "Cần truyền rowValues cho thao tác setRow.");

                            var rIdx = request.Row.Value;
                            var limit = Math.Min(colsCount, request.RowValues.Count);
                            var skippedColumns = new List<int>();
                            var writtenCount = 0;
                            var matches = true;
                            for (var c = 1; c <= limit; c++)
                            {
                                if (!CanWriteGuardedCell(rIdx, c))
                                {
                                    skippedColumns.Add(c);
                                    continue;
                                }
                                try
                                {
                                    var cell = tbl.Cell(rIdx, c);
                                    var text = CleanTextForWord(request.RowValues[c - 1]);
                                    cell.Range.Text = text;
                                    writtenCount++;
                                    ApplyCellFormatting(cell, request);
                                    if (textOnly && !VerifyCellText(cell, text)) matches = false;
                                }
                                catch (COMException)
                                {
                                    skippedColumns.Add(c);
                                }
                            }
                            for (var c = limit + 1; c <= request.RowValues.Count; c++) skippedColumns.Add(c);
                            var msg = skippedColumns.Count > 0
                                ? $"Đã cập nhật một phần dòng {rIdx} bảng #{request.TableIndex}. Bỏ qua cột {string.Join(", ", skippedColumns)}."
                                : $"Đã cập nhật dòng {rIdx} bảng #{request.TableIndex}.";
                            var updated = OkWord("setRow", msg, new { tableIndex = request.TableIndex, row = rIdx, skippedColumns });
                            updated.PartialWrite = skippedColumns.Count > 0;
                            updated.Success = writtenCount > 0;
                            if (!updated.Success) updated.Error = msg;
                            if (textOnly && writtenCount > 0 && matches && skippedColumns.Count == 0)
                                updated.WriteCheck = new AppliedWriteCheck
                                {
                                    Verified = true,
                                    Summary = $"Đã đọc lại {writtenCount} ô dòng {rIdx} của bảng #{request.TableIndex}.",
                                    Undo = "Dùng Ctrl+Z để hoàn tác nhóm chỉnh sửa vừa áp dụng trong Word."
                                };
                            return updated;
                        }
                        case "addrow":
                        {
                            Word.Row newRow;
                            if (request.Row.HasValue && request.Row.Value >= 1 && request.Row.Value <= rowsCount)
                            {
                                object beforeRow = tbl.Rows[request.Row.Value];
                                newRow = InvokeComWithRetry(() => tbl.Rows.Add(ref beforeRow));
                            }
                            else
                            {
                                newRow = InvokeComWithRetry(() => tbl.Rows.Add());
                            }

                            if (request.RowValues != null && request.RowValues.Count > 0)
                            {
                                var limit = Math.Min(newRow.Cells.Count, request.RowValues.Count);
                                for (var c = 1; c <= limit; c++)
                                {
                                    newRow.Cells[c].Range.Text = CleanTextForWord(request.RowValues[c - 1]);
                                }
                            }
                            return OkWord("addRow", $"Đã thêm dòng mới vào bảng #{request.TableIndex} (tổng {tbl.Rows.Count} dòng).");
                        }
                        case "deleterow":
                        {
                            if (!request.Row.HasValue || request.Row.Value < 1 || request.Row.Value > rowsCount)
                                return FailWord("deleteRow", $"Row {request.Row} không hợp lệ (hợp lệ: 1..{rowsCount}).");

                            InvokeComWithRetry(() => tbl.Rows[request.Row.Value].Delete());
                            return OkWord("deleteRow", $"Đã xóa dòng {request.Row.Value} của bảng #{request.TableIndex}.");
                        }
                        case "addcolumn":
                        {
                            Word.Column newCol;
                            if (request.Column.HasValue && request.Column.Value >= 1 && request.Column.Value <= colsCount)
                            {
                                object beforeCol = tbl.Columns[request.Column.Value];
                                newCol = InvokeComWithRetry(() => tbl.Columns.Add(ref beforeCol));
                            }
                            else
                            {
                                newCol = InvokeComWithRetry(() => tbl.Columns.Add());
                            }

                            if (request.RowValues != null && request.RowValues.Count > 0)
                            {
                                var limit = Math.Min(newCol.Cells.Count, request.RowValues.Count);
                                for (var r = 1; r <= limit; r++)
                                {
                                    newCol.Cells[r].Range.Text = CleanTextForWord(request.RowValues[r - 1]);
                                }
                            }
                            else if (!string.IsNullOrEmpty(request.Text) && newCol.Cells.Count >= 1)
                            {
                                newCol.Cells[1].Range.Text = CleanTextForWord(request.Text);
                            }
                            return OkWord("addColumn", $"Đã thêm cột mới vào bảng #{request.TableIndex} (tổng {tbl.Columns.Count} cột).");
                        }
                        case "mergecells":
                        {
                            if (!ValidateTableCellBounds(request.Row, request.Column, rowsCount, colsCount, out var errStart))
                                return FailWord("mergeCells", errStart!);
                            if (!ValidateTableCellBounds(request.EndRow, request.EndColumn, rowsCount, colsCount, out var errEnd))
                                return FailWord("mergeCells", errEnd!);
                            if (request.EndRow!.Value < request.Row!.Value || request.EndColumn!.Value < request.Column!.Value)
                                return FailWord("mergeCells", "EndRow/EndColumn phải lớn hơn hoặc bằng Row/Column.");

                            var startCell = tbl.Cell(request.Row.Value, request.Column.Value);
                            var endCell = tbl.Cell(request.EndRow.Value, request.EndColumn.Value);
                            InvokeComWithRetry(() => startCell.Merge(endCell));
                            return OkWord("mergeCells", $"Đã gộp ô ({request.Row},{request.Column})..({request.EndRow},{request.EndColumn}) ở bảng #{request.TableIndex}.");
                        }
                        case "splitcell":
                        {
                            if (!ValidateTableCellBounds(request.Row, request.Column, rowsCount, colsCount, out var err))
                                return FailWord("splitCell", err!);

                            object splitRows = Math.Max(1, request.SplitRows ?? 1);
                            object splitCols = Math.Max(1, request.SplitColumns ?? 2);
                            var cell = tbl.Cell(request.Row!.Value, request.Column!.Value);
                            InvokeComWithRetry(() => cell.Split(ref splitRows, ref splitCols));
                            return OkWord("splitCell", $"Đã tách ô ({request.Row},{request.Column}) bảng #{request.TableIndex} thành {splitRows}x{splitCols}.");
                        }
                        case "formattable":
                        {
                            ApplyTableFormatting(tbl, request);
                            return OkWord("formatTable", $"Đã định dạng bảng #{request.TableIndex}.");
                        }
                        default:
                            return FailWord(action, $"Hành động bảng '{action}' không được hỗ trợ.");
                    }
                }
                catch (COMException ex)
                {
                    var failure = FailWord(action, $"Không thể thực hiện '{action}' trên bảng #{request.TableIndex} (có thể do ô đang gộp hoặc ngoài phạm vi): {ex.Message}");
                    if (action.Equals("formatTable", StringComparison.OrdinalIgnoreCase) && (ex.HResult & 0xffff) == 5991)
                        failure.ErrorType = "WordVerticalMergeFormat";
                    return failure;
                }
            }));
        }, ct);

        public Task<HostActionResult> FormatSelectionAsync(WordFormatOptions format, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Định Dạng Vùng Chọn");
            try
            {
                ApplyFormatToRange(_app.Selection.Range, format);
                return new HostActionResult { Success = true, Host = "word", Action = "formatSelection", Message = "Đã định dạng vùng chọn." };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<HostActionResult> StandardFormatWordAsync(WordFormatOptions options, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            var doc = _app.ActiveDocument;
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Chuẩn Hóa NĐ30");
            _app.ScreenUpdating = false;
            try
            {
                var fontName = !string.IsNullOrWhiteSpace(options.FontName) ? options.FontName : "Times New Roman";
                var baseSize = options.FontSize.HasValue && options.FontSize.Value > 0 ? (float)options.FontSize.Value : 13f;

                doc.Content.Font.Name = fontName;
                if (string.IsNullOrWhiteSpace(options.FontColor))
                {
                    doc.Content.Font.Color = Word.WdColor.wdColorBlack;
                }
                else
                {
                    ApplyFontColor(doc.Content.Font, options.FontColor!);
                }

                foreach (Word.Paragraph p in doc.Paragraphs)
                {
                    var text = NormalizeWordText(p.Range.Text).Trim();
                    if (string.IsNullOrEmpty(text)) continue;

                    var styleName = Convert.ToString(p.get_Style()?.NameLocal) ?? string.Empty;
                    if (styleName.IndexOf("Title", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        p.Range.Font.Size = 15f;
                        p.Range.Font.Bold = 1;
                    }
                    else if (styleName.IndexOf("Heading 1", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        p.Range.Font.Size = 14f;
                        p.Range.Font.Bold = 1;
                    }
                    else
                    {
                        p.Range.Font.Size = baseSize;
                    }

                    // Keep dot-fill lines left aligned to prevent word stretching
                    var hasDots = Regex.IsMatch(text, @"(?:\.{4,}|_{4,}|…{2,})");
                    var isInTable = (bool)p.Range.Information[Word.WdInformation.wdWithInTable];
                    if (!isInTable)
                    {
                        if (hasDots || text.EndsWith(":", StringComparison.Ordinal))
                        {
                            p.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        }
                        else if (p.Format.Alignment == Word.WdParagraphAlignment.wdAlignParagraphLeft)
                        {
                            p.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphJustify;
                        }
                    }

                    p.Format.SpaceAfter = 6f;
                    p.Format.LineSpacingRule = Word.WdLineSpacing.wdLineSpaceMultiple;
                    p.Format.LineSpacing = _app.LinesToPoints(1.2f);
                }

                foreach (Word.Table tbl in doc.Tables)
                {
                    tbl.Rows.Alignment = Word.WdRowAlignment.wdAlignRowCenter;
                    tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
                }

                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "standardizeFormatting",
                    Message = $"Đã chuẩn hóa tài liệu Word theo font {fontName} {baseSize}pt."
                };
            }
            finally
            {
                _app.ScreenUpdating = true;
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<HostActionResult> ApplyWordLayoutActionAsync(WordLayoutActionRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordLayoutActionRequest();
            var doc = _app.ActiveDocument;
            var action = (request.Action ?? "pageSetup").Trim();
            if (action.Equals("border", StringComparison.OrdinalIgnoreCase))
            {
                try { return ApplyWordBorder(doc, request, ct); }
                catch (Exception ex) when (ex is ArgumentException || ex is COMException)
                {
                    return FailWord("border", ex.Message);
                }
            }

            return ExecuteWithUndo("Gemini AI Bố Cục Word", () =>
            {
                try
                {
                    switch (action.ToLowerInvariant())
                    {
                        case "pagesetup":
                        {
                            var sections = GetTargetSections(doc, request.SectionIndex, out var secErr);
                            if (secErr != null) return FailWord("pageSetup", secErr);

                            foreach (var sec in sections)
                            {
                                ct.ThrowIfCancellationRequested();
                                var ps = sec.PageSetup;
                                if (!string.IsNullOrWhiteSpace(request.PaperSize))
                                {
                                    ps.PaperSize = request.PaperSize!.Trim().ToLowerInvariant() switch
                                    {
                                        "letter" => Word.WdPaperSize.wdPaperLetter,
                                        "a3" => Word.WdPaperSize.wdPaperA3,
                                        "legal" => Word.WdPaperSize.wdPaperLegal,
                                        _ => Word.WdPaperSize.wdPaperA4
                                    };
                                }
                                if (!string.IsNullOrWhiteSpace(request.Orientation))
                                {
                                    var targetOrient = string.Equals(request.Orientation!.Trim(), "landscape", StringComparison.OrdinalIgnoreCase)
                                        ? Word.WdOrientation.wdOrientLandscape
                                        : Word.WdOrientation.wdOrientPortrait;
                                    if (ps.Orientation != targetOrient)
                                    {
                                        ps.Orientation = targetOrient;
                                    }
                                }
                                if (request.MarginTopCm.HasValue) ps.TopMargin = _app.CentimetersToPoints((float)request.MarginTopCm.Value);
                                if (request.MarginBottomCm.HasValue) ps.BottomMargin = _app.CentimetersToPoints((float)request.MarginBottomCm.Value);
                                if (request.MarginLeftCm.HasValue) ps.LeftMargin = _app.CentimetersToPoints((float)request.MarginLeftCm.Value);
                                if (request.MarginRightCm.HasValue) ps.RightMargin = _app.CentimetersToPoints((float)request.MarginRightCm.Value);
                            }

                            var summary = BuildPageSetupSummary(sections[0]);
                            return OkWord("pageSetup", $"Đã cập nhật thiết lập trang cho {sections.Count} section: {summary}.");
                        }
                        case "setheaderfooter":
                        {
                            var sections = GetTargetSections(doc, request.SectionIndex, out var secErr);
                            if (secErr != null) return FailWord("setHeaderFooter", secErr);

                            var target = (request.Target ?? "header").Trim().ToLowerInvariant();
                            var doHeader = target == "header" || target == "both";
                            var doFooter = target == "footer" || target == "both";
                            if (!doHeader && !doFooter)
                            {
                                return FailWord("setHeaderFooter", $"Target '{request.Target}' không hợp lệ (chấp nhận header, footer, both).");
                            }

                            var addPageNum = request.AddPageNumber ?? false;
                            foreach (var sec in sections)
                            {
                                ct.ThrowIfCancellationRequested();
                                if (request.DifferentFirstPage.HasValue)
                                {
                                    sec.PageSetup.DifferentFirstPageHeaderFooter = request.DifferentFirstPage.Value ? -1 : 0;
                                }
                                if (doHeader)
                                {
                                    UpdateHeaderFooterContent(doc, sec.Headers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary], request.Text, request.Align, addPageNum);
                                }
                                if (doFooter)
                                {
                                    UpdateHeaderFooterContent(doc, sec.Footers[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary], request.Text, request.Align, addPageNum);
                                }
                            }
                            return OkWord("setHeaderFooter", $"Đã cập nhật {target} cho {sections.Count} section.");
                        }
                        case "insertbreak":
                        {
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("insertBreak", rngErr);

                            var breakKind = (request.BreakType ?? "page").Trim().ToLowerInvariant();
                            var wdBreak = breakKind switch
                            {
                                "sectionnextpage" or "section_next_page" or "nextpage" => Word.WdBreakType.wdSectionBreakNextPage,
                                "sectioncontinuous" or "section_continuous" or "continuous" => Word.WdBreakType.wdSectionBreakContinuous,
                                _ => Word.WdBreakType.wdPageBreak
                            };
                            object breakObj = wdBreak;
                            InvokeComWithRetry(() => range!.InsertBreak(ref breakObj));
                            return OkWord("insertBreak", $"Đã chèn ngắt ({breakKind}).");
                        }
                        case "applystyle":
                        {
                            if (string.IsNullOrWhiteSpace(request.StyleName))
                            {
                                return FailWord("applyStyle", "Cần truyền styleName cho thao tác applyStyle.");
                            }
                            var range = ResolveParagraphRangeOrSelection(doc, request.ParagraphIndex, request.EndParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("applyStyle", rngErr);

                            ApplyStyleSafe(doc, range!, request.StyleName!);
                            return OkWord("applyStyle", $"Đã áp style '{request.StyleName}'.");
                        }
                        case "applylist":
                        {
                            var range = ResolveParagraphRangeOrSelection(doc, request.ParagraphIndex, request.EndParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("applyList", rngErr);

                            var listType = (request.ListType ?? "bullet").Trim().ToLowerInvariant();
                            switch (listType)
                            {
                                case "bullet":
                                    InvokeComWithRetry(() => range!.ListFormat.ApplyBulletDefault());
                                    break;
                                case "number":
                                case "numbered":
                                    InvokeComWithRetry(() => range!.ListFormat.ApplyNumberDefault());
                                    break;
                                case "none":
                                case "remove":
                                    InvokeComWithRetry(() => range!.ListFormat.RemoveNumbers());
                                    break;
                                default:
                                    return FailWord("applyList", $"ListType '{request.ListType}' không hợp lệ (bullet, number, none).");
                            }
                            return OkWord("applyList", $"Đã áp định dạng danh sách '{listType}'.");
                        }
                        case "inserthyperlink":
                        {
                            if (string.IsNullOrWhiteSpace(request.Url) && string.IsNullOrWhiteSpace(request.BookmarkName))
                            {
                                return FailWord("insertHyperlink", "Cần truyền url hoặc bookmarkName để chèn hyperlink.");
                            }
                            if (!string.IsNullOrWhiteSpace(request.Url) &&
                                request.Url!.Trim().StartsWith("javascript:", StringComparison.OrdinalIgnoreCase))
                            {
                                return FailWord("insertHyperlink", "Không cho phép URL dạng javascript:.");
                            }

                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("insertHyperlink", rngErr);

                            var display = !string.IsNullOrWhiteSpace(request.DisplayText)
                                ? request.DisplayText!
                                : (!string.IsNullOrWhiteSpace(request.Text) ? request.Text! : (request.Url ?? request.BookmarkName!));

                            object addr = string.IsNullOrWhiteSpace(request.Url) ? Type.Missing : request.Url!.Trim();
                            object subAddr = string.IsNullOrWhiteSpace(request.BookmarkName) ? Type.Missing : request.BookmarkName!.Trim();
                            object tip = Type.Missing;
                            object disp = CleanTextForWord(display);
                            object tgt = Type.Missing;

                            InvokeComWithRetry(() => doc.Hyperlinks.Add(range!, ref addr, ref subAddr, ref tip, ref disp, ref tgt));
                            return OkWord("insertHyperlink", $"Đã chèn liên kết '{display}'.");
                        }
                        case "addbookmark":
                        {
                            if (string.IsNullOrWhiteSpace(request.BookmarkName))
                            {
                                return FailWord("addBookmark", "Cần truyền bookmarkName.");
                            }
                            var bmName = request.BookmarkName!.Trim();
                            var range = ResolveParagraphRangeOrSelection(doc, request.ParagraphIndex, request.EndParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("addBookmark", rngErr);

                            object rngObj = range!;
                            InvokeComWithRetry(() => doc.Bookmarks.Add(bmName, ref rngObj));
                            return OkWord("addBookmark", $"Đã gắn bookmark '{bmName}'.");
                        }
                        case "insertorupdatetoc":
                        {
                            if (string.Equals(request.ActionMode, "update", StringComparison.OrdinalIgnoreCase))
                            {
                                var tocCount = doc.TablesOfContents.Count;
                                if (tocCount == 0)
                                {
                                    return FailWord("insertOrUpdateToc", "Tài liệu chưa có mục lục (Table of Contents) để cập nhật.");
                                }
                                foreach (Word.TableOfContents toc in doc.TablesOfContents)
                                {
                                    ct.ThrowIfCancellationRequested();
                                    InvokeComWithRetry(() => toc.Update());
                                }
                                return OkWord("insertOrUpdateToc", $"Đã cập nhật {tocCount} mục lục.");
                            }

                            var range = request.ParagraphIndex.HasValue
                                ? ResolveParagraphStartRange(doc, request.ParagraphIndex.Value, out var rngErr)
                                : CollapseSelectionStart();
                            if (request.ParagraphIndex.HasValue && range == null)
                            {
                                return FailWord("insertOrUpdateToc", "ParagraphIndex không hợp lệ.");
                            }

                            var maxLevel = Math.Max(1, Math.Min(9, request.MaxHeadingLevel ?? 3));
                            object useHeadings = true;
                            object upperLevel = 1;
                            object lowerLevel = maxLevel;
                            InvokeComWithRetry(() => doc.TablesOfContents.Add(
                                range!,
                                ref useHeadings,
                                ref upperLevel,
                                ref lowerLevel));
                            return OkWord("insertOrUpdateToc", $"Đã chèn mục lục (Heading 1..{maxLevel}).");
                        }
                        default:
                            return FailWord(action, $"Hành động bố cục '{action}' không được hỗ trợ.");
                    }
                }
                catch (COMException ex)
                {
                    return FailWord(action, $"Lỗi Word COM khi thực hiện '{action}': {ex.Message}");
                }
            });
        }, ct);

        private static readonly Dictionary<string, Word.WdBorderType> BorderEdges =
            new Dictionary<string, Word.WdBorderType>(StringComparer.OrdinalIgnoreCase)
            {
                ["top"] = Word.WdBorderType.wdBorderTop,
                ["bottom"] = Word.WdBorderType.wdBorderBottom,
                ["left"] = Word.WdBorderType.wdBorderLeft,
                ["right"] = Word.WdBorderType.wdBorderRight,
                ["horizontal"] = Word.WdBorderType.wdBorderHorizontal,
                ["vertical"] = Word.WdBorderType.wdBorderVertical,
                ["diagonalDown"] = Word.WdBorderType.wdBorderDiagonalDown,
                ["diagonalUp"] = Word.WdBorderType.wdBorderDiagonalUp
            };

        private static readonly Word.WdBorderType[] OuterBorderEdges =
        {
            Word.WdBorderType.wdBorderTop, Word.WdBorderType.wdBorderBottom,
            Word.WdBorderType.wdBorderLeft, Word.WdBorderType.wdBorderRight
        };

        private HostActionResult ApplyWordBorder(Word.Document doc, WordLayoutActionRequest request, CancellationToken ct)
        {
            var spec = request.Border ?? throw new ArgumentException("Thiếu cấu hình border.");
            var target = spec.Target?.ToLowerInvariant();
            var operation = spec.Operation?.ToLowerInvariant();
            if (operation != "read" && operation != "apply" && operation != "remove")
                throw new ArgumentException("operation phải là read, apply hoặc remove.");

            if (target == "shape")
                return ApplyShapeOutline(doc, spec, operation, ct);

            if (target != "page" && target != "paragraph" && target != "table" && target != "cell")
                throw new ArgumentException("target phải là page, paragraph, table, cell hoặc shape.");

            var scope = spec.Scope?.ToLowerInvariant();
            if (request.SectionIndex < 1 || scope == "document" && request.SectionIndex.HasValue)
                throw new ArgumentException("sectionIndex chỉ dùng cho một section và bắt đầu từ 1.");
            if (scope != null && (target != "page" || !new[] { "document", "section", "firstpage", "allexceptfirstpage" }.Contains(scope)))
                throw new ArgumentException("scope chỉ dùng cho viền trang: document, section, firstPage hoặc allExceptFirstPage.");
            if (spec.DashStyle != null || spec.DistanceFrom != null && target != "page")
                throw new ArgumentException("dashStyle dùng cho shape, distanceFrom dùng cho viền trang.");

            var distances = new[] { spec.DistanceTopPt, spec.DistanceBottomPt, spec.DistanceLeftPt, spec.DistanceRightPt };
            if (distances.Any(d => d.HasValue) &&
                (target != "page" && target != "paragraph" || distances.Any(d => d < 0 || d > 31)))
                throw new ArgumentException("Khoảng cách 0–31 pt dùng cho viền trang hoặc đoạn văn.");
            Word.WdBorderDistanceFrom? distanceFrom = spec.DistanceFrom?.ToLowerInvariant() switch
            {
                null => null,
                "edge" => Word.WdBorderDistanceFrom.wdBorderDistanceFromPageEdge,
                "text" => Word.WdBorderDistanceFrom.wdBorderDistanceFromText,
                _ => throw new ArgumentException("distanceFrom phải là edge hoặc text.")
            };

            var edges = spec.Edges ?? new List<string> { "top", "bottom", "left", "right" };
            var edgeTypes = new List<Word.WdBorderType>();
            if (edges.Count == 0) throw new ArgumentException("edges phải chứa ít nhất một cạnh.");
            foreach (var edge in edges)
            {
                if (edge == null || !BorderEdges.TryGetValue(edge, out var type) ||
                    (type == Word.WdBorderType.wdBorderHorizontal && target != "table" && target != "paragraph") ||
                    (type == Word.WdBorderType.wdBorderVertical && target != "table") ||
                    ((type == Word.WdBorderType.wdBorderDiagonalDown || type == Word.WdBorderType.wdBorderDiagonalUp) && target != "cell" && target != "table"))
                    throw new ArgumentException($"Cạnh '{edge}' không hỗ trợ cho {target}.");
                if (!edgeTypes.Contains(type)) edgeTypes.Add(type);
            }

            var style = ParseBorderEnum<Word.WdLineStyle>(spec.Style, "wdLineStyle");
            var art = ParseBorderEnum<Word.WdPageBorderArt>(spec.Art, "wdArt");
            var color = ParseBorderColor(spec.Color);
            if (art.HasValue && (target != "page" || style.HasValue || color.HasValue))
                throw new ArgumentException("Art dùng cho viền trang và có màu/kiểu nét riêng.");
            Word.WdLineWidth? width = null;
            if (spec.WidthPt.HasValue)
            {
                var points = spec.WidthPt.Value;
                if (art.HasValue ? !(points >= 1 && points <= 31 && points == Math.Truncate(points)) :
                    !(points > 0 && points <= 6 && points * 8 == Math.Truncate(points * 8) &&
                      Enum.IsDefined(typeof(Word.WdLineWidth), (int)(points * 8))))
                    throw new ArgumentException("Độ dày không thuộc các mức Word hỗ trợ cho loại viền này.");
                if (!art.HasValue) width = (Word.WdLineWidth)(int)(points * 8);
            }

            var targets = ResolveBorderTargets(doc, request, spec, target, scope);
            var borders = targets.Select(collection => new
            {
                Collection = collection,
                Edges = edgeTypes.Select(edge => (Edge: edge, Border: collection[edge])).ToList()
            }).ToList();
            if (operation == "read")
                return OkWord("read_word_border", "Đã đọc thiết lập viền Word.", borders.Select(group => new
                {
                    Target = target,
                    FirstPage = target == "page" ? group.Collection.EnableFirstPageInSection : (bool?)null,
                    OtherPages = target == "page" ? group.Collection.EnableOtherPagesInSection : (bool?)null,
                    DistanceFrom = target == "page" ? group.Collection.DistanceFrom.ToString() : null,
                    DistancesPt = target == "page" || target == "paragraph" ? new
                    {
                        Top = group.Collection.DistanceFromTop, Bottom = group.Collection.DistanceFromBottom,
                        Left = group.Collection.DistanceFromLeft, Right = group.Collection.DistanceFromRight
                    } : null,
                    Edges = group.Edges.Select(pair => new
                    {
                        Edge = pair.Edge.ToString(), Style = pair.Border.LineStyle.ToString(),
                        Color = FormatBorderColor((int)pair.Border.Color), WidthPt = (int)pair.Border.LineWidth / 8d,
                        Art = target == "page" ? pair.Border.ArtStyle.ToString() : null,
                        ArtWidthPt = target == "page" ? pair.Border.ArtWidth : (int?)null
                    }).ToArray()
                }).ToArray());

            var partialPageRemoval = operation == "remove" && (scope == "firstpage" || scope == "allexceptfirstpage");
            if (partialPageRemoval && edgeTypes.Count != OuterBorderEdges.Length)
                throw new ArgumentException("Word dùng chung kiểu viền trong một section. Chỉ có thể ẩn toàn bộ viền cho trang đầu hoặc các trang còn lại.");

            ct.ThrowIfCancellationRequested();
            return EditBorderWithUndo(doc, "Gemini AI Viền Word", markChanged =>
            {
                foreach (var group in borders)
                {
                    if (partialPageRemoval)
                    {
                        if (scope == "firstpage") SetBorderValue(group.Collection.EnableFirstPageInSection, false, value => group.Collection.EnableFirstPageInSection = value, markChanged);
                        else SetBorderValue(group.Collection.EnableOtherPagesInSection, false, value => group.Collection.EnableOtherPagesInSection = value, markChanged);
                        continue;
                    }
                    foreach (var pair in group.Edges)
                    {
                        var border = pair.Border;
                        if (operation == "remove")
                        {
                            if (target == "page") SetBorderValue(border.ArtStyle, (Word.WdPageBorderArt)0, value => border.ArtStyle = value, markChanged);
                            SetBorderValue(border.LineStyle, Word.WdLineStyle.wdLineStyleNone, value => border.LineStyle = value, markChanged);
                            continue;
                        }
                        if (art.HasValue)
                        {
                            SetBorderValue(border.ArtStyle, art.Value, value => border.ArtStyle = value, markChanged);
                            if (spec.WidthPt.HasValue) SetBorderValue(border.ArtWidth, (int)spec.WidthPt.Value, value => border.ArtWidth = value, markChanged);
                        }
                        else
                        {
                            if (target == "page" && style.HasValue)
                                SetBorderValue(border.ArtStyle, (Word.WdPageBorderArt)0, value => border.ArtStyle = value, markChanged);
                            if (style.HasValue || border.LineStyle == Word.WdLineStyle.wdLineStyleNone)
                                SetBorderValue(border.LineStyle, style ?? Word.WdLineStyle.wdLineStyleSingle, value => border.LineStyle = value, markChanged);
                            if (width.HasValue) SetBorderValue(border.LineWidth, width.Value, value => border.LineWidth = value, markChanged);
                            if (color.HasValue) SetBorderValue(border.Color, color.Value, value => border.Color = value, markChanged);
                        }
                    }
                    if (operation == "remove") continue;
                    var collection = group.Collection;
                    if (target == "page")
                    {
                        SetBorderValue(collection.EnableFirstPageInSection, scope != "allexceptfirstpage", value => collection.EnableFirstPageInSection = value, markChanged);
                        SetBorderValue(collection.EnableOtherPagesInSection, scope != "firstpage", value => collection.EnableOtherPagesInSection = value, markChanged);
                    }
                    if (distanceFrom.HasValue) SetBorderValue(collection.DistanceFrom, distanceFrom.Value, value => collection.DistanceFrom = value, markChanged);
                    if (spec.DistanceTopPt.HasValue) SetBorderValue(collection.DistanceFromTop, spec.DistanceTopPt.Value, value => collection.DistanceFromTop = value, markChanged);
                    if (spec.DistanceBottomPt.HasValue) SetBorderValue(collection.DistanceFromBottom, spec.DistanceBottomPt.Value, value => collection.DistanceFromBottom = value, markChanged);
                    if (spec.DistanceLeftPt.HasValue) SetBorderValue(collection.DistanceFromLeft, spec.DistanceLeftPt.Value, value => collection.DistanceFromLeft = value, markChanged);
                    if (spec.DistanceRightPt.HasValue) SetBorderValue(collection.DistanceFromRight, spec.DistanceRightPt.Value, value => collection.DistanceFromRight = value, markChanged);
                }
                return OkWord("border", operation == "remove" ? "Đã xóa cạnh viền yêu cầu." : "Đã áp dụng viền Word.");
            });
        }

        private List<Word.Borders> ResolveBorderTargets(Word.Document doc, WordLayoutActionRequest request,
            WordBorderRequest spec, string target, string? scope)
        {
            Word.Range? selectedRange = null;
            if (request.BorderSelection is AgentSelection selection)
            {
                if (selection.Start == null || selection.End == null || selection.Start < doc.Content.Start ||
                    selection.End > doc.Content.End || selection.Start > selection.End)
                    throw new ArgumentException("Vùng Word đã chọn không còn hợp lệ.");
                selectedRange = doc.Range(selection.Start.Value, selection.End.Value);
            }
            switch (target)
            {
                case "page":
                    var sectionIndex = request.SectionIndex;
                    if (sectionIndex == null && scope != null && scope != "document")
                        sectionIndex = _app.Selection.Range.Sections[1].Index;
                    var sections = GetTargetSections(doc, sectionIndex, out var error);
                    if (error != null) throw new ArgumentException(error);
                    return sections.Select(section => section.Borders).ToList();
                case "paragraph":
                    if (!request.ParagraphIndex.HasValue && !request.EndParagraphIndex.HasValue)
                        return new List<Word.Borders> { (selectedRange ?? _app.Selection.Range).Paragraphs.Borders };
                    var first = request.ParagraphIndex ?? 0;
                    var last = request.EndParagraphIndex ?? first;
                    if (first < 1 || last < first || last > doc.Paragraphs.Count)
                        throw new ArgumentException("Phạm vi đoạn văn không hợp lệ.");
                    return new List<Word.Borders> { doc.Range(doc.Paragraphs[first].Range.Start, doc.Paragraphs[last].Range.End).Paragraphs.Borders };
                default:
                    if (spec.TableIndex < 1 || spec.TableIndex > doc.Tables.Count || spec.Row < 1 || spec.Column < 1 ||
                        spec.Row.HasValue != spec.Column.HasValue || target == "table" && spec.Row.HasValue)
                        throw new ArgumentException("Chỉ mục bảng hoặc tọa độ ô không hợp lệ.");
                    if (target == "cell" && !spec.Row.HasValue)
                    {
                        if (spec.TableIndex.HasValue)
                            throw new ArgumentException("Cần row và column khi chỉ định tableIndex cho ô.");
                        var selected = (selectedRange ?? _app.Selection.Range).Cells;
                        if (selected.Count == 0) throw new ArgumentException("Hãy chọn ô Word cần chỉnh viền.");
                        return Enumerable.Range(1, selected.Count).Select(index => selected[index].Borders).ToList();
                    }
                    var tables = (selectedRange ?? _app.Selection.Range).Tables;
                    if (!spec.TableIndex.HasValue && tables.Count == 0)
                        throw new ArgumentException("Hãy chọn bảng hoặc chỉ định tableIndex.");
                    var table = spec.TableIndex.HasValue ? doc.Tables[spec.TableIndex.Value] : tables[1];
                    return new List<Word.Borders>
                    {
                        target == "table" ? table.Borders : table.Cell(spec.Row!.Value, spec.Column!.Value).Borders
                    };
            }
        }

        private HostActionResult ApplyShapeOutline(Word.Document doc, WordBorderRequest spec, string operation, CancellationToken ct)
        {
            if (spec.Edges != null || spec.Scope != null || spec.Art != null || spec.DistanceFrom != null ||
                spec.DistanceTopPt.HasValue || spec.DistanceBottomPt.HasValue || spec.DistanceLeftPt.HasValue || spec.DistanceRightPt.HasValue)
                throw new ArgumentException("Đường viền hình dùng style, dashStyle, color và widthPt.");
            if (spec.ShapeIndex < 1 || spec.ShapeIndex > doc.Shapes.Count ||
                spec.WidthPt.HasValue && !(spec.WidthPt.Value > 0 && spec.WidthPt.Value <= float.MaxValue))
                throw new ArgumentException("shapeIndex hoặc widthPt không hợp lệ.");
            var style = ParseBorderEnum<Office.MsoLineStyle>(spec.Style, "msoLine");
            var dash = ParseBorderEnum<Office.MsoLineDashStyle>(spec.DashStyle, "msoLine");
            var color = ParseBorderColor(spec.Color);
            if (color == Word.WdColor.wdColorAutomatic) throw new ArgumentException("Màu viền hình phải là #RRGGBB.");
            var lines = new List<Word.LineFormat>();
            if (spec.ShapeIndex.HasValue)
            {
                object index = spec.ShapeIndex.Value;
                lines.Add(doc.Shapes.get_Item(ref index).Line);
            }
            else if (_app.Selection.InlineShapes.Count > 0)
            {
                var shapes = _app.Selection.InlineShapes;
                for (var index = 1; index <= shapes.Count; index++) lines.Add(shapes[index].Line);
            }
            else
            {
                var shapes = _app.Selection.ShapeRange;
                for (var index = 1; index <= shapes.Count; index++) lines.Add(shapes[index].Line);
            }
            if (lines.Count == 0) throw new ArgumentException("Hãy chọn hình hoặc chỉ định shapeIndex.");
            if (operation == "read")
                return OkWord("read_word_border", "Đã đọc đường viền hình.", lines.Select(line => new
                {
                    Visible = line.Visible.ToString(), Style = line.Style.ToString(),
                    DashStyle = line.DashStyle.ToString(), Color = FormatBorderColor(line.ForeColor.RGB), WidthPt = line.Weight
                }).ToArray());
            ct.ThrowIfCancellationRequested();
            return EditBorderWithUndo(doc, "Gemini AI Viền Hình Word", markChanged =>
            {
                foreach (var line in lines)
                {
                    SetBorderValue(line.Visible, operation == "remove" ? Office.MsoTriState.msoFalse : Office.MsoTriState.msoTrue,
                        value => line.Visible = value, markChanged);
                    if (operation == "remove") continue;
                    if (style.HasValue) SetBorderValue(line.Style, style.Value, value => line.Style = value, markChanged);
                    if (dash.HasValue) SetBorderValue(line.DashStyle, dash.Value, value => line.DashStyle = value, markChanged);
                    if (color.HasValue) SetBorderValue(line.ForeColor.RGB, (int)color.Value, value => line.ForeColor.RGB = value, markChanged);
                    if (spec.WidthPt.HasValue) SetBorderValue(line.Weight, (float)spec.WidthPt.Value, value => line.Weight = value, markChanged);
                }
                return OkWord("border", operation == "remove" ? "Đã ẩn đường viền hình." : "Đã áp dụng đường viền hình.");
            });
        }

        private HostActionResult EditBorderWithUndo(Word.Document doc, string title, Func<Action, HostActionResult> edit)
        {
            var changed = false;
            try
            {
                var result = ExecuteWithUndo(title, () => edit(() => changed = true));
                result.SupportsWordNativeUndo = changed;
                return result;
            }
            catch (COMException ex) when (changed)
            {
                try
                {
                    if (ReferenceEquals(_app.ActiveDocument, doc) && InvokeComWithRetry(() => doc.Undo(1)))
                        return FailWord("border", $"Word từ chối tổ hợp thông số viền. Đã hoàn tác thay đổi: {ex.Message}");
                }
                catch (COMException)
                {
                    // Word could not undo this record.
                }
                return FailWord("border", $"Word từ chối một phần thay đổi viền. Dùng Ctrl+Z để hoàn tác lượt này: {ex.Message}");
            }
        }

        private static void SetBorderValue<T>(T current, T requested, Action<T> set, Action markChanged)
        {
            if (EqualityComparer<T>.Default.Equals(current, requested)) return;
            set(requested);
            markChanged();
        }

        private static T? ParseBorderEnum<T>(string? value, string prefix) where T : struct, Enum
        {
            if (value == null) return null;
            var name = value.StartsWith(prefix, StringComparison.OrdinalIgnoreCase) ? value : prefix + value;
            if (Enum.TryParse<T>(name, true, out var result) && Enum.IsDefined(typeof(T), result) &&
                !name.EndsWith("Mixed", StringComparison.OrdinalIgnoreCase))
                return result;
            throw new ArgumentException($"'{value}' không phải giá trị {typeof(T).Name} được hỗ trợ.");
        }

        private static Word.WdColor? ParseBorderColor(string? value)
        {
            if (value == null) return null;
            if (value.Equals("automatic", StringComparison.OrdinalIgnoreCase)) return Word.WdColor.wdColorAutomatic;
            if (!Regex.IsMatch(value, @"\A#[0-9a-fA-F]{6}\z")) throw new ArgumentException("Màu viền phải ở dạng #RRGGBB.");
            return (Word.WdColor)ColorTranslator.ToOle(ColorTranslator.FromHtml(value));
        }

        private static string FormatBorderColor(int value) =>
            value == (int)Word.WdColor.wdColorAutomatic ? "automatic" :
            $"#{value & 255:X2}{(value >> 8) & 255:X2}{(value >> 16) & 255:X2}";

        public Task<HostActionResult> ExecuteWordReviewOrExportAsync(WordReviewActionRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordReviewActionRequest();
            var doc = _app.ActiveDocument;
            var action = (request.Action ?? "listComments").Trim();

            if (string.Equals(action, "listComments", StringComparison.OrdinalIgnoreCase))
            {
                var comments = new List<object>();
                var cCount = doc.Comments.Count;
                for (var i = 1; i <= cCount; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var c = doc.Comments[i];
                    comments.Add(new
                    {
                        index = i,
                        author = c.Author ?? string.Empty,
                        initials = c.Initial ?? string.Empty,
                        date = c.Date.ToString("o"),
                        text = NormalizeWordText(c.Range?.Text).Trim(),
                        scopeText = NormalizeWordText(c.Scope?.Text).Trim()
                    });
                }
                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "listComments",
                    Message = $"Tài liệu có {cCount} nhận xét (comments).",
                    Details = new { count = cCount, comments }
                };
            }

            if (string.Equals(action, "getTrackChanges", StringComparison.OrdinalIgnoreCase))
            {
                var revCount = doc.Revisions.Count;
                var cap = Math.Min(revCount, 100);
                var revisions = new List<object>();
                for (var i = 1; i <= cap; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    var rev = doc.Revisions[i];
                    revisions.Add(new
                    {
                        index = i,
                        author = rev.Author ?? string.Empty,
                        date = rev.Date.ToString("o"),
                        type = rev.Type.ToString(),
                        text = NormalizeWordText(rev.Range?.Text).Trim()
                    });
                }
                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "getTrackChanges",
                    Message = $"TrackChanges={(doc.TrackRevisions ? "ON" : "OFF")}, {revCount} thay đổi.",
                    Details = new { trackRevisions = doc.TrackRevisions, revisionCount = revCount, revisions }
                };
            }

            if (string.Equals(action, "saveDocument", StringComparison.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(request.OutputPath))
                {
                    if (string.IsNullOrWhiteSpace(doc.Path))
                    {
                        return FailWord("saveDocument", "Tài liệu chưa từng được lưu trên đĩa. Vui lòng truyền outputPath.");
                    }
                    InvokeComWithRetry(() => doc.Save());
                    return new HostActionResult
                    {
                        Success = true,
                        Host = "word",
                        Action = "saveDocument",
                        Message = $"Đã lưu tài liệu: {doc.FullName}",
                        Details = new { path = doc.FullName }
                    };
                }

                var pathCheck = WordPathGuard.ValidateSafeOutputPath(request.OutputPath, doc.Path, workspaceDirectory: null, ".docx", ".doc", ".rtf");
                if (!pathCheck.IsValid)
                {
                    return FailWord("saveDocument", pathCheck.Error ?? "Đường dẫn lưu không hợp lệ.");
                }
                if (File.Exists(pathCheck.FullPath) && !request.OverwriteExisting)
                {
                    return FailWord("saveDocument", $"File '{pathCheck.FullPath}' đã tồn tại. Đặt overwriteExisting=true để ghi đè.");
                }

                var parentDir = Path.GetDirectoryName(pathCheck.FullPath);
                if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                {
                    Directory.CreateDirectory(parentDir!);
                }

                var ext = Path.GetExtension(pathCheck.FullPath).ToLowerInvariant();
                var saveFormat = ext switch
                {
                    ".doc" => Word.WdSaveFormat.wdFormatDocument97,
                    ".rtf" => Word.WdSaveFormat.wdFormatRTF,
                    _ => Word.WdSaveFormat.wdFormatXMLDocument
                };
                object fileNameObj = pathCheck.FullPath;
                object fileFormatObj = saveFormat;
                InvokeComWithRetry(() => doc.SaveAs2(ref fileNameObj, ref fileFormatObj));
                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "saveDocument",
                    Message = $"Đã lưu tài liệu tại: {pathCheck.FullPath}",
                    Details = new { path = pathCheck.FullPath }
                };
            }

            if (string.Equals(action, "exportPdf", StringComparison.OrdinalIgnoreCase))
            {
                var pathCheck = WordPathGuard.ValidateSafeOutputPath(request.OutputPath, doc.Path, workspaceDirectory: null, ".pdf");
                if (!pathCheck.IsValid)
                {
                    return FailWord("exportPdf", pathCheck.Error ?? "Đường dẫn xuất PDF không hợp lệ.");
                }
                if (File.Exists(pathCheck.FullPath) && !request.OverwriteExisting)
                {
                    return FailWord("exportPdf", $"File PDF '{pathCheck.FullPath}' đã tồn tại. Đặt overwriteExisting=true để ghi đè.");
                }

                var parentDir = Path.GetDirectoryName(pathCheck.FullPath);
                if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                {
                    Directory.CreateDirectory(parentDir!);
                }

                InvokeComWithRetry(() => doc.ExportAsFixedFormat(pathCheck.FullPath, Word.WdExportFormat.wdExportFormatPDF));
                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "exportPdf",
                    Message = $"Đã xuất PDF thành công: {pathCheck.FullPath}",
                    Details = new { path = pathCheck.FullPath }
                };
            }

            return ExecuteWithUndo("Gemini AI Review Word", () =>
            {
                try
                {
                    switch (action.ToLowerInvariant())
                    {
                        case "addcomment":
                        {
                            if (string.IsNullOrWhiteSpace(request.Text))
                                return FailWord("addComment", "Cần truyền text cho nhận xét.");

                            var range = ResolveParagraphRangeOrSelection(doc, request.ParagraphIndex, null, out var rngErr);
                            if (rngErr != null) return FailWord("addComment", rngErr);

                            object commentText = CleanTextForWord(request.Text);
                            var comment = InvokeComWithRetry(() => doc.Comments.Add(range!, ref commentText));
                            if (!string.IsNullOrWhiteSpace(request.Author))
                            {
                                try { comment.Author = request.Author!.Trim(); } catch { }
                            }
                            return OkWord("addComment", "Đã thêm nhận xét vào tài liệu.");
                        }
                        case "deletecomment":
                        {
                            var count = doc.Comments.Count;
                            if (!request.CommentIndex.HasValue || request.CommentIndex.Value <= 0)
                            {
                                for (var i = count; i >= 1; i--)
                                {
                                    ct.ThrowIfCancellationRequested();
                                    doc.Comments[i].Delete();
                                }
                                return OkWord("deleteComment", $"Đã xóa toàn bộ {count} nhận xét.");
                            }

                            if (request.CommentIndex.Value > count)
                                return FailWord("deleteComment", $"CommentIndex {request.CommentIndex.Value} không hợp lệ (tài liệu có {count} nhận xét).");

                            InvokeComWithRetry(() => doc.Comments[request.CommentIndex.Value].Delete());
                            return OkWord("deleteComment", $"Đã xóa nhận xét #{request.CommentIndex.Value}.");
                        }
                        case "settrackchanges":
                        {
                            var enabled = request.Enabled ?? true;
                            doc.TrackRevisions = enabled;
                            return OkWord("setTrackChanges", $"Đã {(enabled ? "bật" : "tắt")} Track Changes.");
                        }
                        case "resolverevision":
                        {
                            var decision = (request.Decision ?? string.Empty).Trim().ToLowerInvariant();
                            if (decision != "accept" && decision != "reject")
                                return FailWord("resolveRevision", "Decision phải là 'accept' hoặc 'reject'.");

                            var revCount = doc.Revisions.Count;
                            if (request.RevisionIndex.HasValue && request.RevisionIndex.Value > 0)
                            {
                                if (request.RevisionIndex.Value > revCount)
                                    return FailWord("resolveRevision", $"RevisionIndex {request.RevisionIndex.Value} không hợp lệ (có {revCount} revision).");

                                var rev = doc.Revisions[request.RevisionIndex.Value];
                                if (decision == "accept") InvokeComWithRetry(() => rev.Accept());
                                else InvokeComWithRetry(() => rev.Reject());
                                return OkWord("resolveRevision", $"Đã {decision} revision #{request.RevisionIndex.Value}.");
                            }

                            if (revCount == 0)
                                return OkWord("resolveRevision", "Không có revision nào cần xử lý.");

                            if (decision == "accept") InvokeComWithRetry(() => doc.AcceptAllRevisions());
                            else InvokeComWithRetry(() => doc.RejectAllRevisions());
                            return OkWord("resolveRevision", $"Đã {decision} toàn bộ {revCount} revision.");
                        }
                        default:
                            return FailWord(action, $"Hành động review/export '{action}' không được hỗ trợ.");
                    }
                }
                catch (COMException ex)
                {
                    return FailWord(action, $"Lỗi Word COM khi thực hiện '{action}': {ex.Message}");
                }
            });
        }, ct);

        public Task<HostActionResult> RebuildFormattedDocumentAsync(byte[] docxBytes, CancellationToken ct = default) =>
            ExecuteScopedWordWriteAsync(new WordScopedWrite { Operation = WordWriteOperation.RebuildDocument, DocumentBytes = docxBytes }, null, null, ct);

        private HostActionResult RebuildEntireDocument(byte[]? docxBytes)
        {
            EnsureDocumentOpen();
            if (docxBytes == null || docxBytes.Length == 0)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Dữ liệu .docx rỗng." };
            }

            var doc = _app.ActiveDocument;

            var tmpDocx = OfficeRuntimeFiles.CreateTemporaryPath(".docx");
            HostActionResult? inserted = null;
            try
            {
                File.WriteAllBytes(tmpDocx, docxBytes);
                return ExecuteWithUndo("Gemini AI Dựng Văn Bản NĐ30 OpenXML", () =>
                {
                    doc.Content.Delete();
                    doc.Content.InsertFile(tmpDocx, Link: false, Attachment: false);
                    inserted = OkWord("rebuild_formatted_document", "Đã dựng lại tài liệu Word chuẩn Nghị định 30/2020/NĐ-CP.");
                    return inserted;
                });
            }
            catch (COMException) when (inserted != null)
            {
                inserted.WriteCheck = new AppliedWriteCheck
                {
                    Summary = "Word đã chèn nội dung, nhưng không xác minh được việc kết thúc nhóm hoàn tác. Hãy kiểm tra tài liệu trước khi chạy lại."
                };
                return inserted;
            }
            finally { TryDeleteFile(tmpDocx); }
        }

        public Task<HostActionResult> InsertDocxSectionAsync(WordInsertDocxSectionRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordInsertDocxSectionRequest();

            var doc = _app.ActiveDocument;
            var undo = _app.UndoRecord;
            InvokeComWithRetry(() => undo.StartCustomRecord("Gemini AI Chèn Giáo Án Word"));
            _app.ScreenUpdating = false;
            var prevPagination = true;
            try
            {
                prevPagination = doc.Application.Options.Pagination;
                doc.Application.Options.Pagination = false;
            }
            catch
            {
                // Pagination option unavailable in some Word states
            }
            var tmpDocx = OfficeRuntimeFiles.CreateTemporaryPath(".docx");

            try
            {
                var fontName = string.IsNullOrWhiteSpace(request.FontName) ? "Times New Roman" : request.FontName;
                var fontSize = request.FontSize > 0 ? request.FontSize : 14f;
                var rawLoc = (request.InsertLocation ?? "End").Trim();
                var insertAtEnd = !string.Equals(rawLoc, "Start", StringComparison.OrdinalIgnoreCase);

                Word.Range EndRange()
                {
                    var endPos = Math.Max(0, doc.Content.End - 1);
                    var r = doc.Range(endPos, endPos);
                    r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                    return r;
                }

                void ResetInsertionFormatting(Word.Range range)
                {
                    range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                    range.Font.Name = fontName;
                    range.Font.Size = fontSize;
                    range.Font.Bold = 0;
                    range.Font.Italic = 0;
                    range.Font.Color = Word.WdColor.wdColorAutomatic;
                }

                void AppendCenteredParagraph(string text, bool bold = false, string? hexColor = null)
                {
                    InvokeComWithRetry(() =>
                    {
                        var r = EndRange();
                        if (doc.Content.End > 1)
                        {
                            var lastParaText = doc.Paragraphs.Count > 0
                                ? (doc.Paragraphs.Last.Range.Text ?? string.Empty)
                                : "\r";
                            var lastParaIsEmpty = lastParaText == "\r" || lastParaText == "\n" || lastParaText == "\r\n";
                            if (!lastParaIsEmpty)
                            {
                                r.InsertParagraphAfter();
                                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                            }
                        }

                        r.Text = text;
                        r.Font.Name = fontName;
                        r.Font.Size = fontSize;
                        r.Font.Bold = bold ? 1 : 0;
                        r.Font.Italic = 0;
                        if (!string.IsNullOrWhiteSpace(hexColor))
                        {
                            ApplyFontColor(r.Font, hexColor!);
                        }
                        else
                        {
                            r.Font.Color = Word.WdColor.wdColorAutomatic;
                        }
                        r.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                        r.InsertParagraphAfter();

                        ResetInsertionFormatting(EndRange());
                    });
                }

                if (request.InsertSignatureOnly)
                {
                    AppendCenteredParagraph("KÍ DUYỆT CỦA TỔ CHUYÊN MÔN VÀ BAN GIÁM HIỆU", bold: true);
                    InvokeComWithRetry(() =>
                    {
                        var tblRange = EndRange();
                        var table = doc.Tables.Add(tblRange, 2, 2);
                        table.Borders.Enable = 0;
                        table.Range.Font.Name = fontName;
                        table.Range.Font.Size = fontSize;
                        table.Range.Font.Bold = 0;
                        table.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        var c11 = table.Cell(1, 1).Range;
                        c11.Text = "BAN GIÁM HIỆU KÍ";
                        c11.Font.Bold = 1;
                        c11.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        var c12 = table.Cell(1, 2).Range;
                        c12.Text = "TỔ CHUYÊN MÔN KÍ";
                        c12.Font.Bold = 1;
                        c12.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        var c21 = table.Cell(2, 1).Range;
                        c21.Text = string.Empty;
                        c21.Font.Bold = 0;
                        c21.ParagraphFormat.SpaceBefore = 24f;
                        c21.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        var c22 = table.Cell(2, 2).Range;
                        c22.Text = "GIÁO VIÊN";
                        c22.Font.Bold = 0;
                        c22.ParagraphFormat.SpaceBefore = 24f;
                        c22.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                        ResetInsertionFormatting(EndRange());
                    });
                    return new HostActionResult
                    {
                        Success = true,
                        Host = "word",
                        Action = "word_insert_docx_section",
                        Message = "Đã chèn khung kí duyệt cuối tuần vào Word."
                    };
                }

                string sourceDocxPath;
                if (!string.IsNullOrWhiteSpace(request.Base64Docx))
                {
                    var cleanB64 = Regex.Replace(request.Base64Docx!.Trim(), "^data:[^;]+;base64,", string.Empty, RegexOptions.IgnoreCase);
                    var docxBytes = Convert.FromBase64String(cleanB64);
                    if (!WordWriteContent.IsCleanDocx(docxBytes)) return WordWriteContent.Reject("word_insert_docx_section");
                    File.WriteAllBytes(tmpDocx, docxBytes);
                    sourceDocxPath = tmpDocx;
                }
                else if (!string.IsNullOrWhiteSpace(request.FilePath))
                {
                    var pathCheck = WordPathGuard.ValidateSafeInputPath(
                        request.FilePath,
                        GetActiveDocumentDirectory(doc),
                        null,
                        ".docx", ".doc");
                    if (!pathCheck.IsValid)
                    {
                        return FailWord("word_insert_docx_section", pathCheck.Error ?? "Đường dẫn tệp Word không hợp lệ.");
                    }
                    sourceDocxPath = pathCheck.FullPath;
                    if (string.Equals(Path.GetExtension(sourceDocxPath), ".docx", StringComparison.OrdinalIgnoreCase))
                    {
                        var sourceBytes = File.ReadAllBytes(sourceDocxPath);
                        if (!WordWriteContent.IsCleanDocx(sourceBytes)) return WordWriteContent.Reject("word_insert_docx_section");
                        File.WriteAllBytes(tmpDocx, sourceBytes);
                        sourceDocxPath = tmpDocx;
                    }
                }
                else
                {
                    return new HostActionResult { Success = false, Host = "word", Error = "Dữ liệu tệp Word bị trống (cần Base64Docx hoặc FilePath)." };
                }

                if (string.Equals(rawLoc, "Replace", StringComparison.OrdinalIgnoreCase))
                {
                    InvokeComWithRetry(() => doc.Content.Delete());
                }

                var div = string.IsNullOrWhiteSpace(request.DividerType)
                    ? (request.AddPageBreak ? "pageBreak" : "none")
                    : request.DividerType.Trim();

                if (insertAtEnd && doc.Content.End > 1)
                {
                    if (string.Equals(div, "period", StringComparison.OrdinalIgnoreCase))
                    {
                        AppendCenteredParagraph("---------------------------------------", bold: false, hexColor: "#475569");
                    }
                    else if (string.Equals(div, "day", StringComparison.OrdinalIgnoreCase))
                    {
                        AppendCenteredParagraph("________________________________________________________________________________", bold: true, hexColor: "#0f172a");
                    }
                    else if (string.Equals(div, "pageBreak", StringComparison.OrdinalIgnoreCase) ||
                             (request.AddPageBreak && (string.Equals(div, "none", StringComparison.OrdinalIgnoreCase) || string.Equals(div, "pageBreak", StringComparison.OrdinalIgnoreCase))))
                    {
                        InvokeComWithRetry(() =>
                        {
                            var br = EndRange();
                            br.InsertBreak(Word.WdBreakType.wdPageBreak);
                            ResetInsertionFormatting(EndRange());
                        });
                    }
                }

                Word.Range targetRange;
                if (string.Equals(rawLoc, "Start", StringComparison.OrdinalIgnoreCase))
                {
                    targetRange = doc.Range(0, 0);
                    if (!string.IsNullOrWhiteSpace(request.DayHeader))
                    {
                        targetRange = InvokeComWithRetry(() =>
                        {
                            var hdrRange = doc.Range(0, 0);
                            hdrRange.Text = request.DayHeader!.Trim() + "\r";
                            hdrRange.Font.Name = fontName;
                            hdrRange.Font.Size = fontSize;
                            hdrRange.Font.Bold = 1;
                            hdrRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                            var afterHdr = Math.Min(doc.Content.End, hdrRange.End);
                            var nextRange = doc.Range(afterHdr, afterHdr);
                            ResetInsertionFormatting(nextRange);
                            return nextRange;
                        });
                    }
                }
                else if (string.Equals(rawLoc, "Replace", StringComparison.OrdinalIgnoreCase))
                {
                    if (!string.IsNullOrWhiteSpace(request.DayHeader))
                    {
                        AppendCenteredParagraph(request.DayHeader!.Trim(), bold: true);
                        targetRange = EndRange();
                    }
                    else
                    {
                        targetRange = doc.Content;
                    }
                }
                else
                {
                    if (!string.IsNullOrWhiteSpace(request.DayHeader))
                    {
                        AppendCenteredParagraph(request.DayHeader!.Trim(), bold: true);
                    }
                    targetRange = EndRange();
                    InvokeComWithRetry(() => ResetInsertionFormatting(targetRange));
                }

                var documentEndBeforeInsert = doc.Content.End;
                var shapeCountBeforeInsert = doc.Shapes.Count;
                var insertionStart = targetRange.Start;
                var replacedLength = Math.Min(targetRange.End, documentEndBeforeInsert - 1) - insertionStart;
                InvokeComWithRetry(() => targetRange.InsertFile(sourceDocxPath, Link: false, Attachment: false));

                var insertedLength = doc.Content.End - documentEndBeforeInsert + Math.Max(0, replacedLength);
                if (insertedLength <= 0)
                {
                    return FailWord("word_insert_docx_section", $"Word không ghi nhận nội dung mới trong tài liệu {doc.Name}.");
                }

                var insertedRange = doc.Range(insertionStart, Math.Min(doc.Content.End, insertionStart + insertedLength));
                var insertedText = insertedRange.Text ?? string.Empty;
                if (!insertedText.Any(c => !char.IsWhiteSpace(c) && !char.IsControl(c)) &&
                    insertedRange.InlineShapes.Count == 0 && insertedRange.Tables.Count == 0 &&
                    doc.Shapes.Count <= shapeCountBeforeInsert)
                {
                    return FailWord("word_insert_docx_section", $"Word chỉ ghi nhận vùng trống trong tài liệu {doc.Name}.");
                }

                InvokeComWithRetry(() =>
                {
                    if (insertAtEnd)
                    {
                        ResetInsertionFormatting(EndRange());
                    }
                });

                return new HostActionResult
                {
                    Success = true,
                    Host = "word",
                    Action = "word_insert_docx_section",
                    Message = "Đã chèn giáo án thành công vào tài liệu Word.",
                    Details = new { documentName = doc.Name }
                };
            }
            finally
            {
                try { doc.Application.Options.Pagination = prevPagination; } catch { }
                try { _app.ScreenUpdating = true; } catch { }
                try { undo.EndCustomRecord(); } catch { }
                TryDeleteFile(tmpDocx);
            }
        }, ct);

        public Task<HostActionResult> InsertImageAsync(string base64Image, string? altTextTitle = null, CancellationToken ct = default) =>
            InsertImageWithOptionsAsync(new WordInsertImageRequest
            {
                Base64Image = base64Image,
                AltTextTitle = altTextTitle
            }, ct);

        public Task<HostActionResult> InsertImageWithOptionsAsync(WordInsertImageRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordInsertImageRequest();
            var doc = _app.ActiveDocument;

            return ExecuteWithUndo("Gemini AI Chèn Hình Ảnh", () =>
            {
                var wrapRaw = string.IsNullOrWhiteSpace(request.WrapType) ? "inline" : request.WrapType.Trim();
                if (!TryParseWrapType(wrapRaw, out var targetWrap))
                {
                    return FailWord("insertImage", $"WrapType '{request.WrapType}' không hợp lệ (inline, square, tight, topBottom, behind, inFront).");
                }

                string imgPath;
                string? tempImgPath = null;

                if (!string.IsNullOrWhiteSpace(request.ImagePath))
                {
                    var pathCheck = WordPathGuard.ValidateSafeInputPath(
                        request.ImagePath,
                        GetActiveDocumentDirectory(doc),
                        null,
                        ".png", ".jpg", ".jpeg", ".bmp", ".gif");
                    if (!pathCheck.IsValid)
                    {
                        return FailWord("insertImage", pathCheck.Error ?? "Đường dẫn ảnh không hợp lệ.");
                    }
                    imgPath = pathCheck.FullPath;
                }
                else if (!string.IsNullOrWhiteSpace(request.Base64Image))
                {
                    var rawB64 = request.Base64Image!.Trim();
                    var cleanB64 = Regex.Replace(rawB64, "^data:[^;]+;base64,", string.Empty, RegexOptions.IgnoreCase);
                    byte[] imgBytes;
                    try
                    {
                        imgBytes = Convert.FromBase64String(cleanB64);
                    }
                    catch (FormatException ex)
                    {
                        return FailWord("insertImage", $"Dữ liệu ảnh base64 không hợp lệ: {ex.Message}");
                    }

                    var ext = DetectImageExtensionFromDataUri(rawB64);
                    tempImgPath = OfficeRuntimeFiles.CreateTemporaryPath(ext);
                    File.WriteAllBytes(tempImgPath, imgBytes);
                    imgPath = tempImgPath;
                }
                else
                {
                    return FailWord("insertImage", "Cần truyền Base64Image hoặc ImagePath.");
                }

                try
                {
                    Word.Range? range;
                    if (request.ParagraphIndex.HasValue)
                    {
                        range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                        if (rngErr != null) return FailWord("insertImage", rngErr);
                    }
                    else
                    {
                        range = _app.Selection.Range.Duplicate;
                    }

                    var inlineShape = InvokeComWithRetry(() =>
                        doc.InlineShapes.AddPicture(imgPath, LinkToFile: false, SaveWithDocument: true, Range: range!));

                    inlineShape.LockAspectRatio = request.LockAspectRatio
                        ? Office.MsoTriState.msoTrue
                        : Office.MsoTriState.msoFalse;

                    if (request.WidthCm.HasValue && request.WidthCm.Value > 0)
                    {
                        inlineShape.Width = _app.CentimetersToPoints((float)request.WidthCm.Value);
                    }
                    if (request.HeightCm.HasValue && request.HeightCm.Value > 0)
                    {
                        inlineShape.Height = _app.CentimetersToPoints((float)request.HeightCm.Value);
                    }
                    if (!string.IsNullOrWhiteSpace(request.AltTextTitle))
                    {
                        inlineShape.AlternativeText = request.AltTextTitle!.Trim();
                    }

                    if (targetWrap == Word.WdWrapType.wdWrapInline)
                    {
                        if (!string.IsNullOrWhiteSpace(request.Align))
                        {
                            ApplyAlignment(inlineShape.Range.ParagraphFormat, request.Align!);
                        }
                    }
                    else
                    {
                        var shape = InvokeComWithRetry(() => inlineShape.ConvertToShape());
                        shape.WrapFormat.Type = targetWrap;
                    }

                    return OkWord("insertImage", "Đã chèn hình ảnh vào Word.");
                }
                catch (COMException ex)
                {
                    return FailWord("insertImage", $"Lỗi Word COM khi chèn ảnh: {ex.Message}");
                }
                finally
                {
                    if (!string.IsNullOrEmpty(tempImgPath))
                    {
                        TryDeleteFile(tempImgPath!);
                    }
                }
            });
        }, ct);

        public Task<HostActionResult> InsertChartAsync(WordChartRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordChartRequest();
            if (request.Series == null || request.Series.Count == 0)
            {
                return FailWord("insertChart", "Cần ít nhất một chuỗi dữ liệu (Series) để tạo biểu đồ.");
            }
            if (!TryParseChartType(request.ChartType, out var chartType))
            {
                return FailWord("insertChart", $"ChartType '{request.ChartType}' không hợp lệ (column, bar, line, pie, area, scatter, doughnut).");
            }

            var doc = _app.ActiveDocument;
            return ExecuteWithUndo("Gemini AI Chèn Biểu Đồ Word", () =>
            {
                var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                if (rngErr != null) return FailWord("insertChart", rngErr);

                Word.InlineShape? inlineShape = null;
                Word.Chart? chart = null;
                Word.ChartData? cd = null;
                dynamic? wb = null;
                dynamic? xlApp = null;
                dynamic? worksheets = null;
                dynamic? ws = null;
                dynamic? cells = null;
                dynamic? writeRange = null;
                dynamic? listObjects = null;
                dynamic? tableObj = null;
                dynamic? tableRange = null;

                try
                {
                    object rangeObj = range!;
                    object missing = Type.Missing;
                    inlineShape = InvokeComWithRetry(() => doc.InlineShapes.AddChart2(-1, chartType, ref rangeObj, ref missing));

                    if (request.WidthCm.HasValue && request.WidthCm.Value > 0)
                    {
                        inlineShape.Width = _app.CentimetersToPoints((float)request.WidthCm.Value);
                    }
                    if (request.HeightCm.HasValue && request.HeightCm.Value > 0)
                    {
                        inlineShape.Height = _app.CentimetersToPoints((float)request.HeightCm.Value);
                    }

                    chart = inlineShape.Chart;
                    if (!string.IsNullOrWhiteSpace(request.Title))
                    {
                        chart.HasTitle = true;
                        chart.ChartTitle.Text = request.Title!.Trim();
                    }
                    else
                    {
                        chart.HasTitle = false;
                    }
                    chart.HasLegend = request.ShowLegend;

                    cd = chart.ChartData;
                    InvokeComWithRetry(() => cd.Activate());
                    wb = cd.Workbook;
                    xlApp = wb.Application;
                    try
                    {
                        xlApp.Visible = false;
                        xlApp.DisplayAlerts = false;
                    }
                    catch
                    {
                        // Ignore if Excel host properties are restricted
                    }

                    worksheets = wb.Worksheets;
                    ws = worksheets[1];
                    cells = ws.Cells;
                    cells.Clear();

                    var seriesCount = request.Series.Count;
                    var maxValues = 0;
                    foreach (var s in request.Series)
                    {
                        if (s.Values != null && s.Values.Count > maxValues)
                        {
                            maxValues = s.Values.Count;
                        }
                    }

                    var catCount = request.Categories?.Count ?? 0;
                    var rowCount = Math.Max(1, Math.Max(catCount, maxValues));
                    var totalRows = rowCount + 1;
                    var totalCols = seriesCount + 1;

                    var grid = new object[totalRows, totalCols];
                    grid[0, 0] = string.IsNullOrWhiteSpace(request.CategoryAxisTitle) ? "Danh mục" : request.CategoryAxisTitle!.Trim();
                    for (var c = 0; c < seriesCount; c++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var sName = string.IsNullOrWhiteSpace(request.Series[c].Name)
                            ? $"Chuỗi {c + 1}"
                            : request.Series[c].Name.Trim();
                        grid[0, c + 1] = sName;
                    }

                    for (var r = 0; r < rowCount; r++)
                    {
                        ct.ThrowIfCancellationRequested();
                        var catLabel = request.Categories != null && r < request.Categories.Count && !string.IsNullOrWhiteSpace(request.Categories[r])
                            ? request.Categories[r]
                            : $"Mục {r + 1}";
                        grid[r + 1, 0] = catLabel;

                        for (var c = 0; c < seriesCount; c++)
                        {
                            var vals = request.Series[c].Values;
                            grid[r + 1, c + 1] = (vals != null && r < vals.Count) ? vals[r] : 0d;
                        }
                    }

                    var lastCol = ColumnIndexToLetters(totalCols);
                    var addr = $"A1:{lastCol}{totalRows}";
                    writeRange = ws.Range[addr];
                    writeRange.Value2 = grid;

                    listObjects = ws.ListObjects;
                    if ((int)listObjects.Count > 0)
                    {
                        tableObj = listObjects[1];
                        tableRange = ws.Range[addr];
                        tableObj.Resize(tableRange);
                    }

                    var sheetName = (string)ws.Name;
                    var sourceRange = $"='{sheetName.Replace("'", "''")}'!$A$1:${lastCol}${totalRows}";
                    chart.SetSourceData(sourceRange, Type.Missing);
                    chart.Refresh();

                    if (request.ShowDataLabels)
                    {
                        try { chart.ApplyDataLabels(Word.XlDataLabelsType.xlDataLabelsShowValue); } catch { }
                    }

                    var supportsAxes = chartType == Office.XlChartType.xlColumnClustered
                        || chartType == Office.XlChartType.xlBarClustered
                        || chartType == Office.XlChartType.xlLine
                        || chartType == Office.XlChartType.xlArea
                        || chartType == Office.XlChartType.xlXYScatter;

                    if (supportsAxes)
                    {
                        if (!string.IsNullOrWhiteSpace(request.CategoryAxisTitle))
                        {
                            try
                            {
                                var catAxis = (Word.Axis)chart.Axes(Word.XlAxisType.xlCategory, Word.XlAxisGroup.xlPrimary);
                                catAxis.HasTitle = true;
                                catAxis.AxisTitle.Text = request.CategoryAxisTitle!.Trim();
                            }
                            catch { }
                        }
                        if (!string.IsNullOrWhiteSpace(request.ValueAxisTitle))
                        {
                            try
                            {
                                var valAxis = (Word.Axis)chart.Axes(Word.XlAxisType.xlValue, Word.XlAxisGroup.xlPrimary);
                                valAxis.HasTitle = true;
                                valAxis.AxisTitle.Text = request.ValueAxisTitle!.Trim();
                            }
                            catch { }
                        }
                    }

                    return OkWord("insertChart", $"Đã chèn biểu đồ '{request.ChartType}' ({seriesCount} chuỗi, {rowCount} mục).");
                }
                catch (COMException ex)
                {
                    return FailWord("insertChart", $"Lỗi Word/Excel COM khi chèn biểu đồ: {ex.Message}");
                }
                finally
                {
                    try
                    {
                        ReleaseComSafe((object?)tableRange);
                        ReleaseComSafe((object?)tableObj);
                        ReleaseComSafe((object?)listObjects);
                        ReleaseComSafe((object?)writeRange);
                        ReleaseComSafe((object?)cells);
                        ReleaseComSafe((object?)ws);
                        ReleaseComSafe((object?)worksheets);

                        object? wbObj = wb;
                        if (wbObj != null)
                        {
                            try { wb!.Close(true); } catch { }
                            ReleaseComSafe(wbObj);
                        }

                        ReleaseComSafe(cd);
                        ReleaseComSafe(chart);
                        ReleaseComSafe(inlineShape);

                        object? xlAppObj = xlApp;
                        if (xlAppObj != null)
                        {
                            try
                            {
                                dynamic xlWorkbooks = xlApp!.Workbooks;
                                var wbCount = (int)xlWorkbooks.Count;
                                ReleaseComSafe((object?)xlWorkbooks);
                                if (!(bool)xlApp.Visible && wbCount == 0)
                                {
                                    xlApp.Quit();
                                }
                            }
                            catch { }
                            ReleaseComSafe(xlAppObj);
                        }
                    }
                    catch
                    {
                        // Cleanup must never throw
                    }

                    GC.Collect();
                    GC.WaitForPendingFinalizers();
                }
            });
        }, ct);

        public Task<HostActionResult> InsertSmartArtAsync(WordSmartArtRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordSmartArtRequest();
            var doc = _app.ActiveDocument;

            return ExecuteWithUndo("Gemini AI Chèn SmartArt", () =>
            {
                var layout = FindSmartArtLayout(request.Layout);
                if (layout == null)
                {
                    return FailWord("insertSmartArt", $"Không tìm thấy SmartArt layout '{request.Layout}' trong Word.");
                }

                var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                if (rngErr != null) return FailWord("insertSmartArt", rngErr);

                try
                {
                    if (!string.IsNullOrWhiteSpace(request.Title))
                    {
                        var titleStart = range!.Start;
                        range.Text = CleanTextForWord(request.Title!.Trim()) + "\r";
                        var titleRange = doc.Range(titleStart, range.End);
                        titleRange.Font.Bold = 1;
                        range.SetRange(titleRange.End, titleRange.End);
                        range.Font.Bold = 0;
                    }

                    object rangeObj = range!;
                    var inlineShape = InvokeComWithRetry(() => doc.InlineShapes.AddSmartArt(layout, ref rangeObj));

                    if (request.WidthCm.HasValue && request.WidthCm.Value > 0)
                    {
                        inlineShape.Width = _app.CentimetersToPoints((float)request.WidthCm.Value);
                    }
                    if (request.HeightCm.HasValue && request.HeightCm.Value > 0)
                    {
                        inlineShape.Height = _app.CentimetersToPoints((float)request.HeightCm.Value);
                    }

                    var sa = inlineShape.SmartArt;
                    while (sa.AllNodes.Count > 1)
                    {
                        sa.AllNodes[sa.AllNodes.Count].Delete();
                    }

                    var roots = BuildSmartArtTree(request.Nodes);
                    if (roots.Count > 0)
                    {
                        void PopulateChildren(Office.SmartArtNode parentComNode, List<SmartArtTreeItem> children)
                        {
                            Office.SmartArtNode? prevSibling = null;
                            for (var i = 0; i < children.Count; i++)
                            {
                                ct.ThrowIfCancellationRequested();
                                var childComNode = i == 0
                                    ? parentComNode.AddNode(Office.MsoSmartArtNodePosition.msoSmartArtNodeBelow)
                                    : prevSibling!.AddNode(Office.MsoSmartArtNodePosition.msoSmartArtNodeAfter);
                                childComNode.TextFrame2.TextRange.Text = children[i].Label;
                                if (children[i].Children.Count > 0)
                                {
                                    PopulateChildren(childComNode, children[i].Children);
                                }
                                prevSibling = childComNode;
                            }
                        }

                        var prevRoot = sa.AllNodes[1];
                        prevRoot.TextFrame2.TextRange.Text = roots[0].Label;
                        if (roots[0].Children.Count > 0)
                        {
                            PopulateChildren(prevRoot, roots[0].Children);
                        }

                        for (var r = 1; r < roots.Count; r++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var nextRoot = prevRoot.AddNode(Office.MsoSmartArtNodePosition.msoSmartArtNodeAfter);
                            nextRoot.TextFrame2.TextRange.Text = roots[r].Label;
                            if (roots[r].Children.Count > 0)
                            {
                                PopulateChildren(nextRoot, roots[r].Children);
                            }
                            prevRoot = nextRoot;
                        }
                    }

                    return OkWord("insertSmartArt", $"Đã chèn SmartArt ({layout.Name}) với {sa.AllNodes.Count} nút.");
                }
                catch (COMException ex)
                {
                    return FailWord("insertSmartArt", $"Lỗi Word COM khi chèn SmartArt: {ex.Message}");
                }
            });
        }, ct);

        public Task<HostActionResult> InsertShapeAsync(WordShapeRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordShapeRequest();
            var doc = _app.ActiveDocument;

            return ExecuteWithUndo("Gemini AI Chèn Hình Khối", () =>
            {
                var kind = (request.ShapeType ?? "rectangle").Trim().ToLowerInvariant();
                var wrapRaw = string.IsNullOrWhiteSpace(request.WrapType) ? "inFront" : request.WrapType.Trim();
                if (!TryParseWrapType(wrapRaw, out var wrapType))
                {
                    return FailWord("insertShape", $"WrapType '{request.WrapType}' không hợp lệ.");
                }
                if (wrapType == Word.WdWrapType.wdWrapInline)
                {
                    wrapType = Word.WdWrapType.wdWrapFront;
                }

                var anchorRange = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                if (rngErr != null) return FailWord("insertShape", rngErr);

                var left = _app.CentimetersToPoints((float)(request.LeftCm ?? 3.0));
                var top = _app.CentimetersToPoints((float)(request.TopCm ?? 3.0));
                var width = _app.CentimetersToPoints((float)(request.WidthCm ?? 5.0));
                var height = _app.CentimetersToPoints((float)(request.HeightCm ?? 2.5));

                try
                {
                    object anchorObj = anchorRange!;
                    Word.Shape shape;
                    var isLineLike = kind == "line" || kind == "connector";

                    if (kind == "textbox" || kind == "text_box")
                    {
                        shape = InvokeComWithRetry(() => doc.Shapes.AddTextbox(
                            Office.MsoTextOrientation.msoTextOrientationHorizontal,
                            left, top, width, height, ref anchorObj));
                    }
                    else if (isLineLike)
                    {
                        var endLeft = _app.CentimetersToPoints((float)(request.EndLeftCm ?? ((request.LeftCm ?? 3.0) + (request.WidthCm ?? 5.0))));
                        var endTop = _app.CentimetersToPoints((float)(request.EndTopCm ?? (request.TopCm ?? 3.0)));
                        shape = kind == "connector"
                            ? InvokeComWithRetry(() => doc.Shapes.AddConnector(
                                Office.MsoConnectorType.msoConnectorStraight,
                                left, top, endLeft, endTop))
                            : InvokeComWithRetry(() => doc.Shapes.AddLine(
                                left, top, endLeft, endTop, ref anchorObj));
                    }
                    else
                    {
                        if (!TryParseAutoShapeType(kind, out var autoShapeType))
                        {
                            return FailWord("insertShape", $"ShapeType '{request.ShapeType}' không được hỗ trợ.");
                        }
                        shape = InvokeComWithRetry(() => doc.Shapes.AddShape(
                            (int)autoShapeType, left, top, width, height, ref anchorObj));
                    }

                    if (!isLineLike)
                    {
                        var hasText = !string.IsNullOrWhiteSpace(request.Text);
                        if (hasText)
                        {
                            shape.TextFrame.TextRange.Text = CleanTextForWord(request.Text);
                        }
                        if (hasText || request.FontSize.HasValue || !string.IsNullOrWhiteSpace(request.FontColorHex) || !string.IsNullOrWhiteSpace(request.Align))
                        {
                            var tfRange = shape.TextFrame.TextRange;
                            tfRange.Font.Name = "Times New Roman";
                            if (request.FontSize.HasValue && request.FontSize.Value > 0)
                            {
                                tfRange.Font.Size = (float)request.FontSize.Value;
                            }
                            if (!string.IsNullOrWhiteSpace(request.FontColorHex))
                            {
                                ApplyFontColor(tfRange.Font, request.FontColorHex!);
                            }
                            if (!string.IsNullOrWhiteSpace(request.Align))
                            {
                                ApplyAlignment(tfRange.ParagraphFormat, request.Align!);
                            }
                        }

                        if (!string.IsNullOrWhiteSpace(request.FillHex))
                        {
                            var fillTrim = request.FillHex!.Trim();
                            if (string.Equals(fillTrim, "none", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(fillTrim, "transparent", StringComparison.OrdinalIgnoreCase))
                            {
                                shape.Fill.Visible = Office.MsoTriState.msoFalse;
                            }
                            else
                            {
                                shape.Fill.Visible = Office.MsoTriState.msoTrue;
                                shape.Fill.ForeColor.RGB = ToOleRgb(fillTrim, Color.White);
                            }
                        }
                    }

                    if (!string.IsNullOrWhiteSpace(request.LineHex))
                    {
                        var lineTrim = request.LineHex!.Trim();
                        if (string.Equals(lineTrim, "none", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(lineTrim, "transparent", StringComparison.OrdinalIgnoreCase))
                        {
                            shape.Line.Visible = Office.MsoTriState.msoFalse;
                        }
                        else
                        {
                            shape.Line.Visible = Office.MsoTriState.msoTrue;
                            shape.Line.ForeColor.RGB = ToOleRgb(lineTrim, Color.Black);
                        }
                    }

                    shape.WrapFormat.Type = wrapType;
                    return OkWord("insertShape", $"Đã chèn hình khối '{request.ShapeType}'.");
                }
                catch (COMException ex)
                {
                    return FailWord("insertShape", $"Lỗi Word COM khi chèn hình khối: {ex.Message}");
                }
            });
        }, ct);

        public Task<HostActionResult> ManageWordShapesAsync(WordManageShapesRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordManageShapesRequest();
            var doc = _app.ActiveDocument;
            var action = (request.Action ?? "list").Trim();

            if (string.Equals(action, "list", StringComparison.OrdinalIgnoreCase))
            {
                var shapeCount = SafeCount(() => doc.Shapes.Count);
                var inlineShapeCount = SafeCount(() => doc.InlineShapes.Count);
                var shapes = ReadWordShapesSafe(doc, ct);
                var inlineShapes = ReadWordInlineShapesSafe(doc, ct);
                return OkWord(
                    "manageWordShapes",
                    $"Tài liệu hiện có {shapeCount} Shape và {inlineShapeCount} InlineShape.",
                    new
                    {
                        shapeCount,
                        inlineShapeCount,
                        returnedCount = shapes.Count,
                        shapes,
                        returnedInlineCount = inlineShapes.Count,
                        inlineShapes
                    });
            }

            if (string.Equals(action, "readsmartart", StringComparison.OrdinalIgnoreCase))
            {
                try
                {
                    return ExecuteReadSmartArt(doc, request, ct);
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (COMException ex)
                {
                    return FailWord("manageWordShapes", $"Lỗi Word COM khi thực hiện '{action}': {ex.Message}");
                }
                catch (Exception ex)
                {
                    return FailWord("manageWordShapes", $"Lỗi khi thực hiện '{action}': {ex.Message}");
                }
            }

            return ExecuteWithUndo("Gemini AI Chỉnh sửa Shapes", () =>
            {
                try
                {
                    switch (action.ToLowerInvariant())
                    {
                        case "update":
                            return ExecuteUpdateWordShapes(doc, request, ct);
                        case "repositionbatch":
                            return ExecuteRepositionBatchShapes(doc, request, ct);
                        case "reflowtopage":
                            return ExecuteReflowShapesToPage(doc, request, ct);
                        case "delete":
                            return ExecuteDeleteWordShapes(doc, request, ct);
                        case "connect":
                            return ExecuteConnectWordShapes(doc, request, ct);
                        case "updatesmartartnode":
                            return ExecuteUpdateSmartArtNode(doc, request, ct);
                        case "addsmartartnode":
                            return ExecuteAddSmartArtNode(doc, request, ct);
                        case "deletesmartartnode":
                            return ExecuteDeleteSmartArtNode(doc, request, ct);
                        default:
                            return FailWord("manageWordShapes", $"Action '{action}' không hợp lệ cho manage_word_shapes.");
                    }
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (COMException ex)
                {
                    return FailWord("manageWordShapes", $"Lỗi Word COM khi thực hiện '{action}': {ex.Message}");
                }
                catch (Exception ex)
                {
                    return FailWord("manageWordShapes", $"Lỗi khi thực hiện '{action}': {ex.Message}");
                }
            });
        }, ct);

        private HostActionResult ExecuteUpdateWordShapes(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            var updatedNames = new List<string>();
            var touchedShapes = new HashSet<Word.Shape>();
            try
            {
                if (request.Updates != null && request.Updates.Count > 0)
                {
                    foreach (var item in request.Updates)
                    {
                        ct.ThrowIfCancellationRequested();
                        if (item == null) continue;
                        var shape = ResolveShapeForEdit(doc, item.ShapeIndex, item.ShapeName, touchedShapes, out var err);
                        if (shape == null) return FailWord("manageWordShapes", err!);
                        touchedShapes.Add(shape);
                        ApplyShapeUpdateItem(shape, item);
                        updatedNames.Add(SafeGet(() => shape.Name, $"#{item.ShapeIndex}"));
                    }

                    return OkWord(
                        "manageWordShapes",
                        $"Đã cập nhật {updatedNames.Count} Shape.",
                        new { updatedCount = updatedNames.Count, updatedShapes = updatedNames });
                }

                if (!request.ShapeIndex.HasValue && string.IsNullOrWhiteSpace(request.ShapeName))
                {
                    return FailWord("manageWordShapes", "Cần truyền shapeIndex, shapeName hoặc danh sách updates cho action 'update'.");
                }

                var target = ResolveShapeForEdit(doc, request.ShapeIndex, request.ShapeName, touchedShapes, out var resolveErr);
                if (target == null) return FailWord("manageWordShapes", resolveErr!);
                touchedShapes.Add(target);

                var singleItem = new WordShapeUpdateItem
                {
                    ShapeIndex = request.ShapeIndex,
                    ShapeName = request.ShapeName,
                    Text = request.Text,
                    LeftCm = request.LeftCm,
                    TopCm = request.TopCm,
                    WidthCm = request.WidthCm,
                    HeightCm = request.HeightCm,
                    FillHex = request.FillHex,
                    LineHex = request.LineHex,
                    FontColorHex = request.FontColorHex,
                    FontSize = request.FontSize
                };
                ApplyShapeUpdateItem(target, singleItem);
                var targetName = SafeGet(() => target.Name, request.ShapeName ?? $"#{request.ShapeIndex}");
                return OkWord(
                    "manageWordShapes",
                    $"Đã cập nhật Shape '{targetName}'.",
                    new { updatedCount = 1, updatedShapes = new[] { targetName } });
            }
            finally
            {
                foreach (var s in touchedShapes)
                {
                    ReleaseComSafe(s);
                }
            }
        }

        private HostActionResult ExecuteRepositionBatchShapes(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            var hasUpdates = request.Updates != null && request.Updates.Count > 0;
            var hasDelta = request.DeltaXCm.HasValue || request.DeltaYCm.HasValue;
            if (!hasUpdates && !hasDelta)
            {
                return FailWord("manageWordShapes", "Cần truyền updates hoặc deltaXCm/deltaYCm cho action 'repositionBatch'.");
            }

            var touched = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var touchedShapes = new HashSet<Word.Shape>();
            var operationCount = 0;

            try
            {
                if (hasUpdates)
                {
                    foreach (var item in request.Updates!)
                    {
                        ct.ThrowIfCancellationRequested();
                        if (item == null) continue;
                        var shape = ResolveShapeForEdit(doc, item.ShapeIndex, item.ShapeName, touchedShapes, out var err);
                        if (shape == null) return FailWord("manageWordShapes", err!);
                        touchedShapes.Add(shape);
                        ApplyShapeUpdateItem(shape, item);
                        touched.Add(SafeGet(() => shape.Name, $"#{item.ShapeIndex}"));
                        operationCount++;
                    }
                }

                if (hasDelta)
                {
                    var targetIndices = ResolveTopLevelShapeIndices(doc, request.ShapeIndices, request.ShapeIndex, request.ShapeName, defaultToAll: true, out var err);
                    if (err != null) return FailWord("manageWordShapes", err);

                    var dxPts = request.DeltaXCm.HasValue ? _app.CentimetersToPoints((float)request.DeltaXCm.Value) : 0f;
                    var dyPts = request.DeltaYCm.HasValue ? _app.CentimetersToPoints((float)request.DeltaYCm.Value) : 0f;

                    foreach (var idx in targetIndices)
                    {
                        ct.ThrowIfCancellationRequested();
                        var shape = doc.Shapes[idx];
                        touchedShapes.Add(shape);
                        InvokeComWithRetry(() =>
                        {
                            if (dxPts != 0f)
                            {
                                try
                                {
                                    var curLeft = shape.Left;
                                    // Word alignment constants (e.g. wdShapeCenter = -999995) are < -900000; skip direct addition to avoid COM error
                                    if (curLeft > -900000f)
                                    {
                                        shape.Left = curLeft + dxPts;
                                    }
                                }
                                catch { }
                            }
                            if (dyPts != 0f)
                            {
                                try
                                {
                                    var curTop = shape.Top;
                                    if (curTop > -900000f)
                                    {
                                        shape.Top = curTop + dyPts;
                                    }
                                }
                                catch { }
                            }
                        });
                        touched.Add(SafeGet(() => shape.Name, $"#{idx}"));
                        operationCount++;
                    }
                }

                return OkWord(
                    "manageWordShapes",
                    $"Đã cập nhật/dịch chuyển {touched.Count} Shape ({operationCount} thao tác).",
                    new { updatedCount = touched.Count, updatedShapes = touched.ToList() });
            }
            finally
            {
                foreach (var s in touchedShapes)
                {
                    ReleaseComSafe(s);
                }
            }
        }

        private HostActionResult ExecuteReflowShapesToPage(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            var targetIndices = ResolveTopLevelShapeIndices(doc, request.ShapeIndices, request.ShapeIndex, request.ShapeName, defaultToAll: true, out var err);
            if (err != null) return FailWord("manageWordShapes", err);
            if (targetIndices.Count == 0)
            {
                return FailWord("manageWordShapes", "Tài liệu không có Shape nào để reflow.");
            }

            Word.Range? targetRange = null;
            Word.PageSetup? ps = null;
            var activeShapeRefs = new HashSet<Word.Shape>();

            try
            {
                if (request.AnchorParagraphIndex.HasValue)
                {
                    targetRange = ResolveParagraphStartRange(doc, request.AnchorParagraphIndex.Value, out var pErr);
                    if (pErr != null || targetRange == null)
                    {
                        return FailWord("manageWordShapes", pErr ?? "Không xác định được đoạn neo mục tiêu.");
                    }
                }
                else if (request.TargetPage.HasValue)
                {
                    targetRange = ResolvePageStartRange(doc, request.TargetPage.Value, out var pgErr);
                    if (pgErr != null || targetRange == null)
                    {
                        return FailWord("manageWordShapes", pgErr ?? $"Không tìm thấy trang {request.TargetPage.Value}.");
                    }
                }
                else
                {
                    targetRange = doc.Paragraphs.Count > 0
                        ? ResolveParagraphStartRange(doc, 1, out _)
                        : doc.Content.Duplicate;
                    targetRange?.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                }

                if (targetRange == null)
                {
                    return FailWord("manageWordShapes", "Không xác định được vị trí neo trên trang đích.");
                }

                var targetPageNumber = SafeGet(() => (int)targetRange.Information[Word.WdInformation.wdActiveEndPageNumber], request.TargetPage ?? 1);
                ps = SafeGet(() => targetRange.Sections.Count > 0 ? targetRange.Sections[1].PageSetup : doc.Sections[1].PageSetup, doc.Sections[1].PageSetup);
                var topMargin = ps.TopMargin;
                var printableTop = topMargin;
                var printableBottom = ps.PageHeight - ps.BottomMargin;
                var printableHeight = Math.Max(36f, printableBottom - printableTop);

                // Snapshot original coordinates and COM object references before re-anchoring (which can shift doc.Shapes indices)
                var snapshots = new List<(Word.Shape Shape, int OrigPage, float OrigPageTop, float OrigHeight, float OrigLeft, float OrigWidth)>(targetIndices.Count);
                foreach (var idx in targetIndices)
                {
                    ct.ThrowIfCancellationRequested();
                    var s = doc.Shapes[idx];
                    activeShapeRefs.Add(s);
                    var origPage = GetShapeAnchorPageSafe(s);
                    if (origPage <= 0) origPage = targetPageNumber;
                    var origPageTop = GetShapePageTopPoints(s, topMargin);
                    var origHeight = SafeGet(() => s.Height, 0f);
                    var origLeft = SafeGet(() => s.Left, 0f);
                    var origWidth = SafeGet(() => s.Width, 0f);
                    snapshots.Add((s, origPage, origPageTop, origHeight, origLeft, origWidth));
                }

                var reanchored = new List<(Word.Shape Shape, int OrigPage, float OrigPageTop, float OrigHeight)>(snapshots.Count);
                foreach (var item in snapshots)
                {
                    ct.ThrowIfCancellationRequested();
                    var shape = item.Shape;
                    var needsMove = (item.OrigPage != targetPageNumber) || request.AnchorParagraphIndex.HasValue;
                    if (needsMove)
                    {
                        shape = ReanchorShapeToRange(doc, shape, targetRange, targetPageNumber, item.OrigLeft, item.OrigPageTop, item.OrigWidth, item.OrigHeight, activeShapeRefs);
                        activeShapeRefs.Add(shape);
                    }
                    reanchored.Add((shape, item.OrigPage, item.OrigPageTop, item.OrigHeight));
                }

                var minPage = reanchored.Min(x => x.OrigPage);
                var virtualItems = new List<(Word.Shape Shape, float VirtualTop, float OrigHeight)>(reanchored.Count);
                foreach (var item in reanchored)
                {
                    var relWithinPage = Math.Max(0f, item.OrigPageTop - printableTop);
                    var virtualTop = printableTop + (item.OrigPage - minPage) * printableHeight + relWithinPage;
                    virtualItems.Add((item.Shape, virtualTop, item.OrigHeight));
                }

                var minVirtualTop = virtualItems.Min(x => x.VirtualTop);
                var maxVirtualBottom = virtualItems.Max(x => x.VirtualTop + Math.Max(0f, x.OrigHeight));
                var totalSpan = Math.Max(1f, maxVirtualBottom - minVirtualTop);

                float scale = 1f;
                float baseTop;
                if (totalSpan > printableHeight)
                {
                    scale = printableHeight / totalSpan;
                    baseTop = printableTop;
                }
                else
                {
                    // Keep original top if diagram is already within printable bounds on one page; otherwise shift into printable area
                    baseTop = minVirtualTop < printableTop
                        ? printableTop
                        : Math.Min(minVirtualTop, printableBottom - totalSpan);
                }

                foreach (var item in virtualItems)
                {
                    ct.ThrowIfCancellationRequested();
                    var newTop = baseTop + (item.VirtualTop - minVirtualTop) * scale;
                    var newHeight = item.OrigHeight > 0.5f ? Math.Max(6f, item.OrigHeight * scale) : item.OrigHeight;
                    var shapeRef = item.Shape;
                    InvokeComWithRetry(() =>
                    {
                        shapeRef.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
                        shapeRef.Top = newTop;
                        if (scale < 0.999f && item.OrigHeight > 0.5f)
                        {
                            shapeRef.Height = newHeight;
                        }
                    });
                }

                return OkWord(
                    "manageWordShapes",
                    $"Đã gom và căn lại {virtualItems.Count} Shape về trang {targetPageNumber}" + (scale < 0.999f ? $" (co tỷ lệ {Math.Round(scale * 100, 1)}% để vừa 1 trang)." : "."),
                    new
                    {
                        reflowedCount = virtualItems.Count,
                        targetPage = targetPageNumber,
                        scaled = scale < 0.999f,
                        scaleFactor = Math.Round(scale, 3)
                    });
            }
            finally
            {
                foreach (var s in activeShapeRefs)
                {
                    ReleaseComSafe(s);
                }
                ReleaseComSafe(ps);
                ReleaseComSafe(targetRange);
            }
        }

        private HostActionResult ExecuteDeleteWordShapes(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            var indices = ResolveTopLevelShapeIndices(doc, request.ShapeIndices, request.ShapeIndex, request.ShapeName, defaultToAll: true, out var err);
            if (err != null) return FailWord("manageWordShapes", err);
            if (indices.Count == 0)
            {
                return FailWord("manageWordShapes", "Không có Shape nào để xóa.");
            }

            // Delete in strictly descending index order so COM collection indices do not shift
            var orderedDesc = indices.Distinct().OrderByDescending(i => i).ToList();
            foreach (var idx in orderedDesc)
            {
                ct.ThrowIfCancellationRequested();
                Word.Shape? shape = null;
                try
                {
                    shape = doc.Shapes[idx];
                    InvokeComWithRetry(() => shape.Delete());
                }
                finally
                {
                    ReleaseComSafe(shape);
                }
            }

            var remaining = SafeCount(() => doc.Shapes.Count);
            return OkWord(
                "manageWordShapes",
                $"Đã xóa {orderedDesc.Count} Shape (còn lại {remaining} Shape).",
                new { deletedCount = orderedDesc.Count, remainingShapeCount = remaining });
        }

        private List<WordShapeInfo> ReadWordShapesSafe(Word.Document doc, CancellationToken ct)
        {
            var list = new List<WordShapeInfo>();
            var total = SafeCount(() => doc.Shapes.Count);
            var limit = Math.Min(total, 200);

            for (var i = 1; i <= limit; i++)
            {
                ct.ThrowIfCancellationRequested();
                Word.Shape? shape = null;
                try
                {
                    try
                    {
                        shape = doc.Shapes[i];
                    }
                    catch
                    {
                        continue;
                    }

                    if (shape == null) continue;

                    var isGroup = SafeGet(() => shape.Type == Office.MsoShapeType.msoGroup, false);
                    var text = ReadShapeTextSafe(shape);
                    var groupItems = new List<WordShapeItemInfo>();
                    var groupCount = 0;

                    if (isGroup)
                    {
                        Word.GroupShapes? rawGroupItems = null;
                        try
                        {
                            rawGroupItems = shape.GroupItems;
                            groupCount = SafeCount(() => rawGroupItems.Count);
                            var groupLimit = Math.Min(groupCount, 200);
                            for (var g = 1; g <= groupLimit; g++)
                            {
                                ct.ThrowIfCancellationRequested();
                                Word.Shape? child = null;
                                try
                                {
                                    child = rawGroupItems[g];
                                    if (child == null) continue;
                                    groupItems.Add(new WordShapeItemInfo
                                    {
                                        Index = g,
                                        Name = SafeGet(() => child.Name, string.Empty) ?? string.Empty,
                                        ShapeType = DescribeShapeType(child),
                                        IsConnector = SafeGet(() => child.Connector == Office.MsoTriState.msoTrue, false),
                                        LeftCm = PointsToCmRoundedSafe(() => child.Left),
                                        TopCm = PointsToCmRoundedSafe(() => child.Top),
                                        WidthCm = PointsToCmRoundedSafe(() => child.Width),
                                        HeightCm = PointsToCmRoundedSafe(() => child.Height),
                                        Text = ReadShapeTextSafe(child)
                                    });
                                }
                                catch
                                {
                                    // Skip inaccessible group item
                                }
                                finally
                                {
                                    ReleaseComSafe(child);
                                }
                            }
                        }
                        catch
                        {
                            // Skip inaccessible GroupItems collection
                        }
                        finally
                        {
                            ReleaseComSafe(rawGroupItems);
                        }
                    }

                    var isConnector = SafeGet(() => shape.Connector == Office.MsoTriState.msoTrue, false);
                    string? beginConnectedShape = null;
                    string? endConnectedShape = null;
                    int? beginConnectionSite = null;
                    int? endConnectionSite = null;
                    if (isConnector)
                    {
                        Word.ConnectorFormat? cf = null;
                        try
                        {
                            cf = shape.ConnectorFormat;
                            if (cf != null)
                            {
                                if (SafeGet(() => cf.BeginConnected == Office.MsoTriState.msoTrue, false))
                                {
                                    Word.Shape? beginRef = null;
                                    try
                                    {
                                        beginRef = cf.BeginConnectedShape;
                                        beginConnectedShape = SafeGet(() => beginRef.Name, null);
                                        beginConnectionSite = SafeGet(() => cf.BeginConnectionSite, (int?)null);
                                    }
                                    catch
                                    {
                                        // Ignore unreadable begin connection
                                    }
                                    finally
                                    {
                                        ReleaseComSafe(beginRef);
                                    }
                                }

                                if (SafeGet(() => cf.EndConnected == Office.MsoTriState.msoTrue, false))
                                {
                                    Word.Shape? endRef = null;
                                    try
                                    {
                                        endRef = cf.EndConnectedShape;
                                        endConnectedShape = SafeGet(() => endRef.Name, null);
                                        endConnectionSite = SafeGet(() => cf.EndConnectionSite, (int?)null);
                                    }
                                    catch
                                    {
                                        // Ignore unreadable end connection
                                    }
                                    finally
                                    {
                                        ReleaseComSafe(endRef);
                                    }
                                }
                            }
                        }
                        catch
                        {
                            // Ignore inaccessible ConnectorFormat
                        }
                        finally
                        {
                            ReleaseComSafe(cf);
                        }
                    }

                    list.Add(new WordShapeInfo
                    {
                        Index = i,
                        Name = SafeGet(() => shape.Name, string.Empty) ?? string.Empty,
                        ShapeType = DescribeShapeType(shape),
                        IsGroup = isGroup,
                        IsConnector = isConnector,
                        HasText = !string.IsNullOrEmpty(text),
                        Text = text,
                        LeftCm = PointsToCmRoundedSafe(() => shape.Left),
                        TopCm = PointsToCmRoundedSafe(() => shape.Top),
                        WidthCm = PointsToCmRoundedSafe(() => shape.Width),
                        HeightCm = PointsToCmRoundedSafe(() => shape.Height),
                        PageNumber = GetShapeAnchorPageSafe(shape),
                        GroupItemsCount = groupCount,
                        BeginConnectedShape = beginConnectedShape,
                        EndConnectedShape = endConnectedShape,
                        BeginConnectionSite = beginConnectionSite,
                        EndConnectionSite = endConnectionSite,
                        GroupItems = groupItems
                    });
                }
                finally
                {
                    ReleaseComSafe(shape);
                }
            }

            return list;
        }

        private List<WordInlineShapeInfo> ReadWordInlineShapesSafe(Word.Document doc, CancellationToken ct)
        {
            var list = new List<WordInlineShapeInfo>();
            var total = SafeCount(() => doc.InlineShapes.Count);
            var limit = Math.Min(total, 100);

            for (var i = 1; i <= limit; i++)
            {
                ct.ThrowIfCancellationRequested();
                Word.InlineShape? inlineShape = null;
                try
                {
                    try
                    {
                        inlineShape = doc.InlineShapes[i];
                    }
                    catch
                    {
                        continue;
                    }

                    if (inlineShape == null) continue;

                    var hasSmartArt = SafeGet(() => inlineShape.HasSmartArt == Office.MsoTriState.msoTrue, false);
                    var hasChart = SafeGet(() => inlineShape.HasChart == Office.MsoTriState.msoTrue, false);
                    var title = SafeGet(() => inlineShape.Title, string.Empty);
                    if (string.IsNullOrWhiteSpace(title))
                    {
                        title = SafeGet(() => inlineShape.AlternativeText, string.Empty);
                    }

                    var nodes = new List<WordSmartArtNodeInfo>();
                    if (hasSmartArt)
                    {
                        Office.SmartArt? sa = null;
                        try
                        {
                            sa = inlineShape.SmartArt;
                            if (sa != null)
                            {
                                nodes = ReadSmartArtNodesSafe(sa, ct);
                            }
                        }
                        catch
                        {
                            // Skip inaccessible SmartArt
                        }
                        finally
                        {
                            ReleaseComSafe(sa);
                        }
                    }

                    list.Add(new WordInlineShapeInfo
                    {
                        Index = i,
                        Type = SafeGet(() => inlineShape.Type.ToString(), string.Empty) ?? string.Empty,
                        HasSmartArt = hasSmartArt,
                        HasChart = hasChart,
                        Title = (title ?? string.Empty).Trim(),
                        Nodes = nodes
                    });
                }
                finally
                {
                    ReleaseComSafe(inlineShape);
                }
            }

            return list;
        }

        private HostActionResult ExecuteConnectWordShapes(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            ct.ThrowIfCancellationRequested();
            if (!request.BeginShapeIndex.HasValue && string.IsNullOrWhiteSpace(request.BeginShapeName))
            {
                return FailWord("manageWordShapes", "Cần truyền beginShapeIndex hoặc beginShapeName cho action 'connect'.");
            }
            if (!request.EndShapeIndex.HasValue && string.IsNullOrWhiteSpace(request.EndShapeName))
            {
                return FailWord("manageWordShapes", "Cần truyền endShapeIndex hoặc endShapeName cho action 'connect'.");
            }

            var touchedShapes = new HashSet<Word.Shape>();
            Word.ConnectorFormat? cf = null;
            try
            {
                var beginShape = ResolveShapeForEdit(doc, request.BeginShapeIndex, request.BeginShapeName, touchedShapes, out var beginErr);
                if (beginShape == null) return FailWord("manageWordShapes", beginErr!);
                touchedShapes.Add(beginShape);

                var endShape = ResolveShapeForEdit(doc, request.EndShapeIndex, request.EndShapeName, touchedShapes, out var endErr);
                if (endShape == null) return FailWord("manageWordShapes", endErr!);
                touchedShapes.Add(endShape);

                Word.Shape? connector = null;
                var reused = false;
                if (request.ShapeIndex.HasValue || !string.IsNullOrWhiteSpace(request.ShapeName))
                {
                    connector = ResolveShapeForEdit(doc, request.ShapeIndex, request.ShapeName, touchedShapes, out var connErr);
                    if (connector == null) return FailWord("manageWordShapes", connErr!);
                    touchedShapes.Add(connector);
                    if (!SafeGet(() => connector.Connector == Office.MsoTriState.msoTrue, false))
                    {
                        return FailWord("manageWordShapes", $"Shape '{SafeGet(() => connector.Name, $"#{request.ShapeIndex}")}' không phải là Connector.");
                    }
                    reused = true;
                }
                else
                {
                    var beginLeft = SafeGet(() => beginShape.Left, 100f);
                    var beginTop = SafeGet(() => beginShape.Top, 100f);
                    var beginWidth = SafeGet(() => beginShape.Width, 80f);
                    var beginHeight = SafeGet(() => beginShape.Height, 40f);
                    var endLeft = SafeGet(() => endShape.Left, 220f);
                    var endTop = SafeGet(() => endShape.Top, 100f);
                    var endWidth = SafeGet(() => endShape.Width, 80f);

                    var startX = beginLeft > -900000f ? beginLeft + beginWidth / 2f : 100f;
                    var startY = beginTop > -900000f ? beginTop + beginHeight : 100f;
                    var endX = endLeft > -900000f ? endLeft + endWidth / 2f : 220f;
                    var endY = endTop > -900000f ? endTop : 160f;

                    connector = InvokeComWithRetry(() => doc.Shapes.AddConnector(
                        Office.MsoConnectorType.msoConnectorStraight,
                        startX, startY, endX, endY));
                    touchedShapes.Add(connector);
                }

                var beginSite = ClampConnectionSite(request.BeginSite ?? 3, beginShape);
                var endSite = ClampConnectionSite(request.EndSite ?? 1, endShape);

                cf = connector.ConnectorFormat;
                InvokeComWithRetry(() => cf.GetType().InvokeMember(
                    "BeginConnect",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    cf,
                    new object[] { beginShape, beginSite }));
                InvokeComWithRetry(() => cf.GetType().InvokeMember(
                    "EndConnect",
                    System.Reflection.BindingFlags.InvokeMethod,
                    null,
                    cf,
                    new object[] { endShape, endSite }));

                if (!string.IsNullOrWhiteSpace(request.LineHex))
                {
                    var lineTrim = request.LineHex!.Trim();
                    try
                    {
                        InvokeComWithRetry(() =>
                        {
                            if (string.Equals(lineTrim, "none", StringComparison.OrdinalIgnoreCase) ||
                                string.Equals(lineTrim, "transparent", StringComparison.OrdinalIgnoreCase))
                            {
                                connector.Line.Visible = Office.MsoTriState.msoFalse;
                            }
                            else
                            {
                                connector.Line.Visible = Office.MsoTriState.msoTrue;
                                connector.Line.ForeColor.RGB = ToOleRgb(lineTrim, Color.Black);
                            }
                        });
                    }
                    catch
                    {
                        // Ignore Line formatting error on connector
                    }
                }

                try
                {
                    InvokeComWithRetry(() => connector.RerouteConnections());
                }
                catch
                {
                    // RerouteConnections is best-effort
                }

                var connName = SafeGet(() => connector.Name, "Connector");
                var beginName = SafeGet(() => beginShape.Name, $"#{request.BeginShapeIndex}");
                var endName = SafeGet(() => endShape.Name, $"#{request.EndShapeIndex}");

                return OkWord(
                    "manageWordShapes",
                    $"Đã nối Connector '{connName}' từ '{beginName}' (site {beginSite}) tới '{endName}' (site {endSite}).",
                    new
                    {
                        connectorName = connName,
                        beginShape = beginName,
                        beginSite,
                        endShape = endName,
                        endSite,
                        reused
                    });
            }
            finally
            {
                ReleaseComSafe(cf);
                foreach (var s in touchedShapes)
                {
                    ReleaseComSafe(s);
                }
            }
        }

        private static int ClampConnectionSite(int requestedSite, Word.Shape targetShape)
        {
            var clamped = Math.Max(1, Math.Min(8, requestedSite));
            var siteCount = SafeCount(() => targetShape.ConnectionSiteCount);
            if (siteCount > 0 && clamped > siteCount)
            {
                return siteCount;
            }
            return clamped;
        }

        private HostActionResult ExecuteReadSmartArt(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            Office.SmartArt? sa = null;
            object? ownerCom = null;
            try
            {
                if (!TryResolveSmartArtTarget(doc, request, out sa, out ownerCom, out var sourceDesc, out var layoutName, out var err) || sa == null)
                {
                    return FailWord("manageWordShapes", err ?? "Không tìm thấy SmartArt.");
                }

                var nodes = ReadSmartArtNodesSafe(sa, ct);
                return OkWord(
                    "manageWordShapes",
                    $"Đã đọc SmartArt ({sourceDesc}, layout '{layoutName}') gồm {nodes.Count} node.",
                    new
                    {
                        source = sourceDesc,
                        layoutName,
                        nodeCount = nodes.Count,
                        nodes
                    });
            }
            finally
            {
                ReleaseComSafe(sa);
                ReleaseComSafe(ownerCom);
            }
        }

        private HostActionResult ExecuteUpdateSmartArtNode(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            var newText = request.Text ?? (request.NodeIndex.HasValue ? request.NodeText : null);
            if (newText == null)
            {
                return FailWord("manageWordShapes", "Cần truyền 'text' (nội dung mới) cho action 'updateSmartArtNode'.");
            }
            if (!request.NodeIndex.HasValue && string.IsNullOrWhiteSpace(request.NodeText))
            {
                return FailWord("manageWordShapes", "Cần truyền nodeIndex hoặc nodeText để xác định node SmartArt cần cập nhật.");
            }

            Office.SmartArt? sa = null;
            object? ownerCom = null;
            Office.SmartArtNodes? allNodes = null;
            Office.SmartArtNode? targetNode = null;
            try
            {
                if (!TryResolveSmartArtTarget(doc, request, out sa, out ownerCom, out var sourceDesc, out var layoutName, out var err) || sa == null)
                {
                    return FailWord("manageWordShapes", err ?? "Không tìm thấy SmartArt.");
                }

                allNodes = sa.AllNodes;
                targetNode = ResolveSmartArtNode(allNodes, request.NodeIndex, request.NodeText, ct, out var resolvedIdx, out var nodeErr);
                if (targetNode == null)
                {
                    return FailWord("manageWordShapes", nodeErr ?? "Không tìm thấy node SmartArt cần cập nhật.");
                }

                var cleanText = CleanTextForWord(newText);
                InvokeComWithRetry(() => targetNode.TextFrame2.TextRange.Text = cleanText);

                return OkWord(
                    "manageWordShapes",
                    $"Đã cập nhật node #{resolvedIdx} của SmartArt ({sourceDesc}).",
                    new
                    {
                        source = sourceDesc,
                        layoutName,
                        nodeIndex = resolvedIdx,
                        text = newText
                    });
            }
            finally
            {
                ReleaseComSafe(targetNode);
                ReleaseComSafe(allNodes);
                ReleaseComSafe(sa);
                ReleaseComSafe(ownerCom);
            }
        }

        private HostActionResult ExecuteAddSmartArtNode(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            Office.SmartArt? sa = null;
            object? ownerCom = null;
            Office.SmartArtNodes? allNodes = null;
            Office.SmartArtNode? anchorNode = null;
            Office.SmartArtNode? addedNode = null;
            try
            {
                if (!TryResolveSmartArtTarget(doc, request, out sa, out ownerCom, out var sourceDesc, out var layoutName, out var err) || sa == null)
                {
                    return FailWord("manageWordShapes", err ?? "Không tìm thấy SmartArt.");
                }

                allNodes = sa.AllNodes;
                var totalNodes = SafeCount(() => allNodes.Count);
                if (totalNodes == 0)
                {
                    return FailWord("manageWordShapes", "SmartArt hiện không có node gốc nào.");
                }

                var searchNodeText = request.Text != null ? request.NodeText : null;
                var anchorIndex = request.NodeIndex ?? (string.IsNullOrWhiteSpace(searchNodeText) ? 1 : (int?)null);
                anchorNode = ResolveSmartArtNode(allNodes, anchorIndex, searchNodeText, ct, out var resolvedAnchorIdx, out var nodeErr);
                if (anchorNode == null)
                {
                    return FailWord("manageWordShapes", nodeErr ?? "Không tìm thấy node neo trong SmartArt.");
                }

                var posNorm = (request.Position ?? "below").Trim().ToLowerInvariant();
                var position = posNorm switch
                {
                    "after" => Office.MsoSmartArtNodePosition.msoSmartArtNodeAfter,
                    "before" => Office.MsoSmartArtNodePosition.msoSmartArtNodeBefore,
                    "above" => Office.MsoSmartArtNodePosition.msoSmartArtNodeAbove,
                    _ => Office.MsoSmartArtNodePosition.msoSmartArtNodeBelow
                };

                addedNode = InvokeComWithRetry(() => anchorNode.AddNode(position));
                var newText = request.Text ?? request.NodeText ?? string.Empty;
                if (!string.IsNullOrEmpty(newText))
                {
                    var cleanText = CleanTextForWord(newText);
                    InvokeComWithRetry(() => addedNode.TextFrame2.TextRange.Text = cleanText);
                }

                var newCount = SafeCount(() => allNodes.Count);
                return OkWord(
                    "manageWordShapes",
                    $"Đã thêm node mới ({posNorm} node #{resolvedAnchorIdx}) vào SmartArt ({sourceDesc}, tổng {newCount} node).",
                    new
                    {
                        source = sourceDesc,
                        layoutName,
                        anchorNodeIndex = resolvedAnchorIdx,
                        position = posNorm,
                        text = newText,
                        nodeCount = newCount
                    });
            }
            finally
            {
                ReleaseComSafe(addedNode);
                ReleaseComSafe(anchorNode);
                ReleaseComSafe(allNodes);
                ReleaseComSafe(sa);
                ReleaseComSafe(ownerCom);
            }
        }

        private HostActionResult ExecuteDeleteSmartArtNode(Word.Document doc, WordManageShapesRequest request, CancellationToken ct)
        {
            if (!request.NodeIndex.HasValue && string.IsNullOrWhiteSpace(request.NodeText))
            {
                return FailWord("manageWordShapes", "Cần truyền nodeIndex (>= 1) để xóa node SmartArt.");
            }

            Office.SmartArt? sa = null;
            object? ownerCom = null;
            Office.SmartArtNodes? allNodes = null;
            Office.SmartArtNode? targetNode = null;
            try
            {
                if (!TryResolveSmartArtTarget(doc, request, out sa, out ownerCom, out var sourceDesc, out var layoutName, out var err) || sa == null)
                {
                    return FailWord("manageWordShapes", err ?? "Không tìm thấy SmartArt.");
                }

                allNodes = sa.AllNodes;
                var totalNodes = SafeCount(() => allNodes.Count);
                if (totalNodes <= 1)
                {
                    return FailWord("manageWordShapes", "Không thể xóa node cuối cùng của SmartArt (phải giữ lại ít nhất 1 node).");
                }

                targetNode = ResolveSmartArtNode(allNodes, request.NodeIndex, request.NodeText, ct, out var resolvedIdx, out var nodeErr);
                if (targetNode == null)
                {
                    return FailWord("manageWordShapes", nodeErr ?? "Không tìm thấy node SmartArt cần xóa.");
                }

                InvokeComWithRetry(() => targetNode.Delete());
                var remaining = SafeCount(() => allNodes.Count);

                return OkWord(
                    "manageWordShapes",
                    $"Đã xóa node #{resolvedIdx} khỏi SmartArt ({sourceDesc}, còn {remaining} node).",
                    new
                    {
                        source = sourceDesc,
                        layoutName,
                        deletedNodeIndex = resolvedIdx,
                        remainingNodeCount = remaining
                    });
            }
            finally
            {
                ReleaseComSafe(targetNode);
                ReleaseComSafe(allNodes);
                ReleaseComSafe(sa);
                ReleaseComSafe(ownerCom);
            }
        }

        private bool TryResolveSmartArtTarget(
            Word.Document doc,
            WordManageShapesRequest request,
            out Office.SmartArt? smartArt,
            out object? ownerComObj,
            out string sourceDesc,
            out string layoutName,
            out string? error)
        {
            smartArt = null;
            ownerComObj = null;
            sourceDesc = string.Empty;
            layoutName = string.Empty;
            error = null;

            string ReadLayoutName(Office.SmartArt sa)
            {
                Office.SmartArtLayout? layout = null;
                try
                {
                    layout = sa.Layout;
                    return SafeGet(() => layout.Name, string.Empty) ?? string.Empty;
                }
                catch
                {
                    return string.Empty;
                }
                finally
                {
                    ReleaseComSafe(layout);
                }
            }

            if (request.InlineShapeIndex.HasValue)
            {
                var totalInline = SafeCount(() => doc.InlineShapes.Count);
                var idx = request.InlineShapeIndex.Value;
                if (idx < 1 || idx > totalInline)
                {
                    error = $"InlineShapeIndex {idx} không hợp lệ (hợp lệ: 1..{totalInline}).";
                    return false;
                }

                var inlineShape = doc.InlineShapes[idx];
                if (!SafeGet(() => inlineShape.HasSmartArt == Office.MsoTriState.msoTrue, false))
                {
                    ReleaseComSafe(inlineShape);
                    error = $"InlineShape #{idx} không phải là SmartArt.";
                    return false;
                }

                smartArt = inlineShape.SmartArt;
                ownerComObj = inlineShape;
                sourceDesc = $"InlineShape #{idx}";
                layoutName = ReadLayoutName(smartArt);
                return true;
            }

            if (request.ShapeIndex.HasValue || !string.IsNullOrWhiteSpace(request.ShapeName))
            {
                var protectedRefs = new HashSet<Word.Shape>();
                var shape = ResolveShapeForEdit(doc, request.ShapeIndex, request.ShapeName, protectedRefs, out var shapeErr);
                if (shape == null)
                {
                    error = shapeErr ?? "Không tìm thấy Shape chứa SmartArt.";
                    return false;
                }

                if (!SafeGet(() => shape.HasSmartArt == Office.MsoTriState.msoTrue, false))
                {
                    ReleaseComSafe(shape);
                    error = $"Shape '{SafeGet(() => shape.Name, $"#{request.ShapeIndex}")}' không chứa SmartArt.";
                    return false;
                }

                smartArt = shape.SmartArt;
                ownerComObj = shape;
                sourceDesc = $"Shape '{SafeGet(() => shape.Name, $"#{request.ShapeIndex}")}'";
                layoutName = ReadLayoutName(smartArt);
                return true;
            }

            var inlineIndices = new List<int>();
            Word.InlineShape? singleInline = null;
            var totalInlines = SafeCount(() => doc.InlineShapes.Count);
            for (var i = 1; i <= totalInlines; i++)
            {
                Word.InlineShape? item = null;
                try
                {
                    item = doc.InlineShapes[i];
                    if (item != null && SafeGet(() => item.HasSmartArt == Office.MsoTriState.msoTrue, false))
                    {
                        inlineIndices.Add(i);
                        if (inlineIndices.Count == 1)
                        {
                            singleInline = item;
                            item = null;
                        }
                    }
                }
                catch
                {
                    // Skip inaccessible inline shape
                }
                finally
                {
                    ReleaseComSafe(item);
                }
            }

            if (inlineIndices.Count == 1 && singleInline != null)
            {
                smartArt = singleInline.SmartArt;
                ownerComObj = singleInline;
                sourceDesc = $"InlineShape #{inlineIndices[0]}";
                layoutName = ReadLayoutName(smartArt);
                return true;
            }

            ReleaseComSafe(singleInline);

            if (inlineIndices.Count > 1)
            {
                error = $"Tài liệu có {inlineIndices.Count} SmartArt (InlineShape #{string.Join(", #", inlineIndices)}). Vui lòng truyền inlineShapeIndex để chọn chính xác.";
                return false;
            }

            var shapeMatches = new List<int>();
            Word.Shape? singleShape = null;
            var totalShapes = SafeCount(() => doc.Shapes.Count);
            for (var i = 1; i <= totalShapes; i++)
            {
                Word.Shape? s = null;
                try
                {
                    s = doc.Shapes[i];
                    if (s != null && SafeGet(() => s.HasSmartArt == Office.MsoTriState.msoTrue, false))
                    {
                        shapeMatches.Add(i);
                        if (shapeMatches.Count == 1)
                        {
                            singleShape = s;
                            s = null;
                        }
                    }
                }
                catch
                {
                    // Skip inaccessible shape
                }
                finally
                {
                    ReleaseComSafe(s);
                }
            }

            if (shapeMatches.Count == 1 && singleShape != null)
            {
                smartArt = singleShape.SmartArt;
                ownerComObj = singleShape;
                sourceDesc = $"Shape #{shapeMatches[0]}";
                layoutName = ReadLayoutName(smartArt);
                return true;
            }

            ReleaseComSafe(singleShape);

            if (shapeMatches.Count > 1)
            {
                error = $"Tài liệu có {shapeMatches.Count} SmartArt dạng Shape (#{string.Join(", #", shapeMatches)}). Vui lòng truyền shapeIndex hoặc shapeName.";
                return false;
            }

            error = "Tài liệu hiện không có SmartArt nào.";
            return false;
        }

        private static List<WordSmartArtNodeInfo> ReadSmartArtNodesSafe(Office.SmartArt sa, CancellationToken ct)
        {
            var nodes = new List<WordSmartArtNodeInfo>();
            Office.SmartArtNodes? allNodes = null;
            try
            {
                allNodes = sa.AllNodes;
                var count = SafeCount(() => allNodes.Count);
                for (var i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Office.SmartArtNode? node = null;
                    try
                    {
                        node = allNodes[i];
                        if (node == null) continue;
                        nodes.Add(new WordSmartArtNodeInfo
                        {
                            Index = i,
                            Level = SafeGet(() => node.Level, 1),
                            Text = NormalizeWordText(SafeGet(() => node.TextFrame2.TextRange.Text, string.Empty)).Trim()
                        });
                    }
                    catch
                    {
                        // Skip unreadable node
                    }
                    finally
                    {
                        ReleaseComSafe(node);
                    }
                }
            }
            finally
            {
                ReleaseComSafe(allNodes);
            }
            return nodes;
        }

        private static Office.SmartArtNode? ResolveSmartArtNode(
            Office.SmartArtNodes allNodes,
            int? nodeIndex,
            string? nodeText,
            CancellationToken ct,
            out int resolvedIndex,
            out string? error)
        {
            resolvedIndex = 0;
            error = null;
            var count = SafeCount(() => allNodes.Count);
            if (count <= 0)
            {
                error = "SmartArt không có node nào.";
                return null;
            }

            if (nodeIndex.HasValue)
            {
                var idx = nodeIndex.Value;
                if (idx < 1 || idx > count)
                {
                    error = $"NodeIndex {idx} không hợp lệ (hợp lệ: 1..{count}).";
                    return null;
                }
                resolvedIndex = idx;
                return allNodes[idx];
            }

            if (!string.IsNullOrWhiteSpace(nodeText))
            {
                var query = nodeText!.Trim();
                Office.SmartArtNode? partialMatch = null;
                var partialIdx = 0;

                for (var i = 1; i <= count; i++)
                {
                    ct.ThrowIfCancellationRequested();
                    Office.SmartArtNode? n = null;
                    try
                    {
                        n = allNodes[i];
                        if (n == null) continue;
                        var text = NormalizeWordText(SafeGet(() => n.TextFrame2.TextRange.Text, string.Empty)).Trim();
                        if (string.Equals(text, query, StringComparison.OrdinalIgnoreCase))
                        {
                            ReleaseComSafe(partialMatch);
                            resolvedIndex = i;
                            var matched = n;
                            n = null;
                            return matched;
                        }
                        if (partialMatch == null && !string.IsNullOrEmpty(text) &&
                            text.IndexOf(query, StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            partialMatch = n;
                            partialIdx = i;
                            n = null;
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(n);
                    }
                }

                if (partialMatch != null)
                {
                    resolvedIndex = partialIdx;
                    return partialMatch;
                }

                error = $"Không tìm thấy node SmartArt nào khớp '{nodeText}'.";
                return null;
            }

            error = "Cần truyền nodeIndex hoặc nodeText.";
            return null;
        }

        private Word.Shape? ResolveShapeForEdit(
            Word.Document doc,
            int? shapeIndex,
            string? shapeName,
            HashSet<Word.Shape> protectedRefs,
            out string? error)
        {
            var total = SafeCount(() => doc.Shapes.Count);
            if (shapeIndex.HasValue)
            {
                if (shapeIndex.Value < 1 || shapeIndex.Value > total)
                {
                    error = $"ShapeIndex {shapeIndex.Value} không hợp lệ (hợp lệ: 1..{total}).";
                    return null;
                }

                var topShape = doc.Shapes[shapeIndex.Value];
                if (!string.IsNullOrWhiteSpace(shapeName))
                {
                    var topName = SafeGet(() => topShape.Name, string.Empty);
                    if (!string.Equals(topName, shapeName!.Trim(), StringComparison.OrdinalIgnoreCase) &&
                        SafeGet(() => topShape.Type == Office.MsoShapeType.msoGroup, false))
                    {
                        var childMatch = FindChildShapeByName(topShape, shapeName.Trim(), protectedRefs);
                        if (childMatch != null)
                        {
                            if (!protectedRefs.Contains(topShape))
                            {
                                ReleaseComSafe(topShape);
                            }
                            error = null;
                            return childMatch;
                        }
                    }
                }

                error = null;
                return topShape;
            }

            if (!string.IsNullOrWhiteSpace(shapeName))
            {
                var targetName = shapeName!.Trim();
                // 1. Search top-level shapes
                for (var i = 1; i <= total; i++)
                {
                    var s = doc.Shapes[i];
                    var name = SafeGet(() => s.Name, string.Empty);
                    if (string.Equals(name, targetName, StringComparison.OrdinalIgnoreCase))
                    {
                        error = null;
                        return s;
                    }
                    if (!protectedRefs.Contains(s))
                    {
                        ReleaseComSafe(s);
                    }
                }

                // 2. Fallback: search inside GroupItems
                for (var i = 1; i <= total; i++)
                {
                    var s = doc.Shapes[i];
                    try
                    {
                        if (SafeGet(() => s.Type == Office.MsoShapeType.msoGroup, false))
                        {
                            var childMatch = FindChildShapeByName(s, targetName, protectedRefs);
                            if (childMatch != null)
                            {
                                error = null;
                                return childMatch;
                            }
                        }
                    }
                    finally
                    {
                        if (!protectedRefs.Contains(s))
                        {
                            ReleaseComSafe(s);
                        }
                    }
                }

                error = $"Không tìm thấy Shape có tên '{shapeName}'.";
                return null;
            }

            error = "Cần cung cấp shapeIndex hoặc shapeName.";
            return null;
        }

        private static Word.Shape? FindChildShapeByName(Word.Shape groupShape, string targetName, HashSet<Word.Shape> protectedRefs)
        {
            Word.GroupShapes? groupItems = null;
            try
            {
                groupItems = groupShape.GroupItems;
                var count = SafeCount(() => groupItems.Count);
                for (var g = 1; g <= count; g++)
                {
                    Word.Shape? child = null;
                    try
                    {
                        child = groupItems[g];
                        if (child != null && string.Equals(SafeGet(() => child.Name, string.Empty), targetName, StringComparison.OrdinalIgnoreCase))
                        {
                            return child;
                        }
                    }
                    catch
                    {
                        // Ignore inaccessible item
                    }
                    if (child != null && !protectedRefs.Contains(child))
                    {
                        ReleaseComSafe(child);
                    }
                }
            }
            catch
            {
                // Ignore inaccessible GroupItems
            }
            finally
            {
                ReleaseComSafe(groupItems);
            }
            return null;
        }

        private static List<int> ResolveTopLevelShapeIndices(
            Word.Document doc,
            List<int>? shapeIndices,
            int? shapeIndex,
            string? shapeName,
            bool defaultToAll,
            out string? error)
        {
            var total = SafeCount(() => doc.Shapes.Count);
            var resolved = new List<int>();

            if (shapeIndices != null && shapeIndices.Count > 0)
            {
                foreach (var idx in shapeIndices)
                {
                    if (idx < 1 || idx > total)
                    {
                        error = $"ShapeIndex {idx} trong shapeIndices không hợp lệ (hợp lệ: 1..{total}).";
                        return new List<int>();
                    }
                    if (!resolved.Contains(idx))
                    {
                        resolved.Add(idx);
                    }
                }
                error = null;
                return resolved;
            }

            if (shapeIndex.HasValue)
            {
                if (shapeIndex.Value < 1 || shapeIndex.Value > total)
                {
                    error = $"ShapeIndex {shapeIndex.Value} không hợp lệ (hợp lệ: 1..{total}).";
                    return new List<int>();
                }
                resolved.Add(shapeIndex.Value);
                error = null;
                return resolved;
            }

            if (!string.IsNullOrWhiteSpace(shapeName))
            {
                var targetName = shapeName!.Trim();
                for (var i = 1; i <= total; i++)
                {
                    Word.Shape? s = null;
                    try
                    {
                        s = doc.Shapes[i];
                        if (string.Equals(SafeGet(() => s.Name, string.Empty), targetName, StringComparison.OrdinalIgnoreCase))
                        {
                            resolved.Add(i);
                        }
                    }
                    finally
                    {
                        ReleaseComSafe(s);
                    }
                }

                if (resolved.Count == 0)
                {
                    error = $"Không tìm thấy Shape cấp cao có tên '{shapeName}'.";
                    return new List<int>();
                }

                error = null;
                return resolved;
            }

            if (defaultToAll)
            {
                for (var i = 1; i <= total; i++)
                {
                    resolved.Add(i);
                }
            }

            error = null;
            return resolved;
        }

        private void ApplyShapeUpdateItem(Word.Shape shape, WordShapeUpdateItem item)
        {
            if (item.LeftCm.HasValue)
            {
                var leftPts = _app.CentimetersToPoints((float)item.LeftCm.Value);
                try { InvokeComWithRetry(() => shape.Left = leftPts); } catch { }
            }
            if (item.TopCm.HasValue)
            {
                var topPts = _app.CentimetersToPoints((float)item.TopCm.Value);
                try { InvokeComWithRetry(() => shape.Top = topPts); } catch { }
            }
            if (item.WidthCm.HasValue && item.WidthCm.Value > 0)
            {
                var widthPts = _app.CentimetersToPoints((float)item.WidthCm.Value);
                try { InvokeComWithRetry(() => shape.Width = widthPts); } catch { }
            }
            if (item.HeightCm.HasValue && item.HeightCm.Value > 0)
            {
                var heightPts = _app.CentimetersToPoints((float)item.HeightCm.Value);
                try { InvokeComWithRetry(() => shape.Height = heightPts); } catch { }
            }

            var isConnectorOrLine = SafeGet(() => shape.Connector == Office.MsoTriState.msoTrue, false) ||
                                    SafeGet(() => shape.Type == Office.MsoShapeType.msoLine, false);

            if (!isConnectorOrLine && !string.IsNullOrWhiteSpace(item.FillHex))
            {
                var fillTrim = item.FillHex!.Trim();
                try
                {
                    InvokeComWithRetry(() =>
                    {
                        if (string.Equals(fillTrim, "none", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(fillTrim, "transparent", StringComparison.OrdinalIgnoreCase))
                        {
                            shape.Fill.Visible = Office.MsoTriState.msoFalse;
                        }
                        else
                        {
                            shape.Fill.Visible = Office.MsoTriState.msoTrue;
                            shape.Fill.ForeColor.RGB = ToOleRgb(fillTrim, Color.White);
                        }
                    });
                }
                catch
                {
                    // Skip shapes that do not support Fill
                }
            }

            if (!string.IsNullOrWhiteSpace(item.LineHex))
            {
                var lineTrim = item.LineHex!.Trim();
                try
                {
                    InvokeComWithRetry(() =>
                    {
                        if (string.Equals(lineTrim, "none", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(lineTrim, "transparent", StringComparison.OrdinalIgnoreCase))
                        {
                            shape.Line.Visible = Office.MsoTriState.msoFalse;
                        }
                        else
                        {
                            shape.Line.Visible = Office.MsoTriState.msoTrue;
                            shape.Line.ForeColor.RGB = ToOleRgb(lineTrim, Color.Black);
                        }
                    });
                }
                catch
                {
                    // Skip shapes that do not support Line
                }
            }

            if (item.Text == null && !(item.FontSize.HasValue && item.FontSize.Value > 0) && string.IsNullOrWhiteSpace(item.FontColorHex))
            {
                return;
            }

            var targetTextShape = ResolveTextBearingShape(shape);
            try
            {
                var targetIsNonText = SafeGet(() => targetTextShape.Connector == Office.MsoTriState.msoTrue, false) ||
                                      SafeGet(() =>
                                      {
                                          var t = targetTextShape.Type;
                                          return t == Office.MsoShapeType.msoLine ||
                                                 t == Office.MsoShapeType.msoGroup ||
                                                 t == Office.MsoShapeType.msoPicture ||
                                                 t == Office.MsoShapeType.msoLinkedPicture;
                                      }, false);
                if (targetIsNonText)
                {
                    return;
                }

                if (item.Text != null)
                {
                    var cleanText = CleanTextForWord(item.Text);
                    try
                    {
                        InvokeComWithRetry(() => targetTextShape.TextFrame2.TextRange.Text = cleanText);
                    }
                    catch
                    {
                        try
                        {
                            InvokeComWithRetry(() => targetTextShape.TextFrame.TextRange.Text = cleanText);
                        }
                        catch
                        {
                            // Shape does not expose an editable TextFrame
                        }
                    }
                }

                if ((item.FontSize.HasValue && item.FontSize.Value > 0) || !string.IsNullOrWhiteSpace(item.FontColorHex))
                {
                    try
                    {
                        InvokeComWithRetry(() =>
                        {
                            var tfRange = targetTextShape.TextFrame.TextRange;
                            if (item.FontSize.HasValue && item.FontSize.Value > 0)
                            {
                                tfRange.Font.Size = (float)item.FontSize.Value;
                            }
                            if (!string.IsNullOrWhiteSpace(item.FontColorHex))
                            {
                                ApplyFontColor(tfRange.Font, item.FontColorHex!);
                            }
                        });
                    }
                    catch
                    {
                        try
                        {
                            InvokeComWithRetry(() =>
                            {
                                var font2 = targetTextShape.TextFrame2.TextRange.Font;
                                if (item.FontSize.HasValue && item.FontSize.Value > 0)
                                {
                                    font2.Size = (float)item.FontSize.Value;
                                }
                                if (!string.IsNullOrWhiteSpace(item.FontColorHex))
                                {
                                    font2.Fill.Visible = Office.MsoTriState.msoTrue;
                                    font2.Fill.ForeColor.RGB = ToOleRgb(item.FontColorHex!, Color.Black);
                                }
                            });
                        }
                        catch
                        {
                            // Shape does not expose an editable text font
                        }
                    }
                }
            }
            finally
            {
                if (!ReferenceEquals(targetTextShape, shape))
                {
                    ReleaseComSafe(targetTextShape);
                }
            }
        }

        private static Word.Shape ResolveTextBearingShape(Word.Shape shape)
        {
            if (SafeGet(() => shape.Type != Office.MsoShapeType.msoGroup, true))
            {
                return shape;
            }

            Word.GroupShapes? groupItems = null;
            try
            {
                groupItems = shape.GroupItems;
                var count = SafeCount(() => groupItems.Count);
                Word.Shape? firstCandidate = null;
                for (var g = 1; g <= count; g++)
                {
                    Word.Shape? child = null;
                    try
                    {
                        child = groupItems[g];
                        if (child == null) continue;
                        if (SafeGet(() => child.Connector == Office.MsoTriState.msoTrue, false) ||
                            SafeGet(() => child.Type == Office.MsoShapeType.msoLine, false))
                        {
                            ReleaseComSafe(child);
                            continue;
                        }

                        if (!string.IsNullOrEmpty(ReadShapeTextSafe(child)))
                        {
                            if (firstCandidate != null && !ReferenceEquals(firstCandidate, child))
                            {
                                ReleaseComSafe(firstCandidate);
                            }
                            return child;
                        }

                        if (firstCandidate == null)
                        {
                            firstCandidate = child;
                        }
                        else
                        {
                            ReleaseComSafe(child);
                        }
                    }
                    catch
                    {
                        ReleaseComSafe(child);
                    }
                }
                return firstCandidate ?? shape;
            }
            catch
            {
                return shape;
            }
            finally
            {
                ReleaseComSafe(groupItems);
            }
        }

        private Word.Shape ReanchorShapeToRange(
            Word.Document doc,
            Word.Shape shape,
            Word.Range targetRange,
            int targetPageNumber,
            float origLeft,
            float origPageTop,
            float origWidth,
            float origHeight,
            HashSet<Word.Shape> activeShapeRefs)
        {
            Word.Range? pasteRange = null;
            try
            {
                var relH = SafeGet(() => shape.RelativeHorizontalPosition, Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionColumn);
                var wrapType = SafeGet(() => shape.WrapFormat.Type, Word.WdWrapType.wdWrapFront);
                var origName = SafeGet(() => shape.Name, string.Empty);

                var existingIds = new HashSet<int>();
                var totalBefore = SafeCount(() => doc.Shapes.Count);
                for (var i = 1; i <= totalBefore; i++)
                {
                    Word.Shape? s = null;
                    try
                    {
                        s = doc.Shapes[i];
                        if (s != null)
                        {
                            var id = SafeGet(() => s.ID, 0);
                            if (id != 0) existingIds.Add(id);
                        }
                    }
                    catch
                    {
                        // Ignore unreadable shape
                    }
                    finally
                    {
                        if (s != null && !activeShapeRefs.Contains(s))
                        {
                            ReleaseComSafe(s);
                        }
                    }
                }

                InvokeComWithRetry(() => shape.Select());
                InvokeComWithRetry(() => _app.Selection.Cut());

                pasteRange = targetRange.Duplicate;
                InvokeComWithRetry(() => pasteRange.Paste());

                Word.Shape? pasted = null;
                Word.Shape? nameFallback = null;
                var totalAfter = SafeCount(() => doc.Shapes.Count);

                for (var i = 1; i <= totalAfter; i++)
                {
                    Word.Shape? candidate = null;
                    try
                    {
                        candidate = doc.Shapes[i];
                        if (candidate == null) continue;

                        var id = SafeGet(() => candidate.ID, 0);
                        if (id != 0 && !existingIds.Contains(id))
                        {
                            pasted = candidate;
                            candidate = null;
                            break;
                        }

                        if (nameFallback == null &&
                            !activeShapeRefs.Contains(candidate) &&
                            !string.IsNullOrEmpty(origName) &&
                            string.Equals(SafeGet(() => candidate.Name, string.Empty), origName, StringComparison.OrdinalIgnoreCase) &&
                            GetShapeAnchorPageSafe(candidate) == targetPageNumber)
                        {
                            nameFallback = candidate;
                            candidate = null;
                        }
                    }
                    catch
                    {
                        // Skip inaccessible shape
                    }
                    finally
                    {
                        if (candidate != null && !activeShapeRefs.Contains(candidate))
                        {
                            ReleaseComSafe(candidate);
                        }
                    }
                }

                if (pasted != null)
                {
                    if (nameFallback != null && !activeShapeRefs.Contains(nameFallback))
                    {
                        ReleaseComSafe(nameFallback);
                    }
                }
                else if (nameFallback != null)
                {
                    pasted = nameFallback;
                }
                else
                {
                    try
                    {
                        if (_app.Selection?.ShapeRange != null && _app.Selection.ShapeRange.Count > 0)
                        {
                            pasted = _app.Selection.ShapeRange[1];
                        }
                    }
                    catch
                    {
                        // Ignore
                    }
                }

                if (pasted != null)
                {
                    InvokeComWithRetry(() =>
                    {
                        pasted.RelativeHorizontalPosition = relH;
                        pasted.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
                        pasted.Left = origLeft;
                        pasted.Top = origPageTop;
                        if (origWidth > 0.5f) pasted.Width = origWidth;
                        if (origHeight > 0.5f) pasted.Height = origHeight;
                        pasted.WrapFormat.Type = wrapType;
                    });
                    activeShapeRefs.Remove(shape);
                    ReleaseComSafe(shape);
                    return pasted;
                }
            }
            catch
            {
                // Keep original shape if clipboard re-anchoring fails
            }
            finally
            {
                ReleaseComSafe(pasteRange);
            }

            return shape;
        }

        private static Word.Range? ResolvePageStartRange(Word.Document doc, int targetPage, out string? error)
        {
            var totalPages = 1;
            try
            {
                totalPages = Math.Max(1, doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages));
            }
            catch
            {
                totalPages = 1;
            }

            if (targetPage < 1 || targetPage > totalPages)
            {
                error = $"TargetPage {targetPage} không hợp lệ (tài liệu hiện có {totalPages} trang).";
                return null;
            }

            try
            {
                object what = Word.WdGoToItem.wdGoToPage;
                object which = Word.WdGoToDirection.wdGoToAbsolute;
                object count = targetPage;
                object name = Type.Missing;
                var rng = doc.GoTo(ref what, ref which, ref count, ref name);
                rng.Collapse(Word.WdCollapseDirection.wdCollapseStart);
                error = null;
                return rng;
            }
            catch (Exception ex)
            {
                error = $"Không thể nhảy tới trang {targetPage}: {ex.Message}";
                return null;
            }
        }

        private static float GetShapePageTopPoints(Word.Shape shape, float topMargin)
        {
            var rawTop = SafeGet(() => shape.Top, 0f);
            Word.Range? anchor = null;
            try
            {
                switch (shape.RelativeVerticalPosition)
                {
                    case Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage:
                        return rawTop;
                    case Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionMargin:
                        return topMargin + rawTop;
                    default:
                    {
                        anchor = shape.Anchor;
                        var anchorY = Convert.ToSingle(anchor.Information[Word.WdInformation.wdVerticalPositionRelativeToPage]);
                        return anchorY + rawTop;
                    }
                }
            }
            catch
            {
                return topMargin + Math.Max(0f, rawTop);
            }
            finally
            {
                ReleaseComSafe(anchor);
            }
        }

        private static int GetShapeAnchorPageSafe(Word.Shape shape)
        {
            Word.Range? anchor = null;
            try
            {
                anchor = shape.Anchor;
                return (int)anchor.Information[Word.WdInformation.wdActiveEndPageNumber];
            }
            catch
            {
                return 0;
            }
            finally
            {
                ReleaseComSafe(anchor);
            }
        }

        private double PointsToCmRoundedSafe(Func<float> getter)
        {
            try
            {
                return Math.Round(_app.PointsToCentimeters(getter()), 2);
            }
            catch
            {
                return 0;
            }
        }

        private static string DescribeShapeType(Word.Shape shape)
        {
            try
            {
                var type = shape.Type;
                if (type == Office.MsoShapeType.msoAutoShape)
                {
                    var autoName = shape.AutoShapeType.ToString();
                    if (autoName.StartsWith("msoShape", StringComparison.Ordinal))
                    {
                        autoName = autoName.Substring("msoShape".Length);
                    }
                    return autoName == "Mixed" ? "AutoShape" : autoName;
                }

                var raw = type.ToString();
                return raw.StartsWith("mso", StringComparison.Ordinal) ? raw.Substring(3) : raw;
            }
            catch
            {
                return "Shape";
            }
        }

        private static string ReadShapeTextSafe(Word.Shape shape)
        {
            try
            {
                if (shape.TextFrame2 != null && shape.TextFrame2.HasText == Office.MsoTriState.msoTrue)
                {
                    return NormalizeWordText(shape.TextFrame2.TextRange.Text).Trim();
                }
            }
            catch
            {
                // Fallback to legacy TextFrame
            }

            try
            {
                if (shape.TextFrame != null && shape.TextFrame.HasText != 0)
                {
                    return NormalizeWordText(shape.TextFrame.TextRange.Text).Trim();
                }
            }
            catch
            {
                // Shape has no text frame
            }

            return string.Empty;
        }

        private static int SafeCount(Func<int> getter)
        {
            try
            {
                return getter();
            }
            catch
            {
                return 0;
            }
        }

        private static T SafeGet<T>(Func<T> getter, T fallback)
        {
            try
            {
                return getter();
            }
            catch
            {
                return fallback;
            }
        }

        public Task<HostActionResult> ExecuteWordInsertUtilityAsync(WordInsertUtilityRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            request ??= new WordInsertUtilityRequest();
            var doc = _app.ActiveDocument;
            var action = (request.Action ?? "blankPage").Trim();

            return ExecuteWithUndo("Gemini AI Tiện Ích Chèn Word", () =>
            {
                try
                {
                    switch (action.ToLowerInvariant())
                    {
                        case "equation":
                        {
                            if (string.IsNullOrWhiteSpace(request.Text))
                            {
                                return FailWord("equation", "Cần truyền text (biểu thức toán học) để chèn phương trình.");
                            }
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("equation", rngErr);

                            var eqText = request.Text!.Trim();
                            InvokeComWithRetry(() => range!.Text = eqText);
                            var eqRange = InvokeComWithRetry(() => doc.OMaths.Add(range!));
                            try
                            {
                                if (eqRange.OMaths.Count >= 1)
                                {
                                    InvokeComWithRetry(() => eqRange.OMaths[1].BuildUp());
                                }
                            }
                            catch
                            {
                                // Keep linear equation range if BuildUp is unsupported for this syntax
                            }

                            // Move selection outside the OMath equation zone so subsequent commands do not fail inside math
                            InvokeComWithRetry(() =>
                            {
                                var afterPos = Math.Min(Math.Max(0, doc.Content.End - 1), eqRange.End);
                                var afterRange = doc.Range(afterPos, afterPos);
                                afterRange.InsertParagraphAfter();
                                var nextPos = Math.Min(Math.Max(0, doc.Content.End - 1), afterRange.End);
                                doc.Range(nextPos, nextPos).Select();
                            });
                            return OkWord("equation", $"Đã chèn phương trình '{eqText}'.");
                        }
                        case "blankpage":
                        {
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("blankPage", rngErr);

                            object pageBreak = Word.WdBreakType.wdPageBreak;
                            var r = range!.Duplicate;
                            InvokeComWithRetry(() =>
                            {
                                r.InsertBreak(ref pageBreak);
                                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                                if (r.Start > 1)
                                {
                                    r.InsertBreak(ref pageBreak);
                                }
                            });
                            return OkWord("blankPage", "Đã chèn 1 trang trắng.");
                        }
                        case "coverpage":
                        {
                            InvokeComWithRetry(() =>
                            {
                                var cursor = doc.Range(0, 0);
                                void AppendCoverLine(string text, float size, bool bold, bool italic, float spaceBeforePt = 0f, float spaceAfterPt = 6f)
                                {
                                    var start = cursor.Start;
                                    cursor.Text = CleanTextForWord(text) + "\r";
                                    var lineRange = doc.Range(start, cursor.End);
                                    lineRange.Font.Name = "Times New Roman";
                                    lineRange.Font.Size = size;
                                    lineRange.Font.Bold = bold ? 1 : 0;
                                    lineRange.Font.Italic = italic ? 1 : 0;
                                    lineRange.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;
                                    lineRange.ParagraphFormat.SpaceBefore = spaceBeforePt;
                                    lineRange.ParagraphFormat.SpaceAfter = spaceAfterPt;
                                    cursor = doc.Range(lineRange.End, lineRange.End);
                                }

                                if (!string.IsNullOrWhiteSpace(request.Organization))
                                {
                                    AppendCoverLine(request.Organization!.Trim().ToUpperInvariant(), 13f, bold: true, italic: false, spaceBeforePt: 0f, spaceAfterPt: 18f);
                                }

                                var title = string.IsNullOrWhiteSpace(request.Title) ? "BÁO CÁO" : request.Title!.Trim().ToUpperInvariant();
                                AppendCoverLine(title, 22f, bold: true, italic: false, spaceBeforePt: 72f, spaceAfterPt: 12f);

                                if (!string.IsNullOrWhiteSpace(request.Subtitle))
                                {
                                    AppendCoverLine(request.Subtitle!.Trim(), 14f, bold: false, italic: true, spaceBeforePt: 0f, spaceAfterPt: 24f);
                                }
                                if (!string.IsNullOrWhiteSpace(request.Author))
                                {
                                    AppendCoverLine($"Người thực hiện: {request.Author!.Trim()}", 13f, bold: false, italic: false, spaceBeforePt: 48f, spaceAfterPt: 6f);
                                }
                                if (!string.IsNullOrWhiteSpace(request.Year))
                                {
                                    var yearText = request.Year!.Trim();
                                    if (Regex.IsMatch(yearText, @"^\d{4}$"))
                                    {
                                        yearText = "Năm " + yearText;
                                    }
                                    AppendCoverLine(yearText, 13f, bold: false, italic: false, spaceBeforePt: 36f, spaceAfterPt: 6f);
                                }

                                object pageBreak = Word.WdBreakType.wdPageBreak;
                                cursor.InsertBreak(ref pageBreak);
                            });
                            return OkWord("coverPage", "Đã chèn trang bìa ở đầu tài liệu.");
                        }
                        case "converttotexttable":
                        case "converttexttotable":
                        {
                            Word.Range? range;
                            if (!string.IsNullOrWhiteSpace(request.Text))
                            {
                                var insRange = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                                if (rngErr != null) return FailWord("convertTextToTable", rngErr);
                                var start = insRange!.Start;
                                InvokeComWithRetry(() => insRange.Text = CleanTextForWord(request.Text!.Trim()));
                                range = doc.Range(start, insRange.End);
                            }
                            else
                            {
                                range = ResolveParagraphRangeOrSelection(doc, request.ParagraphIndex, request.EndParagraphIndex, out var rngErr);
                                if (rngErr != null) return FailWord("convertTextToTable", rngErr);
                                if (string.IsNullOrWhiteSpace(NormalizeWordText(range!.Text).Trim()))
                                {
                                    return FailWord("convertTextToTable", "Vùng chọn hoặc đoạn văn trống, không thể chuyển thành bảng.");
                                }
                            }

                            var sepNorm = (request.Separator ?? string.Empty).Trim().ToLowerInvariant();
                            object sepObj = sepNorm switch
                            {
                                "tab" => Word.WdTableFieldSeparator.wdSeparateByTabs,
                                "comma" => Word.WdTableFieldSeparator.wdSeparateByCommas,
                                "semicolon" => ";",
                                "paragraph" => Word.WdTableFieldSeparator.wdSeparateByParagraphs,
                                _ => (range!.Text ?? string.Empty).Contains("\t")
                                    ? (object)Word.WdTableFieldSeparator.wdSeparateByTabs
                                    : ((range.Text ?? string.Empty).Contains(",")
                                        ? (object)Word.WdTableFieldSeparator.wdSeparateByCommas
                                        : Word.WdTableFieldSeparator.wdSeparateByParagraphs)
                            };

                            var tbl = InvokeComWithRetry(() => range!.ConvertToTable(ref sepObj));
                            tbl.Borders.Enable = 1;
                            tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
                            return OkWord("convertTextToTable", $"Đã chuyển văn bản thành bảng {tbl.Rows.Count}x{tbl.Columns.Count}.");
                        }
                        case "crossreference":
                        {
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("crossReference", rngErr);

                            var refTypeNorm = (request.ReferenceType ?? "heading").Trim().ToLowerInvariant();
                            object refTypeObj;
                            Word.WdReferenceKind defaultKind;
                            switch (refTypeNorm)
                            {
                                case "heading":
                                    refTypeObj = Word.WdReferenceType.wdRefTypeHeading;
                                    defaultKind = Word.WdReferenceKind.wdContentText;
                                    break;
                                case "table":
                                    refTypeObj = Word.WdCaptionLabelID.wdCaptionTable;
                                    defaultKind = Word.WdReferenceKind.wdEntireCaption;
                                    break;
                                case "figure":
                                    refTypeObj = Word.WdCaptionLabelID.wdCaptionFigure;
                                    defaultKind = Word.WdReferenceKind.wdEntireCaption;
                                    break;
                                case "bookmark":
                                    refTypeObj = Word.WdReferenceType.wdRefTypeBookmark;
                                    defaultKind = Word.WdReferenceKind.wdContentText;
                                    break;
                                case "footnote":
                                    refTypeObj = Word.WdReferenceType.wdRefTypeFootnote;
                                    defaultKind = Word.WdReferenceKind.wdFootnoteNumber;
                                    break;
                                case "endnote":
                                    refTypeObj = Word.WdReferenceType.wdRefTypeEndnote;
                                    defaultKind = Word.WdReferenceKind.wdEndnoteNumber;
                                    break;
                                default:
                                    return FailWord("crossReference", $"ReferenceType '{request.ReferenceType}' không hợp lệ (heading, table, bookmark, footnote).");
                            }

                            var refKind = ParseReferenceKind(request.ReferenceKind, defaultKind);

                            object refItemObj;
                            if (refTypeNorm == "bookmark" && !string.IsNullOrWhiteSpace(request.BookmarkName) && !request.ReferenceItem.HasValue)
                            {
                                var bmName = request.BookmarkName!.Trim();
                                if (!doc.Bookmarks.Exists(bmName))
                                {
                                    return FailWord("crossReference", $"Không tìm thấy bookmark '{bmName}'.");
                                }
                                refItemObj = bmName;
                            }
                            else
                            {
                                var itemsObj = doc.GetCrossReferenceItems(ref refTypeObj);
                                var itemCount = itemsObj is Array arr ? arr.Length : 0;
                                if (itemCount == 0 && refTypeNorm == "table")
                                {
                                    object viTable = "Bảng";
                                    var viItems = doc.GetCrossReferenceItems(ref viTable);
                                    if (viItems is Array viArr && viArr.Length > 0)
                                    {
                                        refTypeObj = viTable;
                                        itemCount = viArr.Length;
                                    }
                                }
                                if (itemCount == 0)
                                {
                                    return FailWord("crossReference", $"Không tìm thấy mục nào thuộc loại '{refTypeNorm}' để tham chiếu chéo.");
                                }

                                var itemIdx = request.ReferenceItem ?? 1;
                                if (itemIdx < 1 || itemIdx > itemCount)
                                {
                                    return FailWord("crossReference", $"ReferenceItem {itemIdx} không hợp lệ (hợp lệ: 1..{itemCount}).");
                                }
                                refItemObj = itemIdx;
                            }

                            object insertAsHyperlink = true;
                            object includePosition = false;
                            object separateNumbers = false;
                            object separatorString = " ";
                            InvokeComWithRetry(() => range!.InsertCrossReference(
                                ref refTypeObj,
                                refKind,
                                ref refItemObj,
                                ref insertAsHyperlink,
                                ref includePosition,
                                ref separateNumbers,
                                ref separatorString));
                            return OkWord("crossReference", $"Đã chèn tham chiếu chéo ({refTypeNorm}).");
                        }
                        case "symbol":
                        {
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("symbol", rngErr);

                            if (!request.SymbolCode.HasValue && !string.IsNullOrEmpty(request.Text))
                            {
                                InvokeComWithRetry(() =>
                                {
                                    range!.Text = request.Text!;
                                    if (!string.IsNullOrWhiteSpace(request.FontName))
                                    {
                                        range.Font.Name = request.FontName!.Trim();
                                    }
                                });
                                return OkWord("symbol", $"Đã chèn ký tự '{request.Text}'.");
                            }

                            var code = request.SymbolCode ?? 0x2611;
                            object fontObj = string.IsNullOrWhiteSpace(request.FontName) ? Type.Missing : request.FontName!.Trim();
                            object unicodeObj = true;
                            object biasObj = Type.Missing;
                            InvokeComWithRetry(() => range!.InsertSymbol(code, ref fontObj, ref unicodeObj, ref biasObj));
                            return OkWord("symbol", $"Đã chèn ký tự U+{code:X4}.");
                        }
                        case "signatureline":
                        {
                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("signatureLine", rngErr);

                            InvokeComWithRetry(() =>
                            {
                                var tbl = doc.Tables.Add(range!, 2, 2);
                                tbl.Borders.Enable = 0;
                                tbl.Range.Font.Name = string.IsNullOrWhiteSpace(request.FontName) ? "Times New Roman" : request.FontName!.Trim();
                                tbl.Range.Font.Size = 13f;
                                tbl.Range.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                                var hasLeftRole = !string.IsNullOrWhiteSpace(request.Organization);
                                var leftRole = hasLeftRole ? request.Organization!.Trim().ToUpperInvariant() : string.Empty;
                                var rightRole = string.IsNullOrWhiteSpace(request.RoleTitle)
                                    ? "NGƯỜI KÝ DUYỆT"
                                    : request.RoleTitle!.Trim().ToUpperInvariant();
                                var signer = string.IsNullOrWhiteSpace(request.SignerName)
                                    ? string.Empty
                                    : request.SignerName!.Trim();

                                var c11 = tbl.Cell(1, 1).Range;
                                c11.Text = leftRole;
                                c11.Font.Bold = hasLeftRole ? 1 : 0;
                                c11.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                                var c12 = tbl.Cell(1, 2).Range;
                                c12.Text = rightRole + "\r(Ký, ghi rõ họ tên)";
                                c12.Font.Bold = 1;
                                if (c12.Paragraphs.Count >= 2)
                                {
                                    c12.Paragraphs[2].Range.Font.Bold = 0;
                                    c12.Paragraphs[2].Range.Font.Italic = 1;
                                }
                                c12.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                                var c21 = tbl.Cell(2, 1).Range;
                                c21.Text = string.Empty;
                                c21.ParagraphFormat.SpaceBefore = 36f;

                                var c22 = tbl.Cell(2, 2).Range;
                                c22.Text = signer;
                                c22.Font.Bold = 1;
                                c22.ParagraphFormat.SpaceBefore = 36f;
                                c22.ParagraphFormat.Alignment = Word.WdParagraphAlignment.wdAlignParagraphCenter;

                                tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
                            });
                            return OkWord("signatureLine", "Đã chèn khung ký duyệt 2 cột.");
                        }
                        case "inserttextfile":
                        {
                            var pathCheck = WordPathGuard.ValidateSafeInputPath(
                                request.FilePath,
                                GetActiveDocumentDirectory(doc),
                                null,
                                ".docx", ".doc", ".txt", ".rtf");
                            if (!pathCheck.IsValid)
                            {
                                return FailWord("insertTextFile", pathCheck.Error ?? "Đường dẫn file không hợp lệ.");
                            }

                            var range = ResolveInsertionEndRange(doc, request.ParagraphIndex, out var rngErr);
                            if (rngErr != null) return FailWord("insertTextFile", rngErr);

                            var ext = Path.GetExtension(pathCheck.FullPath).ToLowerInvariant();
                            if (ext == ".txt")
                            {
                                var textContent = File.ReadAllText(pathCheck.FullPath, Encoding.UTF8);
                                InvokeComWithRetry(() => range!.Text = CleanTextForWord(textContent));
                            }
                            else
                            {
                                InvokeComWithRetry(() => range!.InsertFile(pathCheck.FullPath, Link: false, Attachment: false));
                            }
                            return OkWord("insertTextFile", $"Đã chèn nội dung từ file '{Path.GetFileName(pathCheck.FullPath)}'.");
                        }
                        default:
                            return FailWord(action, $"Hành động tiện ích '{action}' không được hỗ trợ.");
                    }
                }
                catch (COMException ex)
                {
                    return FailWord(action, $"Lỗi Word COM khi thực hiện '{action}': {ex.Message}");
                }
            });
        }, ct);

        public Task<HostActionResult> InsertTableAsync(List<string> headers, List<List<string>> rows, string? title = null, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            EnsureDocumentOpen();
            var colCount = Math.Max(headers?.Count ?? 0, rows?.Count > 0 ? rows[0].Count : 0);
            if (colCount <= 0)
            {
                return new HostActionResult { Success = false, Host = "word", Error = "Dữ liệu bảng rỗng." };
            }

            var totalRows = (headers != null && headers.Count > 0 ? 1 : 0) + (rows?.Count ?? 0);
            var undo = _app.UndoRecord;
            undo.StartCustomRecord("Gemini AI Tạo Bảng Word");
            try
            {
                var doc = _app.ActiveDocument;
                var range = _app.Selection.Range.Duplicate;
                range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);

                if (!string.IsNullOrWhiteSpace(title))
                {
                    range.Text = title!.Trim() + "\r";
                    range.Font.Name = "Times New Roman";
                    range.Font.Bold = 1;
                    range.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                }

                var tbl = doc.Tables.Add(range, totalRows, colCount);
                tbl.Borders.Enable = 1;
                tbl.Range.Font.Name = "Times New Roman";
                tbl.Range.Font.Size = 12f;

                var rowIdx = 1;
                if (headers != null && headers.Count > 0)
                {
                    for (var c = 0; c < Math.Min(colCount, headers.Count); c++)
                    {
                        var cell = tbl.Cell(1, c + 1);
                        cell.Range.Text = headers[c] ?? string.Empty;
                        cell.Range.Font.Bold = 1;
                        cell.Shading.BackgroundPatternColor = (Word.WdColor)ColorTranslator.ToOle(Color.FromArgb(242, 244, 247));
                    }
                    rowIdx = 2;
                }

                if (rows != null)
                {
                    foreach (var r in rows)
                    {
                        for (var c = 0; c < Math.Min(colCount, r.Count); c++)
                        {
                            tbl.Cell(rowIdx, c + 1).Range.Text = r[c] ?? string.Empty;
                        }
                        rowIdx++;
                    }
                }

                tbl.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow);
                return new HostActionResult { Success = true, Host = "word", Action = "createTable", Message = $"Đã chèn bảng {totalRows}x{colCount} vào Word." };
            }
            finally
            {
                undo.EndCustomRecord();
            }
        }, ct);

        public Task<HostActionResult> InsertProcessDiagramAsync(string? title, List<ProcessDiagramStep> steps, CancellationToken ct = default)
        {
            var headers = new List<string> { "Bước", "Giai đoạn", "Phụ trách", "Hành động & Kết quả" };
            var rows = new List<List<string>>();
            if (steps != null)
            {
                for (var i = 0; i < steps.Count; i++)
                {
                    var st = steps[i];
                    var detail = string.IsNullOrWhiteSpace(st.Outcome) ? (st.Action ?? string.Empty) : $"{st.Action} → {st.Outcome}";
                    rows.Add(new List<string>
                    {
                        string.IsNullOrWhiteSpace(st.Step) ? (i + 1).ToString() : st.Step!,
                        st.Title ?? string.Empty,
                        st.Actor ?? string.Empty,
                        detail
                    });
                }
            }
            return InsertTableAsync(headers, rows, title ?? "Sơ đồ quy trình", ct);
        }

        public Task<HostActionResult> UndoLastDocumentReplaceAsync(CancellationToken ct = default) => RestoreWordWriteAsync(null, ct);

        public Task<WordLayoutAuditResult> AuditWordLayoutAsync(string fontName = "Times New Roman", CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var result = new WordLayoutAuditResult();
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                result.IsClean = true;
                return result;
            }

            var doc = _app.ActiveDocument;
            var allText = new List<string>();
            var idx = 0;
            foreach (Word.Paragraph p in doc.Paragraphs)
            {
                var raw = p.Range.Text ?? string.Empty;
                var trimmed = raw.Replace("\r", string.Empty).Replace("\a", string.Empty).Trim();
                allText.Add(trimmed);

                if (raw.Contains("\v") || raw.Contains("\\n"))
                {
                    result.Issues.Add(new WordLayoutIssue
                    {
                        Type = "UNRESOLVED_LINE_BREAK",
                        Index = idx,
                        Text = trimmed.Length > 100 ? trimmed.Substring(0, 100) : trimmed,
                        Message = "Đoạn văn chứa ký tự ngắt dòng mềm (\\v) hoặc literal '\\n'."
                    });
                }

                var hasDots = Regex.IsMatch(trimmed, @"(?:\.\s*){3,}|_{3,}|…{2,}");
                if (p.Format.Alignment == Word.WdParagraphAlignment.wdAlignParagraphJustify &&
                    (hasDots || trimmed.EndsWith(":", StringComparison.Ordinal)))
                {
                    result.Issues.Add(new WordLayoutIssue
                    {
                        Type = "STRETCHED_JUSTIFIED_FIELD",
                        Index = idx,
                        Text = trimmed.Length > 100 ? trimmed.Substring(0, 100) : trimmed,
                        Message = "Đoạn chứa dấu chấm điền hoặc kết thúc bằng ':' đang căn đều hai bên gây giãn chữ."
                    });
                }
                idx++;
            }

            result.ActualText = string.Join("\n", allText);
            result.IsClean = result.Issues.Count == 0;
            return result;
        }, ct);

        public Task<WordLayoutAuditResult> LintAndFixWordDocumentAsync(string fontName = "Times New Roman", CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            var doc = _app.ActiveDocument;
            var fixedIssues = new List<WordLayoutIssue>();
            if (doc != null)
            {
                foreach (Word.Paragraph p in doc.Paragraphs)
                {
                    var text = NormalizeWordText(p.Range.Text).Trim();
                    if (p.Format.Alignment == Word.WdParagraphAlignment.wdAlignParagraphJustify &&
                        (Regex.IsMatch(text, @"(?:\.\s*){3,}|_{3,}|…{2,}") || text.EndsWith(":", StringComparison.Ordinal)))
                    {
                        p.Format.Alignment = Word.WdParagraphAlignment.wdAlignParagraphLeft;
                        fixedIssues.Add(new WordLayoutIssue
                        {
                            Type = "STRETCHED_JUSTIFIED_FIELD",
                            Text = text.Length > 80 ? text.Substring(0, 80) : text,
                            Message = "Đã tự sửa căn trái chống toạc chữ cho dòng trường điền."
                        });
                    }
                }
            }

            return new WordLayoutAuditResult
            {
                IsClean = true,
                ActualText = doc != null ? NormalizeWordText(doc.Content.Text) : string.Empty,
                FixedIssues = fixedIssues
            };
        }, ct);

        public async Task<WordInspectAuditResult> InspectDocumentForAuditAsync(string? originalText, string fontName = "Times New Roman", CancellationToken ct = default)
        {
            var layoutAudit = await AuditWordLayoutAsync(fontName, ct).ConfigureAwait(false);
            return new WordInspectAuditResult
            {
                IsClean = layoutAudit.IsClean,
                CurrentText = layoutAudit.ActualText,
                Issues = layoutAudit.Issues,
                MechanicalIssues = layoutAudit.Issues
            };
        }

        private HostActionResult ExecuteWithUndo(string undoTitle, Func<HostActionResult> work)
        {
            var undo = _app.UndoRecord;
            try
            {
                var previousScreenUpdating = _app.ScreenUpdating;
                InvokeComWithRetry(() => undo.StartCustomRecord(undoTitle));
                HostActionResult result;
                try
                {
                    _app.ScreenUpdating = false;
                    result = work();
                }
                finally
                {
                    try { InvokeComWithRetry(() => undo.EndCustomRecord()); }
                    finally { try { _app.ScreenUpdating = previousScreenUpdating; } catch { } }
                }
                result.SupportsWordNativeUndo = result.Success;
                return result;
            }
            finally { ReleaseWordReference(undo); }
        }

        private static void ReleaseWordReference(object? value)
        {
            if (value != null && Marshal.IsComObject(value))
                try { Marshal.ReleaseComObject(value); } catch (InvalidComObjectException) { }
        }

        private static HostActionResult OkWord(string action, string message, object? details = null) => new HostActionResult
        {
            Success = true,
            Host = "word",
            Action = action,
            Message = message,
            Details = details
        };

        private static HostActionResult FailWord(string action, string error) => new HostActionResult
        {
            Success = false,
            Host = "word",
            Action = action,
            Error = error
        };

        private string BuildPageSetupSummary(Word.Section section)
        {
            try
            {
                var ps = section.PageSetup;
                var paper = ps.PaperSize switch
                {
                    Word.WdPaperSize.wdPaperA4 => "A4",
                    Word.WdPaperSize.wdPaperLetter => "Letter",
                    Word.WdPaperSize.wdPaperA3 => "A3",
                    Word.WdPaperSize.wdPaperLegal => "Legal",
                    _ => $"{Math.Round(_app.PointsToCentimeters(ps.PageWidth), 1):0.#}x{Math.Round(_app.PointsToCentimeters(ps.PageHeight), 1):0.#}cm"
                };
                var orient = ps.Orientation == Word.WdOrientation.wdOrientLandscape ? "Landscape" : "Portrait";
                var top = Math.Round(_app.PointsToCentimeters(ps.TopMargin), 2);
                var bottom = Math.Round(_app.PointsToCentimeters(ps.BottomMargin), 2);
                var left = Math.Round(_app.PointsToCentimeters(ps.LeftMargin), 2);
                var right = Math.Round(_app.PointsToCentimeters(ps.RightMargin), 2);
                return string.Format(
                    System.Globalization.CultureInfo.InvariantCulture,
                    "{0}, {1}, Lề (cm): Trên {2:0.##}, Dưới {3:0.##}, Trái {4:0.##}, Phải {5:0.##}",
                    paper, orient, top, bottom, left, right);
            }
            catch
            {
                return "Không đọc được thông số trang";
            }
        }

        private static string SummarizeHeadersFooters(Word.Document doc, bool isHeader)
        {
            var secCount = doc.Sections.Count;
            if (secCount == 0) return string.Empty;
            var previews = new List<string>();
            for (var s = 1; s <= Math.Min(secCount, 3); s++)
            {
                var text = ReadHeaderFooterTextSafe(doc.Sections[s], isHeader);
                if (!string.IsNullOrEmpty(text))
                {
                    var shortText = text.Length > 80 ? text.Substring(0, 80) + "..." : text;
                    previews.Add(secCount > 1 ? $"S{s}: {shortText}" : shortText);
                }
            }
            return previews.Count > 0 ? string.Join(" | ", previews) : "(Trống)";
        }

        private static string ReadHeaderFooterTextSafe(Word.Section section, bool isHeader)
        {
            try
            {
                var collection = isHeader ? section.Headers : section.Footers;
                var hf = collection[Word.WdHeaderFooterIndex.wdHeaderFooterPrimary];
                if (hf == null || !hf.Exists) return string.Empty;
                return NormalizeWordText(hf.Range.Text).Trim();
            }
            catch
            {
                return string.Empty;
            }
        }

        private static string GetParagraphStyleName(Word.Paragraph p)
        {
            try
            {
                return Convert.ToString(p.get_Style()?.NameLocal) ?? string.Empty;
            }
            catch
            {
                return string.Empty;
            }
        }

        private static int DetectHeadingLevel(Word.Paragraph p, string styleName)
        {
            try
            {
                var outline = (int)p.OutlineLevel;
                if (outline >= 1 && outline <= 6)
                {
                    return outline;
                }
            }
            catch
            {
                // Fallback to style name match
            }

            if (!string.IsNullOrWhiteSpace(styleName))
            {
                var m = Regex.Match(styleName, @"^(?:Heading|Tiêu đề|Đầu đề)\s*([1-6])$", RegexOptions.IgnoreCase);
                if (m.Success && int.TryParse(m.Groups[1].Value, out var lvl))
                {
                    return lvl;
                }
            }
            return 0;
        }

        private static bool IsParagraphInTable(Word.Paragraph p)
        {
            try
            {
                return (bool)p.Range.Information[Word.WdInformation.wdWithInTable];
            }
            catch
            {
                return false;
            }
        }

        private HostActionResult SortWordTable(Word.Document doc, Word.Table table, WordTableEditRequest request, CancellationToken ct)
        {
            HostActionResult Blocked(string message) =>
                new HostActionResult { Host = "word", Action = "sortRows", ErrorType = "AgentTargetBlocked", Error = message };
            var touched = false;
            try
            {
                if (doc.TrackRevisions || doc.ProtectionType != Word.WdProtectionType.wdNoProtection || table.NestingLevel != 1)
                    return Blocked("Sắp xếp giữ mẫu chưa hỗ trợ bảng lồng, tài liệu được bảo vệ hoặc đang theo dõi thay đổi.");
                var range = table.Range;
                var start = range.Start;
                var grid = WordTableGrid.Parse(range.WordOpenXML, request.TableIndex);
                var sourceFingerprint = grid.SortFingerprint;
                var fingerprint = AgentSelection.Fingerprint(start + ":" + sourceFingerprint);

                if (request.ExpectedTargetKey != null && request.ExpectedTargetKey != start.ToString() ||
                    request.ExpectedCheckpointFingerprint != null &&
                    request.ExpectedCheckpointFingerprint != AgentSelection.Fingerprint(start + ":" + grid.StructuralFingerprint) ||
                    request.ExpectedFingerprint != null && request.ExpectedFingerprint != fingerprint)
                    return Blocked("Bảng đã thay đổi sau khi xem trước. Hãy tạo lại đề xuất sắp xếp.");
                var plan = grid.Sort(request);
                if (request.PreviewOnly)
                    return OkWord("previewSortRows", plan.Summary, new AgentEditPreview
                    {
                        Fingerprint = fingerprint,
                        Summary = doc.Name + " · " + plan.Summary + (plan.Changed ? "" : "\nBảng đã theo đúng thứ tự.")
                    });
                if (request.ExpectedFingerprint == null || request.ExpectedDocumentKey == null)
                    return Blocked("Cần xem trước và xác nhận đúng bảng trước khi sắp xếp.");
                if (!plan.Changed)
                {
                    var unchanged = OkWord("sortRows", "Bảng đã theo đúng thứ tự. Không có thay đổi.");
                    unchanged.WriteCheck = new AppliedWriteCheck { Verified = true, Summary = unchanged.Message! };
                    unchanged.ContinuationFingerprint = fingerprint;
                    return unchanged;
                }
                if (_app.UndoRecord.IsRecordingCustomRecord)
                    return Blocked("Có một nhóm hoàn tác Word đang mở. Hãy thử lại sau khi nhóm đó kết thúc.");

                var expected = WordTableGrid.Parse(plan.Xml, request.TableIndex).SortFingerprint;
                var tableCount = doc.Tables.Count;
                var prefix = doc.Range(0, start).Text;
                var suffix = doc.Range(range.End, doc.Content.End).Text;
                ct.ThrowIfCancellationRequested();
                return ExecuteWithUndo("Gemini AI Sắp Xếp Bảng Word", () =>
                {
                    InvokeComWithRetry(() => table.Delete());
                    touched = true;
                    InvokeComWithRetry(() => doc.Range(start, start).InsertXML(plan.Xml));
                    if (!ReferenceEquals(_app.ActiveDocument, doc) || doc.Tables.Count != tableCount)
                        throw new InvalidOperationException("Không xác minh được bảng đích sau khi sắp xếp.");
                    var actual = doc.Tables[request.TableIndex].Range;
                    var actualGrid = WordTableGrid.Parse(actual.WordOpenXML, request.TableIndex);
                    if (actual.Start != start || actualGrid.SortFingerprint != expected ||
                        doc.Range(0, actual.Start).Text != prefix || doc.Range(actual.End, doc.Content.End).Text != suffix)
                        throw new InvalidOperationException("Thứ tự, cấu trúc, định dạng hoặc nội dung ngoài bảng không khớp bản xem trước.");

                    var result = OkWord("sortRows", "Đã sắp xếp và kiểm tra đúng lưới bảng, định dạng và dữ liệu theo bản xem trước.");
                    result.WriteCheck = new AppliedWriteCheck
                    {
                        Verified = true, Summary = result.Message!,
                        Undo = "Nhấn Ctrl+Z trong Word để hoàn tác lần sắp xếp."
                    };
                    result.ContinuationFingerprint = AgentSelection.Fingerprint(start + ":" + actualGrid.StructuralFingerprint);
                    return result;
                });
            }
            catch (Exception ex) when (ex is InvalidOperationException || ex is COMException || ex is System.Xml.XmlException)
            {
                if (!touched)
                    return Blocked(ex is InvalidOperationException ? ex.Message : "Word không đọc được bảng để sắp xếp an toàn.");
                try
                {
                    if (ReferenceEquals(_app.ActiveDocument, doc) && InvokeComWithRetry(() => doc.Undo(1)))
                        return Blocked(ex.Message + " Đã hoàn tác lần sắp xếp.");
                }
                catch (COMException) { }
                return Blocked("Không xác minh được kết quả và chưa khôi phục tự động được. Hãy kiểm tra tài liệu trước khi sửa tiếp.");
            }
        }

        private HostActionResult DeleteWordTableColumn(Word.Document doc, Word.Table table, WordTableEditRequest request, CancellationToken ct)
        {
            try
            {
                var range = table.Range;
                var grid = WordTableGrid.Parse(range.WordOpenXML, request.TableIndex);
                var fingerprint = AgentSelection.Fingerprint(range.Start + ":" + grid.StructuralFingerprint);
                if (request.ExpectedTargetKey != null && request.ExpectedTargetKey != range.Start.ToString() ||
                    request.ExpectedFingerprint != null && request.ExpectedFingerprint != fingerprint)
                    throw new InvalidOperationException("Bảng đã đổi sau khi xem trước. Hãy yêu cầu tạo bản xem trước mới.");
                var column = request.Column ?? 0;
                if (!string.IsNullOrWhiteSpace(request.ColumnText))
                {
                    var resolved = WordTableGrid.ResolveColumn(grid.Data, request.ColumnText!);
                    if (request.Column.HasValue && column != resolved)
                        throw new InvalidOperationException("Nhãn cột đã đổi vị trí. Hãy kiểm tra lại cột cần xóa.");
                    column = resolved;
                }
                if (column < 1 || column > grid.Data.ColCount || grid.Data.ColCount < 2)
                    throw new InvalidOperationException($"Cột cần xóa phải nằm trong khoảng 1–{grid.Data.ColCount} và bảng phải còn ít nhất một cột.");

                Word.Column? nativeColumn = null;
                if (table.Uniform && grid.Data.Cells.All(cell => cell.ColumnSpan == 1 && cell.VerticalMerge == null))
                {
                    try { nativeColumn = table.Columns[column]; }
                    catch (COMException ex) when ((ex.HResult & 0xffff) == 5992)
                    {
                        // Word reports mixed cell widths before any mutation.
                    }
                }
                if (nativeColumn == null && doc.TrackRevisions)
                    throw new InvalidOperationException("Bảng có ô gộp hoặc độ rộng không đều và Word đang bật Theo dõi Thay đổi.");

                if (request.PreviewOnly)
                {
                    if (doc.ProtectionType != Word.WdProtectionType.wdNoProtection || doc.TrackRevisions)
                        throw new InvalidOperationException("Tài liệu Word đang bảo vệ hoặc theo dõi thay đổi. Chưa thể xác nhận xóa cột.");
                    var selectedCells = grid.Data.Cells.Where(c => c.StartColumn == column && c.ColumnSpan == 1 &&
                        !string.IsNullOrWhiteSpace(c.Text)).Select(c => c.Text).Distinct().Take(5);
                    var spanning = grid.Data.Cells.Where(c => c.ColumnSpan > 1 && c.StartColumn <= column &&
                        column < c.StartColumn + c.ColumnSpan && !string.IsNullOrWhiteSpace(c.Text))
                        .Select(c => c.Text).Distinct().Take(3).ToArray();
                    if (nativeColumn == null) grid.DeleteColumn(column);
                    var summary = $"{doc.Name} · Bảng #{request.TableIndex} · Cột {column}\n" +
                        $"Số cột: {grid.Data.ColCount} → {grid.Data.ColCount - 1}\n" +
                        "Mẫu nội dung bị xóa: " + string.Join(", ", selectedCells);
                    if (spanning.Length > 0) summary += "\nÔ gộp thu lại: " + string.Join(", ", spanning);
                    return OkWord("previewDeleteColumn", summary, new AgentEditPreview { Fingerprint = fingerprint, Summary = summary });
                }

                var success = OkWord("deleteColumn", $"Đã xóa cột {column} của bảng #{request.TableIndex}.");
                ct.ThrowIfCancellationRequested();
                if (nativeColumn != null)
                {
                    return ExecuteWithUndo("Gemini AI Xóa Cột Word", () =>
                    {
                        InvokeComWithRetry(() => nativeColumn.Delete());
                        success.WriteCheck = new AppliedWriteCheck
                        {
                            Summary = $"Đã ghi thay đổi vào bảng #{request.TableIndex}. Chưa đọc lại được bảng.",
                            Undo = "Nhấn Ctrl+Z trong Word để hoàn tác nhóm chỉnh sửa."
                        };
                        try
                        {
                            if (!ReferenceEquals(_app.ActiveDocument, doc)) return success;
                            var actual = WordTableGrid.Parse(doc.Tables[request.TableIndex].Range.WordOpenXML, request.TableIndex).Data;
                            var remaining = grid.Data.Cells.Where(c => c.StartColumn != column)
                                .Select(c => (c.Row, c.StartColumn > column ? c.StartColumn - 1 : c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text));
                            var verified = actual.RowCount == grid.Data.RowCount && actual.ColCount == grid.Data.ColCount - 1 &&
                                actual.Cells.Select(c => (c.Row, c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text)).SequenceEqual(remaining);
                            success.WriteCheck.Verified = verified;
                            success.WriteCheck.Summary = verified
                                ? $"Đã đọc lại bảng #{request.TableIndex}: còn {actual.ColCount} cột, dữ liệu cột giữ lại khớp bản gốc."
                                : $"Đã ghi vào bảng #{request.TableIndex}, nhưng lưới hoặc dữ liệu còn lại không khớp.";
                        }
                        catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException) { }
                        return success;
                    });
                }

                var updatedXml = grid.DeleteColumn(column);
                var expected = WordTableGrid.Parse(updatedXml, request.TableIndex).Data;
                var start = range.Start;
                var tableCount = doc.Tables.Count;
                var removed = false;
                ct.ThrowIfCancellationRequested();

                try
                {
                    return ExecuteWithUndo("Gemini AI Xóa Cột Word", () =>
                    {
                        InvokeComWithRetry(() => table.Delete());
                        removed = true;
                        // Replacing an existing table range directly lets Word reuse its old grid.
                        InvokeComWithRetry(() => doc.Range(start, start).InsertXML(updatedXml));
                        if (doc.Tables.Count != tableCount)
                            throw new InvalidOperationException("Word không giữ đúng số bảng sau khi xóa cột.");

                        if (!ReferenceEquals(_app.ActiveDocument, doc))
                        {
                            success.WriteCheck = new AppliedWriteCheck
                            {
                                Summary = $"Đã ghi vào bảng #{request.TableIndex} nhưng tài liệu đang hoạt động đã thay đổi.",
                                Undo = "Trở về tài liệu vừa chỉnh sửa và nhấn Ctrl+Z nếu cần."
                            };
                            return success;
                        }

                        var actual = WordTableGrid.Parse(doc.Tables[request.TableIndex].Range.WordOpenXML, request.TableIndex).Data;
                        if (actual.RowCount != expected.RowCount || actual.ColCount != expected.ColCount ||
                            !actual.Cells.Select(c => (c.Row, c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text))
                                .SequenceEqual(expected.Cells.Select(c => (c.Row, c.StartColumn, c.ColumnSpan, c.VerticalMerge, c.Text))))
                            throw new InvalidOperationException("Word không giữ đúng lưới và nội dung bảng sau khi xóa cột.");
                        success.WriteCheck = new AppliedWriteCheck
                        {
                            Verified = true,
                            Summary = $"Đã đọc lại bảng #{request.TableIndex}: còn {actual.ColCount} cột, dữ liệu và các ô gộp giữ lại khớp lưới dự kiến.",
                            Undo = "Nhấn Ctrl+Z trong Word để hoàn tác nhóm chỉnh sửa."
                        };
                        return success;
                    });
                }
                catch (Exception ex) when (removed && (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException))
                {
                    try
                    {
                        if (InvokeComWithRetry(() => doc.Undo(1)))
                            throw new InvalidOperationException("Word không thể giữ đúng cấu trúc bảng. Đã hoàn tác thao tác xóa cột.", ex);
                    }
                    catch (COMException undoError)
                    {
                        throw new InvalidOperationException("Không xác minh được việc khôi phục bảng. Hãy kiểm tra tài liệu và dùng Hoàn tác nếu cần.", undoError);
                    }
                    throw new InvalidOperationException("Word chưa khôi phục được bảng. Hãy kiểm tra tài liệu trước khi tiếp tục.", ex);
                }
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException)
            {
                var message = ex is InvalidOperationException
                    ? ex.Message
                    : $"Word không thể xử lý an toàn cột trong bảng #{request.TableIndex}. Hãy kiểm tra bố cục và trạng thái bảo vệ của bảng.";
                var failure = FailWord("deleteColumn", message);
                failure.ErrorType = "WordTableColumnBlocked";
                return failure;
            }
        }

        private static WordTableData ReadTableData(Word.Table tbl, int tableIndex, CancellationToken ct, int maxTextRows = int.MaxValue)
        {
            ct.ThrowIfCancellationRequested();
            try
            {
                return WordTableGrid.Parse(tbl.Range.WordOpenXML, tableIndex, maxTextRows).Data;
            }
            catch (Exception ex) when (ex is COMException || ex is InvalidOperationException || ex is System.Xml.XmlException)
            {
                var data = new WordTableData
                {
                    TableIndex = tableIndex,
                    RowCount = SafeCount(() => tbl.Rows.Count),
                    ColCount = SafeCount(() => tbl.Columns.Count),
                    GridWarning = ex is InvalidOperationException ? ex.Message : "Word không đọc được lưới của bảng này."
                };
                for (var r = 1; r <= Math.Min(data.RowCount, maxTextRows); r++)
                {
                    ct.ThrowIfCancellationRequested();
                    var values = new List<string>(data.ColCount);
                    for (var c = 1; c <= data.ColCount; c++)
                        values.Add(ReadCellTextSafe(tbl, r, c, out _));
                    data.Rows.Add(values);
                }
                return data;
            }
        }

        private static string ReadCellTextSafe(Word.Table tbl, int row, int col, out bool isMerged)
        {
            try
            {
                isMerged = false;
                var raw = tbl.Cell(row, col).Range.Text;
                return NormalizeWordText(raw).Trim();
            }
            catch (COMException)
            {
                isMerged = true;
                return "[merged]";
            }
        }

        private static Word.Range GetEditableParagraphRange(Word.Paragraph p)
        {
            var r = p.Range.Duplicate;
            var raw = r.Text ?? string.Empty;
            if (raw.EndsWith("\r\a", StringComparison.Ordinal))
            {
                r.SetRange(r.Start, Math.Max(r.Start, r.End - 2));
            }
            else if (raw.EndsWith("\r", StringComparison.Ordinal) || raw.EndsWith("\a", StringComparison.Ordinal))
            {
                r.SetRange(r.Start, Math.Max(r.Start, r.End - 1));
            }
            return r;
        }

        private static void ApplyOptionalParagraphStyleAndAlign(Word.Document doc, Word.Range range, string? styleName, string? align)
        {
            if (!string.IsNullOrWhiteSpace(styleName))
            {
                ApplyStyleSafe(doc, range, styleName!);
            }
            if (!string.IsNullOrWhiteSpace(align))
            {
                ApplyAlignment(range.ParagraphFormat, align!);
            }
        }

        private static void ApplyStyleSafe(Word.Document doc, Word.Range range, string styleName)
        {
            var normalized = Regex.Replace(styleName.Trim(), @"\s+", " ").ToLowerInvariant();
            object? targetStyle = normalized switch
            {
                "heading 1" or "heading1" or "h1" or "tiêu đề 1" => Word.WdBuiltinStyle.wdStyleHeading1,
                "heading 2" or "heading2" or "h2" or "tiêu đề 2" => Word.WdBuiltinStyle.wdStyleHeading2,
                "heading 3" or "heading3" or "h3" or "tiêu đề 3" => Word.WdBuiltinStyle.wdStyleHeading3,
                "heading 4" or "heading4" or "h4" or "tiêu đề 4" => Word.WdBuiltinStyle.wdStyleHeading4,
                "heading 5" or "heading5" or "h5" or "tiêu đề 5" => Word.WdBuiltinStyle.wdStyleHeading5,
                "heading 6" or "heading6" or "h6" or "tiêu đề 6" => Word.WdBuiltinStyle.wdStyleHeading6,
                "normal" or "bình thường" or "body" => Word.WdBuiltinStyle.wdStyleNormal,
                "title" or "tiêu đề" => Word.WdBuiltinStyle.wdStyleTitle,
                "subtitle" or "phụ đề" => Word.WdBuiltinStyle.wdStyleSubtitle,
                "quote" or "trích dẫn" => Word.WdBuiltinStyle.wdStyleQuote,
                _ => null
            };

            if (targetStyle != null)
            {
                InvokeComWithRetry(() => range.set_Style(ref targetStyle));
                return;
            }

            object namedStyle = doc.Styles[styleName.Trim()];
            InvokeComWithRetry(() => range.set_Style(ref namedStyle));
        }

        private static bool ValidateTableCellBounds(int? row, int? col, int maxRows, int maxCols, out string? error)
        {
            if (!row.HasValue || row.Value < 1 || row.Value > maxRows)
            {
                error = $"Row {row} không hợp lệ (hợp lệ: 1..{maxRows}).";
                return false;
            }
            if (!col.HasValue || col.Value < 1 || col.Value > maxCols)
            {
                error = $"Column {col} không hợp lệ (hợp lệ: 1..{maxCols}).";
                return false;
            }
            error = null;
            return true;
        }

        private static bool VerifyCellText(Word.Cell cell, string expected)
        {
            try { return NormalizeWordText(cell.Range.Text).Trim() == NormalizeWordText(expected).Trim(); }
            catch (COMException) { return false; }
        }

        private void ApplyCellFormatting(Word.Cell cell, WordTableEditRequest request)
        {
            if (!string.IsNullOrWhiteSpace(request.Align))
                ApplyAlignment(cell.Range.ParagraphFormat, request.Align!);
            if (request.Bold.HasValue)
                cell.Range.Font.Bold = request.Bold.Value ? 1 : 0;
            if (!string.IsNullOrWhiteSpace(request.ShadingHex))
                ApplyShadingColor(cell.Shading, request.ShadingHex!);
            if (request.ColumnWidthCm.HasValue && request.ColumnWidthCm.Value > 0)
                cell.Width = _app.CentimetersToPoints((float)request.ColumnWidthCm.Value);
        }

        private void ApplyTableFormatting(Word.Table tbl, WordTableEditRequest request)
        {
            var rowsCount = tbl.Rows.Count;
            var colsCount = tbl.Columns.Count;
            var hasRow = request.Row.HasValue && request.Row.Value >= 1 && request.Row.Value <= rowsCount;
            var hasCol = request.Column.HasValue && request.Column.Value >= 1 && request.Column.Value <= colsCount;

            if (request.ColumnWidthCm.HasValue && request.ColumnWidthCm.Value > 0)
            {
                var pts = _app.CentimetersToPoints((float)request.ColumnWidthCm.Value);
                if (hasCol)
                {
                    SetColumnWidthSafe(tbl, request.Column!.Value, pts);
                }
                else
                {
                    for (var c = 1; c <= colsCount; c++)
                    {
                        SetColumnWidthSafe(tbl, c, pts);
                    }
                }
            }

            if (!string.IsNullOrWhiteSpace(request.Align))
            {
                if (hasRow && hasCol)
                    ApplyAlignment(tbl.Cell(request.Row!.Value, request.Column!.Value).Range.ParagraphFormat, request.Align!);
                else if (hasRow)
                    ApplyAlignment(tbl.Rows[request.Row!.Value].Range.ParagraphFormat, request.Align!);
                else if (hasCol)
                {
                    for (var r = 1; r <= rowsCount; r++)
                    {
                        try { ApplyAlignment(tbl.Cell(r, request.Column!.Value).Range.ParagraphFormat, request.Align!); }
                        catch (COMException) { }
                    }
                }
                else
                    ApplyAlignment(tbl.Range.ParagraphFormat, request.Align!);
            }

            if (request.Bold.HasValue)
            {
                var boldVal = request.Bold.Value ? 1 : 0;
                if (hasRow && hasCol)
                    tbl.Cell(request.Row!.Value, request.Column!.Value).Range.Font.Bold = boldVal;
                else if (hasRow)
                    tbl.Rows[request.Row!.Value].Range.Font.Bold = boldVal;
                else if (hasCol)
                {
                    for (var r = 1; r <= rowsCount; r++)
                    {
                        try { tbl.Cell(r, request.Column!.Value).Range.Font.Bold = boldVal; }
                        catch (COMException) { }
                    }
                }
                else
                    tbl.Range.Font.Bold = boldVal;
            }

            if (!string.IsNullOrWhiteSpace(request.ShadingHex))
            {
                if (hasRow && hasCol)
                    ApplyShadingColor(tbl.Cell(request.Row!.Value, request.Column!.Value).Shading, request.ShadingHex!);
                else if (hasRow)
                    ApplyShadingColor(tbl.Rows[request.Row!.Value].Shading, request.ShadingHex!);
                else if (hasCol)
                {
                    for (var r = 1; r <= rowsCount; r++)
                    {
                        try { ApplyShadingColor(tbl.Cell(r, request.Column!.Value).Shading, request.ShadingHex!); }
                        catch (COMException) { }
                    }
                }
                else
                    ApplyShadingColor(tbl.Shading, request.ShadingHex!);
            }

            if (request.Borders.HasValue)
            {
                tbl.Borders.Enable = request.Borders.Value ? 1 : 0;
            }

            if (request.HeaderRow.HasValue && rowsCount >= 1)
            {
                var targetRow = hasRow ? request.Row!.Value : 1;
                tbl.Rows[targetRow].HeadingFormat = request.HeaderRow.Value ? -1 : 0;
            }
        }

        private static void SetColumnWidthSafe(Word.Table tbl, int colIndex, float pts)
        {
            try
            {
                tbl.Columns[colIndex].Width = pts;
            }
            catch (COMException)
            {
                var rows = tbl.Rows.Count;
                for (var r = 1; r <= rows; r++)
                {
                    try { tbl.Cell(r, colIndex).Width = pts; }
                    catch (COMException) { }
                }
            }
        }

        private static List<Word.Section> GetTargetSections(Word.Document doc, int? sectionIndex, out string? error)
        {
            var result = new List<Word.Section>();
            var secCount = doc.Sections.Count;
            if (sectionIndex.HasValue && sectionIndex.Value > 0)
            {
                if (sectionIndex.Value > secCount)
                {
                    error = $"SectionIndex {sectionIndex.Value} không hợp lệ (tài liệu có {secCount} section).";
                    return result;
                }
                result.Add(doc.Sections[sectionIndex.Value]);
                error = null;
                return result;
            }

            for (var s = 1; s <= secCount; s++)
            {
                result.Add(doc.Sections[s]);
            }
            error = null;
            return result;
        }

        private static void UpdateHeaderFooterContent(Word.Document doc, Word.HeaderFooter hf, string? text, string? align, bool addPageNumber)
        {
            var r = hf.Range;
            r.Text = CleanTextForWord(text);

            if (addPageNumber)
            {
                var endRange = hf.Range;
                endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                if (!string.IsNullOrEmpty(text))
                {
                    endRange.Text = " — Trang ";
                    endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                }
                object fieldPage = Word.WdFieldType.wdFieldPage;
                object fieldNumPages = Word.WdFieldType.wdFieldNumPages;
                object preserve = true;
                object missing = Type.Missing;

                doc.Fields.Add(endRange, ref fieldPage, ref missing, ref preserve);
                var sepRange = hf.Range;
                sepRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                sepRange.Text = " / ";
                sepRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                doc.Fields.Add(sepRange, ref fieldNumPages, ref missing, ref preserve);
            }

            if (!string.IsNullOrWhiteSpace(align))
            {
                ApplyAlignment(hf.Range.ParagraphFormat, align!);
            }
        }

        private Word.Range? ResolveParagraphRangeOrSelection(Word.Document doc, int? startParagraph, int? endParagraph, out string? error)
        {
            if (!startParagraph.HasValue)
            {
                error = null;
                return _app.Selection.Range.Duplicate;
            }

            var pCount = doc.Paragraphs.Count;
            if (startParagraph.Value < 1 || startParagraph.Value > pCount)
            {
                error = $"ParagraphIndex {startParagraph.Value} không hợp lệ (hợp lệ: 1..{pCount}).";
                return null;
            }

            var endIdx = endParagraph ?? startParagraph.Value;
            if (endIdx < startParagraph.Value || endIdx > pCount)
            {
                error = $"EndParagraphIndex {endIdx} không hợp lệ (hợp lệ: {startParagraph.Value}..{pCount}).";
                return null;
            }

            error = null;
            if (startParagraph.Value == endIdx)
            {
                return GetEditableParagraphRange(doc.Paragraphs[startParagraph.Value]);
            }

            var first = doc.Paragraphs[startParagraph.Value].Range;
            var last = GetEditableParagraphRange(doc.Paragraphs[endIdx]);
            return doc.Range(first.Start, Math.Max(first.Start, last.End));
        }

        private Word.Range? ResolveInsertionEndRange(Word.Document doc, int? paragraphIndex, out string? error)
        {
            if (!paragraphIndex.HasValue)
            {
                error = null;
                var sel = _app.Selection.Range.Duplicate;
                try
                {
                    if (sel.OMaths != null && sel.OMaths.Count > 0)
                    {
                        var safeEnd = Math.Max(0, doc.Content.End - 1);
                        var endRange = doc.Range(safeEnd, safeEnd);
                        endRange.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                        return endRange;
                    }
                }
                catch
                {
                    // Fallback to collapsed selection
                }
                sel.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                return sel;
            }

            var pCount = doc.Paragraphs.Count;
            if (paragraphIndex.Value < 1 || paragraphIndex.Value > pCount)
            {
                error = $"ParagraphIndex {paragraphIndex.Value} không hợp lệ (hợp lệ: 1..{pCount}).";
                return null;
            }

            error = null;
            var p = doc.Paragraphs[paragraphIndex.Value];
            if (paragraphIndex.Value < pCount && !IsParagraphInTable(p))
            {
                var r = p.Range.Duplicate;
                r.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
                return r;
            }

            var editable = GetEditableParagraphRange(p);
            editable.Collapse(Word.WdCollapseDirection.wdCollapseEnd);
            return editable;
        }

        private static Word.Range? ResolveParagraphStartRange(Word.Document doc, int paragraphIndex, out string? error)
        {
            var pCount = doc.Paragraphs.Count;
            if (paragraphIndex < 1 || paragraphIndex > pCount)
            {
                error = $"ParagraphIndex {paragraphIndex} không hợp lệ (hợp lệ: 1..{pCount}).";
                return null;
            }

            error = null;
            var r = doc.Paragraphs[paragraphIndex].Range.Duplicate;
            r.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            return r;
        }

        private Word.Range CollapseSelectionStart()
        {
            var r = _app.Selection.Range.Duplicate;
            r.Collapse(Word.WdCollapseDirection.wdCollapseStart);
            return r;
        }

        private static Word.WdParagraphAlignment ParseAlignment(string align) => align.Trim().ToLowerInvariant() switch
        {
            "center" => Word.WdParagraphAlignment.wdAlignParagraphCenter,
            "right" => Word.WdParagraphAlignment.wdAlignParagraphRight,
            "justify" => Word.WdParagraphAlignment.wdAlignParagraphJustify,
            _ => Word.WdParagraphAlignment.wdAlignParagraphLeft
        };

        private static string FormatAlignmentName(Word.WdParagraphAlignment alignment) => alignment switch
        {
            Word.WdParagraphAlignment.wdAlignParagraphCenter => "center",
            Word.WdParagraphAlignment.wdAlignParagraphRight => "right",
            Word.WdParagraphAlignment.wdAlignParagraphJustify => "justify",
            _ => "left"
        };

        private static void ApplyAlignment(Word.ParagraphFormat pf, string align) =>
            pf.Alignment = ParseAlignment(align);

        private void EnsureDocumentOpen()
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                throw new InvalidOperationException("NOT_IN_WORD: Chưa có tài liệu Word nào đang mở.");
            }
        }

        private static void ApplyFormatToRange(Word.Range range, WordFormatOptions fmt)
        {
            if (!string.IsNullOrWhiteSpace(fmt.FontName)) range.Font.Name = fmt.FontName;
            if (fmt.FontSize.HasValue && fmt.FontSize.Value > 0) range.Font.Size = (float)fmt.FontSize.Value;
            if (fmt.Bold.HasValue) range.Font.Bold = fmt.Bold.Value ? 1 : 0;
            if (fmt.Italic.HasValue) range.Font.Italic = fmt.Italic.Value ? 1 : 0;
            if (!string.IsNullOrWhiteSpace(fmt.FontColor)) ApplyFontColor(range.Font, fmt.FontColor!);

            if (!string.IsNullOrWhiteSpace(fmt.Align))
            {
                ApplyAlignment(range.ParagraphFormat, fmt.Align!);
            }
        }

        private static void ApplyFontColor(Word.Font font, string colorStr)
        {
            font.Color = ToWdColor(colorStr, Color.Black);
        }

        private static void ApplyShadingColor(Word.Shading shading, string colorStr)
        {
            shading.BackgroundPatternColor = ToWdColor(colorStr, Color.White);
        }

        private static Word.WdColor ToWdColor(string colorStr, Color fallback) =>
            (Word.WdColor)ToOleRgb(colorStr, fallback);

        private static int ToOleRgb(string colorStr, Color fallback) =>
            ColorTranslator.ToOle(ParseColor(colorStr, fallback));

        private static Color ParseColor(string colorStr, Color fallback)
        {
            var clean = colorStr.Trim().ToLowerInvariant();
            return clean switch
            {
                "black" or "đen" => Color.Black,
                "red" or "đỏ" => Color.Red,
                "blue" or "xanh" => Color.FromArgb(0, 112, 192),
                "white" or "trắng" => Color.White,
                _ => ParseHexColorOrDefault(clean, fallback)
            };
        }

        private static string? GetActiveDocumentDirectory(Word.Document doc)
        {
            try
            {
                return string.IsNullOrWhiteSpace(doc.Path) ? null : doc.Path;
            }
            catch
            {
                return null;
            }
        }

        private static string DetectImageExtensionFromDataUri(string raw)
        {
            if (raw.IndexOf("image/jpeg", StringComparison.OrdinalIgnoreCase) >= 0 ||
                raw.IndexOf("image/jpg", StringComparison.OrdinalIgnoreCase) >= 0) return ".jpg";
            if (raw.IndexOf("image/gif", StringComparison.OrdinalIgnoreCase) >= 0) return ".gif";
            if (raw.IndexOf("image/bmp", StringComparison.OrdinalIgnoreCase) >= 0) return ".bmp";
            return ".png";
        }

        private static bool TryParseWrapType(string raw, out Word.WdWrapType wrapType)
        {
            switch (raw.Trim().ToLowerInvariant())
            {
                case "inline":
                    wrapType = Word.WdWrapType.wdWrapInline;
                    return true;
                case "square":
                    wrapType = Word.WdWrapType.wdWrapSquare;
                    return true;
                case "tight":
                    wrapType = Word.WdWrapType.wdWrapTight;
                    return true;
                case "topbottom":
                case "top_bottom":
                    wrapType = Word.WdWrapType.wdWrapTopBottom;
                    return true;
                case "behind":
                    wrapType = Word.WdWrapType.wdWrapBehind;
                    return true;
                case "infront":
                case "in_front":
                case "front":
                    wrapType = Word.WdWrapType.wdWrapFront;
                    return true;
                default:
                    wrapType = Word.WdWrapType.wdWrapInline;
                    return false;
            }
        }

        private static bool TryParseChartType(string? raw, out Office.XlChartType chartType)
        {
            var norm = string.IsNullOrWhiteSpace(raw) ? "column" : raw!.Trim().ToLowerInvariant();
            switch (norm)
            {
                case "column":
                    chartType = Office.XlChartType.xlColumnClustered;
                    return true;
                case "bar":
                    chartType = Office.XlChartType.xlBarClustered;
                    return true;
                case "line":
                    chartType = Office.XlChartType.xlLine;
                    return true;
                case "pie":
                    chartType = Office.XlChartType.xlPie;
                    return true;
                case "area":
                    chartType = Office.XlChartType.xlArea;
                    return true;
                case "scatter":
                    chartType = Office.XlChartType.xlXYScatter;
                    return true;
                case "doughnut":
                    chartType = Office.XlChartType.xlDoughnut;
                    return true;
                default:
                    chartType = Office.XlChartType.xlColumnClustered;
                    return false;
            }
        }

        private static string ColumnIndexToLetters(int columnIndex)
        {
            var sb = new StringBuilder();
            var col = Math.Max(1, columnIndex);
            while (col > 0)
            {
                var rem = (col - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                col = (col - 1) / 26;
            }
            return sb.ToString();
        }

        private Office.SmartArtLayout? FindSmartArtLayout(string? requestedLayout)
        {
            var key = string.IsNullOrWhiteSpace(requestedLayout) ? "hierarchy" : requestedLayout!.Trim();
            var norm = key.ToLowerInvariant();
            var suffix = norm switch
            {
                "hierarchy" => "/hierarchy1",
                "orgchart" or "org_chart" => "/orgChart1",
                "horizontalhierarchy" or "horizontal_hierarchy" => "/hierarchy2",
                "labeledhierarchy" or "labeled_hierarchy" => "/hierarchy6",
                "process" => "/process1",
                "cycle" => "/cycle2",
                "list" => "/list1",
                _ => key.StartsWith("/", StringComparison.Ordinal) ? key : "/" + key
            };
            var fallbackCategory = norm switch
            {
                "hierarchy" or "orgchart" or "org_chart" or "horizontalhierarchy" or "horizontal_hierarchy" or "labeledhierarchy" or "labeled_hierarchy" => "Hierarchy",
                "process" => "Process",
                "cycle" => "Cycle",
                "list" => "List",
                _ => null
            };

            Office.SmartArtLayout? byName = null;
            Office.SmartArtLayout? byCategory = null;
            Office.SmartArtLayout? firstLayout = null;

            foreach (Office.SmartArtLayout layout in _app.SmartArtLayouts)
            {
                firstLayout ??= layout;
                var id = layout.Id ?? string.Empty;
                if (id.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
                {
                    return layout;
                }
                if (byName == null && !string.IsNullOrEmpty(layout.Name) &&
                    layout.Name.IndexOf(key, StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    byName = layout;
                }
                if (byCategory == null && fallbackCategory != null &&
                    string.Equals(layout.Category, fallbackCategory, StringComparison.OrdinalIgnoreCase))
                {
                    byCategory = layout;
                }
            }

            return byName ?? byCategory ?? firstLayout;
        }

        private sealed class SmartArtTreeItem
        {
            public string Label { get; set; } = string.Empty;
            public List<SmartArtTreeItem> Children { get; } = new List<SmartArtTreeItem>();
        }

        private static List<SmartArtTreeItem> BuildSmartArtTree(List<WordSmartArtNode>? nodes)
        {
            var roots = new List<SmartArtTreeItem>();
            if (nodes == null || nodes.Count == 0) return roots;

            var byId = new Dictionary<string, SmartArtTreeItem>(StringComparer.OrdinalIgnoreCase);
            var items = new List<(WordSmartArtNode Source, SmartArtTreeItem Item)>(nodes.Count);

            SmartArtTreeItem ConvertNode(WordSmartArtNode src)
            {
                var item = new SmartArtTreeItem { Label = src.Label ?? string.Empty };
                if (!string.IsNullOrWhiteSpace(src.Id))
                {
                    byId[src.Id.Trim()] = item;
                }
                if (src.Children != null)
                {
                    foreach (var child in src.Children)
                    {
                        item.Children.Add(ConvertNode(child));
                    }
                }
                return item;
            }

            foreach (var node in nodes)
            {
                items.Add((node, ConvertNode(node)));
            }

            foreach (var (src, item) in items)
            {
                if (!string.IsNullOrWhiteSpace(src.ParentId) &&
                    byId.TryGetValue(src.ParentId!.Trim(), out var parentItem) &&
                    !ReferenceEquals(parentItem, item))
                {
                    parentItem.Children.Add(item);
                }
                else
                {
                    roots.Add(item);
                }
            }

            return roots;
        }

        private static bool TryParseAutoShapeType(string kind, out Office.MsoAutoShapeType shapeType)
        {
            switch (kind)
            {
                case "rectangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeRectangle;
                    return true;
                case "roundedrectangle":
                case "rounded_rectangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeRoundedRectangle;
                    return true;
                case "oval":
                case "circle":
                case "ellipse":
                    shapeType = Office.MsoAutoShapeType.msoShapeOval;
                    return true;
                case "diamond":
                    shapeType = Office.MsoAutoShapeType.msoShapeDiamond;
                    return true;
                case "triangle":
                    shapeType = Office.MsoAutoShapeType.msoShapeIsoscelesTriangle;
                    return true;
                case "rightarrow":
                case "right_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeRightArrow;
                    return true;
                case "leftarrow":
                case "left_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeLeftArrow;
                    return true;
                case "uparrow":
                case "up_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeUpArrow;
                    return true;
                case "downarrow":
                case "down_arrow":
                    shapeType = Office.MsoAutoShapeType.msoShapeDownArrow;
                    return true;
                case "callout":
                    shapeType = Office.MsoAutoShapeType.msoShapeRoundedRectangularCallout;
                    return true;
                case "flowchartprocess":
                case "flowchart_process":
                    shapeType = Office.MsoAutoShapeType.msoShapeFlowchartProcess;
                    return true;
                case "flowchartdecision":
                case "flowchart_decision":
                    shapeType = Office.MsoAutoShapeType.msoShapeFlowchartDecision;
                    return true;
                default:
                    shapeType = Office.MsoAutoShapeType.msoShapeRectangle;
                    return false;
            }
        }

        private static Word.WdReferenceKind ParseReferenceKind(string? raw, Word.WdReferenceKind fallback)
        {
            if (string.IsNullOrWhiteSpace(raw)) return fallback;
            return raw!.Trim().ToLowerInvariant() switch
            {
                "content" or "text" => Word.WdReferenceKind.wdContentText,
                "pagenumber" or "page" => Word.WdReferenceKind.wdPageNumber,
                "entirecaption" or "caption" => Word.WdReferenceKind.wdEntireCaption,
                "labelandnumber" => Word.WdReferenceKind.wdOnlyLabelAndNumber,
                "captiontext" => Word.WdReferenceKind.wdOnlyCaptionText,
                "footnotenumber" => Word.WdReferenceKind.wdFootnoteNumber,
                "endnotenumber" => Word.WdReferenceKind.wdEndnoteNumber,
                "number" => Word.WdReferenceKind.wdNumberNoContext,
                _ => fallback
            };
        }

        private static Color ParseHexColorOrDefault(string raw, Color fallback)
        {
            try
            {
                var hex = raw.StartsWith("#", StringComparison.Ordinal)
                    ? raw
                    : (Regex.IsMatch(raw, "^[0-9a-fA-F]{6}$") ? "#" + raw : null);
                if (hex != null)
                {
                    return ColorTranslator.FromHtml(hex);
                }
            }
            catch
            {
                // Ignore invalid color
            }
            return fallback;
        }

        private static bool LooksLikeHtml(string text) =>
            !string.IsNullOrWhiteSpace(text) &&
            Regex.IsMatch(text.Trim(), @"<(?:table|div|p|section|h[1-6]|ul|ol|br|tr|td)\b", RegexOptions.IgnoreCase);

        private static string WrapHtmlBody(string html) =>
            html.IndexOf("<html", StringComparison.OrdinalIgnoreCase) >= 0
                ? html
                : $"<!DOCTYPE html><html><head><meta charset=\"utf-8\"></head><body style=\"font-family:'Times New Roman',serif;font-size:13pt;\">{html}</body></html>";

        private static string CleanTextForWord(string? raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw!.Replace("\r\n", "\r").Replace("\n", "\r").Replace("\\n", "\r");
        }

        private static string NormalizeWordText(string? raw)
        {
            if (string.IsNullOrEmpty(raw)) return string.Empty;
            return raw!.Replace("\r\n", "\n").Replace('\r', '\n').Replace("\a", string.Empty);
        }

        private static void InvokeComWithRetry(Action action)
        {
            const int rpcCallRejected = unchecked((int)0x80010001);
            const int rpcServerCallRetryLater = unchecked((int)0x8001010A);
            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    action();
                    return;
                }
                catch (COMException ex) when ((ex.ErrorCode == rpcCallRejected || ex.ErrorCode == rpcServerCallRetryLater) && attempt < 10)
                {
                    Thread.Sleep(50);
                }
            }
        }

        private static T InvokeComWithRetry<T>(Func<T> func)
        {
            const int rpcCallRejected = unchecked((int)0x80010001);
            const int rpcServerCallRetryLater = unchecked((int)0x8001010A);
            for (var attempt = 0; ; attempt++)
            {
                try
                {
                    return func();
                }
                catch (COMException ex) when ((ex.ErrorCode == rpcCallRejected || ex.ErrorCode == rpcServerCallRetryLater) && attempt < 10)
                {
                    Thread.Sleep(50);
                }
            }
        }

        private static void ReleaseComSafe(object? comObj)
        {
            if (comObj == null) return;
            try
            {
                if (Marshal.IsComObject(comObj))
                {
                    Marshal.FinalReleaseComObject(comObj);
                }
            }
            catch
            {
                // Ignore already disconnected RCWs
            }
        }

        private static void TryDeleteFile(string path)
        {
            try { if (File.Exists(path)) File.Delete(path); } catch { }
        }

        public async Task<VisualPreviewResult> CaptureVisualPreviewAsync(string? targetPageOrRange = null, CancellationToken ct = default)
        {
            var requestedPage = TryParsePositivePageNumber(targetPageOrRange);
            if (!requestedPage.HasValue)
                return await CaptureRangePreviewAsync(targetPageOrRange, ct).ConfigureAwait(false);

            var path = OfficeRuntimeFiles.CreateTemporaryPath(".pdf");
            try
            {
                var exported = await _sta.InvokeAsync(() =>
                {
                    if (_app.Documents.Count == 0) return false;
                    var doc = _app.ActiveDocument;
                    if (requestedPage.Value > doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages)) return false;
                    foreach (var section in GetTargetSections(doc, null, out _))
                    {
                        var borders = section.Borders;
                        if (!borders.EnableFirstPageInSection && !borders.EnableOtherPagesInSection) continue;
                        if (!OuterBorderEdges.Any(edge => borders[edge].LineStyle != Word.WdLineStyle.wdLineStyleNone ||
                            (int)borders[edge].ArtStyle > 0)) continue;
                        InvokeComWithRetry(() => doc.ExportAsFixedFormat(path, Word.WdExportFormat.wdExportFormatPDF,
                            Range: Word.WdExportRange.wdExportFromTo, From: requestedPage.Value, To: requestedPage.Value));
                        return true;
                    }
                    return false;
                }, ct).ConfigureAwait(false);
                if (!exported)
                    return await CaptureRangePreviewAsync(targetPageOrRange, ct).ConfigureAwait(false);

                var image = await WindowsPdfPreview.RenderPageAsync(path, ct).ConfigureAwait(false);
                return new VisualPreviewResult
                {
                    Success = true, Host = "word", MimeType = "image/png",
                    Base64Image = image.Base64, WidthPx = image.Width, HeightPx = image.Height, PageNumber = requestedPage,
                    ScopeDescription = $"Trang {requestedPage} (PDF)",
                    Message = $"Đã dựng toàn bộ trang {requestedPage} từ bản in PDF của Word, gồm vùng viền."
                };
            }
            catch (Exception ex) when (!(ex is OperationCanceledException))
            {
                var fallback = await CaptureRangePreviewAsync(targetPageOrRange, ct).ConfigureAwait(false);
                fallback.Message += $" Không xác minh được viền trang từ PDF: {ex.Message}. Ảnh phạm vi không dùng để xác nhận viền trang.";
                return fallback;
            }
            finally
            {
                try { File.Delete(path); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        private Task<VisualPreviewResult> CaptureRangePreviewAsync(string? targetPageOrRange, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            if (_app.Documents.Count == 0 || _app.ActiveDocument == null)
            {
                return new VisualPreviewResult
                {
                    Success = false,
                    Host = "word",
                    Error = "NOT_IN_WORD: Chưa có tài liệu Word nào đang mở.",
                    Message = "Chưa có tài liệu Word nào đang mở."
                };
            }

            var doc = _app.ActiveDocument;
            Word.Range? targetRange = null;
            try
            {
                ct.ThrowIfCancellationRequested();
                var totalPages = Math.Max(1, SafeGet(() => doc.ComputeStatistics(Word.WdStatistic.wdStatisticPages), 1));
                int? parsedPage = TryParsePositivePageNumber(targetPageOrRange);
                var isSelectionScope = false;

                if (parsedPage.HasValue)
                {
                    if (parsedPage.Value > totalPages)
                    {
                        return new VisualPreviewResult
                        {
                            Success = false,
                            Host = "word",
                            Error = $"Trang {parsedPage.Value} vượt quá tổng số trang ({totalPages}).",
                            Message = $"Trang {parsedPage.Value} vượt quá tổng số trang ({totalPages})."
                        };
                    }

                    targetRange = ResolvePageVisualRange(doc, parsedPage.Value);
                }
                else
                {
                    Word.Selection? sel = null;
                    Word.Range? selRange = null;
                    try
                    {
                        sel = _app.Selection;
                        selRange = sel?.Range;
                        var hasSelection = selRange != null && (
                            selRange.Start != selRange.End ||
                            SafeCount(() => selRange.InlineShapes.Count) > 0 ||
                            SafeCount(() => sel!.ShapeRange.Count) > 0);
                        if (hasSelection && selRange != null)
                        {
                            targetRange = selRange.Duplicate;
                            isSelectionScope = true;
                        }
                    }
                    catch
                    {
                        // Ignore inaccessible selection
                    }
                    finally
                    {
                        ReleaseComSafe(selRange);
                    }

                    if (targetRange == null)
                    {
                        targetRange = ResolvePageVisualRange(doc, 1);
                        parsedPage = 1;
                    }
                }

                targetRange ??= doc.Content.Duplicate;
                ct.ThrowIfCancellationRequested();

                var emfObj = InvokeComWithRetry(() => targetRange.EnhMetaFileBits);
                if (emfObj is not byte[] emfBytes || emfBytes.Length == 0)
                {
                    return new VisualPreviewResult
                    {
                        Success = false,
                        Host = "word",
                        Error = "Không trích xuất được dữ liệu ảnh (EnhMetaFileBits) từ phạm vi Word được chọn.",
                        Message = "Không thể chụp ảnh xem trước tài liệu Word."
                    };
                }

                int outWidth;
                int outHeight;
                string base64Png;
                using (var emfStream = new MemoryStream(emfBytes, writable: false))
                using (var metafile = new Metafile(emfStream))
                {
                    var srcWidth = Math.Max(1, metafile.Width);
                    var srcHeight = Math.Max(1, metafile.Height);
                    const int maxWidth = 1200;
                    outWidth = srcWidth;
                    outHeight = srcHeight;
                    if (outWidth > maxWidth)
                    {
                        outHeight = Math.Max(1, (int)Math.Round((double)srcHeight * maxWidth / srcWidth));
                        outWidth = maxWidth;
                    }

                    using var bmp = new Bitmap(outWidth, outHeight);
                    bmp.SetResolution(96f, 96f);
                    using (var g = Graphics.FromImage(bmp))
                    {
                        g.Clear(Color.White);
                        g.InterpolationMode = InterpolationMode.HighQualityBicubic;
                        g.SmoothingMode = SmoothingMode.HighQuality;
                        g.PixelOffsetMode = PixelOffsetMode.HighQuality;
                        g.DrawImage(metafile, new Rectangle(0, 0, outWidth, outHeight));
                    }

                    using var pngStream = new MemoryStream();
                    bmp.Save(pngStream, ImageFormat.Png);
                    base64Png = Convert.ToBase64String(pngStream.ToArray());
                }

                var pageNumber = SafeGet(() => (int)targetRange.Information[Word.WdInformation.wdActiveEndPageNumber], parsedPage ?? 1);
                var scopeDescription = isSelectionScope
                    ? "Vùng đang chọn (Selection)"
                    : $"Trang {pageNumber}/{totalPages}";

                return new VisualPreviewResult
                {
                    Success = true,
                    Host = "word",
                    Message = $"Đã chụp ảnh xem trước ({scopeDescription}, {outWidth}x{outHeight}px).",
                    MimeType = "image/png",
                    Base64Image = base64Png,
                    WidthPx = outWidth,
                    HeightPx = outHeight,
                    PageNumber = pageNumber,
                    ScopeDescription = scopeDescription
                };
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (COMException ex)
            {
                return new VisualPreviewResult
                {
                    Success = false,
                    Host = "word",
                    Error = $"Lỗi Word COM khi chụp ảnh xem trước: {ex.Message}",
                    Message = $"Lỗi Word COM khi chụp ảnh xem trước: {ex.Message}"
                };
            }
            catch (Exception ex)
            {
                return new VisualPreviewResult
                {
                    Success = false,
                    Host = "word",
                    Error = $"Lỗi khi chụp ảnh xem trước: {ex.Message}",
                    Message = $"Lỗi khi chụp ảnh xem trước: {ex.Message}"
                };
            }
            finally
            {
                ReleaseComSafe(targetRange);
            }
        }, ct);

        private static int? TryParsePositivePageNumber(string? raw)
        {
            if (string.IsNullOrWhiteSpace(raw)) return null;
            var trimmed = raw!.Trim();
            if (int.TryParse(trimmed, out var direct) && direct >= 1)
            {
                return direct;
            }
            var m = Regex.Match(trimmed, @"^(?:page|trang)\s*(\d+)$", RegexOptions.IgnoreCase);
            if (m.Success && int.TryParse(m.Groups[1].Value, out var matched) && matched >= 1)
            {
                return matched;
            }
            return null;
        }

        private Word.Range? ResolvePageVisualRange(Word.Document doc, int page)
        {
            Word.Range? goToRange = null;
            Word.Bookmarks? rangeBookmarks = null;
            Word.Bookmark? rangePageBm = null;
            Word.Range? oldSelRange = null;
            Word.Bookmarks? docBookmarks = null;
            Word.Bookmark? docPageBm = null;

            try
            {
                object what = Word.WdGoToItem.wdGoToPage;
                object which = Word.WdGoToDirection.wdGoToAbsolute;
                object count = page;
                object name = Type.Missing;
                goToRange = doc.GoTo(ref what, ref which, ref count, ref name);

                try
                {
                    rangeBookmarks = goToRange.Bookmarks;
                    rangePageBm = rangeBookmarks["\\Page"];
                    var pageRange = rangePageBm?.Range;
                    if (pageRange != null && pageRange.End > pageRange.Start)
                    {
                        return pageRange;
                    }
                    ReleaseComSafe(pageRange);
                }
                catch
                {
                    // Fallback to Selection-based \Page bookmark while preserving Selection
                }

                try
                {
                    oldSelRange = _app.Selection?.Range;
                    goToRange.Select();
                    docBookmarks = doc.Bookmarks;
                    docPageBm = docBookmarks["\\Page"];
                    var pageRange = docPageBm?.Range;
                    if (pageRange != null)
                    {
                        return pageRange.Duplicate;
                    }
                }
                catch
                {
                    // Fallback below
                }
                finally
                {
                    if (oldSelRange != null)
                    {
                        try { oldSelRange.Select(); } catch { }
                    }
                }

                var fallback = goToRange;
                goToRange = null;
                return fallback;
            }
            catch
            {
                try
                {
                    return doc.Content.Duplicate;
                }
                catch
                {
                    return null;
                }
            }
            finally
            {
                ReleaseComSafe(docPageBm);
                ReleaseComSafe(docBookmarks);
                ReleaseComSafe(oldSelRange);
                ReleaseComSafe(rangePageBm);
                ReleaseComSafe(rangeBookmarks);
                ReleaseComSafe(goToRange);
            }
        }

        public Task<HostActionResult> ExecuteMailMergeAsync(WordMailMergeRequest request, CancellationToken ct = default) => _sta.InvokeAsync(() =>
        {
            request ??= new WordMailMergeRequest();
            try
            {
                ct.ThrowIfCancellationRequested();
                var activeDoc = _app.Documents.Count > 0 ? _app.ActiveDocument : null;
                var activeDocDir = activeDoc != null ? GetActiveDocumentDirectory(activeDoc) : null;

                var records = ResolveMailMergeRecords(request, activeDocDir, out var dataErr);
                if (dataErr != null || records == null || records.Count == 0)
                {
                    return FailWord("word_mail_merge", dataErr ?? "Không có dữ liệu bản ghi nào để trộn thư.");
                }

                byte[] templateBytes;
                if (!string.IsNullOrWhiteSpace(request.TemplatePath))
                {
                    var tplCheck = WordPathGuard.ValidateSafeInputPath(
                        request.TemplatePath,
                        activeDocDir,
                        Environment.CurrentDirectory,
                        ".docx");
                    if (!tplCheck.IsValid)
                    {
                        return FailWord("word_mail_merge", tplCheck.Error ?? "Đường dẫn template .docx không hợp lệ.");
                    }
                    templateBytes = ReadAllBytesShared(tplCheck.FullPath);
                }
                else
                {
                    if (activeDoc == null)
                    {
                        return FailWord("word_mail_merge", "NOT_IN_WORD: Cần mở tài liệu Word mẫu hoặc truyền templatePath (.docx).");
                    }
                    templateBytes = ExtractActiveDocumentDocxBytes(activeDoc);
                }

                if (templateBytes == null || templateBytes.Length == 0)
                {
                    return FailWord("word_mail_merge", "Không đọc được nội dung file mẫu .docx để trộn thư.");
                }

                var mode = (request.OutputMode ?? "combinedDocx").Trim();
                var mergeRecords = records.Cast<IDictionary<string, string>>().ToList();

                switch (mode.ToLowerInvariant())
                {
                    case "combineddocx":
                    {
                        var outCheck = WordPathGuard.ValidateSafeOutputPath(
                            request.OutputPath,
                            activeDocDir,
                            Environment.CurrentDirectory,
                            ".docx");
                        if (!outCheck.IsValid)
                        {
                            return FailWord("word_mail_merge", outCheck.Error ?? "Đường dẫn file đích .docx không hợp lệ.");
                        }
                        if (File.Exists(outCheck.FullPath) && !request.OverwriteExisting)
                        {
                            return FailWord("word_mail_merge", $"File đích '{outCheck.FullPath}' đã tồn tại. Đặt overwriteExisting=true để ghi đè.");
                        }

                        var parentDir = Path.GetDirectoryName(outCheck.FullPath);
                        if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                        {
                            Directory.CreateDirectory(parentDir!);
                        }

                        var mergedBytes = WordMailMergeEngine.RenderCombinedRecordsDocx(templateBytes, mergeRecords, request.SeparatorType);
                        File.WriteAllBytes(outCheck.FullPath, mergedBytes);
                        return OkWord(
                            "word_mail_merge",
                            $"Đã trộn {records.Count} bản ghi thành công ra file: {outCheck.FullPath}",
                            new
                            {
                                outputMode = "combinedDocx",
                                recordCount = records.Count,
                                outputPath = outCheck.FullPath
                            });
                    }
                    case "combinedpdf":
                    {
                        var outCheck = WordPathGuard.ValidateSafeOutputPath(
                            request.OutputPath,
                            activeDocDir,
                            Environment.CurrentDirectory,
                            ".pdf");
                        if (!outCheck.IsValid)
                        {
                            return FailWord("word_mail_merge", outCheck.Error ?? "Đường dẫn file đích .pdf không hợp lệ.");
                        }
                        if (File.Exists(outCheck.FullPath) && !request.OverwriteExisting)
                        {
                            return FailWord("word_mail_merge", $"File PDF '{outCheck.FullPath}' đã tồn tại. Đặt overwriteExisting=true để ghi đè.");
                        }

                        var parentDir = Path.GetDirectoryName(outCheck.FullPath);
                        if (!string.IsNullOrWhiteSpace(parentDir) && !Directory.Exists(parentDir))
                        {
                            Directory.CreateDirectory(parentDir!);
                        }

                        var mergedBytes = WordMailMergeEngine.RenderCombinedRecordsDocx(templateBytes, mergeRecords, request.SeparatorType);
                        ExportDocxBytesToPdf(mergedBytes, outCheck.FullPath);
                        return OkWord(
                            "word_mail_merge",
                            $"Đã trộn {records.Count} bản ghi thành công ra PDF: {outCheck.FullPath}",
                            new
                            {
                                outputMode = "combinedPdf",
                                recordCount = records.Count,
                                outputPath = outCheck.FullPath
                            });
                    }
                    case "insertintoactive":
                    {
                        EnsureDocumentOpen();
                        var doc = _app.ActiveDocument;
                        var mergedBytes = WordMailMergeEngine.RenderCombinedRecordsDocx(templateBytes, mergeRecords, request.SeparatorType);
                        var replaceWholeActive = string.IsNullOrWhiteSpace(request.TemplatePath) ||
                                                 string.IsNullOrWhiteSpace(NormalizeWordText(doc.Content.Text));

                        return ExecuteWithUndo("Gemini AI Trộn Thư Word", () =>
                        {
                            var tmpDocx = OfficeRuntimeFiles.CreateTemporaryPath(".docx");
                            Word.Range? insertRange = null;
                            try
                            {
                                File.WriteAllBytes(tmpDocx, mergedBytes);
                                if (replaceWholeActive)
                                {
                                    InvokeComWithRetry(() => doc.Content.Delete());
                                    InvokeComWithRetry(() => doc.Content.InsertFile(tmpDocx, Link: false, Attachment: false));
                                }
                                else
                                {
                                    var endPos = Math.Max(0, doc.Content.End - 1);
                                    insertRange = doc.Range(endPos, endPos);
                                    InvokeComWithRetry(() => insertRange.InsertFile(tmpDocx, Link: false, Attachment: false));
                                }

                                return OkWord(
                                    "word_mail_merge",
                                    $"Đã trộn {records.Count} bản ghi và chèn vào tài liệu Word đang mở.",
                                    new
                                    {
                                        outputMode = "insertIntoActive",
                                        recordCount = records.Count,
                                        replacedDocument = replaceWholeActive
                                    });
                            }
                            finally
                            {
                                ReleaseComSafe(insertRange);
                                TryDeleteFile(tmpDocx);
                            }
                        });
                    }
                    case "separatedocx":
                    case "separatepdf":
                    {
                        var isPdf = string.Equals(mode, "separatePdf", StringComparison.OrdinalIgnoreCase);
                        var ext = isPdf ? ".pdf" : ".docx";
                        var dirCheck = WordPathGuard.ValidateSafeOutputDirectory(
                            request.OutputDirectory,
                            activeDocDir,
                            Environment.CurrentDirectory);
                        if (!dirCheck.IsValid)
                        {
                            return FailWord("word_mail_merge", dirCheck.Error ?? "Đường dẫn thư mục đích không hợp lệ.");
                        }

                        var plannedOutputs = new List<(int Index, string FullPath)>(records.Count);
                        var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                        for (var i = 0; i < records.Count; i++)
                        {
                            ct.ThrowIfCancellationRequested();
                            var fileName = BuildMailMergeOutputFileName(
                                request.FileNamePattern,
                                records[i],
                                i + 1,
                                records.Count,
                                ext,
                                usedNames);
                            var candidatePath = Path.Combine(dirCheck.FullPath, fileName);
                            var fileCheck = WordPathGuard.ValidateSafeOutputPath(
                                candidatePath,
                                activeDocDir,
                                Environment.CurrentDirectory,
                                ext);
                            if (!fileCheck.IsValid)
                            {
                                return FailWord("word_mail_merge", fileCheck.Error ?? $"Tên file đầu ra '{fileName}' không hợp lệ.");
                            }

                            if (File.Exists(fileCheck.FullPath) && !request.OverwriteExisting)
                            {
                                return FailWord("word_mail_merge", $"File '{fileCheck.FullPath}' đã tồn tại. Đặt overwriteExisting=true để ghi đè.");
                            }

                            plannedOutputs.Add((i, fileCheck.FullPath));
                        }

                        if (!Directory.Exists(dirCheck.FullPath))
                        {
                            Directory.CreateDirectory(dirCheck.FullPath);
                        }

                        var createdFiles = new List<string>(plannedOutputs.Count);
                        foreach (var item in plannedOutputs)
                        {
                            ct.ThrowIfCancellationRequested();
                            var singleBytes = WordMailMergeEngine.RenderSingleRecordDocx(templateBytes, records[item.Index]);
                            if (isPdf)
                            {
                                ExportDocxBytesToPdf(singleBytes, item.FullPath);
                            }
                            else
                            {
                                File.WriteAllBytes(item.FullPath, singleBytes);
                            }

                            createdFiles.Add(item.FullPath);
                        }

                        return OkWord(
                            "word_mail_merge",
                            $"Đã trộn và xuất {createdFiles.Count} file {(isPdf ? "PDF" : "DOCX")} vào thư mục: {dirCheck.FullPath}",
                            new
                            {
                                outputMode = isPdf ? "separatePdf" : "separateDocx",
                                recordCount = records.Count,
                                outputDirectory = dirCheck.FullPath,
                                files = createdFiles
                            });
                    }
                    default:
                        return FailWord("word_mail_merge", $"OutputMode '{request.OutputMode}' không hợp lệ.");
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (COMException ex)
            {
                return FailWord("word_mail_merge", $"Lỗi Word COM khi trộn thư: {ex.Message}");
            }
            catch (Exception ex)
            {
                return FailWord("word_mail_merge", $"Lỗi khi trộn thư: {ex.Message}");
            }
        }, ct);

        private static List<Dictionary<string, string>>? ResolveMailMergeRecords(
            WordMailMergeRequest request,
            string? activeDocDir,
            out string? error)
        {
            error = null;
            if (request.Records != null && request.Records.Count > 0)
            {
                var normalized = new List<Dictionary<string, string>>(request.Records.Count);
                foreach (var rec in request.Records)
                {
                    if (rec == null) continue;
                    var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    foreach (var kv in rec)
                    {
                        if (!string.IsNullOrWhiteSpace(kv.Key))
                        {
                            dict[kv.Key.Trim()] = kv.Value ?? string.Empty;
                        }
                    }
                    if (dict.Count > 0)
                    {
                        normalized.Add(dict);
                    }
                }
                if (normalized.Count == 0)
                {
                    error = "Danh sách records không chứa bản ghi hợp lệ nào.";
                    return null;
                }
                return normalized;
            }

            if (string.IsNullOrWhiteSpace(request.DataFilePath))
            {
                error = "Cần truyền 'records' hoặc 'dataFilePath' (.xlsx, .csv) để trộn thư.";
                return null;
            }

            var dataCheck = WordPathGuard.ValidateSafeInputPath(
                request.DataFilePath,
                activeDocDir,
                Environment.CurrentDirectory,
                ".xlsx", ".xlsm", ".csv", ".txt");
            if (!dataCheck.IsValid)
            {
                error = dataCheck.Error ?? "Đường dẫn file dữ liệu nguồn không hợp lệ.";
                return null;
            }

            var ext = Path.GetExtension(dataCheck.FullPath);
            List<List<string>> rawRows;
            if (string.Equals(ext, ".xlsx", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(ext, ".xlsm", StringComparison.OrdinalIgnoreCase))
            {
                rawRows = VietnameseEncodingConverter.ReadSpreadsheetRowsFromXlsx(ReadAllBytesShared(dataCheck.FullPath));
            }
            else
            {
                rawRows = VietnameseEncodingConverter.ParseDelimitedRows(ReadAllTextUtf8Auto(dataCheck.FullPath));
            }

            if (rawRows.Count < 2)
            {
                error = "File dữ liệu nguồn phải có ít nhất 1 dòng tiêu đề và 1 dòng dữ liệu.";
                return null;
            }

            var headers = rawRows[0];
            var result = new List<Dictionary<string, string>>();
            for (var r = 1; r < rawRows.Count; r++)
            {
                var row = rawRows[r];
                var dict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                var hasAnyValue = false;
                for (var c = 0; c < headers.Count; c++)
                {
                    var key = (headers[c] ?? string.Empty).Trim();
                    if (string.IsNullOrEmpty(key)) continue;
                    var val = c < row.Count ? (row[c] ?? string.Empty) : string.Empty;
                    if (!string.IsNullOrWhiteSpace(val)) hasAnyValue = true;
                    dict[key] = val;
                }
                if (hasAnyValue && dict.Count > 0)
                {
                    result.Add(dict);
                }
            }

            if (result.Count == 0)
            {
                error = "Không đọc được bản ghi dữ liệu hợp lệ nào từ file nguồn.";
                return null;
            }

            return result;
        }

        private byte[] ExtractActiveDocumentDocxBytes(Word.Document doc)
        {
            var isSavedCleanDocx = SafeGet(() => doc.Saved, false) &&
                                   !string.IsNullOrWhiteSpace(SafeGet(() => doc.Path, string.Empty)) &&
                                   string.Equals(Path.GetExtension(SafeGet(() => doc.FullName, string.Empty)), ".docx", StringComparison.OrdinalIgnoreCase) &&
                                   File.Exists(SafeGet(() => doc.FullName, string.Empty));
            if (isSavedCleanDocx)
            {
                return ReadAllBytesShared(doc.FullName);
            }

            var tmpTplPath = OfficeRuntimeFiles.CreateTemporaryPath(".docx");
            Word.Document? tempDoc = null;
            var prevScreenUpdating = _app.ScreenUpdating;
            var prevAlerts = _app.DisplayAlerts;
            _app.ScreenUpdating = false;
            _app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
            try
            {
                var openXml = InvokeComWithRetry(() =>
                {
                    var pkgXml = doc.WordOpenXML;
                    return !string.IsNullOrWhiteSpace(pkgXml) ? pkgXml : doc.Content.WordOpenXML;
                });
                if (!string.IsNullOrWhiteSpace(openXml))
                {
                    object visibleObj = false;
                    tempDoc = InvokeComWithRetry(() => _app.Documents.Add(Visible: ref visibleObj));
                    InvokeComWithRetry(() => tempDoc.Content.InsertXML(openXml));
                    object fileNameObj = tmpTplPath;
                    object fileFormatObj = Word.WdSaveFormat.wdFormatXMLDocument;
                    object addToRecentFilesObj = false;
                    InvokeComWithRetry(() => tempDoc.SaveAs2(
                        ref fileNameObj,
                        ref fileFormatObj,
                        AddToRecentFiles: ref addToRecentFilesObj));
                    object saveChangesObj = false;
                    InvokeComWithRetry(() => tempDoc.Close(ref saveChangesObj));
                    ReleaseComSafe(tempDoc);
                    tempDoc = null;
                    return ReadAllBytesShared(tmpTplPath);
                }
            }
            catch
            {
                // Fallback below if XML snapshot export fails
            }
            finally
            {
                if (tempDoc != null)
                {
                    try
                    {
                        object saveChangesObj = false;
                        tempDoc.Close(ref saveChangesObj);
                    }
                    catch { }
                    ReleaseComSafe(tempDoc);
                }
                try { _app.DisplayAlerts = prevAlerts; } catch { }
                try { _app.ScreenUpdating = prevScreenUpdating; } catch { }
                TryDeleteFile(tmpTplPath);
            }

            var fullText = NormalizeWordText(SafeGet(() => doc.Content.Text, string.Empty));
            var blocks = WordDocxRenderer.ParseTextToSemanticBlocks(fullText);
            return WordDocxRenderer.RenderDocxBytes(blocks);
        }

        private void ExportDocxBytesToPdf(byte[] docxBytes, string targetPdfPath)
        {
            var tmpDocx = OfficeRuntimeFiles.CreateTemporaryPath(".docx");
            Word.Document? tempDoc = null;
            var prevScreenUpdating = _app.ScreenUpdating;
            var prevAlerts = _app.DisplayAlerts;
            _app.ScreenUpdating = false;
            _app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;
            try
            {
                File.WriteAllBytes(tmpDocx, docxBytes);
                object fileNameObj = tmpDocx;
                object confirmConversionsObj = false;
                object readOnlyObj = true;
                object addToRecentFilesObj = false;
                object visibleObj = false;
                tempDoc = InvokeComWithRetry(() => _app.Documents.Open(
                    ref fileNameObj,
                    ref confirmConversionsObj,
                    ref readOnlyObj,
                    ref addToRecentFilesObj,
                    Visible: ref visibleObj));
                InvokeComWithRetry(() => tempDoc.ExportAsFixedFormat(targetPdfPath, Word.WdExportFormat.wdExportFormatPDF));
            }
            finally
            {
                if (tempDoc != null)
                {
                    try
                    {
                        object saveChangesObj = false;
                        tempDoc.Close(ref saveChangesObj);
                    }
                    catch { }
                    ReleaseComSafe(tempDoc);
                }
                try { _app.DisplayAlerts = prevAlerts; } catch { }
                try { _app.ScreenUpdating = prevScreenUpdating; } catch { }
                TryDeleteFile(tmpDocx);
            }
        }

        private static string BuildMailMergeOutputFileName(
            string? pattern,
            IDictionary<string, string> record,
            int oneBasedIndex,
            int totalCount,
            string extension,
            HashSet<string> usedNames)
        {
            var rawPattern = string.IsNullOrWhiteSpace(pattern) ? "MailMerge_{index}" : pattern!.Trim();
            if (rawPattern.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                rawPattern.EndsWith(".pdf", StringComparison.OrdinalIgnoreCase))
            {
                rawPattern = Path.GetFileNameWithoutExtension(rawPattern);
            }

            var hasToken = false;
            var replaced = Regex.Replace(rawPattern, @"\{([^{}]+)\}", m =>
            {
                hasToken = true;
                var token = m.Groups[1].Value.Trim();
                if (string.Equals(token, "index", StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(token, "0", StringComparison.Ordinal))
                {
                    return oneBasedIndex.ToString();
                }
                if (record.TryGetValue(token, out var val))
                {
                    return val ?? string.Empty;
                }
                return string.Empty;
            });

            if (!hasToken && totalCount > 1)
            {
                replaced = $"{replaced}_{oneBasedIndex}";
            }

            var invalidChars = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(replaced.Length);
            foreach (var ch in replaced)
            {
                if (ch == '/' || ch == '\\' || ch == ':' || Array.IndexOf(invalidChars, ch) >= 0 || char.IsControl(ch))
                {
                    sb.Append('_');
                }
                else
                {
                    sb.Append(ch);
                }
            }

            var clean = Regex.Replace(sb.ToString().Trim().Trim('.'), @"\s+", " ");
            if (string.IsNullOrWhiteSpace(clean))
            {
                clean = $"record_{oneBasedIndex}";
            }
            if (clean.Length > 120)
            {
                clean = clean.Substring(0, 120).Trim();
            }

            var finalBase = clean;
            var suffix = 2;
            while (!usedNames.Add(finalBase + extension))
            {
                finalBase = $"{clean}_{suffix++}";
            }

            return finalBase + extension;
        }

        private static byte[] ReadAllBytesShared(string path)
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var ms = new MemoryStream();
            fs.CopyTo(ms);
            return ms.ToArray();
        }

        private static string ReadAllTextUtf8Auto(string path)
        {
            using var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            using var sr = new StreamReader(fs, Encoding.UTF8, detectEncodingFromByteOrderMarks: true);
            return sr.ReadToEnd();
        }

        public Task<VbaProjectScanResult> ListVbaModulesAsync(bool includeCode = false, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => VbaProjectComHelper.ListModules(GetActiveDocumentForVba, HostName, includeCode), ct);

        public Task<VbaModuleReadResult> ReadVbaModuleAsync(string moduleName, int? startLine = null, int? endLine = null, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => VbaProjectComHelper.ReadModule(GetActiveDocumentForVba, HostName, moduleName, startLine, endLine), ct);

        public Task<HostActionResult> WriteVbaModuleAsync(VbaWriteRequest request, CancellationToken ct = default) =>
            _sta.InvokeAsync(() => VbaProjectComHelper.WriteModule(GetActiveDocumentForVba, HostName, request), ct);

        public Task<HostActionResult> RestoreVbaSnapshotAsync(VbaBackupSnapshot snapshot, CancellationToken ct = default) =>
            _sta.InvokeAsync(() =>
            {
                if (snapshot.ExpectedDocumentKey != null &&
                    (_app.Documents.Count == 0 || AgentDocumentKey(_app.ActiveDocument) != snapshot.ExpectedDocumentKey))
                    return FailWord("vba_restore_snapshot", "Tài liệu Word hiện tại khác đích đã chỉnh sửa.");
                return VbaProjectComHelper.RestoreSnapshot(GetActiveDocumentForVba, HostName, snapshot);
            }, ct);

        private object? GetActiveDocumentForVba() =>
            _app.Documents.Count > 0 ? _app.ActiveDocument : null;
    }
}
