#nullable enable
using System;
using System.Collections.Generic;
using System.Linq;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using Word = Microsoft.Office.Interop.Word;

namespace AiOffice.WordAddin
{
    public sealed partial class WordComExecutor
    {
        public async Task<HostActionResult> InsertFormattedWordAsync(byte[] bytes, string placement, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            const string action = "insert_formatted_word";
            if (!WordWriteContent.IsCleanDocx(bytes)) return WordWriteContent.Reject(action);
            var expected = WordLayoutReadback.ReadDocx(bytes);
            var page = 0;
            var lastPage = 0;
            string? documentKey = null;
            var blocked = await _sta.InvokeAsync(() => CheckWordWritable(), ct).ConfigureAwait(false);
            if (blocked != null) return FailWord(action, blocked);
            var result = await OfficeWriteSafety.ExecuteAsync("word", action, expectedDocumentKey,
                () => _sta.InvokeAsync(() => InspectFormattedTarget(placement), ct),
                target => _sta.InvokeAsync(() =>
                {
                    var nowBlocked = CheckWordWritable();
                    if (nowBlocked != null) return FailWord(action, nowBlocked);
                    var current = InspectFormattedTarget(placement);
                    if (OfficeWriteSafety.CheckUndoTarget(target, current) != null)
                        return FailWord(action, "Tài liệu hoặc vị trí chèn đã thay đổi. Chưa ghi dữ liệu.");
                    var doc = _app.ActiveDocument;
                    var tracked = doc.TrackRevisions;
                    var before = tracked ? null : WordContentFingerprint(doc);
                    documentKey = current.DocumentKey;
                    var path = OfficeRuntimeFiles.CreateTemporaryPath(".docx");
                    HostActionResult write;
                    var insertedContent = false;
                    try
                    {
                        File.WriteAllBytes(path, bytes);
                        write = ExecuteWithUndo("Gemini AI Chèn Word có định dạng", () =>
                        {
                            var targetRange = FormattedTarget(doc, placement);
                            Word.Range? inserted = null;
                            Word.Range? body = null;
                            try
                            {
                                body = doc.Content;
                                var inCell = true.Equals((object?)targetRange.Information[Word.WdInformation.wdWithInTable]);
                                var length = body.End - (targetRange.End - targetRange.Start);
                                var start = targetRange.Start;
                                ct.ThrowIfCancellationRequested();
                                targetRange.InsertFile(path, Link: false, Attachment: false);
                                insertedContent = true;
                                ReleaseWordReference(body);
                                body = doc.Content;
                                var insertedLength = body.End - length;
                                if (insertedLength <= 0) return FailWord(action, "Word chưa ghi nhận nội dung chèn.");
                                inserted = doc.Range(start, Math.Min(body.End, start + insertedLength));
                                page = PageAt(doc, start);
                                lastPage = PageAt(doc, Math.Max(start, inserted.End - 1));
                                var actual = WordLayoutReadback.ReadWordXml((string)inserted.WordOpenXML, inCell);
                                var sharesParagraph = inCell || SharesWordParagraph(inserted);
                                var repairedSpacing = !sharesParagraph && actual.CanRestoreDroppedSpacing(expected) &&
                                    RestoreInsertedSpacing(inserted, expected);
                                if (repairedSpacing) actual = WordLayoutReadback.ReadWordXml((string)inserted.WordOpenXML);
                                int? effectiveSize = null;
                                if ((inCell || tracked) && expected.FontSizesHalfPt.Length == 1 &&
                                    !actual.FontSizesHalfPt.Contains(expected.FontSizesHalfPt[0]))
                                {
                                    // The existing cell's paragraph style can hide the default run size during InsertFile.
                                    var font = inserted.Font;
                                    try
                                    {
                                        font.Size = expected.FontSizesHalfPt[0] / 2f;
                                        effectiveSize = (int)Math.Round(font.Size * 2);
                                    }
                                    finally { ReleaseWordReference(font); }
                                    actual = WordLayoutReadback.ReadWordXml((string)inserted.WordOpenXML, inCell);
                                }
                                var issues = actual.DifferencesFrom(expected, sharesParagraph || tracked, effectiveSize);
                                var verified = issues.Count == 0;
                                if (tracked && expected.SpacedParagraphs > 0 && actual.SpacedParagraphs == 0)
                                    issues.Add("Chưa xác nhận khoảng cách đoạn trong Track Changes; nội dung chèn đã được đọc lại.");
                                return new HostActionResult
                                {
                                    Success = true, Host = "word", Action = action,
                                    Message = "Đã chèn nội dung có định dạng vào Word.",
                                    Details = new { layout = actual, issues, repairedSpacing, page, lastPage, inCell },
                                    WriteCheck = new AppliedWriteCheck
                                    {
                                        Verified = verified,
                                        Summary = issues.Count == 0 ? "Đã đối chiếu cấu trúc vùng vừa chèn." : string.Join(" ", issues)
                                    }
                                };
                            }
                            finally { ReleaseWordReference(inserted); ReleaseWordReference(body); ReleaseWordReference(targetRange); }
                        });
                    }
                    catch (Exception error) when (error is COMException || error is IOException ||
                        error is InvalidOperationException || error is System.Xml.XmlException)
                    {
                        write = FailWord(action, "Word không hoàn tất chèn hoặc đọc lại: " + error.Message);
                        write.PartialWrite = insertedContent;
                    }
                    finally { TryDeleteFile(path); }
                    if (tracked)
                    {
                        write.SupportsWordNativeUndo = false;
                        if (write.Success) write.Message += " Track Changes đang bật. Dùng Undo của Word để hoàn tác nhóm vừa chèn.";
                        return write;
                    }
                    target.Fingerprint = before!;
                    return RegisterWordUndo(target, WordContentFingerprint(doc), write);
                }, ct), confirm, ct).ConfigureAwait(false);

            if (result.Success && page > 0 && !ct.IsCancellationRequested)
            {
                try
                {
                    var previews = new List<AiFileAttachment>();
                    foreach (var candidate in new[] { page, lastPage }.Where(value => value > 0).Distinct())
                    {
                        var previewTask = await _sta.InvokeAsync(() =>
                        {
                            if (_app.Documents.Count == 0 || AgentDocumentKey(_app.ActiveDocument) != documentKey)
                                return Task.FromResult(new VisualPreviewResult { Message = "Tài liệu đã đổi sau khi ghi." });
                            return CaptureRangePreviewAsync(candidate.ToString(CultureInfo.InvariantCulture), ct);
                        }, ct).ConfigureAwait(false);
                        var preview = await previewTask.ConfigureAwait(false);
                        if (preview.Success && !string.IsNullOrWhiteSpace(preview.Base64Image))
                            previews.Add(new AiFileAttachment { Preview = true, Name = $"Word preview · trang {candidate}",
                                MimeType = preview.MimeType, Base64 = preview.Base64Image });
                    }
                    result.TransientPreviews = previews;
                    result.TransientImageBase64 = previews.FirstOrDefault()?.Base64;
                    result.TransientImageMimeType = previews.FirstOrDefault()?.MimeType;
                    if (previews.Count == 0) result.Message += " Chưa có ảnh xem trước để kiểm tra trực quan.";
                }
                catch (Exception ex) when (ex is COMException || ex is OperationCanceledException || ex is InvalidOperationException)
                { result.Message += " Chưa có ảnh xem trước để kiểm tra trực quan."; }
            }
            return result;
        }

        private static int PageAt(Word.Document doc, int position)
        {
            var range = doc.Range(position, position);
            try { return Convert.ToInt32(range.Information[Word.WdInformation.wdActiveEndPageNumber]); }
            finally { ReleaseWordReference(range); }
        }

        private static bool SharesWordParagraph(Word.Range inserted)
        {
            var paragraphs = inserted.Paragraphs;
            try
            {
                var first = paragraphs.First;
                var last = paragraphs.Last;
                try
                {
                    var start = first.Range;
                    var end = last.Range;
                    try { return start.Start < inserted.Start || end.End > inserted.End; }
                    finally { ReleaseWordReference(start); ReleaseWordReference(end); }
                }
                finally { ReleaseWordReference(first); ReleaseWordReference(last); }
            }
            finally { ReleaseWordReference(paragraphs); }
        }

        private string? CheckWordWritable()
        {
            var protectedWindow = _app.ActiveProtectedViewWindow;
            try { if (protectedWindow != null) return "Tài liệu Word đang ở Protected View. Hãy mở bản có quyền chỉnh sửa."; }
            finally { ReleaseWordReference(protectedWindow); }
            if (_app.Documents.Count == 0) return "Chưa mở tài liệu Word.";
            var doc = _app.ActiveDocument;
            try { return doc.ReadOnly ? "Tài liệu Word chỉ đọc. Hãy mở bản có quyền chỉnh sửa." : null; }
            finally { ReleaseWordReference(doc); }
        }

        private static bool RestoreInsertedSpacing(Word.Range inserted, WordLayoutReadback expected)
        {
            var count = inserted.Paragraphs.Count;
            if (count != expected.Paragraphs) return false;
            // Never change the formatting of an existing paragraph joined to an edge of the insertion.
            for (var i = 1; i <= count; i++)
            {
                var paragraph = inserted.Paragraphs[i].Range;
                if (paragraph.Start < inserted.Start || paragraph.End > inserted.End) return false;
            }
            for (var i = 1; i <= count; i++)
            {
                var format = inserted.Paragraphs[i].Format;
                format.SpaceBefore = expected.BeforeTwips[i - 1] / 20f;
                format.SpaceAfter = expected.AfterTwips[i - 1] / 20f;
            }
            return true;
        }

        private OfficeWriteTarget InspectFormattedTarget(string placement)
        {
            EnsureDocumentOpen();
            var doc = _app.ActiveDocument;
            var range = FormattedTarget(doc, placement);
            try { return new OfficeWriteTarget
            {
                DocumentKey = AgentDocumentKey(doc), PartKey = range.StoryType.ToString(),
                Address = $"{range.Start}:{range.End}", Fingerprint = placement == "replaceDocument"
                    ? WordContentFingerprint(doc) : FormattedLocalFingerprint(doc, range.Start),
                Destructive = placement == "replaceDocument", Description = $"{doc.Name} · {placement} · {range.Start}:{range.End}"
            }; }
            finally { ReleaseWordReference(range); ReleaseWordReference(doc); }
        }

        private static string FormattedLocalFingerprint(Word.Document doc, int start)
        {
            var body = doc.Content;
            Word.Range? nearby = null;
            try
            {
                nearby = doc.Range(Math.Max(body.Start, start - 1000), Math.Min(body.End, start + 1000));
                return AgentSelection.Fingerprint(nearby.Text + "|" + body.End + "|" + doc.TrackRevisions);
            }
            finally { ReleaseWordReference(nearby); ReleaseWordReference(body); }
        }

        private Word.Range FormattedTarget(Word.Document doc, string placement)
        {
            if (placement == "replaceDocument") return doc.Content;
            var body = doc.Content;
            try
            {
                if (placement == "end")
                {
                    var end = Math.Max(body.Start, body.End - 1);
                    return doc.Range(end, end);
                }
                var selection = _app.Selection;
                var selected = selection.Range;
                try
                {
                    if (placement != "cursor" || selected.StoryType != Word.WdStoryType.wdMainTextStory)
                        throw new InvalidOperationException("Không thể chèn nội dung định dạng trong Header/Footer hoặc TextBox. Hãy đặt con trỏ trong thân tài liệu Word.");
                    var position = Math.Min(selected.End, body.End - 1);
                    if (true.Equals(selected.Information[Word.WdInformation.wdWithInTable]))
                    {
                        var cells = selected.Cells;
                        try
                        {
                            if (cells.Count != 1) throw new InvalidOperationException("Hãy đặt con trỏ trong một ô Word.");
                            var cell = cells[1];
                            var cellRange = cell.Range;
                            try { position = Math.Min(position, cellRange.End - 2); }
                            finally { ReleaseWordReference(cellRange); ReleaseWordReference(cell); }
                        }
                        finally { ReleaseWordReference(cells); }
                    }
                    return doc.Range(position, position);
                }
                finally { ReleaseWordReference(selected); ReleaseWordReference(selection); }
            }
            finally { ReleaseWordReference(body); }
        }
    }
}
