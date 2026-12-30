#nullable enable
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using System.Xml.Linq;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;
using Word = Microsoft.Office.Interop.Word;

namespace AiOffice.WordAddin
{
    public sealed partial class WordComExecutor
    {
        private sealed class NativeWordUndo
        {
            public OfficeWriteTarget Applied { get; set; } = new OfficeWriteTarget();
            public string Before { get; set; } = string.Empty;
            public bool Review { get; set; }
        }

        private readonly Dictionary<string, NativeWordUndo> _wordUndo = new Dictionary<string, NativeWordUndo>();
        private readonly Queue<string> _wordUndoOrder = new Queue<string>();

        public Task<HostActionResult> ExecuteScopedWordWriteAsync(WordScopedWrite request, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            if (request.Operation == WordWriteOperation.EditParagraphs &&
                string.Equals(request.Paragraphs?.Action ?? "read", "read", StringComparison.OrdinalIgnoreCase))
                return _sta.InvokeAsync(() => EditParagraphs(request.Paragraphs ?? new WordParagraphEditRequest(), ct), ct);

            return OfficeWriteSafety.ExecuteAsync("word", request.Operation.ToString(), expectedDocumentKey,
                () => _sta.InvokeAsync(() => InspectWordWrite(request), ct),
                target => _sta.InvokeAsync(() => ApplyScopedWordWrite(request, target, ct), ct), confirm, ct);
        }

        private OfficeWriteTarget InspectWordWrite(WordScopedWrite request)
        {
            EnsureDocumentOpen();
            var doc = _app.ActiveDocument;
            var blocked = CheckWordWritable();
            if (blocked != null) throw new InvalidOperationException(blocked);
            var body = doc.Content;
            var start = body.Start;
            var end = body.End;
            var story = Word.WdStoryType.wdMainTextStory;
            var section = 0;
            var wide = true;
            var confirmLocal = false;
            switch (request.Operation)
            {
                case WordWriteOperation.ReplaceSelection:
                    var range = _app.Selection.Range;
                    start = range.Start;
                    end = range.End;
                    story = range.StoryType;
                    if (story != Word.WdStoryType.wdMainTextStory)
                        section = Convert.ToInt32(range.Information[Word.WdInformation.wdActiveEndSectionNumber]);
                    wide = OfficeWriteSafety.CoversWordBody(story == Word.WdStoryType.wdMainTextStory, start, end, body.Start, body.End);
                    break;
                case WordWriteOperation.EditParagraphs:
                    var edit = request.Paragraphs ?? new WordParagraphEditRequest();
                    var count = doc.Paragraphs.Count;
                    var last = edit.EndParagraphIndex ?? edit.ParagraphIndex;
                    if (edit.ParagraphIndex < 1 || last < edit.ParagraphIndex || last > count)
                        throw new InvalidOperationException("Dải đoạn Word không hợp lệ.");
                    var action = (edit.Action ?? "read").Trim();
                    var deleting = string.Equals(action, "delete", StringComparison.OrdinalIgnoreCase);
                    var replacing = string.Equals(action, "replace", StringComparison.OrdinalIgnoreCase);
                    confirmLocal = deleting && last > edit.ParagraphIndex;
                    // Replace currently edits just the first paragraph. Delete covers the entire requested span.
                    var editable = GetEditableParagraphRange(doc.Paragraphs[edit.ParagraphIndex]);
                    if (edit.SelectedStart is int selectedStart && edit.SelectedEnd is int selectedEnd)
                    {
                        var selection = _app.Selection.Range;
                        try
                        {
                            if (selection.StoryType != Word.WdStoryType.wdMainTextStory ||
                                selection.Start != selectedStart || selection.End != selectedEnd ||
                                selectedStart == selectedEnd && (selectedStart < editable.Start || selectedStart > editable.End) ||
                                selectedStart != selectedEnd && (selectedStart != editable.Start || selectedEnd < editable.End ||
                                    selectedEnd > editable.End + 1))
                                throw new InvalidOperationException("Vùng chọn đã đổi hoặc không bao đúng một đoạn. Đặt con trỏ trong đoạn hoặc chọn hết đoạn.");
                        }
                        finally { ReleaseWordReference(selection); }
                    }
                    start = editable.Start;
                    end = deleting ? doc.Paragraphs[last].Range.End : editable.End;
                    wide = ((deleting || replacing) && OfficeWriteSafety.CoversWordParagraphs(edit.ParagraphIndex, last, count)) ||
                        (replacing && OfficeWriteSafety.CoversWordBody(true, start, end, body.Start, body.End));
                    break;
            }

            return new OfficeWriteTarget
            {
                DocumentKey = AgentDocumentKey(doc), PartKey = $"{story}:{section}", Address = $"{start}:{end}",
                Fingerprint = WordContentFingerprint(doc), Destructive = wide, ConfirmLocal = confirmLocal,
                Description = wide ? $"{doc.Name} · toàn bộ nội dung tài liệu" : $"{doc.Name} · vùng {start}–{end}"
            };
        }

        private HostActionResult ApplyScopedWordWrite(WordScopedWrite request, OfficeWriteTarget target, CancellationToken ct)
        {
            var current = InspectWordWrite(request);
            var conflict = OfficeWriteSafety.CheckUndoTarget(target, current);
            if (conflict != null || current.Destructive != target.Destructive)
                return FailWord("write", "Phạm vi Word đã thay đổi sau khi kiểm tra. Chưa ghi dữ liệu.");
            var doc = _app.ActiveDocument;
            HostActionResult result;
            try
            {
                result = request.Operation switch
                {
                    WordWriteOperation.ReplaceSelection => ReplaceSelectedContent(request.Text),
                    WordWriteOperation.EditParagraphs => EditParagraphs(request.Paragraphs ?? new WordParagraphEditRequest(), ct),
                    WordWriteOperation.ReplaceDocument => ReplaceEntireDocument(request.Text),
                    WordWriteOperation.RebuildDocument => RebuildEntireDocument(request.DocumentBytes),
                    _ => FailWord("write", "Thao tác ghi Word không hợp lệ.")
                };
            }
            catch (Exception ex) when (ex is COMException || ex is IOException)
            {
                result = FailWord("write", "Word không hoàn tất thao tác: " + ex.Message);
            }

            if (doc.TrackRevisions) { result.SupportsWordNativeUndo = false; return result; }
            var after = WordContentFingerprint(doc);
            return RegisterWordUndo(target, after, result);
        }

        private HostActionResult RegisterWordUndo(OfficeWriteTarget target, string after, HostActionResult result, bool review = false)
        {
            if (after != target.Fingerprint)
            {
                var id = Guid.NewGuid().ToString("N");
                _wordUndo[id] = new NativeWordUndo
                {
                    Before = target.Fingerprint,
                    Review = review,
                    Applied = new OfficeWriteTarget { DocumentKey = target.DocumentKey,
                        PartKey = target.PartKey, Address = target.Address, Fingerprint = after }
                };
                _wordUndoOrder.Enqueue(id);
                if (_wordUndoOrder.Count > 32) _wordUndo.Remove(_wordUndoOrder.Dequeue());
                result.WordUndoId = id;
                result.SupportsWordNativeUndo = true;
                if (!result.Success) result.PartialWrite = true;
            }
            return result;
        }

        public Task<HostActionResult> RestoreWordWriteAsync(string? id, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var blocked = CheckWordWritable();
            if (blocked != null) return FailWord("undo", blocked);
            EnsureDocumentOpen();
            if (id == null || !_wordUndo.TryGetValue(id, out var undo))
                return FailWord("undo", "Bản hoàn tác này đã dùng hoặc không còn trong phiên Word.");
            var doc = _app.ActiveDocument;
            if (undo.Applied.DocumentKey != AgentDocumentKey(doc))
                return FailWord("undo", "Tài liệu đang mở khác tài liệu đã ghi. Hãy mở lại đúng tài liệu Word.");
            var error = OfficeWriteSafety.CheckUndoTarget(undo.Applied, new OfficeWriteTarget
            {
                DocumentKey = AgentDocumentKey(doc), PartKey = undo.Applied.PartKey,
                Address = undo.Applied.Address, Fingerprint = WordContentFingerprint(doc, undo.Review)
            });
            if (error != null) return FailWord("undo", error);
            if (undo.Before == undo.Applied.Fingerprint)
                return FailWord("undo", "Không có thay đổi nội dung cần hoàn tác.");
            if (!InvokeComWithRetry(() => doc.Undo(1)))
                return FailWord("undo", "Không còn nhóm Undo tương ứng trong Word.");
            if (WordContentFingerprint(doc, undo.Review) != undo.Before)
            {
                var restored = InvokeComWithRetry(() => doc.Redo(1)) && WordContentFingerprint(doc, undo.Review) == undo.Applied.Fingerprint;
                return FailWord("undo", restored
                    ? "Nhóm Undo hiện tại không khớp lần AI chỉnh sửa. Tài liệu được giữ nguyên."
                    : "Không xác minh được trạng thái sau khi thử hoàn tác. Hãy kiểm tra tài liệu trước khi chỉnh tiếp.");
            }
            _wordUndo.Remove(id);
            return OkWord("undo", "Đã hoàn tác nhóm thay đổi Word và kiểm tra lại nội dung.");
        }, ct);

        private static string WordContentFingerprint(Word.Document doc, bool review = false)
        {
            var package = XDocument.Parse(doc.WordOpenXML, LoadOptions.PreserveWhitespace);
            XNamespace pkg = "http://schemas.microsoft.com/office/2006/xmlPackage";
            XNamespace word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
            // Native Undo can change transient editing metadata without changing the document.
            package.Descendants(pkg + "part").Where(part =>
                ((string?)part.Attribute(pkg + "name") ?? "").StartsWith("/docProps/", StringComparison.Ordinal)).Remove();
            package.Descendants(word + "rsids").Remove();
            package.Descendants(word + "proofErr").Remove();
            package.Descendants().Attributes().Where(attribute =>
                attribute.Name.Namespace == word && attribute.Name.LocalName.StartsWith("rsid", StringComparison.Ordinal)).Remove();
            if (review)
            {
                package.Descendants(word + "lastRenderedPageBreak").Remove();
                package.Descendants(word + "styles").Nodes().OfType<XText>().Where(node => string.IsNullOrWhiteSpace(node.Value)).Remove();
                if (!package.Descendants(word + "comment").Any())
                {
                    // Word can keep unused built-in comment styles after undoing the first comment.
                    var referenced = new HashSet<string?>(package.Descendants().Where(element => element.Name == word + "pStyle" ||
                        element.Name == word + "rStyle" || element.Name == word + "tblStyle").Select(element => (string?)element.Attribute(word + "val")));
                    package.Descendants(word + "style").Where(element =>
                    {
                        var id = (string?)element.Attribute(word + "styleId");
                        var builtIn = id is ("CommentReference" or "CommentText" or "CommentSubject" or "BalloonText") &&
                            (string?)element.Attribute(word + "customStyle") is not ("1" or "true" or "on");
                        var name = (string?)element.Element(word + "name")?.Attribute(word + "val");
                        var linked = (string?)element.Element(word + "link")?.Attribute(word + "val");
                        var builtInLink = id == "CommentTextChar" && name == "Comment Text Char" && linked == "CommentText" ||
                            id == "CommentSubjectChar" && name == "Comment Subject Char" && linked == "CommentSubject" ||
                            id == "BalloonTextChar" && name == "Balloon Text Char" && linked == "BalloonText";
                        return (builtIn || builtInLink) && !referenced.Contains(id);
                    }).Remove();
                    // Word updates the order and membership of the system font inventory when comments appear.
                    // Keep embedded fonts and all font references in actual text, styles and themes.
                    var fontInventories = package.Descendants(pkg + "part").Where(part => (string?)part.Attribute(pkg + "name") == "/word/fontTable.xml")
                        .Descendants(word + "fonts").ToArray();
                    foreach (var inventory in fontInventories)
                    {
                        inventory.Nodes().OfType<XText>().Where(node => string.IsNullOrWhiteSpace(node.Value)).Remove();
                        inventory.Elements(word + "font").Where(font =>
                            !font.Elements().Any(element => element.Name.LocalName.StartsWith("embed", StringComparison.Ordinal))).Remove();
                    }
                }
            }
            return AgentSelection.Fingerprint(package.ToString(SaveOptions.DisableFormatting));
        }
    }
}
