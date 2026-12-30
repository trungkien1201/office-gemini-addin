#nullable enable
using System;
using System.Collections.Generic;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;
using AiOffice.Core.Word;
using Word = Microsoft.Office.Interop.Word;

namespace AiOffice.WordAddin
{
    public sealed partial class WordComExecutor : IWordReviewHost
    {
        private sealed class ReviewStory
        {
            public int Type { get; set; }
            public int Section { get; set; }
            public int From { get; set; }
            public int To { get; set; }
            public bool Limited { get; set; }
        }

        public async Task<WordReviewSnapshot> CaptureWordReviewAsync(WordReviewOptions options, CancellationToken ct)
        {
            options.Validate();
            var snapshot = new WordReviewSnapshot();
            var stories = await _sta.InvokeAsync(() =>
            {
                CheckReviewView();
                EnsureDocumentOpen();
                var doc = _app.ActiveDocument;
                try
                {
                    snapshot.Key = AgentDocumentKey(doc);
                    snapshot.Document = doc.Name;
                    return GetReviewStories(doc, options.Scope);
                }
                finally { ReleaseWordReference(doc); }
            }, ct).ConfigureAwait(false);

            var characters = 0;
            foreach (var story in stories)
            {
                var next = 1;
                while (next > 0)
                {
                    await Task.Delay(1, ct).ConfigureAwait(false);
                    next = await _sta.InvokeAsync(() =>
                    {
                        var doc = RequireReviewDocument(snapshot.Key, false);
                        Word.Range? range = null;
                        Word.Paragraphs? paragraphs = null;
                        try
                        {
                            range = OpenReviewStory(doc, story.Type, story.Section);
                            paragraphs = range.Paragraphs;
                            var count = paragraphs.Count;
                            var end = Math.Min(count, next + 39);
                            for (var index = next; index <= end; index++)
                            {
                                ct.ThrowIfCancellationRequested();
                                var paragraph = paragraphs[index];
                                try
                                {
                                    var block = ReadReviewBlock(paragraph, story, index, options);
                                    if (block == null) continue;
                                    characters += block.Paragraph.Length;
                                    if (characters > 1_000_000 || snapshot.Blocks.Count >= 12_000)
                                        throw new InvalidOperationException("Vùng rà soát quá lớn. Hãy chọn một phần tài liệu.");
                                    block.Id = snapshot.Blocks.Count + 1;
                                    snapshot.Blocks.Add(block);
                                }
                                finally { ReleaseWordReference(paragraph); }
                            }
                            return end >= count ? 0 : end + 1;
                        }
                        finally { ReleaseWordReference(paragraphs); ReleaseWordReference(range); ReleaseWordReference(doc); }
                    }, ct).ConfigureAwait(false);
                }
            }
            if (snapshot.Blocks.Count == 0) throw new InvalidOperationException("Phạm vi đã chọn chưa có văn bản để rà soát.");
            return snapshot;
        }

        private List<ReviewStory> GetReviewStories(Word.Document doc, string scope)
        {
            var body = (int)Word.WdStoryType.wdMainTextStory;
            if (scope is "document" or "tables") return new List<ReviewStory> { new ReviewStory { Type = body } };
            if (scope == "headers")
            {
                var stories = new List<ReviewStory>();
                var sections = doc.Sections;
                try
                {
                    for (var i = 1; i <= sections.Count; i++)
                        foreach (var kind in new[] { Word.WdStoryType.wdPrimaryHeaderStory, Word.WdStoryType.wdFirstPageHeaderStory,
                            Word.WdStoryType.wdEvenPagesHeaderStory, Word.WdStoryType.wdPrimaryFooterStory,
                            Word.WdStoryType.wdFirstPageFooterStory, Word.WdStoryType.wdEvenPagesFooterStory })
                        {
                            var part = GetReviewHeaderFooter(doc, (int)kind, i);
                            try { if (part.Exists && (i == 1 || !part.LinkToPrevious)) stories.Add(new ReviewStory { Type = (int)kind, Section = i }); }
                            finally { ReleaseWordReference(part); }
                        }
                }
                finally { ReleaseWordReference(sections); }
                return stories;
            }
            var selection = _app.Selection;
            Word.Range? selected = null;
            Word.Paragraphs? paragraphs = null;
            Word.Paragraph? current = null;
            Word.Range? currentRange = null;
            try
            {
                selected = selection.Range;
                if (scope == "selection" && selected.Start == selected.End)
                    throw new InvalidOperationException("Hãy bôi đen nội dung cần rà soát trước.");
                var type = (int)selected.StoryType;
                var section = 0;
                if (type != body)
                {
                    if (!IsReviewHeaderFooter(type)) throw new InvalidOperationException("Vùng chọn thuộc một story Word chưa hỗ trợ.");
                    section = Convert.ToInt32(selected.Information[Word.WdInformation.wdActiveEndSectionNumber]);
                }
                if (scope == "paragraph")
                {
                    paragraphs = selected.Paragraphs;
                    current = paragraphs[1];
                    currentRange = current.Range;
                }
                var limited = currentRange ?? selected;
                return new List<ReviewStory> { new ReviewStory { Type = type, Section = section, Limited = true,
                    From = limited.Start, To = limited.End } };
            }
            finally
            {
                ReleaseWordReference(currentRange); ReleaseWordReference(current); ReleaseWordReference(paragraphs);
                ReleaseWordReference(selected); ReleaseWordReference(selection);
            }
        }

        private static WordReviewBlock? ReadReviewBlock(Word.Paragraph paragraph, ReviewStory story, int index, WordReviewOptions options)
        {
            var range = paragraph.Range;
            try
            {
                var start = range.Start;
                if (story.Limited && (range.End <= story.From || start >= story.To)) return null;
                var table = true.Equals((object?)range.Information[Word.WdInformation.wdWithInTable]);
                if (options.Scope == "tables" && !table) return null;
                var text = (range.Text ?? "").TrimEnd('\r', '\a');
                var from = story.Limited ? Math.Max(0, story.From - start) : 0;
                var to = story.Limited ? Math.Min(text.Length, story.To - start) : text.Length;
                if (to <= from || string.IsNullOrWhiteSpace(text)) return null;
                var body = story.Type == (int)Word.WdStoryType.wdMainTextStory;
                var block = new WordReviewBlock { Paragraph = text, ParagraphStart = start, ParagraphIndex = index, Offset = from,
                    Length = to - from, StoryType = story.Type, Section = story.Section, Story = body ? (table ? "table" : "body") : "headerFooter",
                    Location = body ? (table ? "Bảng · đoạn " : "Đoạn ") + index :
                        (story.Type <= (int)Word.WdStoryType.wdPrimaryHeaderStory || story.Type == (int)Word.WdStoryType.wdFirstPageHeaderStory ? "Đầu trang" : "Chân trang") +
                        " · section " + story.Section + " · đoạn " + index,
                    HasComplexContent = text.Contains('\a') || IsInsideReviewControl(range) };
                if (table && options.Mode == "deep" && !story.Limited)
                {
                    var tables = range.Tables;
                    Word.Table? owner = null;
                    Word.Range? tableRange = null;
                    try
                    {
                        if (tables.Count > 0)
                        {
                            owner = tables[1];
                            tableRange = owner.Range;
                            block.TableRow = story.Type + ":" + story.Section + ":" + tableRange.Start + ":" +
                                range.Information[Word.WdInformation.wdStartOfRangeRowNumber];
                            block.TableColumn = Convert.ToInt32(range.Information[Word.WdInformation.wdStartOfRangeColumnNumber]);
                        }
                    }
                    catch (COMException) { block.TableRow = null; }
                    finally { ReleaseWordReference(tableRange); ReleaseWordReference(owner); ReleaseWordReference(tables); }
                }
                if (options.Layout != "none" && body && !table && paragraph.OutlineLevel == Word.WdOutlineLevel.wdOutlineLevelBodyText)
                {
                    var font = range.Font;
                    try
                    {
                        block.BodyParagraph = true;
                        block.Font = font.Name ?? "";
                        block.Size = font.Size < 9999999 ? font.Size : 0;
                        block.Alignment = paragraph.Alignment switch
                        {
                            Word.WdParagraphAlignment.wdAlignParagraphJustify => "justify",
                            Word.WdParagraphAlignment.wdAlignParagraphLeft => "left",
                            _ => "other"
                        };
                    }
                    finally { ReleaseWordReference(font); }
                }
                return block;
            }
            finally { ReleaseWordReference(range); }
        }

        private Word.Document RequireReviewDocument(string key, bool writing)
        {
            if (writing && CheckWordWritable() is string blocked) throw new InvalidOperationException(blocked);
            if (!writing) CheckReviewView();
            EnsureDocumentOpen();
            var doc = _app.ActiveDocument;
            if (AgentDocumentKey(doc) == key && (!writing || doc.ProtectionType == Word.WdProtectionType.wdNoProtection)) return doc;
            ReleaseWordReference(doc);
            throw new InvalidOperationException("Tài liệu đang mở đã đổi hoặc không cho phép chỉnh sửa. Chưa ghi thay đổi.");
        }

        private void CheckReviewView()
        {
            var protectedWindow = _app.ActiveProtectedViewWindow;
            try { if (protectedWindow != null) throw new InvalidOperationException("Tài liệu đang ở Protected View."); }
            finally { ReleaseWordReference(protectedWindow); }
        }

        private static bool IsReviewHeaderFooter(int type) => type >= 6 && type <= 11;

        private static Word.Range OpenReviewStory(Word.Document doc, int type, int section)
        {
            if (type == (int)Word.WdStoryType.wdMainTextStory) return doc.Content;
            var part = GetReviewHeaderFooter(doc, type, section);
            try
            {
                if (!part.Exists) throw new InvalidOperationException("Đầu trang hoặc chân trang đã đổi. Hãy quét lại.");
                return part.Range;
            }
            finally { ReleaseWordReference(part); }
        }

        private static Word.HeaderFooter GetReviewHeaderFooter(Word.Document doc, int type, int section)
        {
            if (!IsReviewHeaderFooter(type) || section < 1) throw new InvalidOperationException("Vùng Word chưa hỗ trợ.");
            var sections = doc.Sections;
            Word.Section? item = null;
            Word.HeadersFooters? collection = null;
            try
            {
                if (section > sections.Count) throw new InvalidOperationException("Section đã đổi. Hãy quét lại.");
                item = sections[section];
                var story = (Word.WdStoryType)type;
                var header = story is Word.WdStoryType.wdEvenPagesHeaderStory or Word.WdStoryType.wdPrimaryHeaderStory or Word.WdStoryType.wdFirstPageHeaderStory;
                collection = header ? item.Headers : item.Footers;
                var index = story switch
                {
                    Word.WdStoryType.wdEvenPagesHeaderStory or Word.WdStoryType.wdEvenPagesFooterStory => Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages,
                    Word.WdStoryType.wdFirstPageHeaderStory or Word.WdStoryType.wdFirstPageFooterStory => Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
                    _ => Word.WdHeaderFooterIndex.wdHeaderFooterPrimary
                };
                return collection[index];
            }
            finally { ReleaseWordReference(collection); ReleaseWordReference(item); ReleaseWordReference(sections); }
        }

        private static bool IsInsideReviewControl(Word.Range range)
        {
            var control = range.ParentContentControl;
            try { return control != null; }
            finally { ReleaseWordReference(control); }
        }

        private static bool HasOverlappingReviewObject(Word.Range paragraph, int start, int end)
        {
            bool Overlaps(Word.Range part, int margin = 0)
            {
                try { return part.Start - margin < end && start < part.End + margin; }
                finally { ReleaseWordReference(part); }
            }

            var fields = paragraph.Fields;
            var links = paragraph.Hyperlinks;
            var controls = paragraph.ContentControls;
            var images = paragraph.InlineShapes;
            try
            {
                for (var i = 1; i <= fields.Count; i++)
                {
                    var field = fields[i];
                    try { if (Overlaps(field.Code, 1) || Overlaps(field.Result, 1)) return true; }
                    finally { ReleaseWordReference(field); }
                }
                for (var i = 1; i <= links.Count; i++)
                {
                    var link = links[i];
                    try { if (Overlaps(link.Range, 1)) return true; }
                    finally { ReleaseWordReference(link); }
                }
                for (var i = 1; i <= controls.Count; i++)
                {
                    var control = controls[i];
                    try { if (Overlaps(control.Range, 1)) return true; }
                    finally { ReleaseWordReference(control); }
                }
                for (var i = 1; i <= images.Count; i++)
                {
                    var image = images[i];
                    try { if (Overlaps(image.Range)) return true; }
                    finally { ReleaseWordReference(image); }
                }
                return false;
            }
            finally
            {
                ReleaseWordReference(images); ReleaseWordReference(controls); ReleaseWordReference(links); ReleaseWordReference(fields);
            }
        }

        private static Word.Range ResolveReviewRange(Word.Document doc, WordReviewIssue issue, bool writing, bool editing)
        {
            var block = issue.Block;
            if (block.Offset < 0 || block.Length <= 0 || block.Offset + block.Length > block.Paragraph.Length ||
                issue.Start < 0 || issue.Original.Length == 0 || issue.Original.Length > block.Length - issue.Start)
                throw new InvalidOperationException("Đề xuất nằm ngoài phạm vi rà soát.");
            var story = OpenReviewStory(doc, block.StoryType, block.Section);
            Word.Paragraphs? paragraphs = null;
            Word.Paragraph? paragraph = null;
            Word.Range? range = null;
            Word.Revisions? revisions = null;
            try
            {
                paragraphs = story.Paragraphs;
                if (block.ParagraphIndex < 1 || block.ParagraphIndex > paragraphs.Count)
                    throw new InvalidOperationException("Đoạn đã đổi. Hãy quét lại tài liệu.");
                paragraph = paragraphs[block.ParagraphIndex];
                range = paragraph.Range;
                if (range.Start != block.ParagraphStart || (range.Text ?? "").TrimEnd('\r', '\a') != block.Paragraph)
                    throw new InvalidOperationException("Vị trí hoặc nội dung gốc đã thay đổi. Hãy quét lại tài liệu.");
                var start = range.Start + block.Offset + issue.Start;
                var end = start + issue.Original.Length;
                if (end > range.End) throw new InvalidOperationException("Cụm chữ vượt khỏi đoạn đã rà soát.");
                if (writing)
                {
                    revisions = range.Revisions;
                    if (block.HasComplexContent || IsInsideReviewControl(range) || revisions.Count > 0 || HasOverlappingReviewObject(range, start, end))
                        throw new InvalidOperationException("Đoạn chứa revision hoặc đối tượng Word cần bảo toàn. Chưa ghi thay đổi.");
                    var prefix = range.Duplicate;
                    try
                    {
                        prefix.SetRange(range.Start, start);
                        if ((prefix.Text ?? "") != block.Paragraph.Substring(0, block.Offset + issue.Start))
                            throw new InvalidOperationException("Word không ánh xạ được vị trí trước cụm chữ. Chưa ghi thay đổi.");
                    }
                    finally { ReleaseWordReference(prefix); }
                }
                range.SetRange(start, end);
                if (range.Text != issue.Original) throw new InvalidOperationException("Không xác minh được cụm chữ gốc. Hãy quét lại.");
                if (editing && (HasMixedReviewFormat(range) || issue.Replacement == null || issue.Replacement.Any(char.IsControl)))
                    throw new InvalidOperationException("Cụm chữ có định dạng hỗn hợp hoặc nội dung đề xuất không hợp lệ. Chưa sửa.");
                var resolved = range;
                range = null;
                return resolved;
            }
            finally
            {
                ReleaseWordReference(revisions); ReleaseWordReference(range); ReleaseWordReference(paragraph);
                ReleaseWordReference(paragraphs); ReleaseWordReference(story);
            }
        }

        private static bool HasMixedReviewFormat(Word.Range range)
        {
            var font = range.Font;
            try
            {
                const int mixed = 9999999;
                return string.IsNullOrEmpty(font.Name) || font.Size == mixed || font.Bold == mixed || font.Italic == mixed ||
                    (int)font.Color == mixed || (int)font.Underline == mixed || font.StrikeThrough == mixed ||
                    font.Superscript == mixed || font.Subscript == mixed || font.SmallCaps == mixed || font.AllCaps == mixed ||
                    font.Hidden == mixed || font.Scaling == mixed || font.Spacing == mixed || font.Position == mixed ||
                    (int)range.HighlightColorIndex == mixed;
            }
            finally { ReleaseWordReference(font); }
        }

        public Task NavigateWordReviewAsync(string documentKey, WordReviewIssue issue, CancellationToken ct) => _sta.InvokeAsync(() =>
        {
            var doc = RequireReviewDocument(documentKey, false);
            Word.Range? range = null;
            try { range = ResolveReviewRange(doc, issue, false, false); range.Select(); return true; }
            finally { ReleaseWordReference(range); ReleaseWordReference(doc); }
        }, ct);

        public Task<HostActionResult> ApplyWordReviewAsync(string documentKey, IReadOnlyList<WordReviewIssue> issues,
            bool commentOnly, bool addComment, Func<AgentConfirmationRequest, Task<bool>> confirm, CancellationToken ct)
        {
            if (issues.Count == 0 || issues.Count > 30) throw new ArgumentException("Chọn từ 1 đến 30 đề xuất cho mỗi lần ghi.");
            if (!commentOnly && issues.Any(issue => !issue.CanApply)) throw new ArgumentException("Có mục chỉ dành để xem hoặc bình luận.");
            foreach (var group in issues.GroupBy(issue => (issue.Block.StoryType, issue.Block.Section, issue.Block.ParagraphIndex)))
            {
                var ordered = group.OrderBy(issue => issue.Start).ToArray();
                for (var i = 1; i < ordered.Length; i++)
                    if (!commentOnly && WordReviewPlan.Intersects(ordered[i - 1].Start, ordered[i - 1].Original.Length, ordered[i].Start, ordered[i].Original.Length))
                        throw new ArgumentException("Hai đề xuất chồng lấn. Chỉ chọn một trong các đề xuất đó.");
            }

            return OfficeWriteSafety.ExecuteAsync("word", "word_review_apply", documentKey,
                () => _sta.InvokeAsync(() => ReviewWriteTarget(documentKey, issues, !commentOnly), ct),
                expected => _sta.InvokeAsync(() => CommitWordReview(documentKey, expected, issues, commentOnly, addComment, ct), ct), confirm, ct);
        }

        private OfficeWriteTarget ReviewWriteTarget(string documentKey, IReadOnlyList<WordReviewIssue> issues, bool editing)
        {
            var doc = RequireReviewDocument(documentKey, true);
            try
            {
                foreach (var issue in issues) ReleaseWordReference(ResolveReviewRange(doc, issue, true, editing));
                return new OfficeWriteTarget { DocumentKey = documentKey, PartKey = "review", Address = string.Join(",", issues.Select(i => i.Id)),
                    Fingerprint = WordContentFingerprint(doc, review: true), ConfirmLocal = true, Description = $"{doc.Name} · {issues.Count} mục rà soát đã chọn" };
            }
            finally { ReleaseWordReference(doc); }
        }

        private HostActionResult CommitWordReview(string key, OfficeWriteTarget expected, IReadOnlyList<WordReviewIssue> issues,
            bool commentOnly, bool addComment, CancellationToken ct)
        {
            var actual = ReviewWriteTarget(key, issues, !commentOnly);
            if (OfficeWriteSafety.CheckUndoTarget(expected, actual) != null)
                return FailWord("word_review_apply", "Tài liệu đã thay đổi trong khi xác nhận. Chưa ghi thay đổi.");
            var doc = RequireReviewDocument(key, true);
            var didWrite = false;
            var targets = new List<(WordReviewIssue Issue, Word.Range Range)>();
            try
            {
                foreach (var issue in issues.OrderByDescending(i => i.Block.ParagraphStart + i.Block.Offset + i.Start))
                    targets.Add((issue, ResolveReviewRange(doc, issue, true, !commentOnly)));
                ct.ThrowIfCancellationRequested();
                var undo = _app.UndoRecord;
                try
                {
                    if (undo.IsRecordingCustomRecord) return FailWord("word_review_apply", "Word đang ghi một nhóm Undo khác. Hãy thử lại.");
                }
                finally { ReleaseWordReference(undo); }
                var tracking = doc.TrackRevisions;
                var revisionCount = commentOnly ? 0 : GetReviewRevisionCount(doc, issues);
                try
                {
                    var result = ExecuteWithUndo("Rà soát văn bản Word", () =>
                    {
                        try
                        {
                            if (!commentOnly && !tracking) doc.TrackRevisions = true;
                            foreach (var target in targets)
                            {
                                if (target.Range.Text != target.Issue.Original)
                                    throw new InvalidOperationException("Cụm chữ gốc đã đổi trong khi ghi.");
                                if (!commentOnly)
                                {
                                    target.Range.Text = target.Issue.Replacement!;
                                    didWrite = true;
                                }
                                if (commentOnly || addComment)
                                {
                                    var comments = doc.Comments;
                                    try
                                    {
                                        object message = target.Issue.Reason;
                                        ReleaseWordReference(comments.Add(target.Range, ref message));
                                        didWrite = true;
                                    }
                                    finally { ReleaseWordReference(comments); }
                                }
                            }
                        }
                        finally { if (!commentOnly && doc.TrackRevisions != tracking) doc.TrackRevisions = tracking; }
                        if (!commentOnly && GetReviewRevisionCount(doc, issues) <= revisionCount)
                            throw new InvalidOperationException("Word chưa ghi nhận revision của nhóm rà soát.");
                        return OkWord("word_review_apply", commentOnly ? "Đã thêm nhận xét vào vùng được chọn." :
                            "Đã ghi đề xuất dưới dạng Track Changes. Duyệt revision trong thẻ Review của Word.");
                    });
                    return RegisterWordUndo(expected, WordContentFingerprint(doc, review: true), result, review: true);
                }
                catch (Exception error) when (error is COMException or InvalidOperationException)
                {
                    if (!didWrite) return FailWord("word_review_apply", "Word không thực hiện được thao tác rà soát.");
                    var failed = FailWord("word_review_apply", "Word không hoàn tất nhóm rà soát. Hãy kiểm tra hoặc hoàn tác nhóm vừa ghi.");
                    failed.PartialWrite = true;
                    return RegisterWordUndo(expected, WordContentFingerprint(doc, review: true), failed, review: true);
                }
            }
            finally
            {
                foreach (var target in targets) ReleaseWordReference(target.Range);
                ReleaseWordReference(doc);
            }
        }

        private static int GetReviewRevisionCount(Word.Document doc, IReadOnlyList<WordReviewIssue> issues)
        {
            var count = 0;
            foreach (var target in issues.Select(i => (i.Block.StoryType, i.Block.Section)).Distinct())
            {
                var story = OpenReviewStory(doc, target.StoryType, target.Section);
                Word.Revisions? revisions = null;
                try { revisions = story.Revisions; count += revisions.Count; }
                finally { ReleaseWordReference(revisions); ReleaseWordReference(story); }
            }
            return count;
        }
    }
}
