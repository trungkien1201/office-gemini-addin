using AiOffice.Core.Agent;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class OfficeWriteSafetyTests
{
    [Theory]
    [InlineData(true, 0, 10, 0, 10, true)]
    [InlineData(true, 0, 9, 0, 10, true)]
    [InlineData(true, 1, 10, 0, 10, false)]
    [InlineData(true, 0, 8, 0, 10, false)]
    [InlineData(false, 0, 10, 0, 10, false)]
    public void SelectionUsesActualWordBodyBoundaries(bool mainStory, int start, int end, int bodyStart, int bodyEnd, bool whole)
    {
        Assert.Equal(whole, OfficeWriteSafety.CoversWordBody(mainStory, start, end, bodyStart, bodyEnd));
    }

    [Theory]
    [InlineData(1, 1, 1, true)]
    [InlineData(1, 6, 6, true)]
    [InlineData(1, 5, 6, false)]
    [InlineData(2, 6, 6, false)]
    public void ParagraphScopeIncludesSingleParagraphDocument(int first, int last, int total, bool whole) =>
        Assert.Equal(whole, OfficeWriteSafety.CoversWordParagraphs(first, last, total));

    [Theory]
    [InlineData(true, true, false, 1, false)]
    [InlineData(true, true, true, 1, true)]
    [InlineData(true, false, false, 0, false)]
    [InlineData(false, true, false, 0, true)]
    public async Task ScopedGatePromptsOnActualImpactAndNeverWritesAfterDenial(
        bool destructive, bool hasChannel, bool approve, int expectedPrompts, bool wrote)
    {
        var prompts = 0;
        var writes = 0;
        var target = Target("word-1", "", "0:10", "original");
        target.Destructive = destructive;
        Func<AgentConfirmationRequest, Task<bool>>? callback = !hasChannel ? null : request =>
        {
            prompts++;
            Assert.Equal("replaceSelection", request.ActionType);
            return Task.FromResult(approve);
        };
        var result = await OfficeWriteSafety.ExecuteAsync("word", "replaceSelection", "word-1",
            () => Task.FromResult(target), draft =>
            {
                Assert.Same(target, draft);
                writes++;
                return Task.FromResult(new HostActionResult { Success = true });
            }, callback, CancellationToken.None);
        Assert.Equal(expectedPrompts, prompts);
        Assert.Equal(wrote ? 1 : 0, writes);
        Assert.Equal(wrote, result.Success);
    }

    [Theory]
    [InlineData("word-2", "", "0:10", "post", "Tài liệu đang mở khác")]
    [InlineData("word-1", "", "0:10", "edited", "Nội dung đã thay đổi")]
    [InlineData("book-2", "Sheet1", "A1:B5", "post", "Tài liệu đang mở khác")]
    [InlineData("book-1", "Sheet2", "A1:B5", "post", "Sheet hoặc vùng đích")]
    [InlineData("book-1", "Sheet1", "C1:D5", "post", "Sheet hoặc vùng đích")]
    [InlineData("book-1", "Sheet1", "A1:B5", "edited", "Nội dung đã thay đổi")]
    public void UndoRejectsWrongDocumentSheetRangeOrNewEdits(string document, string sheet, string address, string after, string reason)
    {
        var expected = document.StartsWith("word")
            ? Target("word-1", "", "0:10", "post")
            : Target("book-1", "Sheet1", "A1:B5", "post");
        Assert.Contains(reason, OfficeWriteSafety.CheckUndoTarget(expected, Target(document, sheet, address, after)));
        Assert.Null(OfficeWriteSafety.CheckUndoTarget(expected, expected));
    }

    [Fact]
    public void TableCreationFailureRollsBackWrittenValues()
    {
        var value = "formula and value before write";
        var before = value;
        var error = Assert.Throws<InvalidOperationException>(() =>
            OfficeWriteSafety.ApplyTableWithRollback(() => value = "temporary value",
                () => throw new InvalidOperationException("ListObjects.Add rejected the range"),
                () => value = before));
        Assert.Contains("ListObjects.Add", error.Message);
        Assert.Equal(before, value);
    }

    private static OfficeWriteTarget Target(string document, string part, string address, string fingerprint) =>
        new() { DocumentKey = document, PartKey = part, Address = address, Fingerprint = fingerprint };
}
