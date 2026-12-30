using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class WordImageFillTests
{
    [Theory]
    [InlineData(true, 1)]
    [InlineData(false, 0)]
    public async Task ProposesOnceAndOnlyAppliesRequestedFieldsAfterApproval(bool approved, int writes)
    {
        var host = new FillHost();
        var calls = 0;
        var previews = 0;
        var result = await WordImageFill.RunAsync(
            "Giữ mẫu đơn nâng phụ cấp: Điền họ tên, ngày sinh và chức danh",
            host, messages =>
            {
                calls++;
                Assert.Contains("Tên tôi là", messages[1].Content);
                Assert.DoesNotContain("Người cũ", messages[1].Content);
                Assert.DoesNotContain("5%", messages[1].Content);
                return Task.FromResult(new AiChatResponse { Text = """
                    {"edits":[
                      {"paragraph":1,"label":"Tên tôi là","newValue":"Người mới","evidence":"Họ tên: Người mới"},
                      {"paragraph":2,"label":"Mức phụ cấp","oldValue":"5%","newValue":"6%","evidence":"6%"}
                    ],"missing":["ngày sinh","chức danh"]}
                    """ });
            },
            preview =>
            {
                previews++;
                Assert.Contains("Người cũ → Người mới", preview.PreviewText);
                Assert.Contains("ngày sinh", preview.PreviewText);
                Assert.DoesNotContain("6%", preview.PreviewText);
                return Task.FromResult(approved);
            }, CancellationToken.None);

        Assert.Equal(1, calls);
        Assert.Equal(1, previews);
        Assert.Equal(writes, host.Writes);
        Assert.Equal(approved, result.Success);
    }

    [Fact]
    public async Task InvalidReplyRetriesOnceWithoutWriting()
    {
        var host = new FillHost();
        var calls = 0;
        var result = await WordImageFill.RunAsync("Điền họ tên", host,
            _ => { calls++; return Task.FromResult(new AiChatResponse { Text = "invalid" }); },
            _ => throw new InvalidOperationException("Unexpected confirmation"), CancellationToken.None);
        Assert.Equal(2, calls);
        Assert.False(result.Success);
        Assert.Equal(0, host.Writes);
    }

    [Fact]
    public void MatchRejectsValueOutsideSelectedTextAndExtraParagraphText()
    {
        var paragraph = new WordFillParagraph { Index = 1, Text = "Tên: A", AllowedStart = 0, AllowedLength = 4 };
        var edit = new WordFillEdit { Paragraph = 1, Label = "Tên", OldValue = "A", NewValue = "B", Evidence = "Tên: B" };
        Assert.False(WordImageFill.TryLocate(paragraph, edit, out _));
        paragraph.Text = "Tên: A; ghi chú";
        paragraph.AllowedLength = paragraph.Text.Length;
        Assert.False(WordImageFill.TryLocate(paragraph, edit, out _));
        paragraph.Text = "Tên: A";
        Assert.True(WordImageFill.TryLocate(paragraph, edit, out var start));
        Assert.Equal(5, start);
    }

    private sealed class FillHost : IWordImageFillHost
    {
        public int Writes { get; private set; }

        public Task<WordFillSnapshot> CaptureWordFillAsync(CancellationToken ct)
        {
            var snapshot = new WordFillSnapshot { DocumentKey = "doc", DocumentName = "Mẫu Word" };
            snapshot.Paragraphs.Add(new WordFillParagraph { Index = 1, Text = "Tên tôi là: Người cũ", AllowedLength = 20 });
            snapshot.Paragraphs.Add(new WordFillParagraph { Index = 2, Text = "Mức phụ cấp: 5%", AllowedLength = 15 });
            return Task.FromResult(snapshot);
        }

        public Task<HostActionResult> ApplyWordFillAsync(WordFillSnapshot snapshot, IReadOnlyList<WordFillEdit> edits, CancellationToken ct)
        {
            Assert.Equal("doc", snapshot.DocumentKey);
            Assert.Equal("Người mới", Assert.Single(edits).NewValue);
            Writes++;
            return Task.FromResult(new HostActionResult { Success = true, Message = "Đã điền họ tên." });
        }
    }
}
