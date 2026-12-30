using AiOffice.Core.Bridge;
using Xunit;

namespace AiOffice.Tests;

public sealed class OfficePaneBoundaryTests
{
    [Theory]
    [InlineData("https://app.local/taskpane.html?host=Excel", true)]
    [InlineData("https://app.local/teacher/index.html?v=3.0", true)]
    [InlineData("https://app.local/teacher/powerpoint_sidebar.html", false)]
    [InlineData("https://app.local:8080/taskpane.html", false)]
    [InlineData("https://app.local.example/taskpane.html", false)]
    [InlineData("http://app.local/taskpane.html", false)]
    [InlineData("https://fixture@app.local/taskpane.html", false)]
    [InlineData("about:blank", false)]
    public void OnlyPackagedEntryPagesCanSendOfficeRequests(string url, bool expected) =>
        Assert.Equal(expected, OfficePaneBoundary.IsInternalPage(url));

    [Fact]
    public void LocalPdfPreviewDoesNotBecomeAnOfficeEntryPage()
    {
        const string preview = "blob:https://app.local/8512a656-5f63-4e07-8469-d0e66aaf05bc";
        Assert.True(OfficePaneBoundary.IsLocalPreview(preview));
        Assert.False(OfficePaneBoundary.IsInternalPage(preview));
        Assert.False(OfficePaneBoundary.IsLocalPreview(preview.Replace("app.local", "example.test")));
    }
}
