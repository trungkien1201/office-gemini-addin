using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public class OpenOfficeDocumentsTests
{
    [Theory]
    [InlineData("excel", "word")]
    [InlineData("word", "excel")]
    public async Task ReadsOnlyTheApprovedSourceAcrossApps(string host, string sourceApp)
    {
        var transport = new SourceTransport(sourceApp);
        var approvals = 0;
        var options = new AgentExecutionOptions
        {
            Host = host,
            UserGoal = $"Đọc file {sourceApp} đang mở",
            OpenOfficeDocuments = transport,
            RequestUserConfirmation = confirmation =>
            {
                approvals++;
                Assert.True(confirmation.RequiresExplicitConfirmation);
                Assert.Contains("2", confirmation.PreviewText);
                return Task.FromResult(true);
            }
        };
        using var list = JsonDocument.Parse(JsonSerializer.Serialize(new { app = sourceApp }));
        var listed = await OfficeAgentTools.ExecuteToolAsync("list_open_office_documents", list.RootElement, options);
        Assert.Equal(2, Assert.IsAssignableFrom<IReadOnlyList<OpenOfficeDocument>>(listed.Details).Count);

        using var read = JsonDocument.Parse(JsonSerializer.Serialize(new { app = sourceApp, processId = 2, documentId = "same-id", startItem = 31 }));
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("read_open_office_document", read.RootElement, options)).Success);
        Assert.True((await OfficeAgentTools.ExecuteToolAsync("read_open_office_document", read.RootElement, options)).Success);
        Assert.Equal(1, approvals);
        Assert.Equal(new[] { 2, 2 }, transport.ReadProcesses);
        Assert.Equal(31, transport.LastRequest?.StartItem);

        transport.Closed = true;
        Assert.False((await OfficeAgentTools.ExecuteToolAsync("read_open_office_document", read.RootElement, options)).Success);
        Assert.Equal(2, transport.ReadProcesses.Count);
    }

    [Fact]
    public async Task DeniedSourceDoesNotReturnContent()
    {
        var transport = new SourceTransport("word");
        var options = new AgentExecutionOptions { Host = "excel", UserGoal = "Đọc file Word đang mở", OpenOfficeDocuments = transport,
            RequestUserConfirmation = _ => Task.FromResult(false) };
        using var args = JsonDocument.Parse("{\"app\":\"word\",\"processId\":1,\"documentId\":\"same-id\"}");
        var result = await OfficeAgentTools.ExecuteToolAsync("read_open_office_document", args.RootElement, options);
        Assert.True(result.Cancelled);
        Assert.Empty(transport.ReadProcesses);
    }

    [Theory]
    [InlineData("Tóm tắt ảnh đính kèm")]
    [InlineData("Điền ảnh vào sheet hiện tại")]
    [InlineData("Đọc ảnh, không đọc các file đang mở")]
    [InlineData("Giải thích “đọc file Word đang mở”")]
    public async Task UnrequestedSourceIsNeitherListedNorRead(string goal)
    {
        var transport = new SourceTransport("word");
        var options = new AgentExecutionOptions { Host = "excel", UserGoal = goal, OpenOfficeDocuments = transport,
            RequestUserConfirmation = _ => throw new InvalidOperationException("Không được mở xác nhận đọc nguồn.") };
        using var args = JsonDocument.Parse("""{"app":"word","processId":1,"documentId":"same-id"}""");
        foreach (var name in new[] { "list_open_office_documents", "read_open_office_document", "list_open_excel_workbooks" })
            Assert.Equal("AgentTargetBlocked", (await OfficeAgentTools.ExecuteToolAsync(name, args.RootElement, options)).ErrorType);
        Assert.Equal(0, transport.ListCalls);
        Assert.Empty(transport.ReadProcesses);
    }

    private sealed class SourceTransport(string app) : IOpenOfficeDocuments
    {
        public List<int> ReadProcesses { get; } = new();
        public int ListCalls { get; private set; }
        public OpenOfficeReadRequest? LastRequest { get; private set; }
        public bool Closed { get; set; }

        public Task<IReadOnlyList<OpenOfficeDocument>> ListAsync(string requestedApp, CancellationToken ct)
        {
            ListCalls++;
            Assert.Equal(app, requestedApp);
            return Task.FromResult<IReadOnlyList<OpenOfficeDocument>>(Closed ? Array.Empty<OpenOfficeDocument>() : new[]
            {
                new OpenOfficeDocument { Id = "same-id", App = app, ProcessId = 1, Name = "BaoCao" },
                new OpenOfficeDocument { Id = "same-id", App = app, ProcessId = 2, Name = "BaoCao" }
            });
        }

        public Task<HostActionResult> ReadAsync(OpenOfficeDocument document, OpenOfficeReadRequest request, CancellationToken ct)
        {
            ReadProcesses.Add(document.ProcessId);
            LastRequest = request;
            return Task.FromResult(new HostActionResult { Success = true, Details = "Nội dung mẫu" });
        }
    }
}
