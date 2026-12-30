using System.Reflection;
using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Gateway;
using Xunit;

namespace AiOffice.Tests;

public sealed class WordReviewContractTests
{
    [Fact]
    public void ReadOnlyRevisionToolExposesTheOperationUsedByWordExecutor()
    {
        var chooser = typeof(OfficeAgentTools).GetMethod("GetToolsForRequest", BindingFlags.Static | BindingFlags.NonPublic)!;
        var tools = (List<AiToolDefinition>)chooser.Invoke(null, new object?[] { "word", "Đọc Track Changes", false, null })!;
        var review = tools.Single(tool => tool.Function.Name == "word_review_and_export");
        var actions = review.Function.Parameters.GetProperty("properties").GetProperty("action").GetProperty("enum");
        Assert.Contains(actions.EnumerateArray(), action => action.GetString() == "getTrackChanges");
        Assert.DoesNotContain(actions.EnumerateArray(), action => action.GetString() == "resolveRevision");
    }
}
