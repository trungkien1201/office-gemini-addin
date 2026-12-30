using AiOffice.Core;
using Xunit;

namespace AiOffice.Tests;

public class CoreSmokeTests
{
    [Fact]
    public void ProductMetadata_IsValid()
    {
        Assert.Equal("Gemini Office Suite VSTO", CoreAssemblyInfo.ProductName);
        Assert.False(string.IsNullOrWhiteSpace(CoreAssemblyInfo.Version));
    }
}
