using System;
using System.IO;
using AiOffice.Core.Bridge;
using Xunit;

namespace AiOffice.Tests;

public class UiAssetLocatorTests : IDisposable
{
    private readonly string _tempRoot;

    public UiAssetLocatorTests()
    {
        _tempRoot = Path.Combine(Path.GetTempPath(), "aioffice_ui_test_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempRoot);
    }

    public void Dispose()
    {
        try { if (Directory.Exists(_tempRoot)) Directory.Delete(_tempRoot, true); } catch { }
    }

    [Fact]
    public void ResolveUiFolderPath_SkipsShadowCopyDl3DirAndFindsRealUiFolder()
    {
        // Simulate VSTO shadow-copy dl3 directory (contains only dll, no taskpane.html)
        var shadowDir = Path.Combine(_tempRoot, "dl3", "VH588CDE.P9C", "assembly");
        Directory.CreateDirectory(shadowDir);

        // Simulate real bin\Debug directory containing AiOffice.UI\taskpane.html
        var realBinDir = Path.Combine(_tempRoot, "src", "AiOffice.ExcelAddin", "bin", "Debug");
        var uiDir = Path.Combine(realBinDir, "AiOffice.UI");
        Directory.CreateDirectory(uiDir);
        File.WriteAllText(Path.Combine(uiDir, "taskpane.html"), "<html><body>OK</body></html>");

        var resolved = UiAssetLocator.ResolveUiFolderPath(null, new[] { shadowDir, realBinDir });
        Assert.Equal(uiDir, resolved);
    }

    [Fact]
    public void ResolveUiFolderPath_FindsSrcAiOfficeUiByWalkingUpParents()
    {
        var nestedDir = Path.Combine(_tempRoot, "src", "AiOffice.Core", "bin", "Debug", "netstandard2.0");
        Directory.CreateDirectory(nestedDir);

        var srcUi = Path.Combine(_tempRoot, "src", "AiOffice.UI");
        Directory.CreateDirectory(srcUi);
        File.WriteAllText(Path.Combine(srcUi, "taskpane.html"), "<html></html>");

        var resolved = UiAssetLocator.ResolveUiFolderPath(null, new[] { nestedDir });
        Assert.Equal(srcUi, resolved);
    }

    [Fact]
    public void ResolveUiFolderPath_ThrowsWhenTaskPaneHtmlMissingEverywhere()
    {
        var emptyDir = Path.Combine(_tempRoot, "empty");
        Directory.CreateDirectory(emptyDir);

        Assert.Throws<DirectoryNotFoundException>(() =>
            UiAssetLocator.ResolveUiFolderPath(null, new[] { emptyDir }));
    }

    [Fact]
    public void TryGetDirectoryFromCodeBase_PreservesHashCharacterWithoutFragmentTruncation()
    {
        var binDir = Path.Combine(_tempRoot, "AI C# VSTO + WebView2", "src", "AiOffice.WordAddin", "bin", "Debug");
        var codeBase = "file:///" + binDir.Replace('\\', '/') + "/AiOffice.WordAddin.DLL";

        var dir = UiAssetLocator.TryGetDirectoryFromCodeBase(codeBase);

        Assert.Equal(binDir, dir);
    }

    [Fact]
    public void ResolveUiFolderPath_SkipsLegacyRootTaskPaneHtmlWithoutVstoBridge()
    {
        var legacyRoot = Path.Combine(_tempRoot, "office-gemini-addin");
        Directory.CreateDirectory(legacyRoot);
        File.WriteAllText(Path.Combine(legacyRoot, "taskpane.html"), "<html>legacy node</html>");

        var realUiDir = Path.Combine(legacyRoot, "AI C# VSTO + WebView2", "src", "AiOffice.WordAddin", "bin", "Debug", "AiOffice.UI");
        Directory.CreateDirectory(realUiDir);
        File.WriteAllText(Path.Combine(realUiDir, "taskpane.html"), "<html>vsto</html>");
        File.WriteAllText(Path.Combine(realUiDir, "vstoBridge.js"), "// bridge");

        var binDir = Directory.GetParent(realUiDir)!.FullName;
        var resolved = UiAssetLocator.ResolveUiFolderPath(null, new[] { legacyRoot, binDir });

        Assert.Equal(realUiDir, resolved);
    }
}
