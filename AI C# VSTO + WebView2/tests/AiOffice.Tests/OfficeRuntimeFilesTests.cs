using AiOffice.Core.Host;
using Xunit;

namespace AiOffice.Tests;

public sealed class OfficeRuntimeFilesTests
{
    [Fact]
    public void CleansOnlyOwnedExpiredFiles()
    {
        var dir = Directory.CreateTempSubdirectory("office-clean-test");
        try
        {
            var old = Path.Combine(dir.FullName, "aioffice-" + Guid.NewGuid().ToString("N") + ".docx");
            var newFile = Path.Combine(dir.FullName, "aioffice-" + Guid.NewGuid().ToString("N") + ".xlsm");
            var other = Path.Combine(dir.FullName, "other.docx");
            foreach (var file in new[] { old, newFile, other }) File.WriteAllText(file, "fixture");
            var now = DateTime.UtcNow;
            File.SetLastWriteTimeUtc(old, now.AddDays(-10));
            File.SetLastWriteTimeUtc(other, now.AddDays(-10));
            OfficeRuntimeFiles.CleanExpired(dir.FullName, now, TimeSpan.FromDays(7));
            Assert.False(File.Exists(old));
            Assert.True(File.Exists(newFile));
            Assert.True(File.Exists(other));
        }
        finally { dir.Delete(true); }
    }

    [Fact]
    public void KeepsThreeBoundedLogsAndRedactsPathAndDocumentNames()
    {
        var dir = Directory.CreateTempSubdirectory("office-log-test");
        try
        {
            for (var i = 0; i < 100; i++)
                OfficeRuntimeFiles.AppendDiagnostic(dir.FullName, @"Open C:\Users\SyntheticPerson\PrivateReport.docx", 500);
            var files = dir.GetFiles();
            Assert.Equal(3, files.Length);
            Assert.All(files, file =>
            {
                Assert.True(file.Length <= 500);
                var content = File.ReadAllText(file.FullName);
                Assert.DoesNotContain("SyntheticPerson", content);
                Assert.DoesNotContain("PrivateReport", content);
            });
        }
        finally { dir.Delete(true); }
    }
}
