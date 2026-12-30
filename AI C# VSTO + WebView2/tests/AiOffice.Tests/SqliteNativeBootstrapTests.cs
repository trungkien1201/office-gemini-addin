using System;
using System.IO;
using AiOffice.Core.Teacher.Db;
using Xunit;

namespace AiOffice.Tests;

public class SqliteNativeBootstrapTests
{
    [Fact]
    public void EnsureNativeSqliteInDirectory_StagesRidBinaryFromCandidateSource()
    {
        var root = Path.Combine(Path.GetTempPath(), "sqlite_bootstrap_test_" + Guid.NewGuid().ToString("N"));
        var sourceDir = Path.Combine(root, "source");
        var sourceNativeDir = Path.Combine(sourceDir, "runtimes", "win-x86", "native");
        var shadowDir = Path.Combine(root, "shadow");

        Directory.CreateDirectory(sourceNativeDir);
        Directory.CreateDirectory(shadowDir);

        var sourceDll = Path.Combine(sourceNativeDir, "e_sqlite3.dll");
        File.WriteAllBytes(sourceDll, new byte[] { 0x4D, 0x5A, 0x90, 0x00 });

        try
        {
            var ok = SqliteNativeBootstrap.EnsureNativeSqliteInDirectory(shadowDir, new[] { sourceDir }, "win-x86");

            Assert.True(ok);
            var stagedRuntimeDll = Path.Combine(shadowDir, "runtimes", "win-x86", "native", "e_sqlite3.dll");
            Assert.True(File.Exists(stagedRuntimeDll));
            Assert.Equal(new byte[] { 0x4D, 0x5A, 0x90, 0x00 }, File.ReadAllBytes(stagedRuntimeDll));
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }

    [Fact]
    public void EnsureNativeSqliteInDirectory_KeepsX86AndX64IsolatedInSameShadowDir()
    {
        var root = Path.Combine(Path.GetTempPath(), "sqlite_bootstrap_rid_" + Guid.NewGuid().ToString("N"));
        var sourceDir = Path.Combine(root, "source");
        var x86NativeDir = Path.Combine(sourceDir, "runtimes", "win-x86", "native");
        var x64NativeDir = Path.Combine(sourceDir, "runtimes", "win-x64", "native");
        var shadowDir = Path.Combine(root, "shadow");

        Directory.CreateDirectory(x86NativeDir);
        Directory.CreateDirectory(x64NativeDir);
        Directory.CreateDirectory(shadowDir);

        File.WriteAllBytes(Path.Combine(x86NativeDir, "e_sqlite3.dll"), new byte[] { 0x01 });
        File.WriteAllBytes(Path.Combine(x64NativeDir, "e_sqlite3.dll"), new byte[] { 0x02 });

        try
        {
            Assert.True(SqliteNativeBootstrap.EnsureNativeSqliteInDirectory(shadowDir, new[] { sourceDir }, "win-x86"));
            Assert.True(SqliteNativeBootstrap.EnsureNativeSqliteInDirectory(shadowDir, new[] { sourceDir }, "win-x64"));

            Assert.Equal(new byte[] { 0x01 }, File.ReadAllBytes(Path.Combine(shadowDir, "runtimes", "win-x86", "native", "e_sqlite3.dll")));
            Assert.Equal(new byte[] { 0x02 }, File.ReadAllBytes(Path.Combine(shadowDir, "runtimes", "win-x64", "native", "e_sqlite3.dll")));
        }
        finally
        {
            try { Directory.Delete(root, true); } catch { }
        }
    }
}
