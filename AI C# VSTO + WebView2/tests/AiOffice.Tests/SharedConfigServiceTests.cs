using System;
using System.IO;
using AiOffice.Core.Config;
using Xunit;

namespace AiOffice.Tests;

public class SharedConfigServiceTests : IDisposable
{
    private readonly string _tempDir;
    private readonly string? _prevEnvDir;

    public SharedConfigServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "aioffice_cfg_test_" + Guid.NewGuid().ToString("N"));
        _prevEnvDir = Environment.GetEnvironmentVariable("OFFICE_GEMINI_CONFIG_DIR");
    }

    public void Dispose()
    {
        Environment.SetEnvironmentVariable("OFFICE_GEMINI_CONFIG_DIR", _prevEnvDir);
        try
        {
            if (Directory.Exists(_tempDir)) Directory.Delete(_tempDir, true);
        }
        catch
        {
            // Cleanup best-effort
        }
    }

    [Fact]
    public void Load_ReturnsDefaultsWhenFileMissing()
    {
        var svc = new SharedConfigService(_tempDir);
        var cfg = svc.Load();

        Assert.Equal("9router", cfg.Provider);
        Assert.Equal("gemini-2.5-flash", cfg.GoogleModel);
        Assert.Equal("ag/gemini-3.8-flash-high", cfg.RouterModel);
        Assert.Equal("http://127.0.0.1:20128/v1", cfg.RouterBaseUrl);
        Assert.Equal(0.1, cfg.Temperature, 2);
        Assert.Equal("dark", cfg.Theme);
    }

    [Fact]
    public void Save_PersistsAndPreservesUnspecifiedFields()
    {
        var svc = new SharedConfigService(_tempDir);

        var first = svc.Save(new SharedConfigPatch
        {
            Provider = "google",
            ApiKey = "secret-test-key",
            GoogleModel = "gemini-2.0-flash",
            Temperature = 0.3
        });

        Assert.Equal("google", first.Provider);
        Assert.Equal("secret-test-key", first.ApiKey);
        Assert.Equal("gemini-2.0-flash", first.GoogleModel);
        Assert.NotNull(first.UpdatedAt);

        // Second partial update changes only theme and preserves prior settings
        var second = svc.Save(new SharedConfigPatch { Theme = "light" });
        Assert.Equal("google", second.Provider);
        Assert.Equal("secret-test-key", second.ApiKey);
        Assert.Equal("gemini-2.0-flash", second.GoogleModel);
        Assert.Equal(0.3, second.Temperature, 2);
        Assert.Equal("light", second.Theme);
        Assert.True(File.Exists(svc.ConfigFilePath));
        var raw = File.ReadAllText(svc.ConfigFilePath);
        Assert.DoesNotContain("secret-test-key", raw);
        Assert.DoesNotContain("\"apiKey\"", raw);
        Assert.Contains("\"apiKeyDpapi\"", raw);
        Assert.Equal("secret-test-key", new SharedConfigService(_tempDir).Load().ApiKey);
    }

    [Fact]
    public async Task ConcurrentWordAndExcelPartialSavesPreserveBothChangesAndLegacyKey()
    {
        Directory.CreateDirectory(_tempDir);
        var word = new SharedConfigService(_tempDir);
        var excel = new SharedConfigService(_tempDir);
        File.WriteAllText(word.ConfigFilePath, """{"provider":"9router","apiKey":"synthetic-legacy","theme":"dark","optimizeAgentTools":true}""");
        using var gate = new System.Threading.Barrier(2);
        var first = Task.Run(() => { gate.SignalAndWait(); return word.Save(new SharedConfigPatch { Theme = "light" }); });
        var second = Task.Run(() => { gate.SignalAndWait(); return excel.Save(new SharedConfigPatch { RouterModel = "synthetic-model" }); });
        await Task.WhenAll(first, second);
        var read = excel.Load();
        Assert.Equal("light", read.Theme);
        Assert.Equal("synthetic-model", read.RouterModel);
        Assert.True(read.OptimizeAgentTools);
        Assert.Equal("synthetic-legacy", read.ApiKey);
        Assert.DoesNotContain("synthetic-legacy", File.ReadAllText(word.ConfigFilePath));
        Assert.Single(Directory.EnumerateFiles(_tempDir));
    }

    [Fact]
    public void LoadMigratesOldPlaintextWithoutLeavingABackup()
    {
        Directory.CreateDirectory(_tempDir);
        var service = new SharedConfigService(_tempDir);
        File.WriteAllText(service.ConfigFilePath, """{"provider":"google","ApiKey":"test-legacy-only","theme":"light"}""");
        var migrated = service.Load();
        Assert.Equal("test-legacy-only", migrated.ApiKey);
        Assert.Equal("light", migrated.Theme);
        Assert.DoesNotContain("test-legacy-only", File.ReadAllText(service.ConfigFilePath));
        Assert.Single(Directory.EnumerateFiles(_tempDir));
        service.Save(new SharedConfigPatch { ApiKey = "" });
        Assert.Empty(service.Load().ApiKey);
    }

    [Fact]
    public void Constructor_RespectsEnvVarAndToleratesCorruptJson()
    {
        Directory.CreateDirectory(_tempDir);
        Environment.SetEnvironmentVariable("OFFICE_GEMINI_CONFIG_DIR", _tempDir);

        var svc = new SharedConfigService();
        Assert.Equal(_tempDir, svc.ConfigDirectory);

        File.WriteAllText(svc.ConfigFilePath, "{broken-json");
        var fallback = svc.Load();
        Assert.Equal("9router", fallback.Provider);
        Assert.Equal("dark", fallback.Theme);
        Assert.ThrowsAny<System.Text.Json.JsonException>(() => svc.Save(new SharedConfigPatch { Theme = "light" }));
        Assert.Equal("{broken-json", File.ReadAllText(svc.ConfigFilePath));
    }

    [Fact]
    public void ThemeChangeDoesNotOverwriteUndecryptableCredential()
    {
        Directory.CreateDirectory(_tempDir);
        var service = new SharedConfigService(_tempDir);
        const string old = """{"apiKeyDpapi":"synthetic-invalid-ciphertext","theme":"dark"}""";
        File.WriteAllText(service.ConfigFilePath, old);
        Assert.Throws<IOException>(() => service.Save(new SharedConfigPatch { Theme = "light" }));
        Assert.Equal(old, File.ReadAllText(service.ConfigFilePath));
    }
}
