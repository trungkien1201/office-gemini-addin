using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Threading;
using AiOffice.Core.Agent;

namespace AiOffice.Core.Config
{
    /// <summary>
    /// Shared AI configuration model synchronized across Word, Excel, and desktop settings.
    /// Matches %LOCALAPPDATA%\OfficeGemini\shared_ai_config.json.
    /// </summary>
    public sealed class SharedConfig
    {
        [JsonPropertyName("provider")]
        public string Provider { get; set; } = "9router";

        [JsonPropertyName("apiKey")]
        public string ApiKey { get; set; } = string.Empty;

        [JsonPropertyName("googleModel")]
        public string GoogleModel { get; set; } = "gemini-2.5-flash";

        [JsonPropertyName("routerModel")]
        public string RouterModel { get; set; } = "ag/gemini-3.8-flash-high";

        [JsonPropertyName("routerBaseUrl")]
        public string RouterBaseUrl { get; set; } = "http://127.0.0.1:20128/v1";

        [JsonPropertyName("temperature")]
        public double Temperature { get; set; } = 0.1;

        [JsonPropertyName("theme")]
        public string Theme { get; set; } = "dark";

        [JsonPropertyName("optimizeAgentTools")]
        public bool OptimizeAgentTools { get; set; } = true;

        [JsonPropertyName("updatedAt")]
        public string? UpdatedAt { get; set; }
    }

    /// <summary>
    /// Partial update payload for shared AI configuration.
    /// </summary>
    public sealed class SharedConfigPatch
    {
        [JsonPropertyName("provider")]
        public string? Provider { get; set; }

        [JsonPropertyName("apiKey")]
        public string? ApiKey { get; set; }

        [JsonPropertyName("googleModel")]
        public string? GoogleModel { get; set; }

        [JsonPropertyName("routerModel")]
        public string? RouterModel { get; set; }

        [JsonPropertyName("routerBaseUrl")]
        public string? RouterBaseUrl { get; set; }

        [JsonPropertyName("temperature")]
        public double? Temperature { get; set; }

        [JsonPropertyName("theme")]
        public string? Theme { get; set; }

        [JsonPropertyName("optimizeAgentTools")]
        public bool? OptimizeAgentTools { get; set; }
    }

    /// <summary>
    /// Reads and persists %LOCALAPPDATA%\OfficeGemini\shared_ai_config.json safely.
    /// Supports directory override via constructor or OFFICE_GEMINI_CONFIG_DIR for isolated tests.
    /// </summary>
    public sealed class SharedConfigService
    {
        private const string EnvConfigDir = "OFFICE_GEMINI_CONFIG_DIR";
        private const string ProtectedKeyProperty = "apiKeyDpapi";
        private static readonly JsonSerializerOptions JsonOptions = new JsonSerializerOptions
        {
            PropertyNameCaseInsensitive = true,
            WriteIndented = true
        };

        private readonly string _configDir;
        private readonly object _syncLock = new object();

        public SharedConfigService(string? configDir = null)
        {
            if (!string.IsNullOrWhiteSpace(configDir))
            {
                _configDir = configDir!.Trim();
            }
            else
            {
                var envDir = Environment.GetEnvironmentVariable(EnvConfigDir);
                _configDir = !string.IsNullOrWhiteSpace(envDir)
                    ? envDir!.Trim()
                    : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "OfficeGemini");
            }
        }

        public string ConfigDirectory => _configDir;

        public string ConfigFilePath => Path.Combine(_configDir, "shared_ai_config.json");

        public static SharedConfig CreateDefaults()
        {
            var envKey = Environment.GetEnvironmentVariable("NINE_ROUTER_API_KEY") ?? string.Empty;
            var envRouterBase = Environment.GetEnvironmentVariable("NINE_ROUTER_BASE_URL");
            return new SharedConfig
            {
                Provider = "9router",
                ApiKey = envKey,
                GoogleModel = "gemini-2.5-flash",
                RouterModel = "ag/gemini-3.8-flash-high",
                RouterBaseUrl = !string.IsNullOrWhiteSpace(envRouterBase) ? envRouterBase!.Trim() : "http://127.0.0.1:20128/v1",
                Temperature = 0.1,
                Theme = "dark"
            };
        }

        public SharedConfig Load()
        {
            return WithConfigLock(() => Read(migrate: true));
        }

        private SharedConfig Read(bool migrate, bool forSave = false, bool replacingKey = false)
        {
            var defaults = CreateDefaults();
            SharedConfig? parsed;
            string? encrypted = null;
            bool hasLegacyKey;
            try
            {
                if (!File.Exists(ConfigFilePath)) return defaults;
                var json = File.ReadAllText(ConfigFilePath, Encoding.UTF8);
                parsed = JsonSerializer.Deserialize<SharedConfig>(json, JsonOptions);
                if (parsed == null)
                {
                    if (forSave) throw new JsonException("Cấu hình hiện tại rỗng hoặc không hợp lệ.");
                    return defaults;
                }
                using var document = JsonDocument.Parse(json);
                hasLegacyKey = false;
                foreach (var property in document.RootElement.EnumerateObject())
                {
                    if (string.Equals(property.Name, "apiKey", StringComparison.OrdinalIgnoreCase)) hasLegacyKey = true;
                    if (string.Equals(property.Name, ProtectedKeyProperty, StringComparison.OrdinalIgnoreCase) &&
                        property.Value.ValueKind == JsonValueKind.String) encrypted = property.Value.GetString();
                }
            }
            catch (JsonException) when (!forSave) { return defaults; }
            catch (IOException) when (!forSave) { return defaults; }

            if (!string.IsNullOrEmpty(encrypted))
            {
                parsed.ApiKey = DecodeKey(encrypted!);
                if (forSave && !replacingKey && parsed.ApiKey.Length == 0)
                    throw new IOException("Windows không đọc được khóa đã lưu. Hãy nhập lại khóa trước khi lưu thay đổi.");
            }
            else if (!hasLegacyKey)
                parsed.ApiKey = string.Empty;
            var normalized = Normalize(parsed, defaults);
            if (migrate && hasLegacyKey) Write(normalized);
            return normalized;
        }

        public SharedConfig Save(SharedConfigPatch patch)
        {
            if (patch == null) throw new ArgumentNullException(nameof(patch));

            return WithConfigLock(() =>
            {
                var current = Read(migrate: false, forSave: true, replacingKey: patch.ApiKey != null);
                var next = new SharedConfig
                {
                    Provider = string.Equals(patch.Provider, "google", StringComparison.OrdinalIgnoreCase)
                        ? "google"
                        : (string.Equals(patch.Provider, "9router", StringComparison.OrdinalIgnoreCase) ? "9router" : current.Provider),
                    ApiKey = patch.ApiKey != null ? patch.ApiKey.Trim() : current.ApiKey,
                    GoogleModel = !string.IsNullOrWhiteSpace(patch.GoogleModel) ? patch.GoogleModel!.Trim() : current.GoogleModel,
                    RouterModel = !string.IsNullOrWhiteSpace(patch.RouterModel) ? patch.RouterModel!.Trim() : current.RouterModel,
                    RouterBaseUrl = !string.IsNullOrWhiteSpace(patch.RouterBaseUrl) ? patch.RouterBaseUrl!.Trim().TrimEnd('/') : current.RouterBaseUrl,
                    Temperature = patch.Temperature.HasValue ? Math.Max(0.0, Math.Min(2.0, patch.Temperature.Value)) : current.Temperature,
                    Theme = string.Equals(patch.Theme, "light", StringComparison.OrdinalIgnoreCase)
                        ? "light"
                        : (string.Equals(patch.Theme, "dark", StringComparison.OrdinalIgnoreCase) ? "dark" : current.Theme),
                    OptimizeAgentTools = patch.OptimizeAgentTools ?? current.OptimizeAgentTools,
                    UpdatedAt = DateTime.UtcNow.ToString("O")
                };

                Write(next);
                return next;
            });
        }

        private SharedConfig WithConfigLock(Func<SharedConfig> readOrWrite)
        {
            lock (_syncLock)
            {
                var path = Path.GetFullPath(ConfigFilePath).ToUpperInvariant();
                using var mutex = new Mutex(false, @"Local\AiOffice.SharedConfig." + AgentSelection.Fingerprint(path).Replace('/', '_'));
                try
                {
                    if (!mutex.WaitOne(TimeSpan.FromSeconds(5)))
                        throw new IOException("Word hoặc Excel đang lưu cấu hình. Hãy thử lại.");
                }
                catch (AbandonedMutexException) { }
                try { return readOrWrite(); }
                finally { mutex.ReleaseMutex(); }
            }
        }

        private void Write(SharedConfig config)
        {
            var json = JsonSerializer.SerializeToNode(config, JsonOptions)!.AsObject();
            json.Remove("apiKey");
            if (!string.IsNullOrEmpty(config.ApiKey))
            {
                var clear = Encoding.UTF8.GetBytes(config.ApiKey);
                try { json[ProtectedKeyProperty] = Convert.ToBase64String(ProtectedData.Protect(clear, null, DataProtectionScope.CurrentUser)); }
                finally { Array.Clear(clear, 0, clear.Length); }
            }
            Directory.CreateDirectory(_configDir);
            var temporary = Path.Combine(_configDir, "shared_ai_config_" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.WriteAllText(temporary, json.ToJsonString(JsonOptions), new UTF8Encoding(false));
                if (File.Exists(ConfigFilePath)) File.Replace(temporary, ConfigFilePath, null);
                else File.Move(temporary, ConfigFilePath);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        private static string DecodeKey(string encrypted)
        {
            try
            {
                var clear = ProtectedData.Unprotect(Convert.FromBase64String(encrypted), null, DataProtectionScope.CurrentUser);
                try { return Encoding.UTF8.GetString(clear); }
                finally { Array.Clear(clear, 0, clear.Length); }
            }
            catch (CryptographicException) { return string.Empty; }
            catch (FormatException) { return string.Empty; }
        }

        private static SharedConfig Normalize(SharedConfig loaded, SharedConfig defaults)
        {
            return new SharedConfig
            {
                Provider = string.Equals(loaded.Provider, "google", StringComparison.OrdinalIgnoreCase) ? "google" : "9router",
                ApiKey = loaded.ApiKey ?? defaults.ApiKey,
                GoogleModel = !string.IsNullOrWhiteSpace(loaded.GoogleModel) ? loaded.GoogleModel.Trim() : defaults.GoogleModel,
                RouterModel = !string.IsNullOrWhiteSpace(loaded.RouterModel) ? loaded.RouterModel.Trim() : defaults.RouterModel,
                RouterBaseUrl = !string.IsNullOrWhiteSpace(loaded.RouterBaseUrl) ? loaded.RouterBaseUrl.Trim().TrimEnd('/') : defaults.RouterBaseUrl,
                Temperature = loaded.Temperature >= 0 && loaded.Temperature <= 2.0 ? loaded.Temperature : defaults.Temperature,
                Theme = string.Equals(loaded.Theme, "light", StringComparison.OrdinalIgnoreCase) ? "light" : "dark",
                OptimizeAgentTools = loaded.OptimizeAgentTools,
                UpdatedAt = loaded.UpdatedAt
            };
        }
    }
}
