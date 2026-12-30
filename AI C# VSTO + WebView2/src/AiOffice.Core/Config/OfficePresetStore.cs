using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Threading;
using AiOffice.Core.Excel;

namespace AiOffice.Core.Config
{
    public sealed class OfficePreset
    {
        public int Version { get; set; } = 1;
        public string Id { get; set; } = "";
        public string Name { get; set; } = "";
        public string Host { get; set; } = "";
        public string Action { get; set; } = "chat";
        public string Prompt { get; set; } = "";
        public ExcelQualityRequest? Quality { get; set; }
    }

    public sealed class OfficePresetStore
    {
        private static readonly object Gate = new object();
        private static readonly JsonSerializerOptions Json = new JsonSerializerOptions { PropertyNameCaseInsensitive = true };
        private readonly string _file;
        public OfficePresetStore(string directory) => _file = Path.Combine(directory, "office_presets.json");

        public static bool IsValid(OfficePreset? preset) => preset != null && preset.Version == 1 &&
            Guid.TryParseExact(preset.Id, "N", out _) &&
            (preset.Host == "word" || preset.Host == "excel") &&
            !string.IsNullOrWhiteSpace(preset.Name) && preset.Name.Length <= 80 &&
            preset.Prompt != null && preset.Prompt.Length <= 2000 &&
            (preset.Action == "chat" && !string.IsNullOrWhiteSpace(preset.Prompt) && preset.Quality == null ||
             preset.Action == "wordSummary" && preset.Host == "word" && preset.Prompt.Length == 0 && preset.Quality == null ||
             preset.Action == "quality" && preset.Host == "excel" && preset.Prompt.Length == 0 &&
             preset.Quality != null && ValidQuality(preset.Quality));

        private static bool ValidQuality(ExcelQualityRequest options)
        {
            if (options.Scope != "selection" && options.Scope != "sheet" && options.Scope != "range" ||
                options.Address?.Length > 40 || options.HeaderRow < 0 || options.HeaderRow > 1048576 ||
                options.KeyColumns?.Length > 500 || options.RequiredColumns?.Length > 500) return false;
            if (options.Scope == "range" && !Regex.IsMatch(options.Address ?? "",
                @"^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Z]{1,3}\$?[1-9]\d{0,6})?$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)) return false;
            try
            {
                ExcelQualityAnalyzer.ParseColumns(options.KeyColumns);
                ExcelQualityAnalyzer.ParseColumns(options.RequiredColumns);
                return true;
            }
            catch (ArgumentException) { return false; }
        }

        public List<OfficePreset> Load()
        {
            lock (Gate)
            {
                if (!File.Exists(_file)) return Defaults();
                try
                {
                    using var stream = new FileStream(_file, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
                    if (stream.Length > 512_000) throw new InvalidDataException("Tệp lệnh mẫu vượt giới hạn.");
                    using var reader = new StreamReader(stream);
                    var items = JsonSerializer.Deserialize<List<OfficePreset>>(reader.ReadToEnd(), Json);
                    if (items == null || items.Count > 80 || items.Any(item => !IsValid(item)) ||
                        items.Select(item => item.Id).Distinct(StringComparer.OrdinalIgnoreCase).Count() != items.Count)
                        throw new InvalidDataException("Tệp lệnh mẫu có cấu trúc không hợp lệ. Bản gốc được giữ lại.");
                    return items;
                }
                catch (JsonException error)
                {
                    throw new InvalidDataException("Tệp lệnh mẫu bị lỗi. Bản gốc được giữ lại.", error);
                }
            }
        }

        public List<OfficePreset> Save(OfficePreset preset)
        {
            if (string.IsNullOrWhiteSpace(preset.Id)) preset.Id = Guid.NewGuid().ToString("N");
            if (!IsValid(preset)) throw new ArgumentException("Lệnh mẫu không hợp lệ.");
            return Update(items =>
            {
                if (preset.Quality != null && preset.Quality.Scope != "range") preset.Quality.Address = null;
                items.RemoveAll(item => item.Id == preset.Id);
                if (items.Count >= 80) throw new InvalidOperationException("Đã lưu tối đa 80 lệnh mẫu.");
                items.Add(preset);
                return true;
            });
        }

        public List<OfficePreset> Delete(string id)
        {
            return Update(items => items.RemoveAll(item => item.Id == id) > 0);
        }

        private List<OfficePreset> Update(Func<List<OfficePreset>, bool> change)
        {
            using var mutex = new Mutex(false, @"Local\AiOffice.Presets." +
                Agent.AgentSelection.Fingerprint(Path.GetFullPath(_file).ToUpperInvariant()).Replace('/', '_'));
            var held = false;
            try
            {
                try { held = mutex.WaitOne(TimeSpan.FromSeconds(2)); } catch (AbandonedMutexException) { held = true; }
                if (!held) throw new IOException("Một cửa sổ Office khác đang lưu lệnh mẫu. Hãy thử lại.");
                var items = Load();
                if (change(items)) Write(items);
                return items;
            }
            finally { if (held) mutex.ReleaseMutex(); }
        }

        private void Write(List<OfficePreset> items)
        {
            var directory = Path.GetDirectoryName(_file)!;
            Directory.CreateDirectory(directory);
            var temporary = Path.Combine(directory, "office_presets_" + Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                File.WriteAllText(temporary, JsonSerializer.Serialize(items, Json));
                if (File.Exists(_file)) File.Replace(temporary, _file, null);
                else File.Move(temporary, _file);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        private static List<OfficePreset> Defaults()
        {
            OfficePreset Excel(int id, string name, ExcelQualityRequest options) => new OfficePreset
                { Id = id.ToString("x32"), Name = name, Host = "excel", Action = "quality", Quality = options };
            return new List<OfficePreset>
            {
                Excel(1, "Quét lỗi công thức", new ExcelQualityRequest { Scope = "sheet" }),
                Excel(2, "Tìm mã trùng", new ExcelQualityRequest { KeyColumns = "A", FormulaErrors = false }),
                Excel(3, "Tô ô thiếu dữ liệu", new ExcelQualityRequest { RequiredColumns = "A", FormulaErrors = false }),
                Excel(4, "Tạo báo cáo chất lượng", new ExcelQualityRequest { Scope = "sheet", KeyColumns = "A", RequiredColumns = "A" }),
                new OfficePreset { Id = 5.ToString("x32"), Name = "Tóm tắt vùng chọn", Host = "word", Action = "wordSummary" }
            };
        }
    }
}
