using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.Json;
using System.Threading;
using AiOffice.Core.Word;

namespace AiOffice.Core.Config
{
    internal sealed class SmartTemplateStore
    {
        private readonly string _path;

        private sealed class State
        {
            public int Version { get; set; } = 1;
            public List<SmartPreset> Items { get; set; } = new List<SmartPreset>();
        }

        public SmartTemplateStore(string directory) => _path = Path.Combine(directory, "smart_template_mappings.json");

        public List<SmartPreset> Read()
        {
            if (!File.Exists(_path)) return new List<SmartPreset>();
            using var file = new FileStream(_path, FileMode.Open, FileAccess.Read, FileShare.Read | FileShare.Delete);
            if (file.Length > 2_000_000) throw new InvalidDataException("File cấu hình ánh xạ vượt giới hạn.");
            try
            {
                using var reader = new StreamReader(file);
                var state = JsonSerializer.Deserialize<State>(reader.ReadToEnd());
                if (state?.Version != 1 || state.Items == null || state.Items.Count > 100 ||
                    state.Items.Any(item => item == null || !Guid.TryParseExact(item.Id, "N", out _)) ||
                    state.Items.Select(item => item.Id).Distinct().Count() != state.Items.Count)
                    throw new InvalidDataException("File cấu hình ánh xạ không hợp lệ. Bản gốc được giữ lại.");
                foreach (var item in state.Items) SmartTemplatePlan.Validate(item);
                return state.Items;
            }
            catch (JsonException error) { throw new InvalidDataException("File cấu hình ánh xạ bị lỗi.", error); }
        }

        public List<SmartPreset> Save(SmartPreset preset)
        {
            SmartTemplatePlan.Validate(preset);
            if (string.IsNullOrWhiteSpace(preset.Name) || preset.Name.Length > 80)
                throw new ArgumentException("Nhập tên cấu hình dài tối đa 80 ký tự.");
            if (preset.Id.Length == 0) preset.Id = Guid.NewGuid().ToString("N");
            if (!Guid.TryParseExact(preset.Id, "N", out _)) throw new ArgumentException("ID cấu hình không hợp lệ.");
            return Edit(items =>
            {
                items.RemoveAll(item => item.Id == preset.Id);
                items.Add(preset);
            });
        }

        public List<SmartPreset> Delete(string id) => Edit(items => items.RemoveAll(item => item.Id == id));

        private List<SmartPreset> Edit(Action<List<SmartPreset>> apply)
        {
            using var mutex = new Mutex(false, @"Local\AiOffice.SmartTemplate." +
                SmartTemplatePlan.Signature(Path.GetFullPath(_path).ToUpperInvariant()).Replace('/', '_'));
            try
            {
                if (!mutex.WaitOne(TimeSpan.FromSeconds(3))) throw new IOException("Một cửa sổ khác đang lưu cấu hình ánh xạ.");
            }
            catch (AbandonedMutexException) { }
            try
            {
                var items = Read();
                apply(items);
                if (items.Count > 100) throw new ArgumentException("Chỉ lưu tối đa 100 cấu hình ánh xạ.");
                Directory.CreateDirectory(Path.GetDirectoryName(_path)!);
                var staged = _path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                try
                {
                    File.WriteAllText(staged, JsonSerializer.Serialize(new State { Items = items }));
                    if (File.Exists(_path)) File.Replace(staged, _path, null);
                    else File.Move(staged, _path);
                }
                finally { if (File.Exists(staged)) File.Delete(staged); }
                return items;
            }
            finally { mutex.ReleaseMutex(); }
        }
    }
}
