using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using AiOffice.Core.Agent;
using AiOffice.Core.Schema;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelSourceField
    {
        public string Label { get; set; } = "";
        public string? Value { get; set; }
        public string Evidence { get; set; } = "";
        public string? DocumentId { get; set; }
        public bool Missing { get; set; }
        public bool Unclear { get; set; }
    }

    public sealed class ExcelSourceTranscript
    {
        public string Transcript { get; set; } = "";
        public List<List<ExcelSourceField>> Rows { get; set; } = new List<List<ExcelSourceField>>();
        public List<ExcelSourceDocument>? Documents { get; set; }

        internal IEnumerable<string> MissingFields() =>
            Rows.SelectMany((row, index) => row.Where(cell => cell.Missing || cell.Unclear || cell.Value == null)
                .Select(cell => $"Dòng nguồn {index + 1}, {cell.Label} ({(cell.Unclear ? "khó đọc" : "thiếu")})"));

        internal ExcelSourceField? FindField(string value, string evidence)
        {
            var matching = Rows.SelectMany(row => row).Where(cell =>
                !cell.Missing && !cell.Unclear && cell.Value == value && cell.Evidence == evidence).ToArray();
            var first = matching.FirstOrDefault();
            return first != null && matching.All(cell => cell.Label == first.Label && cell.DocumentId == first.DocumentId)
                ? first : null;
        }

        internal string Describe() => JsonSerializer.Serialize(new { Rows, Documents }, ExcelAttachmentFill.Format);
    }

    internal sealed class ExcelSourceMemory
    {
        internal const string ReadInstruction =
            "Trả JSON {transcript: bản chép hiển thị cho người dùng, rows: [[{label,value,evidence,missing,unclear,documentId}]], " +
            "documents: [{id,mrz:[dòng1,dòng2]}]}. " +
            "Mỗi hàng chứa các trường của một bản ghi. value là CHUỖI ký tự gốc kể cả số 0 đầu hoặc mã dài. " +
            "evidence nêu vị trí trên ảnh và trích đúng giá trị. Nếu thiếu/mờ, đặt value=null và missing=true hoặc unclear=true. " +
            "Transcript chép nguyên văn, cho biết trường thiếu/mờ và tuyệt đối không điền số liệu suy đoán. " + OfficeChatPrompts.ExcelDocumentFields;

        private readonly Dictionary<string, (string Key, string TranscriptHash, ExcelSourceTranscript Data)> _entries =
            new Dictionary<string, (string, string, ExcelSourceTranscript)>(StringComparer.Ordinal);
        private readonly Queue<string> _order = new Queue<string>();

        internal string? Remember(string? key, string reply, out string transcript)
        {
            transcript = reply;
            try
            {
                var json = reply.TrimStart().StartsWith("```", StringComparison.Ordinal)
                    ? ActionSchemaValidator.ExtractJsonFromText(reply) ?? reply : reply;
                var source = JsonSerializer.Deserialize<ExcelSourceTranscript>(json, ExcelAttachmentFill.Format);
                if (source == null || string.IsNullOrWhiteSpace(source.Transcript)) return null;
                transcript = source.Transcript;
                if (string.IsNullOrWhiteSpace(key) || source.Rows == null) return null;
                source.Documents = source.Documents?.Where(document => document != null &&
                    !string.IsNullOrWhiteSpace(document.Id) && document.Id.Length <= 80).Take(40).ToList();
                source.Rows = source.Rows.Where(row => row != null).Take(50).Select(row => row
                    .Where(cell => cell != null && !string.IsNullOrWhiteSpace(cell.Label)).Take(64).ToList()).ToList();
                foreach (var cell in source.Rows.SelectMany(row => row))
                {
                    if (cell.Label.Length > 160) cell.Label = cell.Label.Substring(0, 160);
                    if (cell.Missing || cell.Unclear || !ExcelAttachmentFill.ValidValue(cell.Value) ||
                        string.IsNullOrWhiteSpace(cell.Evidence) || cell.Evidence.Length > 720 ||
                        cell.Evidence.IndexOf(cell.Value!, StringComparison.Ordinal) < 0)
                    {
                        cell.Value = null;
                        cell.Evidence = "";
                        if (!cell.Unclear) cell.Missing = true;
                    }
                }
                if (!source.Rows.Any(row => row.Count > 0) || source.Describe().Length > 32000) return null;
                var id = Guid.NewGuid().ToString("N");
                lock (_entries)
                {
                    _entries[id] = (key!, AgentSelection.Fingerprint(transcript), source);
                    _order.Enqueue(id);
                    if (_order.Count > 48) _entries.Remove(_order.Dequeue());
                }
                return id;
            }
            catch (JsonException) { return null; }
        }

        internal ExcelSourceTranscript? ResolveLatest(string? key, JsonElement payload)
        {
            if (string.IsNullOrEmpty(key) || !payload.TryGetProperty("conversationHistory", out var turns) ||
                turns.ValueKind != JsonValueKind.Array || turns.GetArrayLength() == 0) return null;
            var last = turns[turns.GetArrayLength() - 1];
            if (last.ValueKind != JsonValueKind.Object ||
                !last.TryGetProperty("excelSourceId", out var id) || id.ValueKind != JsonValueKind.String ||
                !last.TryGetProperty("assistant", out var reply) || reply.ValueKind != JsonValueKind.String) return null;
            lock (_entries)
                return _entries.TryGetValue(id.GetString()!, out var entry) && entry.Key == key &&
                    entry.TranscriptHash == AgentSelection.Fingerprint(reply.GetString()!) ? entry.Data : null;
        }
    }
}
