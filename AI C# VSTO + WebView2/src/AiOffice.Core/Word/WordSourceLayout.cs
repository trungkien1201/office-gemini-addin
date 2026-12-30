using System;
using System.Collections.Generic;
using System.Text.Json;
using AiOffice.Core.Agent;

namespace AiOffice.Core.Word
{
    internal sealed class WordSourceLayout
    {
        internal const string Fields = "loại văn bản (kind), hai cột (columns), bảng và ô gộp (tables), " +
            "dòng căn giữa (centered), chữ đậm/nghiêng (emphasis), đường kẻ (rules)";
        internal const string ReadInstruction = "Trả duy nhất JSON {\"transcript\":\"bản chép nguyên văn\",\"layout\":{...}}. " +
            "Layout chứa ghi chú ngắn theo các trường: " + Fields + ". Chỉ mô tả những gì thấy trong ảnh.";

        private readonly Dictionary<string, (string DocumentKey, string Transcript, string Layout)> _notes =
            new Dictionary<string, (string, string, string)>(StringComparer.Ordinal);
        private readonly Queue<string> _order = new Queue<string>();

        internal string? Extract(string text, string? documentKey, out string transcript)
        {
            transcript = text;
            try
            {
                var candidate = text.Trim();
                if (candidate.StartsWith("```", StringComparison.Ordinal) && candidate.EndsWith("```", StringComparison.Ordinal))
                    candidate = Schema.ActionSchemaValidator.ExtractJsonFromText(candidate) ?? candidate;
                using var doc = JsonDocument.Parse(candidate);
                if (doc.RootElement.ValueKind == JsonValueKind.Object &&
                    doc.RootElement.TryGetProperty("transcript", out var value) && value.ValueKind == JsonValueKind.String)
                    transcript = value.GetString() ?? "";
                else return null;
                var layout = ReadNote(doc.RootElement);
                if (string.IsNullOrWhiteSpace(documentKey) || string.IsNullOrWhiteSpace(transcript) || layout == null)
                    return null;
                var id = Guid.NewGuid().ToString("N");
                lock (_notes)
                {
                    _notes[id] = (documentKey!, AgentSelection.Fingerprint(transcript), layout);
                    _order.Enqueue(id);
                    if (_order.Count > 48) _notes.Remove(_order.Dequeue());
                }
                return id;
            }
            catch (JsonException) { return null; }
        }

        internal string? Resolve(string? documentKey, string id, string transcript)
        {
            lock (_notes)
                return _notes.TryGetValue(id, out var note) && note.DocumentKey == documentKey &&
                    note.Transcript == AgentSelection.Fingerprint(transcript) ? note.Layout : null;
        }

        internal static string? ReadNote(JsonElement root)
        {
            if (root.ValueKind != JsonValueKind.Object || !root.TryGetProperty("layout", out var layout) ||
                layout.ValueKind != JsonValueKind.Object) return null;
            var parts = new List<string>();
            foreach (var label in new[] { "kind", "columns", "tables", "centered", "emphasis", "rules" })
            {
                if (!layout.TryGetProperty(label, out var value) || value.ValueKind != JsonValueKind.String) continue;
                var text = value.GetString()?.Trim();
                if (string.IsNullOrWhiteSpace(text)) continue;
                var length = Math.Min(260, text!.Length);
                if (char.IsHighSurrogate(text[length - 1])) length--;
                parts.Add(label + ": " + text.Substring(0, length));
            }
            return parts.Count == 0 ? null : string.Join("\n", parts);
        }
    }
}
