using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;

namespace AiOffice.Core.Gateway
{
    internal static class AiRequestBudget
    {
        private const int HistoryLimit = 64_000;
        private const int MessageOverhead = 40;
        private const int ImageCost = 6_000;
        private const int PdfCost = 32_000;
        private const int InlineBase64Limit = 11 * 1024 * 1024;
        private const int WireLimit = 16 * 1024 * 1024;
        private const string Truncated = "\n[Ngữ cảnh đã được rút gọn theo ngân sách model. Đọc lại vùng cần thiết nếu thiếu dữ liệu.]\n";

        internal static int TextLimit(string provider, string model)
        {
            if (provider == "google") return 120_000;
            var name = model.Substring(model.LastIndexOf('/') + 1);
            if (name.StartsWith("gpt-3.5", StringComparison.OrdinalIgnoreCase)) return 10_000;
            if (name.Equals("gpt-4", StringComparison.OrdinalIgnoreCase) ||
                name.StartsWith("gpt-4-0", StringComparison.OrdinalIgnoreCase)) return 6_000;
            // Aliases through 9router can route to a smaller model than the selected model name suggests.
            return 96_000;
        }

        internal static (AiChatRequest Request, List<AiFileAttachment> Files, List<string> Omitted) Prepare(
            AiChatRequest original, List<AiFileAttachment> files, string provider, string model)
        {
            var request = new AiChatRequest
            {
                Provider = original.Provider, Model = model, ApiKey = original.ApiKey, RouterBaseUrl = original.RouterBaseUrl,
                Temperature = original.Temperature, Prompt = original.Prompt, SystemInstruction = original.SystemInstruction,
                Tools = original.Tools, CurrentGoal = original.CurrentGoal,
                Messages = original.Messages?.Select(m => new AiChatMessage
                {
                    Role = m.Role, Content = m.Role == "tool" ? RemoveUndoData(m.Content) : m.Content, FromHistory = m.FromHistory,
                    Name = m.FromHistory ? null : m.Name, ToolCalls = m.FromHistory ? null : m.ToolCalls,
                    ToolCallId = m.FromHistory ? null : m.ToolCallId,
                    GoogleParts = provider == "google" && !m.FromHistory ? m.GoogleParts : null,
                    Attachments = m.FromHistory ? null : m.Attachments?.ToList()
                }).ToList()
            };

            var keptFiles = new List<AiFileAttachment>();
            var limit = TextLimit(provider, model);
            var mediaBytes = 0L;
            var mediaCost = 0;
            var omitted = new List<string>();
            var media = new List<(AiFileAttachment File, List<AiFileAttachment> Target)>();
            var keptSource = false;
            void KeepMedia(AiFileAttachment file, List<AiFileAttachment> destination)
            {
                    if (file == null) return;
                    var bytes = file.Base64?.Length ?? 0;
                    if (bytes == 0) return;
                    var cost = string.Equals(file.MimeType, "application/pdf", StringComparison.OrdinalIgnoreCase)
                        ? Math.Max(PdfCost, bytes / 128) : ImageCost;
                    if (mediaBytes + bytes > InlineBase64Limit || mediaCost + cost > limit * 2 / 3)
                    {
                        var label = System.IO.Path.GetFileName(file.Name ?? "Ảnh hoặc tệp không tên");
                        omitted.Add(label + " (vượt ngân sách ảnh)");
                        return;
                    }
                    mediaBytes += bytes;
                    mediaCost += cost;
                    destination.Add(file);
                    keptSource |= !file.Preview;
            }

            // Prioritize the source documents, keeping page and attachment order.
            foreach (var file in files) media.Add((file, keptFiles));
            if (request.Messages != null)
                foreach (var message in request.Messages)
                {
                    if (message.Attachments == null) continue;
                    var kept = new List<AiFileAttachment>();
                    foreach (var file in message.Attachments) media.Add((file, kept));
                    message.Attachments = kept;
                }
            foreach (var entry in media.Where(entry => entry.File != null && !entry.File.Preview)) KeepMedia(entry.File, entry.Target);
            if (!keptSource && omitted.Count > 0)
                throw new AiGatewayException("Không thể gửi ảnh/tệp nguồn trong giới hạn của model: " +
                    string.Join(", ", omitted) + ". Hãy chọn model hỗ trợ ảnh hoặc gửi ảnh nhỏ hơn.", 413);
            foreach (var entry in media.Where(entry => entry.File != null && entry.File.Preview)) KeepMedia(entry.File, entry.Target);
            var currentUser = request.Messages?.FindLast(message => !message.FromHistory &&
                string.Equals(message.Role, "user", StringComparison.OrdinalIgnoreCase));
            if (request.Messages?.Count > 0 && currentUser == null && keptFiles.Count > 0)
                throw new AiGatewayException("Thiếu tin nhắn của lượt hiện tại để gắn ảnh/tệp nguồn.", 400);
            if (currentUser != null && keptFiles.Count > 0)
            {
                currentUser.Attachments ??= new List<AiFileAttachment>();
                currentUser.Attachments.InsertRange(0, keptFiles);
                keptFiles.Clear();
            }
            if (omitted.Count > 0)
            {
                var note = "Không gửi: " + string.Join(", ", omitted) + ". Chỉ dùng dữ liệu đã nhận.";
                if (request.Messages?.Count > 0)
                    request.Messages.Insert(0, new AiChatMessage { Role = "system", Content = note });
                else request.SystemInstruction = (request.SystemInstruction ?? "") + "\n" + note;
            }

            long Cost() => (long)mediaCost + Measure(request.SystemInstruction) + Measure(request.Prompt) +
                (request.Tools == null || request.Tools.Count == 0 ? 0 : Measure(JsonSerializer.Serialize(request.Tools))) +
                (request.Messages?.Sum(MessageCost) ?? 0L);
            var messages = request.Messages;
            if (messages != null)
            {
                // Evict complete old conversation turns, never the assistant half of a tool exchange.
                long RemoveOldestTurn()
                {
                    var first = messages.FindIndex(m => m.FromHistory);
                    if (first < 0) return 0;
                    var removedCost = MessageCost(messages[first]);
                    messages.RemoveAt(first);
                    if (first < messages.Count && messages[first].FromHistory && messages[first].Role == "assistant")
                    {
                        removedCost += MessageCost(messages[first]);
                        messages.RemoveAt(first);
                    }
                    return removedCost;
                }
                var historyCost = messages.Where(m => m.FromHistory).Sum(MessageCost);
                while (historyCost > HistoryLimit) historyCost -= RemoveOldestTurn();

                // Compact tool data before touching the user's current question. Keep role, call ID and valid JSON.
                foreach (var tool in messages.Where(m => m.Role == "tool" && Measure(m.Content) > 1_000))
                {
                    if (Cost() <= limit) break;
                    var compact = CompactTool(tool.Content);
                    if (Measure(compact) < Measure(tool.Content)) tool.Content = compact;
                }
                foreach (var tool in messages.Where(m => m.Role == "tool" && Measure(m.Content) > 500))
                {
                    if (Cost() <= limit) break;
                    tool.Content = CompactTool(tool.Content, includeSample: false);
                }
                var cost = Cost();
                while (cost > limit)
                {
                    var removedCost = RemoveOldestTurn();
                    if (removedCost == 0) break;
                    cost -= removedCost;
                }
                foreach (var user in messages.Where(m => m.Role == "user" && !m.FromHistory && Measure(m.Content) > 1_200))
                {
                    var excess = Cost() - limit;
                    if (excess <= 0) break;
                    user.Content = Shorten(user.Content, original.CurrentGoal, excess);
                }
            }
            else if (Cost() > limit)
                request.Prompt = Shorten(request.Prompt, original.CurrentGoal, Cost() - limit);

            if (Cost() > limit)
                throw new AiGatewayException($"Yêu cầu vượt ngân sách đầu vào của {model}. Hãy rút ngắn nội dung hoặc gửi ít tệp hơn.", 413);
            return (request, keptFiles, omitted);
        }

        private static long MessageCost(AiChatMessage message) => MessageOverhead + Measure(message.Content) +
            Measure(message.Name) + Measure(message.ToolCallId) +
            (message.GoogleParts is JsonElement parts ? Measure(parts.GetRawText()) :
                message.ToolCalls?.Count > 0 ? Measure(JsonSerializer.Serialize(message.ToolCalls)) : 0);

        private static int Measure(string? text) => text == null ? 0 : Encoding.UTF8.GetByteCount(text);

        private static string? Shorten(string? original, string? goal, long excess)
        {
            if (string.IsNullOrEmpty(original) || original == goal || Measure(original) <= 1_200) return original;
            var target = Math.Max(1_000, Measure(original) - excess - 256);
            var suffix = !string.IsNullOrWhiteSpace(goal) && original!.Contains(goal!)
                ? "\nYêu cầu hiện tại: " + goal : "";
            var available = Math.Max(0, target - Measure(Truncated) - Measure(suffix));
            var edge = (int)Math.Min(original!.Length / 2, available / 8); // Four bytes per UTF-16 code unit is conservative.
            if (edge > 0 && (char.IsHighSurrogate(original[edge - 1]) || char.IsLowSurrogate(original[original.Length - edge]))) edge--;
            return original.Substring(0, edge) + Truncated + original.Substring(original.Length - edge) + suffix;
        }

        private static string CompactTool(string? text, bool includeSample = true)
        {
            try
            {
                if (JsonNode.Parse(text ?? "{}") is JsonObject original)
                {
                    var summary = new JsonObject { ["ContextTruncated"] = true, ["Instruction"] = "Đọc lại vùng nhỏ hơn khi cần dữ liệu đầy đủ." };
                    foreach (var name in new[] { "Success", "Host", "Action", "ErrorType", "PartialWrite", "Cancelled" })
                        if (original.TryGetPropertyValue(name, out var value) && value is JsonValue) summary[name] = value.DeepClone();
                    if (includeSample && (original["Details"] ?? original["details"]) is JsonObject detail)
                    {
                        var sample = new JsonObject();
                        foreach (var name in new[] { "sheetName", "address", "sourceAddress", "returnedRows", "returnedColumns", "hasMore", "hasFormulas", "selection" })
                            if (detail.TryGetPropertyValue(name, out var value) && value != null && Measure(value.ToJsonString()) <= 500)
                                sample[name] = value.DeepClone();
                        foreach (var name in new[] { "values", "formulas", "formulasR1C1" })
                            if (detail[name] is JsonArray rows)
                            {
                                var preview = new JsonArray();
                                foreach (var item in rows.Take(3))
                                {
                                    if (!(item is JsonArray columns)) break;
                                    var row = new JsonArray();
                                    foreach (var cell in columns.Take(6))
                                        row.Add(cell != null && Measure(cell.ToJsonString()) > 180 ? (JsonNode?)"[ô quá dài]" : cell?.DeepClone());
                                    preview.Add(row);
                                }
                                sample[name] = preview;
                            }
                        summary["Sample"] = sample;
                    }
                    return summary.ToJsonString();
                }
            }
            catch (JsonException) { }
            return "{\"ContextTruncated\":true,\"Instruction\":\"Đọc lại vùng nhỏ hơn khi cần dữ liệu đầy đủ.\"}";
        }

        internal static string? RemoveUndoData(string? content)
        {
            if (string.IsNullOrWhiteSpace(content)) return content;
            try
            {
                var json = JsonNode.Parse(content!);
                return RemovePrivateProperties(json) ? json!.ToJsonString() : content;
            }
            catch (JsonException) { return content; }
        }

        private static bool RemovePrivateProperties(JsonNode? node)
        {
            var changed = false;
            if (node is JsonObject obj)
                foreach (var entry in obj.ToList())
                {
                    switch (entry.Key.ToLowerInvariant())
                    {
                        case "snapshot": case "undosnapshot": case "backupsnapshot": case "undoid": case "wordundoid":
                        case "backupid": case "previouscode": case "recoveryfile": case "recoveryhash": case "undotoken":
                        case "guardedexcelundo": case "guardeddateundo": case "attachmentfillundo":
                        case "oldvalues": case "oldformulas": case "oldnumberformats":
                            changed |= obj.Remove(entry.Key);
                            break;
                        default: changed |= RemovePrivateProperties(entry.Value); break;
                    }
                }
            else if (node is JsonArray array)
                foreach (var item in array) changed |= RemovePrivateProperties(item);
            return changed;
        }

        internal static string SerializePayload(object payload)
        {
            var json = JsonSerializer.Serialize(payload);
            if (Measure(json) > WireLimit)
                throw new AiGatewayException("Gói dữ liệu gửi tới AI vượt giới hạn. Hãy gửi ít ảnh hoặc tệp hơn.", 413);
            return json;
        }
    }
}
