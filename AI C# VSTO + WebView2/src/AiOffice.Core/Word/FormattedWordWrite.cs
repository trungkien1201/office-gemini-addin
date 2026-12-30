using System;
using System.Collections.Generic;
using System.Text.Json;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Agent;
using AiOffice.Core.Host;

namespace AiOffice.Core.Word
{
    public interface IFormattedWordHost
    {
        Task<HostActionResult> InsertFormattedWordAsync(byte[] bytes, string placement, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct);
    }

    internal static class FormattedWordWrite
    {
        internal const string ToolName = "insert_formatted_word";
        private static readonly JsonSerializerOptions BlockOptions = new JsonSerializerOptions
            { PropertyNameCaseInsensitive = true };

        internal static Task<HostActionResult> ExecuteAsync(IFormattedWordHost host, JsonElement args,
            string? expectedDocumentKey, Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            if (args.ValueKind != JsonValueKind.Object ||
                !args.TryGetProperty("blocks", out var blocks) || blocks.ValueKind != JsonValueKind.Array ||
                blocks.GetArrayLength() < 1 || blocks.GetArrayLength() > 300)
                return Task.FromResult(Invalid("Cần từ 1 đến 300 block có cấu trúc để dựng tài liệu Word."));

            string? Read(string name) => args.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.String
                ? value.GetString() : null;
            var placement = Read("placement") ?? "cursor";
            if (placement != "cursor" && placement != "end" && placement != "replaceDocument")
                return Task.FromResult(Invalid("Vị trí chèn không hợp lệ."));
            var administrative = Read("profile") == "administrative";

            if (!WordWriteContent.IsCleanPayload(args)) return Task.FromResult(WordWriteContent.Reject(ToolName));
            try
            {
                var document = JsonSerializer.Deserialize<List<SemanticDocxBlock>>(blocks.GetRawText(), BlockOptions)!;
                var bytes = WordDocxRenderer.RenderDocxBytes(document, new DocxRenderOptions
                    { FontSizePt = administrative ? 13 : 11, FontName = WordDocxRenderer.DefaultFont },
                    includePageSetup: placement == "replaceDocument", strictBlocks: true);
                return host.InsertFormattedWordAsync(bytes, placement, expectedDocumentKey, confirm, ct);
            }
            catch (Exception ex) when (ex is JsonException || ex is ArgumentException || ex is InvalidOperationException)
            {
                return Task.FromResult(Invalid(ex.Message));
            }
        }

        private static HostActionResult Invalid(string message)
        {
            var result = WordWriteContent.Reject(ToolName);
            result.Error = message;
            return result;
        }
    }
}
