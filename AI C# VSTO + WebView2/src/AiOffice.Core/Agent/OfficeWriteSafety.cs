using System;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Host;

namespace AiOffice.Core.Agent
{
    public enum WordWriteOperation { ReplaceSelection, EditParagraphs, ReplaceDocument, RebuildDocument }

    public sealed class WordScopedWrite
    {
        public WordWriteOperation Operation { get; set; }
        public string Text { get; set; } = string.Empty;
        public byte[]? DocumentBytes { get; set; }
        public WordParagraphEditRequest? Paragraphs { get; set; }
    }

    public interface IScopedWordWriteHost
    {
        Task<HostActionResult> ExecuteScopedWordWriteAsync(WordScopedWrite request, string? expectedDocumentKey,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct);
        Task<HostActionResult> RestoreWordWriteAsync(string? id, CancellationToken ct);
    }

    public interface IScopedExcelWriteHost
    {
        Task<HostActionResult> ExecuteDestructiveExcelWriteAsync(ExcelStructureRequest request,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct);
    }

    public sealed class OfficeWriteTarget
    {
        public string DocumentKey { get; set; } = string.Empty;
        public string PartKey { get; set; } = string.Empty;
        public string Address { get; set; } = string.Empty;
        public string Fingerprint { get; set; } = string.Empty;
        public string Description { get; set; } = string.Empty;
        public bool Destructive { get; set; }
        public bool ConfirmLocal { get; set; }
    }

    public static class OfficeWriteSafety
    {
        public static bool CoversWordBody(bool isMainStory, int start, int end, int bodyStart, int bodyEnd) =>
            isMainStory && end > start && start <= bodyStart && end >= bodyEnd - 1;

        public static bool CoversWordParagraphs(int first, int last, int paragraphCount) =>
            first == 1 && last == paragraphCount && paragraphCount > 0;

        public static bool IsDestructiveExcelAction(string? action) =>
            action?.Trim().ToLowerInvariant() is "deletesheet" or "deleterows" or "deletecolumns" or "removeduplicates";

        public static string? CheckUndoTarget(OfficeWriteTarget expected, OfficeWriteTarget actual)
        {
            if (expected.DocumentKey.Length == 0 || expected.DocumentKey != actual.DocumentKey)
                return "Tài liệu đang mở khác tài liệu đã ghi. Hãy mở lại đúng tài liệu.";
            if (expected.PartKey != actual.PartKey || expected.Address != actual.Address)
                return "Sheet hoặc vùng đích đã thay đổi. Không thể hoàn tác an toàn.";
            if (expected.Fingerprint.Length == 0 || expected.Fingerprint != actual.Fingerprint)
                return "Nội dung đã thay đổi sau khi AI ghi. Các chỉnh sửa hiện tại được giữ nguyên.";
            return null;
        }

        public static async Task<HostActionResult> ExecuteAsync(string host, string action, string? expectedDocumentKey,
            Func<Task<OfficeWriteTarget>> inspect, Func<OfficeWriteTarget, Task<HostActionResult>> apply,
            Func<AgentConfirmationRequest, Task<bool>>? confirm, CancellationToken ct)
        {
            var target = await inspect().ConfigureAwait(false);
            if (target.DocumentKey.Length == 0 ||
                (!string.IsNullOrEmpty(expectedDocumentKey) && target.DocumentKey != expectedDocumentKey))
                return OfficeAgentTools.AgentTargetBlocked(host, "Tài liệu đích đã thay đổi. Hãy gửi lại yêu cầu.");

            if (target.Destructive || (target.ConfirmLocal && confirm != null))
            {
                if (confirm == null)
                    return new HostActionResult { Host = host, Action = action, RequiresConfirmation = true,
                        Error = "Cần xác nhận trực tiếp trước khi thực hiện thao tác phá hủy." };
                if (!await confirm(new AgentConfirmationRequest
                {
                    Host = host, ActionType = action, IsDocumentEdit = true, RequiresExplicitConfirmation = target.Destructive,
                    Title = target.Destructive ? "Xác nhận thay đổi diện rộng" : "Xác nhận chỉnh sửa",
                    PreviewText = target.Description,
                    Warning = "Thao tác sẽ ghi đè hoặc xóa dữ liệu trong phạm vi hiển thị. Bạn có đồng ý không?"
                }).ConfigureAwait(false))
                    return new HostActionResult { Host = host, Action = action, Cancelled = true,
                        Message = "Đã hủy thao tác. Chưa ghi dữ liệu." };
            }

            ct.ThrowIfCancellationRequested();
            // The host rechecks this target and applies the write within the same STA call.
            return await apply(target).ConfigureAwait(false);
        }

        public static void ApplyTableWithRollback(Action write, Action createTable, Action restore)
        {
            try
            {
                write();
                createTable();
            }
            catch (Exception writeError)
            {
                try { restore(); }
                catch (Exception restoreError) { throw new AggregateException(writeError, restoreError); }
                throw;
            }
        }
    }
}
