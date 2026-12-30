using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.Json;
using AiOffice.Core.Host;

namespace AiOffice.Core.Agent
{
    internal sealed class AgentContinuation
    {
        public AgentSelection Selection { get; }
        public string Goal { get; }
        public List<AgentActionRecord> History { get; }
        public Dictionary<int, string> TableFingerprints { get; } = new Dictionary<int, string>();
        public bool RequiresFiles { get; }
        public string Summary { get; }

        public AgentContinuation(AgentSelection selection, string goal, IEnumerable<AgentActionRecord> history, bool requiresFiles)
        {
            Selection = selection;
            Goal = goal;
            History = history.ToList();
            RequiresFiles = requiresFiles;
            var changedStructure = new HashSet<int>();
            foreach (var record in History)
            {
                var (table, _, _, operation) = Target(record);
                if (table < 1 || !record.Result.Success || IsRead(operation)) continue;
                if (operation != "setrow" && operation != "setcell" && operation != "formattable" && operation != "sortrows")
                    changedStructure.Add(table);
                if (!string.IsNullOrEmpty(record.Result.ContinuationFingerprint))
                    TableFingerprints[table] = record.Result.ContinuationFingerprint!;
                else
                    TableFingerprints.Remove(table);
            }
            foreach (var table in changedStructure) TableFingerprints.Remove(table);

            var statuses = History.Select(Status).ToList();
            var verified = statuses.Count(status => status == "Đã ghi và kiểm chứng");
            var partial = statuses.Count(status => status == "Áp dụng một phần");
            var unverified = statuses.Count(status => status == "Đã ghi nhưng chưa kiểm chứng");
            var failed = statuses.Count(status => status == "Lỗi");
            var skipped = statuses.Count(status => status == "Đã bỏ qua");
            Summary = $"Đã kiểm chứng {verified}, đã ghi chưa kiểm chứng {unverified}, áp dụng một phần {partial}, lỗi {failed}, bỏ qua {skipped}. " +
                "Các bước còn lại cần đối chiếu tài liệu. Các đích đã ghi hoặc còn dang dở sẽ không được ghi lại.";
        }

        public string DescribeHistory() => string.Join("\n", History.Select(record =>
        {
            var (table, row, column, operation) = Target(record);
            var details = record.Result.Error ?? record.Result.Message ?? record.Result.WriteCheck?.Summary ?? "";
            if (details.Length > 300) details = details.Substring(0, 300);
            return $"- {record.Name}/{operation} bảng={table}, dòng={row}, cột={column}: {Status(record)}. {details}";
        }));

        public static string Status(AgentActionRecord record)
        {
            var result = record.Result;
            if (result.Cancelled || result.ErrorType == "ContinuationSkipped") return "Đã bỏ qua";
            if (!result.Success) return "Lỗi";
            if (result.PartialWrite || result.WriteCheck?.Verified == false) return "Áp dụng một phần";
            if (result.WriteCheck?.Verified == true) return "Đã ghi và kiểm chứng";
            return OfficeAgentLoop.IsWriteTool(record.Name) && !IsRead(Target(record).Operation)
                ? "Đã ghi nhưng chưa kiểm chứng" : "Đã đọc";
        }

        private static bool IsRead(string operation) => operation == "read" || operation == "list" || operation == "readsmartart";

        internal static (int Table, int? Row, int? Column, string Operation) Target(AgentActionRecord record)
        {
            using var document = JsonDocument.Parse(record.ArgumentsJson);
            return Target(record.Name, document.RootElement);
        }

        internal static (int Table, int? Row, int? Column, string Operation) Target(string tool, JsonElement args)
        {
            if (tool != "edit_word_table" || args.ValueKind != JsonValueKind.Object) return (0, null, null, "");
            int? Int(string name) => args.TryGetProperty(name, out var value) && value.ValueKind == JsonValueKind.Number && value.TryGetInt32(out var number)
                ? number : (int?)null;
            var action = args.TryGetProperty("action", out var item) && item.ValueKind == JsonValueKind.String
                ? item.GetString()?.Trim().ToLowerInvariant() ?? "read" : "read";
            return (Int("tableIndex") ?? 1, Int("row"), Int("column"), action);
        }

        internal static bool SortOverlaps(IEnumerable<AgentActionRecord> history, int table, int first, int last)
        {
            foreach (var record in history)
            {
                var (previousTable, previousFirst, _, operation) = Target(record);
                if (previousTable != table || operation != "sortrows" || !previousFirst.HasValue ||
                    record.Result.ErrorType == "ContinuationSkipped" || record.Result.Cancelled) continue;
                using var doc = JsonDocument.Parse(record.ArgumentsJson);
                if (doc.RootElement.TryGetProperty("endRow", out var end) && end.ValueKind == JsonValueKind.Number &&
                    end.TryGetInt32(out var previousLast) && previousFirst.Value <= last && previousLast >= first)
                    return true;
            }
            return false;
        }

        public bool AlreadyTouched(int table, int? row, int? column, string operation, IEnumerable<AgentActionRecord> current)
        {
            return History.Concat(current).Any(record =>
            {
                if (!record.Result.Success) return false;
                var target = Target(record);
                return target.Table == table && target.Row == row &&
                    (target.Operation == "setrow" || target.Operation == "setcell" &&
                        (operation == "setrow" || target.Column == column));
            });
        }
    }
}
