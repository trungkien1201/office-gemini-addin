using System;
using System.Collections.Generic;

namespace AiOffice.Core.Teacher.Textbooks
{
    /// <summary>
    /// Enforces valid textbook indexing status transitions and prevents skipping directly to 'indexed'.
    /// </summary>
    public static class TextbookIndexStatus
    {
        public static readonly IReadOnlyList<string> ValidStatuses = new[]
        {
            "pending",
            "uploaded",
            "indexing",
            "indexed",
            "error"
        };

        private static readonly HashSet<string> ValidStatusSet = new HashSet<string>(ValidStatuses, StringComparer.OrdinalIgnoreCase);

        private static readonly Dictionary<string, HashSet<string>> ValidTransitions =
            new Dictionary<string, HashSet<string>>(StringComparer.OrdinalIgnoreCase)
            {
                ["pending"] = new HashSet<string>(new[] { "uploaded" }, StringComparer.OrdinalIgnoreCase),
                ["uploaded"] = new HashSet<string>(new[] { "indexing" }, StringComparer.OrdinalIgnoreCase),
                ["error"] = new HashSet<string>(new[] { "indexing" }, StringComparer.OrdinalIgnoreCase),
                ["indexing"] = new HashSet<string>(new[] { "indexed", "error" }, StringComparer.OrdinalIgnoreCase),
                ["indexed"] = new HashSet<string>(new[] { "indexing" }, StringComparer.OrdinalIgnoreCase)
            };

        public static bool IsValidStatus(string? status)
        {
            if (string.IsNullOrWhiteSpace(status)) return false;
            return ValidStatusSet.Contains(status!.Trim());
        }

        public static bool CanTransition(string? fromStatus, string? toStatus)
        {
            if (string.IsNullOrWhiteSpace(fromStatus) || string.IsNullOrWhiteSpace(toStatus))
            {
                return false;
            }

            var from = fromStatus!.Trim();
            var to = toStatus!.Trim();
            if (!ValidStatusSet.Contains(from) || !ValidStatusSet.Contains(to))
            {
                return false;
            }

            return ValidTransitions.TryGetValue(from, out var allowed) && allowed.Contains(to);
        }

        public static void AssertTransition(string? fromStatus, string? toStatus)
        {
            if (!CanTransition(fromStatus, toStatus))
            {
                throw new TextbookException(
                    "INVALID_STATUS_TRANSITION",
                    $"Chuyển đổi trạng thái index không hợp lệ: từ '{fromStatus}' sang '{toStatus}'.");
            }
        }
    }
}
