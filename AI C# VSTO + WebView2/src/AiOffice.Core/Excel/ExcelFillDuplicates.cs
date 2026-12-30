using System;
using System.Collections.Generic;
using System.Linq;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelFillDuplicateNotice
    {
        public string Message { get; set; } = "";
        [System.Text.Json.Serialization.JsonIgnore]
        public string Fingerprint { get; set; } = "";
    }

    public static class ExcelFillDuplicates
    {
        public static List<(int Proposed, int Existing, int? KeyColumn)> Find(
            IReadOnlyList<(int Row, IReadOnlyDictionary<int, string> Cells)> proposed,
            IEnumerable<(int Row, IReadOnlyDictionary<int, string> Cells)> existing,
            IEnumerable<int> identifierColumns)
        {
            var keyColumns = identifierColumns.Distinct().ToArray();
            var seen = keyColumns.ToDictionary(column => column, _ => new HashSet<string>(StringComparer.Ordinal));
            var nonUnique = new HashSet<int>();
            var matches = new List<(int Proposed, int Existing, int? KeyColumn)>();
            foreach (var row in existing)
            {
                foreach (var column in keyColumns)
                {
                    if (nonUnique.Contains(column) || !row.Cells.TryGetValue(column, out var value) || value.Length == 0)
                        continue;
                    if (!seen[column].Add(value))
                    {
                        nonUnique.Add(column);
                        seen[column].Clear();
                    }
                }
                foreach (var candidate in proposed)
                {
                    if (row.Row == candidate.Row || candidate.Cells.Count == 0) continue;
                    if (candidate.Cells.All(pair => IsSame(row.Cells, pair.Key, pair.Value)))
                        matches.Add((candidate.Row, row.Row, null));
                    else
                        foreach (var column in keyColumns)
                            if (!nonUnique.Contains(column) && candidate.Cells.TryGetValue(column, out var value) &&
                                IsSame(row.Cells, column, value)) matches.Add((candidate.Row, row.Row, column));
                }
            }
            matches.RemoveAll(match => match.KeyColumn.HasValue && nonUnique.Contains(match.KeyColumn.Value));
            for (var i = 0; i < proposed.Count; i++)
                for (var j = 0; j < i; j++)
                {
                    var left = proposed[i];
                    var right = proposed[j];
                    if (left.Cells.Count == right.Cells.Count && left.Cells.Count > 0 &&
                        left.Cells.All(field => IsSame(right.Cells, field.Key, field.Value)))
                        matches.Add((left.Row, right.Row, null));
                    else
                        foreach (var column in keyColumns)
                            if (!nonUnique.Contains(column) && left.Cells.TryGetValue(column, out var value) &&
                                IsSame(right.Cells, column, value)) matches.Add((left.Row, right.Row, column));
                }
            return matches;
        }

        private static bool IsSame(IReadOnlyDictionary<int, string> values, int column, string expected) =>
            expected.Length != 0 && values.TryGetValue(column, out var value) && value == expected;
    }
}
