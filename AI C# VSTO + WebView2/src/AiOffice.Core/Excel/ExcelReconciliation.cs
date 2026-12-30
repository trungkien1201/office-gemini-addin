using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading;
using System.Threading.Tasks;
using AiOffice.Core.Host;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelReconciliationSource
    {
        public string? WorkbookId { get; set; }
        public string? SheetName { get; set; }
        public string? Address { get; set; }
        public string? TableName { get; set; }
        public string KeyColumn { get; set; } = string.Empty;
        public string? AmountColumn { get; set; }
    }

    public interface IExcelReconciliationHost
    {
        Task<HostActionResult> ReconcileAsync(ExcelReconciliationSource left, ExcelReconciliationSource right, CancellationToken ct);
    }

    public sealed class ExcelReconciliationSide
    {
        public HashSet<string> Keys { get; } = new HashSet<string>(StringComparer.Ordinal);
        public HashSet<string> DuplicateKeys { get; } = new HashSet<string>(StringComparer.Ordinal);
        public int DuplicateRows { get; private set; }
        public int BlankKeys { get; private set; }
        public List<string> InvalidKeys { get; } = new List<string>();
        public List<string> InvalidAmounts { get; } = new List<string>();
        public decimal Sum { get; private set; }

        public void Add(string? key, string keyAddress, string? amountAddress, object? value)
        {
            if (key == null) InvalidKeys.Add(keyAddress);
            else if (key.Trim().Length == 0) BlankKeys++;
            else if (!Keys.Add(key.Trim()))
            {
                DuplicateRows++;
                DuplicateKeys.Add(key.Trim());
            }

            if (amountAddress == null) return;
            if (value is double number && number >= (double)decimal.MinValue && number <= (double)decimal.MaxValue)
                Sum += (decimal)number;
            else
                InvalidAmounts.Add(amountAddress);
        }

        public static object Compare(ExcelReconciliationSide left, ExcelReconciliationSide right, bool compareAmounts)
        {
            var onlyLeft = left.Keys.Except(right.Keys, StringComparer.Ordinal).OrderBy(key => key, StringComparer.Ordinal).ToArray();
            var onlyRight = right.Keys.Except(left.Keys, StringComparer.Ordinal).OrderBy(key => key, StringComparer.Ordinal).ToArray();
            var validAmounts = compareAmounts && left.InvalidAmounts.Count == 0 && right.InvalidAmounts.Count == 0;
            return new
            {
                matchedKeyCount = left.Keys.Count - onlyLeft.Length,
                onlyLeftCount = onlyLeft.Length,
                onlyRightCount = onlyRight.Length,
                onlyLeft = onlyLeft.Take(100).ToArray(),
                onlyRight = onlyRight.Take(100).ToArray(),
                left = Summarize(left, compareAmounts),
                right = Summarize(right, compareAmounts),
                difference = validAmounts ? (decimal?)(left.Sum - right.Sum) : null,
                verified = onlyLeft.Length == 0 && onlyRight.Length == 0 &&
                    left.BlankKeys == 0 && right.BlankKeys == 0 &&
                    left.DuplicateRows == 0 && right.DuplicateRows == 0 &&
                    left.InvalidKeys.Count == 0 && right.InvalidKeys.Count == 0 &&
                    (!compareAmounts || (validAmounts && left.Sum == right.Sum))
            };
        }

        private static object Summarize(ExcelReconciliationSide side, bool compareAmounts) => new
        {
            side.BlankKeys,
            side.DuplicateRows,
            duplicateKeys = side.DuplicateKeys.OrderBy(key => key, StringComparer.Ordinal).Take(100).ToArray(),
            invalidKeyCount = side.InvalidKeys.Count,
            invalidKeys = side.InvalidKeys.Take(100).ToArray(),
            invalidAmountCount = side.InvalidAmounts.Count,
            invalidAmounts = side.InvalidAmounts.Take(100).ToArray(),
            sum = compareAmounts && side.InvalidAmounts.Count == 0 ? (decimal?)side.Sum : null
        };
    }
}
