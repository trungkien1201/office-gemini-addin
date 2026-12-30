using System;
using System.Collections.Generic;
using System.Runtime.ExceptionServices;

namespace AiOffice.Core.Excel
{
    public sealed class ExcelWriteBlock
    {
        public int Row { get; }
        public int Column { get; }
        public int Rows { get; internal set; }
        public int Columns { get; }

        internal ExcelWriteBlock(int row, int column, int width)
        {
            Row = row;
            Column = column;
            Rows = 1;
            Columns = width;
        }

        public ExcelWriteBlock(int row, int column, int rows, int columns) : this(row, column, columns)
        {
            Rows = rows;
        }
    }

    public static class ExcelArrayWritePlan
    {
        public static List<ExcelWriteBlock> Build(bool[,] protectedCells)
        {
            var blocks = new List<ExcelWriteBlock>();
            var previous = new Dictionary<(int Column, int Width), ExcelWriteBlock>();
            for (var row = 0; row < protectedCells.GetLength(0); row++)
            {
                var current = new Dictionary<(int Column, int Width), ExcelWriteBlock>();
                var col = 0;
                while (col < protectedCells.GetLength(1))
                {
                    if (protectedCells[row, col]) { col++; continue; }
                    var start = col++;
                    while (col < protectedCells.GetLength(1) && !protectedCells[row, col]) col++;
                    var width = col - start;
                    if (previous.TryGetValue((start, width), out var block))
                        block.Rows++;
                    else
                    {
                        block = new ExcelWriteBlock(row, start, width);
                        blocks.Add(block);
                    }
                    current.Add((start, width), block);
                }
                previous = current;
            }
            return blocks;
        }

        public static bool MatchesValue(object? input, object? readBack) =>
            input is string text && text.StartsWith("'", StringComparison.Ordinal)
                ? Equals(text.Substring(1), readBack)
                : (input == null || Equals(input, string.Empty)) ? readBack == null || Equals(readBack, string.Empty)
                : Equals(input, readBack);
    }

    public interface IExcelApplicationState<TCalculation>
    {
        bool ScreenUpdating { get; set; }
        bool EnableEvents { get; set; }
        bool DisplayAlerts { get; set; }
        TCalculation Calculation { get; set; }
    }

    public static class ExcelApplicationGuard
    {
        public static void Run<TCalculation>(IExcelApplicationState<TCalculation> state,
            Action write, TCalculation manualMode, bool suspendCalculation)
        {
            var screen = state.ScreenUpdating;
            var events = state.EnableEvents;
            var alerts = state.DisplayAlerts;
            var calculation = suspendCalculation ? state.Calculation : default!;
            var attemptedCalculation = false;
            Exception? operationFailure = null;
            var restoreErrors = new List<Exception>();

            void Restore(Action restore)
            {
                try { restore(); }
                catch (Exception error) { restoreErrors.Add(error); }
            }

            try
            {
                state.ScreenUpdating = false;
                state.EnableEvents = false;
                state.DisplayAlerts = false;
                if (suspendCalculation && !EqualityComparer<TCalculation>.Default.Equals(calculation, manualMode))
                {
                    attemptedCalculation = true;
                    state.Calculation = manualMode;
                }
                write();
            }
            catch (Exception error) { operationFailure = error; }
            finally
            {
                // Restore Calculation while events remain suppressed. A bad setter must not skip other restores.
                if (attemptedCalculation) Restore(() => state.Calculation = calculation);
                Restore(() => state.DisplayAlerts = alerts);
                Restore(() => state.EnableEvents = events);
                Restore(() => state.ScreenUpdating = screen);
            }

            if (restoreErrors.Count > 0)
            {
                if (operationFailure != null) restoreErrors.Insert(0, operationFailure);
                throw new AggregateException("Không khôi phục đầy đủ trạng thái Excel sau khi ghi.", restoreErrors);
            }
            if (operationFailure != null) ExceptionDispatchInfo.Capture(operationFailure).Throw();
        }
    }
}
