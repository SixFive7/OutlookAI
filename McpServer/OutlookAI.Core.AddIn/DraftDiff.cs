// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What changed between two texts, by their lines or their words: the pane writes only that into a draft, so everything
    /// else keeps what a person gave it, the colours and fonts the AI never sees included. Pure.
    /// </summary>
    internal static class DraftDiff
    {
        /// <summary>One stretch of the old text that another takes the place of. Either count can be 0.</summary>
        internal readonly struct Change
        {
            public Change(int old, int oldCount, int now, int nowCount)
            {
                Old = old;
                OldCount = oldCount;
                New = now;
                NewCount = nowCount;
            }

            public int Old { get; }

            public int OldCount { get; }

            public int New { get; }

            public int NewCount { get; }
        }

        /// <summary>Above this many comparisons what lies between the equal ends counts as changed as a whole.</summary>
        private const int MostComparisons = 4_000_000;

        /// <summary>Whether a change is so large that what it holds was not compared: words that stayed can be in it.</summary>
        public static bool IsNotCompared(Change change) => (long)change.OldCount * change.NewCount > MostComparisons;

        /// <summary>
        /// The changes from <paramref name="old"/> to <paramref name="now"/>, first to last. What stays the same is as much as
        /// can be, counted in lines or words, or with <paramref name="weight"/> in what each of the old ones weighs.
        /// </summary>
        public static IReadOnlyList<Change> Between(IReadOnlyList<string> old, IReadOnlyList<string> now, Func<int, int>? weight = null)
        {
            int start = 0;
            while (start < old.Count && start < now.Count && old[start] == now[start])
            {
                start++;
            }

            int oldEnd = old.Count;
            int newEnd = now.Count;
            while (oldEnd > start && newEnd > start && old[oldEnd - 1] == now[newEnd - 1])
            {
                oldEnd--;
                newEnd--;
            }

            int rows = oldEnd - start;
            int columns = newEnd - start;
            List<Change> changes = new List<Change>();
            if (rows == 0 && columns == 0)
            {
                return changes;
            }

            if (rows == 0 || columns == 0 || (long)rows * columns > MostComparisons)
            {
                changes.Add(new Change(start, rows, start, columns));
                return changes;
            }

            // The heaviest common run of the rest, counted from the end so that it can be walked from the start.
            int[,] common = new int[rows + 1, columns + 1];
            for (int i = rows - 1; i >= 0; i--)
            {
                int weighs = weight?.Invoke(start + i) ?? 1;
                for (int j = columns - 1; j >= 0; j--)
                {
                    common[i, j] = old[start + i] == now[start + j]
                        ? common[i + 1, j + 1] + weighs
                        : Math.Max(common[i + 1, j], common[i, j + 1]);
                }
            }

            int row = 0;
            int column = 0;
            while (row < rows || column < columns)
            {
                int fromRow = row;
                int fromColumn = column;
                while ((row < rows || column < columns)
                    && !(row < rows && column < columns && old[start + row] == now[start + column]))
                {
                    if (column >= columns || (row < rows && common[row + 1, column] >= common[row, column + 1]))
                    {
                        row++;
                    }
                    else
                    {
                        column++;
                    }
                }

                if (row > fromRow || column > fromColumn)
                {
                    changes.Add(new Change(start + fromRow, row - fromRow, start + fromColumn, column - fromColumn));
                }

                while (row < rows && column < columns && old[start + row] == now[start + column])
                {
                    row++;
                    column++;
                }
            }

            return changes;
        }
    }
}
