// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>How long a step through a folder's table takes, and how much it asks for at once.</summary>
    internal static class FolderReading
    {
        /// <summary>
        /// When a step takes no more rows. Outlook answers one call at a time, so whoever asks for something else waits for it; and
        /// a mail server that closes gives its Outlook helper two seconds to end the call and to close its window in Outlook.
        /// </summary>
        internal const int StepMilliseconds = 1_000;

        /// <summary>
        /// Values asked for at once, rows times columns, so that a step ends soon after its time: 250 rows of the six columns a look
        /// at a mail folder asks for, and fewer of a table with more columns.
        /// </summary>
        internal const int ValuesAtOnce = 1_500;
    }

    /// <summary>
    /// One reading of a folder's table, in steps of about a second each. It stands where the last step ended and the next goes on
    /// there: a table cannot be told to begin at a row, passing over the rows before it takes as long as reading them, and an item
    /// that comes in or goes meanwhile does not shift what is left. Each step gives new rows or the end, so a reading ends after as
    /// many steps as the table has rows, whatever else is read in between. What reads the table is handed in, so this asks Outlook
    /// nothing.
    /// </summary>
    internal sealed class FolderReading<T>
    {
        private readonly Func<bool> _ended;
        private readonly Func<int, (int Read, List<T> Rows)> _next;
        private readonly int _rowsAtOnce;
        private int _read;

        /// <summary>The row the last step ended with; empty when the reader left that one out.</summary>
        private List<T> _last = new List<T>();

        /// <param name="ended">Whether the table has no more rows.</param>
        /// <param name="next">
        /// Its next rows, up to so many: how many it read, never none while it has not ended, and those of them that are wanted.
        /// </param>
        /// <param name="rowsAtOnce">How many rows to ask for at once.</param>
        internal FolderReading(Func<bool> ended, Func<int, (int Read, List<T> Rows)> next, int rowsAtOnce)
        {
            _ended = ended;
            _next = next;
            _rowsAtOnce = Math.Max(1, rowsAtOnce);
        }

        /// <summary>Whether this is where the last step ended, so that a step from this row on passes over nothing.</summary>
        internal bool GoesOnAt(int skipRows)
        {
            return skipRows == _read || (_last.Count > 0 && skipRows == _read - 1);
        }

        /// <summary>
        /// The rows after the first <paramref name="skipRows"/>, up to <paramref name="mostBytes"/> of them or until the step's time
        /// is over, and how many the next step passes over: null when the table has ended. The time ends no step before its first new
        /// rows, however long the table took to open and however many rows a new table has to pass over.
        /// </summary>
        internal (List<T> Rows, int? NextSkipRows) Step(int skipRows, long mostBytes, Func<T, long> bytesOf, Func<long> elapsedMilliseconds)
        {
            List<T> rows = new List<T>();
            if (skipRows < _read)
            {
                rows.AddRange(_last);
            }

            long bytes = rows.Sum(bytesOf);
            bool more;
            bool gotOn = false;
            while ((more = !_ended()) && bytes < mostBytes && (!gotOn || elapsedMilliseconds() < FolderReading.StepMilliseconds))
            {
                bool passOver = _read < skipRows;
                gotOn |= !passOver;
                (int read, List<T> wanted) = _next(passOver ? Math.Min(skipRows - _read, _rowsAtOnce) : _rowsAtOnce);
                _read += read;
                _last = wanted.Count == read ? wanted.GetRange(read - 1, 1) : new List<T>();
                if (!passOver)
                {
                    rows.AddRange(wanted);
                    bytes += wanted.Sum(bytesOf);
                }
            }

            return (rows, more ? _read : (int?)null);
        }
    }
}
