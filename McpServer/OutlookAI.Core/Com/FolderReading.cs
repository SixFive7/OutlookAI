using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// One reading of a folder's table, in steps of about a second each. It stands where the last step ended and the next goes on
    /// there: a table cannot be told to begin at a row, passing over the rows before it takes as long as reading them, and a mail
    /// that comes in or goes meanwhile does not shift what is left. What reads the table is handed in, so this asks Outlook nothing.
    /// </summary>
    internal sealed class FolderReading
    {
        /// <summary>
        /// When a step takes no more rows. Outlook answers one call at a time, so whoever asks for something else waits for it; and
        /// a mail server that closes gives its Outlook helper two seconds to end the call and to close its window in Outlook.
        /// </summary>
        internal const int StepMilliseconds = 1_000;

        /// <summary>Rows asked for at once, so that a step ends soon after its time.</summary>
        internal const int RowsAtOnce = 250;

        private readonly Func<bool> _ended;
        private readonly Func<int, IReadOnlyList<ComFolderRow>> _next;
        private int _read;
        private ComFolderRow? _last;

        /// <param name="ended">Whether the table has no more rows.</param>
        /// <param name="next">Its next rows, up to so many; never none while it has not ended.</param>
        internal FolderReading(Func<bool> ended, Func<int, IReadOnlyList<ComFolderRow>> next)
        {
            _ended = ended;
            _next = next;
        }

        /// <summary>Whether a step from this row on can be read here, and not only from the start of the table.</summary>
        internal bool GoesOnAt(int skipRows)
        {
            return skipRows >= _read || (_last != null && skipRows == _read - 1);
        }

        /// <summary>
        /// The rows after the first <paramref name="skipRows"/>, up to <paramref name="mostBytes"/> of them or until the step's time
        /// is over. A step whose time went to the rows to pass over has none and says that there are more. Each gets on by some rows,
        /// however long the table took to open.
        /// </summary>
        internal ComFolderRows Step(int skipRows, long mostBytes, Func<ComFolderRow, long> bytesOf, Func<long> elapsedMilliseconds)
        {
            List<ComFolderRow> rows = new List<ComFolderRow>();
            if (skipRows < _read)
            {
                rows.Add(_last!);
            }

            long bytes = rows.Sum(bytesOf);
            bool more;
            bool gotOn = false;
            while ((more = !_ended()) && bytes < mostBytes && (!gotOn || elapsedMilliseconds() < StepMilliseconds))
            {
                gotOn = true;
                bool passOver = _read < skipRows;
                IReadOnlyList<ComFolderRow> read = _next(passOver ? Math.Min(skipRows - _read, RowsAtOnce) : RowsAtOnce);
                _read += read.Count;
                _last = read[read.Count - 1];
                if (!passOver)
                {
                    rows.AddRange(read);
                    bytes += read.Sum(bytesOf);
                }
            }

            return new ComFolderRows(rows, more);
        }
    }
}
