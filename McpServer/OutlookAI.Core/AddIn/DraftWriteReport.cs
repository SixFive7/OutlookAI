// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a write into a draft did with the objects the draft held.</summary>
    public sealed class DraftWriteReport
    {
        /// <summary>A draft that held none, or a write that changed nothing.</summary>
        public static readonly DraftWriteReport Nothing = new DraftWriteReport(
            Array.Empty<string>(), Array.Empty<string>(), 0, Array.Empty<int>(), Array.Empty<string>(), partlyChanged: false);

        /// <summary>An answer that leaves the draft's text as it is.</summary>
        public static readonly DraftWriteReport TextStays = new DraftWriteReport(
            Array.Empty<string>(), Array.Empty<string>(), 0, Array.Empty<int>(), Array.Empty<string>(), partlyChanged: false)
        {
            Unchanged = true,
        };

        /// <summary>The report of a write that failed.</summary>
        internal static DraftWriteReport Failed(bool partlyChanged) => partlyChanged
            ? new DraftWriteReport(
                Array.Empty<string>(), Array.Empty<string>(), 0, Array.Empty<int>(), Array.Empty<string>(), partlyChanged: true)
            : Nothing;

        /// <summary>
        /// What the pane says about a write that failed with <paramref name="error"/>: why, and how the draft stands now.
        /// </summary>
        public string Explain(string error) =>
            "Could not update the draft: " + (FailedCall.IsMatch(error) ? "Outlook refused a step (" + error + ")" : error.TrimEnd('.'))
            + (PartlyChanged ? ". It may be partly changed: check it before you send it." : ". It is as it was.");

        /// <summary>What <see cref="ComObjects.DescribeFailure"/> writes.</summary>
        private static readonly Regex FailedCall =
            new Regex(@"^\w+Exception( 0x[0-9A-F]{8})?$", RegexOptions.CultureInvariant, TimeSpan.FromSeconds(5));

        /// <summary>Creates a report: public because it crosses from the server's Outlook process to its own.</summary>
        public DraftWriteReport(
            IReadOnlyList<string> kept, IReadOnlyList<string> removed, int shapesRemoved, IReadOnlyList<int> outOfOrder,
            IReadOnlyList<string> unknownTokens, bool partlyChanged)
        {
            Kept = kept;
            Removed = removed;
            ShapesRemoved = shapesRemoved;
            OutOfOrder = outOfOrder;
            UnknownTokens = unknownTokens;
            PartlyChanged = partlyChanged;
        }

        /// <summary>
        /// The tokens (<see cref="ObjectTokens"/>) of what the write left in the draft, a table's with its text, numbered as
        /// the draft now stands. What came in with the new text is not among them.
        /// </summary>
        public IReadOnlyList<string> Kept { get; }

        /// <summary>The tokens of what the write took out because it was asked to, numbered as the draft stood before.</summary>
        public IReadOnlyList<string> Removed { get; }

        /// <summary>How many pictures and other inline shapes went with <see cref="Removed"/>, those in a table included.</summary>
        public int ShapesRemoved { get; }

        /// <summary>The numbers of the objects the text wanted elsewhere, and that stayed where they were.</summary>
        public IReadOnlyList<int> OutOfOrder { get; }

        /// <summary>The tokens that named no object of the draft, and were left out of the text.</summary>
        public IReadOnlyList<string> UnknownTokens { get; }

        /// <summary>
        /// The write failed, and what it had changed by then could not all be taken back. False after a write that failed
        /// and left the draft as it was.
        /// </summary>
        public bool PartlyChanged { get; }

        /// <summary>
        /// The text of the tables among <see cref="Kept"/>, which stands in the draft beside the new one, for whoever holds the
        /// stored draft against what was asked. Null when it is not known: a table or drawing with more in it than Word gives
        /// as text.
        /// </summary>
        internal string? KeptText { get; set; } = string.Empty;

        /// <summary>The new text and its format were what the draft held already, so nothing was written.</summary>
        internal bool Unchanged { get; set; }
    }
}
