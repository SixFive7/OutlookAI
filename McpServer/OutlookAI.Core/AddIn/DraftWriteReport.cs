using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a write into a draft did with the objects the draft held.</summary>
    public sealed class DraftWriteReport
    {
        /// <summary>A draft that held none.</summary>
        public static readonly DraftWriteReport Nothing =
            new DraftWriteReport(Array.Empty<DraftObject>(), 0, Array.Empty<int>(), Array.Empty<string>());

        internal DraftWriteReport(
            IReadOnlyList<DraftObject> writtenAround, int tablesReplaced, IReadOnlyList<int> outOfOrder,
            IReadOnlyList<string> unknownTokens)
        {
            WrittenAround = writtenAround;
            TablesReplaced = tablesReplaced;
            OutOfOrder = outOfOrder;
            UnknownTokens = unknownTokens;
        }

        /// <summary>The objects the text was written around, at the positions they had before the write.</summary>
        public IReadOnlyList<DraftObject> WrittenAround { get; }

        /// <summary>The tables an HTML body took the place of, in a draft that holds other objects as well.</summary>
        public int TablesReplaced { get; }

        /// <summary>The numbers of the objects the text wanted elsewhere, and that stayed where they were.</summary>
        public IReadOnlyList<int> OutOfOrder { get; }

        /// <summary>The tokens that named no object of the draft, and were left out of the text.</summary>
        public IReadOnlyList<string> UnknownTokens { get; }
    }
}
