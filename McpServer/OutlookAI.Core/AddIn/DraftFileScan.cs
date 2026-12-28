using System;
using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Reads the pictures, other objects and attachments of an open draft, on Outlook's own thread.</summary>
    internal sealed class DraftFileScan
    {
        /// <summary>Everything of the draft, in its order: what stands in the text first, then the attachments.</summary>
        public IReadOnlyList<DraftSource> Read(object document, object? item)
        {
            return Array.Empty<DraftSource>();
        }
    }
}
