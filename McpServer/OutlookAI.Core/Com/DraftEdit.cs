// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Keeping what was written in a draft's hidden Word editor, and seeing that it was kept.
    /// <para>
    /// The editor belongs to an inspector that is never activated, and Outlook does not notice an edit made there: the mail
    /// counts as unchanged, so <c>Close(olSave)</c> has nothing to save (Q149 cell B2, 0 of 40). A property of the inspector's
    /// own item, changed and put back, makes the mail count as changed; <c>Close(olSave)</c> then saves it, the editor's text
    /// with it (<c>T2/LiveDraftOnTheWireTests</c>, 2026-12-28). Word's own <c>Document.Saved = false</c> does not do that, with
    /// <c>CurrentItem.Save()</c> or without (0 of 4).
    /// </para>
    /// </summary>
    internal static class DraftEdit
    {
        private const int NormalImportance = 1;

        private const int HighImportance = 2;

        /// <summary>
        /// Makes the inspector's own item count as changed, leaving it as it was: its importance set to another value and
        /// back. Null when that was done, else why not - and then nothing may be saved. A COM failure is the caller's, which
        /// closes the inspector discarding, so a half-done change never reaches the draft.
        /// </summary>
        internal static string? MarkChanged(object inspector)
        {
            object? item = null;
            try
            {
                item = ((dynamic)inspector).CurrentItem;
                return item == null ? "NoCurrentItem" : MarkMailChanged(item);
            }
            finally
            {
                OutlookComSession.Release(item);
            }
        }

        /// <summary>The same for a window's own mail, which the caller holds.</summary>
        internal static string? MarkMailChanged(object item)
        {
            dynamic mail = item;
            int importance = (int)mail.Importance;
            mail.Importance = importance == NormalImportance ? HighImportance : NormalImportance;
            mail.Importance = importance;

            // The mail may be one the person has open: it is never saved with an importance nobody chose.
            return (int)mail.Importance == importance ? null : "ImportanceNotRestored";
        }

        /// <summary>
        /// Saves the inspector's own item, which is the one Word's editor writes in: a save of the same draft opened beside it
        /// would write the old text. Null when that was done, else why not; a COM failure is the caller's.
        /// </summary>
        internal static string? Save(object inspector)
        {
            object? item = null;
            try
            {
                item = ((dynamic)inspector).CurrentItem;
                if (item == null)
                {
                    return "NoCurrentItem";
                }

                ((dynamic)item).Save();
                return null;
            }
            finally
            {
                OutlookComSession.Release(item);
            }
        }

        /// <summary>
        /// Whether the edit reached the saved draft: false when Word's text changed and the saved draft's did not. Each text is
        /// compared with the same reader's earlier one, never Word's with Outlook's, which write the same mail differently.
        /// An edit that changed no text - the same words again, or a picture alone - cannot be told this way and counts as kept.
        /// Pure.
        /// </summary>
        internal static bool WasKept(string? wordBefore, string? wordAfter, string? storedBefore, string? storedAfter)
        {
            return Visible(wordBefore) == Visible(wordAfter) || Visible(storedBefore) != Visible(storedAfter);
        }

        /// <summary>The characters a person reads: no white space, no marks of Word's, and not the stand-ins Word gives for a picture.</summary>
        private static string Visible(string? text)
        {
            StringBuilder kept = new StringBuilder();
            foreach (char c in text ?? string.Empty)
            {
                if (!char.IsWhiteSpace(c) && !char.IsControl(c) && c != '/' && c != '\uFFFC')
                {
                    kept.Append(c);
                }
            }

            return kept.ToString();
        }
    }
}
