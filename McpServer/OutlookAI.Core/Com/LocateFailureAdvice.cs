using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Turns a <see cref="HitLocationResult.Error"/> token into a sentence a calling agent
    /// can act on.
    /// <para>
    /// Why: the index legitimately outlives the mailbox. A read-only probe (2026-07-27,
    /// v3.MD section 0.8 block (q)) found ~460 rows in one delegate store filed under a leaf
    /// path with NO corresponding Outlook folder - searching returns them, opening them
    /// cannot work, and the shipped message said "Re-run search - the item may have moved",
    /// which is the one remedy that provably does not help: the next search returns the
    /// same orphan row. The tokens are content-free by construction (S4/S6) and stay in the
    /// message for diagnostics; only the remedy changes.
    /// </para>
    /// </summary>
    public static class LocateFailureAdvice
    {
        /// <summary>Composes the message for a failed locate; never returns null or empty.</summary>
        public static string Describe(string? locateError)
        {
            string token = locateError ?? "unknown";
            return "The item could not be opened in Outlook (" + token + "). " + Remedy(token);
        }

        /// <summary>The actionable half of <see cref="Describe"/>, chosen from the failure token.</summary>
        public static string Remedy(string? locateError)
        {
            string token = locateError ?? string.Empty;

            if (Mentions(token, "StoreNotFound"))
            {
                return "Its mailbox is not open in this Outlook profile, and the search index still knows it. Only the user can open "
                    + "that mailbox in Outlook. To search one that is open, pass its storeId from list_accounts as store_id.";
            }

            if (Mentions(token, "FolderNotFound"))
            {
                return "Its folder no longer exists in Outlook, and the search index still has an entry of it. A new search gives the "
                    + "same hit again, and it can never be opened: ignore this hit.";
            }

            if (Mentions(token, "NoSubjectTimeMatch") || Mentions(token, "NoTimeOnlyMatch"))
            {
                return "It is no longer in its folder: it was moved or deleted after the index recorded it. Search again for a fresh id.";
            }

            if (Mentions(token, "FolderTooLargeForTimeOnlyProbe"))
            {
                return "It has no subject, and its folder holds too many items to find it by its time alone. Show the user the search in "
                    + "Outlook with show_search_results instead.";
            }

            if (Mentions(token, "RootFolderUnavailable"))
            {
                return "Outlook could not open the folders of that mailbox. outlook_health says how Outlook is; then try again.";
            }

            if (Mentions(token, "UrlNotParsable") || Mentions(token, "NoItemPathDisplay"))
            {
                return "The search index does not say where it is. Search again; if the same hit comes back, ignore it: it can be opened "
                    + "only by hand in Outlook.";
            }

            return "Search again for a fresh id. If the same hit keeps failing, it can be opened only by hand in Outlook.";
        }

        /// <summary>True when the hit's folder is provably gone (the orphan-index-row case).</summary>
        public static bool IsMissingLocation(string? locateError)
        {
            return locateError != null
                && (Mentions(locateError, "FolderNotFound") || Mentions(locateError, "StoreNotFound"));
        }

        private static bool Mentions(string token, string needle)
        {
            return token.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
