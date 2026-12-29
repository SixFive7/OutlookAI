using System;
using System.Globalization;
using System.Linq;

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
        /// <summary>The most ids of mails that a message names.</summary>
        private const int MostNamed = 5;

        /// <summary>Composes the message for a failed locate; never returns null or empty.</summary>
        public static string Describe(string? locateError)
        {
            string token = locateError ?? "unknown";
            return token.StartsWith(HitLocator.NotCertain + ":", StringComparison.Ordinal)
                ? NotCertain(token.Substring(HitLocator.NotCertain.Length + 1).Split(','))
                : "The item could not be opened in Outlook (" + token + "). " + Remedy(token);
        }

        /// <summary>What a hit is refused with when there are mails that can be the one it stands for, and none that certainly is.</summary>
        private static string NotCertain(string[] entryIds)
        {
            string more = entryIds.Length > MostNamed
                ? " and " + (entryIds.Length - MostNamed).ToString(CultureInfo.InvariantCulture) + " more"
                : string.Empty;
            return "Nothing was done, because it is not certain which mail this hit stands for. "
                + (entryIds.Length == 1
                    ? "The mail in its folder with its subject and its time has another size or another sender than the search index has. "
                        + "Read it by its id, and pass that id if it is the one you mean: "
                    : "More than one mail in its folder has its subject and its time. Read them by their ids, and pass the id of the one you mean: ")
                + string.Join(", ", entryIds.Take(MostNamed)) + more + ".";
        }

        /// <summary>The actionable half of <see cref="Describe"/>, chosen from the failure token.</summary>
        public static string Remedy(string? locateError)
        {
            string token = locateError ?? string.Empty;

            if (Mentions(token, "StoreNotFound"))
            {
                return "The mailbox that held it is not open in this Outlook profile, so the search index is serving "
                    + "rows for a store Outlook cannot reach. Open or reconnect that mailbox, or search one that "
                    + "is open: pass its storeId from list_accounts as store_id.";
            }

            if (Mentions(token, HitLocator.FoldersNotAllRead))
            {
                return "Outlook did not list every folder of that mailbox, so whether the mail's folder is still there is not known. "
                    + "Check outlook_health and retry.";
            }

            if (Mentions(token, "FolderNotFound"))
            {
                return "Its folder no longer exists in Outlook - this hit is a stale index row (the search index keeps "
                    + "entries for deleted or renamed folders), so re-running the same search will return it again and "
                    + "it can never be opened. Ignore this hit, or search the mailbox again without the folder bound.";
            }

            if (Mentions(token, HitLocator.NoSuchMail))
            {
                return "Its folder opened but the item is no longer in it - it was moved or deleted after the index "
                    + "recorded it. Re-run the search for fresh ids (EntryIDs change on moves).";
            }

            if (Mentions(token, HitLocator.MailNotInIndex))
            {
                return "The search index has this attachment, and no longer the mail it is in. Search for the mail itself.";
            }

            if (Mentions(token, "RootFolderUnavailable"))
            {
                return "Outlook could not open that mailbox's folder tree. Check outlook_health and retry.";
            }

            if (Mentions(token, "UrlNotParsable") || Mentions(token, "NoItemPathDisplay"))
            {
                return "The index row carries no usable location for it. Re-run the search; if the same hit comes back, "
                    + "that row is unusable - ignore it, and look for the mail in Outlook.";
            }

            return "Re-run the search for fresh ids; if the same hit keeps failing, look for the mail in Outlook.";
        }

        private static bool Mentions(string token, string needle)
        {
            return token.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}
