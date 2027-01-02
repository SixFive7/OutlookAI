// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Linq;

using OutlookAI.Core.SearchCheck;

namespace OutlookAI.Core.Services.SearchFixes
{
    /// <summary>
    /// What the repairs say in the same way. The words of what is wrong are a refused search's own
    /// (<see cref="SearchRefusalTexts"/>).
    /// </summary>
    internal static class SearchFixTexts
    {
        /// <summary>The refusal's reason when there is nothing to repair.</summary>
        internal const string NothingToRepair = "nothingToRepair";

        /// <summary>
        /// Why a repair is not done over these mailboxes as they are now, and what fits instead: nothing is wrong, something else
        /// is, or it only needs time. <paramref name="lookedAt"/> names what was looked at, for the case that nothing is wrong there.
        /// </summary>
        internal static SearchFixRefusedException DoesNotFit(SearchStanding standing, string lookedAt)
        {
            if (standing.Judgement.Failure == null && standing.Mailboxes.Count > 0 && standing.Mailboxes.All(m => m.CanAnswer))
            {
                return new SearchFixRefusedException(
                    NothingToRepair,
                    "Nothing was changed, because nothing is wrong there now: the index holds every mail of " + lookedAt + ". Search again.");
            }

            SearchRefusal refusal = SearchRefusalTexts.Of(standing).Refusal;
            SearchFixOffer? instead = refusal.Repair ?? refusal.LeaveOut;
            return new SearchFixRefusedException(
                refusal.Reason,
                SearchRefusalTexts.Join(
                    "Nothing was changed, because this repair does not help with what is wrong now: " + refusal.What,
                    refusal.ByHand,
                    refusal.TimeHelps ? "Search again later: a refusal names the repair, if one is needed." : null,
                    instead != null ? AskFirst : refusal.TimeHelps ? null : "Search again: the refusal says what the user can do."),
                instead)
            {
                Waits = refusal.Waits,
            };
        }

        /// <summary>What goes with a <see cref="SearchFixRefusedException.Instead"/>.</summary>
        internal const string AskFirst =
            "What can be done instead stands in 'instead', with its arguments ready made. Ask the user before you start it.";

        /// <summary>Leaving the mailbox out, offered after another repair was refused or could not be done; null when its ID is not known.</summary>
        internal static SearchFixOffer? LeavingOutInstead(string? storeId)
        {
            return storeId == null ? null : new SearchFixOffer(SearchFixNames.LeaveMailboxOut, storeId, otherFixRefused: true);
        }
    }
}
