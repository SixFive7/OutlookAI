// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Which <see cref="IOutlookSession"/> operations may run again after a disconnect.
    /// <para>
    /// The disconnects include <c>RPC_S_CALL_FAILED</c> (0x800706BE), which leaves open whether Outlook did it, so a second
    /// run can be a second execution. For a read that is the same answer twice. For <c>TrySendDraft</c> it is a second mail
    /// in somebody's inbox, past the confirmation that the service checked before.
    /// </para>
    /// <para>
    /// Only what leaves nothing behind may run again. What creates, changes, moves, deletes or sends something, writes a
    /// file or moves the user's Outlook window may not. It goes by the effect and never by the name.
    /// </para>
    /// <para>
    /// Together the two sets are the whole contract; T1 fails when a method is in neither. An unknown name counts as a
    /// change, so what is forgotten costs a retry and never a second send.
    /// </para>
    /// </summary>
    public static class ComSessionOperations
    {
        /// <summary>
        /// Operations that only read. <see cref="IOutlookSession.TryGetSendableDraftState"/> belongs to sending, but it
        /// only reads the draft.
        /// </summary>
        private static readonly HashSet<string> ReadOnlyNames = new HashSet<string>(StringComparer.Ordinal)
        {
            nameof(IOutlookSession.GetProfileName),
            nameof(IOutlookSession.GetAccounts),
            nameof(IOutlookSession.GetStoreDetails),
            nameof(IOutlookSession.ListFolders),
            nameof(IOutlookSession.TryDescribeFolder),
            nameof(IOutlookSession.ListFolderPaths),
            nameof(IOutlookSession.SweepFoldersNewerThan),
            nameof(IOutlookSession.TryReadItem),
            nameof(IOutlookSession.TryGetConversationItems),
            nameof(IOutlookSession.SnapshotAttachmentsById),
            nameof(IOutlookSession.TryOpenItem),
            nameof(IOutlookSession.FindMails),
            nameof(IOutlookSession.TryGetMailInfo),
            nameof(IOutlookSession.TryResolveArchiveFolder),
            nameof(IOutlookSession.TryGetSendableDraftState),
            nameof(IOutlookSession.ReadConnectionModes),
            nameof(IOutlookSession.CountStores),
            nameof(IOutlookSession.CountFolders),
            nameof(IOutlookSession.CountMailboxes),
            nameof(IOutlookSession.CountFoldersOnServer),
            nameof(IOutlookSession.ReadFolderRows),
            nameof(IOutlookSession.ReadDrafts),
            nameof(IOutlookSession.ListContactFolders),
            nameof(IOutlookSession.TryDescribeContactFolder),
            nameof(IOutlookSession.ReadContactRows),
            nameof(IOutlookSession.TryReadContact),
        };

        /// <summary>
        /// Operations with an effect that outlives the call, and what a second run would do:
        /// <list type="bullet">
        /// <item><description><see cref="IOutlookSession.TrySendDraft"/>: send the mail twice.</description></item>
        /// <item><description><see cref="IOutlookSession.TryCreateNewDraft"/>,
        /// <see cref="IOutlookSession.TryCreateDerivedDraft"/>: leave a second draft; the caller learns the id of only one,
        /// so nothing cleans up the other.</description></item>
        /// <item><description><see cref="IOutlookSession.TryUpdateDraft"/>: add the attachments and the signature
        /// twice.</description></item>
        /// <item><description><see cref="IOutlookSession.TrySaveOpenDraft"/>: find the window saved and say that nothing
        /// had changed.</description></item>
        /// <item><description><see cref="IOutlookSession.TryDiscardDraft"/>,
        /// <see cref="IOutlookSession.TryMoveItemToFolder"/>, <see cref="IOutlookSession.TryMoveItemToFolderId"/>: not find
        /// the item, and report a failure over a move that happened.</description></item>
        /// <item><description><see cref="IOutlookSession.TryCreateFolder"/>: refuse the folder as already there, as if
        /// nothing was created.</description></item>
        /// <item><description><see cref="IOutlookSession.TryResolveOrCreateArchiveFolder"/>: not report the folder that the
        /// first run created. <see cref="IOutlookSession.TryResolveArchiveFolder"/> creates nothing and may run
        /// again.</description></item>
        /// <item><description><see cref="IOutlookSession.TrySaveAttachment"/>,
        /// <see cref="IOutlookSession.TryCopyContact"/>: write files twice.</description></item>
        /// <item><description><see cref="IOutlookSession.TryDisplayItem"/>, <see cref="IOutlookSession.TryGotoFolder"/>,
        /// <see cref="IOutlookSession.TryShowSearchResults"/>: move the user's window again, and showing an item can mark
        /// it read.</description></item>
        /// <item><description><see cref="IOutlookSession.TryCreateContact"/>,
        /// <see cref="IOutlookSession.TryRestoreContact"/>: leave a second contact.</description></item>
        /// <item><description><see cref="IOutlookSession.TryChangeContact"/>, <see cref="IOutlookSession.TryMoveContact"/>:
        /// be refused as changed since, over a change that happened.</description></item>
        /// </list>
        /// </summary>
        private static readonly HashSet<string> MutatingNames = new HashSet<string>(StringComparer.Ordinal)
        {
            nameof(IOutlookSession.TrySaveAttachment),
            nameof(IOutlookSession.TryDisplayItem),
            nameof(IOutlookSession.TryGotoFolder),
            nameof(IOutlookSession.TryShowSearchResults),
            nameof(IOutlookSession.TryMoveItemToFolder),
            nameof(IOutlookSession.TryMoveItemToFolderId),
            nameof(IOutlookSession.TryCreateFolder),
            nameof(IOutlookSession.TryResolveOrCreateArchiveFolder),
            nameof(IOutlookSession.TryCreateNewDraft),
            nameof(IOutlookSession.TryCreateDerivedDraft),
            nameof(IOutlookSession.TryUpdateDraft),
            nameof(IOutlookSession.TryDiscardDraft),
            nameof(IOutlookSession.TrySaveOpenDraft),
            nameof(IOutlookSession.TrySendDraft),
            nameof(IOutlookSession.TryCopyContact),
            nameof(IOutlookSession.TryCreateContact),
            nameof(IOutlookSession.TryChangeContact),
            nameof(IOutlookSession.TryMoveContact),
            nameof(IOutlookSession.TryRestoreContact),
        };

        /// <summary>For T1.</summary>
        public static IReadOnlyCollection<string> ReadOnlyOperations => ReadOnlyNames;

        /// <summary>For T1.</summary>
        public static IReadOnlyCollection<string> MutatingOperations => MutatingNames;

        /// <summary>
        /// Whether <paramref name="operationName"/> is one step of a longer reading beside the tools. Once the user has
        /// closed Outlook the reading ends there, and no step starts Outlook again.
        /// </summary>
        public static bool NeverStartsOutlook(string? operationName)
        {
            return operationName == nameof(IOutlookSession.ReadFolderRows);
        }

        /// <summary>
        /// Whether <paramref name="operationName"/> may run again on a new session. False for a name in neither set.
        /// </summary>
        public static bool IsRetryable(string? operationName)
        {
            return operationName != null && ReadOnlyNames.Contains(operationName);
        }

        /// <summary>
        /// Whether <paramref name="operationName"/> makes a draft. When Outlook goes away under one of these, the agent is
        /// told so in one sentence (<see cref="Services.MailService.DescribeOutlookWentAway"/>), whichever way the failure
        /// takes.
        /// </summary>
        public static bool MakesADraft(string? operationName)
        {
            return string.Equals(operationName, nameof(IOutlookSession.TryCreateNewDraft), StringComparison.Ordinal)
                || string.Equals(operationName, nameof(IOutlookSession.TryCreateDerivedDraft), StringComparison.Ordinal);
        }

        /// <summary>Whether <paramref name="operationName"/> is in one of the two sets. For T1.</summary>
        public static bool IsClassified(string? operationName)
        {
            return operationName != null
                && (ReadOnlyNames.Contains(operationName) || MutatingNames.Contains(operationName));
        }
    }
}
