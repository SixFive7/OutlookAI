// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

/// <summary>
/// How the corpus tool finds a store's default folders - Inbox, Sent Items, Deleted Items, Outbox, Drafts, Junk
/// Email, and the Calendar, Contacts and Tasks a population's undated items live in - without ever asking
/// Outlook to make one.
/// <para>
/// <b>Why not <c>Store.GetDefaultFolder</c>.</b> On a PST attached with <c>AddStoreEx</c> (Office LTSC 2024) it
/// makes a Drafts and a Junk Email folder that are not there, and for the Inbox of a PST that has none it
/// returns the PST's nameless non-IPM root, where items sit that Outlook's folder tree never shows.
/// <see cref="SpecialFolders.Resolve"/> is the product's lookup that creates nothing, and this is the corpus
/// tool's use of it. A folder the build needs and the store lacks is made in the open: a stand-in named
/// <see cref="CorpusFolderIds.StandInName"/>, recorded in the manifest so that teardown removes it.
/// </para>
/// <para>
/// <b>How.</b> Every mail folder, and every folder of an Exchange mailbox, is
/// <see cref="SpecialFolders.Resolve"/>'s own. The Calendar, Contacts and Tasks of any other store are found
/// the way <see cref="SpecialFolders"/> finds Drafts, by the table of MS-OXOSFLD section 2.2.3: a binary entry
/// id on the Inbox, read second off the store object, and opened with <c>GetFolderFromID</c>, which cannot
/// create anything. Not designated is Absent. Not readable is Unreadable and never Absent, because a census
/// that took a failure for an absence would miss items it should count.
/// </para>
/// <para>
/// The three are read here and not in <see cref="SpecialFolders"/>, because the product has no reader of them
/// and <c>T1/ReadOnlyFolderLookupTests</c> pins its resolver to answer Unreadable for the Calendar. Pure over
/// <see cref="ISpecialFolderStore"/>, so T1 drives it with a fake store.
/// </para>
/// </summary>
public static class CorpusDefaultFolders
{
    /// <summary><c>PR_IPM_APPOINTMENT_ENTRYID</c> (PidTagIpmAppointmentEntryId, 0x36D0, PT_BINARY): the Calendar.</summary>
    public const string AppointmentEntryIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D00102";

    /// <summary><c>PR_IPM_CONTACT_ENTRYID</c> (PidTagIpmContactEntryId, 0x36D1, PT_BINARY): Contacts.</summary>
    public const string ContactEntryIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D10102";

    /// <summary><c>PR_IPM_TASK_ENTRYID</c> (PidTagIpmTaskEntryId, 0x36D4, PT_BINARY): Tasks.</summary>
    public const string TaskEntryIdSchema = "http://schemas.microsoft.com/mapi/proptag/0x36D40102";

    /// <summary>
    /// The designation property of a folder this class reads itself - the Calendar, Contacts or Tasks - or null
    /// for every other folder, which <see cref="SpecialFolders.Resolve"/> answers.
    /// </summary>
    public static string? DesignationSchema(int folderId) => folderId switch
    {
        CorpusItemKinds.CalendarFolderId => AppointmentEntryIdSchema,
        CorpusItemKinds.ContactsFolderId => ContactEntryIdSchema,
        CorpusItemKinds.TasksFolderId => TaskEntryIdSchema,
        _ => null,
    };

    /// <summary>
    /// Resolves one default folder without creating it. <paramref name="folder"/> is set only for
    /// <see cref="OutlookComSession.DefaultFolderResolution.Resolved"/>, and the caller releases it.
    /// </summary>
    public static OutlookComSession.DefaultFolderResolution Resolve(ISpecialFolderStore store, int folderId, out object? folder)
    {
        ArgumentNullException.ThrowIfNull(store);
        folder = null;
        string? schema = DesignationSchema(folderId);
        if (schema == null || SpecialFolders.IsExchangeStore(store.ExchangeStoreType))
        {
            return SpecialFolders.Resolve(store, folderId, out folder, out _);
        }

        OutlookComSession.DefaultFolderResolution primary =
            SpecialFolders.Resolve(store, SpecialFolders.OlFolderInbox, out object? inbox, out _);
        if (primary == OutlookComSession.DefaultFolderResolution.Resolved)
        {
            try
            {
                primary = SpecialFolders.OpenDesignated(store, store.ReadFolderProperty(inbox!, schema), null, out folder);
            }
            finally
            {
                store.Release(inbox);
            }

            if (primary == OutlookComSession.DefaultFolderResolution.Resolved)
            {
                return primary;
            }
        }

        // A store with no Inbox has nothing designated on one (primary stays Absent), and one whose Inbox would
        // not open is Unreadable. The store object is read second, as SpecialFolders reads Drafts: a hit there
        // resolves, anything else leaves the Inbox's answer standing.
        if (SpecialFolders.OpenDesignated(store, store.ReadStoreProperty(schema), null, out folder) == OutlookComSession.DefaultFolderResolution.Resolved)
        {
            return OutlookComSession.DefaultFolderResolution.Resolved;
        }

        return primary;
    }
}

/// <summary>
/// Whether a folder is one a person can see: a named folder somewhere under the store's root folder, the top of
/// the tree Outlook shows. Pure; the COM half collects the facts.
/// <para>
/// An item can be placed in a folder that exists, answers its table, and is shown nowhere: the nameless non-IPM
/// root of a PST, which <c>GetDefaultFolder(olFolderInbox)</c> returns for a PST that has no Inbox. Every
/// folder the build writes into has to pass this.
/// </para>
/// </summary>
public static class CorpusFolderVisibility
{
    /// <summary>Whether the folder is visible.</summary>
    /// <param name="name">The folder's name. A folder with none is not one anybody can pick out.</param>
    /// <param name="ancestorEntryIds">
    /// The EntryIDs of the folder's ancestors, nearest first, as far as <c>Folder.Parent</c> could be
    /// followed. A null entry ends the chain: the parent was not a folder, or would not say.
    /// </param>
    /// <param name="rootFolderEntryId">The EntryID of <c>Store.GetRootFolder()</c>, the top of the visible tree.</param>
    public static bool IsVisible(string? name, IReadOnlyList<string?> ancestorEntryIds, string? rootFolderEntryId)
    {
        ArgumentNullException.ThrowIfNull(ancestorEntryIds);
        if (string.IsNullOrWhiteSpace(name) || string.IsNullOrEmpty(rootFolderEntryId))
        {
            return false;
        }

        foreach (string? id in ancestorEntryIds)
        {
            if (id == null)
            {
                return false;
            }

            if (string.Equals(id, rootFolderEntryId, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }
}
