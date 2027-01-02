// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.McpServer.Tests.T2;

namespace OutlookAI.McpServer.Tests.T3;

/// <summary>
/// The IDs of a mailbox and of its root folder, made as the product makes them (<see cref="OutlookIds"/>) from what Outlook tells
/// the test's own session. So a test that may not call list_accounts can name a mailbox, and an ID that the server gives is
/// compared with one that did not come from the server.
/// </summary>
internal static class WireIds
{
    /// <summary>The ID of a mailbox: <c>S</c> and the provider's UID from its root folder's EntryID.</summary>
    internal static string StoreId(string storeDisplayName)
    {
        StoreIdentity store = LiveOutlookTestMailer.ReadStoreIdentity(storeDisplayName);
        return OutlookIds.StoreIdOf(store.RootFolderEntryId, store.StoreId)
            ?? throw new InvalidOperationException("Outlook reports no usable ids for '" + storeDisplayName + "'.");
    }

    /// <summary>The ID of its root folder, which is the parent_id for a folder at the top.</summary>
    internal static string RootFolderId(string storeDisplayName)
    {
        return OutlookIds.FolderIdFromEntryId(LiveOutlookTestMailer.ReadStoreIdentity(storeDisplayName).RootFolderEntryId)
            ?? throw new InvalidOperationException("Outlook reports no root folder id for '" + storeDisplayName + "'.");
    }
}
