// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The <see cref="StoreWriteAllowlist"/> of this machine, made from the live-test settings. Every helper that changes a mailbox
/// asks it before it calls Outlook, so a write anywhere else throws in the test's process and never reaches Outlook.
/// <para>
/// The hub is the configured test mailbox. The identity stores are the other configured accounts, the read-only ones the
/// configured shared mailboxes, and the bystanders those that the settings declare as such. A bystander stands among the
/// accounts too, and the allowlist then takes it for a bystander.
/// </para>
/// <para>
/// Contacts in the identity stores are for <see cref="LiveMachineProfile.Portable"/> alone, the profile of the two offline test
/// machines, whose mailboxes are made-up data files.
/// </para>
/// </summary>
public static class LiveStoreWriteGuard
{
    private static readonly object Gate = new();
    private static StoreWriteAllowlist? _allowlist;

    /// <summary>The active allowlist, loading the live-test settings on first use.</summary>
    public static StoreWriteAllowlist Allowlist
    {
        get
        {
            lock (Gate)
            {
                return _allowlist ??= Build(LiveTestSettings.Load());
            }
        }
    }

    /// <summary>
    /// Makes the allowlist for <paramref name="settings"/>, from nothing but them.
    /// <para>
    /// On a read-only machine (<see cref="LiveWriteAccess.RefusesEveryWrite"/>) it refuses every store, the hub too. What the
    /// settings say of each store goes into it all the same, so that the guard on the counts and the clean-up still see which
    /// one is the hub, a bystander or a shared mailbox; they just find none that may be written to.
    /// </para>
    /// </summary>
    public static StoreWriteAllowlist Build(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        if (LiveWriteAccess.RefusesEveryWrite(settings.MachineProfile))
        {
            return StoreWriteAllowlist.RefusingEveryWrite(
                LiveWriteAccess.ReadOnlyReason(settings.MachineProfile),
                settings.TestHubStoreDisplayName,
                settings.ExpectedStoreDisplayNames,
                settings.ExpectedDelegateStoreDisplayNames,
                settings.BystanderStoreDisplayNames);
        }

        // The Exchange VM's test account: the hub and nothing else. Every other store there is real mail, so it has no identity
        // stores, and one that the settings forgot to declare a bystander is refused as well. LiveTestSettings.Validate refuses
        // such settings too.
        if (settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount)
        {
            return new StoreWriteAllowlist(
                settings.TestHubStoreDisplayName,
                identityDraftStores: null,
                settings.ExpectedDelegateStoreDisplayNames,
                settings.BystanderStoreDisplayNames);
        }

        return new StoreWriteAllowlist(
            settings.TestHubStoreDisplayName,
            settings.ExpectedStoreDisplayNames,
            settings.ExpectedDelegateStoreDisplayNames,
            settings.BystanderStoreDisplayNames,
            contactsInIdentityStores: settings.MachineProfile == LiveMachineProfile.Portable);
    }

    /// <summary>Throws unless the write is permitted; returns the store name.</summary>
    public static string Assert(string? storeDisplayName, StoreWriteKind kind, string operation)
    {
        return Allowlist.Assert(storeDisplayName, kind, operation);
    }

    /// <summary>Fluent form for call sites: <c>Service.NewDraft(Writable(store, ...), ...)</c>.</summary>
    public static string Writable(string? storeDisplayName, StoreWriteKind kind, string operation)
    {
        return Assert(storeDisplayName, kind, operation);
    }
}
