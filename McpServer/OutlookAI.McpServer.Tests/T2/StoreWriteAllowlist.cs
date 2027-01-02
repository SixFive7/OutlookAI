// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>What a test intends to do to a store. Used by <see cref="StoreWriteAllowlist"/>.</summary>
public enum StoreWriteKind
{
    /// <summary>Sending a mail from that store.</summary>
    Send = 0,

    /// <summary>Creating or editing a draft item in that store.</summary>
    Draft = 1,

    /// <summary>Deleting an item from that store.</summary>
    Delete = 2,

    /// <summary>Moving an item within that store.</summary>
    Move = 3,

    /// <summary>
    /// Creating or removing a folder in that store. The guard is not told the folder's name: whoever makes or removes one
    /// checks that it carries <see cref="LiveOutlookTestMailer.TestFolderNamePrefix"/>.
    /// </summary>
    Folder = 4,

    /// <summary>
    /// Creating, changing, moving or deleting a contact, a contact group or the appointment of a birthday: in the hub, and in
    /// the identity stores of a data-file guest.
    /// </summary>
    Contact = 5,
}

/// <summary>
/// Which mailbox a test may write to. Every helper that changes a mailbox asks here first, and for any other mailbox this throws
/// before anything is written. So the rule that nobody's own or shared mailbox is written to does not rest on somebody
/// remembering it.
/// <para>
/// What may be done in each:
/// <list type="bullet">
/// <item><b>The hub</b>, the test mailbox that the live-test settings name: everything.</item>
/// <item><b>Bystanders</b>, which the settings declare watched and never written to: nothing, also when they stand among the
/// identity stores. The count of <see cref="LiveStoreCountTripwire"/> means something only for a mailbox that no test
/// changes, and it takes a declaration to know which one that is.</item>
/// <item><b>Identity stores</b>, the other configured accounts: <see cref="StoreWriteKind.Draft"/> and
/// <see cref="StoreWriteKind.Delete"/>, so that a test can make one tagged draft there, which is never shown, and delete it. On the
/// two offline test machines, whose mailboxes are made-up data files, also <see cref="StoreWriteKind.Contact"/> and
/// <see cref="StoreWriteKind.Folder"/>, for contacts and a contacts folder of a test's own.</item>
/// <item><b>Everything else</b>, so shared mailboxes and every mailbox that the settings do not name: nothing.</item>
/// </list>
/// </para>
/// <para>
/// <b>On a read-only machine</b> none of that counts: an allowlist made by <see cref="RefusingEveryWrite"/> refuses everything,
/// in the hub too. <see cref="LiveStoreWriteGuard.Build"/> makes one when the machine's profile allows no write
/// (<see cref="LiveWriteAccess.RefusesEveryWrite"/>), as on the maintainer's workstation, whose mailboxes are real.
/// </para>
/// <para>
/// It knows names alone, so T1 tests it without Outlook and without the name of a real mailbox in this public repository.
/// </para>
/// </summary>
public sealed class StoreWriteAllowlist
{
    private readonly HashSet<string> _identityDraftStores;
    private readonly HashSet<string> _bystanders;
    private readonly HashSet<string> _denied;
    private readonly bool _contactsInIdentityStores;

    /// <summary>
    /// Why every write is refused, or null on a machine that may write. Set only by
    /// <see cref="RefusingEveryWrite"/>.
    /// </summary>
    private readonly string? _everyWriteRefusedBecause;

    /// <summary>Builds an allowlist around one hub store.</summary>
    /// <param name="hubStoreDisplayName">The designated test mailbox; the only store with full write rights.</param>
    /// <param name="identityDraftStores">Stores granted draft+delete for the identity tests. May be null.</param>
    /// <param name="knownReadOnlyStores">
    /// Shared mailboxes. They are named here for a clearer refusal: a store in none of the lists is refused just the same.
    /// </param>
    /// <param name="bystanderStores">
    /// Stores that are watched and never written to. One may stand in <paramref name="identityDraftStores"/> as well, because the
    /// settings list a bystander among the accounts; it is a bystander then. A store that is both read only and an identity store
    /// is refused below: that is a mistake in the settings.
    /// </param>
    /// <param name="contactsInIdentityStores">
    /// Whether the identity-draft stores take contacts and a test's own folder too: a data-file guest alone, where
    /// <see cref="LiveStoreWriteGuard.Build"/> says so.
    /// </param>
    public StoreWriteAllowlist(
        string hubStoreDisplayName,
        IEnumerable<string>? identityDraftStores = null,
        IEnumerable<string>? knownReadOnlyStores = null,
        IEnumerable<string>? bystanderStores = null,
        bool contactsInIdentityStores = false)
        : this(hubStoreDisplayName, identityDraftStores, knownReadOnlyStores, bystanderStores, everyWriteRefusedBecause: null)
    {
        _contactsInIdentityStores = contactsInIdentityStores;
    }

    private StoreWriteAllowlist(
        string hubStoreDisplayName,
        IEnumerable<string>? identityDraftStores,
        IEnumerable<string>? knownReadOnlyStores,
        IEnumerable<string>? bystanderStores,
        string? everyWriteRefusedBecause)
    {
        _everyWriteRefusedBecause = everyWriteRefusedBecause;
        if (string.IsNullOrWhiteSpace(hubStoreDisplayName))
        {
            throw new ArgumentException("A write allowlist needs a hub store.", nameof(hubStoreDisplayName));
        }

        HubStoreDisplayName = hubStoreDisplayName;
        _denied = new HashSet<string>(knownReadOnlyStores ?? [], StringComparer.OrdinalIgnoreCase);
        _bystanders = new HashSet<string>(
            (bystanderStores ?? []).Where(s => !string.IsNullOrWhiteSpace(s)), StringComparer.OrdinalIgnoreCase);
        _identityDraftStores = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string store in identityDraftStores ?? [])
        {
            if (string.IsNullOrWhiteSpace(store) || IsHub(store))
            {
                continue;
            }

            if (_denied.Contains(store))
            {
                // The settings contradict themselves here, and no allowlist is made from them.
                throw new ArgumentException(
                    "A read-only store may not appear in the identity-draft grant.", nameof(identityDraftStores));
            }

            _identityDraftStores.Add(store);
        }
    }

    /// <summary>
    /// An allowlist for a read-only machine. It takes the same lists as the public constructor, so <see cref="IsHub"/>,
    /// <see cref="IsBystander"/> and <see cref="IsKnownReadOnly"/> still answer, and lists that contradict each other are still
    /// refused. But it refuses every write to every store, the hub too, and gives <paramref name="reason"/> for it.
    /// </summary>
    /// <param name="reason">Why nothing may be written here - normally <see cref="LiveWriteAccess.ReadOnlyReason"/>.</param>
    /// <param name="hubStoreDisplayName">The designated test mailbox. Named, and refused like the rest.</param>
    /// <param name="identityDraftStores">The other primaries. Granted nothing here.</param>
    /// <param name="knownReadOnlyStores">Delegate/shared mailboxes, for the error message.</param>
    /// <param name="bystanderStores">Declared bystanders, for the error message.</param>
    public static StoreWriteAllowlist RefusingEveryWrite(
        string reason,
        string hubStoreDisplayName,
        IEnumerable<string>? identityDraftStores = null,
        IEnumerable<string>? knownReadOnlyStores = null,
        IEnumerable<string>? bystanderStores = null)
    {
        if (string.IsNullOrWhiteSpace(reason))
        {
            throw new ArgumentException(
                "A read-only allowlist must say why nothing may be written - the refusal is the only thing whoever hits it reads.",
                nameof(reason));
        }

        return new StoreWriteAllowlist(hubStoreDisplayName, identityDraftStores, knownReadOnlyStores, bystanderStores, reason);
    }

    /// <summary>True when this allowlist refuses every write to every store, the hub included.</summary>
    public bool RefusesEveryWrite => _everyWriteRefusedBecause != null;

    /// <summary>The designated test mailbox.</summary>
    public string HubStoreDisplayName { get; }

    /// <summary>Stores granted draft+delete, and on a data-file guest contacts and a test's own folder.</summary>
    public IReadOnlyCollection<string> IdentityDraftStores => _identityDraftStores;

    /// <summary>Stores declared watched-and-never-written. Denied every kind of write.</summary>
    public IReadOnlyCollection<string> Bystanders => _bystanders;

    /// <summary>True when <paramref name="storeDisplayName"/> was declared a bystander.</summary>
    public bool IsBystander(string? storeDisplayName)
    {
        return storeDisplayName != null && _bystanders.Contains(storeDisplayName);
    }

    /// <summary>
    /// True when <paramref name="storeDisplayName"/> was declared a shared mailbox, which tests only read. So whoever leaves a
    /// store alone can say why: a shared mailbox is something else than a store that nobody named.
    /// </summary>
    public bool IsKnownReadOnly(string? storeDisplayName)
    {
        return storeDisplayName != null && _denied.Contains(storeDisplayName);
    }

    /// <summary>
    /// Which of <paramref name="candidateStores"/> the identity tests may make a draft in: those that allow
    /// <see cref="StoreWriteKind.Draft"/>, without the hub, in the order given and each once. Those tests go through this list, so
    /// that the stores they write to and the stores they may write to cannot differ.
    /// </summary>
    public IReadOnlyList<string> IdentityAccountsAmong(IEnumerable<string>? candidateStores)
    {
        List<string> accounts = new();
        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        foreach (string store in candidateStores ?? [])
        {
            if (!IsHub(store) && IsAllowed(store, StoreWriteKind.Draft) && seen.Add(store))
            {
                accounts.Add(store);
            }
        }

        return accounts;
    }

    /// <summary>True when <paramref name="storeDisplayName"/> is the hub.</summary>
    public bool IsHub(string? storeDisplayName)
    {
        return storeDisplayName != null
            && string.Equals(storeDisplayName, HubStoreDisplayName, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>True when <paramref name="kind"/> is permitted against <paramref name="storeDisplayName"/>.</summary>
    public bool IsAllowed(string? storeDisplayName, StoreWriteKind kind)
    {
        if (string.IsNullOrWhiteSpace(storeDisplayName))
        {
            return false;
        }

        // Before the check for the hub: on the maintainer's workstation the hub is a real mailbox too.
        if (RefusesEveryWrite)
        {
            return false;
        }

        if (IsHub(storeDisplayName))
        {
            // Also when it is declared a bystander. TripwireWatchSoundness then refuses the run and names the mistake. Refusing
            // every write here would fail about a hundred tests, and none of them would say what is wrong.
            return true;
        }

        // Before the identity stores, because the settings list a bystander among them too, and the declaration has to win.
        if (_bystanders.Contains(storeDisplayName))
        {
            return false;
        }

        if (!_identityDraftStores.Contains(storeDisplayName))
        {
            return false;
        }

        return kind is StoreWriteKind.Draft or StoreWriteKind.Delete
            || (_contactsInIdentityStores && kind is StoreWriteKind.Contact or StoreWriteKind.Folder);
    }

    /// <summary>
    /// Whether the run's own contacts may stand in this store: the hub, and any store that allows
    /// <see cref="StoreWriteKind.Contact"/>. The clean-up takes contacts and calendars there, and
    /// <see cref="LiveStoreCountTripwire"/> leaves a change in them to the clean-up.
    /// </summary>
    public bool HoldsTestContacts(string? storeDisplayName)
    {
        return IsHub(storeDisplayName) || IsAllowed(storeDisplayName, StoreWriteKind.Contact);
    }

    /// <summary>Throws unless <paramref name="kind"/> is permitted; returns the store name so call sites read as one expression.</summary>
    public string Assert(string? storeDisplayName, StoreWriteKind kind, string operation)
    {
        if (IsAllowed(storeDisplayName, kind))
        {
            return storeDisplayName!;
        }

        throw new InvalidOperationException(Explain(storeDisplayName, kind, operation));
    }

    /// <summary>The text of the refusal. It names no mailbox but the one that was asked for.</summary>
    public string Explain(string? storeDisplayName, StoreWriteKind kind, string operation)
    {
        string target = string.IsNullOrWhiteSpace(storeDisplayName) ? "(no store)" : storeDisplayName!;
        if (RefusesEveryWrite)
        {
            // The advice further down, to change the settings, must never be given on a read-only machine.
            return "REFUSING '" + operation + "' (" + kind.ToString().ToLowerInvariant() + ") on store '" + target
                + "': " + _everyWriteRefusedBecause + " Do NOT change machineProfile to make this pass - run the test on a "
                + "test guest.";
        }

        string why = _bystanders.Contains(target)
            ? "that store is a declared BYSTANDER - the count tripwire watches it precisely "
                + "because nothing writes to it, so no test may write to it"
            : _denied.Contains(target)
                ? "that store is a delegate/shared mailbox and is READ-ONLY for tests"
                : _identityDraftStores.Contains(target)
                    ? "that store is granted " + (_contactsInIdentityStores ? "draft+delete+contact+folder" : "draft+delete")
                        + " only (identity tests), not " + kind.ToString().ToLowerInvariant()
                    : "only the designated test mailbox may be written to";

        return "REFUSING '" + operation + "' (" + kind.ToString().ToLowerInvariant() + ") on store '" + target
            + "': " + why + ". See the mailbox-safety rules in AGENTS.md; widen the live-test settings, never the guard.";
    }
}
