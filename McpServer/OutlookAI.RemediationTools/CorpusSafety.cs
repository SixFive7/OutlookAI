// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

namespace OutlookAI.RemediationTools;

/// <summary>
/// The facts about one store that decide whether a corpus may be written into it. Every field is
/// nullable because each is a late-bound COM read that can fail, and "could not read it" must never be
/// taken for "it is fine".
/// </summary>
/// <param name="DisplayName">Store.DisplayName.</param>
/// <param name="IsDataFileStore">Store.IsDataFileStore - true only for a store not tied to an account.</param>
/// <param name="ExchangeStoreType">What kind of store it is, one of <see cref="StoreTypes"/>.</param>
/// <param name="FilePath">Store.FilePath - the backing file, when there is one.</param>
public sealed record CorpusStoreFacts(
    string? DisplayName,
    bool? IsDataFileStore,
    int? ExchangeStoreType,
    string? FilePath);

/// <summary>
/// What the profile says about whether a build could queue mail for delivery. Apart from
/// <see cref="CorpusStoreFacts"/>, because the store alone does not say it: a local .pst can be an
/// account's delivery store.
/// </summary>
/// <param name="AccountCount">Session.Accounts.Count, or null when it could not be read.</param>
/// <param name="AccountsDeliveringToTarget">
/// Accounts whose <c>Account.DeliveryStore</c> is the target store, compared by StoreID and not by
/// display name: a person can edit names, and two stores may share one.
/// </param>
/// <param name="AccountsWithUnreadableDeliveryStore">
/// Accounts whose delivery store could not be read. Any of these makes the profile unprovable, because
/// an account nobody can examine might deliver into the target.
/// </param>
/// <param name="ProfileName">
/// The MAPI profile this run is logged on to, <c>NameSpace.CurrentProfileName</c>, or null when it could
/// not be read. It decides nothing; the refusal prints it. The corpus tool makes its own
/// <c>Outlook.Application</c> and logs on with the default profile, which need not be the one on screen,
/// and a refusal that names the store alone does not show that.
/// </param>
public sealed record CorpusProfileFacts(
    int? AccountCount,
    int AccountsDeliveringToTarget,
    int AccountsWithUnreadableDeliveryStore,
    string? ProfileName = null);

/// <summary>Why a store was refused as a corpus target. <see cref="None"/> is the only value that permits a write.</summary>
public enum CorpusStoreRefusal
{
    /// <summary>Permitted.</summary>
    None = 0,

    /// <summary>The caller passed no allowlist, or an empty one.</summary>
    NoAllowlist = 1,

    /// <summary>The store has no readable display name, so it cannot be matched against anything.</summary>
    NoStoreName = 2,

    /// <summary>The store's name is not on the allowlist the caller passed in.</summary>
    NotOnAllowlist = 3,

    /// <summary>Store.IsDataFileStore is false - the store belongs to a mail account.</summary>
    NotADataFileStore = 4,

    /// <summary>OlExchangeStoreType says this is an Exchange store of some kind.</summary>
    ExchangeStore = 5,

    /// <summary>There is no backing file, or it is not a .pst.</summary>
    NotAPstFile = 6,

    /// <summary>One or more of the facts could not be read, so nothing about the store is proven.</summary>
    Unprovable = 7,

    /// <summary>
    /// An account in this profile delivers into the target store, so a transport provider services it and its
    /// Outbox sends. Building here would put items into that Outbox.
    /// </summary>
    TargetIsAccountDeliveryStore = 8,

    /// <summary>
    /// The profile has at least one account, so something in it can send.
    /// <see cref="CorpusSafety.EvaluateProfile"/> says why that is refused even when no account delivers into
    /// the target.
    /// </summary>
    ProfileCanSend = 9,

    /// <summary>The account list, or one account's delivery store, could not be read.</summary>
    ProfileUnprovable = 10,
}

/// <summary>
/// Every refusal the corpus generator makes, as pure functions over facts. Nothing here touches COM, so
/// T1 pins the answers to what is decided here: whether it is safe to write tens of thousands of items
/// into a mailbox.
/// <para>The rules follow AGENTS.md's mailbox-safety section, and none has an exception:</para>
/// <list type="number">
/// <item>
/// A write happens only into a store the caller named on an allowlist and that four independent COM
/// facts agree is a local .pst data file. The allowlist alone is not enough: a person can edit display
/// names and a profile can carry two stores with the same one, so a typo or a renamed mailbox could put a
/// corpus into live mail.
/// </item>
/// <item>
/// A delete happens only when the item's EntryID is in the run's manifest and the item's re-read
/// subject carries the tags, matched ordinally. A subject pattern alone can match real mail: in a
/// PowerShell wildcard the tag's own brackets are a character class, which fits nearly every subject.
/// </item>
/// <item>
/// A write happens only into a profile that has no mail accounts at all. A build makes unsent items in
/// bulk, and a part of them can end in the target store's Outbox; on a profile with an account they would
/// be queued for delivery. The store rule does not cover this, because a local .pst can be an account's
/// delivery store.
/// </item>
/// </list>
/// </summary>
public static class CorpusSafety
{
    /// <summary>The extension a corpus target must have.</summary>
    public const string PstExtension = ".pst";

    /// <summary>
    /// Decides whether <paramref name="facts"/> describe a store a corpus may be written into. A fact that
    /// could not be read refuses: a store nothing is known about must not be written to.
    /// </summary>
    public static CorpusStoreRefusal EvaluateStore(CorpusStoreFacts facts, IReadOnlyCollection<string>? allowlist)
    {
        ArgumentNullException.ThrowIfNull(facts);
        if (allowlist == null || allowlist.Count == 0)
        {
            return CorpusStoreRefusal.NoAllowlist;
        }

        if (string.IsNullOrWhiteSpace(facts.DisplayName))
        {
            return CorpusStoreRefusal.NoStoreName;
        }

        bool named = false;
        foreach (string allowed in allowlist)
        {
            // Whole name, ordinal and case-insensitive: never a prefix, never a pattern.
            if (!string.IsNullOrWhiteSpace(allowed)
                && string.Equals(allowed.Trim(), facts.DisplayName!.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                named = true;
                break;
            }
        }

        if (!named)
        {
            return CorpusStoreRefusal.NotOnAllowlist;
        }

        if (facts.IsDataFileStore == null || facts.ExchangeStoreType == null || facts.FilePath == null)
        {
            return CorpusStoreRefusal.Unprovable;
        }

        if (facts.IsDataFileStore != true)
        {
            return CorpusStoreRefusal.NotADataFileStore;
        }

        if (facts.ExchangeStoreType != StoreTypes.NotExchange)
        {
            return CorpusStoreRefusal.ExchangeStore;
        }

        if (!facts.FilePath!.EndsWith(PstExtension, StringComparison.OrdinalIgnoreCase))
        {
            return CorpusStoreRefusal.NotAPstFile;
        }

        return CorpusStoreRefusal.None;
    }

    /// <summary>
    /// Whether the profile is one a corpus may be built in: only one with no mail accounts at all.
    /// <para>
    /// "No account delivers into the target store" would not be enough. What has to hold is that no account can
    /// send from the target store, and the object model cannot say that: <c>SendUsingAccount</c> is set per
    /// item, so any account may send a message that lives in any store. Only <c>Accounts.Count == 0</c> proves
    /// it.
    /// </para>
    /// <para>
    /// There is no flag to override this, because being wrong here queues real mail. It costs nothing: a
    /// machine for measurements needs no mail account.
    /// </para>
    /// <para>
    /// What cannot be read refuses, as with the store: an account list, or one account's delivery store.
    /// </para>
    /// </summary>
    public static CorpusStoreRefusal EvaluateProfile(CorpusProfileFacts facts)
    {
        ArgumentNullException.ThrowIfNull(facts);
        if (facts.AccountCount == null || facts.AccountsWithUnreadableDeliveryStore > 0)
        {
            return CorpusStoreRefusal.ProfileUnprovable;
        }

        // Named apart from the general case, although both refuse, so that the message says which of the two it
        // is.
        if (facts.AccountsDeliveringToTarget > 0)
        {
            return CorpusStoreRefusal.TargetIsAccountDeliveryStore;
        }

        return facts.AccountCount > 0 ? CorpusStoreRefusal.ProfileCanSend : CorpusStoreRefusal.None;
    }

    /// <summary>
    /// The whole gate: the store must pass <see cref="EvaluateStore"/> and the profile
    /// <see cref="EvaluateProfile"/>. The store is judged first, so that a wrong target gets the message about
    /// the target.
    /// </summary>
    public static CorpusStoreRefusal Evaluate(
        CorpusStoreFacts storeFacts, CorpusProfileFacts profileFacts, IReadOnlyCollection<string>? allowlist)
    {
        CorpusStoreRefusal storeVerdict = EvaluateStore(storeFacts, allowlist);
        return storeVerdict != CorpusStoreRefusal.None ? storeVerdict : EvaluateProfile(profileFacts);
    }

    /// <summary>
    /// The refusal message. Of the stores it names only the target, never another store's name, subject or
    /// content, as the live tier's guard does.
    /// <para>
    /// It names the bound profile too. This tool makes its own <c>Outlook.Application</c>, so it logs on with
    /// the default profile and does not attach to the Outlook on screen: without the profile's name nobody can
    /// see that the store that was vetted is not the one they are looking at.
    /// </para>
    /// </summary>
    public static string Explain(CorpusStoreRefusal refusal, CorpusStoreFacts facts, CorpusProfileFacts profile)
    {
        ArgumentNullException.ThrowIfNull(facts);
        ArgumentNullException.ThrowIfNull(profile);
        string target = string.IsNullOrWhiteSpace(facts.DisplayName) ? "(unnamed store)" : facts.DisplayName!;
        string boundProfile = string.IsNullOrWhiteSpace(profile.ProfileName)
            ? "(profile name unreadable)"
            : profile.ProfileName!;
        string why = refusal switch
        {
            CorpusStoreRefusal.None => "permitted",
            CorpusStoreRefusal.NoAllowlist => "no --allow-store was given; the corpus tool never picks a target itself",
            CorpusStoreRefusal.NoStoreName => "the store has no readable display name, so nothing can vouch for it",
            CorpusStoreRefusal.NotOnAllowlist => "it is not on the --allow-store list this run was given",
            CorpusStoreRefusal.NotADataFileStore => "Store.IsDataFileStore is false - this store belongs to a mail account",
            CorpusStoreRefusal.ExchangeStore => "OlExchangeStoreType says this is an Exchange store",
            CorpusStoreRefusal.NotAPstFile => "its backing file is not a .pst",
            CorpusStoreRefusal.Unprovable => "one of IsDataFileStore / ExchangeStoreType / FilePath could not be read, "
                + "so nothing about this store is proven",
            CorpusStoreRefusal.TargetIsAccountDeliveryStore => "an account in this profile DELIVERS into this store, "
                + "so a transport provider services it. A build here would put items into a live Outbox",
            CorpusStoreRefusal.ProfileCanSend => "this profile has at least one mail account, so something in it can "
                + "send. A corpus is built only in a profile with NO accounts - the object model cannot prove the "
                + "narrower 'no account may send from this store', because any account may send an item that lives "
                + "anywhere",
            CorpusStoreRefusal.ProfileUnprovable => "the account list, or one account's delivery store, could not be "
                + "read, so it is not proven that nothing here can send",
            _ => "unrecognised refusal",
        };

        if (refusal == CorpusStoreRefusal.None)
        {
            // The acceptance names the profile too: somebody has to trust a write of tens of thousands of items
            // to it.
            return $"Store '{target}' accepted as a corpus target (bound profile: '{boundProfile}').";
        }

        bool profileRefusal = refusal is CorpusStoreRefusal.TargetIsAccountDeliveryStore
            or CorpusStoreRefusal.ProfileCanSend
            or CorpusStoreRefusal.ProfileUnprovable;
        string remedy = profileRefusal
            ? "Use a profile with no mail accounts. There is no flag for this: a build creates unsent items in bulk, "
                + "and a real build put 5 532 of them into the target store's Outbox - inert only because that "
                + "profile could not send."
            : "A corpus may only be written into a LOCAL .pst named explicitly by the caller. Widen the "
                + "--allow-store list, never the guard.";

        return $"REFUSING to build a corpus in store '{target}' (bound profile: '{boundProfile}'): {why}. {remedy} "
            + "This tool logs on with the DEFAULT profile and does not attach to a running Outlook, so if that "
            + "profile name is not the one you expected, the target you are looking at is not the target being "
            + "vetted. See the mailbox-safety rules in AGENTS.md.";
    }

    /// <summary>
    /// The only sanctioned delete predicate. True when both hold: the EntryID is one this run's manifest
    /// recorded creating, and the subject just re-read from the item carries
    /// <see cref="CorpusPlan.SubjectTag"/> and this corpus's per-item tag, matched ordinally.
    /// <para>
    /// The tag is the corpus tag, which is not the live tier's artifact tag, so that an artifact sweep cannot
    /// select a corpus item and a corpus teardown cannot select an artifact.
    /// </para>
    /// <para>
    /// Each condition covers the other's failure. An EntryID alone would delete whatever now lives at a
    /// mistyped id; a tag alone is a match on text a person can edit. Neither is a pattern: the tag is compared
    /// with <see cref="StringComparison.Ordinal"/>, so its brackets are plain characters.
    /// </para>
    /// </summary>
    public static bool MayDelete(string? entryId, string? subject, ISet<string> entryIdAllowlist, string corpusId)
    {
        ArgumentNullException.ThrowIfNull(entryIdAllowlist);
        if (string.IsNullOrWhiteSpace(entryId) || subject == null)
        {
            return false;
        }

        return entryIdAllowlist.Contains(entryId) && CorpusPlan.TryParseOrdinal(subject, corpusId, out _);
    }

    /// <summary>
    /// The only sanctioned way to build the allowlist <see cref="MayDelete"/> consults, so that the comparer is
    /// not left to the call site. EntryIDs are hex and are sometimes reported in another case than they were
    /// recorded in; with the default comparer the allowlist would miss its own entries and leave behind items
    /// the operator was told are gone.
    /// </summary>
    public static HashSet<string> BuildEntryIdAllowlist(IEnumerable<string> entryIds)
    {
        ArgumentNullException.ThrowIfNull(entryIds);
        var set = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string id in entryIds)
        {
            if (!string.IsNullOrWhiteSpace(id))
            {
                set.Add(id);
            }
        }

        return set;
    }
}
