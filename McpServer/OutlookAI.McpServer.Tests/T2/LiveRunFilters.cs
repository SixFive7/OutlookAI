// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The <c>dotnet test --filter</c> expressions that choose which live tests run on which machine, made from the trait
/// names, so that they are spelled in one place. A filter is what keeps a test off a machine it must not run on, and a
/// copy kept by hand drifts: <c>T1.LiveTierInventoryTests</c> holds every copy a person reads to what is made here.
/// <para>
/// There is no filter for the maintainer's workstation, because no live test runs there:
/// <see cref="LiveTestSettings.Load"/> refuses its profile, <see cref="LiveMachineProfile.Production"/>.
/// </para>
/// </summary>
public static class LiveRunFilters
{
    /// <summary>Somebody else's or a shared mailbox. The search index addresses its folders without the folders above them.</summary>
    public const string DelegateStore = "DelegateStore";

    /// <summary>
    /// A cached Exchange mailbox, whose object model hands out Exchange entry ids of 70 bytes. A data file cannot
    /// behave like one, so only the Exchange test VM has it.
    /// </summary>
    public const string CachedExchange = "CachedExchange";

    /// <summary>A filled Windows Search index, which the unindexed guest does not have.</summary>
    public const string SearchIndex = "SearchIndex";

    /// <summary>
    /// The trait a live test carries, on the method, to say that it changes nothing on the machine it runs on: no mail
    /// item or folder, no signature, no registry value, nothing on the screen, by any path: its own body, the
    /// constructors and clean-up of its class and fixtures, or a tool it asks the mail server for.
    /// <c>T1.ReadOnlyLiveTestTests</c> checks every carrier against its compiled code, as far as that can prove it, and
    /// fails for one that can reach a write.
    /// </summary>
    public const string WritesTrait = "Writes";

    /// <summary>The trait's one value. A test without the trait counts as one that may write, which is the safe reading.</summary>
    public const string WritesNothing = "Nothing";

    /// <summary>
    /// What only an Exchange profile has. The tests that need one of these run on the Exchange test VM,
    /// <c>OutlookAI-Exchange</c>, and nowhere else.
    /// </summary>
    public static IReadOnlyList<string> ExchangeOnlyCapabilities { get; } = new[] { DelegateStore, CachedExchange };

    /// <summary>
    /// The filter of a guest whose mailboxes are data files: every live test but those that need what only an Exchange
    /// profile has. <c>Requires!=X</c> means that no value of <c>Requires</c> is X, so it also leaves out a test with
    /// several values.
    /// </summary>
    public static string Guest { get; } =
        "Category=Live" + string.Concat(ExchangeOnlyCapabilities.Select(c => "&Requires!=" + c));

    /// <summary>The filter of the guest whose search index is switched off on purpose.</summary>
    public static string GuestUnindexed { get; } = Guest + "&Requires!=" + SearchIndex;

    /// <summary>
    /// The filter of a read-only run on the Exchange test VM, whose profile
    /// <see cref="LiveMachineProfile.ExchangeGuest"/> refuses every write: the cached-Exchange tests that carry
    /// <see cref="WritesTrait"/>=<see cref="WritesNothing"/>, without those that need somebody else's mailbox, which
    /// have a run of their own (<see cref="SharedMailboxProfile"/>).
    /// <para>
    /// The trait's value is <see cref="WritesNothing"/> and may never be <c>None</c>: VSTest gives a test that does not
    /// carry a trait the value <c>None</c> for it, so a clause <c>Writes=None</c> would select every test that never
    /// said it writes nothing. A key or value that no test carries selects nothing, and the run is empty.
    /// <c>T1.LiveTierInventoryTests</c> refuses <c>None</c> as a trait value and in every filter.
    /// </para>
    /// </summary>
    public static string ExchangeGuest { get; } =
        "Category=Live&" + WritesTrait + "=" + WritesNothing + "&Requires=" + CachedExchange + "&Requires!=" + DelegateStore;

    /// <summary>
    /// The add-in's settings in the registry, on a machine where the add-in is installed. Every test machine has it.
    /// </summary>
    public const string AddInRegistry = "AddInRegistry";

    /// <summary>
    /// Signatures written on the machine stay on it. A test that creates, changes or deletes a signature, or sets or
    /// reads an account's default one, declares it. The guests with data files have it, because nothing there can roam.
    /// The Exchange VM does not: its Office LTSC 2024 roams signatures wherever the policies for Office's connected
    /// experiences are not set, so a test signature could end up in the mailbox, where no clean-up removes it.
    /// </summary>
    public const string LocalSignatures = "LocalSignatures";

    /// <summary>A second account, in whose mailbox the write allowlist lets a test make a draft.</summary>
    public const string IdentityAccount = "IdentityAccount";

    /// <summary>A set of mails chosen by hand and named in the live-test settings.</summary>
    public const string ProbePopulation = "ProbePopulation";

    /// <summary>The made-up test data of the guests with data files: the mails in the hub and the corpus.</summary>
    public const string GeneratedPopulation = "GeneratedPopulation";

    /// <summary>A mailbox in a local .pst data file.</summary>
    public const string PstStore = "PstStore";

    /// <summary>
    /// A tagged leftover the maintainer confirmed by its EntryID for removal from a bystander - the one write a
    /// bystander ever gets (Q138, <see cref="T2.ConfirmedLeftover"/>). No derived filter selects a test that
    /// needs it: the Exchange VM's filter leaves it out, and the one-off removal runs only when it is named.
    /// </summary>
    public const string ConfirmedLeftover = "ConfirmedLeftover";

    /// <summary>
    /// The two runs of the Exchange VM for a shared mailbox (<see cref="LiveSharedMailboxTests"/>): one that puts mails
    /// in the test account, then one in a second Outlook profile, where that account is somebody else's mailbox. The
    /// live runner makes the profile and its signature defaults for those two runs alone (-SharedMailboxSeeds,
    /// -SharedMailboxName), so no filter of a whole run selects a test that needs it.
    /// </summary>
    public const string SharedMailbox = "SharedMailbox";

    /// <summary>Mail that goes out and comes back.</summary>
    public const string Transport = "Transport";

    /// <summary>The first of those two runs: the mails put in the test account, which stay there for the second.</summary>
    public static string SharedMailboxSeeds { get; } = "Category=Live&Requires=" + SharedMailbox + "&Requires=" + Transport;

    /// <summary>
    /// The second run, in the profile where the test account is somebody else's mailbox: every test that needs such a
    /// mailbox, and the measurement of what Outlook itself does in one.
    /// </summary>
    public static string SharedMailboxProfile { get; } =
        "Category=Live&(Requires=" + DelegateStore + "|Requires=" + SharedMailbox + ")&Requires!=" + Transport;

    /// <summary>
    /// What the Exchange VM does not have when its test account is the hub, in the order its filter names them:
    /// signatures that are sure to stay on the machine; somebody else's mailbox; made-up test data (a test there makes
    /// what it needs and the clean-up removes it); a second account to draft in, because the other mailbox is a real
    /// one that no test writes in; mails chosen by hand; and a data file. What has a run of its own is left out too:
    /// the two runs for a shared mailbox, and the removal of a confirmed leftover, a write in that real mailbox which
    /// runs only when it is named.
    /// </summary>
    public static IReadOnlyList<string> ExchangeTestAccountLacks { get; } =
        new[] { LocalSignatures, DelegateStore, GeneratedPopulation, IdentityAccount, ProbePopulation, PstStore, ConfirmedLeftover, SharedMailbox };

    /// <summary>
    /// The filter of the Exchange VM with its test account as the hub that tests write in
    /// (<see cref="LiveMachineProfile.ExchangeTestAccount"/>): every live test, except those that need something it
    /// lacks (<see cref="ExchangeTestAccountLacks"/>). It starts with <c>LocalSignatures</c>, so that no copy of it
    /// reads as a guest's filter that was cut short.
    /// </summary>
    public static string ExchangeTestAccount { get; } =
        "Category=Live" + string.Concat(ExchangeTestAccountLacks.Select(c => "&Requires!=" + c));

    /// <summary>
    /// <see cref="ExchangeTestAccount"/>, and of it only the tests that carry
    /// <see cref="WritesTrait"/>=<see cref="WritesNothing"/>: what the Exchange VM can run once the grace period of its
    /// Office LTSC 2024, which is not activated, has run out. Outlook then creates no item through its object model, so
    /// every test that makes a mail or a draft fails at its first item. The live runner reads Office's licence and
    /// narrows a run to this by itself (<c>Docs/live-tier-on-the-vm.md</c> section 4.4a).
    /// </summary>
    public static string ExchangeTestAccountWritesNothing { get; } = ExchangeTestAccount + "&" + WritesTrait + "=" + WritesNothing;
}
