// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Concurrent;
using System.Reflection;
using System.Text.Json;
using System.Text.Json.Serialization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What kind of machine the live tests run on. The settings file says it; it is never guessed, because a profile
/// without a shared mailbox is not a test machine for that reason.
/// </summary>
public enum LiveMachineProfile
{
    /// <summary>
    /// The maintainer's workstation: real mail accounts, shared mailboxes, a filled Windows Search index. No live test
    /// runs there: <see cref="LiveTestSettings.Load"/> refuses it
    /// (<see cref="LiveTestSettings.RefuseTheWorkstation"/>).
    /// <para>
    /// A settings file that names no profile reads as this one, so a file that forgot to say what the machine is runs
    /// nothing. Beneath that refusal <see cref="LiveWriteAccess"/> refuses every write on it too, the designated test
    /// mailbox included.
    /// </para>
    /// </summary>
    Production = 0,

    /// <summary>
    /// An offline test guest whose mailboxes are made-up data files. It has no shared mailbox; whether it has a search
    /// index or a way to send mail differs per guest. A test that needs one of those names it under <c>Requires</c> and
    /// is left out of the run by the filter; this value does not make it pass.
    /// <para>
    /// Tests may write in its hub, and a little in its other stores: see <see cref="StoreWriteAllowlist"/>.
    /// <c>Testbed/host/New-LiveTestSettings.ps1</c> writes this value into the settings of every offline guest and
    /// refuses any other.
    /// </para>
    /// </summary>
    Portable = 1,

    /// <summary>
    /// An Outlook profile of the Exchange test VM, <c>OutlookAI-Exchange</c>, in which a live test may write nothing:
    /// the one that holds the real mailbox's account and opens the test account's mailbox as somebody else's, and the
    /// one that holds the test account alone (<c>Testbed/host/New-LiveTestSettings.ps1</c>, <c>-SharedMailboxName</c>
    /// and <c>-TestAccountAlone</c>).
    /// <para>
    /// <see cref="LiveWriteAccess"/> refuses every write here, in the test process and through the MCP server. Because
    /// nothing may be written, the count tripwire watches the hub like any other store
    /// (<see cref="LiveStoreCountTripwire.ExemptHub"/>), so that the profile's only mailbox is still one it can fail
    /// on.
    /// </para>
    /// <para>
    /// Nobody is at its keyboard during a run, but a mailbox on a server has an owner, rules and arriving mail, so the
    /// tripwire counts again before it reports a loss (<see cref="TripwireRetryPolicy.For(LiveMachineProfile)"/>).
    /// </para>
    /// </summary>
    ExchangeGuest = 2,

    /// <summary>
    /// The Exchange test VM with a dedicated test account as its hub, in one Outlook profile with a real mailbox.
    /// Neither address is in the repository: the settings file that the testbed writes names both, and
    /// <see cref="LiveMailboxIdentity"/> checks them against the guest's Outlook before every baseline. What protects
    /// the real mailbox:
    /// <list type="bullet">
    /// <item><b>The hub may be written, and nothing else</b>: every other store the settings name is a declared
    /// bystander (<see cref="LiveTestSettings.Validate"/> refuses a file where one is not), so
    /// <see cref="StoreWriteAllowlist"/> grants the hub alone - no identity draft anywhere.</item>
    /// <item><b>Mail goes only to the hub itself</b>: the VM has internet, so the recipient allowlist is on
    /// (<see cref="LiveWriteAccess.ArmsRecipientAllowlist"/>) in the test helpers, in the in-process service
    /// (<see cref="LiveMailServices"/>) and in the test-side MCP client
    /// (<see cref="StdioWritePosture.WritableHubOnly"/>).</item>
    /// <item><b>Every item a run makes carries the tag and the run's marker</b>, which the host recorded
    /// (<see cref="LiveRunMarker"/>). The sweep deletes by both, and the next run sweeps what an aborted run left by
    /// the recorded markers - never by a subject pattern.</item>
    /// <item>The count tripwire watches the real mailbox item by item, like any bystander: a mail that left fails the
    /// run, one that arrived is noted.</item>
    /// </list>
    /// Counted again before a loss is reported, as <see cref="ExchangeGuest"/> is; the tests are never run again for
    /// it. <c>Testbed/host/New-LiveTestSettings.ps1</c> writes this profile for the Exchange VM only, with the hub that
    /// its record marks as the test account.
    /// </summary>
    ExchangeTestAccount = 3,
}

/// <summary>
/// This machine's settings for the live tests, read from the gitignored live-fixtures/ folder: names of accounts and
/// stores never go into this public repository. <c>Testbed/host/New-LiveTestSettings.ps1</c> writes the file for each
/// test machine.
/// </summary>
public sealed class LiveTestSettings
{
    /// <summary>
    /// What this machine is. It decides which of the blocks below are mandatory: a test machine without real mail
    /// cannot supply a probe term or a subject-only population, and demanding them would only get them invented.
    /// </summary>
    public LiveMachineProfile MachineProfile { get; set; } = LiveMachineProfile.Production;

    /// <summary>
    /// True when nothing may be written on this machine, the hub included:
    /// <see cref="LiveWriteAccess.RefusesEveryWrite"/> decides it.
    /// </summary>
    [JsonIgnore]
    public bool RefusesEveryWrite => LiveWriteAccess.RefusesEveryWrite(MachineProfile);

    public string TestHubStoreDisplayName { get; set; } = string.Empty;

    /// <summary>
    /// The watched list: display names of the primary stores this profile has. The count tripwire counts them (with the
    /// delegate and bystander lists added), the identity drafts are granted from them, <c>list_accounts</c> is held to
    /// exactly these, and <c>outlook_health</c> must reach each one.
    /// <para>
    /// It says nothing about the search index. A store can be watched and not indexed: every store on a guest whose
    /// index is switched off. The tests of the index read <see cref="IndexedStores"/>.
    /// </para>
    /// </summary>
    public List<string> ExpectedStoreDisplayNames { get; set; } = new();

    /// <summary>
    /// The indexed list: each of these stores must be found in the Windows Search index and hold indexed mail. The
    /// index tests go through exactly these, in this order; several read the first entry.
    /// <para>
    /// Absent means the same as <see cref="ExpectedStoreDisplayNames"/>. Present, it must name only watched stores,
    /// never a delegate mailbox (a delegate is indexed under its owner's subtree and has no scope of its own), and
    /// include the hub whenever it names anything. Empty is allowed on a test machine without an index. See
    /// <see cref="Validate"/>.
    /// </para>
    /// </summary>
    public List<string>? IndexedStoreDisplayNames { get; set; }

    /// <summary>
    /// The indexed list as the tests read it: <see cref="IndexedStoreDisplayNames"/>, or the watched list when that is
    /// absent. It can be empty, so a test that goes through it takes it from <see cref="RequireIndexedStores"/>.
    /// </summary>
    [JsonIgnore]
    public IReadOnlyList<string> IndexedStores => IndexedStoreDisplayNames ?? ExpectedStoreDisplayNames;

    /// <summary>
    /// The indexed list, or a refusal. Every index test gets its stores here: over an empty list a <c>foreach</c>
    /// asserts nothing and the test passes.
    /// </summary>
    public IReadOnlyList<string> RequireIndexedStores()
    {
        IReadOnlyList<string> stores = IndexedStores;
        if (stores.Count > 0)
        {
            return stores;
        }

        throw new InvalidOperationException(
            "This test reads the Windows Search index, and these live-test settings name no indexed store - "
            + "'indexedStoreDisplayNames' is empty. That is the truth on a machine whose index is switched off "
            + "(the OutlookAI-Unindexed guest), where this test can prove nothing: deselect it there with "
            + "'Requires!=SearchIndex'. It is never a reason to pass.");
    }

    /// <summary>Read-only for every test.</summary>
    public List<string> ExpectedDelegateStoreDisplayNames { get; set; } = new();

    /// <summary>
    /// The bystander stores: the count tripwire watches them, and nothing ever writes to them.
    /// <para>
    /// The tripwire is worth something only when there is a store in which every change is evidence of a fault, and not
    /// of a test at work. Naming a store here makes it one: it refuses every kind of write to it
    /// (<see cref="StoreWriteAllowlist"/>), keeps it among the watched stores
    /// (<see cref="LiveStoreCountTripwire.WatchedStores"/>) and takes it out of the identity tests' accounts, although
    /// it also stands in <see cref="ExpectedStoreDisplayNames"/>. The tripwire refuses to run when the three do not
    /// agree.
    /// </para>
    /// <para>
    /// Optional: delegate and shared mailboxes are already refused and already watched. A machine on which every store
    /// is a primary one has to say which of them are bystanders.
    /// </para>
    /// </summary>
    public List<string> BystanderStoreDisplayNames { get; set; } = new();

    /// <summary>A common word that is known to have hits in this machine's index.</summary>
    public string ProbeTerm { get; set; } = string.Empty;

    /// <summary>
    /// Mail that holds a word in its subject and sender but not in its body (see
    /// <see cref="SubjectOnlyProbeSettings"/>).
    /// </summary>
    public SubjectOnlyProbeSettings? SubjectOnlyProbe { get; set; }

    /// <summary>
    /// Optional: a delegate folder that stands inside another folder in Outlook but at the top in the index (see
    /// <see cref="DelegateNestedFolderProbeSettings"/>). Without it the locator test proves only that it finds nothing
    /// that is not there.
    /// </summary>
    public DelegateNestedFolderProbeSettings? DelegateNestedFolderProbe { get; set; }

    /// <summary>
    /// Optional: the made-up measurement corpus, when this machine has one. The live tests then first prove that the
    /// corpus can still answer what it is for: see <see cref="LiveCorpusFreshness"/>.
    /// </summary>
    public CorpusSettings? Corpus { get; set; }

    /// <summary>
    /// Optional: the local mail sink of a machine that has no real way to send. Absent means that the profile really
    /// sends and receives: see <see cref="LiveMailSink"/>.
    /// </summary>
    public MailSinkSettings? MailSink { get; set; }

    /// <summary>
    /// Optional: path of the manifest of the hub's generated mail, on a test guest whose hub holds some
    /// (<c>corpus-build --population hub</c>). Its header records the date the mail was built against, and
    /// <c>LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier</c> reads it: that test notices a time of the
    /// index read as local time only while the hub's newest item is younger than the machine's UTC offset, so with
    /// older mail it fails and says what to do, where it would otherwise pass without having proved anything.
    /// <c>Testbed/guest/Reset-HubPopulation.ps1</c> builds the mail anew.
    /// </summary>
    public string? HubPopulationManifestPath { get; set; }

    /// <summary>
    /// How the settings file is read. Without the <see cref="JsonStringEnumConverter"/> System.Text.Json takes
    /// <c>machineProfile</c> only as a number, and the word every settings file holds - <c>"Portable"</c> - makes
    /// <see cref="Load"/> throw an error about JSON.
    /// </summary>
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        PropertyNameCaseInsensitive = true,
        Converters = { new JsonStringEnumConverter() },
    };

    /// <summary>
    /// Loads the settings file, or throws and says how to make one. It first refuses a run that did not opt in
    /// (<see cref="LiveRunOptIn"/>). Every live fixture starts here, so this is the one door every Category=Live test
    /// passes through; T1/LiveRunOptInTests holds that on the compiled code.
    /// </summary>
    public static LiveTestSettings Load()
    {
        LiveRunOptIn.Require();

        string testProjectDir =
            RepoPaths.TestProjectDir();

        string path = Path.Combine(testProjectDir, "live-fixtures", "live-test-settings.json");
        if (!File.Exists(path))
        {
            throw new InvalidOperationException(
                $"Live-test settings not found at '{path}'. The live tier runs only on the test machines (Testbed/README.md, "
                + "sections 4c and 4e), never on the maintainer's workstation; create the gitignored "
                + "file with testHubStoreDisplayName, expectedStoreDisplayNames and probeTerm "
                + "(account identifiers are never committed).");
        }

        LiveTestSettings settings = Parse(File.ReadAllText(path));
        RefuseTheWorkstation(settings);
        return settings;
    }

    /// <summary>
    /// Refuses the maintainer's workstation: no live test runs there. Its settings name no <c>machineProfile</c>, which
    /// reads as <see cref="LiveMachineProfile.Production"/>, so the refusal needs no edit to that file. It comes in
    /// <see cref="Load"/>, before any live fixture counts a mailbox, attaches to Outlook or starts an MCP server.
    /// </summary>
    internal static void RefuseTheWorkstation(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        if (settings.MachineProfile != LiveMachineProfile.Production)
        {
            return;
        }

        throw new InvalidOperationException(WorkstationRefusal);
    }

    internal const string WorkstationRefusal =
        "LIVE TEST REFUSED: these live-test settings declare machineProfile 'Production' - or none, which reads as "
        + "Production - and Production is the maintainer's workstation, where NO live test runs, read-only or not "
        + "(Q116 (a), decided 2026-10-03; AGENTS.md, Mailbox Safety). Live tests run on the test guests "
        + "(Testbed/README.md section 4c) and on the Exchange test VM (section 4e), whose settings are rendered by "
        + "Testbed/host/New-LiveTestSettings.ps1. Never re-declare this machine's profile to get past this.";

    /// <summary>
    /// Reads and checks settings from JSON text. Apart from <see cref="Load"/> so that T1 can hold the reading of the
    /// JSON itself without a settings file.
    /// </summary>
    internal static LiveTestSettings Parse(string json)
    {
        LiveTestSettings settings = JsonSerializer.Deserialize<LiveTestSettings>(json, JsonOptions)
            ?? throw new InvalidOperationException("Live-test settings file deserialized to null.");

        Validate(settings);
        return settings;
    }

    /// <summary>
    /// What a settings file must hold, per machine profile. Apart from the reading of the file so that T1 can hold it
    /// without one.
    /// <para>
    /// Everywhere: the hub to write in, and the list of stores the count tripwire watches. Without them nothing can run
    /// and nothing can be protected. The probe term and the subject-only population are required on a
    /// <see cref="LiveMachineProfile.Production"/> profile alone: they name real mail that a test machine does not
    /// have, and a value made up to satisfy a rule makes the tests that read it fail far away from the mistake.
    /// </para>
    /// </summary>
    internal static void Validate(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        if (string.IsNullOrWhiteSpace(settings.TestHubStoreDisplayName)
            || settings.ExpectedStoreDisplayNames.Count == 0)
        {
            throw new InvalidOperationException(
                "Live-test settings file is incomplete: testHubStoreDisplayName and at least one entry in "
                + "expectedStoreDisplayNames are required on every machine (the hub is where the suite may "
                + "write; expectedStoreDisplayNames is what the count tripwire watches).");
        }

        // A block that is half filled in is a mistake on any machine: it looks configured and acts as if it were absent.
        if (settings.SubjectOnlyProbe != null && !settings.SubjectOnlyProbe.IsComplete)
        {
            throw new InvalidOperationException(
                "Live-test settings have a partially filled 'subjectOnlyProbe' block. All four of "
                + "storeDisplayName, folderPath, subjectTerm and senderFragment are needed, or leave the "
                + "block out entirely.");
        }

        if (settings.MailSink != null && !settings.MailSink.IsComplete)
        {
            throw new InvalidOperationException(
                "Live-test settings have a partially filled 'mailSink' block. Both a submission host/port and a "
                + "retrieval host/port are needed - a sink that accepts mail and cannot hand it back leaves every "
                + "send in the Outbox, which is exactly what the block exists to prevent.");
        }

        if (settings.Corpus != null && !settings.Corpus.IsComplete)
        {
            throw new InvalidOperationException(
                "Live-test settings have a partially filled 'corpus' block. All of storeDisplayName, "
                + "manifestPath, corpusId, seed, anchorUtc and itemCount are needed, or leave the block out "
                + "entirely. A half-written block reads as configured and behaves as absent, which is exactly "
                + "the silence the freshness check exists to remove.");
        }

        ValidateIndexedStores(settings);

        // A blank path looks like a declared hub population. Whether the file is there is for the test that reads it to say.
        if (settings.HubPopulationManifestPath != null && string.IsNullOrWhiteSpace(settings.HubPopulationManifestPath))
        {
            throw new InvalidOperationException(
                "Live-test settings name a blank 'hubPopulationManifestPath'. Give the path of the hub population's "
                + "manifest (corpus-<id>.jsonl, written by corpus-build --population hub), or leave the key out on a "
                + "machine whose hub holds no generated population.");
        }

        if (settings.MachineProfile == LiveMachineProfile.ExchangeTestAccount)
        {
            ValidateExchangeTestAccount(settings);
        }

        if (settings.MachineProfile != LiveMachineProfile.Production)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(settings.ProbeTerm))
        {
            throw new InvalidOperationException(
                "Live-test settings are missing 'probeTerm' (a word proven to hit this machine's search "
                + "index). Required on a Production profile; set machineProfile to 'Portable' on a test "
                + "machine that has no index.");
        }

        if (settings.SubjectOnlyProbe == null)
        {
            throw new InvalidOperationException(
                "Live-test settings are missing the 'subjectOnlyProbe' block (storeDisplayName, folderPath, "
                + "subjectTerm, senderFragment) required by the D40/SF-6 recall regression. Required on a "
                + "Production profile; set machineProfile to 'Portable' on a test machine that has no such "
                + "population.");
        }
    }

    /// <summary>
    /// What a settings file with <see cref="LiveMachineProfile.ExchangeTestAccount"/> must also say, so that one
    /// mailbox is writable and the real one is not by the shape of the file itself:
    /// <list type="bullet">
    /// <item>the hub is named by an address: the store of an Exchange account has its SMTP address as its name, and the
    /// recipient allowlist lets mail go to that address alone;</item>
    /// <item>the hub is not a bystander, and every other store the file names is one. Without this, one forgotten line
    /// would leave the real mailbox undeclared;</item>
    /// <item>no corpus and no mail sink: a corpus is never built in a real mailbox, and mail goes through Exchange, to
    /// the hub.</item>
    /// </list>
    /// </summary>
    private static void ValidateExchangeTestAccount(LiveTestSettings settings)
    {
        string hub = settings.TestHubStoreDisplayName;
        if (!hub.Contains('@', StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                "Live-test settings declare machineProfile 'ExchangeTestAccount' with the hub '" + hub + "', which is not "
                + "an address. The hub of the Exchange VM is its test account's mailbox, whose store Outlook names by its "
                + "SMTP address - and the recipient allowlist addresses mail to that address and no other.");
        }

        if (settings.BystanderStoreDisplayNames.Any(b => string.Equals(b, hub, StringComparison.OrdinalIgnoreCase)))
        {
            throw new InvalidOperationException(
                "Live-test settings declare machineProfile 'ExchangeTestAccount' and name the hub '" + hub + "' a bystander. "
                + "The hub is the one store the run may write; a bystander is one it never writes.");
        }

        foreach (string store in settings.ExpectedStoreDisplayNames)
        {
            if (string.Equals(store, hub, StringComparison.OrdinalIgnoreCase))
            {
                continue;
            }

            if (!settings.BystanderStoreDisplayNames.Any(b => string.Equals(b, store, StringComparison.OrdinalIgnoreCase)))
            {
                throw new InvalidOperationException(
                    "Live-test settings declare machineProfile 'ExchangeTestAccount' and name '" + store + "' in "
                    + "'expectedStoreDisplayNames' without declaring it in 'bystanderStoreDisplayNames'. On the Exchange VM "
                    + "every store but the test account is real mail, read-only for every test: declare it a bystander.");
            }
        }

        if (settings.Corpus != null || settings.MailSink != null)
        {
            throw new InvalidOperationException(
                "Live-test settings declare machineProfile 'ExchangeTestAccount' with a 'corpus' or a 'mailSink' block. "
                + "Neither belongs on the Exchange VM: no corpus is built in a real mailbox, and its mail goes through "
                + "Exchange to the test account itself.");
        }
    }

    /// <summary>
    /// The rules for the indexed list, when a file names one:
    /// <list type="bullet">
    /// <item>every indexed store is watched, because a store the tests read and the tripwire never counts could lose
    /// mail unseen;</item>
    /// <item>no delegate mailbox, because it is indexed under its owner's subtree and has no scope of its own;</item>
    /// <item>the hub is in it whenever it names anything, because every test of the hub reads it through the scopes
    /// found for this list;</item>
    /// <item>on a Production profile it is not empty, because that profile declares a filled index;</item>
    /// <item>no blank entry and no store twice.</item>
    /// </list>
    /// </summary>
    private static void ValidateIndexedStores(LiveTestSettings settings)
    {
        List<string>? indexed = settings.IndexedStoreDisplayNames;
        if (indexed == null)
        {
            return;
        }

        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (string store in indexed)
        {
            if (string.IsNullOrWhiteSpace(store))
            {
                throw new InvalidOperationException(
                    "Live-test settings have a blank entry in 'indexedStoreDisplayNames'. Every entry is a store "
                    + "display name, exactly as Outlook shows it.");
            }

            if (!seen.Add(store))
            {
                throw new InvalidOperationException(
                    "Live-test settings name '" + store + "' twice in 'indexedStoreDisplayNames'. Store names are "
                    + "matched ignoring case, so these are one store.");
            }

            bool delegateStore = settings.ExpectedDelegateStoreDisplayNames
                .Any(d => string.Equals(d, store, StringComparison.OrdinalIgnoreCase));
            if (delegateStore)
            {
                throw new InvalidOperationException(
                    "Live-test settings name the delegate mailbox '" + store + "' in 'indexedStoreDisplayNames'. A "
                    + "delegate mailbox is indexed under its owner's subtree and has no index scope of its own, so "
                    + "the tests that measure each indexed store would fail on it. Leave delegates to "
                    + "'expectedDelegateStoreDisplayNames'.");
            }

            bool watched = settings.ExpectedStoreDisplayNames.Concat(settings.BystanderStoreDisplayNames)
                .Any(w => string.Equals(w, store, StringComparison.OrdinalIgnoreCase));
            if (!watched)
            {
                throw new InvalidOperationException(
                    "Live-test settings name '" + store + "' in 'indexedStoreDisplayNames' and in neither "
                    + "'expectedStoreDisplayNames' nor 'bystanderStoreDisplayNames', so the tests would read a store "
                    + "the count tripwire never censuses. Name it in the watched list as well.");
            }
        }

        if (indexed.Count > 0
            && !indexed.Any(s => string.Equals(s, settings.TestHubStoreDisplayName, StringComparison.OrdinalIgnoreCase)))
        {
            throw new InvalidOperationException(
                "Live-test settings name indexed stores but not the hub '" + settings.TestHubStoreDisplayName + "' "
                + "among them. Every test that reads the hub through the index finds it in the scopes discovered for "
                + "this list, so a hub left out is a hub those tests cannot find. Name it - first, by the testbed's "
                + "convention, because several index tests read the first entry.");
        }

        if (indexed.Count == 0 && settings.MachineProfile == LiveMachineProfile.Production)
        {
            throw new InvalidOperationException(
                "Live-test settings declare machineProfile 'Production' and an EMPTY 'indexedStoreDisplayNames'. A "
                + "Production profile is one with a populated search index; leave the list out to mean "
                + "'every watched store', or name the stores.");
        }
    }

    /// <summary>
    /// Refuses, on a <see cref="LiveMachineProfile.Production"/> profile, to let a test pass that found nothing to
    /// check; on any other profile it returns, and the test says that it proved nothing. <see cref="Load"/> refuses a
    /// Production profile, so in a live run this always returns.
    /// </summary>
    /// <param name="what">What was not found, named as a reader would name it.</param>
    public void RequireProductionPopulation(string what)
    {
        if (MachineProfile != LiveMachineProfile.Production)
        {
            return;
        }

        throw new InvalidOperationException(
            "This machine declares machineProfile 'Production', where " + what + " is expected to exist. "
            + "It was not found, so this test can prove nothing and refuses to report success. Either the "
            + "machine or the live-test settings have drifted; a machine that genuinely lacks it should "
            + "declare machineProfile 'Portable' and filter out the tests whose Requires names "
            + "what it does not have. A TEST GUEST, that is: the maintainer's workstation stays 'Production', "
            + "which is read-only for live tests (Q74) - never re-declare it to get past this.");
    }

    /// <summary>
    /// True where a person may be using this machine while the live tests run: on a
    /// <see cref="LiveMachineProfile.Production"/> profile alone. Nobody uses a test machine during a run, and a value
    /// nobody has classified says no too, because a test that stops where this is false fails instead of standing
    /// aside.
    /// </summary>
    [JsonIgnore]
    public bool AUserMayBeAtTheKeyboard => MachineProfile == LiveMachineProfile.Production;

    /// <summary>
    /// For a test that stopped to protect a person: returns where <see cref="AUserMayBeAtTheKeyboard"/>, so that the
    /// caller can stand aside and say so, and throws everywhere else. Nobody is at a test machine's keyboard during a
    /// run, so something else is holding Outlook there, and a green result would hide it.
    /// </summary>
    /// <param name="what">What the test saw that made it stop, and what that means on such a machine.</param>
    public void RequireAUserMayBePresent(string what)
    {
        if (AUserMayBeAtTheKeyboard)
        {
            return;
        }

        throw new InvalidOperationException(
            "This machine declares machineProfile '" + MachineProfile + "', where nobody uses the machine while the "
            + "live tier runs - yet " + what + " A test stands aside for a person only on a 'Production' profile; "
            + "on this one the same state means something other than a person is holding Outlook, so the test "
            + "FAILS instead of skipping (Q101).");
    }

    public string Describe()
    {
        return "machineProfile=" + MachineProfile
            + ", writes=" + (RefusesEveryWrite
                ? "NONE (read-only machine)"
                : LiveWriteAccess.ArmsRecipientAllowlist(MachineProfile)
                    ? "hub only, recipients the hub only, run marker " + LiveRunMarker.Current
                    : "hub allowlist")
            + ", stores=" + ExpectedStoreDisplayNames.Count
            + ", indexed=" + (IndexedStoreDisplayNames == null
                ? "as-watched(" + ExpectedStoreDisplayNames.Count + ")"
                : IndexedStoreDisplayNames.Count.ToString(System.Globalization.CultureInfo.InvariantCulture))
            + ", delegateStores=" + ExpectedDelegateStoreDisplayNames.Count
            + ", bystanders=" + BystanderStoreDisplayNames.Count
            + ", probeTerm=" + (string.IsNullOrWhiteSpace(ProbeTerm) ? "none" : "set")
            + ", subjectOnlyProbe=" + (SubjectOnlyProbe == null ? "none" : "set")
            + ", corpus=" + (Corpus == null ? "none" : Corpus.CorpusId)
            + ", mailSink=" + (MailSink == null
                ? "none (real transport)"
                : MailSink.SubmitHost + ":" + MailSink.SubmitPort);
    }
}

/// <summary>
/// Where to find real mail, in a store that does not change much, that has the probe term in its subject (and sender
/// address) but not in its body: what an unqualified <c>CONTAINS('term')</c> on the index never matches. It stands in
/// the gitignored settings file because store, folder and term together identify real mail; the tests print only counts
/// and times.
/// </summary>
public sealed class SubjectOnlyProbeSettings
{
    public string StoreDisplayName { get; set; } = string.Empty;

    public string FolderPath { get; set; } = string.Empty;

    /// <summary>A term present in every member's subject and in no member's body.</summary>
    public string SubjectTerm { get; set; } = string.Empty;

    /// <summary>Sender-address fragment selecting exactly the same population (the independent expectation).</summary>
    public string SenderFragment { get; set; } = string.Empty;

    /// <summary>True when all four coordinates are present. A block with three of them is a typo, not a choice.</summary>
    public bool IsComplete =>
        !string.IsNullOrWhiteSpace(StoreDisplayName)
        && !string.IsNullOrWhiteSpace(FolderPath)
        && !string.IsNullOrWhiteSpace(SubjectTerm)
        && !string.IsNullOrWhiteSpace(SenderFragment);
}

/// <summary>
/// Where to find a delegate folder that the index shows at the top while Outlook has it inside another folder. Without
/// the handling of that shape no hit in such a subfolder can be opened. It stands in the gitignored settings file; the
/// tests write nothing, and print only counts, yes or no, and paths of their own making.
/// </summary>
public sealed class DelegateNestedFolderProbeSettings
{
    public string StoreDisplayName { get; set; } = string.Empty;

    /// <summary>The flat leaf name the index serves (and the COM folder's own name).</summary>
    public string FolderName { get; set; } = string.Empty;

    /// <summary>The COM parent path the index drops (proves the folder really is nested).</summary>
    public string ComParentPath { get; set; } = string.Empty;
}

/// <summary>
/// Shared state of the tests that read the index and Outlook directly: one index service, the index scopes of the
/// stores, one Outlook session (it may start Outlook and never stops it), one walk of the whole hub, and the StoreIDs
/// learned from hits that were opened and checked.
/// </summary>
public sealed class LivePhase1Fixture : IDisposable
{
    private readonly ComGateway _outlook;
    private readonly Lazy<IReadOnlyList<ComStoreInfo>> _comStores;
    private readonly Lazy<IReadOnlyList<ComWalkedItem>> _testHubWalk;

    public LivePhase1Fixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process, and EnsureBaseline
        // also checks the corpus, the mail sink and the Outbox; a fixture that checked those itself would leave them
        // unchecked in every run that does not use it.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = IndexSearchService.CreateDefault(out string providerReport);
        ProviderReport = providerReport;

        // An unordered sample of the index can hold no row at all of a small store, or of a large one. LiveIndexScopes
        // then looks by address and in the index's own list of stores. Only for the indexed stores: a watched store
        // that the settings do not call indexed has nothing here to be found.
        List<StoreScopeInfo> scopes = Service.DiscoverStoreScopes(LiveIndexScopes.SampleSize).ToList();
        IReadOnlyList<StoreScopeInfo> sample = scopes.ToList();
        foreach (string expected in Settings.IndexedStores)
        {
            if (scopes.Any(s => string.Equals(s.StoreDisplayName, expected, StringComparison.OrdinalIgnoreCase)))
            {
                continue;
            }

            StoreScopeInfo? targeted = LiveIndexScopes.Find(Service, expected, sample);
            if (targeted != null)
            {
                scopes.Add(targeted);
            }
        }

        StoreScopes = scopes;

        _outlook = new ComGateway();
        _comStores = new Lazy<IReadOnlyList<ComStoreInfo>>(
            () => Session.GetStores(),
            LazyThreadSafetyMode.ExecutionAndPublication);
        _testHubWalk = new Lazy<IReadOnlyList<ComWalkedItem>>(
            () => Session.WalkStoreMailItems(Settings.TestHubStoreDisplayName),
            LazyThreadSafetyMode.ExecutionAndPublication);
    }

    /// <summary>
    /// The index scope on which every time limit of the index tests is measured: that of the largest indexed store
    /// (<see cref="LiveLatencyTarget"/>). On the hub, which holds a few dozen items on a guest, no query could fail a
    /// limit of two seconds.
    /// </summary>
    public StoreScopeInfo LargestIndexedScope => GetScope(LiveLatencyTarget.Measure(Settings).Largest);

    public LiveTestSettings Settings { get; }

    public IndexSearchService Service { get; }

    public string ProviderReport { get; }

    public IReadOnlyList<StoreScopeInfo> StoreScopes { get; }

    /// <summary>Store UID in hex to StoreID, learned from hits that were opened and checked.</summary>
    public ConcurrentDictionary<string, string> UidToStoreId { get; } = new(StringComparer.OrdinalIgnoreCase);

    /// <summary>A COM session of the tests' own; connected anew once Outlook went away.</summary>
    public OutlookComSession Session => _outlook.GetOrConnect();

    public IReadOnlyList<ComStoreInfo> ComStores => _comStores.Value;

    /// <summary>Every item of the hub, walked over COM: what the index's answers are checked against.</summary>
    public IReadOnlyList<ComWalkedItem> TestHubWalk => _testHubWalk.Value;

    public StoreScopeInfo GetScope(string storeDisplayName)
    {
        return StoreScopes.FirstOrDefault(s =>
                string.Equals(s.StoreDisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase))
            ?? throw new InvalidOperationException(
                $"Store '{storeDisplayName}' not found among {StoreScopes.Count} discovered index scopes "
                + $"({string.Join(", ", StoreScopes.Select(s => s.StoreDisplayName))}) - not in the 2000-row sample, "
                + "not by mail addressed to it, and not as the one root of that name with anything indexed below it.");
    }

    public string GetComStoreId(string storeDisplayName)
    {
        return ComStores.FirstOrDefault(s =>
                string.Equals(s.DisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase))?.StoreId
            ?? throw new InvalidOperationException(
                $"Store '{storeDisplayName}' not found among {ComStores.Count} COM stores.");
    }

    public void Dispose()
    {
        try
        {
            DisposeCore();
        }
        finally
        {
            // Outside the teardown, so that a failing teardown cannot skip the tripwire. Whether the run is verified
            // here depends on the filter, which LiveTierRunPlan knows.
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Phase1);
        }
    }

    private void DisposeCore()
    {
        // Lets go of the COM references only: Outlook keeps running.
        _outlook.Dispose();
    }
}

[CollectionDefinition(LiveCollections.Phase1)]
public sealed class LivePhase1Collection : ICollectionFixture<LivePhase1Fixture>
{
}
