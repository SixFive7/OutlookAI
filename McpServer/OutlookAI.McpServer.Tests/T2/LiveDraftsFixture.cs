// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using Microsoft.Win32;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the live tests of drafts and signatures: the MailService under test, a COM session of the tests' own
/// (it opens saved drafts again and closes the tests' windows), and the run's marker. At the end the run's tagged items
/// in the hub are deleted once more.
/// </summary>
public sealed class LiveDraftsFixture : IDisposable
{
    private readonly ComGateway _outlook;

    public LiveDraftsFixture()
    {
        Settings = LiveTestSettings.Load();

        // No live test runs without the count tripwire's baseline. It is taken once per process.
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Service = LiveMailServices.CreateDefault();
        RunMarker = LiveRunMarker.ForFixture("draft");
        _outlook = new ComGateway();

        // Tests here make signatures and change defaults, so the person's own signature files, and every signature
        // setting in the registry (defaults, folder, policies, default profile), are recorded first. Without that
        // record no test here runs.
        SignatureSnapshot = SignatureDirectorySnapshot.Capture();
        SignatureRegistry = SignatureRegistrySnapshot.Capture();
    }

    /// <summary>The signature folder before the tests: real signatures must stay the same, byte for byte.</summary>
    public SignatureDirectorySnapshot SignatureSnapshot { get; }

    /// <summary>Every signature setting in the registry before the tests: put back, or the run fails.</summary>
    public SignatureRegistrySnapshot SignatureRegistry { get; }

    public LiveTestSettings Settings { get; }

    public MailService Service { get; }

    /// <summary>
    /// This run's own marker. The subject of every item a test makes carries the tag and this; both are needed to
    /// delete one.
    /// </summary>
    public string RunMarker { get; }

    /// <summary>
    /// The tests' own COM session: it checks what was saved and closes windows; connected anew once Outlook went away.
    /// </summary>
    public OutlookComSession VerifySession => _outlook.GetOrConnect();

    /// <summary>
    /// The accounts besides the hub's in which an identity test may make a draft, announced on the way out, and refused
    /// when there are none.
    /// <para>
    /// They come from the write guard itself. Worked out from the settings in a second place, the list would hold a
    /// store the guard refuses - every declared bystander is such a configured account - and the test would throw
    /// halfway through.
    /// </para>
    /// <para>
    /// The callers are <c>foreach</c> loops whose whole body is the test, so an empty list asserts nothing and passes.
    /// That is why the list cannot be had without a place to report to and a name for what will not run: see
    /// <see cref="IdentityDraftCoverage"/>.
    /// </para>
    /// </summary>
    public IReadOnlyList<string> IdentityAccounts(Action<string> report, string whatWouldNotRun)
    {
        return IdentityDraftCoverage.AccountsToDraftIn(Settings, report, whatWouldNotRun);
    }

    public string TaggedSubject(string label)
    {
        return LiveOutlookTestMailer.TaggedSubject(RunMarker, label);
    }

    public string GetStoreId(string storeDisplayName) => LiveIds.StoreIdOf(VerifySession, storeDisplayName);

    /// <summary>The mail with this subject once it is in the hub's Inbox (<see cref="LiveInboxArrival"/>).</summary>
    public ComMailBrief WaitForInboxArrival(string subject, DateTime sentUtc) =>
        LiveInboxArrival.WaitFor(VerifySession, Settings.TestHubStoreDisplayName, subject, sentUtc);

    /// <summary>The draft's mail facts, or the test fails saying why they could not be read.</summary>
    public ComDraftInfo RequireMailInfo(string entryId, string? storeId)
    {
        ComDraftInfo? info = VerifySession.TryGetMailInfo(entryId, storeId, out string? error);
        Assert.True(info != null, $"mail info unavailable: {error ?? "unknown"}");
        return info!;
    }

    /// <summary>
    /// The HTML body of a draft in the hub, or in <paramref name="store"/>, or the test fails saying why it could not be read.
    /// Between the product's calls on a draft: <see cref="LiveDraftChecks.RequireHtmlBodyThroughTheProduct"/>.
    /// </summary>
    public string RequireHtmlBody(string entryId, string? store = null)
    {
        string? html = VerifySession.TryGetHtmlBody(entryId, GetStoreId(store ?? Settings.TestHubStoreDisplayName), out string? error);
        Assert.True(!string.IsNullOrEmpty(html), $"draft HTML unavailable: {error ?? "empty"}");
        return html!;
    }

    // ------------------------------------------------------------------ the hub account's default signatures

    /// <summary>
    /// The hub account's entry in <paramref name="profile"/>'s signature registry. It throws when that profile's account list
    /// has no hub: every test that asks runs only where the hub is a mail account (<c>Requires=MailAccount</c>).
    /// </summary>
    public ProfileAccountEntry HubSignatureRow(string profile)
    {
        return SignatureRowOf(profile, Settings.TestHubStoreDisplayName)
            ?? throw new InvalidOperationException("The hub account is not in the running profile's account list, so it has no default signatures to read or set.");
    }

    /// <summary>One account's entry in <paramref name="profile"/>'s signature registry, or null when that profile's account list has no such account. Read-only.</summary>
    internal static ProfileAccountEntry? SignatureRowOf(string profile, string account)
    {
        return new SignatureDefaults(WindowsRegistry.Live).ReadAccounts().FirstOrDefault(r =>
            ProfileAccountEntries.ProfileEquals(r.ProfileName, profile) && ProfileAccountEntries.AddressEquals(r.Address, account));
    }

    /// <summary>Sets one of an account's defaults (<paramref name="scope"/>: new, reply or both) through manage_signature.</summary>
    public void SetDefaultSignature(string name, string profile, string account, string scope)
    {
        Service.ManageSignature(new ManageSignatureRequest
        {
            Action = "set_default",
            Name = name,
            DefaultForProfile = profile,
            DefaultForAccount = account,
            DefaultForScope = scope,
        });
    }

    /// <summary>The entry's two default values exactly as they stand (kind and data, or absent), for a test to put back.</summary>
    internal static RawRegistryValues CaptureDefaults(ProfileAccountEntry row)
    {
        return RawRegistryValues.Capture(row.Key, SignatureDefaults.NewSignatureValueName, SignatureDefaults.ReplyForwardSignatureValueName);
    }

    /// <summary>Fails unless the product reads the entry's defaults as it did before the test.</summary>
    public static void AssertDefaultsAre(ProfileAccountEntry before)
    {
        ProfileAccountEntry? now = new SignatureDefaults(WindowsRegistry.Live).ReadAccounts()
            .FirstOrDefault(r => ProfileAccountEntries.KeyEquals(r.Key, before.Key));
        Assert.Equal(before.NewSignature, now?.NewSignature);
        Assert.Equal(before.ReplyForwardSignature, now?.ReplyForwardSignature);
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
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Drafts);
        }
    }

    private void DisposeCore()
    {
        try
        {
            // What a test of this run may have left in the hub: by tag and marker, both.
            LiveOutlookTestMailer.DeleteTaggedArtifacts(Settings.TestHubStoreDisplayName, RunMarker);
        }
        catch (Exception)
        {
            // Each test deletes and checks its own; the end of the run sweeps again and fails on what is left.
        }

        // Lets go of the COM references only: Outlook keeps running.
        _outlook.Dispose();

        Service.Dispose();

        // After everything else the person's own signatures must be the same byte for byte - only the
        // OutlookAI-McpTest-* ones may have come and gone - and every signature setting as it was. Either throws and
        // fails the run; the registry is checked even when the files are not.
        try
        {
            SignatureSnapshot.VerifyRealSignaturesUntouched();
        }
        finally
        {
            SignatureRegistry.VerifySettingsUntouched();
        }
    }
}

[CollectionDefinition(LiveCollections.Drafts)]
public sealed class LiveDraftsCollection : ICollectionFixture<LiveDraftsFixture>
{
}

/// <summary>
/// How many accounts the identity tests can check on this machine: which configured primary stores the write guard lets
/// a draft into, which it does not, and whether any is left.
/// <para>
/// Two live tests are one <c>foreach</c> over that list:
/// <c>LiveDraftTests.IdentityDrafts_BusinessAccounts_RightStore_NeverDisplayed_DeletedImmediately</c> and
/// <c>LiveDraftOptionsTests.NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature</c>. A machine whose other
/// stores are all declared bystanders - which is what keeps tests out of the measurement corpus - has an empty list,
/// and both tests would pass without having checked anything.
/// </para>
/// <para>
/// So an empty list gets a <c>PROVED NOTHING:</c> line, which nobody can take for a pass, and a refusal on a Production
/// profile (<see cref="LiveTestSettings.RequireProductionPopulation"/>). It does not fail on a test machine: that the
/// machine has no second account is a fact about the machine. When only some of the accounts may be drafted in, the
/// tests did check something, and the coverage line says PARTIAL.
/// </para>
/// <para>
/// Names in, text out, without COM and without a settings file, so that T1 can hold every branch.
/// </para>
/// </summary>
public static class IdentityDraftCoverage
{
    /// <summary>
    /// What a Production profile is told it is missing. The refusal puts it in "...where &lt;this&gt; is expected to
    /// exist", and T1 looks for it.
    /// </summary>
    public const string Population = "a business account the identity tests may create a draft in";

    /// <summary>
    /// The identity accounts, with the coverage line reported first, and an empty list refused (Production) or declared
    /// (every other profile).
    /// </summary>
    /// <returns>The stores to draft in; empty only after the log says so.</returns>
    public static IReadOnlyList<string> AccountsToDraftIn(
        LiveTestSettings settings, Action<string> report, string whatWouldNotRun)
    {
        ArgumentNullException.ThrowIfNull(settings);
        ArgumentNullException.ThrowIfNull(report);

        IdentityDraftCoverageReport coverage = Assess(settings);
        report(coverage.Describe());
        if (coverage.ProvesNothing)
        {
            settings.RequireProductionPopulation(Population);
            report(coverage.ProvedNothing(whatWouldNotRun));
        }

        return coverage.Accounts;
    }

    public static IdentityDraftCoverageReport Assess(LiveTestSettings settings)
    {
        ArgumentNullException.ThrowIfNull(settings);
        return Assess(settings.ExpectedStoreDisplayNames, LiveStoreWriteGuard.Build(settings));
    }

    /// <summary>
    /// Assesses the identity coverage of <paramref name="candidateStores"/> under <paramref name="allowlist"/>. What is
    /// granted is <see cref="StoreWriteAllowlist.IdentityAccountsAmong"/> itself: a second way to work out where a test
    /// may draft could send one into a store it may not write to.
    /// </summary>
    public static IdentityDraftCoverageReport Assess(
        IEnumerable<string>? candidateStores, StoreWriteAllowlist allowlist)
    {
        ArgumentNullException.ThrowIfNull(allowlist);

        IReadOnlyList<string> accounts = allowlist.IdentityAccountsAmong(candidateStores);
        HashSet<string> granted = new(accounts, StringComparer.OrdinalIgnoreCase);
        HashSet<string> seen = new(StringComparer.OrdinalIgnoreCase);
        List<string> withheld = new();
        foreach (string store in candidateStores ?? [])
        {
            if (string.IsNullOrWhiteSpace(store) || allowlist.IsHub(store)
                || granted.Contains(store) || !seen.Add(store))
            {
                continue;
            }

            withheld.Add(store);
        }

        return new IdentityDraftCoverageReport(allowlist, accounts, withheld);
    }
}

/// <summary>
/// How much of the identity tests this machine can run: see <see cref="IdentityDraftCoverage"/>.
/// </summary>
public sealed class IdentityDraftCoverageReport
{
    private readonly StoreWriteAllowlist _allowlist;

    internal IdentityDraftCoverageReport(
        StoreWriteAllowlist allowlist, IReadOnlyList<string> accounts, IReadOnlyList<string> withheld)
    {
        _allowlist = allowlist;
        Accounts = accounts;
        Withheld = withheld;
    }

    public IReadOnlyList<string> Accounts { get; }

    /// <summary>
    /// The configured primary stores besides the hub that the allowlist refuses a draft: declared bystanders and the
    /// like. Reported, because "one account" and "three accounts, two of them off limits" look the same in a count of
    /// drafts.
    /// </summary>
    public IReadOnlyList<string> Withheld { get; }

    public int NonHubStoreCount => Accounts.Count + Withheld.Count;

    public bool ProvesNothing => Accounts.Count == 0;

    public bool Partial => Accounts.Count > 0 && Withheld.Count > 0;

    /// <summary>
    /// The coverage line, printed in every run, so that the log says how many accounts a passing identity test visited.
    /// </summary>
    public string Describe()
    {
        string line = "identity coverage: " + Accounts.Count + " of " + NonHubStoreCount
            + " non-hub store(s) the write allowlist grants an identity draft in";
        if (Withheld.Count == 0)
        {
            return line;
        }

        return line + "; " + Withheld.Count + " withheld (" + ExplainWithheld() + ")"
            + (Partial ? " - PARTIAL: this test exercises the granted ones only" : string.Empty);
    }

    /// <summary>
    /// The line a run prints when there was no account: what did not run, why not, and what a green result then means.
    /// </summary>
    public string ProvedNothing(string whatWouldNotRun)
    {
        return "PROVED NOTHING: " + whatWouldNotRun + " iterated nothing - the write allowlist "
            + "grants an identity draft in none of this machine's " + NonHubStoreCount
            + " non-hub store(s)"
            + (Withheld.Count == 0
                ? ", because it declares none besides the hub"
                : " (" + ExplainWithheld() + ")")
            + ". Nothing about the identity path was verified here, so a green result on this "
            + "machine says only that there was no account to verify it in. To exercise it, give "
            + "this machine a second mail account and leave it out of 'bystanderStoreDisplayNames'.";
    }

    /// <summary>Each store that was refused, with the reason.</summary>
    private string ExplainWithheld()
    {
        return string.Join(
            ", ",
            Withheld.Select(s => "'" + s + "' "
                + (_allowlist.IsBystander(s) ? "declared BYSTANDER" : "not granted a draft")));
    }
}

/// <summary>
/// What the machine's signature settings are, for log lines: names only, no content. Read through list_signatures, so
/// as the product reads them: the folder Outlook uses, and the defaults of the profile Outlook is running, else of the
/// default profile.
/// </summary>
internal static class SignatureConfigProbe
{
    public static IReadOnlyList<string> SignatureFileBaseNames(SignaturesOutcome listing)
    {
        return listing.Signatures.Select(s => s.Name).ToList();
    }

    /// <summary>The account's (new, reply/forward) defaults in the running profile, else the default one, and which profile that was.</summary>
    public static (string? NewSignature, string? ReplySignature, string? Profile) AssignedSignatures(SignaturesOutcome listing, string accountSmtp)
    {
        SignatureProfileView? profile = listing.Profiles.FirstOrDefault(p => p.Running == true)
            ?? listing.Profiles.FirstOrDefault(p => p.Default == true);
        SignatureAccountView? row = profile?.Accounts.FirstOrDefault(a => ProfileAccountEntries.AddressEquals(a.Account, accountSmtp));
        return (row?.NewMessage, row?.ReplyForward, profile?.Name);
    }
}
