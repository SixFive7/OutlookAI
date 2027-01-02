// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using Microsoft.Win32;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Whether the person's own search box in Outlook asks the server or the index on this PC: show_search_results gives advice on
/// it, and outlook_health reports it as <c>tuning.uiSearchBackend</c>. Both are tried with both values of the person's
/// <c>DisableServerAssistedSearch</c>, a value OutlookAI sets itself. The test puts back what was there. Should that fail, the
/// add-in writes its value again when Outlook starts. The window shows a search in the test mailbox for a word that no mail has,
/// so no mail is ever on the screen.
/// <para>
/// A value set by policy goes before the person's own, so with one the test cannot try both. It then fails on a Production profile
/// and prints <c>PROVED NOTHING:</c> on a Portable one.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase3)]
[Trait("Category", "Live")]
public sealed class LiveUiSearchBackendTests
{
    /// <summary>What the test needs, as the failure on a Production profile names it.</summary>
    internal const string UserHiveInControlPopulation =
        "a user-hive DisableServerAssistedSearch that no policy-hive value overrides";

    /// <summary>What somebody who reads a PROVED NOTHING line of this test can do about it.</summary>
    internal const string UserHiveInControlRemedy =
        "A DisableServerAssistedSearch value under the Outlook Search key in the POLICY hive "
        + "(HKCU\\Software\\Policies\\Microsoft\\Office\\<version>\\Outlook\\Search) is authoritative over the user-hive "
        + "value this test flips, so the flip cannot reach both states. Nothing in the add-in writes it: find what did "
        + "(Group Policy, a setup script) and remove it, or run on a machine without it.";

    private const string NoMatchQuery = "OutlookAiMcpNoSuchTerm7391";

    private readonly LivePhase3Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveUiSearchBackendTests(LivePhase3Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "AddInRegistry")]
    public void FlippingUserHiveValue_DrivesAdviceAndHealthField_BothStates()
    {
        // The user-hive flip only controls the EFFECTIVE state while no policy-hive
        // value exists (policy is authoritative by design). A policy value used to turn this
        // into a SKIP line and a green result; it is the Q57 pattern now (Q101): a refusal on a
        // Production profile, a PROVED NOTHING line on a Portable one.
        int? policyValue = HealthReporting.OutlookSearchKeys.ByPolicy((key, name) => ReadDword(key), AddInServerContract.DisableServerAssistedSearchValueName);
        if (policyValue.HasValue)
        {
            _output.WriteLine($"policy-hive DisableServerAssistedSearch={policyValue} is set and overrides the user hive.");
        }

        IReadOnlyList<string> flippable = LivePopulationCoverage.Require(
            _fixture.Settings,
            policyValue.HasValue ? Array.Empty<string>() : new[] { HealthReporting.OutlookSearchKeys.User },
            UserHiveInControlPopulation,
            "the two-state user-hive flip",
            UserHiveInControlRemedy,
            _output.WriteLine);
        if (flippable.Count == 0)
        {
            return;
        }

        // The test mailbox first, so that the window that shows the search has no mail of another mailbox in it.
        _fixture.Service.GotoFolder(storeId: LiveIds.StoreId(_fixture.Service, _fixture.Settings.TestHubStoreDisplayName));

        int? original = ReadDword(HealthReporting.OutlookSearchKeys.User);
        RawRegistryValues userHive = RawRegistryValues.Capture(
            HealthReporting.OutlookSearchKeys.User, AddInServerContract.DisableServerAssistedSearchValueName);
        _output.WriteLine($"original user-hive DisableServerAssistedSearch: {(original.HasValue ? original.Value.ToString() : "(absent)")}");
        try
        {
            // 0: Outlook asks the server, so there is advice.
            WriteDword(HealthReporting.OutlookSearchKeys.User, 0);
            Assert.Equal(
                HealthReporting.UiSearchBackendServerAssisted,
                HealthReporting.ReadUiSearchBackendFromRegistry());

            ShowSearchResultsOutcome shownServerAssisted = _fixture.Service.ShowSearchResults(
                NoMatchQuery, "current_folder", storeId: LiveIds.StoreId(_fixture.Service, _fixture.Settings.TestHubStoreDisplayName));
            Assert.True(shownServerAssisted.Displayed);
            Assert.NotNull(shownServerAssisted.Advice);
            string note = Assert.Single(shownServerAssisted.Advice!);
            Assert.Equal(MailService.ServerAssistedUiSearchAdvice, note);

            HealthOutcome healthServerAssisted = _fixture.Service.Health();
            Assert.Equal("server-assisted", healthServerAssisted.Tuning.UiSearchBackend);
            _output.WriteLine("state server-assisted: advice present (exact wording) + health uiSearchBackend=server-assisted");

            _fixture.VerifySession.TryClearSearch(out _);

            // 1: Outlook asks the index on this PC, so there is none.
            WriteDword(HealthReporting.OutlookSearchKeys.User, 1);
            Assert.Equal(
                HealthReporting.UiSearchBackendLocal,
                HealthReporting.ReadUiSearchBackendFromRegistry());

            ShowSearchResultsOutcome shownLocal = _fixture.Service.ShowSearchResults(
                NoMatchQuery, "current_folder", storeId: LiveIds.StoreId(_fixture.Service, _fixture.Settings.TestHubStoreDisplayName));
            Assert.True(shownLocal.Displayed);
            Assert.Null(shownLocal.Advice);

            HealthOutcome healthLocal = _fixture.Service.Health();
            Assert.Equal("local", healthLocal.Tuning.UiSearchBackend);
            _output.WriteLine("state local: no advice + health uiSearchBackend=local");
        }
        finally
        {
            userHive.Restore();
            _fixture.VerifySession.TryClearSearch(out _);
            _output.WriteLine($"restored user-hive DisableServerAssistedSearch to {(original.HasValue ? original.Value.ToString() : "(absent)")}");
        }
    }

    private static int? ReadDword(string keyPath) =>
        RawRegistryValues.Read(keyPath, AddInServerContract.DisableServerAssistedSearchValueName) as int?;

    private static void WriteDword(string keyPath, int value) =>
        RawRegistryValues.Write(keyPath, AddInServerContract.DisableServerAssistedSearchValueName, value, RegistryValueKind.DWord);
}
