// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds that a live test which finds nothing to test says so. A test that prints a line and returns counts as passed,
/// so a run that checked nothing would read like one that checked everything.
/// <para>
/// A test that misses what it needs asks <see cref="LivePopulationCoverage.Require"/>: it refuses on a Production
/// profile and prints a <c>PROVED NOTHING:</c> line on a Portable one. A test that stops to protect a person asks
/// <see cref="LivePopulationCoverage.StandAsideForAUser"/>: it skips with a line on Production, where somebody may be at
/// the keyboard, and fails everywhere else. An Outbox that is not known to be empty fails on every profile.
/// </para>
/// <para>
/// The live tests do not run here. What a pure function decides is run here, with the live tests' own strings. That the
/// live tests call it is read out of their source, with the exact number of guards in each method, so one guard taken
/// out fails a test here.
/// </para>
/// <para>
/// Made-up names throughout. Nothing touches Outlook, a mailbox or this machine's settings file.
/// </para>
/// </summary>
public sealed class LiveEarlyReturnGuardTests
{
    /// <summary>
    /// A guard call: the shared helper, the one for a person's protection, or the bare check of the Production profile.
    /// </summary>
    private static readonly Regex GuardCall = new(
        @"\bLivePopulationCoverage\.Require\(|\bLivePopulationCoverage\.StandAsideForAUser\(|\bRequireProductionPopulation\(",
        RegexOptions.CultureInvariant);

    /// <summary>
    /// Every live test class this file reads for guards. A bare name is under <c>T2/</c>; the stdio
    /// tier's classes carry their folder.
    /// </summary>
    public static IEnumerable<object[]> GuardedClasses()
    {
        yield return new object[] { "LiveStaleIndexRowTests" };
        yield return new object[] { "LiveDisconnectRecoveryTests" };
        yield return new object[] { "LiveUiSearchBackendTests" };
        yield return new object[] { "LiveHeadlessGuaranteeTests" };
        yield return new object[] { "T3/OutlookAvailabilityLiveTests" };
        yield return new object[] { "T3/ComHostSupervisionLiveTests" };
    }

    /// <summary>A test method's signature line; the name is the group.</summary>
    private static readonly Regex TestSignature = new(
        @"^    public (?:void|async Task) (?<name>\w+)\(", RegexOptions.CultureInvariant);

    /// <summary>A bare <c>return;</c> on its own line, with or without a comment after it.</summary>
    private static readonly Regex EarlyReturnLine = new(@"^\s*return;\s*(?://.*)?$", RegexOptions.CultureInvariant);

    private static bool IsEarlyReturn(string line)
    {
        return EarlyReturnLine.IsMatch(line);
    }

    [Theory]
    [InlineData("            return;", true)]
    [InlineData("            return; // Outlook was healthy here; nothing transient to assert.", true)]
    [InlineData("            return;   //no space", true)]
    [InlineData("            return state;", false)]
    [InlineData("            // return;", false)]
    [InlineData("            returned = true;", false)]
    public void TheEarlyReturnReaderSeesTheCommentedFormToo(string line, bool isReturn)
    {
        // The checks of the order in the sources rest on this reader. One that matched nothing would let them all pass.
        Assert.Equal(isReturn, IsEarlyReturn(line));
    }

    // ================================ the nested folder of a shared mailbox, with the live test's own decision

    /// <summary>
    /// The guard fires when no match lies inside another folder, and only then. Each case is <c>|</c>-separated matches
    /// of <c>/</c>-separated folder names; empty is no match.
    /// </summary>
    [Theory]
    [InlineData("", 0)]
    [InlineData("Invoices", 0)]
    [InlineData("Invoices|Invoices", 0)]
    [InlineData("Archive/Invoices", 1)]
    [InlineData("Invoices|Archive/Invoices", 1)]
    [InlineData("Archive/Invoices|Team/2026/Invoices", 2)]
    public void TheNestedPathGuardFiresExactlyWhereTheOldSkipDid(string shape, int nested)
    {
        IReadOnlyList<IReadOnlyList<string>> matches = shape.Length == 0
            ? Array.Empty<IReadOnlyList<string>>()
            : shape.Split('|').Select(m => (IReadOnlyList<string>)m.Split('/')).ToList();

        // Nothing found, or only folders at the top of the tree: nothing the live test could check.
        bool oldSkip = matches.Count == 0 || matches.All(m => m.Count <= 1);

        IReadOnlyList<IReadOnlyList<string>> found = LiveStaleIndexRowTests.NestedPaths(matches);
        Assert.Equal(nested, found.Count);
        Assert.Equal(oldSkip, found.Count == 0);
    }

    [Fact]
    public void ATreeListingNothingNestedSaysSoOnPortable_AndRefusesOnProduction()
    {
        IReadOnlyList<IReadOnlyList<string>> topLevelOnly = LiveStaleIndexRowTests.NestedPaths(
            new[] { (IReadOnlyList<string>)new[] { "Invoices" } });

        List<string> portable = new();
        _ = LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable), topLevelOnly,
            LiveStaleIndexRowTests.NestedPathPopulation, "the delegate leaf-name locator assertion",
            LiveStaleIndexRowTests.NestedPathRemedy, portable.Add);
        string line = Assert.Single(portable, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
        Assert.Contains("the delegate leaf-name locator assertion iterated nothing", line, StringComparison.Ordinal);
        Assert.Contains("lazily", line, StringComparison.Ordinal);
        Assert.Contains("delegateNestedFolderProbe", line, StringComparison.Ordinal);

        List<string> production = new();
        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => LivePopulationCoverage.Require(
                HubOnlyLiveSettings.For(LiveMachineProfile.Production), topLevelOnly,
                LiveStaleIndexRowTests.NestedPathPopulation, "the delegate leaf-name locator assertion",
                LiveStaleIndexRowTests.NestedPathRemedy, production.Add));
        Assert.Contains(LiveStaleIndexRowTests.NestedPathPopulation, refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(production, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    [Fact]
    public void NestedPathsRefusesANullListRatherThanReadingItAsEmpty()
    {
        Assert.Throws<ArgumentNullException>(() => LiveStaleIndexRowTests.NestedPaths(null!));
    }

    // ============================================================== the Outbox, on every profile

    [Fact]
    public void AnEmptyOutboxLetsTheScenarioRun()
    {
        Assert.Null(LiveDisconnectRecoveryTests.OutboxRefusal(0));
    }

    [Theory]
    [InlineData(1)]
    [InlineData(5532)]
    public void AnOutboxHoldingMailFailsTheTest_NamingTheCountAndBothKindsOfMachine(int queued)
    {
        string? refusal = LiveDisconnectRecoveryTests.OutboxRefusal(queued);

        Assert.NotNull(refusal);
        Assert.Contains("holds " + queued.ToString(CultureInfo.InvariantCulture) + " item(s)", refusal, StringComparison.Ordinal);
        Assert.Contains("proved nothing about disconnect recovery", refusal, StringComparison.Ordinal);
        Assert.Contains("fails on every machine profile", refusal, StringComparison.Ordinal);
        Assert.Contains("On a test guest", refusal, StringComparison.Ordinal);
        Assert.Contains("On a working profile", refusal, StringComparison.Ordinal);

        // It is the failure message, so nothing in it may read as a pass.
        Assert.DoesNotContain("SKIP", refusal, StringComparison.Ordinal);
        Assert.DoesNotContain("PROVED NOTHING", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void AnUnreadableOutboxCountFailsTheSameWay()
    {
        // -1 is what CountOutboxItems answers when it could not count. Not known counts as not empty, as in
        // LiveMailSink.EnsureOutboxDrained.
        string? refusal = LiveDisconnectRecoveryTests.OutboxRefusal(-1);

        Assert.NotNull(refusal);
        Assert.Contains("could not be read", refusal, StringComparison.Ordinal);
        Assert.Contains("fails on every machine profile", refusal, StringComparison.Ordinal);
    }

    [Fact]
    public void TheOutboxBranchFailsTheTest_AndIsNotGatedOnTheProfile()
    {
        string source = SourceText.LiveSource("LiveDisconnectRecoveryTests");

        // From the count of the Outbox to the first look at Outlook's windows, which comes straight after the two counts.
        // Both marks are code, not comments.
        int count = source.IndexOf("CountOutboxItems()", StringComparison.Ordinal);
        int close = source.IndexOf(WindowsBaseline, StringComparison.Ordinal);
        Assert.True(count >= 0 && close > count, "the Outbox branch of LiveDisconnectRecoveryTests was not found");
        string branch = source.Substring(count, close - count);

        Assert.Contains("OutboxRefusal(outboxItems)", branch, StringComparison.Ordinal);
        Assert.Contains("Assert.Fail(outboxRefusal)", branch, StringComparison.Ordinal);

        // Neither a skip nor a split by profile: either would let a Portable run pass here.
        Assert.DoesNotContain("return;", branch, StringComparison.Ordinal);
        Assert.DoesNotContain("SKIP", branch, StringComparison.Ordinal);
        Assert.DoesNotContain("RequireProductionPopulation", branch, StringComparison.Ordinal);
        Assert.DoesNotContain("LivePopulationCoverage", branch, StringComparison.Ordinal);
    }

    // ======================================== the guards, read out of the sources

    /// <summary>
    /// The exact number of guards in each of these tests, so that one taken out fails. The test of the shared mailbox has
    /// three: its probe can be missing from the settings, its folder can be on the server alone, and the folder tree can
    /// leave it out.
    /// </summary>
    [Theory]
    [InlineData("LiveStaleIndexRowTests", "DelegateHitsInANestedFolder_AreReadable_ViaTheFlatLeafName", 3)]
    [InlineData("T3/OutlookAvailabilityLiveTests", "ATransientOutlookState_AnswersFastAndCarriesRetryGuidance", 1)]
    [InlineData("T3/ComHostSupervisionLiveTests", "NoComHostSurvivesTheServer", 1)]
    [InlineData("LiveUiSearchBackendTests", "FlippingUserHiveValue_DrivesAdviceAndHealthField_BothStates", 1)]
    [InlineData("LiveHeadlessGuaranteeTests", "NonShowMeOperations_NeverCreateAnOutlookWindow", 2)]
    [InlineData("LiveDisconnectRecoveryTests", "OutlookExit_ReleasesHeldRefsInBackground_HealthProbes_GatewayReattaches", 5)]
    public void EachGuardedTestKeepsEveryOneOfItsGuards(string type, string method, int guards)
    {
        string[] body = TestMethodBody(type, method);

        int found = body.Count(l => GuardCall.IsMatch(l));
        Assert.True(
            found == guards,
            $"{type} {method} holds {found} guard call(s) where Q76/Q101 put {guards}. A guard removed is a test "
            + "that can pass having proved nothing again; one added belongs in this table.");
    }

    [Theory]
    [MemberData(nameof(GuardedClasses))]
    public void NoEarlyReturnInTheseClassesComesBeforeItsGuard(string type)
    {
        string[] lines = SourceLines(type);
        List<string> problems = new();
        foreach (string method in TestMethodNames(lines))
        {
            string[] body = TestMethodBody(type, method);
            int guardsSoFar = 0;
            int returnsSoFar = 0;
            for (int i = 0; i < body.Length; i++)
            {
                if (GuardCall.IsMatch(body[i]))
                {
                    guardsSoFar++;
                }

                if (!IsEarlyReturn(body[i]))
                {
                    continue;
                }

                // The k-th early return needs k guards before it. With fewer, a test returns without a word.
                returnsSoFar++;
                if (guardsSoFar < returnsSoFar)
                {
                    problems.Add($"{method}: early return #{returnsSoFar} follows only {guardsSoFar} guard(s)");
                }
            }
        }

        Assert.True(problems.Count == 0, type + ": " + string.Join("; ", problems));
    }

    [Fact]
    public void ABareProductionCheckIsAlwaysFollowedByItsAnnouncement()
    {
        // RequireProductionPopulation throws on Production and does NOTHING on Portable, so on its
        // own it is exactly the silent green this file exists to stop. Wherever a test calls it
        // directly, a PROVED NOTHING line has to come before the return it guards.
        foreach (string type in GuardedClasses().Select(row => (string)row[0]))
        {
            string[] lines = SourceLines(type);
            foreach (string method in TestMethodNames(lines))
            {
                string[] body = TestMethodBody(type, method);
                for (int i = 0; i < body.Length; i++)
                {
                    if (!body[i].Contains("RequireProductionPopulation(", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    int next = Array.FindIndex(body, i, IsEarlyReturn);
                    Assert.True(next > i, $"{type} {method}: a bare RequireProductionPopulation with no return after it");
                    string between = string.Join("\n", body, i, next - i);
                    Assert.True(
                        between.Contains("\"PROVED NOTHING:", StringComparison.Ordinal),
                        $"{type} {method}: RequireProductionPopulation returns without a PROVED NOTHING line");
                }
            }
        }
    }

    [Fact]
    public void TheDelegateGuardIsFedTheNestedPaths()
    {
        // The live test hands the helper the decision that the tests above run, not one of its own.
        string delegateTest = string.Join(
            "\n", TestMethodBody("LiveStaleIndexRowTests", "DelegateHitsInANestedFolder_AreReadable_ViaTheFlatLeafName"));
        Assert.Contains("NestedPaths(matches)", delegateTest, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("LiveStaleIndexRowTests", "the locator assertion is skipped this run")]
    [InlineData("LiveDisconnectRecoveryTests", "Outbox item(s) (or count unavailable) - not closing anything")]
    [InlineData("T3/OutlookAvailabilityLiveTests", "Outlook was healthy here; nothing transient to assert")]
    [InlineData("T3/OutlookAvailabilityLiveTests", "No index on this machine; the freshness contract does not apply")]
    [InlineData("T3/ComHostSupervisionLiveTests", "is all this run can honestly prove")]
    [InlineData("LiveUiSearchBackendTests", "SKIP: policy-hive DisableServerAssistedSearch=")]
    [InlineData("LiveHeadlessGuaranteeTests", "read/thread delta checks skipped this run")]
    [InlineData("LiveDisconnectRecoveryTests", "SKIP: Outlook windows exist and the user was active")]
    [InlineData("LiveDisconnectRecoveryTests", "open Inspector window(s) (possible unsent compose) - not closing anything")]
    [InlineData("LiveDisconnectRecoveryTests", "SKIP: a window appeared during re-autostart")]
    [InlineData("LiveDisconnectRecoveryTests", "SKIP: expected exactly our window before close")]
    [InlineData("LiveDisconnectRecoveryTests", "SKIP(3b)")]
    public void TheLinesThatUsedToStandInForAResultAreGone(string type, string oldLine)
    {
        // Each of these was printed immediately before a green return, and was the whole of what
        // the run said about a test that had asserted nothing.
        Assert.DoesNotContain(oldLine, SourceText.LiveSource(type), StringComparison.Ordinal);
    }

    // ============================ what the live tests hand over, through the real helper

    /// <summary>
    /// What the live tests hand to <see cref="LivePopulationCoverage.Require"/>: what they look for, what does not run
    /// without it, the remedy, and one phrase the remedy must keep.
    /// </summary>
    public static IEnumerable<object[]> Q101Populations()
    {
        yield return new object[]
        {
            OutlookAvailabilityLiveTests.TransientStatePopulation, "the retry-guidance check",
            OutlookAvailabilityLiveTests.TransientStateRemedy, "while it is not responding",
        };
        yield return new object[]
        {
            ComHostSupervisionLiveTests.ComHostPopulation, "the check that the COM host dies with its server",
            ComHostSupervisionLiveTests.ComHostRemedy, "start Outlook before the run",
        };
        yield return new object[]
        {
            LiveUiSearchBackendTests.UserHiveInControlPopulation, "the two-state user-hive flip",
            LiveUiSearchBackendTests.UserHiveInControlRemedy, "POLICY hive",
        };
        yield return new object[]
        {
            LiveHeadlessGuaranteeTests.OpenableHubHitPopulation, "the read and thread window-delta checks",
            LiveHeadlessGuaranteeTests.OpenableHubHitRemedy, "Reset-HubPopulation.ps1",
        };
        yield return new object[]
        {
            LiveHeadlessGuaranteeTests.ConversationPopulation, "the thread window-delta check",
            LiveHeadlessGuaranteeTests.ConversationRemedy, "conversation",
        };
    }

    [Theory]
    [MemberData(nameof(Q101Populations))]
    public void AQ101PopulationThatIsMissingSaysSoOnPortable_NamingWhatDidNotRunAndTheRemedy(
        string population, string whatWouldNotRun, string remedy, string remedyMustSay)
    {
        List<string> lines = new();

        IReadOnlyList<string> found = LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(LiveMachineProfile.Portable), Array.Empty<string>(), population, whatWouldNotRun, remedy, lines.Add);

        Assert.Empty(found);
        string provedNothing = Assert.Single(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
        Assert.Contains(whatWouldNotRun + " iterated nothing", provedNothing, StringComparison.Ordinal);
        Assert.Contains(population, provedNothing, StringComparison.Ordinal);
        Assert.Contains(remedyMustSay, provedNothing, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(Q101Populations))]
    public void AQ101PopulationThatIsMissingRefusesOnProduction_BeforeAnnouncingAnything(
        string population, string whatWouldNotRun, string remedy, string remedyMustSay)
    {
        _ = remedyMustSay;
        List<string> lines = new();

        InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
            () => LivePopulationCoverage.Require(
                HubOnlyLiveSettings.For(LiveMachineProfile.Production), Array.Empty<string>(), population, whatWouldNotRun, remedy, lines.Add));

        Assert.Contains(population, refusal.Message, StringComparison.Ordinal);
        Assert.DoesNotContain(lines, l => l.StartsWith("PROVED NOTHING:", StringComparison.Ordinal));
    }

    /// <summary>
    /// Each live guard is handed its own strings and not a neighbour's, so the two tests above run what a live run
    /// prints.
    /// </summary>
    [Theory]
    [InlineData("T3/OutlookAvailabilityLiveTests", "ATransientOutlookState_AnswersFastAndCarriesRetryGuidance",
        "TransientStatePopulation,", "TransientStateRemedy,", "\"the retry-guidance check\"")]
    [InlineData("T3/ComHostSupervisionLiveTests", "NoComHostSurvivesTheServer",
        "ComHostPopulation,", "ComHostRemedy,", "\"the check that the COM host dies with its server\"")]
    [InlineData("LiveUiSearchBackendTests", "FlippingUserHiveValue_DrivesAdviceAndHealthField_BothStates",
        "UserHiveInControlPopulation,", "UserHiveInControlRemedy,", "\"the two-state user-hive flip\"")]
    [InlineData("LiveHeadlessGuaranteeTests", "NonShowMeOperations_NeverCreateAnOutlookWindow",
        "OpenableHubHitPopulation,", "OpenableHubHitRemedy,", "\"the read and thread window-delta checks\"")]
    [InlineData("LiveHeadlessGuaranteeTests", "NonShowMeOperations_NeverCreateAnOutlookWindow",
        "ConversationPopulation,", "ConversationRemedy,", "\"the thread window-delta check\"")]
    public void EachQ101GuardIsFedItsOwnStrings(
        string type, string method, string population, string remedy, string whatWouldNotRun)
    {
        string body = string.Join("\n", TestMethodBody(type, method));

        Assert.Contains(population, body, StringComparison.Ordinal);
        Assert.Contains(remedy, body, StringComparison.Ordinal);
        Assert.Contains(whatWouldNotRun, body, StringComparison.Ordinal);
    }

    [Fact]
    public void TheThreadCheckRunsOnlyBehindBothItsGuards()
    {
        // Line 83's silent skip, stated as the shape that replaced it: the thread call sits inside
        // the conversation guard, which sits inside the openable-hit guard - so neither check can be
        // skipped without its PROVED NOTHING line or its Production refusal coming first.
        string[] body = TestMethodBody("LiveHeadlessGuaranteeTests", "NonShowMeOperations_NeverCreateAnOutlookWindow");
        int hitGuard = Array.FindIndex(body, l => l.Contains("OpenableHubHitPopulation,", StringComparison.Ordinal));
        int conversationGuard = Array.FindIndex(body, l => l.Contains("ConversationPopulation,", StringComparison.Ordinal));
        int thread = Array.FindIndex(body, l => l.Contains("service.Thread(", StringComparison.Ordinal));

        Assert.True(hitGuard >= 0 && conversationGuard > hitGuard && thread > conversationGuard,
            $"expected the hit guard, then the conversation guard, then the thread call; found lines {hitGuard}, {conversationGuard}, {thread}");
        Assert.Single(body, l => l.Contains("service.Thread(", StringComparison.Ordinal));
        Assert.DoesNotContain(body, l => l.Contains("read.ConversationId != null", StringComparison.Ordinal));
    }

    // ========================================= an error of search is no pass

    [Fact]
    public void ASearchThatNeitherAnsweredNorWasRefused_Fails()
    {
        // The live test may leave no way out: no early return, and an error other than a refusal is a failure
        // (question 260). Until then an index out of reach was let through, because a search failed there.
        string[] body = TestMethodBody("T3/OutlookAvailabilityLiveTests", "SearchAnswersOrIsRefused_AndNeverAnythingElse");
        string joined = string.Join("\n", body);
        Assert.DoesNotContain(body, IsEarlyReturn);
        Assert.Contains("TryGetProperty(\"error\", out JsonElement error)", joined, StringComparison.Ordinal);
        Assert.Contains("Assert.Equal(\"SearchRefused\", error.GetProperty(\"type\").GetString())", joined, StringComparison.Ordinal);
    }

    // ================================ a stop that protects a person skips only where a person may be

    /// <summary>
    /// The stops of <c>LiveDisconnectRecoveryTests</c> that protect a person: what the test says it saw, what did not
    /// run, and what the same sight means where nobody is.
    /// </summary>
    public static IEnumerable<object[]> UserProtectionStops()
    {
        yield return new object[]
        {
            "2 Inspector window(s) are open (possibly an unsent compose)",
            LiveDisconnectRecoveryTests.Scenario, LiveDisconnectRecoveryTests.OpenInspectorOnAnUnattendedMachine,
        };
        yield return new object[]
        {
            "Outlook windows are open and the user was active 12 s ago",
            LiveDisconnectRecoveryTests.Scenario, LiveDisconnectRecoveryTests.RecentInputOnAnUnattendedMachine,
        };
        yield return new object[]
        {
            "1 Outlook window(s) appeared while Outlook re-autostarted headless",
            LiveDisconnectRecoveryTests.Scenario, LiveDisconnectRecoveryTests.WindowDuringRestartOnAnUnattendedMachine,
        };
        yield return new object[]
        {
            "2 Outlook windows were visible where only the one this test opened should be (ours has been closed)",
            LiveDisconnectRecoveryTests.Scenario, LiveDisconnectRecoveryTests.ExtraWindowOnAnUnattendedMachine,
        };
        yield return new object[]
        {
            "a real OutlookAISetup mutex is already held (an add-in install or update is running)",
            "the refused-search check (3b), which has to hold that mutex itself",
            LiveDisconnectRecoveryTests.InstallerMutexOnAnUnattendedMachine,
        };
    }

    [Theory]
    [MemberData(nameof(UserProtectionStops))]
    public void AUserProtectionStopSkipsWithOneLine_WhereAUserMayBeAtTheKeyboard(
        string observed, string whatDidNotRun, string onAnUnattendedMachine)
    {
        List<string> lines = new();

        LivePopulationCoverage.StandAsideForAUser(
            HubOnlyLiveSettings.For(LiveMachineProfile.Production), observed, whatDidNotRun, onAnUnattendedMachine, lines.Add);

        string line = Assert.Single(lines);
        Assert.StartsWith("SKIP (user protection): ", line, StringComparison.Ordinal);
        Assert.Contains(observed, line, StringComparison.Ordinal);
        Assert.Contains(whatDidNotRun + " did not run", line, StringComparison.Ordinal);
        Assert.Contains("machineProfile=Production", line, StringComparison.Ordinal);
        Assert.DoesNotContain("PROVED NOTHING", line, StringComparison.Ordinal);
    }

    [Theory]
    [MemberData(nameof(UserProtectionStops))]
    public void AUserProtectionStopFails_WhereNobodyShouldBe_BeforeSayingAnything(
        string observed, string whatDidNotRun, string onAnUnattendedMachine)
    {
        foreach (LiveMachineProfile unattended in new[] { LiveMachineProfile.Portable, (LiveMachineProfile)93 })
        {
            List<string> lines = new();

            InvalidOperationException refusal = Assert.Throws<InvalidOperationException>(
                () => LivePopulationCoverage.StandAsideForAUser(
                    HubOnlyLiveSettings.For(unattended), observed, whatDidNotRun, onAnUnattendedMachine, lines.Add));

            // Nothing that could read as an acceptable skip is said before the failure.
            Assert.Empty(lines);
            Assert.Contains(observed, refusal.Message, StringComparison.Ordinal);
            Assert.Contains(whatDidNotRun + " did not run", refusal.Message, StringComparison.Ordinal);
            Assert.Contains(onAnUnattendedMachine, refusal.Message, StringComparison.Ordinal);
            Assert.Contains("FAILS instead of skipping", refusal.Message, StringComparison.Ordinal);
        }
    }

    [Fact]
    public void OnlyAProductionProfileMayHaveAUserAtTheKeyboard()
    {
        // Any other value, also one added to LiveMachineProfile later, gets the louder answer: a failure.
        foreach (LiveMachineProfile profile in Enum.GetValues<LiveMachineProfile>())
        {
            Assert.Equal(profile == LiveMachineProfile.Production, HubOnlyLiveSettings.For(profile).AUserMayBeAtTheKeyboard);
        }

        Assert.False(HubOnlyLiveSettings.For((LiveMachineProfile)93).AUserMayBeAtTheKeyboard);
    }

    [Theory]
    [InlineData("", "the scenario", "why")]
    [InlineData("seen", " ", "why")]
    [InlineData("seen", "the scenario", "")]
    public void AUserProtectionStopMustSayWhatItSawWhatDidNotRunAndWhatItMeans(
        string observed, string whatDidNotRun, string onAnUnattendedMachine)
    {
        foreach (LiveMachineProfile profile in new[] { LiveMachineProfile.Production, LiveMachineProfile.Portable })
        {
            Assert.Throws<ArgumentException>(() => LivePopulationCoverage.StandAsideForAUser(
                HubOnlyLiveSettings.For(profile), observed, whatDidNotRun, onAnUnattendedMachine, _ => { }));
        }
    }

    [Fact]
    public void EveryUserProtectionStopInTheDisconnectTestGoesThroughTheInverse()
    {
        // Five stops, each through the shared helper, and no SKIP line of the test's own.
        string[] body = TestMethodBody(
            "LiveDisconnectRecoveryTests", "OutlookExit_ReleasesHeldRefsInBackground_HealthProbes_GatewayReattaches");

        Assert.Equal(5, body.Count(l => l.Contains("LivePopulationCoverage.StandAsideForAUser(", StringComparison.Ordinal)));

        // Nothing this test needs is a property of the machine, so it has no population guard.
        Assert.DoesNotContain(body, l => l.Contains("LivePopulationCoverage.Require(", StringComparison.Ordinal));
        Assert.DoesNotContain(body, l => l.Contains("\"SKIP", StringComparison.Ordinal) || l.Contains("$\"SKIP", StringComparison.Ordinal));
        foreach (string meaning in new[]
                 {
                     "OpenInspectorOnAnUnattendedMachine,", "RecentInputOnAnUnattendedMachine,",
                     "WindowDuringRestartOnAnUnattendedMachine,", "ExtraWindowOnAnUnattendedMachine,",
                     "InstallerMutexOnAnUnattendedMachine,",
                 })
        {
            Assert.Single(body, l => l.Contains(meaning, StringComparison.Ordinal));
        }

        // The test's own window is closed before the stop for a second one, so a failure on a guest leaves no window
        // behind.
        int close = Array.FindIndex(body, l => l.Contains("WindowProbe.PostClose(ourWindow);", StringComparison.Ordinal));
        int extraWindowStop = Array.FindIndex(body, l => l.Contains("ExtraWindowOnAnUnattendedMachine,", StringComparison.Ordinal));
        Assert.True(close >= 0 && close < extraWindowStop, "our window must be closed before the extra-window stop can fail");
    }

    // ========================================= the counts come before the look at the windows

    [Fact]
    public void TheInspectorAndOutboxCountsAreTakenBeforeTheTestLooksAtWindows()
    {
        string[] body = TestMethodBody(
            "LiveDisconnectRecoveryTests", "OutlookExit_ReleasesHeldRefsInBackground_HealthProbes_GatewayReattaches");

        int inspectors = Assert.Single(Enumerable.Range(0, body.Length), i => body[i].Contains("GetOpenInspectors()", StringComparison.Ordinal));
        int outbox = Assert.Single(Enumerable.Range(0, body.Length), i => body[i].Contains("CountOutboxItems()", StringComparison.Ordinal));
        int baseline = Assert.Single(Enumerable.Range(0, body.Length), i => body[i].Contains(WindowsBaseline, StringComparison.Ordinal));
        int branch = Assert.Single(Enumerable.Range(0, body.Length), i => body[i].Contains("if (baselineWindows.Count > 0)", StringComparison.Ordinal));

        // Once each, and both before the look at the windows: the test makes Outlook exit whether or not a window is
        // open, and an unsent compose or a queued mail has to be seen before that.
        Assert.True(inspectors < baseline && outbox < baseline && baseline < branch,
            $"expected both counts before the windows baseline; found inspectors at {inspectors}, outbox at {outbox}, "
            + $"baseline at {baseline}, branch at {branch}");

        // Each at the method's own indentation: inside no block, and behind no condition on the same line.
        Assert.Equal("        IReadOnlyList<ComInspectorInfo> inspectors = clock.Step(", body[inspectors - 2]);
        Assert.Equal("        int outboxItems = clock.Step(", body[outbox - 2]);

        int inspectorStop = Array.FindIndex(body, l => l.Contains("OpenInspectorOnAnUnattendedMachine,", StringComparison.Ordinal));
        Assert.True(inspectorStop > inspectors && inspectorStop < outbox, "the Inspector stop must sit between the two counts");
    }

    // ======================================== the wait for the shared mailbox's folder tree

    [Fact]
    public void ATreeThatListsTheFolderNestedAtOnceCostsNoWait()
    {
        FakeClock clock = new();

        NestedListingWait listing = LiveStaleIndexRowTests.WaitForNestedListing(
            Walks(Paths("Archive/Invoices")), Budget, Poll, () => clock.Now, clock.Sleep);

        Assert.Equal(1, listing.Walks);
        Assert.Empty(clock.Slept);
        Assert.Single(LiveStaleIndexRowTests.NestedPaths(listing.Matches));
    }

    [Fact]
    public void ATreeThatCatchesUpIsWaitedFor_AndATopLevelMatchDoesNotEndTheWait()
    {
        FakeClock clock = new();

        NestedListingWait listing = LiveStaleIndexRowTests.WaitForNestedListing(
            Walks(Paths(""), Paths("Invoices"), Paths("Invoices|Archive/Invoices")), Budget, Poll, () => clock.Now, clock.Sleep);

        Assert.Equal(3, listing.Walks);
        Assert.Equal(new[] { Poll, Poll }, clock.Slept);
        Assert.Single(LiveStaleIndexRowTests.NestedPaths(listing.Matches));
    }

    [Fact]
    public void ATreeThatNeverListsItStopsAtTheBound_AndTheRefusalStillFires()
    {
        FakeClock clock = new();

        NestedListingWait listing = LiveStaleIndexRowTests.WaitForNestedListing(
            Walks(Paths("Invoices")), Budget, Poll, () => clock.Now, clock.Sleep);

        // A walk at 0, 15, ..., 300 s: 21 walks, exactly the budget slept, never more than one gap at a time.
        Assert.Equal(21, listing.Walks);
        Assert.Equal(Budget, clock.Slept.Aggregate(TimeSpan.Zero, (sum, s) => sum + s));
        Assert.All(clock.Slept, s => Assert.True(s <= Poll));
        Assert.Equal(Budget, listing.Waited);

        // What it hands on is still empty, so the refusal on Production still comes.
        IReadOnlyList<IReadOnlyList<string>> nested = LiveStaleIndexRowTests.NestedPaths(listing.Matches);
        Assert.Throws<InvalidOperationException>(() => LivePopulationCoverage.Require(
            HubOnlyLiveSettings.For(LiveMachineProfile.Production), nested, LiveStaleIndexRowTests.NestedPathPopulation,
            "the delegate leaf-name locator assertion", LiveStaleIndexRowTests.NestedPathRemedy, _ => { }));
    }

    [Fact]
    public void TheWaitNeverSleepsPastItsBudget_AndWalksOnceMoreAtTheEnd()
    {
        FakeClock clock = new();

        NestedListingWait listing = LiveStaleIndexRowTests.WaitForNestedListing(
            Walks(Paths("")), TimeSpan.FromSeconds(20), Poll, () => clock.Now, clock.Sleep);

        Assert.Equal(new[] { Poll, TimeSpan.FromSeconds(5) }, clock.Slept);
        Assert.Equal(3, listing.Walks);
    }

    [Fact]
    public void AWalkSlowerThanTheWholeBudgetIsNotRepeated()
    {
        FakeClock clock = new();
        int calls = 0;

        NestedListingWait listing = LiveStaleIndexRowTests.WaitForNestedListing(
            () =>
            {
                calls++;
                Assert.True(calls < 1000, "the delegate-tree wait walked a thousand times - its bound is gone");
                clock.Now += TimeSpan.FromSeconds(400);
                return Paths("");
            },
            Budget, Poll, () => clock.Now, clock.Sleep);

        Assert.Equal(1, listing.Walks);
        Assert.Empty(clock.Slept);
    }

    [Fact]
    public void TheBoundIsTheOneDocumented()
    {
        // Exchange can list a shared mailbox's folders minutes late, so a Production run waits this long before it
        // refuses. Docs/magic-numbers.md names the same values.
        Assert.Equal(300, LiveStaleIndexRowTests.NestedListingWaitSeconds);
        Assert.Equal(15, LiveStaleIndexRowTests.NestedListingPollSeconds);
        Assert.True(LiveStaleIndexRowTests.NestedListingPollSeconds < LiveStaleIndexRowTests.NestedListingWaitSeconds);
        Assert.Throws<ArgumentOutOfRangeException>(() => LiveStaleIndexRowTests.WaitForNestedListing(
            Walks(Paths("")), Budget, TimeSpan.Zero, () => TimeSpan.Zero, _ => { }));
    }

    [Fact]
    public void TheDelegateTestWalksTheTreeOnlyThroughTheWait_BeforeItCanRefuse()
    {
        string[] body = TestMethodBody("LiveStaleIndexRowTests", "DelegateHitsInANestedFolder_AreReadable_ViaTheFlatLeafName");
        string joined = string.Join("\n", body);

        // The live test hands the wait its own bound, its own clock and a real sleep.
        Assert.Contains("LiveWaitBudget wait = LiveWaitBudget.OfSeconds(NestedListingWaitSeconds);", joined, StringComparison.Ordinal);
        Assert.Contains("            wait.Budget,", body);
        Assert.Contains("            TimeSpan.FromSeconds(NestedListingPollSeconds),", body);
        Assert.Contains("            () => wait.Elapsed,", body);
        Assert.Contains("            Thread.Sleep);", body);
        Assert.Single(body, l => l.Contains("ListFolderPaths(", StringComparison.Ordinal));
        int wait = Array.FindIndex(body, l => l.Contains("WaitForNestedListing(", StringComparison.Ordinal));
        int walk = Array.FindIndex(body, l => l.Contains("ListFolderPaths(", StringComparison.Ordinal));
        int refusal = Array.FindIndex(body, l => l.Contains("NestedPaths(matches)", StringComparison.Ordinal));
        Assert.True(wait >= 0 && walk == wait + 1 && refusal > walk,
            $"expected the only tree walk inside the wait, and the wait before the refusal; found lines {wait}, {walk}, {refusal}");
    }

    /// <summary>The live run's own bound, for the fake-clock tests.</summary>
    private static readonly TimeSpan Budget = TimeSpan.FromSeconds(LiveStaleIndexRowTests.NestedListingWaitSeconds);

    private static readonly TimeSpan Poll = TimeSpan.FromSeconds(LiveStaleIndexRowTests.NestedListingPollSeconds);

    /// <summary>A clock that moves only when the wait sleeps, and remembers every sleep.</summary>
    private sealed class FakeClock
    {
        public TimeSpan Now { get; set; }

        public List<TimeSpan> Slept { get; } = new();

        public void Sleep(TimeSpan duration)
        {
            Slept.Add(duration);
            Now += duration;
        }
    }

    /// <summary>
    /// A walk that answers each listing in turn and then repeats the last one. It refuses a thousandth call, so a wait
    /// without a bound fails here instead of hanging the tests.
    /// </summary>
    private static Func<IReadOnlyList<IReadOnlyList<string>>> Walks(params IReadOnlyList<IReadOnlyList<string>>[] listings)
    {
        int calls = 0;
        return () =>
        {
            calls++;
            Assert.True(calls < 1000, "the delegate-tree wait walked a thousand times - its bound is gone");
            return listings[Math.Min(calls - 1, listings.Length - 1)];
        };
    }

    /// <summary><c>|</c>-separated matches of <c>/</c>-separated folder names, as in the cases above.</summary>
    private static IReadOnlyList<IReadOnlyList<string>> Paths(string shape)
    {
        return shape.Length == 0
            ? Array.Empty<IReadOnlyList<string>>()
            : shape.Split('|').Select(m => (IReadOnlyList<string>)m.Split('/')).ToList();
    }

    // ================================================================================== helpers

    /// <summary>
    /// The line where <c>LiveDisconnectRecoveryTests</c> first looks at Outlook's windows, straight after the two counts.
    /// Code, not a comment.
    /// </summary>
    private const string WindowsBaseline = "IReadOnlyList<IntPtr> baselineWindows = WindowProbe.VisibleOutlookWindows();";

    private static IEnumerable<string> TestMethodNames(string[] lines)
    {
        for (int i = 0; i < lines.Length; i++)
        {
            string attribute = lines[i].Trim();
            if (!string.Equals(attribute, "[Fact]", StringComparison.Ordinal)
                && !attribute.StartsWith("[Theory", StringComparison.Ordinal))
            {
                continue;
            }

            for (int j = i + 1; j < lines.Length; j++)
            {
                Match signature = TestSignature.Match(lines[j]);
                if (signature.Success)
                {
                    yield return signature.Groups["name"].Value;
                    break;
                }
            }
        }
    }

    /// <summary>The lines strictly inside one test method's braces, at the class member indentation.</summary>
    private static string[] TestMethodBody(string type, string method)
    {
        string[] lines = SourceLines(type);
        int signature = Array.FindIndex(lines, l =>
        {
            Match m = TestSignature.Match(l);
            return m.Success && string.Equals(m.Groups["name"].Value, method, StringComparison.Ordinal);
        });
        Assert.True(signature >= 0, method + " was not found in " + type + " - this test has stopped proving anything");
        return SourceText.BodyAfter(lines, signature, "    ", type, method);
    }

    private static string[] SourceLines(string type)
    {
        return SourceText.Lines(SourceText.LiveSource(type));
    }
}
