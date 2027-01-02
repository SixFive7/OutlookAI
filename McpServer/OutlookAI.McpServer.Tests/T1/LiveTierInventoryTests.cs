// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.ComHost.Host;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins the live tier's own inventory, by reflection over this assembly, so the tier cannot
/// be narrowed by accident.
/// <para>
/// <b>The problem these solve.</b> The live tier is excluded from CI, so nothing about it is
/// checked by running it. Two ways it had already gone wrong silently: three live classes
/// belonged to no collection at all and therefore passed through no census, no health
/// preflight and no store-count tripwire; and every live test was selectable only as one
/// undifferentiated <c>Category=Live</c> blob, so moving the runnable ones to a dedicated
/// test machine could only be done by naming them in a filter string that nothing would ever
/// check again.
/// </para>
/// <para>
/// <b>The mechanism: TWO axes, and the second one carries everything.</b> <c>Category=Live</c>
/// says "this test needs a mailbox" - it is the CI gate, and it survives not because of the
/// VM but because CI runs on a GitHub Windows runner with no Outlook at all. <c>Requires</c>
/// says WHAT of a machine the test needs, from a closed vocabulary
/// (<see cref="AllCapabilities"/>), and it is declared <b>per method</b>. Everything else -
/// which bucket a test is in, whether it can leave the maintainer's box - is COMPUTED from
/// that list and never written down twice.
/// </para>
/// <para>
/// <b>Three buckets, computed, not declared.</b> <b>CI</b> = no <c>Category=Live</c>, needs no
/// mailbox. <b>VM</b> = live, and every capability it names is one the dedicated test VM can be
/// given. <b>Production-only</b> = live, and it names something the VM cannot be given - which
/// today is <c>DelegateStore</c> and nothing else: delegate mailboxes are indexed WITHOUT folder
/// nesting, a local PST cannot fake that, and faking it would manufacture confidence in the
/// one area this product has most often been surprised by.
/// </para>
/// <para>
/// <b>There used to be a third axis, <c>LiveTier</c>, and deleting it is the point.</b> It held
/// <c>Portable</c> or <c>ProfileBound</c> and had to agree with <c>Requires</c> by hand - a
/// computed value maintained manually, which is the exact drift this file exists to prevent.
/// Worse, it was paired with CLASS-level <c>Requires</c>, so a class read as the union of
/// everything any one of its methods needed: that is what turned a real floor of six impossible
/// tests into a reported 96. Both are now structurally impossible -
/// <see cref="NoTestDeclaresARetiredTrait"/> refuses the trait and
/// <see cref="EveryLiveTestMethod_NamesItsOwnCapabilities"/> refuses class-level attribution.
/// </para>
/// <para>
/// <b>The stdio tier joined later, with the inverse problem.</b> The live tier's tests
/// announce themselves; the T3 stdio tier's did not. Sixteen files ran under
/// <c>Category!=Live</c> - several named <c>...CiToolShapeTests</c>, i.e. explicitly labelled
/// CI-safe - and eleven of their tests issued a <c>tools/call</c> that attaches to whatever
/// Outlook is on the machine. Because the tool decides that, not the signature, the
/// declaration is a literal handed to <c>McpStdioClient</c> and the pin reads it back out of
/// the compiled IL. See <see cref="EveryStdioTestReachingOutlook_DeclaresIt"/>.
/// </para>
/// <para>
/// These run in CI (they are not <c>Category=Live</c> themselves) and need no Outlook: they
/// read attributes and method bodies, not mailboxes.
/// </para>
/// </summary>
public sealed class LiveTierInventoryTests
{
    /// <summary>
    /// The whole capability vocabulary, in one list, because there is only one axis now.
    /// <para>
    /// A free-text vocabulary drifts into synonyms, and two spellings of one capability make
    /// the filter that excludes it silently incomplete. Every value here is documented in
    /// <c>Docs/live-tier-on-the-vm.md</c>, and <c>Tools/Checks/check-pinned-constants.ps1</c>
    /// fails the build if one of them stops appearing there - the runbook is what a human reads
    /// to decide whether a live test can move to a test machine.
    /// </para>
    /// <para>
    /// Six of these were "production-only" until the test VM's shape was settled: an indexed
    /// corpus store, a dummy mail account, a local SMTP sink that delivers back, three stores,
    /// a configurable small hub and a known population between them cover <c>SearchIndex</c>,
    /// <c>MailAccount</c>, <c>Transport</c>, <c>MultipleStores</c>, <c>SmallHubStore</c> and
    /// <c>ProbePopulation</c>. They are ordinary capabilities now.
    /// </para>
    /// </summary>
    private static readonly string[] AllCapabilities =
    {
        // An Outlook to attach to, and nothing more specific than that. The FLOOR: a live test
        // that needs nothing else still needs this, and says so rather than saying nothing.
        OutlookInstance,

        // An interactive desktop session - Outlook windows and screenshots cannot be driven
        // from session 0. Declared only by tests that PUT SOMETHING ON SCREEN; a test that
        // merely asserts no window appeared does not need one.
        "InteractiveDesktop",

        // The add-in's registry tuning state (the D24 groups), read or flipped.
        "AddInRegistry",

        // Signatures written on the machine stay on it - nothing there roams them into a mailbox. Declared by
        // every test that writes a signature or sets or reads an account's default one; the Exchange VM lacks
        // it, because its Office can roam them (T2/LiveRunFilters.cs, LocalSignatures).
        "LocalSignatures",

        // A populated Windows Search index.
        "SearchIndex",

        // A mail account, as opposed to a bare PST store.
        "MailAccount",

        // Mail that actually goes out and comes back.
        "Transport",

        // More than one store mounted at once.
        "MultipleStores",

        // A SECOND mail account the write allowlist grants an identity draft in - a non-hub
        // primary left out of 'bystanderStoreDisplayNames'. Narrower than MultipleStores on
        // purpose: three stores satisfy that and still leave the identity tests nothing to
        // draft into, which is the documented VM layout and is exactly the state where they
        // used to iterate nothing and report green. Named for the concept the code already
        // carries - StoreWriteAllowlist.IdentityAccountsAmong, IdentityDraftCoverage - because
        // a second spelling of one capability is how this vocabulary drifts.
        "IdentityAccount",

        // A hub store small enough for a paging assertion to mean something.
        "SmallHubStore",

        // A hand-curated population named in the gitignored live-test settings.
        "ProbePopulation",

        // The PST guests' GENERATED test data - the hub population and the corpus a guest is built with:
        // nested folders that hold mail, attachments of every kind, mail over 100 KB, many senders and
        // enough recent mail to sample. Named 2026-10-08, when the Exchange VM's empty test account met the
        // tests that had silently assumed it; that VM builds no population, so its filter leaves them out.
        "GeneratedPopulation",

        // A mailbox in a local .pst data file, whose ids and index names are a data file's - what the
        // PST halves of the decode, store-map and folder-id checks measure. The Exchange VM has none.
        "PstStore",

        // A tagged leftover the maintainer confirmed by its EntryID for removal from a bystander (Q138): the
        // one-off removal needs it, and no derived filter selects it - it runs only when named.
        "ConfirmedLeftover",

        // The Exchange VM's shared-mailbox session: two runs of its own, in two Outlook profiles, for which the live
        // runner makes the second profile and its signature defaults - so no filter of a whole run selects it.
        "SharedMailbox",

        // The two capabilities a dedicated test machine cannot be given - an Exchange profile.
        DelegateStore,
        CachedExchange,
    };

    /// <summary>
    /// The capabilities no PST test guest can be given by configuration - the whole definition of the
    /// Exchange-only bucket, and of the tests the Exchange test VM runs (Q116 (a); until then the
    /// maintainer's read-only workstation ran them). Read from
    /// <see cref="LiveRunFilters.ExchangeOnlyCapabilities"/>, which the run filters are derived from,
    /// so this pin and the filters cannot name different sets.
    /// <para>
    /// Two entries, and both are Exchange. A delegate/shared mailbox is indexed with its folder
    /// hierarchy FLATTENED, which is not a property a local PST can be made to have; and a cached
    /// Exchange mailbox hands out 70-byte Exchange entry ids, which a PST does not (Q74 C1, for the
    /// short-decoded-id check). Simulating either would produce a green test about a shape the real
    /// thing does not have. Every other capability the VM can be built to provide, so a test naming
    /// one of those is a VM test even if it has only ever run on the maintainer's machine.
    /// </para>
    /// </summary>
    private static readonly string[] ProductionOnlyCapabilities = LiveRunFilters.ExchangeOnlyCapabilities.ToArray();

    /// <summary>An Outlook to attach to, and nothing more specific than that.</summary>
    /// <remarks>
    /// It is a VM capability on purpose: any Outlook profile satisfies it, so a test declaring
    /// it stays runnable on the dedicated test VM. A test needing something OF that profile -
    /// a delegate store - names that as well, and is production-only because of it.
    /// </remarks>
    private const string OutlookInstance = "OutlookInstance";

    /// <summary>A delegate/shared mailbox, whose index namespace drops every intermediate folder.</summary>
    private const string DelegateStore = "DelegateStore";

    /// <summary>A cached Exchange mailbox, whose entry ids are Exchange's 70-byte form (Q74 C1).</summary>
    private const string CachedExchange = "CachedExchange";

    /// <summary>The trait names this suite used to carry and must never carry again.</summary>
    private static readonly string[] RetiredTraits = { "LiveTier" };

    /// <summary>The namespace whose classes speak real MCP over stdio to a real server process.</summary>
    private const string StdioTierNamespace = "OutlookAI.McpServer.Tests.T3";

    /// <summary>
    /// The one tool no COM-host fault can neutralise: its report is half COM store probe and half
    /// Windows Search index query, and the index half never goes near the host.
    /// </summary>
    private const string OutlookHealthTool = "outlook_health";

    private readonly ITestOutputHelper _output;

    public LiveTierInventoryTests(ITestOutputHelper output)
    {
        _output = output;
    }

    [Fact]
    public void EveryLiveTestMethod_NamesItsOwnCapabilities()
    {
        // The say-why rule, and the whole reason the axis is worth having. Two halves:
        //
        //  (a) On the METHOD. A class-level Requires reads as the union of everything any one
        //      of its methods needs, so the impossible set inflates with every test added to a
        //      big class - measured: 6 methods genuinely need a delegate mailbox, class-level
        //      attribution reported 23, and the old LiveTier axis built on it reported 96
        //      tests that could not leave this machine.
        //
        //  (b) At least one. "Category=Live with no Requires" is a test that says it needs a
        //      mailbox and refuses to say what for; the floor is OutlookInstance, which costs
        //      one line and makes the claim checkable.
        List<string> problems = new();
        int methods = 0;

        foreach (Type type in LiveTestClasses())
        {
            foreach (string classLevel in TraitValues(type, "Requires"))
            {
                problems.Add(type.Name + ": class-level Requires='" + classLevel
                    + "'. Requires is declared per METHOD - on a class it reads as the union of "
                    + "everything any one test in it needs, which is how the impossible set inflates.");
            }

            foreach (MethodInfo method in TestMethodsOf(type))
            {
                methods++;
                if (MethodTraitValues(method, "Requires").Count == 0)
                {
                    problems.Add(Name(method) + ": Category=Live with no Requires on the method, so "
                        + "nothing says WHAT of a machine it needs. The floor is Requires="
                        + OutlookInstance + ".");
                }
            }
        }

        _output.WriteLine("live test methods: " + methods);
        Assert.Empty(problems);

        // A scan that found nothing reports no problems, which reads exactly like a clean tier.
        Assert.True(methods > 0, "no Category=Live test methods found - this pin is scanning nothing");
    }

    [Fact]
    public void NoTestDeclaresARetiredTrait()
    {
        // LiveTier held Portable/ProfileBound and had to agree with Requires by hand. It was a
        // COMPUTED value maintained manually, so it could disagree, and a test quietly moved
        // from ProfileBound to Portable shrank the impossible set with nothing to notice. The
        // bucket is derived from Requires now (see TheBuckets_AreDerivedFromRequiresAlone), and
        // this refuses the axis rather than trusting a comment to keep it out.
        List<string> problems = new();
        foreach (Type type in TestClasses())
        {
            foreach (string retired in RetiredTraits)
            {
                if (TraitValues(type, retired).Count > 0)
                {
                    problems.Add(type.Name + ": carries the retired trait '" + retired + "'");
                }

                foreach (MethodInfo method in TestMethodsOf(type))
                {
                    if (MethodTraitValues(method, retired).Count > 0)
                    {
                        problems.Add(Name(method) + ": carries the retired trait '" + retired + "'");
                    }
                }
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void EveryRequiresValue_IsInTheVocabulary()
    {
        List<string> problems = new();
        foreach (MethodInfo method in LiveTestMethods())
        {
            foreach (string requirement in TraitValues(method, "Requires").Where(r => !AllCapabilities.Contains(r)))
            {
                problems.Add(Name(method) + ": unknown Requires value '" + requirement + "'");
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void TheProductionOnlyList_IsAProperSubsetOfTheVocabulary()
    {
        // Both ends matter. An entry outside the vocabulary can never match a real trait, so the
        // production-only bucket would silently empty; a list that swallowed the whole vocabulary
        // would put every live test back on one machine. The runbook and
        // check-pinned-constants.ps1 read the vocabulary array, so a value missing from it is
        // also a value no human is told about.
        Assert.NotEmpty(ProductionOnlyCapabilities);
        Assert.All(ProductionOnlyCapabilities, c => Assert.Contains(c, AllCapabilities));
        Assert.True(
            ProductionOnlyCapabilities.Length < AllCapabilities.Length,
            "every capability is production-only, which would mean the VM can run nothing");
    }

    [Fact]
    public void TheGuestFilters_AreDerivedFromTheVocabulary()
    {
        // Literals on purpose: deriving the expected value the same way the code does would pass for
        // any derivation. These are the strings a guest run types (Testbed/README.md section 4c).
        Assert.Equal("Category=Live&Requires!=DelegateStore&Requires!=CachedExchange", LiveRunFilters.Guest);
        Assert.Equal(
            "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex",
            LiveRunFilters.GuestUnindexed);

        // And every name the filters exclude is a real capability, so no exclusion is a typo.
        Assert.Contains(LiveRunFilters.SearchIndex, AllCapabilities);
        Assert.All(LiveRunFilters.ExchangeOnlyCapabilities, c => Assert.Contains(c, AllCapabilities));
    }

    [Fact]
    public void EveryQuotedGuestFilter_IsTheDerivedOne()
    {
        // The guest filter is quoted where people and scripts read it. A copy that still says only
        // Requires!=DelegateStore would schedule the cached-Exchange half of the short-id check on a
        // guest, where it fails by design (Q74 C1) - so no copy may stop short of the derived one.
        string[] quoting =
        {
            "Testbed/README.md",
            "Docs/live-tier-on-the-vm.md",
            "Testbed/guest/Reset-HubPopulation.ps1",
        };

        List<string> problems = new();
        foreach (string file in quoting)
        {
            string text = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), file));
            if (!text.Contains(LiveRunFilters.Guest, StringComparison.Ordinal))
            {
                problems.Add(file + " never quotes the guest filter " + LiveRunFilters.Guest);
            }

            int from = 0;
            const string Head = "Category=Live&Requires!=DelegateStore";
            for (int at = text.IndexOf(Head, from, StringComparison.Ordinal); at >= 0;
                 at = text.IndexOf(Head, from, StringComparison.Ordinal))
            {
                if (string.CompareOrdinal(text, at, LiveRunFilters.Guest, 0, LiveRunFilters.Guest.Length) != 0)
                {
                    problems.Add(file + " quotes a guest filter that stops short of " + LiveRunFilters.Guest
                        + " at offset " + at);
                }

                from = at + Head.Length;
            }
        }

        string script = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "guest", "Reset-HubPopulation.ps1"));
        if (!script.Contains("'" + LiveRunFilters.GuestUnindexed + "'", StringComparison.Ordinal))
        {
            problems.Add("Testbed/guest/Reset-HubPopulation.ps1 does not print the unindexed guest's filter " + LiveRunFilters.GuestUnindexed);
        }

        // The opt-in refusal names the guest run too.
        if (!LiveRunOptIn.DescribeRefusal(LiveRunOptIn.Verdict.Missing, "M", null).Contains(LiveRunFilters.Guest, StringComparison.Ordinal))
        {
            problems.Add("LiveRunOptIn.DescribeRefusal does not quote " + LiveRunFilters.Guest);
        }

        Assert.Empty(problems);
    }

    // ------------------------------------------------------------------ Q74 layer 1: the Writes trait

    [Fact]
    public void TheWritesTrait_HasOneValue_IsDeclaredPerMethod_AndOnlyOnLiveTests()
    {
        // The same discipline as Requires: per METHOD, from a closed vocabulary - here one value - and
        // only where it means something. Whether a carrier really writes nothing is
        // ReadOnlyLiveTestTests' question; this one keeps the trait itself honest.
        List<string> problems = new();
        int carriers = 0;
        foreach (Type type in TestClasses())
        {
            foreach (string classLevel in TraitValues(type, LiveRunFilters.WritesTrait))
            {
                problems.Add(type.Name + ": class-level " + LiveRunFilters.WritesTrait + "='" + classLevel
                    + "'. It is declared per METHOD - a class-level claim would cover a method added later that writes.");
            }

            bool liveClass = TraitValues(type, "Category").Contains("Live");
            foreach (MethodInfo method in TestMethodsOf(type))
            {
                List<string> values = MethodTraitValues(method, LiveRunFilters.WritesTrait);
                if (values.Count == 0)
                {
                    continue;
                }

                carriers++;
                foreach (string value in values.Where(v => !string.Equals(v, LiveRunFilters.WritesNothing, StringComparison.Ordinal)))
                {
                    problems.Add(Name(method) + ": unknown " + LiveRunFilters.WritesTrait + " value '" + value
                        + "' - the one value is '" + LiveRunFilters.WritesNothing + "', and absence means the test may write.");
                }

                if (values.Count > 1)
                {
                    problems.Add(Name(method) + ": declares " + LiveRunFilters.WritesTrait + " " + values.Count + " times");
                }

                if (!liveClass && !MethodTraitValues(method, "Category").Contains("Live"))
                {
                    problems.Add(Name(method) + ": " + LiveRunFilters.WritesTrait + "=" + LiveRunFilters.WritesNothing
                        + " on a test that is not Category=Live, where it selects nothing and means nothing.");
                }
            }
        }

        Assert.Empty(problems);
        Assert.True(carriers > 0, "no test carries " + LiveRunFilters.WritesTrait + " - the Exchange VM's filter would select nothing");
    }

    [Fact]
    public void EveryDelegateStoreTest_DeclaresWritesNothing()
    {
        // A delegate or shared mailbox is READ-ONLY for every test (AGENTS.md, Mailbox Safety rule 3), on
        // every machine, so a test that needs one must declare it writes nothing. Until 2026-10-08 this held
        // for every Exchange-only test, because the Exchange VM was read-only; since its test account became
        // a writable hub (LiveMachineProfile.ExchangeTestAccount) a cached-Exchange test may write - in that
        // account and nowhere else. Control: before Q74 none of the seven carried the trait.
        List<string> problems = new();
        foreach (MethodInfo method in LiveTestMethods())
        {
            bool delegateStore = MethodTraitValues(method, "Requires").Contains(LiveRunFilters.DelegateStore);
            if (delegateStore && !MethodTraitValues(method, LiveRunFilters.WritesTrait).Contains(LiveRunFilters.WritesNothing))
            {
                problems.Add(Name(method) + " (Requires " + LiveRunFilters.DelegateStore + ") does not declare "
                    + LiveRunFilters.WritesTrait + "=" + LiveRunFilters.WritesNothing
                    + ": a delegate or shared mailbox is read-only for every test");
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void EveryTestThatMakesASignature_DeclaresLocalSignatures()
    {
        // TestSignature writes files into the signature folder, and on a machine whose Office roams signatures they would
        // reach the mailbox. Thirteen tests in seven classes made one without saying so until 2026-12-28.
        List<string> problems = new();
        int makers = 0;
        foreach (Type type in LiveTestClasses())
        {
            string source = (type.Namespace!.EndsWith(".T3", StringComparison.Ordinal) ? "T3/" : "T2/") + type.Name;
            string[] lines = SourceText.Lines(SourceText.LiveSource(source));
            foreach (MethodInfo method in TestMethodsOf(type))
            {
                int declaration = Array.FindIndex(lines, l => l.StartsWith("    public ", StringComparison.Ordinal) && l.Contains(" " + method.Name + "(", StringComparison.Ordinal));
                if (declaration < 0
                    || !SourceText.CodeOnly(string.Join("\n", SourceText.BodyAfter(lines, declaration, "    ", source, method.Name))).Contains("TestSignature.Create(", StringComparison.Ordinal))
                {
                    continue;
                }

                makers++;
                if (!MethodTraitValues(method, "Requires").Contains(LiveRunFilters.LocalSignatures))
                {
                    problems.Add(Name(method) + " makes a signature and does not declare Requires=" + LiveRunFilters.LocalSignatures);
                }
            }
        }

        Assert.Empty(problems);
        Assert.True(makers >= 15, "found only " + makers + " tests that make a signature - this pin has stopped proving anything");
    }

    [Fact]
    public void TheExchangeTestAccountFilter_IsDerivedFromTheVocabulary()
    {
        // Literal on purpose. Everything but what the VM lacks: signatures known to stay local (until the
        // roaming measurement, Q147 R1), no delegate store until the shared test mailbox exists (Q109), no
        // identity account (the real mailbox is a bystander), no hand-curated probe population. The add-in
        // it has (Q140 (b), 2026-11-17). And never the one-off removal of a confirmed leftover (Q138).
        Assert.Equal(
            "Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox",
            LiveRunFilters.ExchangeTestAccount);
        Assert.All(LiveRunFilters.ExchangeTestAccountLacks, c => Assert.Contains(c, AllCapabilities));
        Assert.DoesNotContain(LiveRunFilters.CachedExchange, LiveRunFilters.ExchangeTestAccountLacks);
        Assert.DoesNotContain(LiveRunFilters.SearchIndex, LiveRunFilters.ExchangeTestAccountLacks);
        Assert.DoesNotContain(LiveRunFilters.AddInRegistry, LiveRunFilters.ExchangeTestAccountLacks);
    }

    [Fact]
    public void TheConfirmedLeftoverRemoval_IsOneTest_ThatNoDerivedFilterSelects()
    {
        // Q138: the one write a bystander ever gets runs only when named. One method declares the capability;
        // the PST guests leave out CachedExchange, which it also needs; the read-only Exchange filter takes only
        // Writes=Nothing, which it does not carry; and the Exchange VM's write filter, and its narrowing past
        // Office's grace, leave the capability out by name.
        MethodInfo test = Assert.Single(LiveTestMethods(), m => TraitValues(m, "Requires").Contains(LiveRunFilters.ConfirmedLeftover));
        Assert.Equal(typeof(LiveConfirmedLeftoverTests), test.DeclaringType);
        Assert.Contains(LiveRunFilters.CachedExchange, TraitValues(test, "Requires"));
        Assert.DoesNotContain(LiveRunFilters.WritesNothing, TraitValues(test, LiveRunFilters.WritesTrait));

        Assert.Contains("Requires!=" + LiveRunFilters.CachedExchange, LiveRunFilters.Guest, StringComparison.Ordinal);
        Assert.Contains("Requires!=" + LiveRunFilters.CachedExchange, LiveRunFilters.GuestUnindexed, StringComparison.Ordinal);
        Assert.Contains(LiveRunFilters.WritesTrait + "=" + LiveRunFilters.WritesNothing, LiveRunFilters.ExchangeGuest, StringComparison.Ordinal);
        Assert.Contains("Requires!=" + LiveRunFilters.ConfirmedLeftover, LiveRunFilters.ExchangeTestAccount, StringComparison.Ordinal);
        Assert.Contains("Requires!=" + LiveRunFilters.ConfirmedLeftover, LiveRunFilters.ExchangeTestAccountWritesNothing, StringComparison.Ordinal);
    }

    [Fact]
    public void TheSharedMailboxSession_IsTwoTests_ThatOnlyItsOwnTwoFiltersSelect()
    {
        // Literals on purpose: these are what Testbed/host/Invoke-LiveTierOnGuest.ps1 runs. The first run writes in the test
        // account and leaves its mails there; the second runs where every write is refused, with the delegate-store tests.
        Assert.Equal("Category=Live&Requires=SharedMailbox&Requires=Transport", LiveRunFilters.SharedMailboxSeeds);
        Assert.Equal("Category=Live&(Requires=DelegateStore|Requires=SharedMailbox)&Requires!=Transport", LiveRunFilters.SharedMailboxProfile);

        List<MethodInfo> session = LiveTestMethods().Where(m => TraitValues(m, "Requires").Contains(LiveRunFilters.SharedMailbox)).ToList();
        Assert.All(session, m => Assert.Equal(typeof(LiveSharedMailboxTests), m.DeclaringType));
        Assert.Equal(2, session.Count);
        Assert.Single(session, m => TraitValues(m, "Requires").Contains(LiveRunFilters.Transport));

        // No other run takes them: a PST guest leaves out CachedExchange, the read-only Exchange run takes only
        // Writes=Nothing - a compose window is opened, so neither carries it - and the Exchange VM's own leaves them out by name.
        Assert.All(session, m => Assert.Contains(LiveRunFilters.CachedExchange, TraitValues(m, "Requires")));
        Assert.All(session, m => Assert.DoesNotContain(LiveRunFilters.WritesNothing, TraitValues(m, LiveRunFilters.WritesTrait)));
        Assert.Contains("Requires!=" + LiveRunFilters.SharedMailbox, LiveRunFilters.ExchangeTestAccount, StringComparison.Ordinal);

        // And no test that needs somebody else's mailbox sends mail, which would drop it from the second run in silence.
        Assert.DoesNotContain(LiveTestMethods(), m => TraitValues(m, "Requires").Contains(LiveRunFilters.DelegateStore)
            && TraitValues(m, "Requires").Contains(LiveRunFilters.Transport));

        string runner = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "host", "Invoke-LiveTierOnGuest.ps1"));
        Assert.Contains("$FilterSharedMailboxSeeds = '" + LiveRunFilters.SharedMailboxSeeds + "'", runner, StringComparison.Ordinal);
        Assert.Contains("$FilterSharedMailbox = '" + LiveRunFilters.SharedMailboxProfile + "'", runner, StringComparison.Ordinal);
    }

    [Fact]
    public void TheExchangeVmsInterimFilter_IsTheWriteFilterWithWritesNothing()
    {
        // Decision 206 (2026-11-17): while Office on the Exchange VM is past its grace and creates no item, a run
        // there is narrowed to the tests of its own filter that write nothing - with -FilterSuffix '&Writes=Nothing'
        // since the grace was re-armed on 2026-11-18. Literal on purpose, like the filter it narrows.
        Assert.Equal(
            "Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox&Writes=Nothing",
            LiveRunFilters.ExchangeTestAccountWritesNothing);
        Assert.StartsWith(LiveRunFilters.ExchangeTestAccount + "&", LiveRunFilters.ExchangeTestAccountWritesNothing, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryQuotedExchangeTestAccountFilter_IsTheDerivedOne()
    {
        // The places a person reads the Exchange VM's run from, and the runner that types it: the write run,
        // or its writes-nothing narrowing for a VM past Office's grace - and the runner the write run alone,
        // again since decision 206 (a) re-armed that grace on 2026-11-18.
        string[] derived = { LiveRunFilters.ExchangeTestAccount, LiveRunFilters.ExchangeTestAccountWritesNothing };
        List<string> problems = new();
        foreach (string file in new[] { "Testbed/README.md", "Docs/live-tier-on-the-vm.md", "Testbed/host/Invoke-LiveTierOnGuest.ps1" })
        {
            string text = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), file));
            if (!text.Contains(LiveRunFilters.ExchangeTestAccount, StringComparison.Ordinal))
            {
                problems.Add(file + " never quotes the Exchange VM's write-run filter " + LiveRunFilters.ExchangeTestAccount);
            }

            List<string> quotedValues = new();
            foreach (System.Text.RegularExpressions.Match quoted in System.Text.RegularExpressions.Regex.Matches(text, @"Category=Live&Requires!=LocalSignatures[^\s`""']*"))
            {
                quotedValues.Add(quoted.Value);
                if (!derived.Contains(quoted.Value, StringComparer.Ordinal))
                {
                    problems.Add(file + " quotes '" + quoted.Value + "', not the derived " + string.Join(" or ", derived));
                }
            }

            if (file.EndsWith(".ps1", StringComparison.Ordinal) && !quotedValues.SequenceEqual(new[] { LiveRunFilters.ExchangeTestAccount }, StringComparer.Ordinal))
            {
                problems.Add(file + " must type the write-run filter " + LiveRunFilters.ExchangeTestAccount
                    + " and nothing else since decision 206 (a); it quotes " + string.Join(", ", quotedValues));
            }

            // The filter before the add-in was installed there (2026-10-08 to 2026-11-17) started with
            // AddInRegistry; a copy of it is a stale one.
            foreach (System.Text.RegularExpressions.Match stale in System.Text.RegularExpressions.Regex.Matches(text, @"Category=Live&Requires!=AddInRegistry[^\s`""']*"))
            {
                problems.Add(file + " still quotes the Exchange VM's filter from before its add-in, '" + stale.Value + "'");
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void TheExchangeGuestFilter_IsDerivedFromTheVocabulary()
    {
        // Literal on purpose (see TheGuestFilters_AreDerivedFromTheVocabulary). Read-only, cached
        // Exchange, and no delegate store until the shared test mailbox exists (Q109).
        Assert.Equal(
            "Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore",
            LiveRunFilters.ExchangeGuest);
    }

    [Fact]
    public void EveryTraitKeyTheRunFiltersUse_IsCarriedByALiveTest()
    {
        // A key no test carries makes its clause select NOTHING (measured 2026-10-03:
        // `Category=Live&Bogus=Thing` lists no test) - the safe direction, but a filter that has
        // silently become an empty run proves nothing on the machine it is meant for. Every key the
        // derived filters use must therefore be carried by at least one live test.
        HashSet<string> carried = new(
            LiveTestMethods().SelectMany(m => m.GetCustomAttributesData().Concat(m.DeclaringType!.GetCustomAttributesData()))
                .Where(a => a.AttributeType == typeof(TraitAttribute) && a.ConstructorArguments.Count == 2)
                .Select(a => (string)a.ConstructorArguments[0].Value!),
            StringComparer.Ordinal);

        foreach (string filter in new[] { LiveRunFilters.Guest, LiveRunFilters.GuestUnindexed, LiveRunFilters.ExchangeGuest, LiveRunFilters.ExchangeTestAccount, LiveRunFilters.ExchangeTestAccountWritesNothing })
        {
            foreach (string key in System.Text.RegularExpressions.Regex.Matches(filter, @"([A-Za-z]+)!?=").Select(m => m.Groups[1].Value))
            {
                Assert.True(carried.Contains(key), "the run filter " + filter + " uses the trait key '" + key
                    + "', which no live test carries - that clause selects nothing, and the run is empty");
            }
        }
    }

    [Fact]
    public void NoTraitValueAndNoRunFilter_UsesTheWordNone()
    {
        // To the VSTest filter a test that does NOT carry a trait has the value `None` for it (measured
        // 2026-10-03: `Requires=None` lists all 3,144 tests without a Requires, `Bogus=None` every test).
        // A positive clause `Key=None` therefore selects every test that never declared the key - which
        // is how the Writes trait, first spelt `Writes=None`, selected all 128 live tests instead of its
        // 54 carriers until a --list-tests count showed it. Control: with that spelling every assertion
        // below fails.
        Assert.False(
            string.Equals(LiveRunFilters.WritesNothing, "None", StringComparison.OrdinalIgnoreCase),
            "the Writes trait's value is 'None', which VSTest also gives every test that lacks the trait");
        Assert.DoesNotContain(AllCapabilities, c => string.Equals(c, "None", StringComparison.OrdinalIgnoreCase));

        foreach (string filter in new[] { LiveRunFilters.Guest, LiveRunFilters.GuestUnindexed, LiveRunFilters.ExchangeGuest, LiveRunFilters.ExchangeTestAccount, LiveRunFilters.ExchangeTestAccountWritesNothing })
        {
            Assert.False(
                System.Text.RegularExpressions.Regex.IsMatch(filter, @"!?=None\b", System.Text.RegularExpressions.RegexOptions.IgnoreCase),
                "the run filter " + filter + " compares a trait with None, which every test lacking that trait matches");
        }
    }

    [Fact]
    public void EveryQuotedExchangeGuestFilter_IsTheDerivedOne()
    {
        // The two places a person reads the Exchange VM's run from (since Q116 (a); before it, the
        // workstation's). A copy that drifted from the derived string - a key misspelt, a capability
        // dropped - is exactly the hand-kept filter Q74 retired.
        List<string> problems = new();
        foreach (string file in new[] { "Testbed/README.md", "Docs/live-tier-on-the-vm.md" })
        {
            string text = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), file));
            if (!text.Contains(LiveRunFilters.ExchangeGuest, StringComparison.Ordinal))
            {
                problems.Add(file + " never quotes the Exchange VM's filter " + LiveRunFilters.ExchangeGuest);
            }

            foreach (System.Text.RegularExpressions.Match quoted in System.Text.RegularExpressions.Regex.Matches(text, @"Category=Live&Writes=[^\s`""']*"))
            {
                if (!string.Equals(quoted.Value, LiveRunFilters.ExchangeGuest, StringComparison.Ordinal))
                {
                    problems.Add(file + " quotes '" + quoted.Value + "', not the derived " + LiveRunFilters.ExchangeGuest);
                }
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void TheBuckets_AreDerivedFromRequiresAlone()
    {
        // The bucket is a QUESTION asked of Requires, never a value stored beside it. This is
        // the whole replacement for the deleted LiveTier axis: the same classification, computed
        // where it cannot disagree with its own evidence.
        List<string> productionOnly = new();
        int vm = 0;

        foreach (MethodInfo method in LiveTestMethods())
        {
            List<string> requires = MethodTraitValues(method, "Requires");
            string[] blocking = requires.Where(ProductionOnlyCapabilities.Contains).ToArray();
            if (blocking.Length > 0)
            {
                productionOnly.Add(Name(method) + " (" + string.Join(", ", blocking) + ")");
            }
            else
            {
                vm++;
            }
        }

        _output.WriteLine("VM: " + vm + ", production-only: " + productionOnly.Count);
        foreach (string entry in productionOnly.OrderBy(e => e, StringComparer.Ordinal))
        {
            _output.WriteLine("  production-only: " + entry);
        }

        // A tier that has become all-or-nothing is a tier nobody can run anywhere but here, or a
        // classification that has stopped meaning anything. Both are worth a red test.
        Assert.True(vm > 0, "no live test can run on the VM - the VM subset would be empty");
        Assert.True(
            productionOnly.Count > 0,
            "no live test names a production-only capability. Either the delegate-store coverage "
            + "was deleted, or a capability was quietly reclassified as reproducible on the VM.");
    }

    [Fact]
    public void EveryTestClaimingACapability_IsAlsoInTheLiveTier()
    {
        // The reason without the gate is the worst of both: the test says it needs something of
        // the machine's Outlook and a default `Category!=Live` run schedules it anyway.
        List<string> problems = new();
        foreach (Type type in TestClasses())
        {
            bool live = TraitValues(type, "Category").Contains("Live");
            foreach (MethodInfo method in TestMethodsOf(type))
            {
                if (live || TraitValues(method, "Category").Contains("Live"))
                {
                    continue;
                }

                List<string> requires = TraitValues(method, "Requires");
                if (requires.Count > 0)
                {
                    problems.Add(Name(method) + ": Requires=" + string.Join("/", requires)
                        + " without Category=Live, so a default run would still schedule it against "
                        + "whatever Outlook is on the machine");
                }
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void EveryLiveTestClass_SitsInAGuardedCollection()
    {
        // This is the hole three T3 classes fell through: no [Collection] means xunit invents
        // one with no fixture, so the class runs against real mailboxes with no census, no
        // health preflight and no tripwire verification.
        List<string> problems = new();
        foreach (Type type in LiveTestClasses())
        {
            string? collection = Traits.SingleAttributeArgument(type, "CollectionAttribute");
            if (collection == null)
            {
                problems.Add(type.Name + ": no [Collection] - runs outside every live-tier guard");
            }
            else if (!LiveCollections.IsGuarded(collection))
            {
                problems.Add(type.Name + ": collection '" + collection + "' is not in LiveCollections.All");
            }
        }

        Assert.Empty(problems);
    }

    [Fact]
    public void LiveCollections_ListsEveryCollectionThisAssemblyDeclares()
    {
        // The run plan decides where a run gets VERIFIED by asking which collections in the
        // ordered list are guarded. A collection missing from LiveCollections.All is invisible
        // to that question, so a run ending in it would never be verified.
        List<string> declared = typeof(LiveCollections).Assembly.GetTypes()
            .Select(t => Traits.SingleAttributeArgument(t, "CollectionDefinitionAttribute"))
            .Where(name => name != null)
            .Select(name => name!)
            .OrderBy(name => name, StringComparer.Ordinal)
            .ToList();

        Assert.Equal(
            LiveCollections.All.OrderBy(name => name, StringComparer.Ordinal).ToList(),
            declared);
    }

    [Fact]
    public void EveryStdioTestReachingOutlook_DeclaresIt()
    {
        // The T3 tier talks to a real server process, so what it touches is decided by which
        // TOOL it calls, and no attribute can be derived from that by reflection over
        // signatures. It can be derived from the IL: both the tool name and the client's
        // contact token are string literals, so their presence in a class IS the declaration,
        // and this reads them back out of the compiled method bodies (async test methods
        // included, whose real body is the state machine's MoveNext).
        //
        // Chosen over a hard-coded roster of class names because a roster only catches a new
        // CLASS. This catches a new METHOD in an existing class, which is how the tier drifted
        // in the first place.
        List<string> problems = new();
        int declaringClasses = 0;
        int healthCallers = 0;
        int guardedToolNamers = 0;
        int scanned = 0;
        foreach (Type type in TestClasses().Where(t => t.Namespace == StdioTierNamespace))
        {
            scanned++;
            HashSet<string> literals = StringLiteralsOf(type);
            bool live = TraitValues(type, "Category").Contains("Live");
            bool declares = literals.Contains(McpStdioClient.OutlookReachingToolsAllowed);
            bool faultsTheHost = literals.Contains(ComHostFaultInjection.Variable);
            bool namesGuardedTool = McpStdioClient.ToolsThatAlwaysReachOutlook.Any(literals.Contains);
            declaringClasses += declares ? 1 : 0;
            healthCallers += literals.Contains(OutlookHealthTool) ? 1 : 0;
            guardedToolNamers += namesGuardedTool ? 1 : 0;

            StdioDeclarationVerdict verdict = ClassifyStdioClass(
                declares,
                live,
                faultsTheHost,
                literals.Contains(OutlookHealthTool),
                namesGuardedTool);
            if (verdict != StdioDeclarationVerdict.Ok)
            {
                problems.Add(type.Name + ": " + DescribeStdioVerdict(verdict));
            }
        }

        _output.WriteLine("stdio classes scanned: " + scanned + ", declaring mailbox contact: " + declaringClasses
            + ", naming a guarded tool: " + guardedToolNamers
            + ", naming " + OutlookHealthTool + ": " + healthCallers);
        Assert.Empty(problems);

        // The detector must not be able to switch itself off. A scan that finds nothing reports
        // no problems, which reads exactly like a clean tier - so the ways of finding nothing
        // are asserted against directly: no classes at all (the namespace moved), no declaration
        // at all (the ldstr walk stopped resolving, or the live half was deleted), and no guarded
        // tool named anywhere (the roster in McpStdioClient emptied or was renamed).
        Assert.True(scanned > 0, "no classes found in " + StdioTierNamespace + " - this pin is scanning nothing");
        Assert.True(
            declaringClasses > 0,
            "no stdio class declares mailbox contact. Either the tier lost its live half, or the IL "
            + "walk has stopped resolving string literals and this pin is now green by accident.");
        Assert.True(
            guardedToolNamers > 0,
            "no stdio class names any tool from McpStdioClient.ToolsThatAlwaysReachOutlook, which "
            + "cannot be right for a tier whose live half exists to call them.");

        // And the SPELLING of the one tool the fault exemption stops at. The exemption's logic is
        // pinned by TheStdioDeclarationMatrix_HoldsForEveryCombination, which passes booleans; a
        // typo in the constant would leave that green while making the check key on a tool that
        // does not exist. No class can be committed to demonstrate the failure - it would fail the
        // pin - so the name is proved by the fact that the tier names it at all.
        Assert.True(
            healthCallers > 0,
            "no stdio class names '" + OutlookHealthTool + "', which cannot be right for a tier that "
            + "asserts its description and calls it in the live half. The constant is probably misspelled, "
            + "and the fault exemption is keying on a tool that does not exist.");
    }

    [Theory]
    // Nothing to declare: a class that never names an Outlook-reaching tool is fine either way.
    [InlineData(false, false, false, false, false, StdioDeclarationVerdict.Ok)]
    [InlineData(false, true, false, false, false, StdioDeclarationVerdict.Ok)]
    // The failure this whole pin exists for: contact declared from outside the live tier.
    [InlineData(true, false, false, false, true, StdioDeclarationVerdict.UndeclaredMailboxContact)]
    // The fault exemption, and its edge. A faulted list_accounts never reaches a session; a
    // faulted outlook_health still queries the Windows Search index.
    [InlineData(true, false, true, false, true, StdioDeclarationVerdict.Ok)]
    [InlineData(true, false, true, true, true, StdioDeclarationVerdict.HealthSurvivesTheFault)]
    // Live and reaching Outlook, but never handing the client the token - the call throws at the
    // first tools/call, so the test cannot have been run since the guard was added.
    [InlineData(false, true, false, false, true, StdioDeclarationVerdict.ReachesOutlookWithoutTheClientToken)]
    [InlineData(true, true, false, true, true, StdioDeclarationVerdict.Ok)]
    public void TheStdioDeclarationMatrix_HoldsForEveryCombination(
        bool declares, bool live, bool faultsTheComHost, bool namesOutlookHealth, bool namesAGuardedTool,
        StdioDeclarationVerdict expected)
    {
        // The matrix is pinned here rather than only by the classes that happen to exist. Two of
        // its four outcomes are unreachable from real classes by construction - a class that trips
        // them would fail the pin above, so it cannot be committed to demonstrate them - and a
        // decision line no test can reach is a decision line anybody may delete.
        Assert.Equal(
            expected,
            ClassifyStdioClass(declares, live, faultsTheComHost, namesOutlookHealth, namesAGuardedTool));
    }

    /// <summary>What is wrong with one stdio class's declaration, if anything.</summary>
    public enum StdioDeclarationVerdict
    {
        /// <summary>Declared consistently, or nothing to declare.</summary>
        Ok = 0,

        /// <summary>Calls an Outlook-reaching tool from outside the live tier, and nothing stops it.</summary>
        UndeclaredMailboxContact = 1,

        /// <summary>Neutralises COM with an injected fault, but calls the one tool a fault cannot neutralise.</summary>
        HealthSurvivesTheFault = 2,

        /// <summary>In the live tier and naming a tool the client refuses without the contact token.</summary>
        ReachesOutlookWithoutTheClientToken = 3,
    }

    /// <summary>
    /// The whole decision, pure and in one place so it can be pinned by
    /// <see cref="TheStdioDeclarationMatrix_HoldsForEveryCombination"/>.
    /// </summary>
    /// <param name="declaresContact">The class hands <c>McpStdioClient</c> the contact declaration.</param>
    /// <param name="live">The class carries <c>Category=Live</c>.</param>
    /// <param name="faultsTheComHost">
    /// The class injects a COM-host fault. That fault is applied in <c>ComHostServer</c> ABOVE the
    /// routing proxy, so the faulted operation never reaches an Outlook session - which is the one
    /// legitimate way to name an Outlook-reaching tool outside the live tier.
    /// </param>
    /// <param name="namesOutlookHealth">
    /// The class names <c>outlook_health</c>, whose Windows Search index probe does not go through
    /// the COM host at all and therefore survives any fault.
    /// </param>
    /// <param name="namesAGuardedTool">
    /// The class names one of <c>McpStdioClient.ToolsThatAlwaysReachOutlook</c>, which the client
    /// refuses to send unless the test hands it the contact token.
    /// </param>
    internal static StdioDeclarationVerdict ClassifyStdioClass(
        bool declaresContact,
        bool live,
        bool faultsTheComHost,
        bool namesOutlookHealth,
        bool namesAGuardedTool)
    {
        if (live)
        {
            // Inside the live tier the classification is settled; what is NOT settled is whether
            // the test can run at all. McpStdioClient throws on a tools/call for a guarded tool
            // unless the token was passed, so a live class naming one without it is broken, and
            // broken in the way nothing notices: the live tier is excluded from every CI run.
            // Three classes were in exactly this state when the token guard landed.
            return namesAGuardedTool && !declaresContact
                ? StdioDeclarationVerdict.ReachesOutlookWithoutTheClientToken
                : StdioDeclarationVerdict.Ok;
        }

        if (!declaresContact)
        {
            // Outside the live tier, naming a guarded tool is not by itself a fault: every
            // tools/list roster assertion mentions all 22 tool names. The client's runtime
            // refusal is what stops a call, and it needs no declaration to fire.
            return StdioDeclarationVerdict.Ok;
        }

        if (!faultsTheComHost)
        {
            return StdioDeclarationVerdict.UndeclaredMailboxContact;
        }

        return namesOutlookHealth
            ? StdioDeclarationVerdict.HealthSurvivesTheFault
            : StdioDeclarationVerdict.Ok;
    }

    private static string DescribeStdioVerdict(StdioDeclarationVerdict verdict)
    {
        switch (verdict)
        {
            case StdioDeclarationVerdict.UndeclaredMailboxContact:
                return "declares mailbox contact but is not Category=Live - a default run would "
                    + "attach to the machine's own mailbox";
            case StdioDeclarationVerdict.HealthSurvivesTheFault:
                return "neutralises COM with an injected fault but still calls " + OutlookHealthTool
                    + ", whose index probe the fault cannot reach";
            case StdioDeclarationVerdict.ReachesOutlookWithoutTheClientToken:
                return "is Category=Live and names a tool from McpStdioClient.ToolsThatAlwaysReachOutlook, "
                    + "but never passes outlookReachingTools: McpStdioClient.OutlookReachingToolsAllowed - "
                    + "the client refuses the call, so this test throws instead of testing";
            default:
                return "ok";
        }
    }

    /// <summary>
    /// Every string a class's compiled code can push, its compiler-generated nested types
    /// included: async state machines, iterator state machines and lambda display classes,
    /// which is where the body of every test method in this assembly actually lives.
    /// </summary>
    private static HashSet<string> StringLiteralsOf(Type type)
    {
        return IlReader.StringsOf(type);
    }

    /// <summary>Every non-abstract class in this assembly that declares at least one test.</summary>
    private static IEnumerable<Type> TestClasses()
    {
        return typeof(LiveCollections).Assembly.GetTypes()
            .Where(t => t.IsClass && !t.IsAbstract)
            .Where(t => TestMethodsOf(t).Any())
            .OrderBy(t => t.FullName, StringComparer.Ordinal);
    }

    /// <summary>Every test method carrying <c>Category=Live</c>, whether from its class or itself.</summary>
    private static IEnumerable<MethodInfo> LiveTestMethods()
    {
        return LiveTestClasses().SelectMany(TestMethodsOf);
    }

    private static IEnumerable<Type> LiveTestClasses()
    {
        return typeof(LiveCollections).Assembly.GetTypes()
            .Where(t => t.IsClass && !t.IsAbstract)
            .Where(t => TraitValues(t, "Category").Contains("Live"))
            .OrderBy(t => t.FullName, StringComparer.Ordinal);
    }

    private static IEnumerable<MethodInfo> TestMethodsOf(Type type)
    {
        return type.GetMethods(BindingFlags.Public | BindingFlags.Instance | BindingFlags.DeclaredOnly)
            .Where(m => m.GetCustomAttributes(typeof(FactAttribute), inherit: true).Length > 0);
    }

    /// <summary>
    /// All values of one trait name on a method, its declaring type included.
    /// <para>
    /// Read through <see cref="CustomAttributeData"/> rather than a typed attribute instance
    /// because xunit's <c>TraitAttribute</c> exposes no Name or Value property - the
    /// constructor arguments are the only place the pair exists.
    /// </para>
    /// </summary>
    private static List<string> TraitValues(MethodInfo method, string traitName)
    {
        List<string> values = TraitValues(method.DeclaringType!, traitName);
        values.AddRange(MethodTraitValues(method, traitName));
        return values;
    }

    /// <summary>Values declared on the METHOD itself, with nothing inherited from its class.</summary>
    private static List<string> MethodTraitValues(MethodInfo method, string traitName)
    {
        return TraitValues(method.GetCustomAttributesData(), traitName);
    }

    private static List<string> TraitValues(Type type, string traitName)
    {
        return TraitValues(type.GetCustomAttributesData(), traitName);
    }

    private static List<string> TraitValues(IEnumerable<CustomAttributeData> attributes, string traitName)
    {
        return attributes
            .Where(a => a.AttributeType == typeof(TraitAttribute) && a.ConstructorArguments.Count == 2)
            .Where(a => string.Equals(a.ConstructorArguments[0].Value as string, traitName, StringComparison.Ordinal))
            .Select(a => a.ConstructorArguments[1].Value as string)
            .Where(value => value != null)
            .Select(value => value!)
            .ToList();
    }

    private static string Name(MethodInfo method)
    {
        return method.DeclaringType!.Name + "." + method.Name;
    }
}
