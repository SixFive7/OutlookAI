// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.ComHost.Host;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.McpServer.Tests.T3;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Holds the live tests' own inventory, read from this assembly's attributes and compiled code, so that no live test gets
/// past the guards on a mailbox and no run loses tests without a word.
/// <para>
/// <c>Category=Live</c> says that a test needs an Outlook. <c>Requires</c>, on the method, says what the machine must
/// have for it, from the closed list <see cref="AllCapabilities"/>. Where a test can run follows from that list and is
/// written down nowhere else, so the two cannot disagree.
/// </para>
/// <para>
/// The T3 tests talk to a real server, and the tool they call decides whether it attaches to this machine's Outlook. No
/// attribute shows that. So a test hands <c>McpStdioClient</c> a literal that says so, and
/// <see cref="EveryStdioTestReachingOutlook_DeclaresIt"/> reads it back from the compiled code.
/// </para>
/// </summary>
public sealed class LiveTierInventoryTests
{
    /// <summary>
    /// Every value that <c>Requires</c> may have. One list, because with two spellings of one capability the filter that
    /// leaves it out would miss tests. <c>Docs/live-tier-on-the-vm.md</c> explains each, and
    /// <c>Tools/Checks/check-pinned-constants.ps1</c> fails when one is missing there.
    /// </summary>
    private static readonly string[] AllCapabilities =
    {
        // An Outlook to attach to, and nothing more. A live test that needs nothing else names this.
        OutlookInstance,

        // A desktop session, for a test that puts something on the screen: session 0 cannot show a window. A test that
        // only asserts that no window appeared needs none.
        "InteractiveDesktop",

        // The add-in's settings in the registry, read or changed.
        "AddInRegistry",

        // Signatures written on the machine stay on it. For every test that writes a signature, or sets or reads an
        // account's default one. The Exchange VM lacks it: its Office can copy signatures into the mailbox, where no
        // sweep removes a test's.
        "LocalSignatures",

        // A filled Windows Search index.
        "SearchIndex",

        // A mail account, not only a .pst store.
        "MailAccount",

        // Mail that actually goes out and comes back.
        "Transport",

        // More than one store mounted at once.
        "MultipleStores",

        // A second mail account that the write allowlist lets a test make an identity draft in: one that is neither the
        // hub nor in 'bystanderStoreDisplayNames'. A machine can have three stores and still none of these.
        "IdentityAccount",

        // A hub store small enough for a paging assertion to mean something.
        "SmallHubStore",

        // Mail chosen by hand and named in the live-test settings, which are not in the repository.
        "ProbePopulation",

        // The generated mail that a PST guest is built with: nested folders that hold mail, attachments of every kind,
        // mail over 100 KB, many senders, and enough recent mail to take a sample of. The Exchange VM has none.
        "GeneratedPopulation",

        // A mailbox in a local .pst file, whose ids and names in the index are a data file's. The Exchange VM has none.
        "PstStore",

        // A tagged leftover the maintainer confirmed by its EntryID for removal from a bystander (Q138): the
        // one-off removal needs it, and no derived filter selects it - it runs only when named.
        "ConfirmedLeftover",

        // The Exchange VM's shared-mailbox session: two runs of its own, in two Outlook profiles, for which the live
        // runner makes the second profile and its signature defaults. So no filter of a whole run selects it.
        "SharedMailbox",

        // The two that only an Exchange profile has, so no PST guest can be given them.
        DelegateStore,
        CachedExchange,
    };

    /// <summary>
    /// The capabilities that only an Exchange profile has: the tests that name one run on the Exchange test VM alone.
    /// Taken from <see cref="LiveRunFilters.ExchangeOnlyCapabilities"/>, of which the run filters are made, so the two
    /// cannot differ.
    /// <para>
    /// The index holds somebody else's mailbox without its folder levels, and a cached Exchange mailbox gives entry ids
    /// of 70 bytes. A .pst does neither, and a test against an imitation would pass about a shape that does not exist.
    /// </para>
    /// </summary>
    private static readonly string[] ProductionOnlyCapabilities = LiveRunFilters.ExchangeOnlyCapabilities.ToArray();

    /// <summary>An Outlook to attach to, and nothing more specific than that.</summary>
    /// <remarks>Any Outlook profile has it, so a test that names nothing else runs on every test machine.</remarks>
    private const string OutlookInstance = "OutlookInstance";

    /// <summary>A delegate/shared mailbox, whose index namespace drops every intermediate folder.</summary>
    private const string DelegateStore = "DelegateStore";

    /// <summary>A cached Exchange mailbox, whose entry ids have Exchange's form of 70 bytes.</summary>
    private const string CachedExchange = "CachedExchange";

    /// <summary>Trait names that no test may carry: what they would say follows from Requires.</summary>
    private static readonly string[] RetiredTraits = { "LiveTier" };

    /// <summary>The namespace whose classes speak real MCP over stdio to a real server process.</summary>
    private const string StdioTierNamespace = "OutlookAI.McpServer.Tests.T3";

    /// <summary>
    /// The one tool that an injected fault of the COM host does not keep off the machine: half of its answer comes from
    /// the Windows Search index, which it asks without the host.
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
        // On the method, because on a class it reads as everything that any of its tests needs, and tests would seem
        // tied to a machine they do not need. And at least one, because Category=Live alone does not say what a test
        // needs.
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

        // A scan that finds nothing reports no problems, which reads like a clean tier.
        Assert.True(methods > 0, "no Category=Live test methods found - this pin is scanning nothing");
    }

    [Fact]
    public void NoTestDeclaresARetiredTrait()
    {
        // Where a test can run follows from Requires (see TheBuckets_AreDerivedFromRequiresAlone). Written down by hand
        // as well, it could disagree with that.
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
        // An entry outside the vocabulary matches no trait, and the tests that need it would seem to be none. A value
        // missing from the vocabulary is also one that check-pinned-constants.ps1 does not look for in the runbook.
        Assert.NotEmpty(ProductionOnlyCapabilities);
        Assert.All(ProductionOnlyCapabilities, c => Assert.Contains(c, AllCapabilities));
        Assert.True(
            ProductionOnlyCapabilities.Length < AllCapabilities.Length,
            "every capability is production-only, which would mean the VM can run nothing");
    }

    [Fact]
    public void TheGuestFilters_AreDerivedFromTheVocabulary()
    {
        // Written out, because a value worked out the way the code does it would pass whatever the code does. These are
        // the filters of a run on a guest (Testbed/README.md section 4c).
        Assert.Equal("Category=Live&Requires!=DelegateStore&Requires!=CachedExchange", LiveRunFilters.Guest);
        Assert.Equal(
            "Category=Live&Requires!=DelegateStore&Requires!=CachedExchange&Requires!=SearchIndex",
            LiveRunFilters.GuestUnindexed);

        // Every name that the filters leave out is a real capability, so none is a typing mistake.
        Assert.Contains(LiveRunFilters.SearchIndex, AllCapabilities);
        Assert.All(LiveRunFilters.ExchangeOnlyCapabilities, c => Assert.Contains(c, AllCapabilities));
    }

    [Fact]
    public void EveryQuotedGuestFilter_IsTheDerivedOne()
    {
        // People and scripts read the filter in these files. One that leaves out DelegateStore alone would run tests
        // that need a cached Exchange mailbox on a guest, where they fail.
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

        // The refusal of a run without the opt-in names the guest's filter too.
        if (!LiveRunOptIn.DescribeRefusal(LiveRunOptIn.Verdict.Missing, "M", null).Contains(LiveRunFilters.Guest, StringComparison.Ordinal))
        {
            problems.Add("LiveRunOptIn.DescribeRefusal does not quote " + LiveRunFilters.Guest);
        }

        Assert.Empty(problems);
    }

    // ------------------------------------------------------------------ the Writes trait

    [Fact]
    public void TheWritesTrait_HasOneValue_IsDeclaredPerMethod_AndOnlyOnLiveTests()
    {
        // As with Requires: on the method, from a fixed set of values, here one. Whether a test that carries it really
        // writes nothing is for ReadOnlyLiveTestTests.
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
        // Every test leaves somebody else's mailbox as it is, on every machine (AGENTS.md, Mailbox Safety rule 3). So a
        // test that needs one has to say that it writes nothing.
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
        // TestSignature writes files into the signature folder. Where Office copies signatures into the mailbox, a test's
        // signature would end up there.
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
        // Written out, as above. It leaves out what the Exchange VM lacks, and the tests that run only when they are
        // named. LiveRunFilters.ExchangeTestAccountLacks says what those are.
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
        // Written out: Testbed/host/Invoke-LiveTierOnGuest.ps1 runs these. The first run writes in the test account and
        // leaves its mails there; the second runs where every write is refused, with the delegate-store tests.
        Assert.Equal("Category=Live&Requires=SharedMailbox&Requires=Transport", LiveRunFilters.SharedMailboxSeeds);
        Assert.Equal("Category=Live&(Requires=DelegateStore|Requires=SharedMailbox)&Requires!=Transport", LiveRunFilters.SharedMailboxProfile);

        List<MethodInfo> session = LiveTestMethods().Where(m => TraitValues(m, "Requires").Contains(LiveRunFilters.SharedMailbox)).ToList();
        Assert.All(session, m => Assert.Equal(typeof(LiveSharedMailboxTests), m.DeclaringType));
        Assert.Equal(2, session.Count);
        Assert.Single(session, m => TraitValues(m, "Requires").Contains(LiveRunFilters.Transport));

        // No other run takes them. A PST guest leaves out CachedExchange. The read-only Exchange run takes only
        // Writes=Nothing, which neither carries because it opens a compose window. The Exchange VM's own filter leaves
        // them out by name.
        Assert.All(session, m => Assert.Contains(LiveRunFilters.CachedExchange, TraitValues(m, "Requires")));
        Assert.All(session, m => Assert.DoesNotContain(LiveRunFilters.WritesNothing, TraitValues(m, LiveRunFilters.WritesTrait)));
        Assert.Contains("Requires!=" + LiveRunFilters.SharedMailbox, LiveRunFilters.ExchangeTestAccount, StringComparison.Ordinal);

        // A test that needs somebody else's mailbox and sends mail would drop out of the second run without a word.
        Assert.DoesNotContain(LiveTestMethods(), m => TraitValues(m, "Requires").Contains(LiveRunFilters.DelegateStore)
            && TraitValues(m, "Requires").Contains(LiveRunFilters.Transport));

        string runner = File.ReadAllText(Path.Combine(RepoPaths.RepoRoot(), "Testbed", "host", "Invoke-LiveTierOnGuest.ps1"));
        Assert.Contains("$FilterSharedMailboxSeeds = '" + LiveRunFilters.SharedMailboxSeeds + "'", runner, StringComparison.Ordinal);
        Assert.Contains("$FilterSharedMailbox = '" + LiveRunFilters.SharedMailboxProfile + "'", runner, StringComparison.Ordinal);
    }

    [Fact]
    public void TheExchangeVmsInterimFilter_IsTheWriteFilterWithWritesNothing()
    {
        // While the Office on the Exchange VM is past its grace period, Outlook there creates no item. A run is then
        // narrowed to the tests that write nothing, with -FilterSuffix '&Writes=Nothing'. Written out, like the filter
        // it narrows.
        Assert.Equal(
            "Category=Live&Requires!=LocalSignatures&Requires!=DelegateStore&Requires!=GeneratedPopulation&Requires!=IdentityAccount&Requires!=ProbePopulation&Requires!=PstStore&Requires!=ConfirmedLeftover&Requires!=SharedMailbox&Writes=Nothing",
            LiveRunFilters.ExchangeTestAccountWritesNothing);
        Assert.StartsWith(LiveRunFilters.ExchangeTestAccount + "&", LiveRunFilters.ExchangeTestAccountWritesNothing, StringComparison.Ordinal);
    }

    [Fact]
    public void EveryQuotedExchangeTestAccountFilter_IsTheDerivedOne()
    {
        // The places a person reads the Exchange VM's filter from, and the runner that types it. A document may quote the
        // narrowed one too; the runner types the whole one.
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

            // The Exchange VM has the add-in. A filter that leaves out AddInRegistry leaves out tests it can run.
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
        // Written out, as above: the tests that need a cached Exchange mailbox and write nothing, and none that needs
        // somebody else's mailbox.
        Assert.Equal(
            "Category=Live&Writes=Nothing&Requires=CachedExchange&Requires!=DelegateStore",
            LiveRunFilters.ExchangeGuest);
    }

    [Fact]
    public void EveryTraitKeyTheRunFiltersUse_IsCarriedByALiveTest()
    {
        // A clause on a trait that no test carries selects nothing: the run is empty and proves nothing.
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
        // To the VSTest filter a test without a trait has the value None for it, so the clause Key=None selects every
        // test that does not declare the key. If None were the value of Writes, a filter for the tests that write
        // nothing would take those that write as well.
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
        // The two places a person reads the Exchange VM's read-only run from. A copy with a misspelt key or without one
        // of the capabilities selects other tests.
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
        // Where a test can run is asked of Requires and never stored beside it.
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

        // When every test needs an Exchange profile, or none does, the answer has stopped saying anything.
        Assert.True(vm > 0, "no live test can run on the VM - the VM subset would be empty");
        Assert.True(
            productionOnly.Count > 0,
            "no live test names a production-only capability. Either the delegate-store coverage "
            + "was deleted, or a capability was quietly reclassified as reproducible on the VM.");
    }

    [Fact]
    public void EveryTestClaimingACapability_IsAlsoInTheLiveTier()
    {
        // Without Category=Live an ordinary run would take a test that says it needs something of this machine's Outlook.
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
        // Without [Collection] xunit makes one that has no fixture, and the class would work on real mailboxes without
        // a census, a health check or a tripwire.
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
        // A run is verified at the end of its last guarded collection. One that is missing from LiveCollections.All
        // does not count as guarded, so a run that ends with it would never be verified.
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
        // Which tool a T3 test calls decides what it touches, and no signature shows that. The tool's name and the
        // token that lets the client make such a call are string literals, so the compiled code shows them, also that
        // of an async method, whose body is in a state machine. A list of class names would miss a new test in a class
        // that is there already.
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

        // A scan that finds nothing reports no problems, which reads like a clean tier. So three ways of finding
        // nothing are asserted against: no classes (the namespace moved), no declaration (the reading of literals
        // broke, or the live half is gone), and no guarded tool named (the list in McpStdioClient is empty or renamed).
        Assert.True(scanned > 0, "no classes found in " + StdioTierNamespace + " - this pin is scanning nothing");
        Assert.True(
            declaringClasses > 0,
            "no stdio class declares mailbox contact. Either the tier lost its live half, or the IL "
            + "walk has stopped resolving string literals and this pin is now green by accident.");
        Assert.True(
            guardedToolNamers > 0,
            "no stdio class names any tool from McpStdioClient.ToolsThatAlwaysReachOutlook, which "
            + "cannot be right for a tier whose live half exists to call them.");

        // The exemption for an injected fault stops at one tool and goes by its name. With a typing mistake in the
        // constant the check would look for a tool that does not exist; that some class names it shows that it does.
        Assert.True(
            healthCallers > 0,
            "no stdio class names '" + OutlookHealthTool + "', which cannot be right for a tier that "
            + "asserts its description and calls it in the live half. The constant is probably misspelled, "
            + "and the fault exemption is keying on a tool that does not exist.");
    }

    [Theory]
    // Nothing to declare: the class names no tool that reaches Outlook.
    [InlineData(false, false, false, false, false, StdioDeclarationVerdict.Ok)]
    [InlineData(false, true, false, false, false, StdioDeclarationVerdict.Ok)]
    // A class that declares mailbox contact and is not among the live tests.
    [InlineData(true, false, false, false, true, StdioDeclarationVerdict.UndeclaredMailboxContact)]
    // An injected fault keeps list_accounts from any session. outlook_health asks the Windows Search index all the same.
    [InlineData(true, false, true, false, true, StdioDeclarationVerdict.Ok)]
    [InlineData(true, false, true, true, true, StdioDeclarationVerdict.HealthSurvivesTheFault)]
    // A live class that names such a tool and does not hand the client the token: the client refuses the call.
    [InlineData(false, true, false, false, true, StdioDeclarationVerdict.ReachesOutlookWithoutTheClientToken)]
    [InlineData(true, true, false, true, true, StdioDeclarationVerdict.Ok)]
    public void TheStdioDeclarationMatrix_HoldsForEveryCombination(
        bool declares, bool live, bool faultsTheComHost, bool namesOutlookHealth, bool namesAGuardedTool,
        StdioDeclarationVerdict expected)
    {
        // A class that gets one of the failing answers cannot be committed, because the test above would fail. So each
        // answer is held here.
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

        /// <summary>
        /// Stops the COM host with an injected fault, but calls the one tool that a fault does not stop.
        /// </summary>
        HealthSurvivesTheFault = 2,

        /// <summary>In the live tier and naming a tool the client refuses without the contact token.</summary>
        ReachesOutlookWithoutTheClientToken = 3,
    }

    /// <summary>
    /// The whole decision, pure, so that <see cref="TheStdioDeclarationMatrix_HoldsForEveryCombination"/> can hold it.
    /// </summary>
    /// <param name="declaresContact">The class hands <c>McpStdioClient</c> the contact declaration.</param>
    /// <param name="live">The class carries <c>Category=Live</c>.</param>
    /// <param name="faultsTheComHost">
    /// The class injects a fault of the COM host. The host applies it before the operation reaches an Outlook session,
    /// so such a class may name a tool that reaches Outlook without being a live test.
    /// </param>
    /// <param name="namesOutlookHealth">
    /// The class names <c>outlook_health</c>, which asks the Windows Search index without the COM host and so outlives
    /// any fault.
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
            // The client throws on a call of a guarded tool without the token, so a live class that names one and does
            // not hand it over is broken. Nothing else shows that before a run on a test machine.
            return namesAGuardedTool && !declaresContact
                ? StdioDeclarationVerdict.ReachesOutlookWithoutTheClientToken
                : StdioDeclarationVerdict.Ok;
        }

        if (!declaresContact)
        {
            // Outside the live tests it is no fault to name a guarded tool: an assertion on the list of tools names
            // them all. What stops a call is the client, and it needs no declaration for that.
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
    /// Every string that a class's compiled code uses, its compiler-made nested types included, where the body of an
    /// async test is.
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
    /// All values of one trait name on a method, its class's included. Read from the attribute's constructor arguments,
    /// because xunit's <c>TraitAttribute</c> has no property for the name or the value.
    /// </summary>
    private static List<string> TraitValues(MethodInfo method, string traitName)
    {
        List<string> values = TraitValues(method.DeclaringType!, traitName);
        values.AddRange(MethodTraitValues(method, traitName));
        return values;
    }

    /// <summary>The values declared on the method itself, without those of its class.</summary>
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
