// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T2;
using OutlookAI.RemediationTools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Two things the live tests of the index depend on. That a live test really does them is read from its compiled code.
/// <list type="bullet">
/// <item>A time limit is measured on the largest indexed store (<see cref="LiveLatencyTarget"/>). The first one is the test
/// hub on a guest, a few dozen items, where a limit of two seconds is always kept and proves nothing.</item>
/// <item>The test of the newest indexed mail fails on a hub that was built too long ago, instead of passing without proof
/// (<see cref="LiveHubPopulationFreshness"/>).</item>
/// </list>
/// </summary>
public sealed class LatencyTargetTests
{
    // ================================================================ the chooser

    [Fact]
    public void TheLargestStoreIsChosen_WhereverTheIndexedListPutsIt()
    {
        Assert.Equal("corpus", LiveLatencyTarget.Largest(new[]
        {
            new LiveStoreSize("hub@vm.invalid", 68), new LiveStoreSize("bystander@vm.invalid", 342), new LiveStoreSize("corpus", 160_000),
        }));
        Assert.Equal("corpus", LiveLatencyTarget.Largest(new[]
        {
            new LiveStoreSize("corpus", 160_000), new LiveStoreSize("hub@vm.invalid", 68),
        }));
    }

    [Fact]
    public void TheFirstStore_IsNeverChosenWhenAnotherIsLarger_EvenByOne()
    {
        Assert.Equal("second", LiveLatencyTarget.Largest(new[] { new LiveStoreSize("first", 1_000), new LiveStoreSize("second", 1_001) }));
    }

    [Fact]
    public void ATie_GoesToTheStoreTheIndexedListNamesFirst_SoTheChoiceCannotFlap()
    {
        Assert.Equal("a", LiveLatencyTarget.Largest(new[] { new LiveStoreSize("a", 5), new LiveStoreSize("b", 5) }));
        Assert.Equal("b", LiveLatencyTarget.Largest(new[] { new LiveStoreSize("b", 5), new LiveStoreSize("a", 5) }));
    }

    [Fact]
    public void AStoreThatCouldNotBeCounted_OrWasOnlyPartlyCounted_RefusesRatherThanGuesses()
    {
        // A limit timed on a store that only looks the largest proves nothing.
        InvalidOperationException unknown = Assert.Throws<InvalidOperationException>(
            () => LiveLatencyTarget.Largest(new[] { new LiveStoreSize("hub", 68), new LiveStoreSize("corpus", null) }));
        Assert.Contains("'corpus' could not be counted", unknown.Message, StringComparison.Ordinal);

        InvalidOperationException partial = Assert.Throws<InvalidOperationException>(
            () => LiveLatencyTarget.Largest(new[] { new LiveStoreSize("hub", 68), new LiveStoreSize("corpus", 90_000, Complete: false) }));
        Assert.Contains("only partly counted", partial.Message, StringComparison.Ordinal);

        Assert.Throws<InvalidOperationException>(() => LiveLatencyTarget.Largest(Array.Empty<LiveStoreSize>()));
    }

    [Fact]
    public void AStoresSize_IsItsOwnFoldersItemCountsSummed_AndACutShortWalkIsMarked()
    {
        var tree = new ComFolderTree(new[]
        {
            new ComFolderInfo("corpus", "Inbox", "Inbox", 88_000, 10),
            new ComFolderInfo("corpus", "Sent Items", "Sent Items", 40_000, 0),
            new ComFolderInfo("corpus", "Search Root", "Search Root", null, null),
            new ComFolderInfo("hub@vm.invalid", "Inbox", "Inbox", 24, 4),
        });
        Assert.Equal(new LiveStoreSize("corpus", 128_000, true), LiveLatencyTarget.SizeOf("corpus", tree));
        Assert.Equal(new LiveStoreSize("hub@vm.invalid", 24, true), LiveLatencyTarget.SizeOf("HUB@vm.invalid", tree) with { Store = "hub@vm.invalid" });
        Assert.Null(LiveLatencyTarget.SizeOf("absent", tree).Items);
        Assert.False(LiveLatencyTarget.SizeOf("corpus", new ComFolderTree(tree.Folders, walkCapReached: true)).Complete);
        Assert.False(LiveLatencyTarget.SizeOf("corpus", new ComFolderTree(tree.Folders, notRead: new[] { new ComNotRead("corpus", "Inbox", "it did not open") })).Complete);
    }

    // ================================================================ that the live tests use it, from the compiled code

    [Fact]
    public void TheMeasurement_ChoosesWithTheChooser_FromEveryStoresFolderWalk()
    {
        MethodInfo measure = typeof(LiveLatencyTarget).GetMethod(nameof(LiveLatencyTarget.Measure))!;
        Assert.True(Calls(measure, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.Largest)));
        Assert.True(Calls(measure, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.SizeOf)));
        Assert.True(Calls(measure, typeof(LiveTestSettings), nameof(LiveTestSettings.RequireIndexedStores)));

        MethodInfo scope = typeof(LivePhase1Fixture).GetProperty(nameof(LivePhase1Fixture.LargestIndexedScope))!.GetGetMethod()!;
        Assert.True(Calls(scope, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.Measure)));
    }

    [Theory]
    [InlineData(nameof(LiveIndexSearchTests.FilterShapes_ReadAndAttachmentFlags_WorkUnder2s))]
    [InlineData(nameof(LiveIndexSearchTests.SenderFilter_PerColumnContains_IndexBackedUnder2s))]
    public void TheFilterShapeTests_TimeOnlyThroughTheLargestStoreGuard(string test)
    {
        // Both time through the one helper that refuses any store but the largest, and have no limit of their own.
        MethodInfo method = typeof(LiveIndexSearchTests).GetMethod(test)!;
        Assert.True(Calls(method, typeof(LiveIndexSearchTests), "AssertTimedOnTheLargestStore"));
        Assert.True(Calls(method, typeof(LivePhase1Fixture), "get_" + nameof(LivePhase1Fixture.LargestIndexedScope)));
        Assert.False(Calls(method, typeof(Assert), nameof(Assert.InRange)), $"{test} asserts a latency bound of its own");

        MethodInfo guard = typeof(LiveIndexSearchTests).GetMethod("AssertTimedOnTheLargestStore", BindingFlags.NonPublic | BindingFlags.Instance)!;
        Assert.True(Calls(guard, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.Measure)));
        Assert.True(Calls(guard, typeof(Assert), nameof(Assert.InRange)));
    }

    [Fact]
    public void TheOrPairTest_TimesItsStoreScopedShapeOnTheLargestStore_NotOnTheProbesStore()
    {
        MethodInfo method = typeof(LiveSearchInTests).GetMethod(nameof(LiveSearchInTests.IndexTier_LookingEverywhere_StaysAsFastAsOneColumn))!;
        Assert.True(Calls(method, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.Measure)));
        Assert.False(
            Calls(method, typeof(SubjectOnlyProbeSettings), "get_" + nameof(SubjectOnlyProbeSettings.StoreDisplayName)),
            "the OR-pair test reads the probe's store, and its search of one store has to be timed on the largest store");
    }

    [Fact]
    public void TheCachedReRead_IsTimedOnAHitFromTheLargestStore_NotOnTheFirstHit()
    {
        MethodInfo method = typeof(LiveMailServiceTests).GetMethod(nameof(LiveMailServiceTests.RoundTrip_SearchThenRead_TenHitsAcrossStores))!;
        Assert.True(Calls(method, typeof(LiveLatencyTarget), nameof(LiveLatencyTarget.Measure)));
        Assert.False(
            Calls(method, typeof(List<HitSummary>), "get_Item"),
            "the read test takes a hit by its place in the list: the first one is of the first indexed store, not of the largest");
    }

    [Fact]
    public void TheFrontierTest_ReadsTheHubPopulationAndFailsOnAStaleOne()
    {
        MethodInfo method = typeof(LiveIndexSearchTests).GetMethod(nameof(LiveIndexSearchTests.Staleness_SelfReportsPlausibleFrontier))!;
        Assert.True(Calls(method, typeof(LiveTestSettings), "get_" + nameof(LiveTestSettings.HubPopulationManifestPath)));
        Assert.True(Calls(method, typeof(LiveHubPopulationFreshness), nameof(LiveHubPopulationFreshness.Read)));
        Assert.True(Calls(method, typeof(LiveHubPopulationFreshness), nameof(LiveHubPopulationFreshness.Decide)));
    }

    // ================================================================ the hub's age

    private static readonly DateTime Anchor = new(2026, 9, 24, 9, 0, 0, DateTimeKind.Utc);

    private static string[] HubManifest(
        string store = "tier@vm.invalid", CorpusPopulationKind kind = CorpusPopulationKind.Hub, string? shapeKey = null, bool contacts = false, bool allKinds = false)
    {
        var options = new CorpusPlanOptions("hub-indexed", 8181, Anchor)
        {
            Population = kind,
            Owner = CorpusMailboxOwner.ForStore(store),
            IncludeUndatedContacts = contacts,
            IncludeAllKinds = allKinds,
        };
        var header = new CorpusManifestHeader(
            CorpusManifest.CurrentVersion, "hub-indexed", 8181, CorpusManifest.FormatUtc(Anchor),
            shapeKey ?? options.ShapeKey, store, null, "PropertyAccessorDates", "InPlaceWithSentFlag");
        return new[] { CorpusManifest.RenderLine(header) };
    }

    [Fact]
    public void AHubManifest_ReadsBackItsAnchor_AndItsNewestItem_OneMinuteBeforeIt()
    {
        HubPopulationFact fact = LiveHubPopulationFreshness.Read(HubManifest());
        Assert.Equal("hub-indexed", fact.CorpusId);
        Assert.Equal("tier@vm.invalid", fact.Store);
        Assert.Equal(Anchor, fact.AnchorUtc);
        Assert.Equal(Anchor.AddMinutes(-1), fact.NewestDatedUtc);
    }

    [Fact]
    public void TheIndexedGuestsAllKindsHubManifest_ReadsBackTheSameNewestDatedItem()
    {
        // This hub also has appointments, contacts and tasks. The dated ones are older than every mail, so the newest dated item
        // is still the mail one minute before the anchor.
        string[] allKinds = HubManifest(allKinds: true);
        Assert.True(CorpusPlanOptions.ShapeKeyCarriesAllKinds(CorpusManifest.Parse(allKinds).Header.ShapeKey));

        HubPopulationFact fact = LiveHubPopulationFreshness.Read(allKinds);
        Assert.Equal(Anchor, fact.AnchorUtc);
        Assert.Equal(Anchor.AddMinutes(-1), fact.NewestDatedUtc);
        Assert.Equal(LiveHubPopulationFreshness.Read(HubManifest()).NewestDatedUtc, fact.NewestDatedUtc);
    }

    [Fact]
    public void TheIndexedGuestsHubManifest_WithItsUndatedContacts_ReadsBackTheSameNewestDatedItem()
    {
        // The contacts have no date, so they do not move the newest dated item.
        string[] withContacts = HubManifest(contacts: true);
        Assert.True(CorpusPlanOptions.ShapeKeyCarriesUndatedContacts(CorpusManifest.Parse(withContacts).Header.ShapeKey));
        Assert.False(CorpusPlanOptions.ShapeKeyCarriesUndatedContacts(CorpusManifest.Parse(HubManifest()).Header.ShapeKey));

        HubPopulationFact fact = LiveHubPopulationFreshness.Read(withContacts);
        Assert.Equal("hub-indexed", fact.CorpusId);
        Assert.Equal(Anchor, fact.AnchorUtc);
        Assert.Equal(Anchor.AddMinutes(-1), fact.NewestDatedUtc);
        Assert.Equal(LiveHubPopulationFreshness.Read(HubManifest()).NewestDatedUtc, fact.NewestDatedUtc);

        // The key is compared: a manifest with a key that the generator would not give is another population.
        string without = new CorpusPlanOptions("hub-indexed", 8181, Anchor)
        {
            Population = CorpusPopulationKind.Hub,
            Owner = CorpusMailboxOwner.ForStore("tier@vm.invalid"),
        }.ShapeKey;
        Assert.Throws<InvalidOperationException>(
            () => LiveHubPopulationFreshness.Read(HubManifest(shapeKey: without + "|u:contactz")));
    }

    [Fact]
    public void AManifestThatIsNotAHubPopulationThisGeneratorWouldReproduce_IsRefused()
    {
        Assert.Throws<InvalidOperationException>(() => LiveHubPopulationFreshness.Read(HubManifest(kind: CorpusPopulationKind.Bystander)));
        Assert.Throws<InvalidOperationException>(() => LiveHubPopulationFreshness.Read(HubManifest(shapeKey: "v1|hub-indexed|8181|old")));

        // The manifest of the large test corpus, pointed at by mistake.
        var corpus = new CorpusPlanOptions("vm-indexed", 7777, Anchor);
        string[] corpusManifest =
        {
            CorpusManifest.RenderLine(new CorpusManifestHeader(
                CorpusManifest.CurrentVersion, "vm-indexed", 7777, CorpusManifest.FormatUtc(Anchor), corpus.ShapeKey,
                "Corpus A", null, "PropertyAccessorDates")),
        };
        Assert.Throws<InvalidOperationException>(() => LiveHubPopulationFreshness.Read(corpusManifest));
    }

    [Fact]
    public void AFreshHub_Proceeds_AStaleOne_FailsWithTheRemedy()
    {
        HubPopulationFact fact = LiveHubPopulationFreshness.Read(HubManifest());
        TimeSpan winter = TimeSpan.FromHours(1);

        (bool fresh, string ok) = LiveHubPopulationFreshness.Decide(fact, Anchor.AddMinutes(20), winter);
        Assert.True(fresh, ok);

        // On a UTC+1 machine the hub may be 55 minutes old: the offset less the five minutes that the live test allows.
        Assert.True(LiveHubPopulationFreshness.Decide(fact, Anchor.AddMinutes(-1).AddMinutes(55), winter).Proceed);
        (bool stale, string why) = LiveHubPopulationFreshness.Decide(fact, Anchor.AddMinutes(-1).AddMinutes(56), winter);
        Assert.False(stale);
        Assert.Contains("STALE HUB", why, StringComparison.Ordinal);
        Assert.Contains("Reset-HubPopulation.ps1", why, StringComparison.Ordinal);

        // In summer time, two hours from UTC, there is more room.
        Assert.True(LiveHubPopulationFreshness.Decide(fact, Anchor.AddMinutes(100), TimeSpan.FromHours(2)).Proceed);
    }

    [Fact]
    public void AMachineOnUtc_OrAHubFromTheFuture_IsRefusedNotPassed()
    {
        HubPopulationFact fact = LiveHubPopulationFreshness.Read(HubManifest());
        (bool onUtc, string utcWhy) = LiveHubPopulationFreshness.Decide(fact, Anchor, TimeSpan.Zero);
        Assert.False(onUtc);
        Assert.Contains("cannot tell a local-time frontier", utcWhy, StringComparison.Ordinal);

        (bool future, string futureWhy) = LiveHubPopulationFreshness.Decide(fact, Anchor.AddHours(-2), TimeSpan.FromHours(1));
        Assert.False(future);
        Assert.Contains("FUTURE", futureWhy, StringComparison.Ordinal);

        Assert.Equal(TimeSpan.FromMinutes(55), LiveHubPopulationFreshness.DiscriminatingAge(TimeSpan.FromHours(-1)));
    }

    // ================================================================ the settings key

    [Fact]
    public void TheHubPopulationManifestKey_IsReadWhenPresent_AbsentWhenNot_AndNeverBlank()
    {
        const string Base = """
            {
              "machineProfile": "Portable",
              "testHubStoreDisplayName": "hub@vm.invalid",
              "expectedStoreDisplayNames": [ "hub@vm.invalid", "bystander@vm.invalid" ],
              "bystanderStoreDisplayNames": [ "bystander@vm.invalid" ]
            """;
        Assert.Null(LiveTestSettings.Parse(Base + "}").HubPopulationManifestPath);
        Assert.Equal(
            @"C:\OutlookAI-Q5\corpus-hub-indexed.jsonl",
            LiveTestSettings.Parse(Base + """, "hubPopulationManifestPath": "C:\\OutlookAI-Q5\\corpus-hub-indexed.jsonl" }""").HubPopulationManifestPath);
        InvalidOperationException blank = Assert.Throws<InvalidOperationException>(
            () => LiveTestSettings.Parse(Base + """, "hubPopulationManifestPath": "  " }"""));
        Assert.Contains("hubPopulationManifestPath", blank.Message, StringComparison.Ordinal);
    }

    // ================================================================ reading compiled code

    /// <summary>
    /// Whether <paramref name="method"/>, or a closure of it, calls the member <paramref name="name"/> of
    /// <paramref name="declaring"/>. What looks like a call is resolved, because the bytes of an operand can look the same.
    /// </summary>
    private static bool Calls(MethodBase method, Type declaring, string name)
    {
        foreach (MethodBase body in WithClosures(method))
        {
            byte[]? il = body.GetMethodBody()?.GetILAsByteArray();
            if (il == null)
            {
                continue;
            }

            for (int i = 0; i + 4 < il.Length; i++)
            {
                if (il[i] != 0x28 && il[i] != 0x6F)
                {
                    continue;
                }

                int token = il[i + 1] | (il[i + 2] << 8) | (il[i + 3] << 16) | (il[i + 4] << 24);
                try
                {
                    MethodBase? resolved = body.Module.ResolveMethod(
                        token, body.DeclaringType?.GetGenericArguments(), body.IsGenericMethod ? body.GetGenericArguments() : null);
                    Type? owner = resolved?.DeclaringType;
                    bool typeMatches = owner == declaring
                        || (owner != null && declaring.IsGenericType && owner.IsGenericType
                            && owner.GetGenericTypeDefinition() == declaring.GetGenericTypeDefinition()
                            && owner.GetGenericArguments().SequenceEqual(declaring.GetGenericArguments()));
                    if (typeMatches && resolved!.Name == name)
                    {
                        return true;
                    }
                }
                catch (ArgumentException)
                {
                    // No call: the bytes only looked like one.
                }
            }
        }

        return false;
    }

    private static IEnumerable<MethodBase> WithClosures(MethodBase method)
    {
        yield return method;
        Type? type = method.DeclaringType;
        if (type == null)
        {
            yield break;
        }

        const BindingFlags all = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance
            | BindingFlags.Static | BindingFlags.DeclaredOnly;
        string marker = "<" + method.Name + ">";
        foreach (Type nested in type.GetNestedTypes(BindingFlags.NonPublic))
        {
            foreach (MethodBase closure in nested.GetMethods(all).Where(m => m.Name.StartsWith(marker, StringComparison.Ordinal)))
            {
                yield return closure;
            }
        }

        foreach (MethodBase local in type.GetMethods(all).Where(m => m.Name.StartsWith(marker, StringComparison.Ordinal)))
        {
            yield return local;
        }
    }
}
