// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The product's index queries against the real Windows Search index: what they return, and in under two seconds.
/// Read-only. The output holds counts, ids, times and yes or no, never a subject or a body.
/// </summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveIndexSearchTests
{
    private const int MaxQueryMs = 2000;

    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveIndexSearchTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// The stores the index tests measure: the settings' list of indexed stores, never the watched one, and a refusal
    /// when it is empty (<see cref="LiveTestSettings.RequireIndexedStores"/>).
    /// </summary>
    private List<string> Indexed => _fixture.Settings.RequireIndexedStores().ToList();

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void ProviderSelection_OleDbPrimaryPath_IsRecorded()
    {
        _output.WriteLine(_fixture.ProviderReport);

        // OLE DB is the way the index is read; which one was taken is printed.
        Assert.False(string.IsNullOrWhiteSpace(_fixture.ProviderReport));
        Assert.Equal(IndexProviderKind.OleDb, _fixture.Service.Provider);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void ProbeParity_Top5Email_HitsUnder2s()
    {
        IndexSearchResult result = _fixture.Service.Search(new IndexQuery
        {
            Kinds = KindFilter.MailKindOnly,
            Top = 5,
        });

        _output.WriteLine($"rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
        Assert.Equal(5, result.Hits.Count);
        Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void ProbeParity_AllThreeStores_ReturnRowsUnder2s()
    {
        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            IndexSearchResult result = _fixture.Service.Search(new IndexQuery
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Top = 5,
            });

            _output.WriteLine($"store={storeName} rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
            Assert.True(result.Hits.Count > 0, $"store {storeName}: no rows");
            Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "ProbePopulation")]
    public void ProbeParity_McpShapedQuery_ScopeKindContainsOrderBy()
    {
        // A store, a kind, a word and the newest first, 25 at most.
        int totalHits = 0;
        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            IndexSearchResult result = _fixture.Service.Search(new IndexQuery
            {
                Scope = scope.StorePrefix,
                Words = SearchWords.Parse(_fixture.Settings.ProbeTerm, "query"),
                Top = 25,
            });

            _output.WriteLine($"store={storeName} rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
            Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
            totalHits += result.Hits.Count;

            // Newest-first ordering among email hits with dates.
            List<DateTime> dates = result.Hits
                .Where(h => h.DateReceivedUtc.HasValue)
                .Select(h => h.DateReceivedUtc!.Value)
                .ToList();
            for (int i = 1; i < dates.Count; i++)
            {
                Assert.True(dates[i - 1] >= dates[i], "hits not ordered newest-first");
            }
        }

        Assert.True(totalHits > 0, "probe term produced no hits in any store");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void ProbeParity_DateRangeQuery_HitsUnder2s()
    {
        // The 30 days before the declared corpus's anchor and not before now, so that every run reads the same rows. With
        // no corpus declared it is the last 30 days (LiveDataWindow; T1/LiveDataWindowTests).
        LiveDateWindow window = LiveDataWindow.Before(_fixture.Settings.Corpus, 30, DateTime.UtcNow);
        IndexSearchResult result = _fixture.Service.Search(new IndexQuery
        {
            Kinds = KindFilter.MailKindOnly,
            ReceivedOnOrAfterUtc = window.OnOrAfterUtc,
            ReceivedBeforeUtc = window.BeforeUtc,
            Top = 10,
        });

        _output.WriteLine($"window: {window.Basis}; rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
        Assert.True(result.Hits.Count > 0, $"no mail indexed in {window.Basis}");
        Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void FilterShapes_ReadAndAttachmentFlags_WorkUnder2s()
    {
        // What the filters return is read from the first indexed store, which on a guest is the hub, with attachments and
        // unread mail in it. How long they take is timed on the largest one, because a few dozen mails answer within two
        // seconds whatever the query does. T1/LatencyTargetTests holds it there.
        StoreScopeInfo scope = _fixture.GetScope(Indexed[0]);

        IndexSearchResult unread = _fixture.Service.Search(new IndexQuery
        {
            Scope = scope.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            IsRead = false,
            Top = 5,
        });
        IndexSearchResult withAttachments = _fixture.Service.Search(new IndexQuery
        {
            Scope = scope.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            HasAttachments = true,
            Top = 5,
        });

        _output.WriteLine($"unread rows={unread.Hits.Count} ms={unread.ElapsedMilliseconds}; "
            + $"withAttachments rows={withAttachments.Hits.Count} ms={withAttachments.ElapsedMilliseconds}");

        StoreScopeInfo timed = _fixture.LargestIndexedScope;
        IndexSearchResult unreadTimed = _fixture.Service.Search(new IndexQuery
        {
            Scope = timed.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            IsRead = false,
            Top = 5,
        });
        IndexSearchResult withAttachmentsTimed = _fixture.Service.Search(new IndexQuery
        {
            Scope = timed.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            HasAttachments = true,
            Top = 5,
        });

        AssertTimedOnTheLargestStore(unreadTimed, timed, "unread filter");
        AssertTimedOnTheLargestStore(withAttachmentsTimed, timed, "has-attachments filter");

        // The only assertion here about the filter itself. Over an empty list it would pass without looking at a row, so
        // a store without such a mail is reported.
        Assert.All(
            LivePopulationCoverage.Require(
                _fixture.Settings,
                withAttachments.Hits,
                "an indexed mail item carrying an attachment in the first indexed store",
                "the has-attachments index filter shape check",
                "To exercise it, point the first entry of 'indexedStoreDisplayNames' (or, with that list absent, "
                    + "of 'expectedStoreDisplayNames') at a store "
                    + "whose indexed mail includes at least one message with an attachment.",
                _output.WriteLine),
            h => Assert.NotEqual(false, h.HasAttachments));
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void SenderFilter_PerColumnContains_IndexBackedUnder2s()
    {
        // Any sender address in the recent mail of the first store. The output does not show it.
        StoreScopeInfo scope = _fixture.GetScope(Indexed[0]);
        IndexSearchResult recent = _fixture.Service.Search(new IndexQuery
        {
            Scope = scope.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            Top = 25,
        });
        List<string> candidates = recent.Hits
            .Select(h => h.FromAddress)
            .Where(a => !string.IsNullOrWhiteSpace(a))
            .Select(a => a!)
            .Distinct(StringComparer.OrdinalIgnoreCase)
            .ToList();
        Assert.True(candidates.Count > 0, "no sender addresses in recent hits");

        IndexSearchResult? filtered = null;
        string? filteredOn = null;
        foreach (string candidate in candidates)
        {
            try
            {
                filtered = _fixture.Service.Search(new IndexQuery
                {
                    Scope = scope.StorePrefix,
                    Kinds = KindFilter.MailKindOnly,
                    Sender = SearchWords.Parse(candidate, "from"),
                    Top = 5,
                });
                filteredOn = candidate;
                break;
            }
            catch (ArgumentException)
            {
                // An address too long to search for - try the next.
            }
        }

        Assert.NotNull(filtered);

        _output.WriteLine($"senderFiltered rows={filtered!.Hits.Count} ms={filtered.ElapsedMilliseconds}");
        Assert.True(filtered.Hits.Count > 0, "sender-filtered query returned no rows");

        // The time, on the largest indexed store (T1/LatencyTargetTests holds it there). It may find nothing there,
        // because the measurement corpus has no senders, and a query that finds nothing in a large store is the one that
        // pays for a full scan when the index does not serve it.
        StoreScopeInfo largestScope = _fixture.LargestIndexedScope;
        IndexSearchResult timed = _fixture.Service.Search(new IndexQuery
        {
            Scope = largestScope.StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            Sender = SearchWords.Parse(filteredOn!, "from"),
            Top = 5,
        });
        AssertTimedOnTheLargestStore(timed, largestScope, "sender filter");
    }

    /// <summary>
    /// The one way the filter tests assert a time, and it takes no scope but the largest indexed store's
    /// (<see cref="LiveLatencyTarget"/>). T1/LatencyTargetTests reads from the compiled code that they time through here
    /// and never call <c>Assert.InRange</c> themselves.
    /// </summary>
    private void AssertTimedOnTheLargestStore(IndexSearchResult result, StoreScopeInfo timedOn, string what)
    {
        (IReadOnlyList<LiveStoreSize> sizes, string largest) = LiveLatencyTarget.Measure(_fixture.Settings);
        _output.WriteLine(LiveLatencyTarget.Describe(sizes, largest));
        Assert.True(
            string.Equals(timedOn.StorePrefix, _fixture.GetScope(largest).StorePrefix, StringComparison.OrdinalIgnoreCase),
            $"the {what} latency was timed on '{timedOn.StoreDisplayName}', not on the largest indexed store '{largest}'");
        _output.WriteLine($"{what}: timed on '{largest}' rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
        Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void DelegateStoreSubtree_ReturnsRowsUnder2s()
    {
        List<StoreScopeInfo> withDelegates = _fixture.StoreScopes.Where(s => s.HasDelegateSubtree).ToList();
        _output.WriteLine("delegate subtrees under: "
            + string.Join(", ", withDelegates.Select(s => s.StoreDisplayName)));
        Assert.True(withDelegates.Count >= 1, "no delegate-store subtree (store-type /1/) found in the index");

        IndexSearchResult result = _fixture.Service.Search(new IndexQuery
        {
            Scope = withDelegates[0].StorePrefix + "/1",
            Top = 5,
        });

        _output.WriteLine($"delegate rows={result.Hits.Count} ms={result.ElapsedMilliseconds}");
        Assert.True(result.Hits.Count > 0, "delegate-scoped query returned no rows");
        Assert.InRange(result.ElapsedMilliseconds, 0, MaxQueryMs);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void Staleness_SelfReportsPlausibleFrontier()
    {
        IndexStalenessReport report = _fixture.Service.GetStaleness();

        Assert.NotNull(report.NewestIndexedReceivedUtc);
        Assert.NotNull(report.Age);
        _output.WriteLine($"newestIndexedUtc={report.NewestIndexedReceivedUtc:O} ageMinutes={report.Age!.Value.TotalMinutes:F1}");

        Assert.True(report.NewestIndexedReceivedUtc!.Value.Year >= 2020, "frontier implausibly old");
        // A small clock difference is allowed, but the frontier may not be in the future.
        Assert.True(report.NewestIndexedReceivedUtc.Value <= report.ClockUtc.AddMinutes(5), "frontier lies in the future");

        // That sees a product that reads the index's local time as UTC only while the real frontier is younger than this
        // machine's UTC offset. On a test guest the hub's generated population makes it that young, so a guest that
        // declares one fails here with the repair when the hub is too old. And a frontier older than the population's own
        // newest item is the same misreading the other way, or an index that has not taken in the rebuilt hub yet.
        string? manifest = _fixture.Settings.HubPopulationManifestPath;
        TimeSpan offset = TimeZoneInfo.Local.GetUtcOffset(report.ClockUtc);
        if (manifest != null)
        {
            Assert.True(File.Exists(manifest), $"the hub population manifest the settings name is not there: {manifest}");
            HubPopulationFact hub = LiveHubPopulationFreshness.Read(File.ReadLines(manifest));
            (bool fresh, string why) = LiveHubPopulationFreshness.Decide(hub, report.ClockUtc, offset);
            _output.WriteLine(why);
            Assert.True(fresh, why);
            Assert.True(
                report.NewestIndexedReceivedUtc.Value >= hub.NewestDatedUtc - TimeSpan.FromSeconds(2),
                $"the index frontier {report.NewestIndexedReceivedUtc.Value:O} is OLDER than the hub population's own newest "
                + $"item {hub.NewestDatedUtc:O}: either the product reads the index's time shifted back by the UTC offset, or "
                + "the index has not taken the rebuilt hub in yet - Reset-HubPopulation.ps1 waits for it with corpus-indexed");
            return;
        }

        // No generated hub is declared, so the hub is real mail and there is nothing to rebuild. The same limit applies,
        // and is reported.
        TimeSpan margin = LiveHubPopulationFreshness.DiscriminatingAge(offset);
        LivePopulationCoverage.Require(
            _fixture.Settings,
            report.Age!.Value <= margin ? new[] { report.NewestIndexedReceivedUtc.Value } : Array.Empty<DateTime>(),
            $"an index frontier younger than this machine's UTC offset less {LiveHubPopulationFreshness.FrontierFutureTolerance.TotalMinutes:F0} min ({margin.TotalMinutes:F0} min)",
            "the local-time half of the frontier check",
            "On a test guest declare the hub population (hubPopulationManifestPath) and rebuild it before the run with "
                + "Testbed/guest/Reset-HubPopulation.ps1; elsewhere, run where mail has arrived within the last hour.",
            _output.WriteLine);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void StoreDiscovery_FindsAllExpectedStores()
    {
        _output.WriteLine("discovered scopes: "
            + string.Join(", ", _fixture.StoreScopes.Select(s => $"{s.StoreDisplayName}({s.SampleCount})")));

        foreach (string expected in Indexed)
        {
            Assert.NotNull(_fixture.GetScope(expected));
        }
    }
}
