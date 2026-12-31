// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;
using OutlookAI.McpServer.Tests.T1;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Phase-2 T2 live acceptance (v3.MD section 0.6): search-to-read round-trips on real
/// hits across all three stores, truncation flags on a >100 KB mail, attachment save
/// from an index document hit, exact list_accounts (3 accounts + delegates distinct +
/// online-only flags), list_folders, thread on both paths, and outlook_health. Logging is
/// content-free for business stores (S4): counts, ids, timings, booleans only.
/// </summary>
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveMailServiceTests
{
    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveMailServiceTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    /// <summary>
    /// The stores the index tier measures - the settings' INDEXED list, refused rather than empty
    /// (see <see cref="LiveTestSettings.RequireIndexedStores"/>). Every test here that searches the
    /// index store by store reads this; <c>ListAccounts_ExactAccountsDelegatesAndFlags</c> keeps the
    /// WATCHED list, because what it pins is the profile's account and store set, not the index.
    /// </summary>
    private List<string> Indexed => _fixture.Settings.RequireIndexedStores().ToList();

    /// <summary>
    /// Q113 (a) on a real index: every indexed store of this profile - all of them data files on a
    /// test guest, none Exchange - is tied to its index store by its OWN name AND its hash, and a
    /// search scoped to it reaches that index store and comes back with its mail under its own
    /// name. Read-only: health and index-only searches. A store the rule could not tie would read
    /// <c>none</c> here and have its search refused - which is what a root-folder name
    /// that differs from the index's spelling would do, the one input this rule adds that no
    /// earlier guest run read.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "PstStore")]
    public void StoreMap_EveryIndexedStore_IsMatchedByItsOwnNameAndHash_InHealthAndInAScopedSearch()
    {
        _ = Service.ListAccounts(); // Outlook up, as the health test makes sure of
        HealthOutcome report = Service.Health();
        IReadOnlyList<StoreStaleness> rows = report.Index.PerStore ?? Array.Empty<StoreStaleness>();
        Assert.True(rows.Count > 0, "outlook_health returned no per-store rows (no store map was built)");
        Assert.DoesNotContain(rows, r => r.MatchedBy == "ambiguous");

        for (int i = 0; i < Indexed.Count; i++)
        {
            string store = Indexed[i];
            StoreStaleness row = Assert.Single(rows, r => string.Equals(r.Store, store, StringComparison.OrdinalIgnoreCase));
            _output.WriteLine("indexed store #" + i + ": matchedBy=" + row.MatchedBy + " matchedInput=" + row.MatchedInput
                + " inLocalIndex=" + row.InLocalIndex + " note=" + (row.MatchNote == null ? "none" : "present"));
            Assert.Equal("nameAndHash", row.MatchedBy);
            Assert.Equal("entryId", row.MatchedInput);
            Assert.False(string.IsNullOrEmpty(row.IndexStore));
            Assert.True(row.InLocalIndex);

            SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
            {
                IndexOnly = true,
                StoreId = LiveIds.StoreId(Service, store),
                IncludeAttachmentHits = false,
                Top = 3,
            });
            _output.WriteLine("indexed store #" + i + ": scoped search hits=" + outcome.Hits.Count);
            Assert.NotEmpty(outcome.Hits);
            Assert.All(outcome.Hits, h => Assert.Equal(store, h.Store, ignoreCase: true));
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void RoundTrip_SearchThenRead_TenHitsAcrossStores()
    {
        List<HitSummary> hits = new();
        foreach (string store in Indexed)
        {
            SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
            {
                IndexOnly = true,
                StoreId = LiveIds.StoreId(Service, store),
                IncludeAttachmentHits = false,
                Top = 8,
            });
            hits.AddRange(outcome.Hits.Where(h => !string.IsNullOrEmpty(h.Subject)).Take(4));
            _output.WriteLine($"store hits sampled: {outcome.Hits.Count} (indexMs={outcome.IndexElapsedMs})");
        }

        hits = hits.Take(10).ToList();
        if (hits.Count < 10)
        {
            SearchOutcome extra = Service.SearchWhenReady(new SearchRequest
            {
                IndexOnly = true,
                StoreId = LiveIds.StoreId(Service, Indexed[0]),
                IncludeAttachmentHits = false,
                Top = 30,
            });
            hits.AddRange(extra.Hits.Where(h => !string.IsNullOrEmpty(h.Subject) && hits.All(x => x.Id != h.Id))
                .Take(10 - hits.Count));
        }

        Assert.Equal(10, hits.Count);

        var readMillis = new List<long>();
        int succeeded = 0;
        foreach (HitSummary hit in hits)
        {
            Stopwatch stopwatch = Stopwatch.StartNew();
            ReadOutcome read = Service.Read(hit.Id, maxBodyChars: 2000);
            stopwatch.Stop();
            readMillis.Add(stopwatch.ElapsedMilliseconds);

            Assert.True(read.EntryId.Length >= 48, "read must return a real EntryID");
            Assert.Equal(hit.Subject, read.Subject);
            if (hit.ReceivedUtc.HasValue && read.ReceivedUtc.HasValue)
            {
                Assert.True(Math.Abs((hit.ReceivedUtc.Value - read.ReceivedUtc.Value).TotalSeconds) <= 5,
                    "read ReceivedUtc must match the index row within 5 s");
            }

            Assert.True(read.BodyTotalChars >= read.Body.Length);
            succeeded++;
            _output.WriteLine($"read ok id={hit.Id} locate={read.LocatedVia} locateMs={read.LocateMs ?? 0} totalMs={stopwatch.ElapsedMilliseconds} bodyChars={read.BodyTotalChars}");
        }

        Assert.Equal(10, succeeded);
        _output.WriteLine($"read ms: avg={readMillis.Average():F0} max={readMillis.Max()}");

        // Located EntryIDs are cached: a repeat read must skip the locate cost entirely. Timed on a
        // hit from the LARGEST indexed store (decided 2026-09-24; T1/LatencyTargetTests holds it
        // there) - it used to be hits[0], which comes from the FIRST indexed store, on a guest the
        // few-dozen-item hub, where a two-second bound on anything is met by construction.
        (IReadOnlyList<LiveStoreSize> sizes, string largest) = LiveLatencyTarget.Measure(_fixture.Settings);
        _output.WriteLine(LiveLatencyTarget.Describe(sizes, largest));
        HitSummary? timedHit = hits.FirstOrDefault(h => string.Equals(h.Store, largest, StringComparison.OrdinalIgnoreCase));
        Assert.True(timedHit != null, $"none of the {hits.Count} hits read came from the largest indexed store '{largest}'");
        Stopwatch cached = Stopwatch.StartNew();
        ReadOutcome again = Service.Read(timedHit!.Id, maxBodyChars: 500);
        cached.Stop();
        Assert.Equal("cached", again.LocatedVia);
        _output.WriteLine($"cached re-read ms: {cached.ElapsedMilliseconds}");
        Assert.True(cached.ElapsedMilliseconds < 2000, "cached re-read should be fast");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void Read_BodyOffsetPaging_TilesTheBody_FromTheCachedExtraction()
    {
        // A real mail with a body long enough to window (>= 120 chars).
        ReadOutcome? full = null;
        foreach (string store in Indexed)
        {
            SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
            {
                IndexOnly = true,
                StoreId = LiveIds.StoreId(Service, store),
                IncludeAttachmentHits = false,
                Top = 15,
            });
            foreach (HitSummary hit in outcome.Hits.Where(h => !string.IsNullOrEmpty(h.Subject)))
            {
                ReadOutcome candidate;
                try
                {
                    candidate = Service.Read(hit.Id, maxBodyChars: 2000);
                }
                catch (InvalidOperationException)
                {
                    continue; // residual index row - skip
                }

                if (candidate.BodyTotalChars >= 120)
                {
                    full = candidate;
                    break;
                }
            }

            if (full != null)
            {
                break;
            }
        }

        Assert.True(full != null, "no mail with a >=120-char body found in the sampled hits");
        string reference = full!.Body.Substring(0, 100);

        // read prints its folder as list_folders does (decided 2026-11-18): the names from the top of the store
        // down, joined by '/', never Outlook's FolderPath with the store's name, backslashes and escapes.
        FolderView? listed = LiveIds.Folders(Service, full.Store!)
            .FirstOrDefault(f => string.Equals(f.FolderId, full.FolderId, StringComparison.Ordinal));
        Assert.True(listed != null, "list_folders shows no folder with the read mail's folderId");
        Assert.Equal(listed!.Path, full.Folder);
        _output.WriteLine("read's folder is the path list_folders gives for its folderId (" + full.Folder!.Count(c => c == '/') + " separator(s))");

        // Window 1 (offset 0): first 50 chars, more flagged, offset omitted.
        ReadOutcome window1 = Service.Read(full.EntryId, maxBodyChars: 50);
        Assert.Equal(reference.Substring(0, 50), window1.Body);
        Assert.Null(window1.BodyOffset);
        Assert.True(window1.BodyTruncated);
        Assert.Equal(full.BodyTotalChars, window1.BodyTotalChars);

        // Window 2 (continuation): served from the cached extraction, tiles exactly.
        ReadOutcome window2 = Service.Read(full.EntryId, maxBodyChars: 50, includeHeaders: false, maxHeaderChars: MailService.HeaderCharsDefault, bodyOffset: 50);
        Assert.Equal(50, window2.BodyOffset);
        Assert.Equal(reference.Substring(50, 50), window2.Body);
        Assert.Equal(full.BodyTotalChars, window2.BodyTotalChars);
        Assert.Equal(window2.BodyTruncated, full.BodyTotalChars > 100);

        // The two windows tile the reference prefix with no seam.
        Assert.Equal(reference, window1.Body + window2.Body);

        // Offset beyond the end: empty window, nothing more.
        ReadOutcome beyond = Service.Read(full.EntryId, maxBodyChars: 50, includeHeaders: false, maxHeaderChars: MailService.HeaderCharsDefault, bodyOffset: (int)full.BodyTotalChars + 10);
        Assert.Equal(string.Empty, beyond.Body);
        Assert.False(beyond.BodyTruncated);
        Assert.Equal((int?)full.BodyTotalChars, beyond.BodyOffset);

        _output.WriteLine($"body paging: total={full.BodyTotalChars} tiling ok, beyond-end ok");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void Truncation_MailOver100KB_FlagsAndTotalsCorrect()
    {
        const int cap = 20000;
        ReadOutcome? bigRead = null;
        foreach (string store in Indexed)
        {
            List<HitSummary> candidates;
            try
            {
                candidates = Service.SearchWhenReady(new SearchRequest
                {
                    IndexOnly = true,
                    StoreId = LiveIds.StoreId(Service, store),
                    IncludeAttachmentHits = false,
                    OrderBySizeDescending = true,
                    HasAttachments = false,
                    Top = 15,
                }).Hits.ToList();
            }
            catch (Exception ex) when (ex is not Xunit.Sdk.XunitException)
            {
                // ORDER BY System.Size unsupported would surface here - fall back to a
                // date-ordered pull filtered by size.
                _output.WriteLine($"size ordering failed ({ex.GetType().Name}); falling back to client-side size filter");
                candidates = Service.SearchWhenReady(new SearchRequest
                {
                    IndexOnly = true,
                    StoreId = LiveIds.StoreId(Service, store),
                    IncludeAttachmentHits = false,
                    HasAttachments = false,
                    Top = 100,
                }).Hits.Where(h => (h.SizeBytes ?? 0) > 100_000).ToList();
            }

            foreach (HitSummary hit in candidates.Where(h => (h.SizeBytes ?? 0) > 100_000).Take(6))
            {
                ReadOutcome read = Service.Read(hit.Id, maxBodyChars: cap);
                _output.WriteLine($"candidate size={hit.SizeBytes} bodyTotal={read.BodyTotalChars} origin={read.BodyOrigin}");
                if (read.BodyTotalChars > 100_000)
                {
                    bigRead = read;
                    break;
                }
            }

            if (bigRead != null)
            {
                break;
            }
        }

        Assert.NotNull(bigRead);
        Assert.True(bigRead!.BodyTruncated, "a >100 KB body must be flagged truncated at a 20 KB cap");
        Assert.Equal(cap, bigRead.Body.Length);
        Assert.True(bigRead.BodyTotalChars > 100_000);
        _output.WriteLine($"truncation verified: total={bigRead.BodyTotalChars} returned={bigRead.Body.Length} truncated={bigRead.BodyTruncated}");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "GeneratedPopulation")]
    public void AttachmentHit_ReadParent_SaveToScratch()
    {
        // As an agent comes to one: the latest mails with an attachment, and then a search for the name of a file in one of them.
        HitSummary? attachmentHit = null;
        foreach (string storeId in Indexed.Select(store => LiveIds.StoreId(Service, store)))
        {
            SearchOutcome mails = Service.SearchWhenReady(new SearchRequest { IndexOnly = true, StoreId = storeId, HasAttachments = true, Top = 10 });
            string? name = mails.Hits.SelectMany(h => Service.Read(h.Id, maxBodyChars: 0).Attachments).Select(a => a.FileName).FirstOrDefault(n => !string.IsNullOrEmpty(n));
            attachmentHit = name == null
                ? null
                : Service.SearchWhenReady(new SearchRequest { IndexOnly = true, StoreId = storeId, Query = name, Top = MailService.SearchTopCap }).Hits
                    .FirstOrDefault(h => h.IsAttachmentHit && string.Equals(h.AttachmentFileName, name, StringComparison.OrdinalIgnoreCase));
            if (attachmentHit != null)
            {
                break;
            }
        }

        Assert.NotNull(attachmentHit);
        _output.WriteLine($"attachment hit: id={attachmentHit!.Id} hasFileName={attachmentHit.AttachmentFileName != null}");

        // read resolves the PARENT mail of an attachment hit.
        ReadOutcome parent = Service.Read(attachmentHit.Id, maxBodyChars: 200);
        Assert.True(parent.Attachments.Count >= 1, "parent mail must list attachments");

        AttachmentView? match = parent.Attachments.FirstOrDefault(a =>
            string.Equals(a.FileName, attachmentHit.AttachmentFileName, StringComparison.OrdinalIgnoreCase));
        Assert.NotNull(match);

        SaveAttachmentOutcome saved = Service.SaveAttachment(attachmentHit.Id, match!.Index);
        try
        {
            Assert.True(File.Exists(saved.SavedPath), "saved attachment file must exist");
            Assert.True(saved.SizeBytes > 0);
            _output.WriteLine($"saved: bytes={saved.SizeBytes} index={saved.AttachmentIndex} dirDefault={saved.SavedPath.StartsWith(AttachmentFileWriter.DownloadFolder, StringComparison.OrdinalIgnoreCase)}");

            string extension = Path.GetExtension(saved.SavedPath).ToLowerInvariant();
            if (extension is ".txt" or ".csv" or ".htm" or ".html" or ".xml" or ".json" or ".eml")
            {
                string content = File.ReadAllText(saved.SavedPath);
                bool grep = content.Contains(_fixture.Settings.ProbeTerm, StringComparison.OrdinalIgnoreCase);
                _output.WriteLine($"text attachment grep for probe term: {grep}");
            }
            else
            {
                _output.WriteLine("binary attachment: content grep covered by the fresh-mode txt round-trip test");
            }
        }
        finally
        {
            ScratchFiles.TryDeleteFile(saved.SavedPath);
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "DelegateStore")]
    [Trait("Writes", "Nothing")]
    public void ListAccounts_ExactAccountsDelegatesAndFlags()
    {
        AccountsOutcome outcome = Service.ListAccounts();

        // Exactly the configured accounts.
        Assert.Equal(_fixture.Settings.ExpectedStoreDisplayNames.Count, outcome.Accounts.Count);
        HashSet<string> expectedAccounts = new(_fixture.Settings.ExpectedStoreDisplayNames, StringComparer.OrdinalIgnoreCase);
        foreach (AccountView account in outcome.Accounts)
        {
            Assert.False(string.IsNullOrWhiteSpace(account.SmtpAddress));
            Assert.Contains(account.SmtpAddress!, expectedAccounts, StringComparer.OrdinalIgnoreCase);
        }

        // Each account's own store present and not delegate-flagged.
        foreach (string store in _fixture.Settings.ExpectedStoreDisplayNames)
        {
            StoreView view = Assert.Single(outcome.Stores, s =>
                string.Equals(s.DisplayName, store, StringComparison.OrdinalIgnoreCase));
            Assert.False(view.IsDelegate, "primary store must not be delegate-flagged");
            Assert.True(view.LocallySearchable);
            Assert.True(view.InLocalIndex == true, "primary store must be visible in the local index");
        }

        // Delegate stores listed DISTINCTLY and flagged.
        Assert.NotEmpty(_fixture.Settings.ExpectedDelegateStoreDisplayNames);
        foreach (string delegateStore in _fixture.Settings.ExpectedDelegateStoreDisplayNames)
        {
            StoreView view = Assert.Single(outcome.Stores, s =>
                string.Equals(s.DisplayName, delegateStore, StringComparison.OrdinalIgnoreCase));
            Assert.True(view.IsDelegate, "delegate cache store must be delegate-flagged");
            Assert.False(view.OnlineOnly);
        }

        // No unexpected stores; on this machine no online-only stores exist, and every
        // store must be flagged locally searchable (D22/D25 flag mechanism verified).
        int expectedTotal = _fixture.Settings.ExpectedStoreDisplayNames.Count
            + _fixture.Settings.ExpectedDelegateStoreDisplayNames.Count;
        Assert.Equal(expectedTotal, outcome.Stores.Count);
        Assert.All(outcome.Stores, s => Assert.False(s.OnlineOnly, "no online-only store expected on this machine"));
        Assert.All(outcome.Stores, s => Assert.True(s.LocallySearchable));

        _output.WriteLine($"accounts={outcome.Accounts.Count} stores={outcome.Stores.Count} "
            + $"delegates={outcome.Stores.Count(s => s.IsDelegate)} onlineOnly={outcome.Stores.Count(s => s.OnlineOnly)}");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void ListFolders_TestHub_FullTree_StableOrder_And_OffsetPaging()
    {
        string hubId = LiveIds.StoreId(Service, _fixture.Settings.TestHubStoreDisplayName);
        FoldersOutcome outcome = Service.ListFolders(hubId);

        StoreFoldersView store = Assert.Single(outcome.Stores);
        Assert.True(store.Folders.Count >= 3, "test hub should expose at least a few folders");
        Assert.All(store.Folders, f => Assert.False(string.IsNullOrWhiteSpace(f.Path)));
        Assert.Contains(store.Folders, f => f.Items.HasValue);
        Assert.Equal(store.Folders.Count, outcome.FolderTotal);
        Assert.False(outcome.Truncated, "the tiny hub store must fit in one page");
        Assert.Null(outcome.NextOffset);
        Assert.Null(outcome.Offset);

        // Stable traversal: a repeat call returns the identical flattened order, and
        // offset=1 returns exactly the same order minus the first folder (live paging
        // proof without needing a >cap store).
        FoldersOutcome repeat = Service.ListFolders(hubId);
        Assert.Equal(
            store.Folders.Select(f => f.Path),
            Assert.Single(repeat.Stores).Folders.Select(f => f.Path));

        FoldersOutcome page1 = Service.ListFolders(hubId, offset: 1);
        Assert.Equal(1, page1.Offset);
        Assert.Equal(outcome.FolderTotal, page1.FolderTotal);
        Assert.Equal(
            store.Folders.Skip(1).Select(f => f.Path),
            Assert.Single(page1.Stores).Folders.Select(f => f.Path));

        _output.WriteLine($"folders={store.Folders.Count} withCounts={store.Folders.Count(f => f.Items.HasValue)} "
            + $"total={outcome.FolderTotal} offsetPagingConsistent=true");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void Thread_IndexPath_AndComFallback()
    {
        // Recent hits with a conversation id from a busy store. SEVERAL of them, on purpose: any single one can be
        // unwalkable right now (a stale index row whose item has moved or gone), and pinning the walk on one arbitrary
        // item pins the corpus, not the contract - it failed exactly that way, twice.
        List<HitSummary> candidates = new();
        foreach (string store in Indexed)
        {
            candidates.AddRange(Service.SearchWhenReady(new SearchRequest
            {
                IndexOnly = true,
                StoreId = LiveIds.StoreId(Service, store),
                IncludeAttachmentHits = false,
                Top = 20,
            }).Hits.Where(h => h.ConversationId != null && !string.IsNullOrEmpty(h.Subject)));
            if (candidates.Count >= 5)
            {
                break;
            }
        }

        Assert.NotEmpty(candidates);

        // The index and Outlook together, in the mailbox of the hit: another one that is not complete refuses the call. While
        // Windows Search is at work on that mailbox, Outlook's own conversation answers alone, so the next one is asked a while later.
        HitSummary? seed = null;
        ThreadOutcome? byHit = null;
        foreach (HitSummary candidate in candidates.Take(5))
        {
            byHit = LiveSearches.WhenReady(() => Service.Thread(candidate.ConversationId, candidate.Id, candidate.StoreId), Thread.Sleep);
            _output.WriteLine($"thread(hit) source={byHit.Source} members={byHit.Hits.Count} walked={byHit.Live!.MembersWalked} notWhole={byHit.Live.Error} ms={byHit.ElapsedMs}");
            if (byHit.Live.Performed && byHit.Source == "index")
            {
                seed = candidate;
                break;
            }

            if (byHit.Source != "index")
            {
                Thread.Sleep(TimeSpan.FromSeconds(LiveSearches.SecondsBetween));
            }
        }

        Assert.True(seed != null, "of none of the candidates the index and Outlook gave the conversation together");
        Assert.All(byHit!.Hits, h => Assert.False(string.IsNullOrEmpty(h.Id)));
        Assert.All(byHit.Hits.Where(h => h.Source == "index"), h => Assert.Equal(seed!.ConversationId, h.ConversationId));

        // By the mail's own EntryID the conversation ID is the one Outlook gives, and the index is asked by it: that
        // finds the same conversation only while Outlook and the index write the ID alike.
        string entryId = Service.Read(seed!.Id, maxBodyChars: 0).EntryId;
        ThreadOutcome byMail = LiveSearches.WhenReady(() => Service.Thread(null, entryId, seed.StoreId), Thread.Sleep);
        _output.WriteLine($"thread(EntryID) source={byMail.Source} members={byMail.Hits.Count} ms={byMail.ElapsedMs}");
        Assert.Equal(seed.ConversationId, byMail.ConversationId, ignoreCase: true);
        Assert.Equal(byHit.Hits.Count, byMail.Hits.Count);

        // A conversation id the index does not know, beside a mail that it does: refused, never an answer that lacks what
        // the index holds of the conversation.
        SearchRefusedException refused = Assert.Throws<SearchRefusedException>(
            () => Service.Thread("zzzznonexistentconversationzzzz", seed.Id, seed.StoreId));
        Assert.Equal("notChecked", refused.Refusal.Reason);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    public void OutlookHealth_Live_ReportsProviderStalenessAndPerStoreRows()
    {
        HealthOutcome status = Service.Health();

        Assert.True(status.Index.Provider is "OleDb" or "AdodbCom", $"unexpected provider: {status.Index.Provider}");
        Assert.NotNull(status.Index.NewestIndexedUtc);
        Assert.True(status.Index.AgeMinutes >= 0);
        Assert.NotNull(status.Index.PerStore);
        Assert.True(status.Index.PerStore!.Count >= 3, "per-store staleness must cover at least the 3 account stores");
        Assert.NotNull(status.Advice);
        Assert.NotEmpty(status.Advice!);
        _output.WriteLine($"provider={status.Index.Provider} outlookRunning={status.Outlook.Running} "
            + $"ageMin={status.Index.AgeMinutes:F1} perStore={status.Index.PerStore.Count}");
    }
}
