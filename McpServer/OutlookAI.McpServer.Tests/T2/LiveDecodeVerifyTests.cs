// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A hit of the index leads to its mail. Hits from every indexed store have to open as an item whose subject and time are
/// those of the index row, and nearly all by the first way to it (<see cref="HitLocator"/>), not by the fallback on
/// ItemPathDisplay.
/// <para>
/// The id in the address of an index row has 24 bytes. In a data file it is the mail's own EntryID and opens it. In a cached
/// Exchange mailbox it is an id of the .ost file, which Outlook refuses (0x80040107); there the folders in the address lead
/// to the mail, whose EntryID has 70 bytes. In both it holds the id of the store. McpServer/README.md, load-bearing fact 1,
/// has the whole of it.
/// </para>
/// <para>
/// These tests may start Outlook and never stop it. They write nothing, and give counts, ids, error codes and times, never a
/// subject or a text.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveDecodeVerifyTests
{
    private const int SampleTarget = 25;

    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDecodeVerifyTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// The stores that Windows Search indexes on this machine, from the settings. An empty list is refused
    /// (<see cref="LiveTestSettings.RequireIndexedStores"/>).
    /// </summary>
    private List<string> Indexed => _fixture.Settings.RequireIndexedStores().ToList();

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void HitMapping_25SampledHits_AllOpenAndMatch_AtLeast24ViaPrimaryPath()
    {
        List<IndexHit> samples = SampleHitsAcrossStores();
        Assert.Equal(SampleTarget, samples.Count);

        int primary = 0;
        int fallback = 0;
        int verifiedOpens = 0;
        int uidConfirmed = 0;
        int uidMismatchNonDelegate = 0;
        var perStoreCounts = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
        var locateMillis = new List<long>();

        foreach (IndexHit hit in samples)
        {
            perStoreCounts[hit.StoreDisplayName!] =
                perStoreCounts.TryGetValue(hit.StoreDisplayName!, out int n) ? n + 1 : 1;

            var stopwatch = System.Diagnostics.Stopwatch.StartNew();
            HitLocationResult location = HitLocator.Locate(_fixture.Session, hit);
            stopwatch.Stop();
            locateMillis.Add(stopwatch.ElapsedMilliseconds);

            if (location.EntryId == null)
            {
                _output.WriteLine($"locate FAILED shortId={hit.EntryIdHex} error={location.Error}");
                continue;
            }

            if (location.Tier is HitLocationTier.EntryId or HitLocationTier.UrlSegments)
            {
                primary++;
            }
            else
            {
                fallback++;
            }

            // The EntryID has the store's id in its bytes 4 to 19, and the address of the index row names the same store.
            string realId = location.EntryId;
            if (hit.StoreUidHex != null && realId.Length >= 40
                && string.Equals(realId.Substring(8, 32), hit.StoreUidHex, StringComparison.OrdinalIgnoreCase))
            {
                uidConfirmed++;
            }
            else
            {
                // The index holds a shared mailbox under the account that opens it, with the id of that account's store in
                // the address, while the mail is in a store of its own. So such a hit (store type 1) is led by the folders
                // in its address and never by that id.
                if (hit.StoreType != 1)
                {
                    uidMismatchNonDelegate++;
                }

                _output.WriteLine($"UID mismatch storeType={hit.StoreType} "
                    + $"shortUid={hit.StoreUidHex} realUid={(realId.Length >= 40 ? realId.Substring(8, 32) : realId)}");
            }

            // By its EntryID it has to open as the mail of the index row.
            string storeId = location.StoreId ?? _fixture.GetComStoreId(hit.StoreDisplayName!);
            ComOpenResult? opened = _fixture.Session.TryOpenItem(realId, storeId, out string? openError);
            if (opened == null)
            {
                _output.WriteLine($"re-open FAILED ({openError}) for located id len={realId.Length}");
                continue;
            }

            bool subjectMatches = string.Equals(opened.Subject ?? string.Empty, hit.Subject ?? string.Empty, StringComparison.Ordinal);
            bool timeMatches = opened.ReceivedTime == null ? hit.DateReceivedUtc == null : SameMail.AtOneTime(opened.ReceivedTime, hit.DateReceivedUtc);
            if (subjectMatches && timeMatches)
            {
                verifiedOpens++;
            }
            else
            {
                _output.WriteLine($"verify mismatch shortId={hit.EntryIdHex}: subject={subjectMatches} time={timeMatches}");
            }
        }

        _output.WriteLine("sampled per store: " + string.Join(", ", perStoreCounts.Select(kv => $"{kv.Key}={kv.Value}")));
        _output.WriteLine($"primary(id or UrlSegments)={primary} fallback(ItemPathDisplay)={fallback} "
            + $"verifiedOpens={verifiedOpens}/{SampleTarget} uidConfirmed={uidConfirmed}");
        _output.WriteLine($"locate ms: avg={locateMillis.Average():F0} max={locateMillis.Max()}");

        Assert.True(primary >= SampleTarget - 1,
            $"only {primary}/{SampleTarget} hits mapped by their id or via the primary URL-segment path");
        Assert.Equal(SampleTarget, primary + fallback);
        Assert.Equal(SampleTarget, verifiedOpens);
        // Only a hit in a shared mailbox may name another store.
        Assert.Equal(0, uidMismatchNonDelegate);

        foreach (string store in Indexed)
        {
            Assert.True(perStoreCounts.ContainsKey(store), $"no samples came from store {store}");
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "CachedExchange")]
    [Trait("Writes", "Nothing")]
    public void ShortDecodedId_IsRejectedByGetItemFromID_DiscoveryRecorded()
    {
        // The address of an index row gives an id of 24 bytes, and a cached Exchange mailbox does not open it, so the
        // product goes by the folders there. The next test has the data file, which does open it.
        Assert.Equal(
            DecodedIdOutcome.RejectedAsAnInvalidEntryId,
            ShortDecodedIdExpectation.ExpectedOutcome(DecodedIdStoreFormat.CachedExchange));

        // On the Exchange machine the first of these stores is the test account, which is empty between runs. So this takes
        // the first one that holds mail; it only reads.
        _ = FirstIndexedStoreOf(DecodedIdStoreFormat.CachedExchange);
        IndexHit? hit = null;
        foreach (ComStoreDetail candidate in IndexedStoresOf(DecodedIdStoreFormat.CachedExchange))
        {
            hit = _fixture.Service.Search(new IndexQuery
            {
                Scope = _fixture.GetScope(candidate.DisplayName).StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Top = 1,
            }).Hits.FirstOrDefault();
            if (hit != null)
            {
                break;
            }
        }

        Assert.NotNull(hit);
        Assert.NotNull(hit!.EntryIdHex);

        string storeId = _fixture.GetComStoreId(hit.StoreDisplayName!);
        ComOpenResult? opened = _fixture.Session.TryOpenItem(hit.EntryIdHex!, storeId, out string? error);

        _output.WriteLine($"short-id open: result={(opened == null ? "rejected" : "OPENED")} error={error}");
        Assert.Null(opened);
        Assert.Contains(ShortDecodedIdExpectation.InvalidEntryIdHResult, error ?? string.Empty, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "PstStore")]
    public void ShortDecodedId_OpensAsTheItemItself_OnAPstStore()
    {
        // In a data file the same 24 bytes, which are zero flags, the store's record key and the number of the item, are the
        // mail's own EntryID (<c>Mapi/EntryIdCodec.cs</c>), and open that mail.
        ComStoreDetail store = FirstIndexedStoreOf(DecodedIdStoreFormat.Pst);
        Assert.Equal(
            DecodedIdOutcome.OpensAsTheItemItself,
            ShortDecodedIdExpectation.ExpectedOutcome(DecodedIdStoreFormat.Pst));

        IndexHit? hit = _fixture.Service.Search(new IndexQuery
        {
            Scope = _fixture.GetScope(store.DisplayName).StorePrefix,
            Kinds = KindFilter.MailKindOnly,
            Top = 20,
        }).Hits.FirstOrDefault(h => h.EntryIdHex != null && !string.IsNullOrEmpty(h.Subject) && !IsTransientTestArtifact(h));
        Assert.True(hit != null, "no mail row in the index for the PST store this half measures");

        ComOpenResult? opened = _fixture.Session.TryOpenItem(hit!.EntryIdHex!, store.StoreId, out string? error);

        // An outcome, an error code and two ids, and never the subject.
        _output.WriteLine($"short-id open on a PST: result={(opened == null ? "REJECTED" : "opened")} error={error} "
            + $"decoded={hit.EntryIdHex} opened={opened?.EntryId}");
        Assert.True(
            opened != null,
            "the 24-byte decoded id did NOT open on a PST (" + error + "). The C3 inference is wrong for this store: "
            + "record what GetItemFromID answered before changing anything (Docs/live-tier-on-the-vm.md section 8).");
        Assert.True(
            string.Equals(opened!.EntryId, hit.EntryIdHex, StringComparison.OrdinalIgnoreCase),
            "the decoded id opened an item whose own entry id differs (" + opened.EntryId + ") - it is not the item's id");
        Assert.True(
            string.Equals(opened.Subject ?? string.Empty, hit.Subject ?? string.Empty, StringComparison.Ordinal),
            "the item the decoded id opened is not the item the index row describes (subjects differ)");
    }

    /// <summary>The indexed stores of one kind.</summary>
    private IEnumerable<ComStoreDetail> IndexedStoresOf(DecodedIdStoreFormat format)
    {
        IReadOnlyList<ComStoreDetail> details = _fixture.Session.GetStoreDetails();
        foreach (string name in Indexed)
        {
            ComStoreDetail? detail = details.FirstOrDefault(d =>
                string.Equals(d.DisplayName, name, StringComparison.OrdinalIgnoreCase));
            if (detail != null
                && ShortDecodedIdExpectation.FormatOf(detail.ExchangeStoreType, detail.IsCachedExchange) == format)
            {
                yield return detail;
            }
        }
    }

    private ComStoreDetail FirstIndexedStoreOf(DecodedIdStoreFormat format)
    {
        IReadOnlyList<ComStoreDetail> details = _fixture.Session.GetStoreDetails();
        foreach (string name in Indexed)
        {
            ComStoreDetail? detail = details.FirstOrDefault(d =>
                string.Equals(d.DisplayName, name, StringComparison.OrdinalIgnoreCase));
            if (detail != null
                && ShortDecodedIdExpectation.FormatOf(detail.ExchangeStoreType, detail.IsCachedExchange) == format)
            {
                return detail;
            }
        }

        throw new InvalidOperationException(
            "None of the " + Indexed.Count + " indexed store(s) is a " + format + " store, which this half of the "
            + "short-decoded-id check measures. The cached-Exchange half needs Requires=CachedExchange (the maintainer's "
            + "workstation); the PST half runs on a test guest, whose stores are PSTs.");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void AttachmentHit_ParentMapping_OpensParentWithMatchingAttachment()
    {
        // The index entries of attachments.
        List<IndexHit> attachmentHits = new();
        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            IndexSearchResult result = _fixture.Service.Search(new IndexQuery
            {
                Scope = scope.StorePrefix,
                Admits = h => h.IsAttachmentHit,
                Top = 25,
            });
            attachmentHits.AddRange(result.Hits.Where(h =>
                h.IsAttachmentHit && h.EntryIdHex != null && !string.IsNullOrEmpty(h.AttachmentFileName)));
            if (attachmentHits.Count >= 15)
            {
                break;
            }
        }

        _output.WriteLine($"attachment-entry candidates: {attachmentHits.Count}");
        Assert.True(attachmentHits.Count > 0, "no indexed attachment entries found under any store scope");

        int verified = 0;
        foreach (IndexHit hit in attachmentHits)
        {
            Assert.NotNull(hit.ParentItemUrl); // parent mapping = strip the /at= segment

            HitLocationResult location = HitLocator.Locate(
                _fixture.Session, hit, () => _fixture.Service.FindItem(hit.StorePrefix!, hit.ParentItemUrl!));
            if (location.EntryId == null)
            {
                _output.WriteLine($"parent locate failed ({location.Error})");
                continue;
            }

            string storeId = location.StoreId ?? _fixture.GetComStoreId(hit.StoreDisplayName!);
            IReadOnlyList<string>? names = _fixture.Session.TryGetAttachmentFileNames(
                location.EntryId, storeId, out string? error);
            if (names == null)
            {
                _output.WriteLine($"parent open failed ({error})");
                continue;
            }

            bool fileNameMatches = names.Any(n =>
                string.Equals(n, hit.AttachmentFileName, StringComparison.OrdinalIgnoreCase));
            _output.WriteLine($"parent located tier={location.Tier} attachments={names.Count} fileNameMatch={fileNameMatches}");
            if (fileNameMatches)
            {
                verified++;
                break;
            }
        }

        Assert.True(verified > 0, "no attachment hit could be mapped to a parent message carrying that file name");
    }

    /// <summary>A mail of an earlier test can be in the index after it was deleted, and then leads nowhere.</summary>
    private static bool IsTransientTestArtifact(IndexHit hit)
        => LiveOutlookTestMailer.CarriesSubjectTag(hit.Subject);

    private List<IndexHit> SampleHitsAcrossStores()
    {
        // Recent mail of each store, with a subject, because the search of a folder goes by it. The test mailbox is small
        // and gives what it has; the largest store fills up the rest.
        var samples = new List<IndexHit>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        const int perStore = 9;

        foreach (string storeName in Indexed)
        {
            StoreScopeInfo scope = _fixture.GetScope(storeName);
            IndexSearchResult result = _fixture.Service.Search(new IndexQuery
            {
                Scope = scope.StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Top = perStore * 2,
            });
            foreach (IndexHit hit in result.Hits)
            {
                if (samples.Count(s => string.Equals(s.StoreDisplayName, storeName, StringComparison.OrdinalIgnoreCase)) >= perStore)
                {
                    break;
                }

                if (hit.EntryIdHex != null && !string.IsNullOrEmpty(hit.Subject)
                    && !IsTransientTestArtifact(hit) && seen.Add(hit.EntryIdHex))
                {
                    samples.Add(hit);
                }
            }
        }

        if (samples.Count < SampleTarget)
        {
            StoreScopeInfo biggest = _fixture.StoreScopes.OrderByDescending(s => s.SampleCount).First();
            IndexSearchResult extra = _fixture.Service.Search(new IndexQuery
            {
                Scope = biggest.StorePrefix,
                Kinds = KindFilter.MailKindOnly,
                Top = SampleTarget * 4,
            });
            foreach (IndexHit hit in extra.Hits)
            {
                if (samples.Count >= SampleTarget)
                {
                    break;
                }

                if (hit.EntryIdHex != null && !string.IsNullOrEmpty(hit.Subject)
                    && !IsTransientTestArtifact(hit) && seen.Add(hit.EntryIdHex))
                {
                    samples.Add(hit);
                }
            }
        }

        return samples.Take(SampleTarget).ToList();
    }
}
