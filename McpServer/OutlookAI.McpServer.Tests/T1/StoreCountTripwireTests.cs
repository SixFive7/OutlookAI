// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// When the per-store tripwire of a live run fires. A run may add nothing and remove nothing outside the test mailbox, and
/// mail that arrives during the run must never fail it.
/// <para>
/// A number that went down cannot tell a runaway test from a person who deletes their own mail meanwhile: no look before and
/// after can. Two things can be decided. Mail that was filed in another folder is not lost, and mail that is removed while
/// other mail arrives is lost even though the number stayed the same.
/// </para>
/// </summary>
public sealed class StoreCountTripwireTests
{
    private const string Hub = "hub@example.test";
    private const string Other = "other@example.test";
    private const string DelegateStore = "Someone Else";
    private const string Volatile = StoreCountTripwire.VolatilePrefix;

    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Census(
        params (string Store, (string Folder, int Count)[] Folders)[] stores)
    {
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census =
            new(StringComparer.OrdinalIgnoreCase);
        foreach ((string store, (string Folder, int Count)[] folders) in stores)
        {
            Dictionary<string, FolderCensus> byFolder = new(StringComparer.OrdinalIgnoreCase);
            foreach ((string folder, int count) in folders)
            {
                byFolder[folder] = FolderCensus.CountOnly(count, CensusCountReason.AbovePerFolderLimit);
            }

            census[store] = byFolder;
        }

        return census;
    }

    private static Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> Baseline()
    {
        return Census(
            (Hub, new[] { ("Inbox", 2), ("Sent Items", 21), ("Deleted Items", 0), ("Outbox", 0) }),
            (Other, new[] { ("Inbox", 170), ("Sent Items", 4900), (Volatile + "Sync Issues/Conflicts", 40) }),
            (DelegateStore, new[] { ("Inbox", 99), ("Archive", 6200), (Volatile + "Deleted Items", 20000) }));
    }

    private static void SetCount(
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census,
        string store, string folder, int count)
    {
        ((Dictionary<string, FolderCensus>)census[store])[folder] =
            FolderCensus.CountOnly(count, CensusCountReason.AbovePerFolderLimit);
    }

    private static void SetItems(
        Dictionary<string, IReadOnlyDictionary<string, FolderCensus>> census,
        string store, string folder, params CensusItem[] items)
    {
        ((Dictionary<string, FolderCensus>)census[store])[folder] = FolderCensus.WithItems(items);
    }

    private static CensusItem Item(string id, string? fingerprint = null, bool tagged = false)
    {
        return new CensusItem(id, fingerprint ?? "fp-" + id, tagged);
    }

    [Fact]
    public void NoChange_Passes()
    {
        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), Baseline(), Hub);

        Assert.False(verdict.Failed);
        Assert.Empty(verdict.Failures);
        Assert.Empty(verdict.Notes);
        Assert.Null(verdict.Attribution);
    }

    [Fact]
    public void ItemsLostInADelegateStore_FiresAndNamesStoreFolderAndDelta()
    {
        // What the tripwire is for: items that disappear from a mailbox the suite may only read.
        var after = Baseline();
        SetCount(after, DelegateStore, "Archive", 6177);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.True(verdict.Failed);
        string message = verdict.Describe();
        Assert.Contains("ITEMS LOST", message, StringComparison.Ordinal);
        Assert.Contains(DelegateStore, message, StringComparison.Ordinal);
        Assert.Contains("Archive", message, StringComparison.Ordinal);
        Assert.Contains("6200 -> 6177", message, StringComparison.Ordinal);
        Assert.Contains("-23", message, StringComparison.Ordinal);
    }

    [Fact]
    public void ItemsLostInABusinessStore_Fires()
    {
        var after = Baseline();
        SetCount(after, Other, "Inbox", 169);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("ITEMS LOST", StringComparison.Ordinal));
    }

    [Fact]
    public void ACountedOnlyLoss_SaysItCannotNameTheItems()
    {
        // A folder with too many items to identify is guarded by its number alone, and the message has to admit that it cannot
        // name them.
        var after = Baseline();
        SetCount(after, Other, "Sent Items", 4894);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.Contains(
            verdict.Failures,
            f => f.Contains("WHICH items left is not known", StringComparison.Ordinal));
    }

    [Fact]
    public void MailArrivingElsewhereDuringTheRun_IsNotedNotFailed()
    {
        // Real mail arrives while a live run goes, so more items outside the hub are the normal case.
        var after = Baseline();
        SetCount(after, Other, "Inbox", 173);
        SetCount(after, DelegateStore, "Inbox", 101);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.False(verdict.Failed);
        Assert.Equal(2, verdict.Notes.Count);
        Assert.Contains(verdict.Notes, n => n.Contains("170 -> 173 (+3)", StringComparison.Ordinal));
        Assert.Contains(verdict.Notes, n => n.Contains("99 -> 101 (+2)", StringComparison.Ordinal));
    }

    [Fact]
    public void FolderRemovedOutsideTheHub_Fires()
    {
        var after = Baseline();
        ((Dictionary<string, FolderCensus>)after[Other]).Remove("Sent Items");

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("FOLDER REMOVED", StringComparison.Ordinal)
            && f.Contains("Sent Items", StringComparison.Ordinal));
    }

    [Fact]
    public void FolderAddedOutsideTheHub_Fires()
    {
        var after = Baseline();
        SetCount(after, DelegateStore, "OutlookAI-McpTest-Folder", 1);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("FOLDER ADDED", StringComparison.Ordinal));
    }

    [Fact]
    public void SelfPruningFolders_ShrinkWithoutFailingTheSuite()
    {
        // Deleted Items ages out, junk mail expires, and Outlook writes and removes sync-issue reports by itself. A tripwire that
        // fails on those gets ignored, so they are noted, while ordinary mail folders still fail.
        var after = Baseline();
        SetCount(after, DelegateStore, Volatile + "Deleted Items", 19000);
        ((Dictionary<string, FolderCensus>)after[Other]).Remove(Volatile + "Sync Issues/Conflicts");

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.False(verdict.Failed);
        Assert.Contains(verdict.Notes, n => n.Contains("self-pruning", StringComparison.Ordinal));
        Assert.True(StoreCountTripwire.IsVolatile(Volatile + "Deleted Items"));
        Assert.False(StoreCountTripwire.IsVolatile("Inbox"));
    }

    [Fact]
    public void DelegateHierarchyChurn_IsNotedNotFailed_ButItemLossStillFails()
    {
        // Outlook fetches the folders of somebody else's mailbox bit by bit: one with 450 items was seen to be missing from one
        // census and there in the next. So a folder that comes or goes there says nothing about deletion.
        var after = Baseline();
        ((Dictionary<string, FolderCensus>)after[DelegateStore]).Remove("Archive");
        SetCount(after, DelegateStore, "Archive/Sub", 12);

        Assert.False(StoreCountTripwire.Evaluate(Baseline(), after, Hub, new[] { DelegateStore }).Failed);

        // ...but the same store still fails on items that are gone from a folder both censuses saw, which is what a mass
        // deletion looks like.
        var lost = Baseline();
        SetCount(lost, DelegateStore, "Inbox", 3);
        Assert.True(StoreCountTripwire.Evaluate(Baseline(), lost, Hub, new[] { DelegateStore }).Failed);

        // In a store that is not named as such a mailbox, a folder that disappears is a failure.
        Assert.True(StoreCountTripwire.Evaluate(Baseline(), after, Hub).Failed);
    }

    [Fact]
    public void HubChurn_IsToleratedByThisGuard()
    {
        // The tests add, remove and move tagged items in the hub. The sweep for leftovers and the move and archive tests' own
        // count watch it instead.
        var after = Baseline();
        SetCount(after, Hub, "Inbox", 5);
        SetCount(after, Hub, "Sent Items", 19);
        SetCount(after, Hub, "OutlookAI-McpTest-Folder", 1);
        ((Dictionary<string, FolderCensus>)after[Hub]).Remove("Outbox");

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(Baseline(), after, Hub);

        Assert.False(verdict.Failed);
    }

    [Fact]
    public void AStoreThatVanishesOrAppears_Fires()
    {
        var missing = Baseline();
        missing.Remove(DelegateStore);
        Assert.True(StoreCountTripwire.Evaluate(Baseline(), missing, Hub).Failed);

        var extra = Baseline();
        extra["surprise@example.test"] = new Dictionary<string, FolderCensus>
        {
            ["Inbox"] = FolderCensus.CountOnly(1, CensusCountReason.AbovePerFolderLimit),
        };
        Assert.True(StoreCountTripwire.Evaluate(Baseline(), extra, Hub).Failed);
    }

    [Fact]
    public void WatchedStores_CoverEveryPrimaryAndEveryDelegate()
    {
        LiveTestSettings settings = new()
        {
            TestHubStoreDisplayName = Hub,
            ExpectedStoreDisplayNames = new List<string> { Hub, Other },
            ExpectedDelegateStoreDisplayNames = new List<string> { DelegateStore, "Another Person" },
        };

        IReadOnlyList<string> watched = LiveStoreCountTripwire.WatchedStores(settings);

        Assert.Equal(4, watched.Count);
        Assert.Contains(DelegateStore, watched);
        Assert.Contains("Another Person", watched);
    }

    [Fact]
    public void ARemovedItem_IsNamedByEntryIdAndSaysWhereItWent()
    {
        // Whoever reads the failure needs to know which items, and where they are now: an EntryID that sits in Deleted Items can be
        // looked up in seconds, and "-7" cannot.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a"), Item("id-b"), Item("id-c"));
        SetItems(before, Other, Volatile + "Deleted Items", Item("id-old"));

        var after = Baseline();
        SetItems(after, Other, "Inbox", Item("id-a"), Item("id-b"));
        SetItems(after, Other, Volatile + "Deleted Items", Item("id-old"), Item("id-c-moved", "fp-id-c"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        string message = verdict.Describe();
        Assert.Contains("ITEMS REMOVED", message, StringComparison.Ordinal);
        Assert.Contains("id-c", message, StringComparison.Ordinal);
        Assert.Contains("now in 'Deleted Items (self-pruning)'", message, StringComparison.Ordinal);
    }

    [Fact]
    public void MailFiledIntoAnotherFolderOfTheSameStore_IsNotLoss()
    {
        // What a census before and after can prove and a number cannot: the item is still there, in a folder the same census
        // walked.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a"), Item("id-b"));
        SetItems(before, Other, "Projects");

        var after = Baseline();
        SetItems(after, Other, "Inbox", Item("id-a"));
        SetItems(after, Other, "Projects", Item("id-b-reissued", "fp-id-b"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.False(verdict.Failed);
        Assert.Contains(verdict.Notes, n => n.Contains("filed (not loss)", StringComparison.Ordinal)
            && n.Contains("Projects", StringComparison.Ordinal));
    }

    [Fact]
    public void ARemovalMaskedByAnArrival_StillFires()
    {
        // A number can stay the same while one item is destroyed and another arrives.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a"), Item("id-b"));

        var after = Baseline();
        SetItems(after, Other, "Inbox", Item("id-a"), Item("id-new"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("id-b", StringComparison.Ordinal));
        Assert.Contains(
            verdict.Failures,
            f => f.Contains("not found in any folder this census identified", StringComparison.Ordinal));
    }

    [Fact]
    public void AnItemAlreadySittingInDeletedItems_CannotExplainADeparture()
    {
        // Only an arrival can explain a departure. Otherwise any old item with the same fingerprint would excuse a deletion.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a", "same-fp"));
        SetItems(before, Other, "Projects", Item("id-b", "same-fp"));

        var after = Baseline();
        SetItems(after, Other, "Inbox");
        SetItems(after, Other, "Projects", Item("id-b", "same-fp"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("id-a", StringComparison.Ordinal));
    }

    [Fact]
    public void OneArrivalCannotExcuseTwoDepartures()
    {
        // An arrival explains one departure at most, so one move cannot account for a folder that lost two items.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a", "fp-x"), Item("id-b", "fp-x"));
        SetItems(before, Other, "Projects");

        var after = Baseline();
        SetItems(after, Other, "Inbox");
        SetItems(after, Other, "Projects", Item("id-moved", "fp-x"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("lost 1 item(s)", StringComparison.Ordinal));
        Assert.Contains(verdict.Notes, n => n.Contains("filed (not loss)", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void AnArrivalThatKeptItsId_IsThatItem_AndNotAlsoTheOneThatLooksLikeIt(bool filedFirst)
    {
        // Two mails that look the same leave the Inbox. One comes to the Archive and keeps its id, as in a data file. The other
        // is gone, whichever of the two is looked at first.
        CensusItem filed = Item("id-filed", "twin");
        CensusItem gone = Item("id-gone", "twin");
        var baseline = Baseline();
        SetItems(baseline, Other, "Inbox", filedFirst ? new[] { filed, gone } : new[] { gone, filed });
        SetItems(baseline, Other, "Archive");

        var after = Baseline();
        SetItems(after, Other, "Inbox");
        SetItems(after, Other, "Archive", filed);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(baseline, after, Hub);

        string failure = Assert.Single(verdict.Failures);
        Assert.Contains("lost 1 item(s)", failure, StringComparison.Ordinal);
        Assert.Contains("id-gone", failure, StringComparison.Ordinal);
        Assert.DoesNotContain("id-filed", failure, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData(true)]
    [InlineData(false)]
    public void ALossThatWasListedAtOneCount_AndOnlyCountedAtTheNext_IsStillThatLoss(bool listedFirst)
    {
        var baseline = Baseline();
        SetItems(baseline, Other, "Inbox", Item("a"), Item("b"));
        var listed = Baseline();
        SetItems(listed, Other, "Inbox", Item("a"));
        var counted = Baseline();
        SetCount(counted, Other, "Inbox", 1);

        TripwireVerdict first = StoreCountTripwire.Evaluate(baseline, listedFirst ? listed : counted, Hub);
        TripwireVerdict again = StoreCountTripwire.Evaluate(baseline, listedFirst ? counted : listed, Hub);

        Assert.True(TripwireRetryLadder.Resolve(first, new SameEveryTime(again), TripwireRetryPolicy.ReadOnlyProduction).Failed);
    }

    /// <summary>Counts again with the same outcome each time, and waits for nothing.</summary>
    private sealed class SameEveryTime : ITripwireRetrySource
    {
        private readonly TripwireVerdict _verdict;

        internal SameEveryTime(TripwireVerdict verdict) => _verdict = verdict;

        public void Wait(TimeSpan gap)
        {
        }

        public TripwireVerdict ReCensus(int attempt) => _verdict;
    }

    [Fact]
    public void ATaggedItemLeavingAMailboxTheSuiteMayNotWriteTo_IsAttributedToTheSuite()
    {
        // The one case that says who did it: an item with the live tests' own tag, in a store they may not write to.
        var before = Baseline();
        SetItems(before, DelegateStore, "Inbox", Item("id-a"), Item("id-tagged", tagged: true));

        var after = Baseline();
        SetItems(after, DelegateStore, "Inbox", Item("id-a"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.NotNull(verdict.Attribution);
        Assert.Contains("ATTRIBUTION: THE SUITE", verdict.Attribution!, StringComparison.Ordinal);
        Assert.Contains(LiveOutlookTestMailer.SubjectTag, verdict.Describe(), StringComparison.Ordinal);
        Assert.Contains(verdict.Failures, f => f.Contains("TEST-TAGGED", StringComparison.Ordinal));
    }

    [Fact]
    public void AnUntaggedRemoval_SaysTheActorIsUndecidableAndStillFails()
    {
        // It fails, and it says that it cannot tell a person from a runaway test.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a"), Item("id-b"));

        var after = Baseline();
        SetItems(after, Other, "Inbox", Item("id-a"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.NotNull(verdict.Attribution);
        Assert.Contains("ATTRIBUTION: undecidable", verdict.Attribution!, StringComparison.Ordinal);
        Assert.Contains(
            "cannot name the actor", verdict.Attribution!, StringComparison.Ordinal);
    }

    [Fact]
    public void AFolderIdentifiedOnOnlyOneSide_FallsBackToTheCountRule()
    {
        // Without the items of both sides only the numbers can be compared, and they still guard the folder.
        var before = Baseline();
        SetItems(before, Other, "Inbox", Item("id-a"), Item("id-b"), Item("id-c"));

        var after = Baseline();
        SetCount(after, Other, "Inbox", 2);

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.True(verdict.Failed);
        Assert.Contains(verdict.Failures, f => f.Contains("ITEMS LOST", StringComparison.Ordinal));

        // ...and that must not invent a loss when the number held.
        var held = Baseline();
        SetCount(held, Other, "Inbox", 3);
        Assert.False(StoreCountTripwire.Evaluate(before, held, Hub).Failed);
    }

    [Fact]
    public void DeparturesInSelfPruningFoldersAndInTheHub_AreNotFailures()
    {
        // Knowing the items does not widen where the guard fires: Deleted Items and the like empty themselves, and the sweep for
        // leftovers watches the hub.
        var before = Baseline();
        SetItems(before, Other, Volatile + "Sync Issues/Conflicts", Item("id-x"), Item("id-y"));
        SetItems(before, Hub, "Inbox", Item("id-hub-1"), Item("id-hub-2"));

        var after = Baseline();
        SetItems(after, Other, Volatile + "Sync Issues/Conflicts", Item("id-x"));
        SetItems(after, Hub, "Inbox", Item("id-hub-1"));

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(before, after, Hub);

        Assert.False(verdict.Failed);
    }

    [Fact]
    public void ManyRemovals_ReportABoundedListAndSayHowManyMore()
    {
        // A mass deletion must not bury its own headline under a thousand EntryIDs.
        List<CensusItem> before = new();
        for (int i = 0; i < 40; i++)
        {
            before.Add(Item("id-" + i));
        }

        var baseline = Baseline();
        SetItems(baseline, Other, "Inbox", before.ToArray());

        var after = Baseline();
        SetItems(after, Other, "Inbox");

        TripwireVerdict verdict = StoreCountTripwire.Evaluate(baseline, after, Hub);

        Assert.True(verdict.Failed);
        string failure = Assert.Single(verdict.Failures, f => f.Contains("ITEMS REMOVED", StringComparison.Ordinal));
        Assert.Contains("lost 40 item(s)", failure, StringComparison.Ordinal);
        Assert.Contains(
            "and " + (40 - StoreCountTripwire.MaxReportedDepartures) + " more",
            failure,
            StringComparison.Ordinal);
    }

    [Fact]
    public void AConfirmingCensus_MatchesOnTheSubjectOfTheFailure_NotOnItsTallies()
    {
        // What looks like a loss is looked at again, and only what fails both times is reported. The two are compared by what
        // failed - the kind, the store and the folder - and not by the message. That holds numbers that move when one mail lands
        // between the two looks, and a real mass deletion would then pass for noise.
        var baseline = Baseline();
        SetItems(baseline, Other, "Inbox", Item("id-a"), Item("id-b"));

        var after = Baseline();
        SetItems(after, Other, "Inbox", Item("id-a"));

        var confirmation = Baseline();
        SetItems(confirmation, Other, "Inbox", Item("id-a"), Item("id-arrived-since"));

        TripwireVerdict first = StoreCountTripwire.Evaluate(baseline, after, Hub);
        TripwireVerdict second = StoreCountTripwire.Evaluate(baseline, confirmation, Hub);

        Assert.True(first.Failed);
        Assert.True(second.Failed);

        // The messages differ, because the second census saw an arrival.
        Assert.NotEqual(first.Failures.Single(), second.Failures.Single());
        Assert.Empty(first.Failures.Intersect(second.Failures, StringComparer.Ordinal));

        // The keys agree, so the loss is confirmed.
        Assert.Equal(first.FailureRecords.Single().Key, second.FailureRecords.Single().Key);
    }

    [Fact]
    public void FailureKeys_SeparateTheKindTheStoreAndTheFolder()
    {
        var baseline = Baseline();
        SetItems(baseline, Other, "Inbox", Item("id-a"));

        var after = Baseline();
        SetItems(after, Other, "Inbox");

        TripwireFailure failure = Assert.Single(StoreCountTripwire.Evaluate(baseline, after, Hub).FailureRecords);

        Assert.Equal("items-removed|" + Other + "|Inbox", failure.Key);
        Assert.Contains("ITEMS REMOVED", failure.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void FolderCensus_CountsWhatItWalked()
    {
        FolderCensus walked = FolderCensus.WithItems(new[] { Item("a"), Item("b") });
        Assert.True(walked.HasIdentities);
        Assert.Equal(2, walked.Count);

        FolderCensus counted = FolderCensus.CountOnly(9, CensusCountReason.AbovePerFolderLimit);
        Assert.False(counted.HasIdentities);
        Assert.Equal(9, counted.Count);
        Assert.Null(counted.Items);
    }
}
