using System.Text.RegularExpressions;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The artifact ledger (stream K2, question 9 (a), decided by the coordinator on 2026-12-16): every item a live test made,
/// changed, read or deleted by its EntryID is recorded with its store and marker, and the sweep at the end of the run looks
/// each one up by that EntryID after the folders' sweep, because after the crash of 2026-12-16 an item opened by its
/// EntryID while no folder's table listed it. These pin the pure parts - the ledger, the purge's decision, the lines the
/// guest runner reads, the watch on OUTLOOK.EXE - and, by reading the sources, that every helper records after its guard,
/// that the end of every collection sweeps, and that the suite's own stops are the only ends it does not report.
/// </summary>
public sealed class LiveArtifactLedgerTests
{
    private const string Hub = "tier@vm.invalid";
    private const string Marker = "oaix20261216063000a1b2c3d4";

    private static readonly string Tagged = LiveOutlookTestMailer.SubjectTag + " draft " + Marker;

    // ------------------------------------------------------------------ the ledger

    [Fact]
    public void Record_KeepsOneEntryPerEntryId_InAnyLetterCase_AndMergesItsMarkers()
    {
        ArtifactLedger ledger = new();
        ledger.Record(Hub, "00AABB", Marker, "First");
        ledger.Record("other@vm.invalid", "00aabb", "q9" + "0123456789abcd", "Second");
        ledger.Record(Hub, "00AABB", Marker, "Third");

        LedgerEntry entry = Assert.Single(ledger.Snapshot());
        Assert.Equal(Hub, entry.Store);
        Assert.Equal("00AABB", entry.EntryId);
        Assert.Equal(new[] { Marker, "q90123456789abcd" }, entry.Markers);
        Assert.Equal("First", entry.Via);
        Assert.Equal(0, ledger.Skipped);
    }

    [Fact]
    public void Record_NeverThrows_TakesNoBlankId_AndCountsWhatItCannotTake()
    {
        ArtifactLedger ledger = new();
        ledger.Record(Hub, null, Marker, "x");
        ledger.Record(Hub, "   ", Marker, "x");
        ledger.Record(null, "01", Marker, "x");
        ledger.Record(" ", "02", Marker, "x");
        ledger.Record(Hub, "03", null, "x");
        ledger.Record(Hub, "04", "short", "x");
        ledger.Record(Hub, "05", "   " + "12345678901" + "  ", "x");

        Assert.Equal(0, ledger.Count);
        Assert.Equal(5, ledger.Skipped);
    }

    [Fact]
    public void For_IsOneStoresEntries_InTheOrderRecorded_AnyLetterCase()
    {
        ArtifactLedger ledger = new();
        ledger.Record(Hub, "01", Marker, "a");
        ledger.Record("other@vm.invalid", "02", Marker, "b");
        ledger.Record(Hub, "03", Marker, "c");

        Assert.Equal(new[] { "01", "03" }, ledger.For("TIER@VM.INVALID").Select(e => e.EntryId));
        Assert.Empty(ledger.For("nobody@vm.invalid"));
    }

    // ------------------------------------------------------------------ the purge's decision

    [Theory]
    [InlineData(LedgerItemReading.NotFound, true, LedgerAction.NothingToDo)]
    [InlineData(LedgerItemReading.InDeletedItems, false, LedgerAction.LookOnly)]
    [InlineData(LedgerItemReading.Elsewhere, false, LedgerAction.LookOnly)]
    [InlineData(LedgerItemReading.InDeletedItems, true, LedgerAction.Delete)]
    [InlineData(LedgerItemReading.Elsewhere, true, LedgerAction.MoveThenDelete)]
    public void Decide_DeletesOnlyWhatOpenedInAStoreItMayDeleteFrom(LedgerItemReading reading, bool mayDelete, LedgerAction expected)
    {
        Assert.Equal(expected, LedgerPurgePlan.Decide(reading, Tagged, new[] { Marker }, mayDelete));
    }

    [Theory]
    [InlineData(LedgerItemReading.NotFound, LedgerAction.NothingToDo)]
    [InlineData(LedgerItemReading.InDeletedItems, LedgerAction.Delete)]
    [InlineData(LedgerItemReading.Elsewhere, LedgerAction.LeaveForWantOfAMove)]
    public void Decide_InAStoreGrantedDeletesButNoMove_DeletesOnlyInDeletedItems(LedgerItemReading reading, LedgerAction expected)
    {
        // The identity tests' store (2026-12-16): drafts and deletes, never a move.
        Assert.Equal(expected, LedgerPurgePlan.Decide(reading, Tagged, new[] { Marker }, mayDelete: true, mayMove: false));
        Assert.Equal(LedgerAction.Refuse, LedgerPurgePlan.Decide(reading == LedgerItemReading.NotFound ? LedgerItemReading.Elsewhere : reading, "untagged " + Marker, new[] { Marker }, mayDelete: true, mayMove: false));
    }

    [Theory]
    [InlineData("IPM.Contact", true)]
    [InlineData("IPM.DistList", true)]
    [InlineData("ipm.appointment", true)]
    [InlineData("IPM.Note", false)]
    [InlineData(null, false)]
    public void WhereAStoreTakesContactsButNoMove_OnlyAContactOrAnAppointmentIsMoved(string? messageClass, bool moved)
    {
        StoreWriteAllowlist guest = new(Hub, new[] { "identity@vm.invalid", "Corpus A" }, null, new[] { "Corpus A" }, contactsInIdentityStores: true);

        Assert.Equal(moved, LedgerPurgePlan.MayMove(guest, "identity@vm.invalid", messageClass));
        Assert.True(LedgerPurgePlan.MayMove(guest, Hub, messageClass));
        Assert.False(LedgerPurgePlan.MayMove(guest, "Corpus A", messageClass));
        Assert.False(LedgerPurgePlan.MayMove(new StoreWriteAllowlist(Hub, new[] { "identity@vm.invalid" }), "identity@vm.invalid", messageClass));
    }

    [Fact]
    public void TheLine_CountsWhatWasLeftForWantOfAMove_AndTheRefusalSaysSo()
    {
        LedgerSweepTally tally = new("identity@vm.invalid", mayDelete: true, LedgerSweepTally.AfterTheFolders) { LookedUp = 2, Found = 1, Still = 1, NotMoved = 1 };

        Assert.Equal(
            "ledger sweep[identity@vm.invalid] after the folders were swept: 2 looked up by EntryID, 1 found, 0 removed, 0 refused, 1 STILL IN THE STORE (1 left where they were, outside Deleted Items in a store granted no move)",
            tally.Line());
        Assert.Contains(", 1 left outside Deleted Items in a store granted no move). ", tally.Refusal(), StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("no tag at all " + Marker)]
    [InlineData("OutlookAI-McpTest without its brackets " + Marker)]
    [InlineData("[outlookai-mcptest] in another letter case " + Marker)]
    [InlineData("[OutlookAI-McpTest ] a look-alike " + Marker)]
    [InlineData("[OutlookAI-Corpus] the corpus's tag " + Marker)]
    [InlineData("[OutlookAI-McpTest] the tag and another run's marker oaix20261216063000ffffffff")]
    [InlineData("[OutlookAI-McpTest] the tag and the marker in another letter case OAIX20261216063000A1B2C3D4")]
    [InlineData("[OutlookAI-McpTest] the tag alone")]
    [InlineData(null)]
    public void Decide_RefusesASubjectWithoutTheTagAndARecordedMarker_BothOrdinal(string? subject)
    {
        Assert.Equal(LedgerAction.Refuse, LedgerPurgePlan.Decide(LedgerItemReading.Elsewhere, subject, new[] { Marker }, mayDelete: true));
        Assert.Equal(LedgerAction.Refuse, LedgerPurgePlan.Decide(LedgerItemReading.InDeletedItems, subject, new[] { Marker }, mayDelete: true));
    }

    [Fact]
    public void Decide_TakesAnyOfTheMarkersRecorded_ButNoneShorterThanTheFloor()
    {
        string subject = LiveOutlookTestMailer.SubjectTag + " q9" + "0123456789abcd";

        Assert.Equal(LedgerAction.MoveThenDelete, LedgerPurgePlan.Decide(LedgerItemReading.Elsewhere, subject, new[] { Marker, "q90123456789abcd" }, true));
        Assert.Equal(LedgerAction.Refuse, LedgerPurgePlan.Decide(LedgerItemReading.Elsewhere, subject, new[] { "q9", "0123" }, true));
        Assert.Equal(LedgerAction.Refuse, LedgerPurgePlan.Decide(LedgerItemReading.Elsewhere, subject, Array.Empty<string>(), true));
    }

    // ------------------------------------------------------------------ the lines

    [Fact]
    public void TheLine_IsCountsOnly_AndWhatTheGuestRunnerReads()
    {
        LedgerSweepTally tally = new(Hub, mayDelete: true, LedgerSweepTally.AfterTheFolders) { LookedUp = 52 };

        Assert.Equal(
            "ledger sweep[tier@vm.invalid] after the folders were swept: 52 looked up by EntryID, 0 found, 0 removed, 0 refused, 0 still in the store",
            tally.Line());
        Assert.Null(tally.Refusal());
        Assert.Matches(new Regex(@"^ledger sweep\[[^\]]*\] (.+?): (\d+) looked up by EntryID, (\d+) found, (\d+) removed, (\d+) refused, (\d+) (?:still in the store|STILL IN THE STORE)"), tally.Line());
    }

    [Fact]
    public void TheLine_SaysInCapitals_WhatStillOpens_AndTheRefusalCountsIt()
    {
        LedgerSweepTally tally = new(Hub, mayDelete: true, LedgerSweepTally.AfterAnUnexpectedEnd) { LookedUp = 9, Found = 3, Removed = 1, Refused = 2, Still = 2, Errors = 1 };

        Assert.Equal(
            "ledger sweep[tier@vm.invalid] after Outlook ended unexpectedly: 9 looked up by EntryID, 3 found, 1 removed, 2 refused, 2 STILL IN THE STORE (1 purge(s) failed with an error)",
            tally.Line());
        Assert.Equal(
            "LEDGER SWEEP: 2 item(s) this run recorded still open by their EntryID in 'tier@vm.invalid' after Outlook ended unexpectedly (2 refused for want of the tag and a marker they were recorded with, 1 purge(s) failed). The live tier must end with none anywhere (mailbox-safety rule 4) - check the store by hand before running again.",
            tally.Refusal());
    }

    [Fact]
    public void TheLine_SaysWhyACountedStoreWasNotSwept_AndWhatAMissingIdIsWorthOnExchange()
    {
        LedgerSweepTally counted = new("bystander@vm.invalid", mayDelete: false, LedgerSweepTally.AfterRestart);
        LedgerSweepTally exchange = new(Hub, mayDelete: true, LedgerSweepTally.AfterRestart, exchangeStore: true);

        Assert.EndsWith(" - COUNTED, NOT SWEPT (the write allowlist grants no delete on it)", counted.Line(), StringComparison.Ordinal);
        Assert.EndsWith("; on an Exchange store a move gives an item a new EntryID, so an id that no longer opens is not proof the item is gone", exchange.Line(), StringComparison.Ordinal);
        Assert.Contains(" after Outlook restarted: ", exchange.Line(), StringComparison.Ordinal);
    }

    [Fact]
    public void TheEndedLine_NamesTheCollectionAndEachEnd_ByPidAndExitCode()
    {
        string line = LiveArtifactSweep.EndedLine("ComposeSurface", new[] { new OutlookEnd(6068, unchecked((int)0xC0000005)), new OutlookEnd(77, null) });

        Assert.Equal(
            "OUTLOOK ENDED UNEXPECTEDLY in the collection 'ComposeSurface': pid 6068 with exit code 0xC0000005, pid 77 (its exit code not read) - the run's items are swept now, and again once Outlook has been restarted",
            line);
        Assert.StartsWith(LiveArtifactSweep.OutlookEndedUnexpectedly, line, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------------ the watch on OUTLOOK.EXE

    [Fact]
    public void AnEndThroughTheSuitesStop_IsNotReported()
    {
        // An exit code other than 0, so that the mark alone keeps the end out.
        OutlookEndWatch watch = new();
        FakeProcess outlook = new();
        Assert.True(watch.Watch(4242, outlook.Probe));

        outlook.End(1);
        watch.EndedOnPurpose(new[] { 4242 });

        Assert.Empty(watch.TakeUnexpectedEnds());
    }

    [Fact]
    public void ACleanExit_IsNotReported_AndAnUnreadCodeIs()
    {
        // 2026-12-16: an Outlook started through COM that closed when its last client let go, and a second OUTLOOK.EXE
        // that handed its command to the running one, each with exit code 0, failed a clean tier and the reproducer.
        OutlookEndWatch watch = new();
        FakeProcess clean = new();
        FakeProcess cleanUnderAReusedId = new();
        FakeProcess unread = new();
        watch.Watch(10, clean.Probe);
        watch.Watch(11, cleanUnderAReusedId.Probe);
        watch.Watch(12, unread.Probe);

        clean.End(0);
        cleanUnderAReusedId.End(0);
        Assert.True(watch.Watch(11, new FakeProcess().Probe));
        unread.EndUnread();

        Assert.Equal(new[] { new OutlookEnd(12, null) }, watch.TakeUnexpectedEnds());
        Assert.False(OutlookEndWatch.IsUnexpected(0));
        Assert.True(OutlookEndWatch.IsUnexpected(0xFF));
        Assert.True(OutlookEndWatch.IsUnexpected(unchecked((int)0xC0000005)));
        Assert.True(OutlookEndWatch.IsUnexpected(null));
    }

    [Fact]
    public void AnyOtherEnd_IsReportedOnce_WithItsExitCode()
    {
        OutlookEndWatch watch = new();
        FakeProcess outlook = new();
        watch.Watch(4242, outlook.Probe);
        Assert.Empty(watch.TakeUnexpectedEnds());

        outlook.End(unchecked((int)0xC000041D));

        OutlookEnd end = Assert.Single(watch.TakeUnexpectedEnds());
        Assert.Equal(new OutlookEnd(4242, unchecked((int)0xC000041D)), end);
        Assert.Empty(watch.TakeUnexpectedEnds());
    }

    [Fact]
    public void AMarkForAnIdNotWatched_IsNotKept_SoItCannotHideALaterCrash()
    {
        OutlookEndWatch watch = new();
        watch.EndedOnPurpose(new[] { 5150 });
        FakeProcess later = new();
        watch.Watch(5150, later.Probe);

        later.End(unchecked((int)0xC0000005));

        Assert.Single(watch.TakeUnexpectedEnds());
    }

    [Fact]
    public void ANewProcessUnderAnEndedOnesId_KeepsTheOldEnd()
    {
        OutlookEndWatch watch = new();
        FakeProcess first = new();
        FakeProcess second = new();
        watch.Watch(7, first.Probe);
        first.End(unchecked((int)0xC0000005));

        Assert.True(watch.Watch(7, second.Probe));
        Assert.False(watch.Watch(7, second.Probe));
        Assert.True(watch.IsWatchedAlive(7));

        Assert.Equal(new[] { new OutlookEnd(7, unchecked((int)0xC0000005)) }, watch.TakeUnexpectedEnds());
    }

    [Fact]
    public void AnEnd_IsDescribedByItsPidAndExitCode()
    {
        Assert.Equal("pid 6068 with exit code 0xC0000005", new OutlookEnd(6068, unchecked((int)0xC0000005)).Describe());
        Assert.Equal("pid 12 with exit code 0x00000000", new OutlookEnd(12, 0).Describe());
        Assert.Equal("pid 12 (its exit code not read)", new OutlookEnd(12, null).Describe());
    }

    // ------------------------------------------------------------------ the sources

    /// <summary>
    /// Every helper of the mailer that takes an item by its EntryID and a marker records it in the ledger - itself, or
    /// through the one reader it hands the item to - and does so after its write guard and its marker check, so that no
    /// EntryID of a store the suite may not write to, and none with a weak marker, reaches the ledger from a write.
    /// <see cref="LiveOutlookTestMailer.WhereIsItem"/> is the one that does not: it looks up, for the compose collection's
    /// diagnosis, items the run recorded already.
    /// </summary>
    [Fact]
    public void EveryHelperTakingAnItemByItsEntryId_RecordsIt_AfterItsGuards()
    {
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveOutlookTestMailer.cs"));
        Regex declaration = new(@"^    public static (?:\([^)]*\)|[^(\s]+)\s+(\w+)\(string storeDisplayName, string entryIdHex, string uniqueMarker");
        List<string> helpers = new();
        foreach (string line in lines)
        {
            Match m = declaration.Match(line);
            if (m.Success && m.Groups[1].Value != nameof(LiveOutlookTestMailer.WhereIsItem))
            {
                helpers.Add(m.Groups[1].Value);
            }
        }

        Assert.True(helpers.Count >= 11, "found only " + helpers.Count + " helpers taking an EntryID - this test has stopped proving anything");
        foreach (string helper in helpers)
        {
            string body = SourceText.CodeOnly(MailerBody(lines, helper));
            Assert.True(
                body.Contains("LiveArtifactLedger.Record(", StringComparison.Ordinal) || body.Contains("ReadDraftLookThrough(", StringComparison.Ordinal),
                helper + " takes an item by its EntryID and records it nowhere");
        }

        foreach (string helper in new[] { "DeleteItemByEntryId", "MoveTaggedItemToDeletedItems", "AppendToDraftBody", "SetDraftHtmlBody", "LabelTaggedMail", "ReadSignatureEngine", "ReadFormFacts", "ReadDraftLookThrough", "ReadOpenDraft", "CloseOpenDraftDiscarding", "WorkInOpenDraft", "WorkOnOpenDraftItem", "SaveOpenDraft", "FileTaggedItemInNewTestFolder" })
        {
            string body = SourceText.CodeOnly(MailerBody(lines, helper));
            int record = body.IndexOf("LiveArtifactLedger.Record(", StringComparison.Ordinal);
            Assert.True(record >= 0, helper + " does not record its item in the ledger");
            int guard = body.LastIndexOf("LiveStoreWriteGuard.Assert(", record, StringComparison.Ordinal);
            Assert.True(
                body.IndexOf("LiveStoreWriteGuard.Assert(", StringComparison.Ordinal) < 0 || guard >= 0,
                helper + " records its item before its write guard");
            int markerCheck = Math.Max(
                body.LastIndexOf("uniqueMarker.Length < 12", record, StringComparison.Ordinal),
                Math.Max(body.LastIndexOf("RequireStrongMarker(", record, StringComparison.Ordinal), body.LastIndexOf("RefuseTestFolderFiling(", record, StringComparison.Ordinal)));
            Assert.True(markerCheck >= 0, helper + " records its item before its marker is checked");
        }
    }

    /// <summary>
    /// Whatever a live test's class saves, sends, moves or deletes in Outlook itself, it asks <see cref="LiveStoreWriteGuard"/>
    /// first, itself or through a private member (mailbox-safety rule 3). Two helpers that save an open draft did not, until
    /// 2026-12-28, nor did four classes of tests, until 2026-12-29. What goes through the product or an MCP tool is not read
    /// here: that is asked where the draft is made.
    /// </summary>
    [Fact]
    public void WhateverChangesMailInOutlook_AsksTheWriteGuardFirst()
    {
        (string Class, string Source)[] classes = Directory.GetFiles(Path.Combine(RepoPaths.TestProjectDir(), "T2"), "*.cs")
            .GroupBy(f => Path.GetFileName(f).Split('.')[0], StringComparer.Ordinal)
            .Select(g => (g.Key, string.Join("\n", g.Order(StringComparer.Ordinal).Select(f => File.ReadAllText(f).ReplaceLineEndings("\n")))))
            .ToArray();

        // Handed an open mailbox, because T1 runs it on a made-up one. Its one live caller asks the guard first.
        const string onAnOpenStore = "LiveOutlookTestMailer: DeleteTaggedContacts";

        // The one deletion in the real mailbox the maintainer decided (Q138 (c)), of one confirmed id, has a check of its own.
        const string confirmed = "LiveOutlookTestMailer: RemoveConfirmedLeftover > PurgeFromDeletedItems";
        Assert.Equal(new[] { onAnOpenStore, confirmed }, ChangesWithoutTheGuard(classes, AsksTheGuard).Order(StringComparer.Ordinal));

        string mailer = classes.Single(c => c.Class == nameof(LiveOutlookTestMailer)).Source;
        Assert.Equal(2, classes.Sum(c => Regex.Matches(SourceText.CodeOnly(c.Source), @"\bDeleteTaggedContacts\(").Count));
        string caller = SourceText.CodeOnly(MailerBody(SourceText.Lines(mailer), "DeleteTaggedArtifacts"));
        int asked = caller.IndexOf("LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Contact,", StringComparison.Ordinal);
        Assert.True(asked >= 0 && asked < caller.IndexOf("DeleteTaggedContacts(", StringComparison.Ordinal), "the sweep of contacts deletes before it asks the write guard");

        int without = ChangesWithoutTheGuard(classes, new Regex("(?!)")).Count;
        Assert.True(without >= 40, "with no guard anywhere the rule finds only " + without + " members that change mail");
    }

    private static readonly Regex MemberOfAClass = new(
        @"^    (?<access>public|internal|private) (?:static |async |unsafe )*(?:\([^)]*\)\??|[\w.<>\[\]?, ]+?) (?<name>\w+)(?:<\w+>)?\(", RegexOptions.Multiline);

    private static readonly Regex AsksTheGuard = new(@"\bLiveStoreWriteGuard\.(?:Assert|Writable)\(|\bRequireOwnUnsentDraft\(");

    /// <summary>
    /// Outlook's own calls. The contacts' helper has a <c>Move</c> that asks the guard; a range or a drawing is deleted from a
    /// draft's text.
    /// </summary>
    private static readonly Regex ChangesMail = new(
        @"(?<!\brange|\bshape!\))\.(?:Save|Send|Delete|PermanentlyDelete|Copy)\(\)|(?<!\b(?:File|Directory|contacts))\.(?:Move|MoveTo)\(|\.Close\((?:[02]\)|[^()]*\.OlSave\b)");

    /// <summary>The members others can call, a test among them, from which a change of mail is reached without the guard, each with the way there.</summary>
    private static IReadOnlyList<string> ChangesWithoutTheGuard(IEnumerable<(string Class, string Source)> classes, Regex guard) =>
        classes.SelectMany(c => ChangesWithoutTheGuard(c.Source, guard).Select(way => c.Class + ": " + way)).ToArray();

    private static IReadOnlyList<string> ChangesWithoutTheGuard(string source, Regex guard)
    {
        Match[] starts = MemberOfAClass.Matches(source).ToArray();
        (string Name, bool Private, string Body)[] members = starts.Select((m, i) => (
            m.Groups["name"].Value,
            m.Groups["access"].Value == "private",
            SourceText.CodeOnly(source[(m.Index + m.Length)..(i + 1 < starts.Length ? starts[i + 1].Index : source.Length)]))).ToArray();
        ILookup<string, string> bodies = members.ToLookup(m => m.Name, m => m.Body);

        string? Unguarded(string name, HashSet<string> seen)
        {
            foreach (string body in seen.Add(name) ? bodies[name] : Array.Empty<string>())
            {
                Match asks = guard.Match(body);
                Match change = ChangesMail.Match(body);
                if (change.Success && (!asks.Success || asks.Index > change.Index))
                {
                    return name;
                }

                foreach (Match call in asks.Success ? Enumerable.Empty<Match>() : Regex.Matches(body, @"(?<![\w.])(\w+)(?:<\w+>)?\("))
                {
                    if (Unguarded(call.Groups[1].Value, seen) is string way)
                    {
                        return name + " > " + way;
                    }
                }
            }

            return null;
        }

        return members.Where(m => !m.Private).Select(m => Unguarded(m.Name, new HashSet<string>())).OfType<string>().Distinct().ToArray();
    }

    [Fact]
    public void TheHelpersThatMakeOrMoveAnItem_RecordTheIdTheyGot()
    {
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveOutlookTestMailer.cs"));

        Assert.Contains("LiveArtifactLedger.Record(storeDisplayName, movedEntryId, uniqueMarker, nameof(MoveTaggedItemToDeletedItems));", MailerBody(lines, "MoveTaggedItemToDeletedItems"), StringComparison.Ordinal);
        Assert.Contains("LiveArtifactLedger.Record(storeDisplayName, movedEntryId, uniqueMarker, nameof(FileTaggedItemInNewTestFolder));", MailerBody(lines, "FileTaggedItemInNewTestFolder"), StringComparison.Ordinal);
        Assert.Contains("LiveArtifactLedger.Record(storeDisplayName, entryId, LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithAttachments));", MailerBody(lines, "SaveTaggedDraftWithAttachments"), StringComparison.Ordinal);
        Assert.Contains("LiveArtifactLedger.Record(storeDisplayName, entryId, uniqueMarker ?? LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithNamedAttachments));", MailerBody(lines, "SaveTaggedDraftWithNamedAttachments"), StringComparison.Ordinal);

        string[] compose = SourceText.Lines(SourceText.LiveSource("LiveComposeDrafts.cs"));
        Assert.Contains("LiveArtifactLedger.Record(Hub, entryId, Marker, \"Q149Run.Allow\");", SourceText.MemberBody(compose, "public void Allow(", "    ", "LiveComposeDrafts.cs"), StringComparison.Ordinal);
        Assert.Contains("LiveArtifactLedger.Record(Hub, entryId, Marker, \"Q149Run.RecordLoopDraft\");", SourceText.MemberBody(compose, "public void RecordLoopDraft(", "    ", "LiveComposeDrafts.cs"), StringComparison.Ordinal);
    }

    [Fact]
    public void TheLedgerPurge_AssertsTheWriteGuard_AndJudgesTheItemAgainBeforeEachDelete()
    {
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveOutlookTestMailer.cs"));
        string sweep = SourceText.CodeOnly(MailerBody(lines, "SweepLedgerEntries"));
        Assert.Contains("LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Move, nameof(SweepLedgerEntries));", sweep, StringComparison.Ordinal);
        Assert.Contains("LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Delete, nameof(SweepLedgerEntries));", sweep, StringComparison.Ordinal);

        // A move is asked of the guard only where the allowlist grants one.
        Assert.True(
            sweep.IndexOf("if (mayMove)", StringComparison.Ordinal) >= 0
                && sweep.IndexOf("if (mayMove)", StringComparison.Ordinal) < sweep.IndexOf("StoreWriteKind.Move, nameof(SweepLedgerEntries)", StringComparison.Ordinal),
            "the ledger purge asks the guard for a move in a store the allowlist grants none");

        // Which items that covers is decided by what each one is, for a contact may be moved where a mail may not.
        Assert.Contains(
            "LedgerPurgePlan.MayMove(LiveStoreWriteGuard.Allowlist, storeDisplayName, messageClass)",
            SourceText.CodeOnly(SourceText.MemberBody(lines, "private static void SweepLedgerChunk(", "    ", "LiveOutlookTestMailer.cs")),
            StringComparison.Ordinal);

        // A store with nothing recorded is left before the guard is asked for a write the sweep will not make.
        int empty = sweep.IndexOf("if (entries.Count == 0)", StringComparison.Ordinal);
        Assert.True(
            empty >= 0 && empty < sweep.IndexOf("LiveStoreWriteGuard.Assert(", StringComparison.Ordinal)
                && sweep.IndexOf("return new LedgerSweepTally(storeDisplayName, mayDelete, stage);", StringComparison.Ordinal) < sweep.IndexOf("LiveStoreWriteGuard.Assert(", StringComparison.Ordinal),
            "the ledger purge asks the guard for a move and a delete in a store where nothing was recorded");

        string purge = SourceText.CodeOnly(SourceText.MemberBody(lines, "private static void PurgeLedgerItem(", "    ", "LiveOutlookTestMailer.cs"));
        int deletes = Regex.Matches(purge, @"\.Delete\(\);").Count;
        int judged = Regex.Matches(purge, @"LedgerPurgePlan\.CarriesTagAndARecordedMarker\(").Count;
        Assert.Equal(2, deletes);
        Assert.Equal(deletes, judged);
        Assert.True(
            purge.IndexOf("CarriesTagAndARecordedMarker(subject", StringComparison.Ordinal) < purge.IndexOf("item.Delete();", StringComparison.Ordinal)
            && purge.IndexOf("CarriesTagAndARecordedMarker(movedSubject", StringComparison.Ordinal) < purge.IndexOf("again.Delete();", StringComparison.Ordinal),
            "the ledger purge deletes an item before it judged the copy it deletes");
    }

    [Fact]
    public void TheProof_SweepsTheTestFoldersTheItemsTheLedgerAndTheServersCopy_AndTheEndOfEveryCollectionRunsIt()
    {
        string[] sweep = SourceText.Lines(SourceText.LiveSource("LiveArtifactSweep.cs"));
        string proof = SourceText.CodeOnly(SourceText.MemberBody(sweep, "public static void ProveNoTaggedArtifactRemains(", "    ", "LiveArtifactSweep.cs"));
        int[] steps = new[] { "ArtifactSweepPolicy.SweepTestFolders(", "ArtifactSweepPolicy.Run(", "SweepLedger(settings, stage, output)", "SweepThroughMapi(" }
            .Select(step => proof.IndexOf(step, StringComparison.Ordinal)).ToArray();
        Assert.True(
            steps[0] >= 0 && steps.SequenceEqual(steps.Order()),
            "the proof no longer sweeps the test folders, whose items land in Deleted Items, then the items, the ledger and the server's copy");

        string end = SourceText.CodeOnly(SourceText.MemberBody(sweep, "public static void AtCollectionEnd(", "    ", "LiveArtifactSweep.cs"));
        Assert.Contains("LiveOutlookCrashWatch.TakeUnexpectedEnds()", end, StringComparison.Ordinal);
        Assert.True(
            end.IndexOf("LedgerSweepTally.AfterAnUnexpectedEnd", StringComparison.Ordinal) < end.IndexOf("Restart(settings, collectionName, output)", StringComparison.Ordinal)
            && end.IndexOf("Restart(settings, collectionName, output)", StringComparison.Ordinal) < end.IndexOf("LedgerSweepTally.AfterRestart", StringComparison.Ordinal),
            "after an unexpected end the run's items are no longer swept, Outlook restarted, and swept again, in that order");

        string[] tripwire = SourceText.Lines(SourceText.LiveSource("LiveStoreCountTripwire.cs"));
        string finished = SourceText.CodeOnly(SourceText.MemberBody(tripwire, "public static void CollectionFinished(", "    ", "LiveStoreCountTripwire.cs"));
        Assert.True(
            finished.IndexOf("LiveArtifactSweep.AtCollectionEnd(", StringComparison.Ordinal) >= 0
            && finished.IndexOf("LiveArtifactSweep.AtCollectionEnd(", StringComparison.Ordinal) < finished.IndexOf("Verify(final:", StringComparison.Ordinal),
            "the end of a collection no longer sweeps before the census");
        Assert.Contains("sweepRegardless: position != GuardedCollectionPosition.NotLast", finished, StringComparison.Ordinal);

        string baseline = SourceText.CodeOnly(SourceText.MemberBody(tripwire, "public static void EnsureBaseline(", "    ", "LiveStoreCountTripwire.cs"));
        Assert.Contains("_settings ??= settings;", baseline, StringComparison.Ordinal);
        Assert.True(
            baseline.IndexOf("LiveOutlookCrashWatch.Observe();", StringComparison.Ordinal) >= 0
            && baseline.IndexOf("LiveOutlookCrashWatch.Observe();", StringComparison.Ordinal) < baseline.IndexOf("if (_baseline != null)", StringComparison.Ordinal),
            "a fixture no longer has the Outlook it starts with watched");
    }

    [Fact]
    public void TheRestartHelper_NotesOnlyTheEndsItsRungsCaused_AndWatchesWhatItStarts()
    {
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveOutlookRestart.cs"));
        string stop = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static bool Stop(", "    ", "LiveOutlookRestart.cs"));

        Assert.Contains("LiveOutlookCrashWatch.EndedOnPurpose(running.Except(OutlookProcessIds()));", stop, StringComparison.Ordinal);
        Assert.Equal(4, Regex.Matches(stop, @"return Stopped\(\);").Count);

        // The two "ended by itself" paths, and the local function's own, are the only plain returns of true.
        Assert.Equal(3, Regex.Matches(stop, @"return true;").Count);

        string start = SourceText.CodeOnly(SourceText.MemberBody(lines, "internal static void StartWindowed(", "    ", "LiveOutlookRestart.cs"));
        Assert.Contains("LiveOutlookCrashWatch.Observe();", start, StringComparison.Ordinal);
    }

    [Fact]
    public void TheComposeCollection_LeavesTheSweepToTheEndOfTheCollection()
    {
        string[] lines = SourceText.Lines(SourceText.LiveSource("LiveQ149Fixture.cs"));
        string teardown = SourceText.CodeOnly(SourceText.MemberBody(lines, "private void Teardown(", "    ", "LiveQ149Fixture.cs"));

        Assert.DoesNotContain("ArtifactSweepPolicy.Run(", teardown, StringComparison.Ordinal);
        Assert.DoesNotContain("LiveOutlookRestart.Restart(", teardown, StringComparison.Ordinal);
        Assert.DoesNotContain("Thread.Sleep(", teardown, StringComparison.Ordinal);
        Assert.Contains("Q149Drafts.DeleteCreated(Run)", teardown, StringComparison.Ordinal);

        string dispose = SourceText.MemberBody(lines, "public void Dispose(", "    ", "LiveQ149Fixture.cs");
        Assert.True(
            dispose.IndexOf("ReleaseService();", StringComparison.Ordinal) < dispose.IndexOf("LiveStoreCountTripwire.CollectionFinished(LiveCollections.ComposeSurface);", StringComparison.Ordinal),
            "the compose collection hands itself to the sweep before it let go of the product's session");
    }

    [Fact]
    public void TheDisconnectTests_NoteTheirOwnClosesOfOutlook_OnceOutlookHasEnded()
    {
        string source = SourceText.LiveSource("LiveDisconnectRecoveryTests.cs");

        Assert.True(
            source.IndexOf("IReadOnlyList<int> parkedOutlook = LiveOutlookRestart.OutlookProcessIds();", StringComparison.Ordinal)
                < source.IndexOf("LiveOutlookCrashWatch.EndedOnPurpose(parkedOutlook);", StringComparison.Ordinal),
            "the close of the parked windows is no longer noted");
        Assert.True(
            source.IndexOf("IReadOnlyList<int> closingOutlook = LiveOutlookRestart.OutlookProcessIds();", StringComparison.Ordinal)
                < source.IndexOf("LiveOutlookCrashWatch.EndedOnPurpose(closingOutlook);", StringComparison.Ordinal),
            "the close of the test's own window is no longer noted");
    }

    /// <summary>The body of the mailer's member <paramref name="name"/>, whose declaration names it with an opening parenthesis.</summary>
    private static string MailerBody(string[] lines, string name)
    {
        int at = Array.FindIndex(lines, l => Regex.IsMatch(l, @"^    (public|private|internal) static [^=]*\b" + Regex.Escape(name) + @"\("));
        Assert.True(at >= 0, name + " was not found in LiveOutlookTestMailer.cs - this test has stopped proving anything");
        return string.Join("\n", SourceText.BodyAfter(lines, at, "    ", "LiveOutlookTestMailer.cs", name));
    }

    /// <summary>A process for the watch: alive until <see cref="End"/>.</summary>
    private sealed class FakeProcess
    {
        private bool _exited;
        private int? _code;

        public (bool Exited, int? ExitCode) Probe() => (_exited, _code);

        public void End(int code)
        {
            _exited = true;
            _code = code;
        }

        /// <summary>Ended, its exit code not read.</summary>
        public void EndUnread()
        {
            _exited = true;
            _code = null;
        }
    }
}
