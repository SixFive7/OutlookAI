// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A search finds a mail by the words in its attachments, whatever kind of file they stand in. In Windows Search the entry
/// of an attachment has a kind of its own, and that of a picture, an attached mail or an invitation is not <c>document</c>.
/// A search for mail and documents alone would miss those: about one in five of the attachment entries of a real mailbox.
/// <para>
/// The tests that read real mail only read it, and write down counts, kinds and times, never a subject, a sender or a text.
/// The two that make a mail do so in the test mailbox alone and clean up through the tested helpers.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase1)]
[Trait("Category", "Live")]
public sealed class LiveAttachmentKindRecallTests
{
    private readonly LivePhase1Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveAttachmentKindRecallTests(LivePhase1Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    /// <summary>
    /// The stores that Windows Search indexes on this machine, from the settings. An empty list is refused, because these
    /// tests would then pass without asking anything (<see cref="LiveTestSettings.RequireIndexedStores"/>).
    /// </summary>
    private List<string> Indexed => _fixture.Settings.RequireIndexedStores().ToList();

    private static IIndexClient Client => IndexClientFactory.CreateAuto(out _);

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void DroppedAttachmentKinds_AreRecoveredByTheNewShape_AndTheGrowthIsMeasured()
    {
        IIndexClient client = Client;
        int totalOld = 0;
        int totalNew = 0;
        int recoveredAttachmentRows = 0;
        Dictionary<string, int> recoveredKinds = new(StringComparer.OrdinalIgnoreCase);

        foreach (string store in Indexed)
        {
            string scope = _fixture.GetScope(store).StorePrefix;

            // The same scope and the same number of rows: only the condition on the kind differs.
            IReadOnlyList<IReadOnlyDictionary<string, object?>> oldRows = client.ExecuteRows(
                "SELECT TOP 30000 System.ItemUrl, System.Kind FROM SystemIndex WHERE SCOPE='" + scope
                + "' AND (System.Kind='email' OR System.Kind='document')", 30000);
            IReadOnlyList<IReadOnlyDictionary<string, object?>> newRows = client.ExecuteRows(
                "SELECT TOP 30000 System.ItemUrl, System.Kind FROM SystemIndex WHERE SCOPE='" + scope + "'",
                30000);

            HashSet<string> oldUrls = new(oldRows.Select(Url).Where(u => u != null)!, StringComparer.OrdinalIgnoreCase);
            int storeRecovered = 0;
            foreach (IReadOnlyDictionary<string, object?> row in newRows)
            {
                string? url = Url(row);
                if (url == null || oldUrls.Contains(url) || !IndexRowFilter.IsAttachmentRow(url))
                {
                    continue;
                }

                storeRecovered++;
                foreach (string kind in Kinds(row))
                {
                    recoveredKinds[kind] = recoveredKinds.TryGetValue(kind, out int n) ? n + 1 : 1;
                }
            }

            totalOld += oldRows.Count;
            totalNew += newRows.Count;
            recoveredAttachmentRows += storeRecovered;
            bool capped = newRows.Count >= 30000 || oldRows.Count >= 30000;
            _output.WriteLine(
                $"store#{Indexed.IndexOf(store)}: {oldRows.Count} rows with the condition on the kind, "
                + $"{newRows.Count} without it"
                + (capped ? " (CAPPED at the TOP window)" : $" (+{Percent(newRows.Count - oldRows.Count, oldRows.Count)}%)")
                + $", of them {storeRecovered} attachments that the condition leaves out.");
        }

        _output.WriteLine(
            $"TOTAL: {totalOld} -> {totalNew} rows over the sampled window, "
            + $"{recoveredAttachmentRows} attachments that the condition on the kind leaves out; their kinds: "
            + string.Join(", ", recoveredKinds.OrderByDescending(k => k.Value).Select(k => k.Key + "=" + k.Value)));
        _output.WriteLine(
            "NOTE: stores whose row count equals the TOP window are capped - read their growth from the "
            + "uncapped ones and from the counts of attachments, not from the totals.");

        // What a condition on the kind leaves out.
        Assert.True(
            recoveredAttachmentRows > 0,
            "a search without a condition on the kind has to find attachments that the condition leaves out");
        Assert.True(totalNew >= totalOld, "a search without a condition on the kind finds at least as much as one with it");

        // None of them is a document: the condition asks for those.
        Assert.DoesNotContain("document", recoveredKinds.Keys, StringComparer.OrdinalIgnoreCase);
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void PostFilter_KeepsMailOnly_AndAttachmentRowsOfEveryKind()
    {
        // Reads which entries the index has in one mailbox: mail, attachments of every kind, and the rest. The choice made
        // here is the test's own, not the product's.
        IIndexClient client = Client;
        string scope = _fixture.GetScope(Indexed[0]).StorePrefix;
        IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = client.ExecuteRows(
            "SELECT TOP 20000 System.ItemUrl, System.Kind FROM SystemIndex WHERE SCOPE='" + scope + "'", 20000);

        int keptMessages = 0;
        int keptAttachments = 0;
        int droppedMessages = 0;
        foreach (IReadOnlyDictionary<string, object?> row in rows)
        {
            string? url = Url(row);
            if (url == null)
            {
                continue;
            }

            bool attachment = IndexRowFilter.IsAttachmentRow(url);
            bool keep = attachment || IndexRowFilter.HasEmailKind(Kinds(row).ToList());
            if (!keep)
            {
                droppedMessages++;
                Assert.False(attachment);
                continue;
            }

            if (attachment)
            {
                keptAttachments++;
            }
            else
            {
                keptMessages++;
            }
        }

        _output.WriteLine(
            $"post-filter: {keptMessages} mail rows + {keptAttachments} attachment rows kept, "
            + $"{droppedMessages} non-mail message rows dropped (of {rows.Count}).");
        Assert.True(keptMessages > 0 && keptAttachments > 0);
    }

    /// <summary>
    /// The entry of an attachment does not say whether its mail is read or has attachments. So a search with
    /// <c>unread_only</c> or <c>has_attachments</c> gets none of them, and finds the mail by its own entry:
    /// <see cref="AMail_IsFoundByTheWordsInItsAttachments_AlsoWithAFilterTheirOwnEntriesDoNotAnswer"/>. An attachment's
    /// entry has the time of its mail to the second, by which <see cref="Core.Com.HitLocator"/> also finds that mail.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void TheEntryOfAnAttachment_HasTheTimeOfItsMail_AndSaysNotWhetherThatIsRead()
    {
        static string Says(IndexHit? entry) => entry == null ? "not listed" : $"read {entry.IsRead?.ToString() ?? "nothing"}, attachments {entry.HasAttachments?.ToString() ?? "nothing"}";
        List<IndexHit> entries = Client.ExecuteRows(
                "SELECT TOP 30000 System.ItemUrl, System.IsRead, System.Message.HasAttachments, System.Message.DateReceived FROM SystemIndex WHERE SCOPE='"
                + _fixture.GetScope(Indexed[0]).StorePrefix + "'", 30_000)
            .Select(IndexRowMapper.Map).ToList();
        Dictionary<string, IndexHit> mails = entries.Where(e => e.ParentItemUrl == null)
            .GroupBy(e => e.ItemUrl, StringComparer.OrdinalIgnoreCase).ToDictionary(g => g.Key, g => g.First(), StringComparer.OrdinalIgnoreCase);
        List<(string Attachment, string Mail)> pairs = entries.Where(e => e.ParentItemUrl != null)
            .Select(e => (Says(e), Says(mails.GetValueOrDefault(e.ParentItemUrl!)))).ToList();
        foreach (IGrouping<(string Attachment, string Mail), (string Attachment, string Mail)> alike in pairs.GroupBy(p => p))
        {
            _output.WriteLine($"{alike.Count()} attachments: {alike.Key.Attachment}; their mail: {alike.Key.Mail}.");
        }

        List<string> apart = entries.Where(e => e.ParentItemUrl != null)
            .Select(e => (mails.GetValueOrDefault(e.ParentItemUrl!)?.DateReceivedUtc - e.DateReceivedUtc)?.TotalSeconds.ToString("F0", CultureInfo.InvariantCulture) ?? "one of the two has none")
            .ToList();
        foreach (IGrouping<string, string> alike in apart.GroupBy(a => a))
        {
            _output.WriteLine($"{alike.Count()} attachments: their mail came in this many seconds later: {alike.Key}.");
        }

        Assert.NotEmpty(pairs);
        Assert.All(pairs, p => Assert.Equal("read nothing, attachments nothing", p.Attachment));
        Assert.All(apart, a => Assert.Equal("0", a));
    }

    /// <summary>
    /// Whatever kind of attachment a word stands in, the mail's own entry holds it too, so a filter that only that entry
    /// answers leaves no mail out. For a mail that is attached to a mail the test only writes down the case in which neither
    /// entry holds its words: then Outlook's own search box cannot find it either.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void AMail_IsFoundByTheWordsInItsAttachments_AlsoWithAFilterTheirOwnEntriesDoNotAnswer()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = "atw" + LiveRunMarker.Current + Guid.NewGuid().ToString("N")[..6];
        string word = "zqword" + Guid.NewGuid().ToString("N")[..10];
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + marker);
        Directory.CreateDirectory(directory);
        try
        {
            string attachedMail = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
                hub, LiveOutlookTestMailer.TaggedSubject(marker, "the mail that is attached"), word + "mail", Array.Empty<string>());
            List<NamedAttachment> attachments = MixedFiles(directory, marker, word + "ics", word + "eml", word + "txt").Select(f => new NamedAttachment(f)).ToList();
            attachments.Add(new NamedAttachment(null, EmbeddedEntryId: attachedMail));
            string subject = LiveOutlookTestMailer.TaggedSubject(marker, "the mail with attachments");
            LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments(hub, subject, "Its words stand in its attachments.", attachments, marker);

            IndexSearchService index = new(Client);
            string scope = _fixture.GetScope(hub).StorePrefix;
            IReadOnlyList<IndexHit> Holding(string text, bool attachments, IndexHit? own) => index.Search(
                new IndexQuery
                {
                    Scope = scope, Words = SearchWords.Parse(text, "query"), Admits = h => h.IsAttachmentHit == attachments,
                    IsRead = own?.IsRead, HasAttachments = own?.HasAttachments, Top = 50,
                },
                SeededCrawlPoll.StatementTimeoutSeconds).Hits;

            // The mail by its subject, and its attachments' entries by the address of the mail's own: in an Exchange mailbox
            // the id in the index is not the mail's id in Outlook.
            IndexHit? Own() => Holding(marker, attachments: false, null).FirstOrDefault(h => h.Subject == subject);

            string[] kinds = { "ics", "eml", "txt", "mail" };
            Dictionary<string, (bool InItsOwn, bool InTheMails)> found = new();
            IndexHit? mail = null;
            Stopwatch waited = Stopwatch.StartNew();
            do
            {
                Thread.Sleep(TimeSpan.FromSeconds(SeededCrawlPoll.PollSeconds));
                mail = Own();
                foreach (string kind in kinds.Where(_ => mail != null))
                {
                    found[kind] = (
                        Holding(word + kind, attachments: true, null).Any(h => string.Equals(h.ParentItemUrl, mail!.ItemUrl, StringComparison.OrdinalIgnoreCase)),
                        Holding(word + kind, attachments: false, mail).Any(h => string.Equals(h.ItemUrl, mail!.ItemUrl, StringComparison.OrdinalIgnoreCase)));
                }
            }
            while (waited.Elapsed < TimeSpan.FromSeconds(SeededCrawlPoll.WaitSeconds) && !(found.Count > 0 && found.Values.All(f => f.InItsOwn && f.InTheMails)));

            Assert.True(mail != null, "the index did not take the mail in within the time given, so this says nothing about its attachments");
            _output.WriteLine($"after {waited.Elapsed.TotalSeconds:F0} s; the mail's own entry: read {mail.IsRead}, attachments {mail.HasAttachments}");
            foreach (string kind in kinds)
            {
                _output.WriteLine($"the word in the {kind}: the attachment's entry holds it: {found[kind].InItsOwn}; the mail's own holds it, asked with both filters: {found[kind].InTheMails}");
            }

            Assert.True(mail.HasAttachments, "the entry of a mail with four attachments does not say that it has any");
            Assert.All(kinds.Except(new[] { "mail" }), kind => Assert.True(found[kind].InTheMails, "a search with a filter does not find the mail by the word in its " + kind));
            Assert.True(found["mail"].InTheMails || !found["mail"].InItsOwn, "a search with a filter does not find the mail by the word in the mail attached to it");
        }
        finally
        {
            CleanUp(hub, marker, directory);
        }
    }

    /// <summary>An invitation, a mail and a text as files, each with its word in it and not in its name.</summary>
    private static string[] MixedFiles(string directory, string marker, string inTheInvitation, string inTheMail, string inTheText)
    {
        string ics = Path.Combine(directory, "invite-" + marker + ".ics");
        File.WriteAllText(
            ics,
            "BEGIN:VCALENDAR\r\nVERSION:2.0\r\nPRODID:-//OutlookAI//test//EN\r\nBEGIN:VEVENT\r\n"
            + "UID:" + marker + "@outlookai.test\r\nDTSTAMP:20260101T090000Z\r\nDTSTART:20260101T090000Z\r\n"
            + "DTEND:20260101T093000Z\r\nSUMMARY:" + inTheInvitation + "\r\nDESCRIPTION:" + inTheInvitation
            + "\r\nEND:VEVENT\r\nEND:VCALENDAR\r\n");

        string eml = Path.Combine(directory, "embedded-" + marker + ".eml");
        File.WriteAllText(
            eml,
            "From: nobody@example.invalid\r\nTo: nobody@example.invalid\r\nSubject: " + inTheMail
            + "\r\nDate: Thu, 1 Jan 2026 09:00:00 +0000\r\nMIME-Version: 1.0\r\n"
            + "Content-Type: text/plain; charset=utf-8\r\n\r\n" + inTheMail + "\r\n");

        string txt = Path.Combine(directory, "note-" + marker + ".txt");
        File.WriteAllText(txt, inTheText + Environment.NewLine);
        return new[] { ics, eml, txt };
    }

    private static void CleanUp(string hub, string marker, string directory)
    {
        LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(
            hub, marker, window: TimeSpan.FromSeconds(120), stableFor: TimeSpan.FromSeconds(10),
            folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(
            hub, marker, LiveOutlookTestMailer.HubSweepFolderIdsWithArchive));

        try
        {
            Directory.Delete(directory, recursive: true);
        }
        catch (IOException)
        {
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    public void QuerySetLatency_IsUnchangedWithinNoise()
    {
        // In a search of one mailbox the product's SQL has no condition on the kind: it asks for more rows and chooses among
        // them in code. That must not make a search much slower than such a condition would.
        IIndexClient client = Client;
        string term = _fixture.Settings.ProbeTerm;
        long oldTotal = 0;
        long newTotal = 0;

        foreach (string store in Indexed)
        {
            string scope = _fixture.GetScope(store).StorePrefix;
            string contains = "(CONTAINS(System.Subject, '\"" + term + "\"') OR CONTAINS(System.Search.Contents, '\""
                + term + "\"'))";
            string tail = " ORDER BY System.Message.DateReceived DESC";
            string oldSql = "SELECT TOP 26 System.ItemUrl FROM SystemIndex WHERE SCOPE='" + scope
                + "' AND (System.Kind='email' OR System.Kind='document') AND " + contains + tail;

            // More rows than asked for, because the choice is made in code.
            string newSql = "SELECT TOP " + IndexRowFilter.ComputeSqlTop(26, scoped: true, maxTop: WsSqlBuilder.MaxTop)
                + " System.ItemUrl FROM SystemIndex WHERE SCOPE='" + scope + "' AND " + contains + tail;

            long oldMs = BestOfThree(client, oldSql, 26);
            long newMs = BestOfThree(client, newSql, 62);
            oldTotal += oldMs;
            newTotal += newMs;
            _output.WriteLine(
                $"store#{Indexed.IndexOf(store)} with the condition on the kind {oldMs} ms, without it {newMs} ms.");
        }

        _output.WriteLine($"all stores together: with the condition on the kind {oldTotal} ms, without it {newTotal} ms.");

        // A wide limit: a search that reads every entry would take many times as long, not a little longer.
        Assert.True(
            newTotal <= (oldTotal * 3) + 750,
            $"a search without a condition on the kind is much slower than one with it ({newTotal} ms, and {oldTotal} ms with it)");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Writes", "Nothing")]
    [Trait("Requires", "GeneratedPopulation")]
    public void PreviouslyDroppedAttachmentKinds_SurfaceThroughSearch_AndReadOpensTheParent()
    {
        // Through the product, on real mail that it only reads: the newest attachment of such a type is found by its name,
        // and reading the hit opens its mail. It is the newest one that the index lists, so that a search for its name has
        // it among its first. That it is found is always asserted. That it opens depends on the mail still being where the
        // index has it, which is up to the owner of the mailbox.
        using MailService service = LiveMailServices.CreateDefault();
        string[] previouslyDropped =
        {
            ".jpg", ".jpeg", ".png", ".gif", ".bmp", ".tif", ".tiff", ".heic", ".webp",
            ".msg", ".eml", ".ics", ".vcs",
            ".mp3", ".wav", ".m4a", ".mp4", ".mov", ".avi", ".wmv",
        };

        HitSummary? probe = null;
        string? probeStore = null;
        foreach (string store in Indexed)
        {
            IndexHit? newest = _fixture.Service.Search(new IndexQuery
            {
                Scope = _fixture.GetScope(store).StorePrefix,
                Admits = h => h.IsAttachmentHit && HasExtension(h.AttachmentFileName, previouslyDropped),
                Top = 1,
            }).Hits.FirstOrDefault();
            if (newest == null)
            {
                _output.WriteLine($"store#{Indexed.IndexOf(store)}: no picture, attached mail, invitation, sound or film among its newest attachments.");
                continue;
            }

            SearchOutcome outcome = service.SearchWhenReady(ForAttachment(service, store, newest.AttachmentFileName!));
            HitSummary? hit = outcome.Hits.FirstOrDefault(h =>
                h.IsAttachmentHit && h.AttachmentFileName == newest.AttachmentFileName && h.ReceivedUtc == newest.DateReceivedUtc);
            _output.WriteLine(
                $"store#{Indexed.IndexOf(store)}: asked for the newest {Path.GetExtension(newest.AttachmentFileName)} by its name; "
                + $"{outcome.Hits.Count} hit(s), {outcome.Hits.Count(h => h.IsAttachmentHit)} of them attachments.");
            Assert.True(hit != null, $"a search for the name of the newest picture, attached mail, invitation, sound or film does not find it in store#{Indexed.IndexOf(store)}");

            if (probe == null)
            {
                // The mailbox it came from, because the search for fresh ids asks that one.
                probe = hit;
                probeStore = store;
            }
        }

        Assert.NotNull(probe);
        Assert.NotNull(probeStore);
        int probeStoreIndex = Indexed.IndexOf(probeStore!);

        // Only opening the mail may be passed over. Somebody can have filed or deleted this one real mail while the index
        // still has it where it was, and then the product says just that (NoSubjectTimeMatch) and advises to search again.
        // To fail on it would report the owner's filing and not the product.
        // The test follows that advice once: a new search reads the index again and can give an id that does open. When that
        // one does not open either, the run's output says that the mail was not opened and why. Every other failure fails
        // the test.
        ReadOutcome? read = TryReadParent(service, probe!.Id, out string? firstFailure);
        if (read == null)
        {
            _output.WriteLine(
                $"parent open failed on store#{probeStoreIndex} - re-running the search for fresh ids. Reason: "
                + firstFailure);

            HitSummary? refreshed = FindEquivalentHit(service, probeStore!, probe!);
            if (refreshed == null)
            {
                _output.WriteLine(
                    $"SKIP (the parent-open assertion ONLY, on store#{probeStoreIndex}): the chosen attachment hit is "
                    + "no longer in a fresh search of that store, so there is nothing left to open. Recall is "
                    + "asserted above and unaffected. Reason: " + firstFailure);
                return;
            }

            read = TryReadParent(service, refreshed.Id, out string? secondFailure);
            if (read == null)
            {
                _output.WriteLine(
                    $"SKIP (the parent-open assertion ONLY, on store#{probeStoreIndex}): the parent of the chosen "
                    + "attachment hit moved or was deleted after the index recorded it, and a fresh id did not help. "
                    + "Recall is asserted above and unaffected. Reason: " + secondFailure);
                return;
            }

            _output.WriteLine("parent open succeeded on the fresh id.");
        }

        _output.WriteLine($"parent mapping: locatedVia={read.LocatedVia} in {read.LocateMs} ms.");
        Assert.False(string.IsNullOrEmpty(read.EntryId));
        Assert.True(read.Attachments.Count > 0, "the parent of an attachment hit must carry attachments");
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void SeededMixedAttachments_AreAdmittedOnceIndexed_AndAlwaysCleanedUp()
    {
        // The word stands only in the attachments, not in the subject and not in the text, so that only an attachment's
        // entry can hold it. When Windows Search takes the mail in is up to Windows Search: the test writes down whether it
        // did in the time given, and asserts only what an entry that is there has to be.
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = "atk" + LiveRunMarker.Current + Guid.NewGuid().ToString("N")[..6];
        string token = "zqattach" + Guid.NewGuid().ToString("N")[..10];
        string subject = LiveOutlookTestMailer.TaggedSubject(marker, "attachment-kind recall");
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + marker);
        Directory.CreateDirectory(directory);

        try
        {
            string entryId = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
                hub, subject, "Attachment-kind recall probe (agent-authored). " + marker, MixedFiles(directory, marker, token, token, token));
            Assert.False(string.IsNullOrEmpty(entryId));

            IIndexClient client = Client;
            string scope = _fixture.GetScope(hub).StorePrefix;
            string sql = "SELECT TOP 200 System.ItemUrl, System.Kind FROM SystemIndex WHERE SCOPE='" + scope
                + "' AND CONTAINS(System.Search.Contents, '\"" + token + "\"')";

            // Each statement has a time limit far below the whole wait, so that one slow statement does not use up the wait
            // and make the output blame the index. One that runs out of its time is one lost poll. Only ExternalException
            // counts, which both index clients throw, and only when the statement ran for its whole limit: any other failure
            // is a real one and has to fail the test. SeededCrawlPoll has the numbers and why they fit together.
            List<IReadOnlyDictionary<string, object?>> rows = new();
            int pollsCompleted = 0;
            int pollsLost = 0;
            Stopwatch waited = Stopwatch.StartNew();
            while (waited.Elapsed < TimeSpan.FromSeconds(SeededCrawlPoll.WaitSeconds))
            {
                Stopwatch statement = Stopwatch.StartNew();
                try
                {
                    rows = client.ExecuteRows(sql, 200, SeededCrawlPoll.StatementTimeoutSeconds).ToList();
                    pollsCompleted++;
                }
                catch (ExternalException) when (SeededCrawlPoll.IsExpiredStatement(statement.Elapsed))
                {
                    pollsLost++;
                }

                if (rows.Any(r => IndexRowFilter.IsAttachmentRow(Url(r))))
                {
                    break;
                }

                Thread.Sleep(TimeSpan.FromSeconds(SeededCrawlPoll.PollSeconds));
            }

            List<IReadOnlyDictionary<string, object?>> attachmentRows =
                rows.Where(r => IndexRowFilter.IsAttachmentRow(Url(r))).ToList();
            _output.WriteLine(
                $"seeded probe: {rows.Count} row(s) after {waited.Elapsed.TotalSeconds:F0} s, "
                + $"{attachmentRows.Count} attachment row(s); "
                + SeededCrawlPoll.Accounting(client.Provider, pollsCompleted, pollsLost)
                + "; kinds: "
                + string.Join(", ", attachmentRows.SelectMany(Kinds).Distinct(StringComparer.OrdinalIgnoreCase)));

            // Says what the wait proved: the index had it, the index was asked and did not have it, or the index was never
            // asked. It can refuse the last one; the cleanup below still runs then.
            SeededCrawlVerdict verdict = SeededCrawlPoll.Report(
                _fixture.Settings, attachmentRows.Count, pollsCompleted, pollsLost, _output.WriteLine);
            if (verdict == SeededCrawlVerdict.Crawled)
            {
                // The product keeps every one of them,
                Assert.All(
                    attachmentRows,
                    r => Assert.True(IndexRowFilter.Keep(IndexRowMapper.Map(r), KindFilter.MessagesAndAttachments)));

                // and they all belong to one mail.
                List<string> parents = attachmentRows
                    .Select(r => Url(r)!)
                    .Select(u => u[..u.LastIndexOf("/at=", StringComparison.Ordinal)])
                    .Distinct(StringComparer.OrdinalIgnoreCase)
                    .ToList();
                Assert.Single(parents);
            }
        }
        finally
        {
            CleanUp(hub, marker, directory);
        }
    }

    /// <summary>
    /// Opens the mail of an attachment hit. Null only when the product says that the mail was moved or deleted after the
    /// index recorded it; every other failure fails the test.
    /// </summary>
    private static ReadOutcome? TryReadParent(MailService service, string hitId, out string? failure)
    {
        failure = null;
        try
        {
            return service.Read(hitId, maxBodyChars: 0);
        }
        catch (InvalidOperationException ex) when (IsMovedOrDeleted(ex))
        {
            failure = ex.Message;
            return null;
        }
    }

    /// <summary>
    /// Whether the product says that the mail was moved or deleted. Its message ends with the advice for the reason it
    /// found, so the test compares with the advice that the product gives for that reason, and no wording stands here. The
    /// other reasons (a folder or a store that is not found, a folder too large to look through) have other advice and fail
    /// the test.
    /// </summary>
    private static bool IsMovedOrDeleted(Exception error)
    {
        return error.Message.EndsWith(
            LocateFailureAdvice.Remedy("NoSubjectTimeMatch"), StringComparison.Ordinal);
    }

    /// <summary>What an agent asks for a file: the words of its name, in one mailbox.</summary>
    private static SearchRequest ForAttachment(MailService service, string store, string fileName)
    {
        return new SearchRequest { StoreId = LiveIds.StoreId(service, store), Query = fileName, Top = MailService.SearchTopCap, SnippetChars = 0 };
    }

    /// <summary>
    /// Runs the same search again and gives the same hit, or null when it is not there any more. It is known by the name of
    /// the file and the subject and the time of its mail, because its ids are what changed: a hit gets a new id at each
    /// search, and a mail that is moved a new EntryID.
    /// </summary>
    private static HitSummary? FindEquivalentHit(MailService service, string store, HitSummary original)
    {
        SearchOutcome outcome = service.SearchWhenReady(ForAttachment(service, store, original.AttachmentFileName!));

        return outcome.Hits.FirstOrDefault(h =>
            string.Equals(h.AttachmentFileName, original.AttachmentFileName, StringComparison.OrdinalIgnoreCase)
            && string.Equals(h.Subject, original.Subject, StringComparison.Ordinal)
            && h.ReceivedUtc == original.ReceivedUtc);
    }

    private static bool HasExtension(string? fileName, IReadOnlyList<string> extensions)
    {
        if (string.IsNullOrEmpty(fileName))
        {
            return false;
        }

        foreach (string extension in extensions)
        {
            if (fileName!.EndsWith(extension, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static long BestOfThree(IIndexClient client, string sql, int maxRows)
    {
        client.ExecuteRows(sql, maxRows); // warm
        long best = long.MaxValue;
        for (int i = 0; i < 3; i++)
        {
            Stopwatch stopwatch = Stopwatch.StartNew();
            client.ExecuteRows(sql, maxRows);
            stopwatch.Stop();
            best = Math.Min(best, stopwatch.ElapsedMilliseconds);
        }

        return best;
    }

    private static string? Url(IReadOnlyDictionary<string, object?>? row)
    {
        return row != null && row.TryGetValue("System.ItemUrl", out object? value) ? value as string : null;
    }

    private static IEnumerable<string> Kinds(IReadOnlyDictionary<string, object?> row)
    {
        if (!row.TryGetValue("System.Kind", out object? value) || value == null)
        {
            yield break;
        }

        if (value is string single)
        {
            yield return single;
            yield break;
        }

        if (value is IEnumerable<object> many)
        {
            foreach (object item in many)
            {
                if (item is string text)
                {
                    yield return text;
                }
            }

            yield break;
        }

        if (value is string[] strings)
        {
            foreach (string text in strings)
            {
                yield return text;
            }
        }
    }

    private static string Percent(int delta, int baseline)
    {
        return baseline == 0 ? "0.0" : (100.0 * delta / baseline).ToString("F1");
    }
}
