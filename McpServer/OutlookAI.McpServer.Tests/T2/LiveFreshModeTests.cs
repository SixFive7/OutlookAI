// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;
using OutlookAI.McpServer.Tests.T1;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A mail the hub sends itself is found by a search within seconds of its arrival, also before Windows Search has it,
/// because the sweep reads from Outlook what is newer than the index. The mail is then read, its attachment saved and its
/// text looked through, and everything is deleted again, by the tag and this run's marker together.
/// <para>
/// A search is refused for the seconds in which it cannot show that it has every mail, so each poll asks as every live
/// test does (<see cref="LiveSearches"/>). The guest without an index refuses every search of the hub, so this test needs
/// the index.
/// </para>
/// </summary>
[Collection(LiveCollections.SearchAndRead)]
[Trait("Category", "Live")]
public sealed class LiveFreshModeTests
{
    private readonly LiveSearchAndReadFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFreshModeTests(LiveSearchAndReadFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void FreshSearch_FindsAMailTheIndexDoesNotHave_AndReadsIt()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = "oaimcp" + LiveRunMarker.Current + Guid.NewGuid().ToString("N")[..8];
        string subject = $"{LiveOutlookTestMailer.SubjectTag} fresh-proof {marker}";
        // Windows Search can have the mail within a second of the send, and then it is the index that finds it. Here the index
        // never has it, so only the look in Outlook can.
        using MailService service = LiveMailServices.CreateDefault(new IndexWithoutTheMail(marker));

        string attachmentPath = Path.Combine(Path.GetTempPath(), $"OutlookAI-fresh-{marker}.txt");
        File.WriteAllText(attachmentPath, $"OutlookAI fresh-mode attachment payload. marker={marker}\n");

        DateTime sentAtUtc = DateTime.MinValue;
        try
        {
            sentAtUtc = LiveOutlookTestMailer.SendSelfMail(
                hub,
                subject,
                $"OutlookAI fresh-mode proof body. marker={marker}",
                attachmentPath);
            _output.WriteLine($"sent at {sentAtUtc:O}");

            LiveWaitBudget wait = LiveWaitBudget.OfSeconds(LiveInboxArrival.DeadlineSecondsHere);
            HitSummary? inboxFind = null;
            bool sentCopySeen = false;
            int lastLoggedMatches = -1;

            int polls = 0;
            while (inboxFind == null && wait.HasTimeLeft)
            {
                // A local sink delivers only when Outlook is asked to fetch, and the one SendAndReceive at the send can
                // fetch before the sink has the mail.
                LiveInboxArrival.NudgeIfDue(polls++);

                SearchOutcome outcome = service.SearchWhenReady(new SearchRequest
                {
                    Query = marker,
                    StoreId = LiveIds.StoreId(service, hub),
                    Top = 10,
                });

                List<HitSummary> matches = outcome.Hits
                    .Where(h => h.Subject != null && h.Subject.Contains(marker, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                if (matches.Count != lastLoggedMatches)
                {
                    lastLoggedMatches = matches.Count;
                    _output.WriteLine($"t+{wait.Elapsed.TotalMilliseconds:F0}ms matches={matches.Count} "
                        + $"[{string.Join("; ", matches.Select(m => $"{m.Source}/{m.FolderKind ?? m.Folder}"))}] "
                        + $"sweep: folders={outcome.Sweep?.FoldersSwept} seen={outcome.Sweep?.ItemsSeen} dups={outcome.Sweep?.Duplicates} "
                        + $"gapStart={outcome.Sweep?.GapStartUtc:HH:mm:ss}");
                }

                sentCopySeen |= matches.Any(m =>
                    string.Equals(m.FolderKind, "sent", StringComparison.OrdinalIgnoreCase));

                // What must be found is the copy that arrived in the Inbox.
                inboxFind = matches.FirstOrDefault(m => string.Equals(m.FolderKind, "inbox", StringComparison.OrdinalIgnoreCase));
                if (inboxFind == null)
                {
                    Thread.Sleep(LiveInboxArrival.PollIntervalMs);
                }
            }

            Assert.True(
                inboxFind != null,
                $"the arrived mail was not found within {LiveInboxArrival.DeadlineSecondsHere} s, sentCopySeen={sentCopySeen}");
            Assert.NotEqual("index", inboxFind!.Source);
            _output.WriteLine($"inbox copy found after {wait.Elapsed.TotalMilliseconds:F0} ms, source={inboxFind.Source} sentCopySeen={sentCopySeen}");

            // The arrived mail is read, and its attachment saved and looked through.
            ReadOutcome read = service.Read(inboxFind.Id, maxBodyChars: 5000);
            Assert.Contains(marker, read.Body, StringComparison.OrdinalIgnoreCase);
            Assert.True(read.Attachments.Count >= 1, "the test mail carries one attachment");
            _output.WriteLine($"read ok: folder set={read.Folder != null} attachments={read.Attachments.Count} bodyChars={read.BodyTotalChars}");

            AttachmentView attachment = read.Attachments.First(a =>
                a.FileName != null && a.FileName.Contains("OutlookAI-fresh", StringComparison.OrdinalIgnoreCase));
            SaveAttachmentOutcome saved = service.SaveAttachment(inboxFind.Id, attachment.Index);
            try
            {
                Assert.True(File.Exists(saved.SavedPath));
                string content = File.ReadAllText(saved.SavedPath);
                Assert.Contains(marker, content, StringComparison.OrdinalIgnoreCase);
                _output.WriteLine($"attachment saved+grepped: bytes={saved.SizeBytes}");
            }
            finally
            {
                ScratchFiles.TryDeleteFile(saved.SavedPath);
            }
        }
        finally
        {
            ScratchFiles.TryDeleteFile(attachmentPath);

            // Deletes only what this run made, by the tag and the marker together.
            if (sentAtUtc != DateTime.MinValue)
            {
                int deleted = TryCleanup(hub, marker);
                _output.WriteLine($"cleanup deleted {deleted} artifacts (expect >= 2: sent + inbox copies)");
                Assert.True(deleted >= 2, $"expected to delete both self-send copies, deleted {deleted}");
            }
        }
    }

    private int TryCleanup(string hub, string marker)
    {
        // The Inbox copy can be a moment behind what the search shows, so this tries again for a while and leaves nothing
        // behind.
        int total = 0;
        for (int attempt = 0; attempt < 10; attempt++)
        {
            total += LiveOutlookTestMailer.DeleteTaggedArtifacts(hub, marker);
            if (total >= 2)
            {
                // One more pass for the Deleted Items copies created by the deletes above.
                total += LiveOutlookTestMailer.DeleteTaggedArtifacts(hub, marker);
                return total;
            }

            Thread.Sleep(TimeSpan.FromSeconds(5));
        }

        return total;
    }

    /// <summary>The machine's search index without the rows that name one mail of this test.</summary>
    private sealed class IndexWithoutTheMail : IIndexClient
    {
        private readonly IIndexClient _index = IndexClientFactory.CreateAuto(out _);
        private readonly string _marker;

        internal IndexWithoutTheMail(string marker)
        {
            _marker = marker;
        }

        public IndexProviderKind Provider => _index.Provider;

        public IReadOnlyList<IReadOnlyDictionary<string, object?>> ExecuteRows(string sql, int maxRows, int? commandTimeoutSeconds = null)
        {
            return _index.ExecuteRows(sql, maxRows, commandTimeoutSeconds)
                .Where(row => !row.Values.Any(v => v is string text && text.Contains(_marker, StringComparison.OrdinalIgnoreCase)))
                .ToList();
        }
    }
}
