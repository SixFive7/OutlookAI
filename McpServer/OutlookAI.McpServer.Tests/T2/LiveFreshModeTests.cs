// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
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
[Collection(LiveCollections.Phase2)]
[Trait("Category", "Live")]
public sealed class LiveFreshModeTests
{
    private static readonly TimeSpan ArrivalTimeout = TimeSpan.FromSeconds(120);
    private static readonly TimeSpan PollInterval = TimeSpan.FromSeconds(3);

    private readonly LivePhase2Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveFreshModeTests(LivePhase2Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void FreshSearch_FindsSelfSentMail_BeforeIndexCatchesUp_ThenCleansUp()
    {
        string hub = _fixture.Settings.TestHubStoreDisplayName;
        string marker = "oaimcp" + LiveRunMarker.Current + Guid.NewGuid().ToString("N")[..8];
        string subject = $"{LiveOutlookTestMailer.SubjectTag} fresh-proof {marker}";
        string attachmentPath = Path.Combine(Path.GetTempPath(), $"OutlookAI-fresh-{marker}.txt");
        File.WriteAllText(attachmentPath, $"OutlookAI Phase-2 fresh-mode attachment payload. marker={marker}\n");

        DateTime sentAtUtc = DateTime.MinValue;
        try
        {
            sentAtUtc = LiveOutlookTestMailer.SendSelfMail(
                hub,
                subject,
                $"OutlookAI Phase-2 fresh-mode proof body. marker={marker}",
                attachmentPath);
            _output.WriteLine($"sent at {sentAtUtc:O}");

            Stopwatch overall = Stopwatch.StartNew();
            HitSummary? inboxFind = null;
            long inboxFindMs = -1;
            bool sentCopySeen = false;
            int lastLoggedMatches = -1;

            int polls = 0;
            while (overall.Elapsed < ArrivalTimeout)
            {
                // A local sink delivers only when Outlook is asked to fetch, and the one SendAndReceive at the send can
                // fetch before the sink has the mail.
                LiveInboxArrival.NudgeIfDue(polls++);

                SearchOutcome outcome = _fixture.Service.SearchWhenReady(new SearchRequest
                {
                    Query = marker,
                    StoreId = LiveIds.StoreId(_fixture.Service, hub),
                    Top = 10,
                });

                List<HitSummary> matches = outcome.Hits
                    .Where(h => h.Subject != null && h.Subject.Contains(marker, StringComparison.OrdinalIgnoreCase))
                    .ToList();

                if (matches.Count != lastLoggedMatches)
                {
                    lastLoggedMatches = matches.Count;
                    _output.WriteLine($"t+{overall.ElapsedMilliseconds}ms matches={matches.Count} "
                        + $"[{string.Join("; ", matches.Select(m => $"{m.Source}/{m.FolderKind ?? m.Folder}"))}] "
                        + $"sweep: folders={outcome.Sweep?.FoldersSwept} seen={outcome.Sweep?.ItemsSeen} dups={outcome.Sweep?.Duplicates} "
                        + $"gapStart={outcome.Sweep?.GapStartUtc:HH:mm:ss}");
                }

                sentCopySeen |= matches.Any(m =>
                    string.Equals(m.FolderKind, "sent", StringComparison.OrdinalIgnoreCase));

                // What must be found is the copy that arrived in the Inbox.
                HitSummary? inboxMatch = matches.FirstOrDefault(m =>
                    string.Equals(m.FolderKind, "inbox", StringComparison.OrdinalIgnoreCase)
                    || (m.Source == "index"
                        && !ContainsOutboundFolder(m.Folder)
                        && !ContainsOutboundFolder(m.FolderKind)));
                if (inboxMatch != null && inboxFind == null)
                {
                    inboxFind = inboxMatch;
                    inboxFindMs = overall.ElapsedMilliseconds;
                    break;
                }

                Thread.Sleep(PollInterval);
            }

            overall.Stop();
            Assert.True(inboxFind != null, $"the arrived mail was not found within {ArrivalTimeout.TotalSeconds:F0} s, sentCopySeen={sentCopySeen}");

            // Which of the two had it is a race between Windows Search and this loop: Outlook, read by the sweep, or the
            // index, which on a quiet guest can have the mail within a second of the send.
            _output.WriteLine($"fresh-mode proof: inbox copy found after {inboxFindMs} ms, source={inboxFind!.Source} sentCopySeen={sentCopySeen}");

            HitSummary inboxCopy = inboxFind!;

            // The arrived mail is read, and its attachment saved and looked through.
            ReadOutcome read = _fixture.Service.Read(inboxCopy.Id, maxBodyChars: 5000);
            Assert.Contains(marker, read.Body, StringComparison.OrdinalIgnoreCase);
            Assert.True(read.Attachments.Count >= 1, "the test mail carries one attachment");
            _output.WriteLine($"read ok: folder set={read.Folder != null} attachments={read.Attachments.Count} bodyChars={read.BodyTotalChars}");

            AttachmentView attachment = read.Attachments.First(a =>
                a.FileName != null && a.FileName.Contains("OutlookAI-fresh", StringComparison.OrdinalIgnoreCase));
            SaveAttachmentOutcome saved = _fixture.Service.SaveAttachment(inboxCopy.Id, attachment.Index);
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

    private static bool ContainsOutboundFolder(string? folder)
    {
        if (folder == null)
        {
            return false;
        }

        // The names of Sent Items and the Outbox in this profile's languages. A mail the hub sends itself can stay in the
        // Outbox long enough for the index to take that copy. Its row is the mail going out, not the one that arrived.
        return folder.Contains("Sent", StringComparison.OrdinalIgnoreCase)
            || folder.Contains("Verzonden", StringComparison.OrdinalIgnoreCase)
            || folder.Contains("Outbox", StringComparison.OrdinalIgnoreCase)
            || folder.Contains("Postvak UIT", StringComparison.OrdinalIgnoreCase);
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
}
