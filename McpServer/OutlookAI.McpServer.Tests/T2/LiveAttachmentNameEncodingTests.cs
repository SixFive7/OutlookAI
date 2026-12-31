// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2 live measurement and pin for ATTACHMENT names holding <c>% / \ * ?</c> (the Q99 follow-up,
/// 2026-10-03, carried over from branch <c>q99-name-encoding-followup</c>; <c>Docs/live-tier-on-the-vm.md</c>
/// section 8 item 29). An attachment-content row's URL ends <c>/at=&lt;id&gt;:&lt;file name&gt;</c>, and the
/// product reads that file name straight out of the URL - into the hit's <c>attachmentFileName</c>, and into
/// the subject <c>read</c> looks the parent mail up by when the URL route cannot open it.
/// <para>
/// <b>Measured on guest one, 2026-10-03, and what this pins.</b> The index does NOT percent-encode an
/// attachment's file name: <c>OutlookAI 50% off.txt</c> and <c>OutlookAI %2A look-alike.txt</c> appear in the
/// URL exactly as they are - unlike a store or folder name, whose <c>%</c> is <c>%25</c>. So the product
/// decodes nothing there, and must not: a decode would turn the second name into
/// <c>OutlookAI * look-alike.txt</c> (T1 <c>MapiItemUrlTests</c> pins the parser's half). The URL carries the
/// attachment's FILE name, never its display name, so a display name holding the other four never reaches it.
/// And no route the object model leaves open puts <c>/ \ * ?</c> into a file name: no file on disk can carry
/// one, Outlook refuses a write of PR_ATTACH_LONG_FILENAME through the PropertyAccessor, and an embedded
/// item's file name is its subject with exactly those characters taken out. Only mail from another system can
/// carry them, and that half stays unmeasured.
/// </para>
/// <para>
/// <b>What it asserts:</b> each name the index can carry comes back in the URL as it is, and the chain an
/// agent follows holds for it - the hit's <c>attachmentFileName</c> is the attachment's real file name;
/// <c>read</c> opens the parent and lists an attachment of exactly that name, which is this one;
/// <c>save_attachment</c> saves it, of its size, into OutlookAI's download folder (Q198 (a)). And Outlook still
/// strips <c>/ \ * ?</c> from an embedded item's file name - the day it stops, that probe says a route to
/// measure them exists.
/// </para>
/// <para>
/// SAFETY: two tagged drafts in the hub (S2/S3) - the item that is embedded, and the draft carrying the
/// attachments, made from files this test writes to its own temp directory; the saved copies go to a folder of
/// this run's own inside the download folder; all of it removed, the folders by their own paths.
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveAttachmentNameEncodingTests
{
    private const int IndexWaitSeconds = 300;
    private const int IndexPollSeconds = 5;
    private const int StatementTimeoutSeconds = 15;

    /// <summary>The four characters no route Outlook leaves open puts into an attachment's file name.</summary>
    private static readonly char[] Unreachable = { '/', '\\', '*', '?' };

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveAttachmentNameEncodingTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "MailAccount")]
    public void AttachmentNamesHoldingPercentEncodedCharacters_AreReportedOpenedAndSavedByTheirRealNames()
    {
        string tokenRoot = "zqan" + Marker;

        // The routes to a name Outlook leaves open (LiveOutlookTestMailer says why): a file's own name holds
        // '%' but none of / \ * ?; a display name holds anything; an embedded item is named after its subject.
        // The display-name and embedded probes are measurements of WHERE a name can go.
        Probe[] probes =
        {
            new("percent in the file name", "OutlookAI 50% off.txt", null, null),
            new("an escape look-alike in the file name", "OutlookAI %2A look-alike.txt", null, null),
            new("a plain file name", "OutlookAI plain.txt", null, null),
            new("all five in the display name", "att3.txt", "OutlookAI 25% a/b back\\slash star* why?.txt", null),
            new("an embedded item", null, null, "emb 50% a/b back\\slash star* why?"),
        };

        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-att");
        string saveFolder = "OutlookAI-McpTest-" + Marker + "-attnames";
        Directory.CreateDirectory(directory);
        List<string> createdEntryIds = new();
        try
        {
            List<NamedAttachment> attachments = new();
            for (int i = 0; i < probes.Length; i++)
            {
                Probe probe = probes[i];
                string content = "Attachment-name probe " + tokenRoot + i.ToString(CultureInfo.InvariantCulture)
                    + " for " + probe.Label + Environment.NewLine;
                if (probe.EmbeddedSubjectWords != null)
                {
                    string sourceId = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
                        Hub, _fixture.TaggedSubject(probe.EmbeddedSubjectWords + " " + tokenRoot), content, Array.Empty<string>());
                    createdEntryIds.Add(sourceId);
                    attachments.Add(new NamedAttachment(null, EmbeddedEntryId: sourceId));
                    continue;
                }

                string path = Path.Combine(directory, probe.DiskName!);
                File.WriteAllText(path, content);
                attachments.Add(new NamedAttachment(path, probe.DisplayName));
            }

            string subject = _fixture.TaggedSubject("attachment-name encoding " + tokenRoot);
            NamedAttachmentDraft draft = LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments(
                Hub, subject, "Attachment-name encoding probe " + tokenRoot + " (Q99 follow-up).", attachments, Marker);
            createdEntryIds.Add(draft.EntryId);
            for (int i = 0; i < probes.Length; i++)
            {
                NamedAttachmentReading kept = draft.Attachments[i];
                _output.WriteLine($"[{i}] {probes[i].Label}: requested {kept.Requested} -> Outlook kept FileName='{kept.StoredFileName}' "
                    + $"DisplayName='{kept.StoredDisplayName}'" + (kept.Error != null ? " ERROR " + kept.Error : string.Empty));
            }

            List<string> problems = new();

            // The embedded item: a naming measurement only. Measured 2026-10-03, its row was not in the index
            // after 300 s, so no row is waited for.
            int embedded = Array.FindIndex(probes, p => p.EmbeddedSubjectWords != null);
            NamedAttachmentReading embeddedKept = draft.Attachments[embedded];
            if (embeddedKept.Error != null || embeddedKept.StoredFileName == null)
            {
                problems.Add($"[{embedded}] the embedded item could not be attached or read back: {embeddedKept.Error}");
            }
            else if (embeddedKept.StoredFileName.IndexOfAny(Unreachable) >= 0)
            {
                problems.Add($"[{embedded}] Outlook KEPT one of / \\ * ? in an embedded item's file name "
                    + $"('{embeddedKept.StoredFileName}') - a route to measure how the index spells them exists now; "
                    + "measure it before changing this probe");
            }

            int[] indexed = Enumerable.Range(0, probes.Length).Where(i => i != embedded).ToArray();
            Dictionary<int, IReadOnlyDictionary<string, object?>> rows = WaitForAttachmentRows(tokenRoot, indexed);
            foreach (int i in indexed)
            {
                NamedAttachmentReading kept = draft.Attachments[i];
                string label = "[" + i.ToString(CultureInfo.InvariantCulture) + "] " + probes[i].Label;
                if (kept.Error != null || kept.StoredFileName == null)
                {
                    problems.Add($"{label}: Outlook did not take the attachment ({kept.Error ?? "no file name"})");
                    continue;
                }

                if (!rows.TryGetValue(i, out IReadOnlyDictionary<string, object?>? row))
                {
                    _output.WriteLine($"{label}: no attachment row in the index after {IndexWaitSeconds} s");
                    problems.Add($"{label}: never indexed");
                    continue;
                }

                string url = IndexRows.Text(row, "System.ItemUrl")!;
                int at = url.LastIndexOf("/at=", StringComparison.Ordinal);
                string spelled = at < 0 ? "(no /at=)" : url[(url.IndexOf(':', at) + 1)..];
                _output.WriteLine($"{label}: url file name '{spelled}' | subject '{IndexRows.Text(row, "System.Subject")}' | "
                    + $"name '{IndexRows.Text(row, "System.ItemNameDisplay")}' | path '{IndexRows.Text(row, "System.ItemPathDisplay")}'");

                // The pin of the measurement itself: the URL carries the FILE name, as it is.
                if (!string.Equals(spelled, kept.StoredFileName, StringComparison.Ordinal))
                {
                    problems.Add($"{label}: the index spells the file name '{kept.StoredFileName}' as '{spelled}' in the URL - "
                        + "it used to carry it unencoded; the product decodes nothing there and has to be revisited");
                }

                ProveTheChain(label, i, kept.StoredFileName, new FileInfo(attachments[i].Path!).Length, tokenRoot, saveFolder, problems);
            }

            Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
        }
        finally
        {
            _fixture.CleanUpHub(createdEntryIds);
            foreach (string folder in new[] { directory, Path.Combine(AttachmentFileWriter.DownloadFolder, saveFolder) })
            {
                try
                {
                    if (Directory.Exists(folder))
                    {
                        Directory.Delete(folder, recursive: true);
                    }
                }
                catch (IOException)
                {
                }
            }
        }

        _fixture.AssertHubClean(_output.WriteLine);
    }

    /// <summary>
    /// The product, end to end, as an agent drives it: the hit names an attachment, read opens the parent and
    /// lists its attachments, and the one the hit named is found in that list BY NAME and saved by its index.
    /// </summary>
    private void ProveTheChain(
        string label, int i, string realName, long size, string tokenRoot, string saveFolder, List<string> problems)
    {
        SearchOutcome outcome = Service.SearchWhenReady(new SearchRequest
        {
            Query = tokenRoot + i.ToString(CultureInfo.InvariantCulture),
            StoreId = LiveIds.StoreId(Service, Hub),
            IndexOnly = true,
            Top = 10,
            SnippetChars = 0,
        });
        HitSummary? hit = outcome.Hits.FirstOrDefault(h => h.IsAttachmentHit);
        if (hit == null)
        {
            problems.Add($"{label}: the product's attachment search did not return the row");
            return;
        }

        string? named = hit.AttachmentFileName;
        ReadOutcome? parent;
        string located;
        try
        {
            parent = Service.Read(hit.Id, maxBodyChars: 0);
            located = "opened via " + parent.LocatedVia + ", attachments ["
                + string.Join(", ", parent.Attachments.Select(a => a.Index.ToString(CultureInfo.InvariantCulture) + ":'" + a.FileName + "'")) + "]";
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            parent = null;
            located = "READ FAILED " + ex.GetType().Name + ": " + ex.Message;
        }

        string saved = "-";
        AttachmentView? view = parent?.Attachments.FirstOrDefault(a => string.Equals(a.FileName, named, StringComparison.Ordinal));
        if (view != null)
        {
            try
            {
                SaveAttachmentOutcome save = Service.SaveAttachment(hit.Id, view.Index, saveFolder);
                saved = "'" + Path.GetFileName(save.SavedPath) + "' " + save.SizeBytes.ToString(CultureInfo.InvariantCulture)
                    + " bytes, index " + view.Index.ToString(CultureInfo.InvariantCulture);
                if (view.Index != i + 1)
                {
                    problems.Add($"{label}: the name '{named}' found attachment {view.Index}, the probe is attachment {i + 1}");
                }
                else if (save.SizeBytes != size)
                {
                    problems.Add($"{label}: saved {save.SizeBytes} bytes, the attachment has {size}");
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                saved = "SAVE FAILED " + ex.GetType().Name + ": " + ex.Message;
                problems.Add($"{label}: save_attachment failed: {ex.Message}");
            }
        }

        _output.WriteLine($"{label}:   hit attachmentFileName '{named}'; read {located}; save {saved}");
        if (!string.Equals(named, realName, StringComparison.Ordinal))
        {
            problems.Add($"{label}: the hit reports attachmentFileName '{named}', the attachment's file name is '{realName}'");
        }

        if (parent == null)
        {
            problems.Add($"{label}: read did not open the parent: {located}");
        }
        else if (view == null)
        {
            problems.Add($"{label}: read's attachment list has no attachment named '{named}', the name the hit reports");
        }
    }

    /// <summary>Polls the user's MAPI root for each probe's attachment row, by its own term, SELECT only.</summary>
    private Dictionary<int, IReadOnlyDictionary<string, object?>> WaitForAttachmentRows(string tokenRoot, IReadOnlyList<int> wanted)
    {
        IIndexClient client = IndexClientFactory.CreateAuto(out _);
        Dictionary<int, IReadOnlyDictionary<string, object?>> found = new();
        Stopwatch waited = Stopwatch.StartNew();
        while (found.Count < wanted.Count && waited.Elapsed.TotalSeconds < IndexWaitSeconds)
        {
            foreach (int i in wanted)
            {
                if (found.ContainsKey(i))
                {
                    continue;
                }

                string sql = "SELECT TOP 10 System.ItemUrl, System.Subject, System.ItemNameDisplay, System.ItemPathDisplay FROM SystemIndex "
                    + "WHERE SCOPE='" + IndexSearchService.CurrentUserMapiRoot() + "' AND CONTAINS(System.Search.Contents, '\""
                    + tokenRoot + i.ToString(CultureInfo.InvariantCulture) + "\"')";
                try
                {
                    IReadOnlyDictionary<string, object?>? row = client.ExecuteRows(sql, 10, StatementTimeoutSeconds)
                        .FirstOrDefault(r => IndexRowFilter.IsAttachmentRow(IndexRows.Text(r, "System.ItemUrl")));
                    if (row != null)
                    {
                        found[i] = row;
                    }
                }
                catch (Exception ex) when (ex is System.Data.OleDb.OleDbException)
                {
                    // One lost poll.
                }
            }

            if (found.Count < wanted.Count)
            {
                Thread.Sleep(TimeSpan.FromSeconds(IndexPollSeconds));
            }
        }

        _output.WriteLine($"attachment rows: {found.Count} of {wanted.Count} after {waited.Elapsed.TotalSeconds:F0} s");
        return found;
    }

    /// <summary>One attachment to make: a file on disk (optionally shown under a display name), or an embedded item whose subject carries the words.</summary>
    private sealed record Probe(string Label, string? DiskName, string? DisplayName, string? EmbeddedSubjectWords);
}
