// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The name of an attachment reaches an agent as it is, also when it holds a percent sign. An attachment's address in the
/// index ends with <c>/at=&lt;id&gt;:&lt;file name&gt;</c>, and the product reads the name from there: for the hit's
/// <c>attachmentFileName</c>, and for the subject by which <c>read</c> looks for the mail when the address itself does not
/// open it.
/// <para>
/// The index writes an attachment's file name without any code: <c>OutlookAI 50% off.txt</c> and <c>OutlookAI %2A
/// look-alike.txt</c> stand in the address as they are, unlike the name of a store or a folder, whose <c>%</c> is
/// <c>%25</c>. So the product must decode nothing there, or the second would become <c>OutlookAI * look-alike.txt</c>
/// (<c>T1/MapiItemUrlTests</c> holds how it reads the address). It is the file name that stands there, never the display
/// name.
/// </para>
/// <para>
/// The characters <c>/ \ * ?</c> cannot be tried. No file on disk can have them in its name, Outlook refuses to write
/// PR_ATTACH_LONG_FILENAME through the PropertyAccessor, and it takes them out of the file name it gives an attached mail.
/// Only mail from another system can have them. The test fails when Outlook leaves one in, because then they can be tried.
/// </para>
/// <para>
/// For each name the test follows what an agent does: the hit names the file, <c>read</c> opens the mail and lists an
/// attachment of exactly that name, and <c>save_attachment</c> saves it, with its size, into OutlookAI's download folder.
/// </para>
/// <para>
/// It makes two tagged drafts in the test mailbox, one to attach and one with the attachments, from files in a temp folder
/// of its own. The saved copies go into a folder of this run inside the download folder. All of it is removed at the end,
/// the folders by their own paths.
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveAttachmentNameEncodingTests
{
    private const int IndexWaitSeconds = 300;
    private const int IndexPollSeconds = 5;
    private const int StatementTimeoutSeconds = 15;

    /// <summary>The characters that an attachment's file name cannot be given on a test machine.</summary>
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

        // A file's own name can hold '%' but none of / \ * ?, a display name can hold anything, and an attached mail is
        // named after its subject. The last two probes show where such a name goes.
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

            // The attached mail only for its name: the index had no entry for it after 300 s, so none is waited for.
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

                // The address has the file name, as it is.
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
    /// What an agent does: the hit names an attachment, read opens the mail and lists its attachments, and the one the hit
    /// named is found in that list by its name and saved by its index.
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

    /// <summary>Waits until the index has the entry of each probe's attachment, looked for by the probe's own word.</summary>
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

    /// <summary>One attachment to make: a file, which can be shown under another name, or an attached mail whose subject holds the words.</summary>
    private sealed record Probe(string Label, string? DiskName, string? DisplayName, string? EmbeddedSubjectWords);
}
