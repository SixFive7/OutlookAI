// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;
using OutlookAI.McpServer.Tests.T1;
using static OutlookAI.McpServer.Tests.T2.LiveDraftChecks;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// update_draft, discard_draft and attachments, on drafts in the test mailbox alone. Every mail has the tag and is removed again.
/// <para>
/// <b>update_draft</b> is checked in the stored HTML, because the plain text does not show where the text ends and the signature
/// or the quoted mail begins. The old text has to be gone, and the signature and the quote still there: a tool that only adds the
/// new text would pass a test that looks for the new text.
/// </para>
/// <para>
/// <b>discard_draft</b> is the only tool that deletes a mail. It takes a draft that OutlookAI made, that is unsent and that stands
/// in Drafts. For each of the three there is a test in which the draft meets the other two, so that the refusal is the one meant.
/// </para>
/// <para>
/// <b>Attachments</b>: a code that confirms a send no longer fits once a file is added to the draft.
/// </para>
/// </summary>
[Collection(LiveCollections.Drafts)]
[Trait("Category", "Live")]
public sealed class LiveUpdateDiscardTests
{
    private readonly LiveDraftsFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveUpdateDiscardTests(LiveDraftsFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    // ================================================================== update_draft

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void UpdateDraft_ReplacesTheBodyRegion_LeavingTheSignatureIntact()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string original = "ORIGINALBODY" + Marker;
        string revised = "REVISEDBODY" + Marker;

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("body"), original + " first version.",
            display: false, signature: sig.Name);
        try
        {
            // Read through the product. A second program that opened a signed draft between OutlookAI's calls crashed Outlook, in
            // the middle of update_draft (Office LTSC 2024), so the test opens the draft itself only after the product's last call.
            string before = ProductHtml(draft.EntryId);
            Assert.Contains(original, before, StringComparison.Ordinal);
            _output.WriteLine(
                $"created draft: bodyPlacement={draft.BodyPlacement} signatureApplied={draft.SignatureApplied} "
                + $"signatureError={draft.SignatureError ?? "-"} htmlLen={before.Length}");

            // The signature's picture is in the mail itself. Word's InsertFile leaves a picture as a link to the file on disk,
            // which shows on this PC alone and which update_draft cannot carry over.
            string cidBefore = RequireCidImage(before, "created draft");
            Assert.DoesNotContain("src=\"file:///", before, StringComparison.OrdinalIgnoreCase);
            Assert.NotEmpty(Service.Read(draft.EntryId, maxBodyChars: 0).Attachments!);
            _output.WriteLine($"created draft's picture: embedded as {cidBefore}, backed by an inline attachment");

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(
                draft.EntryId, body: revised + " second version.", display: false);

            Assert.Equal("updated", updated.Status);
            Assert.Contains("body", updated.Changed!);
            Assert.Equal("text", updated.BodyFormat);
            Assert.Equal("wordEditor", updated.BodyPlacement);

            // What an agent reads next, and the attachments: the product's last calls on the draft. Only then does the test
            // open it.
            ReadOutcome readBack = Service.Read(updated.EntryId, maxBodyChars: 2000);
            IReadOnlyList<AttachmentView> attachmentsAfter = Service.Read(updated.EntryId, maxBodyChars: 0).Attachments!;

            string after = RequireHtmlBody(updated.EntryId);

            // Before the checks, so that a failure shows how it went wrong: the old text alone means that the change was not saved,
            // and both texts mean that the old one was not taken out.
            _output.WriteLine(
                $"updated draft: oldAt={after.IndexOf(original, StringComparison.Ordinal)} "
                + $"newAt={after.IndexOf(revised, StringComparison.Ordinal)} "
                + $"htmlLen {before.Length}->{after.Length} "
                + $"sameEntryId={string.Equals(updated.EntryId, draft.EntryId, StringComparison.OrdinalIgnoreCase)}");

            // An agent that reads the draft sees the new text alone.
            Assert.DoesNotContain(original, readBack.Body!, StringComparison.Ordinal);
            Assert.Contains(revised, readBack.Body!, StringComparison.Ordinal);

            // The stored HTML has it too: the new text in place of the old one, and not beside it.
            Assert.DoesNotContain(original, after, StringComparison.Ordinal);
            int bodyAt = RequireIndexOf(after, revised, "revised body");

            // The signature is still there, below the new text.
            int anchorAt = RequireIndexOf(after, "_MailAutoSig", "signature region");
            int signatureAt = RequireIndexOf(after, "testhandtekening", "signature content");
            Assert.True(bodyAt < anchorAt, $"revised body must precede the signature region (body@{bodyAt} sig@{anchorAt})");
            Assert.True(bodyAt < signatureAt, "revised body must precede the signature content");
            AssertBodyInsideWordSection(after, bodyAt);

            // The signature's picture came through: the same cid: in the HTML, and the attachment behind it. Without the attachment
            // the recipient sees a broken picture, and without the cid: a file that nobody added.
            Assert.Equal(cidBefore, RequireCidImage(after, "revised draft"));
            Assert.DoesNotContain("v:rect", after, StringComparison.OrdinalIgnoreCase);
            Assert.NotEmpty(attachmentsAfter);
            Assert.Null(updated.InlineImagesDropped);
            Assert.Null(updated.InlineImagesAdvice);
            _output.WriteLine(
                $"signature picture after the update: {cidBefore} still referenced, {attachmentsAfter.Count} attachment(s) intact");
            _output.WriteLine($"body replaced: bodyAt={bodyAt} anchorAt={anchorAt} contentAt={signatureAt}; old text absent");
        }
        finally
        {
            CleanupDraft(draft.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void UpdateDraft_ReportsAnInlineImageItCannotCarryOver_AndReapplyingTheSignatureRestoresIt()
    {
        // A draft whose signature has its picture as a link to a file, as Word's InsertFile makes it. Word cannot write such a
        // link back, so a change of the text loses the picture. The answer has to say so, and what it advises has to work.
        using TestSignature sig = TestSignature.Create(Marker);

        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("linked-picture"), "LINKED" + Marker,
            display: false, signature: sig.Name);
        try
        {
            // Until the product's last call on the draft, the test reads it through the product (the test above says why). It opens
            // it once itself, for the write below, which no tool can do. That opens no window.
            string current = ProductHtml(draft.EntryId);
            RequireCidImage(current, "created draft");

            // The same picture as a link to the signature's file. The helper writes only in a draft that has the tag and this run's
            // marker.
            int cidAt = current.IndexOf("src=\"cid:", StringComparison.OrdinalIgnoreCase);
            int cidEnd = current.IndexOf('"', cidAt + 5);
            Assert.True(cidAt > 0 && cidEnd > cidAt, "the created draft must carry a cid: image to downgrade");
            string linkTarget = "file:///"
                + Path.GetDirectoryName(sig.FilePath)!.Replace('\\', '/') + "/"
                + Path.GetFileNameWithoutExtension(sig.FilePath) + "_files/sigimg.png";
            LiveOutlookTestMailer.SetDraftHtmlBody(
                Hub, draft.EntryId, Marker, current.Substring(0, cidAt) + "src=\"" + linkTarget + current.Substring(cidEnd));

            string legacy = ProductHtml(draft.EntryId);
            Assert.Contains("src=\"file:///", legacy, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(1, CountImages(legacy));

            // The change loses the picture, and the answer says so.
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome lost = Service.UpdateDraft(
                draft.EntryId, body: "LOST" + Marker, display: false);

            string afterLoss = ProductHtml(lost.EntryId);
            _output.WriteLine(
                $"update of a draft with a linked picture: images {CountImages(legacy)}->{CountImages(afterLoss)} "
                + $"reported={lost.InlineImagesDropped?.ToString() ?? "null"}");
            Assert.Equal(0, CountImages(afterLoss));
            Assert.Equal(1, lost.InlineImagesDropped);
            Assert.NotNull(lost.InlineImagesAdvice);
            Assert.Contains("signature", lost.InlineImagesAdvice!, StringComparison.OrdinalIgnoreCase);

            // Putting the signature in again, as the answer advises, brings the picture back, and now in the mail itself.
            UpdateDraftOutcome restored = Service.UpdateDraft(
                lost.EntryId, body: "RESTORED" + Marker, signature: sig.Name, display: false);

            string afterRemedy = ProductHtml(restored.EntryId);
            string cid = RequireCidImage(afterRemedy, "draft after the signature was re-applied");
            Assert.Null(restored.InlineImagesDropped);

            // So the next change keeps it.
            UpdateDraftOutcome again = Service.UpdateDraft(
                restored.EntryId, body: "AGAIN" + Marker, display: false);
            Assert.Equal(cid, RequireCidImage(RequireHtmlBody(again.EntryId), "draft after a further revision"));
            Assert.Null(again.InlineImagesDropped);
            _output.WriteLine($"signature asked for again: signature re-applied, image embedded as {cid}, survives a further revision");
        }
        finally
        {
            CleanupDraft(draft.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void UpdateDraft_OnAReply_ReplacesTheBody_AndKeepsTheQuotedOriginal()
    {
        string quoteToken = "QUOTESEED" + Marker;
        string original = "REPLYFIRST" + Marker;
        string revised = "REPLYSECOND" + Marker;

        string seedSubject = _fixture.TaggedSubject("quote-seed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, quoteToken + " seed body.", null);
        try
        {
            ComMailBrief arrived = WaitForInboxArrival(seedSubject, sentUtc);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "reply_draft");
            DraftOutcome reply = Service.ReplyDraft(arrived.EntryId, original + " first.", display: false);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(
                reply.EntryId, bodyHtml: "<p><strong>" + revised + "</strong> second.</p>", display: false);

            Assert.Equal("html", updated.BodyFormat);
            Assert.Equal("wordEditor", updated.BodyPlacement);

            string html = RequireHtmlBody(updated.EntryId);
            _output.WriteLine(
                $"updated reply: oldAt={html.IndexOf(original, StringComparison.Ordinal)} "
                + $"newAt={html.IndexOf(revised, StringComparison.Ordinal)} htmlLen={html.Length}");
            Assert.DoesNotContain(original, html, StringComparison.Ordinal);
            int bodyAt = RequireIndexOf(html, revised, "revised reply body");
            int quoteAt = RequireIndexOf(html, quoteToken, "quoted original");

            Assert.True(bodyAt < quoteAt, $"revised body must precede the quoted original (body@{bodyAt} quote@{quoteAt})");
            AssertBodyInsideWordSection(html, bodyAt);
            _output.WriteLine($"reply's body replaced: bodyAt={bodyAt} quoteAt={quoteAt}; old body absent, quote intact");
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_ReplacesSubjectAndRecipients_KeepingThreadingAndTheOtherFields()
    {
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: Hub, _fixture.TaggedSubject("fields"), "Recipient replace probe " + Marker,
            display: false);
        try
        {
            string newSubject = _fixture.TaggedSubject("fields-renamed");

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(
                draft.EntryId,
                subject: newSubject,
                cc: string.Empty, // an empty list takes everybody off
                importance: "high",
                requestReadReceipt: true,
                display: false);

            Assert.Equal(newSubject, updated.Subject);
            Assert.Contains("subject", updated.Changed!);
            Assert.Contains("cc", updated.Changed!);
            Assert.Equal("high", updated.Importance);
            Assert.True(updated.ReadReceiptRequested);

            // The draft had a Cc. It is gone, and the To that was not given stays.
            Assert.DoesNotContain(updated.Recipients!, r => string.Equals(r.Kind, "cc", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(updated.Recipients!, r => string.Equals(r.Kind, "to", StringComparison.OrdinalIgnoreCase));

            // The saved draft has the same as the answer.
            ComDraftInfo info = RequireMailInfo(updated.EntryId);
            Assert.Equal(newSubject, info.Subject);
            Assert.Equal(2, info.Importance);
            Assert.True(info.ReadReceiptRequested);
            Assert.DoesNotContain(info.Recipients, r => string.Equals(r.Kind, "cc", StringComparison.OrdinalIgnoreCase));
            _output.WriteLine($"fields: subject replaced, cc cleared, recipients={info.Recipients.Count}, importance={info.Importance}");
        }
        finally
        {
            CleanupDraft(draft.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    // ================================================================== discard_draft

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void DiscardDraft_SoftDeletesItsOwnDraft_GoneFromDrafts_PresentInDeletedItems()
    {
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("discard"), "Discard round trip " + Marker, display: false);
        string entryId = draft.EntryId;
        try
        {
            string draftsFolder = draft.Folder ?? "Drafts";

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Delete, "discard_draft");
            DiscardDraftOutcome discarded = Service.DiscardDraft(entryId);

            Assert.True(discarded.Discarded);
            Assert.Equal(entryId, discarded.EntryId);
            Assert.Equal(draftsFolder, discarded.FromFolder);
            Assert.False(string.IsNullOrEmpty(discarded.ToFolder), "the Deleted Items folder must be named");

            // It is gone from Drafts. Exchange gives the mail a new id in Deleted Items, so the old one opens nothing. A data file
            // (PST) keeps the id: the old one then opens the mail in Deleted Items, and the answer has to give that same id.
            ComDraftInfo? stillOpens = _fixture.VerifySession.TryGetMailInfo(entryId, _fixture.GetStoreId(Hub), out string? goneError);
            if (stillOpens == null)
            {
                _output.WriteLine($"old id no longer opens: {goneError ?? "-"}");
            }
            else
            {
                _output.WriteLine($"old id still opens - the store kept the EntryID across the soft delete: "
                    + $"parent='{stillOpens.ParentFolderName}', re-located id {(string.Equals(discarded.NewEntryId, entryId, StringComparison.OrdinalIgnoreCase) ? "is the same id" : "DIFFERS")}");
                Assert.Equal(discarded.ToFolder, stillOpens.ParentFolderName);
                Assert.Equal(entryId, discarded.NewEntryId, ignoreCase: true);
            }

            // It stands in Deleted Items, under the id the answer gives.
            Assert.False(string.IsNullOrEmpty(discarded.NewEntryId), "the discarded draft must be re-located in Deleted Items");
            ComDraftInfo moved = RequireMailInfo(discarded.NewEntryId!);
            Assert.Equal(draft.Subject, moved.Subject);
            Assert.Equal(discarded.ToFolder, moved.ParentFolderName);

            // The answer says how to take it back.
            Assert.Contains("move_mail", discarded.Advice!, StringComparison.Ordinal);
            _output.WriteLine($"discard: {draftsFolder} -> {discarded.ToFolder}, newEntryId re-located, undo advertised");
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void DiscardDraft_RefusesADraftThisServerDidNotMake_EvenThoughItIsAnUnsentHubDraft()
    {
        // The draft is unsent and in Drafts, but the test's own helper made it, so OutlookAI does not know its id.
        string subject = _fixture.TaggedSubject("foreign");
        string entryId = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
            Hub, subject, "Not made by the server " + Marker, Array.Empty<string>());
        try
        {
            Assert.False(Service.DraftRegistry.Contains(entryId), "precondition: the server must not know this draft");

            DraftRefusedException ex = Assert.Throws<DraftRefusedException>(() => Service.DiscardDraft(entryId));

            Assert.Equal("not_created_by_this_server", ex.Reason);
            Assert.Contains("Ask the user to delete it in Outlook", ex.Message, StringComparison.Ordinal);

            // A refusal deletes nothing.
            Assert.Equal(subject, RequireMailInfo(entryId).Subject);
            _output.WriteLine("discard refused: unregistered draft refused, draft still present");
        }
        finally
        {
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void DiscardDraft_RefusesASentItem_EvenWhenTheRegistryGateIsSatisfied()
    {
        // The id of a sent mail is put among those of OutlookAI's own drafts, so that only the check for unsent is left to refuse.
        string seedSubject = _fixture.TaggedSubject("sent");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, seedSubject, "Sent-item refusal probe " + Marker, null);
        string? registered = null;
        try
        {
            ComMailBrief arrived = WaitForInboxArrival(seedSubject, sentUtc);
            Service.DraftRegistry.Register(arrived.EntryId);
            registered = arrived.EntryId;

            DraftRefusedException ex = Assert.Throws<DraftRefusedException>(() => Service.DiscardDraft(arrived.EntryId));

            Assert.Equal("not_an_unsent_draft", ex.Reason);
            Assert.Contains("already been sent", ex.Message, StringComparison.Ordinal);

            // The mail is still there.
            Assert.Equal(seedSubject, RequireMailInfo(arrived.EntryId).Subject);
            _output.WriteLine("discard refused: sent item refused with the registry gate satisfied, item still present");
        }
        finally
        {
            // Taken out again, so that no later test finds an id there that OutlookAI did not put in.
            Service.DraftRegistry.Forget(registered);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void DiscardDraft_RefusesAnUnsentItemOutsideDrafts_AndSoDoesUpdateDraft()
    {
        // An unsent draft outside Drafts. Its new id is put among those of OutlookAI's own drafts, so that only the folder is left
        // to refuse it for.
        LiveOutlookTestMailer.DeleteTestFolders(Hub);
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("elsewhere"), "Outside-drafts probe " + Marker, display: false);
        string? movedEntryId = null;
        try
        {
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Move, "move_mail");
            MoveMailOutcome move = Service.MoveMail(
                new[] { draft.EntryId }, LiveIds.EnsureTestFolder(Service, Hub, LiveOutlookTestMailer.TestFolderNamePrefix));
            Assert.Null(move.Items[0].Error);
            string movedId = move.Items[0].NewEntryId!;
            movedEntryId = movedId;
            Service.DraftRegistry.Register(movedId);

            DraftRefusedException discardEx = Assert.Throws<DraftRefusedException>(() => Service.DiscardDraft(movedId));
            Assert.Equal("not_in_drafts_folder", discardEx.Reason);
            Assert.Contains("does not stand in a Drafts folder", discardEx.Message, StringComparison.Ordinal);

            // update_draft refuses it for the same reason.
            DraftRefusedException updateEx = Assert.Throws<DraftRefusedException>(
                () => Service.UpdateDraft(movedId, subject: _fixture.TaggedSubject("should-not-happen"), display: false));
            Assert.Equal("not_in_drafts_folder", updateEx.Reason);

            // Neither refusal changed it.
            Assert.Equal(draft.Subject, RequireMailInfo(movedId).Subject);
            _output.WriteLine("refused: item outside Drafts refused by discard_draft and update_draft, item untouched");
        }
        finally
        {
            Service.DraftRegistry.Forget(movedEntryId);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            LiveOutlookTestMailer.DeleteTestFolders(Hub);
        }

        AssertNoTaggedArtifactsRemain();
    }

    // ================================================================== attachments

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void NewDraft_WithAttachments_ReportsWhatActuallyLandedOnTheSavedDraft()
    {
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-attach");
        Directory.CreateDirectory(directory);
        DraftOutcome? draft = null;
        try
        {
            string one = WriteTempFile(directory, "quote-" + Marker + ".txt", 120);
            string two = WriteTempFile(directory, "terms-" + Marker + ".txt", 640);
            string three = WriteTempFile(directory, "notes-" + Marker + ".txt", 2048);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
            draft = Service.NewDraft(
                Hub, Hub, cc: null, _fixture.TaggedSubject("attach"), "Attachment probe " + Marker,
                display: false, attachments: new[] { one, two, three });

            Assert.Equal(3, draft.AttachmentsRequested);
            Assert.NotNull(draft.Attachments);
            Assert.Equal(3, draft.Attachments!.Count);

            string[] names = draft.Attachments.Select(a => a.FileName!).OrderBy(n => n, StringComparer.Ordinal).ToArray();
            Assert.Equal(
                new[] { Path.GetFileName(one), Path.GetFileName(three), Path.GetFileName(two) }
                    .OrderBy(n => n, StringComparer.Ordinal).ToArray(),
                names);

            // The sizes are read from the saved draft, and are those on disk.
            AttachmentView first = draft.Attachments.Single(a => a.FileName == Path.GetFileName(one));
            Assert.Equal(120, first.SizeBytes);
            Assert.Equal(120 + 640 + 2048, draft.AttachmentsTotalBytes);

            // read lists the same files.
            ReadOutcome read = Service.Read(draft.EntryId, maxBodyChars: 0);
            Assert.Equal(3, read.Attachments!.Count);
            _output.WriteLine($"attach: 3 files on the saved draft, {draft.AttachmentsTotalBytes} bytes total");
        }
        finally
        {
            if (draft != null)
            {
                CleanupDraft(draft.EntryId);
            }

            ScratchFiles.TryDeleteTree(directory);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_AddsAndRemovesAttachments_AndSaysWhatMatchedNothing()
    {
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-attach-update");
        Directory.CreateDirectory(directory);
        DraftOutcome? draft = null;
        try
        {
            string keep = WriteTempFile(directory, "keep-" + Marker + ".txt", 64);
            string drop = WriteTempFile(directory, "drop-" + Marker + ".txt", 128);
            string added = WriteTempFile(directory, "added-" + Marker + ".txt", 256);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
            draft = Service.NewDraft(
                Hub, Hub, cc: null, _fixture.TaggedSubject("attach-update"), "Attachment update probe " + Marker,
                display: false, attachments: new[] { keep, drop });

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(
                draft.EntryId,
                attachments: new[] { added },
                removeAttachments: new[] { Path.GetFileName(drop), "never-attached.pdf" },
                display: false);

            Assert.Equal(new[] { Path.GetFileName(added) }, updated.AttachmentsAdded);
            Assert.Equal(new[] { Path.GetFileName(drop) }, updated.AttachmentsRemoved);
            Assert.Equal(new[] { "never-attached.pdf" }, updated.AttachmentsNotFound);

            string[] final = updated.Attachments!.Select(a => a.FileName!).OrderBy(n => n, StringComparer.Ordinal).ToArray();
            Assert.Equal(
                new[] { Path.GetFileName(added), Path.GetFileName(keep) }.OrderBy(n => n, StringComparer.Ordinal).ToArray(),
                final);
            _output.WriteLine($"attachments updated: added={Path.GetFileName(added)} removed={Path.GetFileName(drop)} final={string.Join(",", final)}");
        }
        finally
        {
            if (draft != null)
            {
                CleanupDraft(draft.EntryId);
            }

            ScratchFiles.TryDeleteTree(directory);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void UpdateDraft_AddingAFileAndRemovingItsName_LeavesTheNewOne()
    {
        // The tool adds first and then removes the copies with the lowest numbers, so it counts on Outlook putting a new
        // attachment last. The other way round, the old file is what goes out.
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-attach-replace");
        string newer = Path.Combine(directory, "newer");
        Directory.CreateDirectory(newer);
        DraftOutcome? draft = null;
        try
        {
            string name = "offer-" + Marker + ".txt";
            string oldFile = WriteTempFile(directory, name, 64);
            string newFile = WriteTempFile(newer, name, 256);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
            draft = Service.NewDraft(
                Hub, Hub, cc: null, _fixture.TaggedSubject("attach-replace"), "Attachment replace probe " + Marker,
                display: false, attachments: new[] { oldFile });

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            UpdateDraftOutcome updated = Service.UpdateDraft(
                draft.EntryId, attachments: new[] { newFile }, removeAttachments: new[] { name }, display: false);

            Assert.Equal(new[] { name }, updated.AttachmentsAdded);
            Assert.Equal(new[] { name }, updated.AttachmentsRemoved);
            AttachmentView left = Assert.Single(updated.Attachments!);
            _output.WriteLine($"replaced a 64 byte file by one of 256 bytes with the same name; left: {left.SizeBytes} bytes");
            Assert.Equal(name, left.FileName);
            Assert.Equal(256, left.SizeBytes);
        }
        finally
        {
            if (draft != null)
            {
                CleanupDraft(draft.EntryId);
            }

            ScratchFiles.TryDeleteTree(directory);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void AttachingAFile_InvalidatesAPendingSendToken()
    {
        // A code that the user has confirmed must not fit once the mail carries something else. Nothing is sent here: the send has
        // to be refused.
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-send-code");
        Directory.CreateDirectory(directory);
        DraftOutcome? draft = null;
        try
        {
            string file = WriteTempFile(directory, "late-" + Marker + ".txt", 321);

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
            draft = Service.NewDraft(
                Hub, Hub, cc: null, _fixture.TaggedSubject("send-code"), "Token interlock probe " + Marker, display: false);

            string? drafts = RequireMailInfo(draft.EntryId).ParentFolderEntryId;
            Assert.NotNull(drafts);
            SendOutcome issued = Service.Send(draft.EntryId);
            Assert.Equal("confirmation_required", issued.Status);
            Assert.False(issued.Sent);
            string token = issued.ConfirmToken!;

            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            Service.UpdateDraft(draft.EntryId, attachments: new[] { file }, display: false);

            SendRefusedException refused = Assert.Throws<SendRefusedException>(
                () => Service.Send(draft.EntryId, token));

            Assert.Equal("draft_changed", refused.Reason);
            Assert.Equal(drafts, RequireMailInfo(draft.EntryId).ParentFolderEntryId, ignoreCase: true); // still where it was made, and not in the Outbox
            _output.WriteLine("send code after a change: token issued, one file attached, send refused with draft_changed - nothing sent");
        }
        finally
        {
            if (draft != null)
            {
                CleanupDraft(draft.EntryId);
            }

            ScratchFiles.TryDeleteTree(directory);
        }

        AssertNoTaggedArtifactsRemain();
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void SendContentHash_IsStableOnAnUntouchedDraft_ButSeesAMarkupOnlyEdit()
    {
        // A confirm code belongs to what the draft holds. The hash of that must stay the same while nobody changes the draft, or
        // every send would be refused. And it must see a change in the HTML alone, such as the same words with another link.
        LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, _fixture.TaggedSubject("content-hash"), body: null, display: false,
            bodyHtml: "<p>Please review the <a href=\"https://example.com/terms-a\">terms</a> before Friday.</p>");
        try
        {
            string storeId = _fixture.GetStoreId(Hub);
            string baseline = ComputeHash(draft.EntryId, storeId, out string? plainBefore, out string? digestBefore);
            string repeat = ComputeHash(draft.EntryId, storeId, out _, out string? digestRepeat);

            // Read twice, unchanged: the same hash.
            Assert.Equal(digestBefore, digestRepeat);
            Assert.Equal(baseline, repeat);
            Assert.False(string.IsNullOrEmpty(digestBefore), "the HTML digest must actually be computed, not silently null");

            string htmlBefore = RequireHtmlBody(draft.EntryId);

            // The same words, with another link behind them.
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "update_draft");
            Service.UpdateDraft(
                draft.EntryId,
                bodyHtml: "<p>Please review the <a href=\"https://example.com/terms-b\">terms</a> before Friday.</p>",
                display: false);

            // Outlook writes a link's address into the plain text as well, so the whole hash can change through that. The digest is
            // of the HTML alone.
            string afterMarkupEdit = ComputeHash(draft.EntryId, storeId, out string? plainAfter, out string? digestAfter);
            Assert.NotEqual(digestBefore, digestAfter);
            string htmlAfter = RequireHtmlBody(draft.EntryId);

            string normalizedBefore = Normalize(plainBefore);
            string normalizedAfter = Normalize(plainAfter);
            _output.WriteLine(
                $"send hash: htmlLen {htmlBefore.Length}->{htmlAfter.Length}; "
                + $"htmlChanged={!string.Equals(htmlBefore, htmlAfter, StringComparison.Ordinal)}; "
                + $"termsA(before/after)={htmlBefore.Contains("terms-a", StringComparison.Ordinal)}/{htmlAfter.Contains("terms-a", StringComparison.Ordinal)}; "
                + $"termsB(before/after)={htmlBefore.Contains("terms-b", StringComparison.Ordinal)}/{htmlAfter.Contains("terms-b", StringComparison.Ordinal)}; "
                + $"digestChanged={!string.Equals(digestBefore, digestAfter, StringComparison.Ordinal)}; "
                + $"plainTextIdentical={string.Equals(normalizedBefore, normalizedAfter, StringComparison.Ordinal)}; "
                + $"plainLen {normalizedBefore.Length}->{normalizedAfter.Length}");

            // Without this, a link could be exchanged after the user said yes, and the code would still fit.
            Assert.NotEqual(baseline, afterMarkupEdit);
        }
        finally
        {
            CleanupDraft(draft.EntryId);
        }

        AssertNoTaggedArtifactsRemain();
    }

    // ================================================================== helpers

    private string ComputeHash(string entryId, string storeId, out string? plainBody, out string? htmlDigest)
    {
        ComSendableDraftState? state = _fixture.VerifySession.TryGetSendableDraftState(entryId, storeId, out string? error);
        Assert.True(state != null, $"sendable state unavailable: {error ?? "unknown"}");
        plainBody = state!.BodyText;
        htmlDigest = state.BodyHtmlDigest;
        return SendContentHash.Compute(
            state.Subject, state.Recipients, state.BodyText, null, state.Attachments, state.BodyHtmlDigest);
    }

    private static string Normalize(string? text)
    {
        return (text ?? string.Empty).Replace("\r\n", "\n").Replace('\r', '\n').Trim();
    }

    private static string WriteTempFile(string directory, string name, int bytes)
    {
        string path = Path.Combine(directory, name);
        File.WriteAllBytes(path, Enumerable.Repeat((byte)'x', bytes).ToArray());
        return path;
    }

    /// <summary>
    /// The <c>cid:</c> of the one picture in the draft's HTML, which has to be in the mail itself. So the picture of before a
    /// change can be compared with the one after it.
    /// </summary>
    private static string RequireCidImage(string html, string what)
    {
        Assert.Equal(1, CountImages(html));
        int at = html.IndexOf("src=\"cid:", StringComparison.OrdinalIgnoreCase);
        Assert.True(at > 0, $"the {what} must reference its inline image by cid:, not by a file:/// link");
        int end = html.IndexOf('"', at + 5);
        Assert.True(end > at, $"the {what}'s cid: reference must be a terminated attribute");
        return html.Substring(at + 5, end - at - 5);
    }

    private static int CountImages(string html)
    {
        return OutlookAI.Core.Text.HtmlBodyComposer.CountInlineImages(html);
    }

    private string RequireHtmlBody(string entryId) =>
        LiveDraftChecks.RequireHtmlBody(_fixture.VerifySession, entryId, _fixture.GetStoreId(Hub));

    /// <summary>The draft's stored HTML through the product's read, for a look between two of the product's calls on it.</summary>
    private string ProductHtml(string entryId) => LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, entryId);

    private ComDraftInfo RequireMailInfo(string entryId) =>
        LiveDraftChecks.RequireMailInfo(_fixture.VerifySession, entryId, _fixture.GetStoreId(Hub));

    private ComMailBrief WaitForInboxArrival(string subject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc);
    }

    private void CleanupDraft(string entryId) => LiveDraftCleanup.DeleteDraft(Hub, Marker, entryId);

    private void AssertNoTaggedArtifactsRemain() => LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
}
