// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pane on a draft in which Outlook marks no quoted mail or no signature (<see cref="UnmarkedDraft"/>): one that
/// was begun in another mail program, and a plain-text one that was saved.
/// </summary>
public sealed partial class LivePaneTests
{
    /// <summary>
    /// The marks that the Outlook apps, Gmail and Thunderbird put around the mail that a reply quotes. Word shows
    /// nothing of them, so a new text would go over that mail and a signature below it. The pane says so before Claude
    /// is asked anything.
    /// </summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AReplyBegunInAnotherMailProgram_IsNotWrittenOver_AndThePaneSaysWhyBeforeItAsksClaude() => OnTheTestedAddIn(() =>
    {
        foreach ((string mark, bool wordKeepsIt) in new[]
        {
            ("<div id=\"divRplyFwdMsg\" dir=\"ltr\">", true), ("<div class=\"gmail_quote\">", false), ("<blockquote type=\"cite\">", false),
        })
        {
            DriveAReplyBegunElsewhere(mark, wordKeepsIt);
        }
    });

    /// <summary>A plain-text draft has no mark of its signature once it is saved. The pane must replace the signature
    /// all the same, and not put a second one below it.</summary>
    [Fact]
    [Trait("Requires", "AddInRegistry")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    [Trait("Requires", "Transport")]
    public void ASavedPlainTextReply_GetsAnotherSignatureInThePlaceOfItsOwn() => OnTheTestedAddIn(DriveASavedPlainTextReply);

    private void DriveAReplyBegunElsewhere(string mark, bool wordKeepsIt)
    {
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: "No answer was chosen", bodyAnswer: "NOT WANTED " + Marker);
        string quoted = "QUOTED" + Marker;
        string id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(
            Hub, _fixture.TaggedSubject("pane-elsewhere"), "My answer.", Array.Empty<string>());
        try
        {
            LiveOutlookTestMailer.SetDraftHtmlBody(
                Hub, id, Marker, "<html><body><div>My answer.</div>" + mark + "<p>" + quoted + "</p>" + mark.Split(' ')[0].Replace("<", "</", StringComparison.Ordinal) + "></body></html>");
            PaneControls.ParkPointer();
            _ = Service.UpdateDraft(id, importance: "high", display: true);
            OpenDraftReading opened = WaitFor(
                "the reply's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, id, Marker), r => r.Window != IntPtr.Zero && r.DraftText.Contains(quoted, StringComparison.Ordinal));
            IntPtr prompt = WaitForWindow("the pane's instruction box", () => PaneControls.Find(opened.Window, "WindowsForms10.EDIT", null));
            IntPtr edit = WaitForWindow("the pane's Edit current draft button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Edit current draft"));
            IntPtr sign = WaitForWindow("the pane's Select the best signature button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Select the best signature"));
            string before = Whole(id);

            PaneControls.SetText(prompt, "Rewrite this mail. " + Marker);
            ClickOnceEnabled(edit);
            WaitForThePanesWord(opened.Window, standIn, UnmarkedDraft.NoNewText);
            ClickOnceEnabled(sign);
            WaitForThePanesWord(opened.Window, standIn, UnmarkedDraft.NoSignature);
            Assert.Empty(standIn.Prompts());
            Assert.Equal(before, Whole(id));

            // Once Outlook has saved what a person changed in its window, the HTML is Word's, and of the three marks
            // only that of the Outlook apps is left (Office LTSC 2021 and 2024, runbook 4.22). A reply with one of the
            // other two is then known by its blockquote, where it has one, and by its title.
            LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Draft, nameof(DriveAReplyBegunElsewhere));
            Assert.True(
                LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, id, Marker, (item, document) =>
                {
                    ((dynamic)document).Range(0, 0).InsertBefore("Typed. ");
                    Assert.Null(DraftEdit.MarkMailChanged(item));
                    ((dynamic)item).Save();
                }),
                "no open window shows the draft");
            string html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, id);

            // Without its full stop: Word can put a spelling mark between the two (<span class=SpellE>Typed</span>.).
            Assert.Contains("Typed", html, StringComparison.Ordinal);
            Assert.Equal(wordKeepsIt, Regex.IsMatch(html, "divRplyFwdMsg|gmail_quote|type=\"?cite"));
            Assert.Equal(wordKeepsIt, StoredBody.OfHtml(html).QuotedByAnotherProgram);
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, id, Marker);
            TryDeleteArtifact(id);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            PaneControls.ParkPointer();
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private string Whole(string id)
    {
        string whole = string.Empty;
        Assert.True(LiveOutlookTestMailer.WorkInOpenDraft(Hub, id, Marker, document => whole = OpenDraftDocument.Whole(document)), "no open window shows the draft");
        return whole;
    }

    private void DriveASavedPlainTextReply()
    {
        using TestSignature first = TestSignature.Create(Marker, "P", withPicture: false);
        using TestSignature second = TestSignature.Create(Marker, "Q", withPicture: false);
        using ClaudeCliStandIn standIn = ClaudeCliStandIn.Install(signatureAnswer: second.Name, bodyAnswer: "NOT WANTED " + Marker);
        string quoted = "QUOTED" + Marker;
        string subject = _fixture.TaggedSubject("pane-plain");
        string? id = null;
        try
        {
            DateTime sent = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The mail to answer. " + quoted, attachmentPath: null, plainText: true);
            ComMailBrief seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sent);
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "reply_draft");
            id = Service.ReplyDraft(seed.EntryId, "My answer.", replyAll: false, display: false, signature: first.Name).EntryId;
            Assert.Equal(DraftFormat.Plain, LiveOutlookTestMailer.ReadFormFacts(Hub, id, Marker).BodyFormat);

            PaneControls.ParkPointer();
            _ = Service.UpdateDraft(id, importance: "high", display: true);
            OpenDraftReading opened = WaitFor(
                "the reply's compose window", () => LiveOutlookTestMailer.ReadOpenDraft(Hub, id, Marker), r => r.Window != IntPtr.Zero && r.DraftText.Length > 0);
            string before = Whole(id);
            Assert.Contains(first.BodyMarker, before, StringComparison.Ordinal);
            IntPtr sign = WaitForWindow("the pane's Select the best signature button", () => PaneControls.Find(opened.Window, "WindowsForms10.BUTTON", "Select the best signature"));
            ClickOnceEnabled(sign);
            bool asked = false;
            _ = WaitFor<string>("the second signature in the reply, or the pane's question", () => Whole(id), text =>
                (asked = PaneControls.ReadStatus(opened.Window).Contains(DraftReplacement.SignatureQuestion, StringComparison.Ordinal))
                    || text.Contains(second.BodyMarker, StringComparison.Ordinal));
            if (asked)
            {
                _output.WriteLine("the pane asked before it replaced the signature, whose text a plain-text draft has in another layout");
                Thread.Sleep(1000); // no double click any more: that time is 0.5 s unless a person changed it, 0.9 s at most
                ClickOnceEnabled(sign);
                _ = WaitFor<string>("the second signature in the reply", () => Whole(id), text => text.Contains(second.BodyMarker, StringComparison.Ordinal));
            }

            _output.WriteLine("pane status: \"" + PaneControls.ReadStatus(opened.Window) + "\"");
            string after = Whole(id);
            _output.WriteLine("before: " + before);
            _output.WriteLine("after:  " + after);
            after = after[after.IndexOf("\" text \"", StringComparison.Ordinal)..]; // without the signature's own text, which is before it
            Assert.DoesNotContain(first.BodyMarker, after, StringComparison.Ordinal);
            Assert.Equal(1, Regex.Count(after, Regex.Escape(second.BodyMarker)));
            int[] places = new[] { "My answer.", second.BodyMarker, quoted }.Select(part => after.IndexOf(part, StringComparison.Ordinal)).ToArray();
            Assert.True(places[0] >= 0 && places[1] > places[0] && places[2] > places[1], "the text, the signature and the quoted mail are not in their order");
        }
        finally
        {
            if (id != null)
            {
                LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, id, Marker);
                TryDeleteArtifact(id);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            PaneControls.ParkPointer();
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }
}
