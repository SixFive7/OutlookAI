using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A draft the product made leaves Outlook as a mail every mail program can read. The regular tests read a draft in
/// Outlook, and a mail that left as plain text with a winmail.dat looks whole there, on both ends: that is how OutlookAI
/// came to send such mails without one test failing (2026-11-18 to 2026-12-28, in no release). So here each of the
/// four kinds is made and sent by the product, to the hub itself, and read raw from the guest's own mail server. The reply
/// and the forward answer a mail signed in Outlook, and leave with all that its sender wrote and signed.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftsLeaveAsNormalMailTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftsLeaveAsNormalMailTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void EachKindOfDraft_AndTwoRevisedByUpdateDraft_LeaveWithTheirTextTheirPictureAndNoWinmailDat()
    {
        if (_fixture.Settings.MailSink == null)
        {
            _output.WriteLine("NOT RUN: this machine sends through a real mail server, which keeps no copy of a mail as it left.");
            return;
        }

        List<string> wrong = new();
        List<string> made = new();
        try
        {
            using DraftsOnTheWire wire = new(Hub, Marker);
            using TestSignature senders = TestSignature.Create(Marker, "S1");
            string html = SignedBySomebody(wire, senders, made, wrong);
            string plain = Received("wire-seed-plain", plainText: true);
            foreach (string kind in DraftsOnTheWire.Kinds)
            {
                string token = "WIRE" + kind + Marker;
                DraftOutcome draft = wire.Make(Service, kind, kind == DraftsOnTheWire.PlainReply ? plain : html, token, _fixture.TaggedSubject("wire-" + kind));
                made.Add(draft.EntryId);
                Assert.Equal("wordEditor", draft.BodyPlacement);
                MailOnTheWire? left = Look(wire, draft, kind, kind, token, wrong);

                // The mail that is answered was signed in Outlook, whose hidden mark of that signature came along with it.
                if (left != null && kind is DraftsOnTheWire.Reply or DraftsOnTheWire.Forward
                    && DraftsOnTheWire.NotOnceInOrder(
                        DraftsOnTheWire.PlainTextOf(left!), token, DraftsOnTheWire.SignatureWord, DraftsOnTheWire.QuotedWords, senders.BodyMarker[^6..]) is string taken)
                {
                    wrong.Add(kind + ", of the mail it answers: " + taken);
                }
            }

            foreach (string kind in new[] { DraftsOnTheWire.New, DraftsOnTheWire.PlainReply })
            {
                bool plainReply = kind == DraftsOnTheWire.PlainReply;
                string token = "WIREsecond" + kind + Marker;
                DraftOutcome first = wire.Make(Service, kind, plainReply ? plain : null, "WIREfirst" + kind + Marker, _fixture.TaggedSubject("wire-revised-" + kind));
                made.Add(first.EntryId);
                (string? text, string? markup) = DraftsOnTheWire.Body(kind, token);
                LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Draft, "wire update_draft");
                UpdateDraftOutcome update = Service.UpdateDraft(first.EntryId, body: text, bodyHtml: markup, display: false);
                made.Add(update.EntryId);

                // The plain-text one has DraftsOnTheWire.KnownFault: held to all but the signature, and the output says so.
                Look(wire, update, kind, kind + ", revised", token, wrong, signed: !plainReply);
            }

            _output.WriteLine("wire: " + wire.SinkFacts);
        }
        finally
        {
            foreach (string entryId in made)
            {
                LiveDraftCleanup.DeleteDraft(Hub, Marker, entryId);
            }
        }

        Assert.True(wrong.Count == 0, string.Join(Environment.NewLine, wrong));
        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
    }

    /// <summary>Sends a draft, waits until it is in the Inbox, and holds it to the rule. The mail as it left, null when it was not caught.</summary>
    private MailOnTheWire? Look(DraftsOnTheWire wire, DraftOutcomeBase draft, string kind, string what, string token, List<string> wrong, bool signed = true)
    {
        DateTime sentUtc = DateTime.UtcNow;
        SinkMail? mail = wire.Send(Service, draft.EntryId);

        // In the Inbox before the next one: what has not arrived yet, no clean-up finds.
        _ = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, draft.Subject!, sentUtc);
        if (mail == null)
        {
            wrong.Add(what + ": no mail came to the sink (" + wire.SinkFacts + ")");
            return null;
        }

        MailOnTheWire left = MailOnTheWire.Parse(mail.Raw);
        _output.WriteLine("wire " + what + ": " + left.Root.Describe());
        if (!signed)
        {
            _output.WriteLine("wire " + what + ": " + DraftsOnTheWire.KnownFault(left));
        }

        if (DraftsOnTheWire.WhatIsWrong(left, kind, token, signed) is string problem)
        {
            wrong.Add(what + ": " + problem);
        }

        return left;
    }

    /// <summary>
    /// An HTML mail to answer that was written and signed in Outlook, as most are: sent to the hub by the product and received,
    /// with Outlook's hidden mark over its signature.
    /// </summary>
    private string SignedBySomebody(DraftsOnTheWire wire, TestSignature signature, List<string> made, List<string> wrong)
    {
        LiveStoreWriteGuard.Assert(Hub, StoreWriteKind.Draft, "wire signed mail");
        string subject = _fixture.TaggedSubject("wire-seed-html");
        DraftOutcome draft = Service.NewDraft(
            Hub, Hub, cc: null, subject, body: null, display: false, signature: signature.Name, bodyHtml: "<p>" + DraftsOnTheWire.QuotedWords + " " + Marker + "</p><p>Tweede regel.</p>");
        made.Add(draft.EntryId);
        DateTime sentUtc = DateTime.UtcNow;
        SinkMail? mail = wire.Send(Service, draft.EntryId);
        if (mail == null || !MailOnTheWire.Parse(mail.Raw).TextHolds(ComposeDocument.SignatureBookmark))
        {
            wrong.Add("the mail to answer left without Outlook's mark over its signature, so nothing here shows what an answer does with it");
        }

        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
    }

    /// <summary>A mail to reply to and to forward, sent to the hub and received.</summary>
    private string Received(string label, bool plainText)
    {
        string subject = _fixture.TaggedSubject(label);
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, DraftsOnTheWire.QuotedWords + " " + Marker + "\r\nTweede regel.", attachmentPath: null, plainText);
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
    }
}
