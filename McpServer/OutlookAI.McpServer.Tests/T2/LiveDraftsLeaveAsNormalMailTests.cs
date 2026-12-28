using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A draft the product made leaves Outlook as a mail every mail program can read. The regular tests read a draft in
/// Outlook, and a mail that left as plain text with a winmail.dat looks whole there, on both ends: that is how OutlookAI
/// came to send such mails without one test failing (2026-11-18 to 2026-12-28, in no release). So here each of the
/// four kinds is made and sent by the product, to the hub itself, and read raw from the guest's own mail server.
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
            string html = Received("wire-seed-html", plainText: false);
            string plain = Received("wire-seed-plain", plainText: true);
            foreach (string kind in DraftsOnTheWire.Kinds)
            {
                string token = "WIRE" + kind + Marker;
                DraftOutcome draft = wire.Make(Service, kind, kind == DraftsOnTheWire.PlainReply ? plain : html, token, _fixture.TaggedSubject("wire-" + kind));
                made.Add(draft.EntryId);
                Assert.Equal("wordEditor", draft.BodyPlacement);
                Look(wire, draft, kind, kind, token, wrong);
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

    private void Look(DraftsOnTheWire wire, DraftOutcomeBase draft, string kind, string what, string token, List<string> wrong, bool signed = true)
    {
        DateTime sentUtc = DateTime.UtcNow;
        SinkMail? mail = wire.Send(Service, draft.EntryId);

        // In the Inbox before the next one: what has not arrived yet, no clean-up finds.
        _ = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, draft.Subject!, sentUtc);
        if (mail == null)
        {
            wrong.Add(what + ": no mail came to the sink (" + wire.SinkFacts + ")");
            return;
        }

        WireMail left = WireMail.Parse(mail.Raw);
        _output.WriteLine("wire " + what + ": " + left.Root.Describe());
        if (DraftsOnTheWire.KnownFault(left, kind) is string known)
        {
            _output.WriteLine("wire " + what + ": " + known);
        }

        if (DraftsOnTheWire.WhatIsWrong(left, kind, token, signed) is string problem)
        {
            wrong.Add(what + ": " + problem);
        }
    }

    /// <summary>A mail to reply to and to forward, sent to the hub and received.</summary>
    private string Received(string label, bool plainText)
    {
        string subject = _fixture.TaggedSubject(label);
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, DraftsOnTheWire.QuotedWords + " " + Marker + "\r\nTweede regel.", attachmentPath: null, plainText);
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
    }
}
