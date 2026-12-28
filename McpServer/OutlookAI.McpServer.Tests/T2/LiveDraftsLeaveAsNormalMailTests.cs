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
    public void EachKindOfDraft_AndOneRevisedByUpdateDraft_LeavesWithItsHtmlItsPictureAndNoWinmailDat()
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
                Look(wire, draft, kind, token, wrong);
            }

            string first = "WIREfirst" + Marker;
            string second = "WIREsecond" + Marker;
            DraftOutcome revised = wire.Make(Service, DraftsOnTheWire.New, source: null, first, _fixture.TaggedSubject("wire-revised"));
            made.Add(revised.EntryId);
            UpdateDraftOutcome update = Service.UpdateDraft(revised.EntryId, bodyHtml: DraftsOnTheWire.Body(DraftsOnTheWire.New, second).Html, display: false);
            made.Add(update.EntryId);
            Look(wire, update, "revised", second, wrong);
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

    private void Look(DraftsOnTheWire wire, DraftOutcomeBase draft, string kind, string token, List<string> wrong)
    {
        DateTime sentUtc = DateTime.UtcNow;
        SinkMail? mail = wire.Send(Service, draft.EntryId);

        // In the Inbox before the next one: what has not arrived yet, no clean-up finds.
        _ = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, draft.Subject!, sentUtc);
        if (mail == null)
        {
            wrong.Add(kind + ": no mail came to the sink (" + wire.SinkFacts + ")");
            return;
        }

        WireMail left = WireMail.Parse(mail.Raw);
        _output.WriteLine("wire " + kind + ": " + left.Root.Describe());
        if (DraftsOnTheWire.WhatIsWrong(left, kind, token) is string problem)
        {
            wrong.Add(kind + ": " + problem);
        }
    }

    /// <summary>A mail to reply to and to forward, sent to the hub and received.</summary>
    private string Received(string label, bool plainText)
    {
        string subject = _fixture.TaggedSubject(label);
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "Origineel bericht " + Marker + "\r\nTweede regel.", attachmentPath: null, plainText);
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
    }
}
