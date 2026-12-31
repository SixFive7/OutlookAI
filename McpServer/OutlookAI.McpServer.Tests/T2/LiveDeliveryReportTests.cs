// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The text of a report that a mail was not delivered. One from an Exchange server is an item of its own kind (<c>REPORT.*</c>),
/// whose <c>Body</c> is said to give other text than it holds. One that comes in over POP3 is an ordinary mail, measured on both
/// kinds of guest on 2026-12-29, so each is read twice here: as it came, and with the class of a report. The two that come in
/// are handed to the mail server of the test guests. On the Exchange VM, which has none, only the report made there is read:
/// a real one would take a mail to an address that is not the test account's.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDeliveryReportTests
{
    private const string Words = "The address nobody@example.com is not known here. Caf\u00E9.";

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDeliveryReportTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void TheTextOfADeliveryReport_IsWhatTheReportSays()
    {
        List<string> garbled = new();
        try
        {
            if (_fixture.Settings.MailSink is MailSinkSettings sink)
            {
                LookAtTwoThatComeIn(sink);
            }
            else
            {
                _output.WriteLine("PROVED NOTHING of a report that comes in: this machine has no mail server of the tests' own to hand one to.");
            }

            // One that is a report by its class alone, whose text is stored as that of any mail.
            string made = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, _fixture.TaggedSubject("report made"), Words, Array.Empty<string>());
            _output.WriteLine("made: its class was " + OutlookAsks.SpoilProperty(Hub, made, Marker, "0x001A001F", "REPORT.IPM.Note.NDR"));
            Look("made", made);
        }
        finally
        {
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
        Assert.True(garbled.Count == 0, "not the text of the report: " + string.Join("; ", garbled));

        void LookAtTwoThatComeIn(MailSinkSettings sink)
        {
            WireMail plain = new("plain", _fixture.TaggedSubject("report plain")) { Text = Words, Undelivered = true };
            WireMail html = new("html", _fixture.TaggedSubject("report html")) { Html = "<html><body><p>" + Words + "</p></body></html>", Undelivered = true };
            DateTime handed = DateTime.UtcNow;
            SinkInjector.Submit(sink, Hub, Marker, new[] { plain, html });
            LiveOutlookTestMailer.RequestDelivery();
            foreach (WireMail report in new[] { plain, html })
            {
                string came = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, report.Subject, handed).EntryId;
                Look(report.Label, came);
                _output.WriteLine(report.Label + ": its class was " + OutlookAsks.SpoilProperty(Hub, came, Marker, "0x001A001F", "REPORT.IPM.Note.NDR"));
                Look(report.Label + " as a report", came);
            }

            ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
                handed.AddMinutes(-2), perFolderCap: 100, includeBodies: true, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
            foreach (ComMailBrief item in sweep.Items.Where(i => i.Subject == plain.Subject || i.Subject == html.Subject))
            {
                Judge("new mail, " + item.MessageClass, item.Body);
            }
        }

        void Look(string label, string entryId)
        {
            // Its class, the form its text is stored in, the code page, and the text itself, which Outlook gives to nobody by its tag.
            foreach (string tag in new[] { "0x001A001F", "0x10160003", "0x3FDE0003", "0x1000001F" })
            {
                _output.WriteLine($"{label}: {tag} {Short(OutlookAsks.Property(Hub, entryId, tag))}");
            }

            ReadOutcome read = _fixture.Service.Read(entryId, includeHtml: true);
            _output.WriteLine($"{label}: read gives {read.BodyOrigin}, {read.BodyTotalChars} characters, html {read.BodyHtmlTotalChars?.ToString() ?? "none"}, '{read.Advice}'");
            Judge(label, read.Body);
        }

        void Judge(string label, string? text)
        {
            _output.WriteLine($"{label}: {Short(text ?? "none")}");
            if (text == null || !text.Contains(Words, StringComparison.Ordinal))
            {
                garbled.Add(label);
            }
        }
    }

    private static string Short(string text) => "'" + (text.Length > 200 ? text[..200] + "..." : text).ReplaceLineEndings(" | ") + "'";
}
