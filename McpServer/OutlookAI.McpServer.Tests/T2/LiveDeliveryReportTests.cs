using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The text of a report that a mail was not delivered. Outlook makes an item of its own kind of one (<c>REPORT.*</c>), and that
/// item's <c>Body</c> is known to give other text than it holds.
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
            WireMail plain = new("plain", _fixture.TaggedSubject("report plain")) { Text = Words, Undelivered = true };
            WireMail html = new("html", _fixture.TaggedSubject("report html")) { Html = "<html><body><p>" + Words + "</p></body></html>", Undelivered = true };
            Assert.NotNull(_fixture.Settings.MailSink);
            DateTime handed = DateTime.UtcNow;
            SinkInjector.Submit(_fixture.Settings.MailSink!, Hub, Marker, new[] { plain, html });
            LiveOutlookTestMailer.RequestDelivery();
            foreach (WireMail report in new[] { plain, html })
            {
                Look(report.Label, LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, report.Subject, handed).EntryId);
            }

            // One that is a report by its class alone, whose text is stored as that of any mail.
            string made = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, _fixture.TaggedSubject("report made"), Words, Array.Empty<string>());
            _output.WriteLine("made: its class was " + OutlookAsks.SpoilProperty(Hub, made, Marker, "0x001A001F", "REPORT.IPM.Note.NDR"));
            Look("made", made);

            ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
                handed.AddMinutes(-2), perFolderCap: 100, includeBodies: true, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
            foreach (ComMailBrief item in sweep.Items.Where(i => i.Subject == plain.Subject || i.Subject == html.Subject))
            {
                Judge("new mail, " + item.MessageClass, item.Body);
            }
        }
        finally
        {
            LiveDraftCleanup.DeleteUntilStableZero(Hub, Marker, _output);
        }

        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(Hub, Marker, _output);
        Assert.True(garbled.Count == 0, "not the text of the report: " + string.Join("; ", garbled));

        void Look(string label, string entryId)
        {
            // Class, PR_BODY as Unicode and as bytes in a code page, PR_REPORT_TEXT, the code page, and what else can hold the text.
            foreach (string tag in new[] { "0x001A001F", "0x1000001F", "0x1000001E", "0x1001001F", "0x3FDE0003", "0x1013001F", "0x10130102", "0x10090102" })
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
