// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A reply or forward to a plain-text mail, and to a rich-text one, keeps the quoted mail, and so does every update of
/// it. Outlook marks neither a signature nor a quoted mail in plain text, so OutlookAI finds both by what they say
/// (<see cref="UnmarkedSignature"/>, <c>UnmarkedQuote</c>; T1 holds how). Without that, the draft looks like one long
/// text of the agent's own, and a new text takes the place of everything: the quoted mail is lost, and on an update the
/// signature too. In rich text Outlook keeps its marks, and nothing may be lost there either.
/// <para>
/// Between the product's calls the draft is read through the product's own read tool, and in Outlook only after the
/// last, so that no test window stands beside the product's.
/// </para>
/// </summary>
[Collection(LiveCollections.Drafts)]
[Trait("Category", "Live")]
public sealed class LivePlainTextDraftTests
{
    private const int PlainText = 1;
    private const int RichText = 3;

    private readonly LiveDraftsFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LivePlainTextDraftTests(LiveDraftsFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private string QuoteToken => "QUOTE" + Marker;

    /// <summary>
    /// The mail that arrived for plain text; the copy in Sent Items for rich text, which Outlook turns into HTML on its way to
    /// another mail server.
    /// </summary>
    [Theory]
    [InlineData(PlainText, "inbox")]
    [InlineData(RichText, "sent")]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "LocalSignatures")]
    public void ADerivedDraft_KeepsTheQuotedMail_WhateverIsWrittenInIt(int format, string folder)
    {
        // One signature with a picture, as a person's often is, and one without: plain text keeps nothing of the
        // picture, and rich text may have words of Outlook's in its place.
        using TestSignature signature = TestSignature.Create(Marker);
        using TestSignature other = TestSignature.Create(Marker, "B", withPicture: false);
        string subject = _fixture.TaggedSubject("format" + format.ToString(CultureInfo.InvariantCulture));
        List<string> drafts = new();
        string scratch = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-plain");
        string file = Path.Combine(scratch, "plan 2.txt");
        try
        {
            Directory.CreateDirectory(scratch);
            File.WriteAllText(file, "A plan.");

            // The rich-text one ends in the smiley Outlook makes of ":)", a character of the font Wingdings.
            DateTime sent = LiveOutlookTestMailer.SendSelfMailWithAttachments(
                Hub, subject,
                format == RichText
                    ? "<html><body><p>The mail that is answered.</p><p>" + QuoteToken + "</p><p>Its last line. <span style='font-family:Wingdings'>J</span></p></body></html>"
                    : "The mail that is answered.\r\n\r\n" + QuoteToken + "\r\nIts last line.",
                attachmentPaths: null, bodyFormat: format, html: format == RichText);
            _ = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sent);
            string source = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sent, folder).EntryId;
            Assert.Equal(format, LiveOutlookTestMailer.ReadFormFacts(Hub, source, Marker).BodyFormat);

            foreach (string kind in new[] { "reply", "replyall", "forward" })
            {
                string draft = Make(kind, source, "First " + Token(kind, 1), signature.Name).EntryId;
                drafts.Add(draft);
                AssertHolds(kind + ", made with a signature", draft, Token(kind, 1), signature.BodyMarker);

                _ = Service.UpdateDraft(draft, body: "Second " + Token(kind, 2) + "\nand a line more.", display: false);
                AssertHolds(kind + ", its text replaced", draft, Token(kind, 2), signature.BodyMarker, Token(kind, 1));

                _ = Service.UpdateDraft(draft, body: "Third " + Token(kind, 3), signature: other.Name, display: false);
                AssertHolds(kind + ", its text and signature replaced", draft, Token(kind, 3), other.BodyMarker, Token(kind, 2), signature.BodyMarker);

                // Outlook writes a link's address and a list's marks into such a text, and a tab behind a table's cell: nothing
                // of that is a fault.
                _ = Service.UpdateDraft(
                    draft,
                    bodyHtml: "<p>Fourth " + Token(kind, 6) + ", see <a href=\"https://www.example.com/a_b\">the page</a>.</p>"
                        + "<table><tr><td>Naam</td><td>Aantal</td></tr><tr><td>Peer</td><td>3</td></tr></table><ol><li>Een</li><li>Twee</li></ol><ul><li>Drie</li></ul>",
                    display: false);
                AssertHolds(kind + ", its text replaced by HTML with a link, a table and lists", draft, Token(kind, 6), other.BodyMarker, Token(kind, 3));
                Show(draft);

                _ = Service.UpdateDraft(draft, signature: "none", display: false);
                AssertHolds(kind + ", its signature taken out", draft, Token(kind, 6), signature: null, other.BodyMarker);

                string bare = Make(kind, source, "Bare " + Token(kind, 4), "none").EntryId;
                drafts.Add(bare);
                AssertHolds(kind + ", made without a signature", bare, Token(kind, 4), signature: null);
                _ = Service.UpdateDraft(bare, body: "Bare again " + Token(kind, 5), display: false);
                AssertHolds(kind + ", made without a signature, its text replaced", bare, Token(kind, 5), signature: null, Token(kind, 4));

                // In rich text an attached file has a place in the text, which Outlook writes out.
                string filed = Make(kind, source, "Filed " + Token(kind, 7), signature.Name, file).EntryId;
                drafts.Add(filed);
                AssertHolds(kind + ", made with a file", filed, Token(kind, 7), signature.BodyMarker);
                Show(filed);
                AssertHasTheFile(kind + ", made with a file", filed, file);
                _ = Service.UpdateDraft(filed, body: "Filed again " + Token(kind, 8), display: false);
                AssertHolds(kind + ", made with a file, its text replaced", filed, Token(kind, 8), signature.BodyMarker, Token(kind, 7));
                AssertHasTheFile(kind + ", made with a file, its text replaced", filed, file);
            }

            foreach (string draft in drafts)
            {
                Assert.Equal(format, LiveOutlookTestMailer.ReadFormFacts(Hub, draft, Marker).BodyFormat);
            }
        }
        finally
        {
            foreach (string draft in drafts)
            {
                LiveDraftCleanup.DeleteDraft(Hub, Marker, draft);
            }

            ScratchFiles.TryDeleteTree(scratch);

            int deleted = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            _output.WriteLine("cleanup: " + deleted.ToString(CultureInfo.InvariantCulture) + " tagged item(s) deleted (stable zero)");
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private DraftOutcome Make(string kind, string source, string text, string signature, string? file = null)
    {
        string[]? files = file == null ? null : new[] { file };
        string hub = LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, kind + "_draft");
        return kind == "forward"
            ? Service.ForwardDraft(source, text, to: hub, display: false, signature: signature, attachments: files)
            : Service.ReplyDraft(source, text, replyAll: kind == "replyall", display: false, signature: signature, attachments: files);
    }

    /// <summary>The draft's text as Outlook gives it, on one line of the test's output.</summary>
    private void Show(string draft)
    {
        _output.WriteLine("  it holds: " + Service.Read(draft).Body
            .Replace("\r", string.Empty, StringComparison.Ordinal).Replace("\n", " / ", StringComparison.Ordinal).Replace("\t", "<tab>", StringComparison.Ordinal));
    }

    private void AssertHasTheFile(string what, string draft, string file)
    {
        string[] names = (Service.Read(draft).Attachments ?? Array.Empty<AttachmentView>()).Select(a => a.FileName ?? "?").ToArray();
        Assert.True(names.Contains(Path.GetFileName(file)), what + ": the attached file is gone; there are " + names.Length.ToString(CultureInfo.InvariantCulture) + " attachments");
    }

    private string Token(string kind, int step) => "TXT" + kind + step.ToString(CultureInfo.InvariantCulture) + "X" + Marker;

    /// <summary>The text, the signature when there is one, and the quoted mail, in that order and each once; and nothing of what was replaced.</summary>
    private void AssertHolds(string what, string draft, string text, string? signature, params string[] gone)
    {
        string body = Service.Read(draft).Body;
        List<int> places = new();
        foreach (string? part in new[] { text, signature, QuoteToken, "Its last line." })
        {
            if (part != null)
            {
                int at = body.IndexOf(part, StringComparison.Ordinal);
                places.Add(at);
                Assert.True(at >= 0, what + ": \"" + part.Split(' ')[0] + "\" is not in the draft");
                Assert.True(body.IndexOf(part, at + 1, StringComparison.Ordinal) < 0, what + ": \"" + part.Split(' ')[0] + "\" is in the draft twice");
            }
        }

        _output.WriteLine(what + ": at " + string.Join(", ", places) + " of " + body.Length.ToString(CultureInfo.InvariantCulture) + " characters");
        Assert.Equal(places.OrderBy(p => p), places);
        foreach (string old in gone)
        {
            Assert.DoesNotContain(old, body, StringComparison.Ordinal);
        }
    }
}
