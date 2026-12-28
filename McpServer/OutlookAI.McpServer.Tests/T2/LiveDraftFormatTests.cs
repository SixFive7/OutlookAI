using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The format of a draft in Outlook's own compose window when the pane's AI edits it (question 262): the AI reads bold,
/// italics, links and lists, what its answer says of them becomes Outlook's own, what it repeats keeps the colours it never
/// saw, a line that goes or comes leaves its neighbours their paragraph, and one undo takes all of it back. Each reading
/// goes to the output as well.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftFormatTests
{
    private const string Drafted =
        "<p>Dear <b>all</b>,</p><p><span style=\"color:#C00000\">Red</span> <span style=\"color:#00B050\">green</span> words stay</p>"
        + "<ul><li>First</li><li>Second</li></ul><ol><li>One</li><li>Two</li></ol>"
        + "<p>See <a href=\"https://example.com/a?b=1&amp;c=2\">our page</a>.</p>"
        + "<p>Open <a href=\"file:///C:/x/plan.docx\">the plan here</a> first</p><p style=\"text-align:center\">Last line</p>";

    private const string AsRead =
        "Dear **all**,\nRed green words stay\n- First\n- Second\n1. One\n2. Two\nSee [our page](https://example.com/a?b=1&c=2).\n"
        + "Open the plan here first\nLast line";

    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly List<string> _wrong = new();

    public LiveDraftFormatTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    public void AnAnswersFormat_BecomesOutlooksOwn_AndWhatItRepeatsKeepsWhatItHad()
    {
        using TestSignature signature = TestSignature.Create(Marker);
        DraftOutcome draft = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-format"),
            body: null, display: true, signature: signature.Name, bodyHtml: Drafted);
        try
        {
            In(draft, document =>
            {
                Reads(document, AsRead, "the draft");
                string before = OpenDraftDocument.Whole(document);
                string look = Look(document);

                Answers(document, AsRead);
                Check(OpenDraftDocument.Whole(document) == before && Look(document) == look, "an answer that repeats the draft changes nothing");

                Answers(document, AsRead
                    .Replace("words stay", "words *really* stay", StringComparison.Ordinal)
                    .Replace("- Second", "- Second one\n    - Deeper\n- **Third**", StringComparison.Ordinal)
                    .Replace("2. Two", "2. Two\n3. Three", StringComparison.Ordinal)
                    .Replace("c=2).", "c=2) and [the other](https://example.com/b).", StringComparison.Ordinal)
                    .Replace("here first", "here now", StringComparison.Ordinal)
                    + "\nTo do:\n1. Eins\n2. Zwei\n\nBye");
                string after = Look(document);
                foreach (string line in look.Split('\n').Where(l => l.StartsWith("red ", StringComparison.Ordinal) || l.StartsWith("green ", StringComparison.Ordinal)))
                {
                    Check(after.Contains(line, StringComparison.Ordinal), "a color the AI is not shown stays: " + line);
                }

                Check(after.Contains("list \"3.\"", StringComparison.Ordinal), "an item added to a numbered list counts on");
                Check(LinkAt(document, "plan") == LinkAt(document, "here") && LinkAt(document, "plan").Contains("plan.docx", StringComparison.Ordinal), "a link to a file stays: " + LinkAt(document, "plan"));
                Check((bool)((dynamic)document).Undo(1), "something to undo");
                Check(OpenDraftDocument.Whole(document) == before && Look(document) == look, "one undo takes the text and its format back");

                Answers(document, AsRead.Replace("\nLast line", string.Empty, StringComparison.Ordinal));
                Check(OpenDraftDocument.Whole(document) != before && LookOf(document, "plan") is var plan && look.Contains(plan, StringComparison.Ordinal), "the line above one that goes keeps its paragraph");
                Check((bool)((dynamic)document).Undo(1), "something to undo");

                Answers(document, "Dear all,\nFirst, second, one and two are done.\n- See our page\n- Open the plan here first\n- Last line");
                Check((bool)((dynamic)document).Undo(1), "something to undo");
                Check(OpenDraftDocument.Whole(document) == before && Look(document) == look, "one undo takes the lists' end back");
                Answers(document, AsRead.Replace("- Second", "- Second\n- **Third**", StringComparison.Ordinal));
            });
            string html = string.Empty;
            In(draft, document => { }, saveAndClose: true);
            html = LiveDraftChecks.RequireHtmlBodyThroughTheProduct(Service, draft.EntryId);
            Say("HTML " + OpenDraftDocument.Escaped(html[Math.Max(0, html.IndexOf("<body", StringComparison.OrdinalIgnoreCase))..]));
            Check(html.Contains("https://example.com/a?b=1&amp;c=2", StringComparison.Ordinal), "the link is in the saved mail");
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        Assert.True(_wrong.Count == 0, "not as it should be:\n" + string.Join("\n", _wrong));
    }

    private void In(DraftOutcome draft, Action<object> work, bool saveAndClose = false) =>
        Assert.True(LiveOutlookTestMailer.WorkInOpenDraft(Hub, draft.EntryId, Marker, work, saveAndClose), "no open window shows the draft");

    /// <summary>Puts an answer in as the pane does, and reads it back as the AI would at the next request.</summary>
    private void Answers(object document, string answer)
    {
        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, answer, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true);
        Check(inserted, "the write goes through: " + (error ?? "no error"));
        Reads(document, answer, "the answer");
    }

    private void Reads(object document, string expected, string what)
    {
        string read = ComposeDocument.ReadDraftText(document);
        Say(what + " reads: " + OpenDraftDocument.Escaped(read));
        Say(Look(document));
        Check(read == expected, what + " reads as\n" + expected + "\nnot as\n" + read);
    }

    /// <summary>What the AI is not shown, a word or paragraph a line: colours, fonts, spacing and indents.</summary>
    private static string Look(object document)
    {
        List<string> lines = new();
        foreach (string word in new[] { "Red", "green", "really", "Third", "Deeper", "Three", "Eins", "our page", "the other", "plan", "Last line", "Bye" })
        {
            lines.Add(LookOf(document, word));
        }

        return string.Join("\n", lines);
    }

    private static string LookOf(object document, string word)
    {
        string found = OpenDraftDocument.Try(() =>
        {
            object? range = null;
            object? font = null;
            object? format = null;
            object? list = null;
            try
            {
                (int start, int end) = OpenDraftDocument.Find(document, word);
                range = ((dynamic)document).Range(start, end);
                font = ((dynamic)range!).Font;
                format = ((dynamic)range).ParagraphFormat;
                list = ((dynamic)range).ListFormat;
                return string.Create(CultureInfo.InvariantCulture,
                    $"color {(int)((dynamic)font!).Color:X} {(string)((dynamic)font).Name} {(float)((dynamic)font).Size} underlined {(int)((dynamic)font).Underline} "
                    + $"align {(int)((dynamic)format!).Alignment} before {(float)((dynamic)format).SpaceBefore} after {(float)((dynamic)format).SpaceAfter} left {(float)((dynamic)format).LeftIndent} "
                    + $"first {(float)((dynamic)format).FirstLineIndent} list \"{(string)((dynamic)list!).ListString}\"");
            }
            catch (InvalidOperationException)
            {
                return "not there";
            }
            finally
            {
                ComObjects.Release(list);
                ComObjects.Release(format);
                ComObjects.Release(font);
                ComObjects.Release(range);
            }
        });
        return word.ToLowerInvariant() + " " + found;
    }

    /// <summary>The address behind a word, or what Word says instead.</summary>
    private static string LinkAt(object document, string word) => OpenDraftDocument.Try(() =>
    {
        object? range = null;
        object? links = null;
        object? link = null;
        try
        {
            (int start, int end) = OpenDraftDocument.Find(document, word);
            range = ((dynamic)document).Range(start, end);
            links = ((dynamic)range!).Hyperlinks;
            link = ((dynamic)links!)[1];
            return (string)((dynamic)link!).Address;
        }
        finally
        {
            ComObjects.Release(link);
            ComObjects.Release(links);
            ComObjects.Release(range);
        }
    });

    private void Check(bool right, string what)
    {
        if (!right)
        {
            _wrong.Add(what);
            Say("WRONG: " + what);
        }
    }

    private void Say(string line) => _output.WriteLine("FORMAT " + line);
}
