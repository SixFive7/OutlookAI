// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The format of a draft in Outlook's own compose window when the pane's AI edits it (question 262): the AI reads bold,
/// italics, links and lists, what its answer says of them becomes Outlook's own, what it repeats keeps the colours it never
/// saw, a line that goes or comes leaves its neighbours their paragraph, and one undo takes all of it back. The three
/// tests below it hold what the unit tests' stand-in only supposes of Word: the empty line above a table and what stands
/// behind Shift+Enter, the document's last paragraph mark, and a reply without a signature. Each reading goes to the
/// output as well.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftFormatTests
{
    private const string Drafted =
        "<p>Dear <b>all</b>,</p><p><span style=\"color:#C00000\">Red</span> <span style=\"color:#00B050\">green</span> words stay</p>"
        + "<ul><li>First</li><li>Second</li></ul><ol><li>One</li><li>Two</li></ol>"
        + "<p>See <a href=\"https://example.com/a?b=1&amp;c=2\">our page</a>.</p>"
        + "<p>Open the plan here first</p><p style=\"text-align:center\">Last line</p>";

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
    [Trait("Requires", "LocalSignatures")]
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
                // By hand, because body_html takes a link to a file out. The AI is not shown one either.
                (int start, int end) = OpenDraftDocument.Find(document, "the plan here");
                Say("a link to a file: " + On(document, start, end, range => _ = range.Hyperlinks.Add(range, "file:///C:/x/plan.docx")));
                Reads(document, AsRead, "the draft");
                string before = OpenDraftDocument.Whole(document);
                string look = Look(document);

                Answers(document, AsRead);
                Check(OpenDraftDocument.Whole(document) == before && Look(document) == look, "an answer that repeats the draft changes nothing");

                Answers(document, AsRead
                    .Replace("words stay", "words *really* stay", StringComparison.Ordinal)
                    .Replace("- Second", "- Second one\n    - Deeper\n- **Third**", StringComparison.Ordinal)
                    .Replace("2. Two", "2. Two\n3. Three", StringComparison.Ordinal)
                    .Replace("c=2).", "c=2) and [the other](https://example.com/b#part).", StringComparison.Ordinal)
                    .Replace("here first", "here now", StringComparison.Ordinal)
                    + "\nTo do:\n1. Eins\n2. Zwei\n\nBye");
                string after = Look(document);
                foreach (string line in look.Split('\n').Where(l => l.StartsWith("red ", StringComparison.Ordinal) || l.StartsWith("green ", StringComparison.Ordinal)))
                {
                    Check(after.Contains(line, StringComparison.Ordinal), "a color the AI is not shown stays: " + line);
                }

                Check(after.Contains("list \"3.\"", StringComparison.Ordinal), "an item added to a numbered list counts on");
                Answers(document, ComposeDocument.ReadDraftText(document));
                Check(LinkAt(document, "plan") == LinkAt(document, "here") && LinkAt(document, "plan").Contains("plan.docx", StringComparison.Ordinal), "a link to a file stays: " + LinkAt(document, "plan"));
                Check((bool)((dynamic)document).Undo(1), "something to undo");
                Check(OpenDraftDocument.Whole(document) == before && Look(document) == look,
                    "one undo takes the text and its format back, and the answer that repeated the draft made no step of its own");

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

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void AnEmptyLineAboveATable_AndWhatStandsBehindShiftEnter_StayAsTheyWere()
    {
        const string Html = "<p>Dear all,</p><table border=\"1\"><tr><td>a</td><td>b</td></tr></table><p>Mail anna@example.com on Monday</p>"
            + "<ul><li>one<br>two</li></ul><p>three</p><p style=\"text-align:center\">Beta</p><p>Gamma</p>";
        const string Read = "Dear all,\n[[table:1 holding: a | b]]\nMail anna@example.com on Monday\n- one\ntwo\nthree\nBeta\nGamma";
        using TestSignature signature = TestSignature.Create(Marker);
        Edits(
            () => Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-lines"),
                body: null, display: true, signature: signature.Name, bodyHtml: Html),
            document =>
            {
                Reads(document, Read, "the draft");
                string spaced = Read.Replace("all,\n", "all,\n\n", StringComparison.Ordinal).Replace("Beta\n", "Beta\n\n", StringComparison.Ordinal)
                    .Replace("Monday", "Friday", StringComparison.Ordinal);
                Answers(document, spaced);
                Check(!LinkAt(document, "anna@example.com").Contains("mailto", StringComparison.OrdinalIgnoreCase), "an address nobody made a link of stays text");

                Answers(document, spaced.Replace("Dear", "Hello", StringComparison.Ordinal).Replace("Beta\n\n", "\nBeta\n", StringComparison.Ordinal));
                Check(LookOf(document, "Beta").Contains("align 1 ", StringComparison.Ordinal), "a line an empty one moved past keeps its paragraph: " + LookOf(document, "Beta"));
                string before = OpenDraftDocument.Whole(document);

                string now = ComposeDocument.ReadDraftText(document);
                foreach (string answer in new[]
                {
                    // The item stays one when its second line goes with the paragraph below it, or becomes an item; and a
                    // line that is a paragraph of its own now is no item.
                    now.Replace("\ntwo\nthree", string.Empty, StringComparison.Ordinal),
                    now.Replace("\ntwo\n", "\n- two\n", StringComparison.Ordinal),
                    now.Replace("- one\ntwo\n", "two\n", StringComparison.Ordinal),
                })
                {
                    Answers(document, answer);
                    Check((bool)((dynamic)document).Undo(1), "something to undo");
                    Check(OpenDraftDocument.Whole(document) == before, "one undo takes it back");
                }
            });
    }

    /// <summary>
    /// Two tables with nothing between them in a mail's HTML: Word keeps them apart with a paragraph that is hidden, and what
    /// the pane or the mail server puts there is to be seen.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void TextBetweenTwoTablesThatTouched_IsThereToSee()
    {
        foreach (DraftTextLayout layout in new[] { DraftTextLayout.Paragraphs, DraftTextLayout.LineBreaks })
        {
            Edits(
                () => Service.NewDraft(
                    LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-tables"),
                    body: null, display: true, signature: "none",
                    bodyHtml: "<p>Above</p><table border=\"1\"><tr><td>a</td></tr></table><table border=\"1\"><tr><td>b</td></tr></table><p>Below</p>"),
                document =>
                {
                    const string Between = "Above\n[[table:1 holding: a]]\nBetween\n[[table:2 holding: b]]\nBelow";
                    Say("before: " + OpenDraftDocument.Whole(document) + " read as " + OpenDraftDocument.Escaped(ComposeDocument.ReadDraftText(document)));
                    (bool inserted, string? error) = ComposeDocument.WriteDraftText(document, Between, layout, replaceToEndWhenNoBoundary: true);
                    Check(inserted, "the write goes through: " + (error ?? "no error"));
                    Say("after:  " + OpenDraftDocument.Whole(document));
                    Check(ComposeDocument.ReadWholeText(document).Contains("Between\r", StringComparison.Ordinal), "what is written between the tables is in the text a person sees");
                    Reads(document, Between, "written as " + layout);
                });
        }
    }

    /// <summary>
    /// Nothing stands behind the draft's last line here but the document's last paragraph mark, which Word does not let go:
    /// the line that comes to end there keeps its own look, and the last line can be taken out.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void WithoutASignature_TheLastLineCanGo_AndTheOneAboveItKeepsItsLook()
    {
        Edits(
            () => Service.NewDraft(
                LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-no-signature"),
                body: null, display: true, signature: "none", bodyHtml: "<p>Dear all,</p><p>Text</p><p>CONFIDENTIAL</p>"),
            document =>
            {
                (_, int end) = OpenDraftDocument.Find(document, "CONFIDENTIAL");
                int last = ComposeDocument.GetDocumentEnd(document) - 1;
                Say($"[{end},{last}) stands below the last line, and goes: " + Delete(document, end, last));
                Say("the last line centred: " + On(document, end, end, range =>
                {
                    object? format = null;
                    try
                    {
                        format = range.ParagraphFormat;
                        ((dynamic)format!).Alignment = 1;
                    }
                    finally
                    {
                        ComObjects.Release(format);
                    }
                }));
                Reads(document, "Dear all,\nText\nCONFIDENTIAL", "the draft");
                string before = OpenDraftDocument.Whole(document);

                Answers(document, "Dear all,\nText");
                Check(LookOf(document, "Text").Contains("align 0 ", StringComparison.Ordinal), "the last line now has its own look: " + LookOf(document, "Text"));
                Check((bool)((dynamic)document).Undo(1), "something to undo");
                Check(OpenDraftDocument.Whole(document) == before, "one undo takes it back");
                Check(LookOf(document, "CONFIDENTIAL").Contains("align 1 ", StringComparison.Ordinal), "with its look: " + LookOf(document, "CONFIDENTIAL"));

                OpenDraftDocument.Select(document, 0, ComposeDocument.GetDocumentEnd(document));
                using DraftSelection? selection = DraftSelection.Take(document, out string? refusal);
                Check(selection != null, "everything selected is taken: " + refusal);
                if (selection != null)
                {
                    (bool written, string? error) = selection.Replace(document, "Dear all,", DraftWriteOptions.KeepEverything, out _);
                    Check(written, "everything selected becomes one line: " + error);
                    Reads(document, "Dear all,", "the answer to the selection");
                }
            });
    }

    /// <summary>A person typed right above the quoted mail, with no empty line left: no edit puts one there.</summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void AReplyWithoutASignature_GetsNoEmptyParagraphAboveTheQuotedMail()
    {
        string subject = _fixture.TaggedSubject("draft-reply-seed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, "The mail to reply to. " + Marker, attachmentPath: null);
        string seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
        Edits(
            () => Service.ReplyDraft(seed, "Agreed.", replyAll: false, display: true, signature: "none"),
            document =>
            {
                Say(OpenDraftDocument.Whole(document));
                (_, int end) = OpenDraftDocument.Find(document, "Agreed.");
                string below = ComposeDocument.RangeText(document, end, end + 12);
                int blank = below.Length - below.TrimStart('\r', '\u00A0').Length;
                Say("below the text stands \"" + OpenDraftDocument.Escaped(below) + "\"; the empty paragraphs go: " + Delete(document, end, end + blank - 1));
                string before = OpenDraftDocument.Whole(document);
                Check(ComposeDocument.RangeText(document, end, end + 2) is ['\r', > ' '], "the quoted mail starts right below the text");

                Answers(document, "Agreed.");
                Check(OpenDraftDocument.Whole(document) == before, "an answer that repeats the draft changes nothing");
                foreach (string answer in new[] { "Agreed!", "Agreed!\nUntil Monday", "- Agreed\n- Until Monday" })
                {
                    Answers(document, answer);
                    (_, int now) = OpenDraftDocument.Find(document, answer.Split('\n', '-')[^1].Trim());
                    Check(ComposeDocument.RangeText(document, now, now + 2) is ['\r', > ' '], "nothing comes between the text and the quoted mail");
                }

                Say(OpenDraftDocument.Whole(document));
                RunsIntoTheQuotedMail(document);
            });
    }

    /// <summary>
    /// Then the line between the text and the quoted mail taken out, and a table put right above that mail: the answer goes
    /// in the text's place, and the separator line stays the quoted mail's.
    /// </summary>
    private void RunsIntoTheQuotedMail(object document)
    {
        Answers(document, "Agreed!\nUntil Monday");
        string thread = ComposeDocument.ReadThreadText(document);
        (_, int end) = OpenDraftDocument.Find(document, "Until Monday");
        Say("the mark behind the text goes: " + Delete(document, end, end + 1));
        Say(OpenDraftDocument.Whole(document) + ", " + TopLines(document));
        Reads(document, "Agreed!\nUntil Monday", "the draft that runs into the quoted mail");
        Answers(document, "Agreed!\nUntil Friday");
        Say(OpenDraftDocument.Whole(document) + ", " + TopLines(document));
        Check(ComposeDocument.ReadThreadText(document) == thread, "the quoted mail is as it was");
        Check(TopLines(document) == "a line above paragraph 3", "the separator line is the quoted mail's, and there is one");

        (int start, int last) = OpenDraftDocument.Find(document, "Until Friday");
        Say("a table in the place of the last line: " + On(document, start, last, range => _ = range.Tables.Add(range, 1, 2)));
        int below = ComposeDocument.FindDraftEnd(document);
        Say("the empty line below it goes: " + Delete(document, below - 1, below));
        Say(OpenDraftDocument.Whole(document) + ", " + TopLines(document));
        (bool inserted, string? error) = ComposeDocument.WriteDraftText(
            document, "See this:\n[[table:1]]\nUntil then", DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true);
        Say(OpenDraftDocument.Whole(document) + ", " + TopLines(document));
        string read = ComposeDocument.ReadDraftText(document);
        Say("reads: " + OpenDraftDocument.Escaped(read));
        Check(inserted, "a draft whose table touches the quoted mail is written into: " + (error ?? "no error"));
        Check(read.StartsWith("See this:\n[[table:1", StringComparison.Ordinal) && read.EndsWith("\nUntil then", StringComparison.Ordinal), "text above and below the table");
        Check(ComposeDocument.ReadThreadText(document) == thread, "the quoted mail is as it was below the table too");
    }

    /// <summary>Which of the first paragraphs have a line above them, as the quoted mail's first has.</summary>
    private static string TopLines(object document)
    {
        List<int> with = new();
        for (int i = 1; i <= 8; i++)
        {
            object? paragraph = null;
            object? borders = null;
            object? top = null;
            try
            {
                paragraph = ((dynamic)document).Paragraphs.Item(i);
                borders = ((dynamic)paragraph!).Borders;
                top = ((dynamic)borders!)[-1]; // wdBorderTop
                if ((int)((dynamic)top!).LineStyle != 0)
                {
                    with.Add(i);
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                break;
            }
            finally
            {
                ComObjects.Release(top);
                ComObjects.Release(borders);
                ComObjects.Release(paragraph);
            }
        }

        return with.Count == 0 ? "no line above any of the first paragraphs" : "a line above paragraph " + string.Join(" and ", with);
    }

    /// <summary>Makes a draft, has <paramref name="work"/> done in its open window, and takes it away again.</summary>
    private void Edits(Func<DraftOutcome> make, Action<object> work)
    {
        DraftOutcome? draft = null;
        try
        {
            draft = make();
            In(draft, work);
        }
        finally
        {
            if (draft != null)
            {
                LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
        Assert.True(_wrong.Count == 0, "not as it should be:\n" + string.Join("\n", _wrong));
    }

    /// <summary>Takes out what stands there. Word deletes the next character when there is nothing.</summary>
    private static string Delete(object document, int start, int end) =>
        end > start ? On(document, start, end, range => _ = range.Delete()) : "nothing there";

    /// <summary>Does something to <c>[start, end)</c> as a person would, and says whether Word took it.</summary>
    private static string On(object document, int start, int end, Action<dynamic> act) => OpenDraftDocument.Try(() =>
    {
        object? range = null;
        try
        {
            range = ((dynamic)document).Range(start, end);
            act(range!);
            return "done";
        }
        finally
        {
            ComObjects.Release(range);
        }
    });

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

        // An empty line of a draft that came as HTML holds a hard space, and a new one gets what the draft's own have.
        static string Shown(string text) => string.Join("\n", text.Split('\n').Select(l => l == "\u00A0" ? string.Empty : l)).TrimEnd('\n');
        Check(Shown(read) == Shown(expected), what + " reads as\n" + expected + "\nnot as\n" + read);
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
