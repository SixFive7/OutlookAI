// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Text;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What is read of a draft's pictures, objects and attachments, under which name, and how often Outlook is asked for what takes
/// long. What Word and Outlook really answer is <c>LiveDraftFilesTests</c>' to say.
/// </summary>
public sealed class DraftFileScanTests
{
    private const string Mail = "Look {P 400x300} here|{C 500x300}|{T a^;b^}|{O 400x200}|{R 600x2}|";
    private const string Signature = "Regards {P 100x40}|";
    private const string Quote = "From: Ann|{P 200x100} and/or {C 300x200}|{P 1x1}|{P 200x100}|";

    private readonly DraftFileScan _scan = new((file, view) => new DrawnPicture(LookOf(file), "image/png", 100, 100, 1));
    private readonly DraftFileReader _reader = new((file, view) => new DrawnPicture(file.ToArray(), "image/png", 100, 100, 1));

    /// <summary>What a drawing by the fake Word looks like: that is the same every time, though its last bytes are not.</summary>
    private static byte[] LookOf(ContentSource drawing) => drawing.ToArray().TakeWhile(b => b != '\n').ToArray();

    private static FakeWordDocument Draft(string text = Mail, string? signature = Signature, string? quote = Quote)
    {
        FakeWordDocument document = FakeWordDocument.Draft(text, signature, quote);
        for (int number = 1; number <= 20; number++)
        {
            document.Files[number] = Encoding.ASCII.GetBytes("file of " + number);
        }

        return document;
    }

    /// <summary>What was read, a line each: its name, what it is, and the content that goes on, or why none does.</summary>
    private string[] Read(FakeWordDocument document, FakeMailWithFiles? mail = null)
    {
        string[] read = _scan.Read(document, mail).Select(source => (Source: source, File: source.Make(_reader)))
            .Select(s => s.Source.Name + (s.Source.InText ? " (" : " [") + s.File.What + (s.Source.InText ? "): " : "]: ")
                + (s.File.OnlyName ?? Encoding.ASCII.GetString(s.Source.Content!.ToArray()))).ToArray();
        _reader.Done();
        return read;
    }

    [Fact]
    public void EverythingThatShows_UnderTheNameTheTextHasForIt()
    {
        FakeWordDocument document = Draft();
        Assert.Equal(
            new[]
            {
                "picture:1 (picture): file of 1",
                "chart:2 (chart): drawing of 2",
                "picture 1 in table:3 (picture): file of 3",
                "picture 2 in table:3 (picture): file of 4",
                "object:4 (object): drawing of 5",
                "quoted picture 1 (picture): file of 8",
                "quoted chart 2 (chart): drawing of 9",
                "quoted picture 3 (picture): file of 11",
            },
            Read(document));
        foreach (string token in new[] { "[[picture:1 400x300]]", "[[chart:2 500x300]]", "[[table:3 ", "[[object:4 400x200]]" })
        {
            Assert.Contains(token, ComposeDocument.ReadDraftText(document), StringComparison.Ordinal);
        }

        Assert.Equal(0, document.Changes);
    }

    /// <summary>The quoted mail as Claude reads it: each picture has its name where Word has a stroke, and a stroke somebody typed stays.</summary>
    [Fact]
    public void TheQuotedMailNamesItsPicturesWhereTheyStand()
    {
        Assert.Equal("From: Ann\r[quoted picture 1] and/or [quoted chart 2]\r/\r[quoted picture 3]", _scan.ReadThread(Draft()));
        Assert.Equal("", _scan.ReadThread(Draft(quote: null)));
        Assert.Equal("Words/alone", _scan.ReadThread(Draft(quote: "Words/alone|")));
    }

    /// <summary>
    /// This runs on Outlook's own thread. A long mail is not read from its start again for each of its pictures: that would be
    /// fifty times its text here.
    /// </summary>
    [Fact]
    public void AQuotedMailWithManyPictures_IsReadTwiceOver_NotOnceForEachPicture()
    {
        FakeWordDocument document = Draft(quote: string.Concat(Enumerable.Range(1, 100).Select(line => "Line " + line + " of a long mail {P 200x100} ends|")));
        long before = document.CharactersRead;

        string text = _scan.ReadThread(document);

        Assert.EndsWith("Line 100 of a long mail [quoted picture 100] ends", text, StringComparison.Ordinal);
        Assert.InRange(document.CharactersRead - before, 1, 3 * text.Length);
    }

    [Fact]
    public void NamesComeInThePlaceOfOneCharacterEach()
    {
        KeyValuePair<int, string> At(int at, string name) => new(at, name);
        Assert.Equal("a[one]b[two]", DraftFileScan.WithNames("a/b/", new[] { At(1, "one"), At(3, "two") }));
        Assert.Equal("[one]b", DraftFileScan.WithNames("/b", new[] { At(0, "one"), At(0, "again") }));
    }

    [Fact]
    public void WhatTakesLongIsAskedOnce_AndAChangedPictureAgain()
    {
        FakeWordDocument document = Draft("{P 400x300}|{P 500x300}|{C 500x300}|", null, null);
        string[] first = Read(document);
        Assert.NotEmpty(document.Slow);

        document.Slow.Clear();
        document.Put(0, "Typed above them. ");
        Assert.Equal(first, Read(document));
        Assert.StartsWith("drawing", Assert.Single(document.Slow), StringComparison.Ordinal);

        document.Slow.Clear();
        document.Edits[2] = 7;
        document.Files[2] = Encoding.ASCII.GetBytes("another file");
        Assert.Equal("picture:2 (picture): another file", Read(document)[1]);
        Assert.Single(document.Slow, asked => asked.StartsWith("xml", StringComparison.Ordinal));
    }

    /// <summary>
    /// A chart keeps its number when its text changes, two workbooks may have the same ones, and Word writes a chart differently
    /// every time: only what they look like says whether one changed.
    /// </summary>
    [Fact]
    public void AChartOrAnObjectThatChanged_IsSeenByItsLook_AndOneThatDidNotIsTheSame()
    {
        FakeWordDocument document = Draft("{O 400x200} and {O 400x200} and {C 500x300}|", null, null);
        IReadOnlyList<DraftSource> first = _scan.Read(document, null);
        Assert.Equal(new[] { "object:1", "object:2", "chart:3" }, first.Select(source => source.Name));
        Assert.Equal(new[] { "drawing of 1", "drawing of 2", "drawing of 3" }, first.Select(source => Encoding.ASCII.GetString(source.Content!.ToArray())));

        IReadOnlyList<DraftSource> again = _scan.Read(document, null);
        Assert.True(DraftSource.AreTheSame(first, again));
        Assert.Same(first[2].Content, again[2].Content);

        document.Edits[3] = 1;
        IReadOnlyList<DraftSource> changed = _scan.Read(document, null);
        Assert.False(DraftSource.AreTheSame(again, changed));
        document.Edits[2] = 1;
        IReadOnlyList<DraftSource> both = _scan.Read(document, null);
        Assert.False(DraftSource.AreTheSame(changed, both));
        Assert.Equal(new[] { "drawing of 1", "drawing of 2, edit 1", "drawing of 3, edit 1" }, both.Select(source => Encoding.ASCII.GetString(source.Content!.ToArray())));
    }

    /// <summary>
    /// The pictures of a quoted mail, or of a draft that was closed and opened again, all have the edit number 0. They are read
    /// once too, and when one of them goes the others keep their own content.
    /// </summary>
    [Fact]
    public void PicturesFromTheHtmlOfAMail_AreReadOnce_AndNeverTakenForEachOther()
    {
        FakeWordDocument document = Draft("{P 400x300}{P 400x300}{P 400x300}|", null, "From: Ann|{P 200x100}{P 200x100}|");
        document.FromHtml.UnionWith(new[] { 1, 2, 3, 4, 5 });
        string[] first = Read(document);
        Assert.Equal(new[] { "file of 1", "file of 2", "file of 3", "file of 4", "file of 5" }, first.Select(line => line[(line.IndexOf(": ", StringComparison.Ordinal) + 2)..]));

        document.Slow.Clear();
        document.Put(0, "Typed above them. ");
        Assert.Equal(first, Read(document));
        Assert.Empty(document.Slow);

        const int typed = 18;
        _ = document.Range(typed, typed + 1).Delete();
        Assert.Equal(new[] { "picture:1 (picture): file of 2", "picture:2 (picture): file of 3" }, Read(document).Take(2));
    }

    /// <summary>
    /// Where Word had other numbers at every look, everything would seem new for ever; the reading ahead ends all the same, and
    /// the request gets everything.
    /// </summary>
    [Fact]
    public void ReadingAheadEnds_AlsoWhenWordHasOtherNumbersAtEveryLook()
    {
        FakeWordDocument document = Draft("{P 400x300}|{P 400x300}|{C 400x300}|", null, "From: Ann|{P 400x300}|");
        document.NewNumbersAtEveryLook = true;
        var mail = new FakeMailWithFiles(new FakeAttachment("a.txt", "one"));
        int steps = 0;
        while (_scan.ReadAhead(document, mail))
        {
            Assert.InRange(++steps, 1, 2 * 5);
        }

        Assert.Equal(
            new[] { "picture:1 (picture): file of 1", "picture:2 (picture): file of 2", "chart:3 (chart): drawing of 3", "quoted picture 1 (picture): file of 4", "a.txt [TXT file]: one" },
            Read(document, mail));
        Assert.True(_scan.ReadAhead(document, mail), "the next request reads ahead again");
    }

    /// <summary>Logos are read together and so are small attachments, photos one at a time; and what was read ahead is not read again.</summary>
    [Fact]
    public void ReadAheadGoesInSteps_AndLeavesNothingForTheReadItself()
    {
        FakeWordDocument document = Draft("{P 100x40}|{P 100x40}|{P 1x1}{P 100x40}|{P 600x450}|{P 600x450}|{C 100x40}|{C 100x40}|", null, null);
        var mail = new FakeMailWithFiles(new FakeAttachment("a.txt", "one"), new FakeAttachment("b.txt", "two"));
        int steps = 0;
        while (_scan.ReadAhead(document, mail))
        {
            Assert.InRange(++steps, 1, 20);
        }

        Assert.Equal(1 + 2 + 2 + 1, steps);
        Assert.Equal(2, mail.Read);
        int asked = document.Slow.Count;
        Assert.Equal(9, Read(document, mail).Length);
        Assert.Equal((asked, 2), (document.Slow.Count, mail.Read));

        // The next request: the pictures are known, and the two charts and the attachments are looked at again.
        Read(document, mail);
        Assert.Equal((asked + 2, 4), (document.Slow.Count, mail.Read));
    }

    /// <summary>
    /// Ten photos pasted at once stand in one paragraph, where Word gives none but the first when it is asked for one, and the
    /// last picture of a mail it gives only with what stands before it. Each is read once all the same, and has its own file.
    /// </summary>
    [Fact]
    public void PicturesThatStandAgainstEachOther_AreReadWithTheirNeighbours()
    {
        FakeWordDocument document = Draft("One {P 600x450}{P 600x450}{C 400x300}{P 600x450}{P 600x450}{P 600x450}|{P 600x450}|", null, null);
        _ = document.LeftOutAtTheStart.Add(7);
        int[] numbers = { 1, 2, 4, 5, 6, 7 };
        string[] read = Read(document);
        Assert.Equal(numbers.Select(n => "picture:" + n + " (picture): file of " + n), read.Where(line => line.StartsWith("picture", StringComparison.Ordinal)));
        Assert.Equal("chart:3 (chart): drawing of 3", read[2]);
        Assert.Equal(
            new[]
            {
                "xml 4-5",                              // the first photo, by itself
                "xml 5-6", "xml 5-7",                   // the second: not by itself, but with the chart behind it
                "drawing 6-7",                          // the chart
                "xml 7-8", "xml 7-9",                   // the next, and with it the one behind it
                "xml 9-10", "xml 9-11",                 // the last of the paragraph, with the paragraph's end
                "xml 11-12", "xml 11-13", "xml 10-13",  // the last of the mail, with what stands before it
            },
            document.Slow);
    }

    /// <summary>One that is only linked, or that Word's XML does not give, is the picture that Word draws of it.</summary>
    [Fact]
    public void APictureWithoutAFileInTheMail_IsDrawnByWord()
    {
        FakeWordDocument document = Draft("{P 400x300}|{P 400x300}|", null, null);
        _ = document.Files.Remove(2);
        Assert.Equal(new[] { "picture:1 (picture): file of 1", "picture:2 (picture): drawing of 2" }, Read(document));

        FakeWordDocument silent = Draft("{P 400x300}|", null, null);
        _ = silent.FailReads.Add("WordOpenXML");
        Assert.Equal(new[] { "picture:1 (picture): drawing of 1" }, new DraftFileScanTests().Read(silent));
    }

    /// <summary>
    /// Word draws a sign of its own for a linked picture that it did not get, on the web or not. That goes by name, and is
    /// looked at again for the next request, as the picture may have come. A picture that Word has goes, and so does a drawing
    /// in the person's own mail that looks like the sign.
    /// </summary>
    [Fact]
    public void ALinkedPictureThatWordDidNotGet_GoesByName_UntilItIsThere()
    {
        FakeWordDocument document = Draft("{P 400x300}|{C 240x160}|", null, "From: Ann|{P 240x160}|{P 240x160}|{F 240x160}Words|");
        for (int number = 1; number <= 5; number++)
        {
            _ = document.Files.Remove(number);
            document.Drawings[number] = number == 1 ? WordDrawingTests.Picture : WordDrawingTests.Sign;
        }

        foreach ((int number, string address) in new[] { (1, "http://example.com/1.png"), (3, "https://example.com/2.png"), (4, "cid:gone@example.com"), (5, "HTTP://example.com/3.png") })
        {
            _ = document.Linked.Add(number);
            document.Addresses[number] = address;
        }

        string[] Said() => _scan.Read(document, null).Select(source => source.Name + ": " + (source.Make(_reader).OnlyName ?? "goes")).ToArray();
        string[] missing =
        {
            "picture:1: goes",
            "chart:2: goes",
            "quoted picture 1: " + DraftFileReader.OnTheWeb,
            "quoted picture 2: " + DraftFileReader.Unreadable,
            "quoted picture 3: " + DraftFileReader.OnTheWeb,
        };
        Assert.Equal(missing, Said());
        Assert.Equal(missing, Said());

        document.Drawings[3] = WordDrawingTests.Picture;
        document.Drawings[5] = WordDrawingTests.Picture;
        Assert.Equal(new[] { "quoted picture 1: goes", missing[3], "quoted picture 3: goes" }, Said()[2..]);
    }

    /// <summary>
    /// While Word fetches a linked picture it shows a grey sign, with the numbers that the picture keeps when it is there. One
    /// in the text has another scale then, and is asked for once more; one that floats does not say its scale, and is asked
    /// for every time.
    /// </summary>
    [Fact]
    public void ALinkedPictureThatCameLater_IsReadAgain_AndThenKept()
    {
        FakeWordDocument document = Draft("Text|", null, "From: Ann|{P 240x160}|{F 240x160}Words|");
        foreach (int number in new[] { 1, 2 })
        {
            _ = document.Linked.Add(number);
            _ = document.FromHtml.Add(number);
            _ = document.Files.Remove(number);
            document.Drawings[number] = Encoding.ASCII.GetBytes("grey sign");
        }

        document.Scales[1] = 23;
        Assert.All(Read(document), line => Assert.EndsWith(": grey sign", line, StringComparison.Ordinal));

        document.Scales[1] = 100;
        document.Drawings[1] = document.Drawings[2] = Encoding.ASCII.GetBytes("the picture");
        Assert.All(Read(document), line => Assert.EndsWith(": the picture", line, StringComparison.Ordinal));

        document.Slow.Clear();
        _ = Read(document);
        Assert.Single(document.Slow, asked => asked.StartsWith("drawing", StringComparison.Ordinal));
    }

    /// <summary>A picture beside the text, as Word makes one of a mail that puts its picture at the left or the right.</summary>
    [Fact]
    public void WhatFloatsBesideTheQuotedText_GoesToo_AndHasNoPlaceInIt()
    {
        FakeWordDocument document = Draft("Text {P 400x300}|", "Regards {F 100x40}|", "From: Ann|{F 300x200}Words {P 200x100}|{F 90x90}{F 80x80}Two|");
        Assert.Equal(
            new[]
            {
                "picture:1 (picture): file of 1",
                "quoted picture 1 (picture): file of 3",
                "quoted picture 2 (picture): file of 4",
                "quoted picture 3 (picture): drawing of 5",
                "quoted picture 4 (picture): drawing of 5",
            },
            Read(document));
        Assert.Equal("From: Ann\rWords [quoted picture 2]\rTwo", _scan.ReadThread(document));
    }

    [Fact]
    public void WhatFloatsBesideTheDraftsOwnText_HasTheNameTheTextHasForIt()
    {
        FakeWordDocument document = Draft("{F 300x200}Words {P 200x100}|{F 90x90}{F}Two|{T a^;b}|", null, null);

        Assert.StartsWith("[[picture:1 300x200]]Words [[picture:2 200x100]]\n[[picture:3 90x90]][[drawing:4 80x40]]Two\n[[table:5 ", ComposeDocument.ReadDraftText(document), StringComparison.Ordinal);
        Assert.Equal(
            new[]
            {
                "picture:1 (picture): file of 1",
                "picture:2 (picture): file of 2",
                "picture:3 (picture): drawing of 3",
                "drawing:4 (drawing): drawing of 3",
                "picture 1 in table:5 (picture): file of 5",
            },
            Read(document));
    }

    [Fact]
    public void WhatWordDoesNotGive_GoesByNameOnly_AndIsAskedAgainTheNextTime()
    {
        FakeWordDocument document = Draft("{P 400x300}|{C 400x300}|", null, null);
        _ = document.FailReads.Add("EnhMetaFileBits");
        int steps = 0;
        while (_scan.ReadAhead(document, null))
        {
            Assert.InRange(++steps, 1, 5);
        }

        Assert.Equal(new[] { "picture:1 (picture): file of 1", "chart:2 (chart): " + DraftFileReader.Unreadable }, Read(document));
        document.FailReads.Clear();
        Assert.Equal("chart:2 (chart): drawing of 2", Read(document)[1]);
    }

    /// <summary>A Word that does not number its shapes: everything is read for every request, and nothing goes on for ever.</summary>
    [Fact]
    public void WithoutWordsNumbers_EverythingIsReadEveryTime()
    {
        FakeWordDocument document = Draft("{P 400x300}|{C 400x300}|", null, null);
        _ = document.FailReads.Add("AnchorID");
        int steps = 0;
        while (_scan.ReadAhead(document, null))
        {
            Assert.InRange(++steps, 1, 5);
        }

        string[] first = Read(document);
        int asked = document.Slow.Count;
        Assert.Equal(first, Read(document));
        Assert.Equal(asked * 2, document.Slow.Count);
    }

    // ===== The attachments

    [Fact]
    public void AttachmentsGoWithTheirBytes_WithoutThoseThatBelongToTheText()
    {
        var mail = new FakeMailWithFiles(
            new FakeAttachment("image001.png", "in the text") { Hidden = true },
            new FakeAttachment("image002.png", "in the text of the forwarded mail") { Flags = 5 },
            new FakeAttachment("image003.png", "in the text of a mail that was not saved yet") { Mark = "image003.png@01DD5372.8780DF50", Size = 0 },
            new FakeAttachment("oledata.mso", "beside a chart in such a mail") { Mark = "oledata.mso", Size = 0 },
            new FakeAttachment("~WRD0001.jpg", SampleFiles.NotFetched) { Mark = "" },
            new FakeAttachment("image001.png", "attached by a person") { Mark = "" },
            new FakeAttachment("part.txt", "with a mark, in a mail that somebody sent") { Mark = "part.txt@01DD5372.8780DF50" },
            new FakeAttachment("empty.txt", "") { Mark = "" },
            new FakeAttachment("offerte.txt", "the offer") { Hidden = false, Flags = 0 },
            new FakeAttachment("Question.msg", "") { Type = 5, Size = 5000 },
            new FakeAttachment("plan.docx", "") { Type = 7 },
            new FakeAttachment(null, "") { Type = 6 },
            new FakeAttachment("broken.pdf", (string?)null));
        Assert.Equal(
            new[]
            {
                "image001.png [PNG file]: attached by a person",
                "part.txt [TXT file]: with a mark, in a mail that somebody sent",
                "empty.txt [TXT file]: " + DraftFileReader.Empty,
                "offerte.txt [TXT file]: the offer",
                "Question.msg [mail]: an attached mail",
                "plan.docx [file]: a link to a file, not the file",
                "attachment 12 [object]: an object in a mail without HTML",
                "broken.pdf [file]: " + DraftFileReader.Unreadable,
            },
            Read(FakeWordDocument.Draft("Text|"), mail));
        Assert.Empty(Read(FakeWordDocument.Draft("Text|")));
    }

    /// <summary>One taken off and another attached, of the same name and size, before the mail was saved.</summary>
    [Fact]
    public void AnAttachmentReplacedByAnother_IsSeenByItsContent_AndTheSameOneIsKeptOnce()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|");
        var mail = new FakeMailWithFiles(new FakeAttachment("prices.txt", "10 euro"));
        IReadOnlyList<DraftSource> first = _scan.Read(document, mail);
        Assert.Same(first[0].Content, _scan.Read(document, mail)[0].Content);

        mail.Attachments.Clear();
        mail.Attachments.Add(new FakeAttachment("prices.txt", "20 euro"));
        IReadOnlyList<DraftSource> now = _scan.Read(document, mail);
        Assert.Equal("20 euro", Encoding.ASCII.GetString(now[0].Content!.ToArray()));
        Assert.False(DraftSource.AreTheSame(first, now));
    }

    /// <summary>Two attached files of the same name and size, in a mail where Outlook gives neither a number, are two files.</summary>
    [Fact]
    public void TwoAttachmentsThatLookAlike_EachGoWithTheirOwnContent()
    {
        var mail = new FakeMailWithFiles(new FakeAttachment("prices.txt", "10 euro"), new FakeAttachment("prices.txt", "20 euro"));
        string[] both = { "prices.txt [TXT file]: 10 euro", "prices.txt [TXT file]: 20 euro" };
        Assert.Equal(both, Read(FakeWordDocument.Draft("Text|"), mail));
        while (_scan.ReadAhead(FakeWordDocument.Draft("Text|"), mail))
        {
        }

        Assert.Equal(both, Read(FakeWordDocument.Draft("Text|"), mail));
    }

    /// <summary>A request that was stopped leaves what it read ahead, and the person changes the draft before the next one.</summary>
    [Fact]
    public void WhatAStoppedRequestReadAhead_IsReadAgainForTheNext()
    {
        FakeWordDocument document = FakeWordDocument.Draft("{C 400x300}|");
        var mail = new FakeMailWithFiles(new FakeAttachment("prices.txt", "10 euro"));
        while (_scan.ReadAhead(document, mail))
        {
        }

        document.Edits[1] = 1;
        mail.Attachments.Clear();
        mail.Attachments.Add(new FakeAttachment("prices.txt", "20 euro"));
        _scan.Begin();
        Assert.Equal(new[] { "chart:1 (chart): drawing of 1, edit 1", "prices.txt [TXT file]: 20 euro" }, Read(document, mail));
    }

    /// <summary>One that is too large to go as it is, is read once as long as it has the same name, size, number and time.</summary>
    [Fact]
    public void AVeryLargeAttachmentIsReadOnce()
    {
        FakeWordDocument document = FakeWordDocument.Draft("Text|");
        var large = new FakeAttachment("photos.zip", "content") { Size = (int)(DraftHandover.MostMedia / 4 * 3) + 1, Changed = new DateTime(2026, 12, 28) };
        var mail = new FakeMailWithFiles(large);
        Read(document, mail);
        Read(document, mail);
        Assert.Equal(1, mail.Read);
        large.Changed = new DateTime(2026, 12, 29);
        Read(document, mail);
        Assert.Equal(2, mail.Read);
    }

    // ===== Reading in steps, for the pane

    [Fact]
    public async Task ThePaneReadsInSteps_AndTheDraftInOneGoWithTheLast()
    {
        var said = new List<string>();
        int left = 3;
        var draft = new DraftVersion("text", null, null);
        DraftVersion? read = await DraftSession.ReadAsync(
            work => { said.Add("on Outlook's thread"); work(); }, () => true,
            () => { said.Add("ahead " + left); return left-- > 0; },
            () => { said.Add("read"); return draft; }, CancellationToken.None);
        Assert.Same(draft, read);
        Assert.Equal(
            "on Outlook's thread, ahead 3, on Outlook's thread, ahead 2, on Outlook's thread, ahead 1, on Outlook's thread, ahead 0, read",
            string.Join(", ", said));
    }

    [Fact]
    public async Task ReadingEndsWithThePane_WithStop_AndWithItsOwnFailure()
    {
        Assert.Null(await DraftSession.ReadAsync(_ => { }, () => true, () => true, () => throw new InvalidOperationException(), CancellationToken.None));

        using var stop = new CancellationTokenSource();
        await Assert.ThrowsAsync<OperationCanceledException>(() => DraftSession.ReadAsync(
            work => work(), () => true, () => { stop.Cancel(); return true; }, () => throw new InvalidOperationException(), stop.Token));

        await Assert.ThrowsAsync<COMException>(() => DraftSession.ReadAsync(
            work => work(), () => true, () => throw new COMException("refused"), () => throw new InvalidOperationException(), CancellationToken.None));
    }
}

/// <summary>A mail as far as its attachments go. Public, because the scan works late-bound.</summary>
public sealed class FakeMailWithFiles
{
    public FakeMailWithFiles(params FakeAttachment[] attachments)
    {
        Attachments = new FakeAttachments(this);
        foreach (FakeAttachment attachment in attachments)
        {
            Attachments.Add(attachment);
        }
    }

    public FakeAttachments Attachments { get; }

    /// <summary>How often the bytes of one were asked for.</summary>
    public int Read { get; internal set; }

    public sealed class FakeAttachments
    {
        private readonly FakeMailWithFiles _mail;
        private readonly List<FakeAttachment> _all = new();

        internal FakeAttachments(FakeMailWithFiles mail) => _mail = mail;

        public int Count => _all.Count;

        [System.Runtime.CompilerServices.IndexerName("At")]
        public FakeAttachment this[int index] => _all[index - 1];

        public void Add(FakeAttachment attachment)
        {
            attachment.Asked = () => _mail.Read++;
            _all.Add(attachment);
        }

        public void Clear() => _all.Clear();
    }
}

/// <summary>An attachment as Outlook gives one: a property it does not have is an error.</summary>
public sealed class FakeAttachment
{
    private readonly string? _name;
    private readonly byte[]? _content;

    public FakeAttachment(string? name, string? content)
        : this(name, content == null ? null : Encoding.ASCII.GetBytes(content))
    {
    }

    public FakeAttachment(string? name, byte[]? content)
    {
        _name = name;
        _content = content;
        Size = _content?.Length ?? 1000;
    }

    internal Action Asked { get; set; } = () => { };

    public int Type { get; set; } = 1;

    public int Size { get; set; }

    public string FileName => _name ?? throw new COMException("no name");

    public string DisplayName => FileName;

    public FakeAttachment PropertyAccessor => this;

    internal bool? Hidden { get; set; }

    internal int? Flags { get; set; }

    internal DateTime? Changed { get; set; }

    internal string? Mark { get; set; }

    public object GetProperty(string name)
    {
        object? value = null;
        switch (name[^8..])
        {
            case "37010102": Asked(); value = _content; break;
            case "7FFE000B": value = Hidden; break;
            case "37140003": value = Flags; break;
            case "3712001F": value = Mark; break;
            case "30080040": value = Changed; break;
            case "0E210003": value = 0; break;
            default: break;
        }

        return value ?? throw new COMException("The property \"" + name + "\" is unknown or cannot be found.", unchecked((int)0x8004010F));
    }
}
