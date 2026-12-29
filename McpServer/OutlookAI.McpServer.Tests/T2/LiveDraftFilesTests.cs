using System.Diagnostics;
using System.Drawing.Imaging;
using System.Globalization;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The pictures and attachments of an open draft, read out of the real Word and Outlook by the code that the pane uses, without
/// the add-in: so it can run wherever there is a mailbox to write in, the test account on Exchange included. How they go on
/// to Claude is <c>LivePaneTests</c>' to say.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftFilesTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftFilesTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    /// <summary>
    /// Each picture comes with the file it was put in with, wherever it stands: Word's XML for exactly one picture leaves it
    /// out in some of these places. A file just attached comes out of the unsaved mail byte for byte. And the draft is as it
    /// was.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    public void EveryPictureAndAttachmentIsRead_WhereverItStands_AndTheDraftIsAsItWas()
    {
        string folder = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-read-" + Marker)).FullName;
        DraftOutcome draft = _fixture.Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), Hub, cc: null, _fixture.TaggedSubject("draft-files"),
            body: null, display: true, signature: "none",
            bodyHtml: "<p>AAA</p><p>BBB text</p><table><tr><td>DDD</td><td>EEE</td></tr></table><p>FFF</p><p>" + Marker + "</p><p>GGG</p>");
        try
        {
            // The width tells which file it is. Of two at the start of the same word, the later one comes right before the
            // word, behind the earlier one; so put in from the first to the last, the names count up.
            var places = new (string Mark, int After, string Name)[]
            {
                ("AAA", 0, "picture:1"), ("AAA", 0, "picture:2"), ("AAA", 3, "picture:3"), ("BBB", 4, "picture:4"),
                ("DDD", 0, "picture 1 in table:5"), ("EEE", 3, "picture 2 in table:5"), ("FFF", 0, "chart:6"), ("FFF", 0, "picture:7"), ("GGG", 3, "picture:8"),
            };
            var widths = new Dictionary<string, int>(StringComparer.Ordinal);
            for (int i = 0; i < places.Length; i++)
            {
                (string mark, int after, string name) = places[i];
                int width = 100 + (20 * i);
                widths[name] = width;
                string? path = name.StartsWith("chart", StringComparison.Ordinal) ? null : Path.Combine(folder, i.ToString(CultureInfo.InvariantCulture) + ".png");
                if (path != null)
                {
                    File.WriteAllBytes(path, SampleFiles.Scene(width, 80, ImageFormat.Png));
                }

                OnTheDraft(draft, (_, document) => Put(document, mark, after, path));
            }

            byte[] offer = SampleFiles.Bytes(SampleFiles.Pdf(new string('x', 3 * 1024 * 1024)));
            OnTheDraft(draft, (item, document) =>
            {
                Write(folder, "offerte.pdf", offer, item);
                Write(folder, "leeg.txt", Array.Empty<byte>(), item);

                string before = OpenDraftDocument.State(item, document);
                var scan = new DraftFileScan(PictureDrawing.Draw);
                string drawn = string.Empty;
                var reader = new DraftFileReader((picture, view) =>
                {
                    DrawnPicture? made = PictureDrawing.Draw(picture, view);
                    drawn = made == null ? "not drawn" : made.Width + "x" + made.Height;
                    return made;
                });
                var clock = Stopwatch.StartNew();
                int steps = 0;
                while (scan.ReadAhead(document, item))
                {
                    steps++;
                    Assert.True(steps < 50, "the reading ahead must come to an end");
                }

                _output.WriteLine($"read ahead in {steps} steps and {clock.ElapsedMilliseconds} ms");
                clock.Restart();
                IReadOnlyList<DraftSource> read = scan.Read(document, item);
                _output.WriteLine($"read in {clock.ElapsedMilliseconds} ms more");
                var sizes = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (DraftSource source in read)
                {
                    drawn = string.Empty;
                    DraftFile file = source.Make(reader);
                    sizes[source.Name] = drawn;
                    _output.WriteLine($"  {source.Name}: {file.What}, {file.Size} bytes, {file.OnlyName ?? "goes"} {drawn}");
                }

                Assert.Equal(before, OpenDraftDocument.State(item, document));
                Assert.Equal(places.Select(p => p.Name).Concat(new[] { "offerte.pdf", "leeg.txt" }), read.Select(s => s.Name));
                foreach (string name in widths.Keys.Where(name => name.StartsWith("picture", StringComparison.Ordinal)))
                {
                    Assert.Equal(name + " " + widths[name] + "x80", name + " " + sizes[name]);
                }

                Assert.Null(read[6].Make(reader).OnlyName);
                Assert.Equal(offer, read[^2].Content!.ToArray());
                Assert.Equal(DraftFileReader.Empty, read[^1].Make(reader).OnlyName);

                clock.Restart();
                IReadOnlyList<DraftSource> again = scan.Read(document, item);
                _output.WriteLine($"read once more in {clock.ElapsedMilliseconds} ms");
                Assert.True(DraftSource.AreTheSame(read, again), "nothing changed, so nothing may read as changed");

                TitleTheChart(document, 7);
                clock.Restart();
                IReadOnlyList<DraftSource> titled = scan.Read(document, item);
                _output.WriteLine($"read with a title on the chart in {clock.ElapsedMilliseconds} ms");
                Assert.False(DraftSource.AreTheSame(again, titled), "Word gives a chart that got a title the same numbers, and it is another chart to Claude");
            });
        }
        finally
        {
            LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, draft.EntryId, Marker);
            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
            Directory.Delete(folder, recursive: true);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    /// <summary>
    /// Outlook puts a white square of its own in a reply for a picture on the web that it did not fetch, and Claude gets that by
    /// name. It is known by its hash, read on Office LTSC 2024, so this fails on an Office that has another one.
    /// </summary>
    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "Transport")]
    public void APictureThatOutlookDidNotFetch_GoesByName()
    {
        string subject = _fixture.TaggedSubject("draft-files-web");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMailWithAttachments(
            Hub, subject, "<html><body><p>The mail to reply to. " + Marker + "</p><p><img width=240 height=160 alt=\"photo\" src=\"http://outlookai.invalid/photo.png\"></p></body></html>",
            attachmentPaths: null, html: true);
        string seed = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
        DraftOutcome? reply = null;
        try
        {
            reply = _fixture.Service.ReplyDraft(seed, "Agreed.", replyAll: false, display: true, signature: "none");
            OnTheDraft(reply, (item, document) =>
            {
                var reader = new DraftFileReader(PictureDrawing.Draw);
                DraftFile[] files = new DraftFileScan(PictureDrawing.Draw).Read(document, item).Select(source => source.Make(reader)).ToArray();
                foreach (DraftFile file in files)
                {
                    _output.WriteLine($"{file.Name}: {file.What}, {file.Size} bytes, {file.OnlyName ?? "goes"}");
                }

                Assert.Equal(DraftFileReader.OnTheWeb, Assert.Single(files).OnlyName);
            });
        }
        finally
        {
            if (reply != null)
            {
                LiveOutlookTestMailer.CloseOpenDraftDiscarding(Hub, reply.EntryId, Marker);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        Assert.Equal(0, LiveOutlookTestMailer.CountTaggedArtifacts(Hub, Marker));
    }

    private static void TitleTheChart(object document, int index)
    {
        object? shapes = null;
        object? shape = null;
        object? chart = null;
        object? title = null;
        try
        {
            shapes = ((dynamic)document).InlineShapes;
            shape = ((dynamic)shapes!)[index];
            chart = ((dynamic)shape!).Chart;
            ((dynamic)chart!).HasTitle = true;
            title = ((dynamic)chart).ChartTitle;
            ((dynamic)title!).Text = "Another title";
        }
        finally
        {
            ComObjects.Release(title);
            ComObjects.Release(chart);
            ComObjects.Release(shape);
            ComObjects.Release(shapes);
        }
    }

    private void OnTheDraft(DraftOutcome draft, Action<object, object> work) =>
        Assert.True(LiveOutlookTestMailer.WorkOnOpenDraftItem(Hub, draft.EntryId, Marker, work), "the draft's window must be open");

    private static void Write(string folder, string name, byte[] content, object item)
    {
        string path = Path.Combine(folder, name);
        File.WriteAllBytes(path, content);
        OpenDraftDocument.Attach(item, path);
    }

    /// <summary>A picture, or a chart without a path, so many characters behind the start of a word of the draft.</summary>
    private static void Put(object document, string mark, int after, string? path)
    {
        object? content = null;
        object? find = null;
        object? at = null;
        object? shapes = null;
        object? shape = null;
        try
        {
            content = ((dynamic)document).Content;
            find = ((dynamic)content!).Find;
            Assert.True((bool)((dynamic)find!).Execute(mark), mark + " must be in the draft");
            int position = (int)((dynamic)content).Start + after;
            at = ((dynamic)document).Range(position, position);
            shapes = ((dynamic)document).InlineShapes;
            shape = path == null ? ((dynamic)shapes!).AddChart2(201, 51, at) : ((dynamic)shapes!).AddPicture(path, false, true, at);
        }
        finally
        {
            ComObjects.Release(shape);
            ComObjects.Release(shapes);
            ComObjects.Release(at);
            ComObjects.Release(find);
            ComObjects.Release(content);
        }
    }
}
