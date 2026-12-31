// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2: a draft is found by what stands in it now (question 260). Windows Search reads a draft some time after it was made or
/// changed, and no number of mails shows that, so a search takes the drafts from Outlook: the beginning of each text from the list
/// of the folder, and the draft itself where that does not settle it. Until 2026-12-29 Outlook refused that list as soon as the
/// folder held a draft, and no live test had asked.
/// <para>
/// Writes: two tagged drafts in the hub, made, changed and removed by the tested helpers. Nothing is sent. Logging is these
/// drafts' numbers alone (S4).
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveDraftSearchTests
{
    /// <summary>What an answer says when it did not have a draft from Outlook, or not all of it, in both sentences it has for that.</summary>
    private const string AsTheIndexHasThem = "searched as Windows Search last read";

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftSearchTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    /// <summary>
    /// A new draft is found at once by a word of its subject, of the beginning of its text, and of what stands beyond the part the
    /// list gives; and after a change by its new words and no longer by its old ones.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    public void ADraft_IsFoundByItsWords_AsSoonAsItIsSaved_AndByItsNewOnesAfterAChange()
    {
        string inSubject = NewWord(), early = NewWord(), late = NewWord(), earlyNew = NewWord(), lateNew = NewWord();
        string subject = _fixture.TaggedSubject("draftsearch " + inSubject);
        string? id = null;
        try
        {
            id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, subject, LongText(early, late), Array.Empty<string>());
            AssertHit(true, subject, early, "in the beginning of the text");
            AssertHit(true, subject, late, "beyond the part the list gives");
            AssertHit(true, subject, inSubject, "in the subject");

            LiveOutlookTestMailer.SetDraftHtmlBody(Hub, id, _fixture.RunMarker, "<html><body><p>" + LongText(earlyNew, lateNew) + "</p></body></html>");
            AssertHit(false, subject, early, "the old word in the beginning");
            AssertHit(false, subject, late, "the old word beyond the part the list gives");
            AssertHit(true, subject, earlyNew, "the new word in the beginning");
            AssertHit(true, subject, lateNew, "the new word beyond the part the list gives");
            AssertHit(true, subject, inSubject, "in the subject, after the change");
        }
        finally
        {
            _fixture.CleanUpHub(new[] { id });
        }

        _fixture.AssertHubClean(_output.WriteLine);
    }

    /// <summary>
    /// The same for a draft whose text was written as HTML and nothing else. Whether the list then gives a text at all goes into the
    /// output: when it does not, the draft has to be opened, and is found all the same.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    public void ADraftWrittenAsHtml_IsFoundByItsWords_AndByItsNewOnesAfterAChange()
    {
        string word = NewWord(), newWord = NewWord();
        string subject = _fixture.TaggedSubject("draftsearch html");
        string? id = null;
        try
        {
            id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, subject, string.Empty, Array.Empty<string>());
            LiveOutlookTestMailer.SetDraftHtmlBody(Hub, id, _fixture.RunMarker, Html(word));
            string? listed = InTheList(subject).Body;
            _output.WriteLine($"the list gives {listed?.Length.ToString() ?? "no"} characters of the text that was written as HTML, "
                + (listed?.Contains(word, StringComparison.Ordinal) == true ? "the word among them" : "without the word"));
            AssertHit(true, subject, word, "in the HTML");

            LiveOutlookTestMailer.SetDraftHtmlBody(Hub, id, _fixture.RunMarker, Html(newWord));
            AssertHit(false, subject, word, "the old word in the HTML");
            AssertHit(true, subject, newWord, "the new word in the HTML");
        }
        finally
        {
            _fixture.CleanUpHub(new[] { id });
        }

        _fixture.AssertHubClean(_output.WriteLine);

        static string Html(string word) => "<html><body><table><tr><td><b>" + word + "</b></td><td>in a table</td></tr></table></body></html>";
    }

    /// <summary>
    /// Asks for one word that stands nowhere else, and holds the answer to the draft being a hit or not. No answer may say that it
    /// has a draft as Windows Search last read it, and none may be refused for Drafts: asking again would then hide the fault.
    /// </summary>
    private void AssertHit(bool isHit, string subject, string word, string where)
    {
        Assert.Contains(AsTheIndexHasThem, SearchRefusalTexts.DraftsNotRead(new[] { Hub }), StringComparison.Ordinal);
        Assert.Contains(AsTheIndexHasThem, SearchRefusalTexts.SearchedAsTheyWere(1, "Drafts", Hub), StringComparison.Ordinal);

        string drafts = InTheList(subject).FolderPath!;
        SearchRequest request = new() { Query = word, StoreId = LiveIds.StoreId(_fixture.Service, Hub) };
        Stopwatch clock = Stopwatch.StartNew();
        SearchOutcome answer = LiveSearches.WhenReady(
            () =>
            {
                try
                {
                    return _fixture.Service.Search(request);
                }
                catch (SearchRefusedException refused) when (string.Equals(refused.Refusal.Folder, drafts, StringComparison.OrdinalIgnoreCase))
                {
                    throw new InvalidOperationException($"{where}: the search was refused for Drafts, with the reason {refused.Refusal.Reason}");
                }
            },
            Thread.Sleep, _output.WriteLine);
        _output.WriteLine($"{where}: {answer.Hits.Count} hit(s) after {clock.Elapsed.TotalSeconds:F1} s, {answer.Advice?.Count ?? 0} sentence(s) of advice");

        Assert.DoesNotContain(answer.Advice ?? Array.Empty<string>(), said => said.Contains(AsTheIndexHasThem, StringComparison.Ordinal));
        if (isHit)
        {
            Assert.True(answer.Hits.Count == 1 && answer.Hits[0].Subject == subject, $"{where}: the draft is not the one hit, of {answer.Hits.Count}");
        }
        else
        {
            Assert.True(answer.Hits.Count == 0, $"{where}: {answer.Hits.Count} hit(s) for a word that is gone");
        }
    }

    /// <summary>The draft as the product's check of new mail reads it from the list of Drafts, which it has to have read to its end.</summary>
    private ComMailBrief InTheList(string subject)
    {
        ComSweepResult read = _fixture.VerifySession.SweepFoldersNewerThan(
            DateTime.UtcNow.AddMinutes(-LiveInboxArrival.WindowLeadMinutes), MailService.SweepPerFolderCap, includeBodies: false,
            onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
        Assert.Empty(read.DraftsNotRead);
        ComMailBrief draft = Assert.Single(read.Items, item => string.Equals(item.Subject, subject, StringComparison.Ordinal));
        Assert.Equal(OutlookComSession.DraftsFolderKind, draft.FolderKind);
        Assert.Contains(draft.FolderEntryId, read.FoldersReadWhole);
        return draft;
    }

    /// <summary>A text with one word at its beginning and the other beyond what a list gives of it.</summary>
    private static string LongText(string early, string late)
    {
        string text = early + " " + string.Join(" ", Enumerable.Repeat("filler", OutlookComSession.TableTextLimit / 4)) + " " + late;
        Assert.True(text.IndexOf(late, StringComparison.Ordinal) > OutlookComSession.TableTextLimit);
        return text;
    }

    /// <summary>A word of letters alone that stands in no other mail.</summary>
    private static string NewWord() => "zq" + string.Concat(Guid.NewGuid().ToString("N").Take(14).Select(c => (char)(char.IsDigit(c) ? 'g' + (c - '0') : c)));
}
