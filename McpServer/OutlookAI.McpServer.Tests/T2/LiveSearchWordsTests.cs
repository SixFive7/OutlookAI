// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using OutlookAI.Core.Com;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// T2: the words of a search on a real mail (question 260). One mail, sent to the hub itself, holds what the maintainer
/// missed in OutlookAI's searches and found in Outlook's own box - a file name, an e-mail address, the beginning of a word - beside
/// marks, accents and numbers. Every query of the table is asked twice: of the mail as the freshness sweep reads it
/// through Outlook, seconds after it arrived, and of the Windows index once that holds it. Both have to answer what the
/// box answered for the same shape of query (<c>Docs/research/q260-search-truth/</c>), so no mail comes and goes with
/// the index.
/// <para>
/// Writes: one self-mail on the hub, and two mails handed to the guest's own sink for it, each with the run's tag and marker and
/// taken back by the tested helpers. Logging is this test's own words and counts only (S4).
/// </para>
/// </summary>
[Collection(LiveCollections.MoveArchive)]
[Trait("Category", "Live")]
public sealed class LiveSearchWordsTests
{
    private const int IndexWaitSeconds = 300;
    private const int IndexPollSeconds = 5;

    private const string Body =
        "The robinwood club wrote to jane.walnut@example.com about a zebra-finch, code part_number, the caf\u00E9taria of Mr O'Brien and Mrs O\u2019Hara, "
        + "factuur-2026, version v1.2.3, 1.234,56 on 28-12-2026 at 12:30 from 10.20.30.40. "
        + "\u26A0\uFE0F Gannet down in the Seestra\u00DFe, as annually reported, for 7.25 a piece. One invoice, or een factuur.";

    // What the test gives the mail after it arrived; a self-mail has none of it.
    private const string Category = "heliotrope", ToDoTitle = "snowgoose errand", FromName = "Marigold Office";

    private static readonly (string Query, bool Found)[] Table =
    {
        // Half a word, from its beginning; capitals and accents make no difference.
        ("robinwood", true), ("robinw", true), ("ROBINWOOD", true), ("obinwood", false), ("robinwoodland", false),
        ("caf\u00E9taria", true), ("cafetaria", true), ("caf\u00E9t", true),

        // The file name, whole and in part; what is inside the file only the index knows, and is asked below.
        ("quarterplan.txt", true), ("quarterplan.tx", true), ("quarterplan", true), ("quarterp", true),
        ("\"quarterplan.txt\"", true), ("quarterplan.pdf", false),

        // An address in the text, whole, in part and as a phrase.
        ("jane.walnut@example.com", true), ("jane.walnut@exam", true), ("walnut", true), ("\"jane.walnut@example.com\"", true),
        ("jack.walnut@example.com", false), ("\"walnut.jane@example.com\"", false),

        // Quotes: whole words, in this order.
        ("\"robinwood club\"", true), ("\"club robinwood\"", false), ("\"robinw\"", false), ("\"robinwood cl*\"", true),
        ("club robinwood", true),

        // Marks inside a word.
        ("zebra-finch", true), ("zebrafinch", true), ("finch", true), ("\"zebra finch\"", true), ("\"zebra-finch\"", true),
        ("part_number", true), ("part_num", true), ("number", true), ("factuur-2026", true),

        // An apostrophe is inside a word in this English mail: no word begins after it. The curly one, as Word writes it, is found
        // with the straight one as well.
        ("O'Brien", true), ("OBrien", true), ("O\u2019Brien", true), ("Brien", false), ("\"O Brien\"", false),
        ("O'Hara", true), ("O\u2019Hara", true), ("OHara", false), ("Hara", false),

        // The beginning of a word, and no other form of it: a mail with "invoice" is not found by "invoices", in Outlook's box neither.
        ("invoice", true), ("invoices", false), ("facturen", false),

        // Numbers and dates.
        ("1.234,56", true), ("28-12-2026", true), ("\"28-12-2026\"", true), ("12:30", true), ("v1.2.3", true), ("10.20.30.40", true),
        ("1.234,57", false), ("29-12-2026", false), ("7.25", true),

        // An emoji is no word, a sharp s is two, a star opens every word of a phrase, and curly quotes are quotes.
        ("\u26A0\uFE0F gannet", true), ("seestrasse", true), ("Seestra\u00DFe", true),
        ("\"annual rep*\"", true), ("\u201Crobinwood club\u201D", true), ("\u201Cclub robinwood\u201D", false),

        // What it is filed under, and the title of its flag.
        (Category, true), ("heliotr", true), ("snowgoose", true), ("\"snowgoose errand\"", true),
    };

    /// <summary>Those of the table the index alone can answer: what they find goes by the mail's language, which Outlook does not tell.</summary>
    private static readonly string[] OnlyTheIndexCanSay = { "OBrien", "Brien", "\"O Brien\"", "Hara" };

    /// <summary>
    /// What is asked of a French mail with <c>l'école</c> and an English one with <c>O'Brien</c>, each naming its language, and which
    /// of the two the index finds by it (question 260, QA).
    /// </summary>
    private static readonly (string Query, string Found)[] BehindAnApostrophe =
    {
        ("\u00E9cole", "french"), ("\"\u00E9cole\"", "french"), ("l'\u00E9cole", "french"), ("l\u2019\u00E9cole", "french"),
        ("Brien", ""), ("\"O Brien\"", ""), ("O'Brien", "english"), ("O\u2019Brien", "english"), ("OBrien", "english"),
    };

    private readonly LiveMoveArchiveFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveSearchWordsTests(LiveMoveArchiveFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    private MailService Service => _fixture.Service;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void AFileName_AnAddressAndHalfAWord_FindAMail_InOutlookAndInTheIndexAlike()
    {
        string directory = Path.Combine(Path.GetTempPath(), "OutlookAI-McpTest-" + Marker + "-words");
        Directory.CreateDirectory(directory);
        string attachment = Path.Combine(directory, "quarterplan.txt");
        File.WriteAllText(attachment, "a kingfisher in the attachment " + Marker);
        string subject = _fixture.TaggedSubject("searchwords nightjar");
        string? entryId = null;
        List<string> problems = new();
        try
        {
            DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(Hub, subject, Body, attachment);
            entryId = LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, subject, sentUtc).EntryId;
            bool hasAnotherFrom = LiveOutlookTestMailer.LabelTaggedMail(Hub, entryId, Marker, Category, ToDoTitle, FromName);
            _output.WriteLine($"a From other than its Sender: {(hasAnotherFrom ? "taken" : "Outlook does not let it be written")}");

            // As the sweep reads it, through the product: what arrived is found by its file name at once.
            SearchOutcome atOnce = Service.SearchWhenReady(Request("quarterplan.txt", indexOnly: false));
            Assert.Contains(atOnce.Hits, hit => hit.Subject == subject);
            _output.WriteLine($"found by its file name on arrival, source {atOnce.Hits.First(hit => hit.Subject == subject).Source}");

            ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
                sentUtc.AddMinutes(-2), perFolderCap: 100, includeBodies: true, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
            ComMailBrief item = sweep.Items.First(mail => mail.Subject == subject && mail.FolderKind == "inbox");
            AssertItsFieldsWereRead(item, hasAnotherFrom);
            WaitForTheIndex(subject);

            foreach ((string query, bool expected) in Table)
            {
                bool? inOutlook = FreshMerge.MatchesWords(item, SearchWords.Parse(Marker + " " + query, "query"), SearchIn.Everywhere);
                (int mails, int attachments) = InTheIndex(query, subject);
                bool agrees = inOutlook == (OnlyTheIndexCanSay.Contains(query) ? null : (bool?)expected) && mails > 0 == expected;
                string line = $"{(agrees ? "ok  " : "DIFF")} {query}: expected={expected} outlook={Said(inOutlook)} index={mails} mail(s) + {attachments} attachment(s)";
                _output.WriteLine(line);
                if (!agrees)
                {
                    problems.Add(line);
                }
            }

            // Only the index opens the attachment.
            (int byContent, int contentRows) = InTheIndex("kingfisher", subject);
            _output.WriteLine($"a word inside the attachment: {byContent} mail(s) + {contentRows} attachment(s)");
            Assert.True(contentRows > 0, "the index did not find the attachment by a word inside it");

            // Outlook's body: looks there too, and so does a search of the text alone.
            (int inBody, int inBodyRows) = InTheIndex("kingfisher", subject, SearchIn.BodyOnly);
            _output.WriteLine($"the same with search_in=body: {inBody} mail(s) + {inBodyRows} attachment(s)");
            Assert.True(inBodyRows > 0, "a search of the text alone did not look inside the attachment");

            if (hasAnotherFrom)
            {
                Filter(item, subject, "marigold", true, problems, from: true);
            }

            string domain = Hub[(Hub.IndexOf('@', StringComparison.Ordinal) + 1)..];
            foreach ((string text, bool expected) in new[]
            {
                (Hub, true), (Hub[..4], true), (domain, true), ("@" + domain, true), ("jane.walnut@example.com", false), ("walnut.example", false),
            })
            {
                Filter(item, subject, text, expected, problems, from: true);
                Filter(item, subject, text, expected, problems, from: false);
            }
        }
        finally
        {
            _fixture.CleanUpHub(new[] { entryId });
            try
            {
                Directory.Delete(directory, recursive: true);
            }
            catch (IOException)
            {
            }
        }

        _fixture.AssertHubClean(_output.WriteLine);
        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
    }

    /// <summary>
    /// Whether a word begins behind an apostrophe goes by the language of the mail. A search asked the moment the mails come in answers
    /// what the index says once it holds them, and not what the check of new mail would guess: it waits for that where it cannot say.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "PstStore")]
    [Trait("Requires", "Transport")]
    public void AWordBehindAnApostrophe_IsFoundAsTheIndexHasIt_AtOnceAndLater()
    {
        Dictionary<string, WireMail> mails = new(StringComparer.Ordinal)
        {
            ["french"] = InLanguage("french", "fr", "Demain matin nous partons de l'\u00E9cole avec toute la classe."),
            ["english"] = InLanguage("english", "en", "This morning Mr O'Brien called about the meeting."),
        };
        List<string?> entryIds = new();
        List<string> problems = new();
        try
        {
            Assert.NotNull(_fixture.Settings.MailSink);
            DateTime sentUtc = DateTime.UtcNow;
            SinkInjector.Submit(_fixture.Settings.MailSink, Hub, Marker, mails.Values.ToList());
            LiveOutlookTestMailer.RequestDelivery();
            entryIds.AddRange(mails.Values.Select(mail => LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, mail.Subject, sentUtc).EntryId));

            AskBoth("at once", indexOnly: false);
            ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
                sentUtc.AddMinutes(-2), perFolderCap: 100, includeBodies: true, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
            foreach ((string label, string query) in new[] { ("french", "\u00E9cole"), ("french", "lecole"), ("english", "Brien"), ("english", "OBrien") })
            {
                ComMailBrief item = sweep.Items.First(mail => mail.Subject == mails[label].Subject && mail.FolderKind == "inbox");
                bool? said = FreshMerge.MatchesWords(item, SearchWords.Parse(query, "query"), SearchIn.Everywhere);
                _output.WriteLine($"{query} of the {label} mail as Outlook gives it: {Said(said)}");
                if (said != null)
                {
                    problems.Add($"the check of new mail says {Said(said)} of {query} in the {label} mail, and only the index can say");
                }
            }

            Stopwatch waited = Stopwatch.StartNew();
            while (Find("classe", indexOnly: true) != "french" || Find("meeting", indexOnly: true) != "english")
            {
                Assert.True(waited.Elapsed.TotalSeconds < IndexWaitSeconds, $"after {IndexWaitSeconds} s the index does not hold both mails of this test");
                Thread.Sleep(TimeSpan.FromSeconds(IndexPollSeconds));
            }

            AskBoth("in the index", indexOnly: true);
            AskBoth("later", indexOnly: false);

            // Not measured before: whether a French mail is found by the word written without its apostrophe.
            _output.WriteLine($"lecole in the index: [{Find("lecole", indexOnly: true)}]");
        }
        finally
        {
            _fixture.CleanUpHub(entryIds);
        }

        _fixture.AssertHubClean(_output.WriteLine);
        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));

        WireMail InLanguage(string label, string language, string text) => new(label, _fixture.TaggedSubject("searchwords " + label))
        {
            Html = "<html lang=\"" + language + "\"><head></head><body><p>" + text + "</p></body></html>",
        };

        string Find(string query, bool indexOnly)
        {
            HashSet<string?> subjects = Service.SearchWhenReady(Request(query, indexOnly)).Hits.Select(hit => hit.Subject).ToHashSet();
            return string.Join(" ", mails.Where(mail => subjects.Contains(mail.Value.Subject)).Select(mail => mail.Key));
        }

        void AskBoth(string when, bool indexOnly)
        {
            foreach ((string query, string expected) in BehindAnApostrophe)
            {
                Stopwatch clock = Stopwatch.StartNew();
                string found = Find(query, indexOnly);
                string line = $"{(found == expected ? "ok  " : "DIFF")} {when}, {query}: expected=[{expected}] found=[{found}] in {clock.Elapsed.TotalSeconds:F1} s";
                _output.WriteLine(line);
                if (found != expected)
                {
                    problems.Add(line);
                }
            }
        }
    }

    /// <summary>What the check of new mail says of a mail, for the output.</summary>
    private static string Said(bool? matches) => matches?.ToString() ?? "only the index can say";

    /// <summary>
    /// What the check of new mail reads beside the subject and the text. Until it was asserted here nothing had shown that
    /// Outlook answers the call at all: an answer it refuses left every field empty, and the mail was then no match.
    /// </summary>
    private void AssertItsFieldsWereRead(ComMailBrief item, bool hasAnotherFrom)
    {
        ComSearchFields read = item.SearchFields ?? throw new InvalidOperationException("the sweep read the mail without the fields a search looks in");
        _output.WriteLine(
            $"read of the new mail: {read.SenderNames.Count} sender name(s), {read.SenderAddresses.Count} address(es), {read.RecipientNames.Count} recipient(s), "
            + $"{read.RecipientAddresses.Count} address(es), {read.Others.Count} other text(s); complete: recipients={read.RecipientsComplete} "
            + $"attachments={read.AttachmentsComplete} others={read.OthersComplete}; addresses known: sender={read.SenderAddressesKnown} "
            + $"recipients={read.RecipientAddressesKnown}");
        Assert.NotEmpty(read.SenderNames);
        Assert.Contains(read.SenderAddresses, address => string.Equals(address, Hub, StringComparison.OrdinalIgnoreCase));
        Assert.NotEmpty(read.RecipientNames);
        Assert.Contains(read.RecipientAddresses, address => string.Equals(address, Hub, StringComparison.OrdinalIgnoreCase));
        Assert.Contains("quarterplan.txt", read.Others);
        Assert.Contains(Category, read.Others);
        Assert.Contains(ToDoTitle, read.Others);
        Assert.Equal((true, true, true), (read.RecipientsComplete, read.AttachmentsComplete, read.OthersComplete));

        // Without these two the mail holds up every search with from, to or words that does not find it.
        Assert.Equal((true, true), (read.SenderAddressesKnown, read.RecipientAddressesKnown));
        if (hasAnotherFrom)
        {
            Assert.Contains(FromName, read.SenderNames);
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "GeneratedPopulation")]
    public void AsManyWordsAsWeLetThrough_TheIndexTakes()
    {
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string largest = LiveLatencyTarget.Measure(_fixture.Settings).Largest;
        string scope = LiveIndexScopes.Require(index, largest).StorePrefix;
        int most = 0;
        List<string> refusedByTheIndex = new();
        foreach (int count in new[] { 1, 2, 4, 8, 12, 16, 24, 32, 40, 48, 64, 80, 96, 128 })
        {
            string words = string.Join(" ", Enumerable.Range(0, count).Select(i => "w" + i.ToString(CultureInfo.InvariantCulture)));

            // Words of letters, which are asked in one language, and the widest there is: two filters whose every word has a mark.
            string letters = string.Join(" ", Enumerable.Range(0, count).Select(i => "word" + (char)('a' + (i % 26)) + (char)('a' + (i / 26))));
            string marked = string.Join(" ", Enumerable.Range(0, count).Select(i => "w" + i.ToString(CultureInfo.InvariantCulture) + ".example"));
            foreach ((string label, IndexQuery query) in new[]
            {
                ("query", new IndexQuery { Scope = scope, Words = SearchWords.Parse(words, "query"), Top = 25 }),
                ("from", new IndexQuery { Scope = scope, Sender = SearchWords.Parse(words, "from"), Top = 25 }),
                ("subject", new IndexQuery { Scope = scope, Words = SearchWords.Parse(words, "query"), SearchIn = SearchIn.SubjectOnly, Top = 25 }),
                ("query, all letters", new IndexQuery { Scope = scope, Words = SearchWords.Parse(letters, "query"), Top = 25 }),
                ("from and as many in to, with marks",
                    new IndexQuery { Scope = scope, Sender = SearchWords.Parse(marked, "from"), Recipient = SearchWords.Parse(marked, "to"), Top = 25 }),
                ("query, as one of so many hundred letters", new IndexQuery { Scope = scope, Words = SearchWords.Parse(new string('q', count * 100), "query"), Top = 25 }),
            })
            {
                Stopwatch clock = Stopwatch.StartNew();
                string result;
                try
                {
                    result = index.Search(query).Hits.Count + " hit(s)";
                    most = label == "query" ? count : most;
                }
                catch (ArgumentException)
                {
                    result = "refused by OutlookAI, which counts the words before it asks";
                }
                catch (Exception ex) when (ex is not OutOfMemoryException)
                {
                    result = ex.GetType().Name + " " + ex.Message;
                    refusedByTheIndex.Add($"{count} word(s) in {label}");
                }

                _output.WriteLine($"{count} word(s) in {label}: {result} in {clock.ElapsedMilliseconds} ms");
            }
        }

        Assert.True(refusedByTheIndex.Count == 0, "the index did not take: " + string.Join(", ", refusedByTheIndex));
        Assert.True(most >= 32, "the longest query the index answered has " + most + " words");
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Requires", "GeneratedPopulation")]
    public void ReadingWhatASearchLooksIn_CostsLittlePerNewMail()
    {
        // The new-mail check runs with every search and reads names, addresses and attachment names of each mail
        // beside its body. Timed over far more mail than a search meets: everything the hub's four folders hold.
        (int Items, int NotWhole, long Ms) Sweep(bool everything)
        {
            Stopwatch clock = Stopwatch.StartNew();
            ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
                new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc), MailService.SweepPerFolderCap, includeBodies: everything, onlyStore: new(LiveIds.StoreIdOf(_fixture.VerifySession, Hub)));
            int notWhole = sweep.Items.Count(mail => mail.SearchFields is { } fields
                && !(fields.OthersComplete && fields.AttachmentsComplete && fields.SenderAddressesKnown
                    && ((fields.RecipientsComplete && fields.RecipientAddressesKnown) || fields.RecipientNames.Count > OutlookComSession.MostRecipientsRead)));
            return (sweep.Items.Count, notWhole, clock.ElapsedMilliseconds);
        }

        Sweep(everything: true);
        (int items, _, long bare) = Sweep(everything: false);
        (int read, int notRead, long whole) = Sweep(everything: true);
        double perMail = (whole - bare) / (double)Math.Max(1, read);
        _output.WriteLine($"{read} mail(s): {bare} ms without body and fields, {whole} ms with them, {perMail:F1} ms a mail more");
        Assert.Equal(items, read);

        // A mail that is not read whole holds up every search that does not find it, until the index has it.
        Assert.True(notRead == 0, $"{notRead} of {read} mail(s) were not read whole");
        Assert.True(perMail < 50, $"the body and the fields of one mail take {perMail:F1} ms");
    }

    private void Filter(ComMailBrief item, string subject, string text, bool expected, List<string> problems, bool from)
    {
        SearchWords words = SearchWords.Parse(text, from ? "from" : "to")!;
        bool? inOutlook = from ? FreshMerge.MatchesSender(item, words) : FreshMerge.MatchesRecipient(item, words);
        SearchRequest request = Request(string.Empty, indexOnly: true);
        request.From = from ? text : null;
        request.To = from ? null : text;
        bool inIndex = Service.SearchWhenReady(request).Hits.Any(hit => hit.Subject == subject);
        string line = $"{(from ? "from" : "to")} filter, {(expected ? "the hub" : "somebody else")}: expected={expected} outlook={Said(inOutlook)} index={inIndex}";
        _output.WriteLine(line);
        if (inOutlook != expected || inIndex != expected)
        {
            problems.Add(line);
        }
    }

    private (int Mails, int Attachments) InTheIndex(string query, string subject, SearchIn searchIn = SearchIn.Everywhere)
    {
        SearchRequest request = Request(query, indexOnly: true);
        request.SearchIn = searchIn;
        IReadOnlyList<HitSummary> hits = Service.SearchWhenReady(request).Hits;
        return (hits.Count(hit => !hit.IsAttachmentHit && hit.Subject == subject), hits.Count(hit => hit.IsAttachmentHit));
    }

    /// <summary>
    /// Every query carries the run's marker, which stands in the subject and in the attachment, so only this mail can answer, and
    /// no other mail's text is logged.
    /// </summary>
    private SearchRequest Request(string query, bool indexOnly) => new()
    {
        Query = Marker + " " + query,
        StoreId = LiveIds.StoreId(Service, Hub),
        IndexOnly = indexOnly,
        Top = MailService.SearchTopCap,
        SnippetChars = 0,
    };

    /// <summary>Until the index holds the mail and what is inside its attachment.</summary>
    private void WaitForTheIndex(string subject)
    {
        Stopwatch waited = Stopwatch.StartNew();
        while (true)
        {
            (int mails, _) = InTheIndex("robinwood", subject);
            (_, int attachments) = InTheIndex("kingfisher", subject);
            (int labelled, _) = InTheIndex(Category, subject);
            if (mails > 0 && attachments > 0 && labelled > 0)
            {
                _output.WriteLine($"the index holds the mail and its attachment after {waited.Elapsed.TotalSeconds:F0} s");
                return;
            }

            Assert.True(
                waited.Elapsed.TotalSeconds < IndexWaitSeconds,
                $"after {IndexWaitSeconds} s the index holds {mails} mail(s), {labelled} of them with its category, and {attachments} attachment(s) of this test");
            Thread.Sleep(TimeSpan.FromSeconds(IndexPollSeconds));
        }
    }
}
