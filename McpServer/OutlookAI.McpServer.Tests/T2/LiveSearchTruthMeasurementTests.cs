using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.Win32;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Testbed.SearchScope;
using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// What the search of question 260 rests on, measured on the indexed test guest (2026-12-26): whether Windows' HTML reader
/// glues words on a clean machine, what Outlook's own search box shows against what the index's SQL returns, how Windows
/// Search reports its state, and how index entries of mails that are gone come about and go away. The results and what
/// they mean are in <c>Docs/research/q260-search-truth/README.md</c>.
/// <para>
/// A measurement: it writes its readings and asserts only that it measured. Its mails are made two ways: raw, handed to
/// the guest's loopback sink and fetched by Outlook over POP3 as mail from outside is (<see cref="SinkInjector"/>), and as
/// drafts through the tested mailer. Every one carries the tag and the run's marker and is deleted at the end.
/// </para>
/// </summary>
[Collection(LiveCollections.Phase3)]
[Trait("Category", "Live")]
public sealed class LiveSearchTruthMeasurementTests
{
    private readonly LivePhase3Fixture _fixture;
    private readonly ITestOutputHelper _output;
    private readonly string _marker = LiveRunMarker.ForFixture("s1truth");
    private readonly Stopwatch _clock = Stopwatch.StartNew();

    public LiveSearchTruthMeasurementTests(LivePhase3Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    /// <summary>One HTML fragment and what has to be found in it; {0} and {1} are its two words, unique to mail and route.</summary>
    private sealed record GlueCase(string Name, string Html, params string[] GluedForms);

    private static readonly GlueCase[] GlueCases =
    {
        new("control: plain words", "<p>{0} plain {1}</p>"),
        new("link, address ends in a letter", "<p>see <a href=\"https://example.com/abc\">{0} {1}</a> end</p>", "abc{0}", "comabc{0}"),
        new("link, address is a bare host", "<p>see <a href=\"https://example.com\">{0} {1}</a> end</p>", "com{0}"),
        new("link, address ends in a slash", "<p>see <a href=\"https://example.com/abc/\">{0} {1}</a> end</p>", "abc{0}"),
        new("link, address ends in a digit", "<p>see <a href=\"https://example.com/abc7\">{0} {1}</a> end</p>", "abc7{0}"),
        new("link, address ends in .html", "<p>see <a href=\"https://example.com/abc.html\">{0} {1}</a> end</p>", "html{0}"),
        new("link, address with a query", "<p>see <a href=\"https://example.com/abc?id=xyz\">{0} {1}</a> end</p>", "xyz{0}"),
        new("link to a mail address", "<p>see <a href=\"mailto:help@example.com\">{0} {1}</a> end</p>", "com{0}"),
        new("link, a space before its text", "<p>see <a href=\"https://example.com/abc\"> {0} {1}</a> end</p>", "abc{0}"),
        new("link, its text in a span", "<p>see <a href=\"https://example.com/abc\"><span>{0}</span></a> {1}</p>", "abc{0}"),
        new("word right after a link", "<p><a href=\"https://example.com/abc\">click</a>{0} {1}</p>", "click{0}"),
        new("image with alt text, then the word", "<p><img src=\"https://example.com/logo.png\" alt=\"logo\">{0} {1}</p>", "logo{0}", "png{0}"),
        new("image without alt text, then the word", "<p><img src=\"https://example.com/logo.png\">{0} {1}</p>", "png{0}"),
        new("embedded image, then the word", "<p><img src=\"cid:image001.png@01DC0000.00000000\">{0} {1}</p>", "png{0}", "00000000{0}"),
        new("new paragraph, no white space", "<p>first</p><p>{0}</p><p>{1}</p>", "first{0}", "{0}{1}"),
        new("new paragraph, a line break between", "<p>first</p>\r\n<p>{0}</p>\r\n<p>{1}</p>", "first{0}", "{0}{1}"),
        new("new div, no white space", "<div>first</div><div>{0}</div><div>{1}</div>", "first{0}", "{0}{1}"),
        new("line break tag, no white space", "first<br>{0}<br>{1}", "first{0}", "{0}{1}"),
        new("table cells, no white space", "<table><tr><td>first</td><td>{0}</td></tr><tr><td>{1}</td></tr></table>", "first{0}", "{0}{1}"),
        new("list items, no white space", "<ul><li>first</li><li>{0}</li><li>{1}</li></ul>", "first{0}", "{0}{1}"),
        new("heading, then text", "<h1>first</h1>{0}<h2>{1}</h2>", "first{0}", "{0}{1}"),
    };

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void Q1_GluedWords_OnThisMachine()
    {
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        try
        {
            var expected = new List<(string Route, GlueCase Case, string One, string Two, string Subject, string Control)>();
            var wire = new List<WireMail>();
            foreach (string route in new[] { "received", "draft" })
            {
                for (int i = 0; i < GlueCases.Length; i++)
                {
                    string stem = "q" + route[0] + (char)('a' + (i / 26)) + (char)('a' + (i % 26));
                    string one = stem + "wordone";
                    string two = stem + "wordtwo";
                    string control = stem + "control";
                    string label = stem + "subject";
                    string html = "<html><body><p>" + control + " here</p>"
                        + string.Format(CultureInfo.InvariantCulture, GlueCases[i].Html, one, two) + "</body></html>";
                    string subject = LiveOutlookTestMailer.TaggedSubject(_marker, label);
                    expected.Add((route, GlueCases[i], one, two, label, control));
                    if (route == "received")
                    {
                        wire.Add(new WireMail(label, subject) { Html = html });
                    }
                    else
                    {
                        string attachment = Path.Combine(Path.GetTempPath(), "q260-note.txt");
                        File.WriteAllText(attachment, "note");
                        string id = LiveOutlookTestMailer.SaveTaggedDraftWithAttachments(Hub, subject, "x", Array.Empty<string>());
                        LiveOutlookTestMailer.SetDraftHtmlBody(Hub, id, _marker, html);
                    }
                }
            }

            Submit(wire);
            WaitForContents(scope, expected.Select(e => e.Control).ToList(), TimeSpan.FromMinutes(8));

            int missed = 0;
            foreach (var e in expected)
            {
                bool control = Hits(scope, "System.Search.Contents", e.Control, false) > 0;
                var line = new List<string>();
                bool anyMiss = false;
                foreach ((string name, string word) in new[] { ("word 1", e.One), ("word 2", e.Two) })
                {
                    int whole = Hits(scope, "System.Search.Contents", word, false);
                    int star = Hits(scope, "*", word, true);
                    bool found = whole > 0;
                    anyMiss |= control && !found;
                    line.Add(name + " " + (found ? "FOUND" : "MISSED") + (star > 0 == found ? string.Empty : " (all properties, word beginning: " + star + ")"));
                }

                var glued = e.Case.GluedForms
                    .Select(f => string.Format(CultureInfo.InvariantCulture, f, e.One, e.Two))
                    .Where(f => Hits(scope, "System.Search.Contents", f, true) > 0).ToList();
                missed += anyMiss ? 1 : 0;
                Say("Q1 " + e.Route + " | " + e.Case.Name + " | " + (control ? string.Empty : "NOT INDEXED | ") + string.Join(" | ", line)
                    + " | glued form found: " + (glued.Count == 0 ? "-" : string.Join(", ", glued)) + " | the index's text: " + Summary(scope, e.Subject));
            }

            Say("Q1 mails with a missed word: " + missed + " of " + expected.Count);

            foreach (var e in expected.Where(e => e.Route == "received").Take(12))
            {
                BoxReading box = OutlookAsks.Box(Hub, e.One, 0);
                Say("Q1 box | " + e.Case.Name + " | word 1 shown " + box.Rows + " (list settled after " + box.SettledMs + " ms, view table "
                    + (box.TableRows?.ToString(CultureInfo.InvariantCulture) ?? "unread") + ") " + box.Error);
            }
        }
        finally
        {
            Sweep();
        }
    }

    /// <summary>The mails of question 2: one property each that a search box could look in.</summary>
    private List<WireMail> BoxMails()
    {
        WireMail Mail(string label, string? extraSubject = null) =>
            new(label, LiveOutlookTestMailer.TaggedSubject(_marker, label + (extraSubject == null ? string.Empty : " " + extraSubject))) { Text = "nothing special here" };
        return new List<WireMail>
        {
            Mail("subject", "zebrafinch report"),
            Mail("body") with { Text = "a zebrafinch sat here" },
            Mail("bodylonger") with { Text = "many zebrafinches sat here" },
            Mail("bodyinside") with { Text = "one xzebrafinch sat here" },
            Mail("bodycapitals") with { Text = "a ZEBRAFINCH sat here" },
            Mail("bodyaccent") with { Text = "a z\u00E9brafinch sat here" },
            Mail("bodyhyphen") with { Text = "a zebra-finch sat here" },
            Mail("bodyapart") with { Text = "a zebra finch sat here" },
            Mail("bodydigits") with { Text = "code zebrafinch2026 here" },
            Mail("bodyunderscore") with { Text = "code zebrafinch_part here" },
            Mail("bodydot") with { Text = "file zebrafinch.docx here" },
            Mail("fromname") with { FromName = "Zebrafinch Person", FromAddress = "other@example.com" },
            Mail("fromaddress") with { FromAddress = "zebrafinch@example.com" },
            Mail("fromdomain") with { FromAddress = "someone@zebrafinch.example.com" },
            Mail("toname") with { ToName = "Zebrafinch Person" },
            Mail("ccname") with { CcName = "Zebrafinch Person", CcAddress = "copy@example.com" },
            Mail("ccaddress") with { CcAddress = "zebrafinch@example.com" },
            Mail("attachname") with { Attachments = new[] { ("zebrafinch.txt", "other words") } },
            Mail("attachcontent") with { Attachments = new[] { ("notes.txt", "a zebrafinch in the attachment") } },
            Mail("linktext") with { Html = "<html><body><p>see <a href=\"https://example.com/abc\">zebrafinch</a> end</p></body></html>" },
            Mail("linkaddress") with { Html = "<html><body><p>see <a href=\"https://example.com/zebrafinch/page\">this</a> end</p></body></html>" },
            Mail("twowords") with { Text = "a zebrafinch near a walnut" },
            Mail("phrase") with { Text = "the zebrafinch walnut club" },
            Mail("reversed") with { Text = "the walnut zebrafinch club" },
            Mail("secondonly") with { Text = "only a walnut here" },
            Mail("secondlonger") with { Text = "a zebrafinch and many walnuts" },
            Mail("acrosssubject", "zebrafinch") with { Text = "a walnut in the body" },
            Mail("acrosssender") with { FromName = "Zebrafinch Person", Text = "a walnut in the body" },
            Mail("acrossattachment") with { Text = "a walnut in the body", Attachments = new[] { ("notes.txt", "a zebrafinch in the attachment") } },
            Mail("nothing"),
        };
    }

    private static readonly string[] BoxQueries =
    {
        "zebrafinch", "zebrafin", "zeb", "ZebraFinch", "z\u00E9brafinch", "rafinch", "\"zebrafinch\"", "\"zebrafin\"", "zebrafinch*",
        "zebra-finch", "zebra finch", "\"zebra finch\"", "zebrafinch.txt", "zebrafinch.docx", "zebrafinch@example.com", "zebrafinch2026", "zebrafinch_part",
        "zebrafinch walnut", "walnut zebrafinch", "zebrafinch wal", "zebrafin wal", "\"zebrafinch walnut\"", "\"zebrafinch wal\"",
        "zebrafinch person", "\"zebrafinch person\"", "the zebrafinch", "zebrafinch AND walnut", "zebrafinch OR walnut", "zebrafinch NOT walnut",
        "from:zebrafinch", "subject:zebrafinch", "to:zebrafinch",
    };

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void Q2_WhatTheSearchBoxShows_AgainstTheIndexsSql()
    {
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        try
        {
            List<WireMail> mails = BoxMails();
            Submit(mails);
            WaitForSubjects(scope, mails.Count, TimeSpan.FromMinutes(6));
            Thread.Sleep(15_000);
            Dictionary<string, string> labels = LabelsByUrl(scope, mails);
            Say("Q2 mails indexed " + labels.Count + " of " + mails.Count);
            foreach (string query in BoxQueries)
            {
                BoxReading box = OutlookAsks.Box(Hub, query, 0);
                HashSet<string> shown = box.Subjects.Select(s => LabelOf(s, mails)).ToHashSet(StringComparer.Ordinal);
                Say("Q2 [" + query + "] box " + box.Rows + " rows, " + box.SettledMs + " ms, view table "
                    + (box.TableRows?.ToString(CultureInfo.InvariantCulture) ?? "unread") + " " + box.Error + ": " + List(shown));
                foreach ((string name, string condition) in Conditions(query))
                {
                    string answer;
                    try
                    {
                        HashSet<string> found = IndexAsks.Urls(scope, condition).Select(u => LabelOfUrl(u, labels)).ToHashSet(StringComparer.Ordinal);
                        List<string> missing = shown.Where(s => !found.Contains(s)).Order(StringComparer.Ordinal).ToList();
                        List<string> beyond = found.Where(s => !shown.Contains(s)).Order(StringComparer.Ordinal).ToList();
                        answer = missing.Count == 0 && beyond.Count == 0 ? "SAME" : (missing.Count == 0 ? "contains the box" : "MISSES " + List(missing))
                            + (beyond.Count == 0 ? string.Empty : "; beyond the box: " + List(beyond));
                    }
                    catch (Exception ex) when (ex is System.Data.OleDb.OleDbException or InvalidOperationException or COMException)
                    {
                        answer = "ERROR 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture);
                    }

                    Say("Q2 [" + query + "]   " + name + ": " + answer);
                }
            }
        }
        finally
        {
            Sweep();
        }
    }

    /// <summary>The SQL a query of plain words can be turned into, from what OutlookAI asks today to the widest.</summary>
    private static IEnumerable<(string Name, string Condition)> Conditions(string query)
    {
        bool phrase = query.StartsWith('"');
        string plain = query.Replace("\"", string.Empty, StringComparison.Ordinal).Replace("*", string.Empty, StringComparison.Ordinal);
        if (plain.Contains(':', StringComparison.Ordinal) || plain.Contains(" OR ", StringComparison.Ordinal) || plain.Contains(" NOT ", StringComparison.Ordinal))
        {
            yield break;
        }

        string[] words = phrase ? new[] { plain } : plain.Replace(" AND ", " ", StringComparison.Ordinal).Split(' ', StringSplitOptions.RemoveEmptyEntries);
        string Each(string column, string star) => "(" + string.Join(" AND ", words.Select(w => "CONTAINS(" + column + ", '\"" + IndexAsks.Quote(w) + star + "\"')")) + ")";
        string Pair(string star) => "(" + string.Join(" AND ", words.Select(w =>
            "(CONTAINS(System.Subject, '\"" + IndexAsks.Quote(w) + star + "\"') OR CONTAINS(System.Search.Contents, '\"" + IndexAsks.Quote(w) + star + "\"'))")) + ")";
        yield return ("subject+contents, whole words", Pair(string.Empty));
        yield return ("subject+contents, beginnings", Pair("*"));
        yield return ("all properties, whole words", Each("*", string.Empty));
        yield return ("all properties, beginnings", Each("*", "*"));
        yield return ("contents, beginnings", Each("System.Search.Contents", "*"));
        yield return ("all properties, beginnings, mails only", Each("*", "*") + " AND System.Message.MessageClass IS NOT NULL");
        if (words.Length > 1)
        {
            yield return ("all properties, one CONTAINS", "CONTAINS(*, '" + string.Join(" AND ", words.Select(w => "\"" + IndexAsks.Quote(w) + "*\"")) + "')");
        }
    }

    private static string List(IEnumerable<string> labels)
    {
        List<string> all = labels.Order(StringComparer.Ordinal).ToList();
        return all.Count == 0 ? "(none)" : string.Join(" ", all);
    }

    private static string LabelOf(string subject, IReadOnlyList<WireMail> mails) =>
        mails.FirstOrDefault(m => string.Equals(m.Subject, subject, StringComparison.Ordinal))?.Label ?? "OTHER";

    private static string LabelOfUrl(string url, Dictionary<string, string> labels)
    {
        foreach (KeyValuePair<string, string> known in labels)
        {
            if (url.StartsWith(known.Key, StringComparison.OrdinalIgnoreCase))
            {
                return known.Value;
            }
        }

        return "OTHER";
    }

    private Dictionary<string, string> LabelsByUrl(string scope, IReadOnlyList<WireMail> mails)
    {
        var labels = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (IReadOnlyDictionary<string, object?> row in IndexAsks.Rows(
            "SELECT System.ItemUrl, System.Subject, System.Message.MessageClass FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope)
            + "' AND CONTAINS(System.Subject, '\"" + _marker + "\"')"))
        {
            string label = LabelOf(IndexAsks.Text(row, "System.Subject"), mails);
            if (IndexAsks.Text(row, "System.Message.MessageClass").Length > 0 && label != "OTHER")
            {
                labels[IndexAsks.Text(row, "System.ItemUrl")] = label;
            }
        }

        return labels;
    }

    private void Submit(IReadOnlyList<WireMail> mails)
    {
        Assert.NotNull(_fixture.Settings.MailSink);
        SinkInjector.Submit(_fixture.Settings.MailSink!, Hub, _marker, mails);
        Say("handed " + mails.Count + " raw mails to the sink");
        LiveOutlookTestMailer.RequestDelivery();
    }

    private void WaitForSubjects(string scope, int count, TimeSpan budget)
    {
        WaitUntil(budget, () => IndexAsks.Urls(scope, "CONTAINS(System.Subject, '\"" + _marker + "\"') AND System.Message.MessageClass IS NOT NULL").Count, count, "mails by subject");
    }

    private void WaitForContents(string scope, IReadOnlyList<string> controls, TimeSpan budget)
    {
        WaitUntil(budget, () => controls.Count(c => Hits(scope, "System.Search.Contents", c, false) > 0), controls.Count, "control words");
    }

    private void WaitUntil(TimeSpan budget, Func<int> read, int want, string what)
    {
        var clock = Stopwatch.StartNew();
        int last = -1;
        long nudged = 0;
        while (clock.Elapsed < budget)
        {
            int now = read();
            if (now != last)
            {
                Say(what + " in the index: " + now + " of " + want);
                last = now;
            }

            if (now >= want)
            {
                return;
            }

            if (clock.ElapsedMilliseconds - nudged > 20_000)
            {
                nudged = clock.ElapsedMilliseconds;
                LiveOutlookTestMailer.RequestDelivery();
            }

            Thread.Sleep(2000);
        }

        Say(what + ": gave up at " + last + " of " + want + " after " + budget.TotalMinutes.ToString("0", CultureInfo.InvariantCulture) + " minutes");
    }

    private static int Hits(string scope, string column, string word, bool beginning) =>
        IndexAsks.Urls(scope, "CONTAINS(" + column + ", '\"" + IndexAsks.Quote(word) + (beginning ? "*" : string.Empty) + "\"')").Count;

    private static string Summary(string scope, string subjectWord)
    {
        IReadOnlyDictionary<string, object?>? row = IndexAsks.Rows(
            "SELECT System.Search.AutoSummary FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "' AND CONTAINS(System.Subject, '\"" + subjectWord + "\"')", 5).FirstOrDefault();
        string text = row == null ? "(no row)" : IndexAsks.Text(row, "System.Search.AutoSummary");
        return "\"" + text.Replace("\r", "\\r", StringComparison.Ordinal).Replace("\n", "\\n", StringComparison.Ordinal) + "\"";
    }

    private void ReportMachine()
    {
        using RegistryKey? current = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\Microsoft\Windows NT\CurrentVersion");
        Say("Windows build " + current?.GetValue("CurrentBuild") + "." + current?.GetValue("UBR") + " " + current?.GetValue("DisplayVersion"));
        foreach (string file in new[] { "nlhtml.dll", "mssrch.dll", "tquery.dll", "mssph.dll", "mssvp.dll", "mssphtb.dll", "NaturalLanguage6.dll", "SearchIndexer.exe" })
        {
            string path = Path.Combine(Environment.SystemDirectory, file);
            Say("  " + file + " " + (File.Exists(path) ? FileVersionInfo.GetVersionInfo(path).FileVersion : "absent"));
        }

        foreach (string line in OutlookAsks.Stores())
        {
            Say("  " + line);
        }

        CatalogCounters now = CrawlScope.ReadCounters();
        Say("  catalog status " + now.Status + " paused " + now.PausedReason + " items " + now.NumberOfItems + " to index "
            + now.IncrementalCount + "/" + now.NotificationQueue + "/" + now.HighPriorityQueue + " indexer " + now.IndexerVersion);
    }

    private void Sweep()
    {
        int removed = LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, _marker, folderIds: LiveOutlookTestMailer.HubSweepFolderIdsWithArchive);
        Say("removed " + removed + " tagged items");
    }

    private void Say(string line) =>
        _output.WriteLine((_clock.ElapsedMilliseconds / 1000.0).ToString("000.0", CultureInfo.InvariantCulture) + " " + line);
}
