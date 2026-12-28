using System.Data.OleDb;
using System.Diagnostics;
using System.Globalization;
using System.Net;
using System.Runtime.InteropServices;
using System.Text.RegularExpressions;
using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One statement Windows Search logged: when, by which process, and its text.</summary>
internal sealed record LoggedQuery(string At, string Process, string Text)
{
    /// <summary>The queries in the guest helper's trace, in the order they were logged. Pure.</summary>
    public static IReadOnlyList<LoggedQuery> Read(IEnumerable<string> lines)
    {
        var found = new List<LoggedQuery>();
        foreach (string line in lines)
        {
            Match text = Regex.Match(line, "<Data Name=\"QueryText\">(.*?)</Data>", RegexOptions.Singleline | RegexOptions.CultureInvariant);
            if (text.Success)
            {
                found.Add(new LoggedQuery(
                    Regex.Match(line, "SystemTime=\"([^\"]*)\"", RegexOptions.CultureInvariant).Groups[1].Value,
                    Regex.Match(line, "ProcessID=\"([^\"]*)\"", RegexOptions.CultureInvariant).Groups[1].Value,
                    WebUtility.HtmlDecode(text.Groups[1].Value)));
            }
        }

        return found;
    }

    /// <summary>The words part of a statement of Outlook's: what stands between the folder and the clause on mails of other folders. Pure.</summary>
    public string? Words()
    {
        Match m = Regex.Match(Text, @"\(Directory='(?:[^']|'')*'\) AND (.*?)(?: AND NOT \(CONTAINS\(A\d+, '""NNOLKNotInCurrentFolder""', 1033\)\))?$",
            RegexOptions.Singleline | RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);
        return m.Success ? m.Groups[1].Value.Trim() : null;
    }

    /// <summary>The properties a statement of Outlook's looks in. Pure.</summary>
    public string Properties() => Regex.Match(Text, @"WITH \((.*?)\) AS #G0", RegexOptions.Singleline | RegexOptions.CultureInvariant).Groups[1].Value;
}

/// <summary>
/// The small cases of question 260 that the long measurements rest on, and what a search has to ask: Outlook's own
/// statements for file names, addresses and other words with marks in them, the same asked through our own client and
/// timed on the large mailbox, and ways to count that work, with how soon the count agrees after a mail came, moved or went.
/// </summary>
public sealed partial class LiveSearchTruthMeasurementTests
{
    /// <summary>The properties Outlook's box looks in that have a name of their own; the rest are sharing, voice mail and an attachment's extension.</summary>
    private const string BoxProperties =
        "System.Subject, System.Message.FromName, System.Message.FromAddress, System.Message.SenderName, System.Message.SenderAddress, System.Message.BccName, "
        + "System.Message.CcName, System.Message.ToName, System.Message.AttachmentContents, System.Message.ToAddress, System.Message.CcAddress, System.Message.BccAddress, "
        + "System.Search.Contents, System.Message.AttachmentNames, System.Keywords, System.Calendar.Location, System.Message.ToDoTitle";

    private const string LargeStore = "Corpus A";

    private static readonly string[] MarkedQueries =
    {
        "zebrafinch.txt", "zebrafinch.tx", "\"zebrafinch.txt\"", "notes.txt", "zebrafinch.docx", "zebrafinch@example.com", "\"zebrafinch@example.com\"",
        "zebrafinch@exam", "other@example.com", "example.com", "someone@zebrafinch.example.com", "zebra-finch", "\"zebra-finch\"", "zebrafinch_part", "zebrafinch2026",
        "https://example.com/zebrafinch/page", "zebrafinch/walnut", "zebrafinch,walnut", "zebrafinch;walnut", "(zebrafinch)", "zebrafinch+walnut", "zebrafinch&walnut",
        "zebrafinch's", "zebrafinch:walnut", "zebrafinch#1", "C#", "C++", "28-12-2026", "2026-12-28", "28/12/2026", "1.234,56", "12:30", "-walnut", "*finch", "zeb*finch",
        "a", "the", "zebrafinch and walnut", "zebrafinch or walnut", "zebrafinch not walnut", "zebrafinch AND walnut", "zebrafinch OR walnut", "z\u00E9brafinch", "m\u00FCller",
        "from:zebrafinch@example.com", "from:\"Zebrafinch Person\"", "to:zebrafinch", "subject:zebrafinch.txt", "attachment:zebrafinch.txt", "zebrafinch walnut.txt",
    };

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void Q5_WhatOutlookAsksForNamesAndAddresses_AndWhatItCosts()
    {
        ReportMachine();
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = LiveIndexScopes.Require(index, Hub).StorePrefix;
        try
        {
            List<WireMail> mails = BoxMails();
            Submit(mails);
            WaitForSubjects(scope, mails.Count, TimeSpan.FromMinutes(6));
            Thread.Sleep(5_000);
            Dictionary<string, string> labels = LabelsByUrl(scope, mails);
            Say("Q5 mails indexed " + labels.Count + " of " + mails.Count);

            Phase("Outlook's statements", () => OutlooksStatements(scope, mails, labels, MarkedQueries));
            Phase("Outlook's whole statement through our client", () => WholeStatement(scope));
            StoreScopeInfo? large = LiveIndexScopes.Find(index, LargeStore);
            Phase("what it costs", () => Costs(large?.StorePrefix ?? scope));
        }
        finally
        {
            Sweep();
        }
    }

    /// <summary>Every query typed into the box under one trace, a statement of our own between them as the divider; then each compared.</summary>
    private void OutlooksStatements(string scope, IReadOnlyList<WireMail> mails, Dictionary<string, string> labels, IReadOnlyList<string> queries)
    {
        var shown = new List<HashSet<string>>();
        Say("Q5 trace start: " + SearchServiceRequests.Ask("trace-start"));
        for (int i = 0; i < queries.Count; i++)
        {
            IndexAsks.Urls(scope, "CONTAINS(System.Subject, '\"qdivider" + i.ToString("000", CultureInfo.InvariantCulture) + "\"')");
            BoxReading box = OutlookAsks.Box(Hub, queries[i], 0, settleMs: 1500);
            shown.Add(box.Subjects.Select(s => LabelOf(s, mails)).ToHashSet(StringComparer.Ordinal));
            if (box.Error != null)
            {
                Say("Q5 [" + queries[i] + "] box " + box.Error);
            }
        }

        Say("Q5 trace stop: " + SearchServiceRequests.Ask("trace-stop", 900));
        string trace = Path.Combine(SearchServiceRequests.Folder, "trace.txt");
        IReadOnlyList<LoggedQuery> logged = File.Exists(trace) ? LoggedQuery.Read(File.ReadLines(trace)) : Array.Empty<LoggedQuery>();
        Say("Q5 statements logged: " + logged.Count + ", by processes " + string.Join(" ", logged.Select(l => l.Process).Distinct()) + "; dividers seen " + logged.Count(l => l.Text.Contains("qdivider", StringComparison.Ordinal)));
        foreach (string properties in logged.Select(l => l.Properties()).Where(p => p.Length > 0).Distinct())
        {
            Say("Q5 properties looked in: " + properties);
        }

        for (int i = 0; i < queries.Count; i++)
        {
            string query = queries[i];
            List<string> asked = Between(logged, i).Where(l => !l.Text.StartsWith("SELECT WorkID ", StringComparison.Ordinal)).Select(l => l.Words() ?? "UNREAD " + l.Text).Distinct().ToList();
            Say("Q5 [" + query + "] box " + shown[i].Count + ": " + List(shown[i]));
            foreach (string words in asked)
            {
                Say("Q5 [" + query + "]   Outlook asked: " + words);
            }

            foreach (string words in asked.Where(w => w.Contains("#G0", StringComparison.Ordinal)))
            {
                Compare(query, "Outlook's words, the 17 named properties", InGroup(scope, words), shown[i], labels);
                foreach (string language in Languages)
                {
                    Compare(query, "Outlook's words, " + LanguageName(language), InGroup(scope, words.Replace(", 8192)", language + ")", StringComparison.Ordinal)), shown[i], labels);
                }

                Compare(query, "Outlook's words, every property", "SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "' AND "
                    + words.Replace("#G0", "*", StringComparison.Ordinal), shown[i], labels);
            }

            if (!Regex.IsMatch(query, "^\\w+:[^/]", RegexOptions.CultureInvariant) || char.IsDigit(query[0]))
            {
                Compare(query, "our rule, the 17 named properties", InGroup(scope, SearchBoxRule.Condition(query, "#G0")), shown[i], labels);
                Compare(query, "our rule, every property", "SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "' AND " + SearchBoxRule.Condition(query, "*"), shown[i], labels);
            }

            Halves(scope, query, labels);
        }
    }

    private static readonly string[] Languages = { string.Empty, ", 1033", ", 1043", ", 1031", ", 8192", ", 0", ", 127" };

    private static string LanguageName(string language) => language.Length == 0 ? "no language" : "language" + language[1..];

    /// <summary>
    /// A word with marks, asked as typed in one piece, as our rule's pieces, and cut at every mark: whether the one piece finds
    /// a mail the pieces do not, in each language. Outlook asks for both halves, and only this tells whether ours needs both.
    /// </summary>
    private void Halves(string scope, string query, Dictionary<string, string> labels)
    {
        bool quoted = query.Length > 2 && query[0] == '"' && query[^1] == '"';
        string typed = quoted ? query[1..^1] : query;
        if (Regex.IsMatch(typed, "^\\w+$|\\s|^-|^\\w+:[^/0-9]|\"", RegexOptions.CultureInvariant))
        {
            return;
        }

        string whole = "CONTAINS(#G0, '\"" + IndexAsks.Quote(typed) + (quoted ? string.Empty : "*") + "\"')";
        string cut = SearchBoxRule.Condition(quoted ? "\"" + Regex.Replace(typed, "[^\\w]+", " ") + "\"" : Regex.Replace(typed, "[^\\w]+", " "), "#G0");
        foreach (string language in Languages)
        {
            HashSet<string>? Found(string condition)
            {
                try
                {
                    return IndexAsks.Rows(InGroup(scope, condition.Replace("\"')", "\"'" + language + ")", StringComparison.Ordinal)))
                        .Select(r => LabelOfUrl(IndexAsks.Text(r, "System.ItemUrl"), labels)).Where(l => l != "OTHER").ToHashSet(StringComparer.Ordinal);
                }
                catch (Exception ex) when (ex is OleDbException or InvalidOperationException or COMException)
                {
                    Say("Q5 [" + query + "]   halves, " + LanguageName(language) + ": ERROR 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " for " + condition);
                    return null;
                }
            }

            HashSet<string>? one = Found(whole), pieces = Found(SearchBoxRule.Condition(query, "#G0")), all = Found(cut);
            if (one != null && pieces != null && all != null)
            {
                Say("Q5 [" + query + "]   halves, " + LanguageName(language) + ": as typed " + one.Count + ", our pieces " + pieces.Count + ", cut at every mark " + all.Count
                    + "; as typed adds to our pieces " + List(one.Except(pieces).ToList()) + "; to every mark cut " + List(one.Except(all).ToList()) + "; every mark cut adds to our pieces " + List(all.Except(pieces).ToList()));
            }
        }
    }

    /// <summary>What was logged after one divider and before the next, our own statements left out.</summary>
    private static IEnumerable<LoggedQuery> Between(IReadOnlyList<LoggedQuery> logged, int divider)
    {
        bool inside = false;
        foreach (LoggedQuery one in logged)
        {
            Match m = Regex.Match(one.Text, "qdivider(\\d{3})", RegexOptions.CultureInvariant);
            if (m.Success)
            {
                inside = int.Parse(m.Groups[1].Value, CultureInfo.InvariantCulture) == divider;
            }
            else if (inside)
            {
                yield return one;
            }
        }
    }

    private static string InGroup(string scope, string words) =>
        "SELECT System.ItemUrl FROM SystemIndex WHERE WITH (" + BoxProperties + ") AS #G0 SCOPE='" + IndexAsks.Quote(scope) + "' AND " + words;

    private void Compare(string query, string name, string sql, HashSet<string> shown, Dictionary<string, string> labels)
    {
        string answer;
        try
        {
            HashSet<string> found = IndexAsks.Rows(sql).Select(r => LabelOfUrl(IndexAsks.Text(r, "System.ItemUrl"), labels)).ToHashSet(StringComparer.Ordinal);
            found.Remove("OTHER");
            List<string> missing = shown.Where(s => s != "OTHER" && !found.Contains(s)).ToList();
            List<string> beyond = found.Where(s => !shown.Contains(s)).ToList();
            answer = missing.Count == 0 && beyond.Count == 0 ? "SAME" : (missing.Count == 0 ? "contains the box" : "MISSES " + List(missing))
                + (beyond.Count == 0 ? string.Empty : "; beyond the box: " + List(beyond));
        }
        catch (Exception ex) when (ex is OleDbException or InvalidOperationException or COMException)
        {
            answer = "ERROR 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message;
        }

        Say("Q5 [" + query + "]   " + name + ": " + answer);
    }

    /// <summary>Whether our client may send Outlook's statement whole, with the properties that have no name, and what its last clause leaves out.</summary>
    private void WholeStatement(string scope)
    {
        string setUp = "SET PROPERTYNAME '00020328-0000-0000-C000-000000000046' PROPID 14083 AS A7;SET PROPERTYNAME '00020328-0000-0000-C000-000000000046' PROPID 3754 AS A8;";
        string from = "SELECT System.ItemUrl FROM SystemIndex WHERE ";
        string within = "SCOPE='" + IndexAsks.Quote(scope) + "' AND ";
        foreach ((string name, string sql) in new[]
        {
            ("with an attachment's extension by number", setUp + from + "WITH (" + BoxProperties + ", A7) AS #G0 " + within + "CONTAINS(#G0, '\"zebrafinch*\"', 8192)"),
            ("and the clause on other folders", setUp + from + "WITH (" + BoxProperties + ", A7) AS #G0 " + within + "CONTAINS(#G0, '\"zebrafinch*\"', 8192) AND NOT (CONTAINS(A8, '\"NNOLKNotInCurrentFolder\"', 1033))"),
            ("rows that clause would leave out", setUp + from + within + "CONTAINS(A8, '\"NNOLKNotInCurrentFolder\"', 1033)"),
            ("the 17 named properties, language 8192", from + "WITH (" + BoxProperties + ") AS #G0 " + within + "CONTAINS(#G0, '\"zebrafinch*\"', 8192)"),
            ("the 17 named properties, no language", from + "WITH (" + BoxProperties + ") AS #G0 " + within + "CONTAINS(#G0, '\"zebrafinch*\"')"),
            ("every property, language 8192", from + within + "CONTAINS(*, '\"zebrafinch*\"', 8192)"),
            ("the folder alone, as Outlook asks", from + "WITH (" + BoxProperties + ") AS #G0 (Directory='" + IndexAsks.Quote(scope) + "/0/Inbox/') AND CONTAINS(#G0, '\"zebrafinch*\"', 8192)"),
        })
        {
            Say("Q5 statement, " + name + ": " + Timed(sql));
        }
    }

    /// <summary>Time of one statement and what it gave, or its error.</summary>
    private static string Timed(string sql)
    {
        var clock = Stopwatch.StartNew();
        try
        {
            int rows = IndexAsks.Rows(sql, 200_000).Count;
            return rows + " rows in " + clock.ElapsedMilliseconds + " ms";
        }
        catch (Exception ex) when (ex is OleDbException or InvalidOperationException or COMException)
        {
            return "ERROR 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture) + " " + ex.Message + " in " + clock.ElapsedMilliseconds + " ms";
        }
    }

    /// <summary>The statement OutlookAI sends for a page of results, over the large mailbox, with each way of asking for the words in it.</summary>
    private void Costs(string scope)
    {
        IReadOnlyList<IReadOnlyDictionary<string, object?>> sample = IndexAsks.Rows(
            "SELECT TOP 400 System.Subject, System.Message.FromAddress, System.Message.AttachmentNames FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "' AND System.Message.MessageClass IS NOT NULL", 400);
        string First(string column, Func<string, bool> fits) =>
            sample.SelectMany(r => r.TryGetValue(column, out object? v) ? v is string[] many ? many : new[] { v as string ?? string.Empty } : Array.Empty<string>()).FirstOrDefault(fits) ?? string.Empty;
        string subject = First("System.Subject", s => Regex.IsMatch(s, "\\d{4,}"));
        string number = Regex.Match(subject, "\\d{4,}").Value;
        string address = First("System.Message.FromAddress", a => a.Contains('@', StringComparison.Ordinal));
        string file = First("System.Message.AttachmentNames", f => f.Contains('.', StringComparison.Ordinal));
        Say("Q5 the large mailbox: a number " + number + ", an address " + address + ", a file " + (file.Length == 0 ? "(none)" : file));
        string page = WsSqlBuilder.Build(new IndexQuery { Scope = scope, Top = 26 });
        int order = page.IndexOf(" ORDER BY ", StringComparison.Ordinal);
        int where = page.IndexOf(" WHERE ", StringComparison.Ordinal) + " WHERE ".Length;
        foreach (string query in new[] { "invoice", "invoice firewall", "invoice firewall outage", "inv", "i", number, address, file.Length == 0 ? "notes.txt" : file, "zebrafinch" }.Where(q => q.Length > 0))
        {
            string[] words = query.Split(' ');
            string today = string.Join(" AND ", words.Select(w => "(CONTAINS(System.Subject, '\"" + IndexAsks.Quote(w) + "\"') OR CONTAINS(System.Search.Contents, '\"" + IndexAsks.Quote(w) + "\"'))"));
            foreach ((string name, string group, string condition) in new[]
            {
                ("today: subject or text, whole words", string.Empty, today),
                ("every property, word beginnings", string.Empty, SearchBoxRule.Condition(query, "*")),
                ("Outlook's 17 named properties, word beginnings", "WITH (" + BoxProperties + ") AS #G0 ", SearchBoxRule.Condition(query, "#G0")),
            })
            {
                string sql = page[..where] + group + page[where..order] + " AND " + condition + page[order..];
                var times = new List<double>();
                string outcome = string.Empty;
                for (int round = 0; round < 7; round++)
                {
                    var clock = Stopwatch.StartNew();
                    outcome = Timed(sql);
                    times.Add(clock.Elapsed.TotalMilliseconds);
                }

                List<double> sorted = times.Skip(1).Order().ToList();
                Say("Q5 cost [" + query + "] " + name + ": first " + times[0].ToString("0", CultureInfo.InvariantCulture) + " ms, then middle " + sorted[sorted.Count / 2].ToString("0", CultureInfo.InvariantCulture)
                    + " and slowest " + sorted[^1].ToString("0", CultureInfo.InvariantCulture) + " ms; " + outcome[..Math.Min(outcome.Length, 160)]);
            }
        }
    }

    private static readonly string[] NumberQueries =
    {
        "1.234,56", "1.234", "234", "\"1.234,56\"", "3.5", "3,5", "192.0.2.10", "192.0", "v1.2.3", "1.2.3", "28-12-2026", "\"28-12-2026\"", "2026-12-28", "28/12/2026", "12:30",
        "+31 20 1234567", "C#", "O'Brien", "\"O'Brien\"", "OBrien", "45%", "\u20AC50", "50", "4711-0815", "\"4711-0815\"", "#hashtag", "\"zebra-finch\"", "\"zebrafinch.txt\"",
        "\"zebrafinch@example.com\"", "zebra-finch", "12:30 sharp", "\"zebrafinch\"", "zebrafinch.txt", "zebrafinch@example.com", "https://example.com/zebrafinch/page", "zebrafinch#1",
    };

    /// <summary>Numbers, dates and other words with marks in the MAIL, each beside a mail that holds only the pieces.</summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void Q8_NumbersDatesAndPhrasesInTheBox()
    {
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        Say("Q8 the languages here: user " + CultureInfo.CurrentCulture.Name + " " + CultureInfo.CurrentCulture.LCID + ", windows in " + CultureInfo.CurrentUICulture.Name + ", system " + CultureInfo.InstalledUICulture.Name
            + ", keyboard preload " + Convert.ToString(Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Keyboard Layout\Preload", "1", null), CultureInfo.InvariantCulture)
            + ", languages " + string.Join(" ", Microsoft.Win32.Registry.GetValue(@"HKEY_CURRENT_USER\Control Panel\International\User Profile", "Languages", null) as string[] ?? Array.Empty<string>()));
        try
        {
            List<WireMail> mails = BoxMails();
            foreach ((string label, string text) in new[]
            {
                ("amount", "in total 1.234,56 now"), ("amountpieces", "first 1 then 234 then 56"), ("rate", "a rate of 3.5 points"), ("ratecomma", "a rate of 3,5 points"), ("ratepieces", "3 and 5"),
                ("host", "host 192.0.2.10 is up"), ("version", "build v1.2.3 is out"), ("date", "on 28-12-2026 we met"), ("datepieces", "28 people, 12 rooms, year 2026"), ("dateiso", "on 2026-12-28 we met"),
                ("dateslash", "on 28/12/2026 we met"), ("time", "at 12:30 sharp"), ("timepieces", "12 chairs, 30 tables"), ("phone", "call +31 20 1234567"), ("csharp", "written in C# today"),
                ("name", "then O'Brien called"), ("namejoined", "then OBrien called"), ("percent", "about 45% less"), ("euro", "it costs \u20AC50 now"), ("order", "order 4711-0815 left"),
                ("orderpieces", "4711 left and 0815 stayed"), ("tag", "a #hashtag here"),
            })
            {
                mails.Add(new WireMail(label, LiveOutlookTestMailer.TaggedSubject(_marker, label)) { Text = text });
            }

            Submit(mails);
            WaitForSubjects(scope, mails.Count, TimeSpan.FromMinutes(6));
            Thread.Sleep(5_000);
            Dictionary<string, string> labels = LabelsByUrl(scope, mails);
            Say("Q8 mails indexed " + labels.Count + " of " + mails.Count);
            Phase("numbers, dates and phrases", () => OutlooksStatements(scope, mails, labels, NumberQueries));
            Phase("rows the clause on other folders leaves out", () =>
            {
                List<string> left = IndexAsks.Rows("SET PROPERTYNAME '00020328-0000-0000-C000-000000000046' PROPID 3754 AS A8;SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope)
                    + "' AND CONTAINS(A8, '\"NNOLKNotInCurrentFolder\"', 1033)").Select(r => IndexAsks.Text(r, "System.ItemUrl")).ToList();
                int all = IndexAsks.Rows("SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "'").Count(r => IndexAsks.Text(r, "System.ItemUrl").Contains("/at=", StringComparison.Ordinal));
                Say("Q8 rows the clause on other folders leaves out: " + left.Count + ", of them attachments " + left.Count(u => u.Contains("/at=", StringComparison.Ordinal)) + "; attachments in the mailbox " + all);
            });
        }
        finally
        {
            Sweep();
        }
    }

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void Q6_ACountThatWorks_AndHowSoonItAgrees()
    {
        ReportMachine();
        IndexSearchService index = IndexSearchService.CreateDefault(out _);
        string scope = LiveIndexScopes.Require(index, Hub).StorePrefix;
        string root = scope[..(scope.IndexOf('}', StringComparison.Ordinal) + 2)];
        var watch = new StateWatch(Hub, scope, Say);
        try
        {
            Phase("ways to count", () => WaysToCount(scope, root));
            Phase("rest", watch.Settle);
            Dictionary<string, List<double>> lags = new(StringComparer.Ordinal);
            string drafts = LiveIds.FolderId(_fixture.Service, Hub, "Drafts");
            for (int round = 1; round <= 16; round++)
            {
                int count = round % 4 == 0 ? 20 : 1;
                string label = "round" + round.ToString(CultureInfo.InvariantCulture);
                string many = count == 1 ? "one mail" : count + " mails";
                Phase(many, () =>
                {
                    int want = watch.LastOutlook + count;
                    Submit(Batch(label, count));
                    watch.Watch(many + " arrive", TimeSpan.FromMinutes(3), (i, o, c) => o >= want && watch.Even, everyMs: 250);
                    Note(lags, many + " arrived", watch);
                    List<string> ids = OutlookAsks.Marked(Hub, 6, _marker).Where(m => m.Label.StartsWith(label, StringComparison.Ordinal)).Select(m => m.Id).ToList();
                    Assert.Equal(count, ids.Count);

                    Changed(watch, lags, many + " moved to another folder", () => Assert.All(_fixture.Service.MoveMail(ids, drafts).Items, m => Assert.True(m.Ok, m.Error)));
                    ids = OutlookAsks.Marked(Hub, 16, _marker).Where(m => m.Label.StartsWith(label, StringComparison.Ordinal)).Select(m => m.Id).ToList();
                    Assert.Equal(count, ids.Count);
                    Changed(watch, lags, many + " deleted, into Deleted Items", () => Delete(ids, count));
                    Changed(watch, lags, many + " deleted for good", () => LiveOutlookTestMailer.DeleteTaggedArtifacts(Hub, _marker, new[] { 3 }));
                });
            }

            foreach (KeyValuePair<string, List<double>> lag in lags)
            {
                Say("Q6 the counts agreed again after: " + lag.Key + " " + string.Join(", ", lag.Value.Select(v => v < 0 ? "NOT within the budget" : v.ToString("0.0", CultureInfo.InvariantCulture) + " s")));
            }
        }
        finally
        {
            Sweep();
        }
    }

    /// <summary>Makes a change while the watch already reads, so that the moment Outlook's own count moves is seen.</summary>
    private static void Changed(StateWatch watch, Dictionary<string, List<double>> lags, string what, Action change)
    {
        watch.Watch("before: " + what, TimeSpan.FromSeconds(1), everyMs: 250);
        var clock = Stopwatch.StartNew();
        change();
        double made = clock.Elapsed.TotalSeconds;
        watch.Watch(what + " (the change itself took " + made.ToString("0.0", CultureInfo.InvariantCulture) + " s)", TimeSpan.FromMinutes(3), (i, o, c) => watch.Even, everyMs: 250);
        List<double> into = lags.TryGetValue(what, out List<double>? known) ? known : lags[what] = new List<double>();
        into.Add(watch.Even ? clock.Elapsed.TotalSeconds - made : -1);
    }

    private static void Note(Dictionary<string, List<double>> lags, string what, StateWatch watch)
    {
        List<double> into = lags.TryGetValue(what, out List<double>? known) ? known : lags[what] = new List<double>();
        into.Add(watch.CaughtUpAfter ?? -1);
    }

    private void WaysToCount(string scope, string root)
    {
        foreach ((string place, string over) in new[] { ("the hub", scope), ("the whole mail of the user", root) })
        {
            IReadOnlyDictionary<string, int>? truth = null;
            foreach ((string name, Func<string, IReadOnlyDictionary<string, int>> count) in IndexAsks.CountWays)
            {
                var times = new List<long>();
                var outcomes = new Dictionary<string, int>(StringComparer.Ordinal);
                int rounds = place != "the hub" && name.StartsWith("one row", StringComparison.Ordinal) ? 1 : name.StartsWith("ADODB, server", StringComparison.Ordinal) ? 100 : 5;
                for (int round = 0; round < rounds; round++)
                {
                    string outcome;
                    var clock = Stopwatch.StartNew();
                    try
                    {
                        IReadOnlyDictionary<string, int> counts = count(over);
                        truth ??= counts;
                        bool same = counts.Count == truth.Count && counts.All(c => truth.TryGetValue(c.Key, out int n) && n == c.Value);
                        outcome = counts.Count + " folders, " + counts.Values.Sum() + " mails" + (same ? ", the same in every folder" : ", NOT the same");
                    }
                    catch (Exception ex) when (ex is not Xunit.Sdk.XunitException)
                    {
                        string at = string.Join(" < ", (ex.StackTrace ?? string.Empty).Split('\n').Take(3).Select(l => l.Trim()));
                        outcome = "ERROR " + ex.GetType().Name + " 0x" + ex.HResult.ToString("X8", CultureInfo.InvariantCulture)
                            + (ex is OleDbException ole ? " (0x" + ole.ErrorCode.ToString("X8", CultureInfo.InvariantCulture) + ")" : string.Empty) + " " + ex.Message + " " + at;
                    }

                    times.Add(clock.ElapsedMilliseconds);
                    outcomes[outcome] = outcomes.TryGetValue(outcome, out int seen) ? seen + 1 : 1;
                }

                Say("Q6 count over " + place + " | " + name + ": " + string.Join(" || ", outcomes.Select(o => o.Value + " times " + o.Key)) + " | ms first " + times[0] + ", then middle "
                    + times.Skip(1).Order().Skip(Math.Max(0, (times.Count - 1) / 2)).FirstOrDefault() + ", slowest " + times.Skip(1).DefaultIfEmpty().Max());
            }
        }
    }

    /// <summary>
    /// How long the queue can stand still behind one mail, which is what tells slow from stuck: the process that reads a
    /// mail's text, and then the one that fetches mails from Outlook, frozen as a reader that hangs would be - once, and
    /// then every new one - while ordinary mails wait behind it; and the index on a disk that is full.
    /// </summary>
    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    public void Q7_HowLongOneMailCanHoldTheIndex()
    {
        _cutoffMinutes = 75;
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        var watch = new StateWatch(Hub, scope, Say);
        string words = string.Concat(Enumerable.Range(0, 400_000).Select(n => "word" + (n * 7919 % 1_000_003).ToString(CultureInfo.InvariantCulture) + " "));
        void Held(string name, string verb, int minutes)
        {
            Phase(name, () =>
            {
                watch.Watch("before: " + name, TimeSpan.FromSeconds(3));
                int want = watch.LastOutlook + 6;
                Say("Q7 " + verb + ": " + SearchServiceRequests.Ask(verb));
                Submit(new[] { new WireMail("large" + verb, LiveOutlookTestMailer.TaggedSubject(_marker, "large" + verb)) { Text = "large", Attachments = new[] { ("large.txt", words) } } });
                Submit(Batch("behind" + verb, 5));
                watch.Watch(name, TimeSpan.FromMinutes(minutes), (i, o, c) => o >= want && watch.Even && c.Status == "IDLE");
                Say("Q7 let go: " + SearchServiceRequests.Ask("hang-off"));
                watch.Watch("after: " + name, TimeSpan.FromMinutes(5), (i, o, c) => o >= want && watch.Even && c.Status == "IDLE");
                Say("Q7 the large mail's own words in the index: " + Hits(scope, "System.Search.Contents", "word7919", false));
            });
        }

        try
        {
            Phase("rest", watch.Settle);
            Held("the reader of a mail's text frozen once", "hang-filter-once", 10);
            Held("every reader of a mail's text frozen", "hang-filter", 25);
            Held("the fetcher of mails frozen once", "hang-protocol-once", 10);
            Held("every fetcher of mails frozen", "hang-protocol", 15);
            Phase("a full disk", () =>
            {
                watch.Watch("before: a full disk", TimeSpan.FromSeconds(3));
                int want = watch.LastOutlook + 5;
                Say("Q7 " + SearchServiceRequests.Ask("fill-disk"));
                Submit(Batch("diskfull", 5));
                watch.Watch("five mails on a full disk", TimeSpan.FromMinutes(4), (i, o, c) => o >= want && watch.Even);
                Say("Q7 " + SearchServiceRequests.Ask("free-disk"));
                watch.Watch("room on the disk again", TimeSpan.FromMinutes(6), (i, o, c) => o >= want && watch.Even && c.Status == "IDLE");
            });
        }
        finally
        {
            Say("Q7 let go: " + SearchServiceRequests.Ask("hang-off"));
            Sweep();
        }
    }
}

/// <summary>
/// The rule that turns words typed into Outlook's search box into the index's own SQL, as far as it is measured: what
/// stands in quotes is one phrase of whole words; everything else is cut at white space and at marks, and every piece
/// has to begin a word somewhere in the mail.
/// </summary>
internal static class SearchBoxRule
{
    /// <summary>The condition for <paramref name="query"/> over <paramref name="column"/>: <c>*</c> or a group's name. Pure.</summary>
    public static string Condition(string query, string column)
    {
        var parts = new List<string>();
        foreach (Match m in Regex.Matches(query, "\"([^\"]*)\"|[^\\s\"]+", RegexOptions.CultureInvariant))
        {
            if (m.Groups[1].Success)
            {
                // A phrase keeps its order and loses its marks: the hyphen of "zebra-finch" left in found zebrafinch too.
                string phrase = string.Join(" ", Pieces(m.Groups[1].Value));
                if (phrase.Length > 0)
                {
                    parts.Add("\"" + phrase + "\"");
                }

                continue;
            }

            parts.AddRange(Pieces(m.Value).Select(p => "\"" + p + "*\""));
        }

        return parts.Count == 0
            ? "CONTAINS(" + column + ", '\"qnothingtoask\"')"
            : string.Join(" AND ", parts.Select(p => "CONTAINS(" + column + ", '" + p.Replace("'", "''", StringComparison.Ordinal) + "')"));
    }

    /// <summary>What a mark cuts <paramref name="text"/> into; a number keeps the points and commas between its digits, as Outlook's own statement did. Pure.</summary>
    private static IEnumerable<string> Pieces(string text) =>
        Regex.Matches(text, @"(?<![\p{L}\p{M}\p{N}_.,])\p{Nd}+(?:[.,]\p{Nd}+)+(?![.,]?[\p{L}\p{M}\p{N}_])|[\p{L}\p{M}\p{N}_]+", RegexOptions.CultureInvariant).Select(p => p.Value);
}
