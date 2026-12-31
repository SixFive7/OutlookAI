// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>One line of the indexer's own log that carries a failure: the mail it names, by the end of its id, and the code.</summary>
internal sealed record GatherLine(string Folder, string IdEnd, bool Attachment, string Code)
{
    /// <summary>The line's address and the first code in it that is a failure, or null when it names no mail or no failure. Pure.</summary>
    public static GatherLine? Read(string line)
    {
        string[] cells = line.Split('\t');
        string? code = cells.Skip(4).FirstOrDefault(c => c.Length == 8 && c[0] is '8' or 'c' && c.All(char.IsAsciiHexDigit));
        return code != null && cells.Length > 2 && MapiItemUrl.TryParse(cells[2], out MapiItemUrl? url) && url!.TryDecodeEntryId(out DecodedEntryId? id)
            ? new GatherLine(cells[2][..(cells[2].LastIndexOf('/') + 1)], id!.EntryIdHex[^8..], url.IsAttachment, code)
            : null;
    }
}

/// <summary>
/// A mail that is not in the index at all, as Windows leaves one out when its mail fetcher crashes: whether asking for its
/// address brings it back, how long that takes, and what one that was asked for beside others does to the counts.
/// </summary>
public sealed partial class LiveSearchTruthMeasurementTests
{
    /// <summary>The indexer's log, which an ordinary program may list; whether it may read it is part of the measurement.</summary>
    private const string GatherLogs = @"C:\ProgramData\Microsoft\Search\Data\Applications\Windows\GatherLogs\SystemIndex";

    private readonly List<double> _backAfter = new();
    private readonly Dictionary<string, bool> _askedAsLogged = new(StringComparer.Ordinal);
    private bool _loggedNext;
    private int _asked;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void QM_AMailMissingAltogether_AndWhatBringsItBack()
    {
        if (!Wanted())
        {
            return;
        }

        _cutoffMinutes = 46;
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        var watch = new StateWatch(Hub, scope, Say);
        bool moved = false;
        int missing = 0;
        try
        {
            Phase("the price of a third language number", () => PriceOfAThirdNumber(scope));
            Phase("rest", watch.Settle);
            for (int n = 1; n <= 9 && missing < 16 && _clock.Elapsed.TotalMinutes < 31; n++)
            {
                string stem = "qm" + n.ToString(CultureInfo.InvariantCulture);
                Phase(stem + ": the fetcher of mails crashes again and again", () =>
                {
                    List<IndexedMail> damaged = Crashes(scope, watch, stem);
                    List<IndexedMail> gone = damaged.Where(m => m.Url == null).ToList();
                    missing += gone.Count;
                    Say("QM " + stem + ": " + gone.Count + " mails missing altogether, " + (damaged.Count - gone.Count) + " there with something of them missing");
                    InTheLog(damaged);
                    if (damaged.Count == 0)
                    {
                        return;
                    }

                    // Every other one is left alone meanwhile, so that what comes back by itself is told from what was asked for.
                    List<IndexedMail> ordered = damaged.OrderBy(m => m.Url != null).ThenBy(m => m.Label, StringComparer.Ordinal).ToList();
                    AskAgain(scope, watch, ordered.Where((_, i) => i % 2 == 0).ToList(), ordered.Where((_, i) => i % 2 == 1).ToList());
                    List<IndexedMail> left = Held(scope).Where(m => m.Lacks != null).ToList();
                    if (!moved && left.Exists(m => m.Url == null))
                    {
                        moved = true;
                        Phase("a missing mail is moved", () => MoveThereAndBack(scope, watch, left.First(m => m.Url == null)));
                        left = Held(scope).Where(m => m.Lacks != null).ToList();
                    }

                    if (left.Count > 0)
                    {
                        AskAgain(scope, watch, left, Array.Empty<IndexedMail>());
                    }

                    OtherWays(scope);
                });
            }

            Phase("many addresses at once", () => ManyAtOnce(scope, watch));
            SayHeld(scope, "at the end");
            Say("QM asked for " + _asked + " mails by address, " + _backAfter.Count + " came back" + (_backAfter.Count == 0 ? string.Empty
                : "; seconds: " + string.Join(" ", _backAfter.OrderBy(s => s).Select(s => s.ToString("0.0", CultureInfo.InvariantCulture)))));
        }
        finally
        {
            Say("QM let go: " + SearchServiceRequests.Ask("hang-off"));
            Sweep();
        }
    }

    /// <summary>What it costs over all mail to ask a number in three languages where two are asked, twice over and turn about.</summary>
    private static readonly string[][] LanguageNumbers = { new[] { ", 1033", string.Empty }, new[] { ", 1033", string.Empty, ", 0" } };

    private void PriceOfAThirdNumber(string scope)
    {
        string large = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), LargeStore).StorePrefix;
        string all = scope[..(scope.IndexOf('}', StringComparison.Ordinal) + 2)];
        for (int round = 1; round <= 2; round++)
        {
            foreach (string text in new[] { "3.5", "1.234,56" })
            {
                foreach (string[] numbers in LanguageNumbers)
                {
                    string condition = "(" + string.Join(" OR ", numbers.Select(n => "CONTAINS(#G0, '\"" + text + "*\"'" + n + ")")) + ")";
                    foreach ((string where, string root) in new[] { ("the large mailbox", large), ("all mail", all) })
                    {
                        Say("QM price, round " + round + " [" + text + "] with " + string.Join(" or ", numbers.Select(n => n.Length == 0 ? "no number" : n[2..])) + ", " + where + ": " + Cost(root, "WITH (" + BoxProperties + ") AS #G0 ", condition));
                    }
                }
            }
        }
    }

    /// <summary>Twelve mails, one with a long attachment that keeps the fetcher at work, while the helper ends one fetcher after another; then every mail that lacks something.</summary>
    private List<IndexedMail> Crashes(string scope, StateWatch watch, string stem)
    {
        watch.Watch("before " + stem, TimeSpan.FromSeconds(1));
        int want = watch.LastOutlook + 12;
        Say("QM " + SearchServiceRequests.Ask("end-protocol-often"));
        string words = string.Concat(Enumerable.Range(0, 300_000).Select(n => "word" + (n * 7919 % 1_000_003).ToString(CultureInfo.InvariantCulture) + " "));
        Submit(new[] { Told(stem + "large", words) });
        for (int wave = 0; wave < 11; wave += 4)
        {
            Submit(Enumerable.Range(wave, Math.Min(4, 11 - wave)).Select(n => Told(stem + (char)('a' + n), "a few words ")).ToList());
            Thread.Sleep(1500);
        }

        UntilDone(watch, stem + ": the fetcher of mails crashes again and again", want);
        Say("QM what was done: " + SearchServiceRequests.Ask("hang-off"));
        Say("QM " + stem + " the count says: Inbox in Outlook " + watch.LastOutlook + ", in the index " + watch.LastIndex);
        return SayHeld(scope, stem + " after").Where(m => m.Lacks != null).ToList();
    }

    /// <summary>
    /// Asks Windows to read the address of each of <paramref name="asked"/> again and times the call and the return; one
    /// that is not back in 75 seconds is watched for five minutes. A mail with no entry has two addresses, the one the index
    /// would give it and the one the indexer's log writes: every other one is asked for by the second, and one that is not
    /// back after three minutes by the other of the two. <paramref name="leftAlone"/> is watched beside them.
    /// </summary>
    private void AskAgain(string scope, StateWatch watch, IReadOnlyList<IndexedMail> asked, IReadOnlyList<IndexedMail> leftAlone)
    {
        string sibling = InTheInbox(Held(scope));
        _asked += asked.Count;
        var clock = Stopwatch.StartNew();
        void Ask(IndexedMail mail, bool asLogged)
        {
            string form = mail.Url != null ? "its own" : asLogged ? "as the log writes it" : "as the index would give it";
            string address = mail.Url ?? (asLogged ? mail.AddressAsLogged(sibling) : mail.AddressBeside(sibling));
            var one = Stopwatch.StartNew();
            string answer = Again(address);
            Say("QM asked for the address of " + mail.Name + ", " + form + ", which lacks " + mail.Lacks + ": " + answer + " in " + one.ElapsedMilliseconds + " ms, the catalog opened for it");
        }

        List<IndexedMail> gone = asked.Where(m => m.Url == null).ToList();
        foreach (IndexedMail mail in asked)
        {
            Ask(mail, _loggedNext);
            _loggedNext ^= mail.Url == null;
            _askedAsLogged[mail.Label] = mail.Url == null && !_loggedNext;
        }

        bool swapped = false;
        var back = new HashSet<string>(StringComparer.Ordinal);
        bool Whole(IndexedMail mail) => back.Contains(mail.Label);
        while (clock.Elapsed.TotalSeconds < (asked.All(Whole) ? 75 : 300) && !(asked.All(Whole) && (leftAlone.Count == 0 || leftAlone.All(Whole))))
        {
            Thread.Sleep(1000);
            if (!swapped && clock.Elapsed.TotalSeconds > 180)
            {
                swapped = true;
                foreach (IndexedMail mail in gone.Where(m => !Whole(m)))
                {
                    Ask(mail, !_askedAsLogged[mail.Label]);
                }
            }

            Dictionary<string, IndexedMail> now = Held(scope).ToDictionary(m => m.Label, StringComparer.Ordinal);
            double seconds = clock.Elapsed.TotalSeconds;
            foreach (IndexedMail mail in asked.Concat(leftAlone).Where(m => !Whole(m) && now.TryGetValue(m.Label, out IndexedMail? n) && n.Lacks == null))
            {
                back.Add(mail.Label);
                bool wasAsked = asked.Contains(mail);
                if (wasAsked)
                {
                    _backAfter.Add(seconds);
                }

                Say("QM " + mail.Name + " is whole again after " + seconds.ToString("0.0", CultureInfo.InvariantCulture) + " s, " + (!wasAsked ? "NOT asked for" : "asked for" + (mail.Url != null ? string.Empty : _askedAsLogged[mail.Label] ? " as the log writes it" : " as the index would give it") + (swapped ? ", then the other way" : string.Empty)));
            }
        }

        Say("QM the address asked for: whole again " + asked.Count(Whole) + " of " + asked.Count + " (lacking " + string.Join("; ", asked.Select(m => m.Lacks).Distinct()) + "); left alone meanwhile: whole again "
            + leftAlone.Count(Whole) + " of " + leftAlone.Count + "; watched for " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");
        foreach (IndexedMail mail in asked.Where(m => !Whole(m)))
        {
            Say("QM   " + mail.Name + " did NOT come back in " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");
        }

        watch.Watch("after the addresses", TimeSpan.FromSeconds(1));
    }

    /// <summary>One missing mail moved to Drafts, as move_unreadable_mail moves one to its own folder, and back to the Inbox: the words and both folders' counts at each place.</summary>
    private void MoveThereAndBack(string scope, StateWatch watch, IndexedMail mail)
    {
        foreach (string folder in new[] { "Drafts", "Inbox" })
        {
            string id = Held(scope).First(m => m.Label == mail.Label).Id;
            var clock = Stopwatch.StartNew();
            string answer = string.Join(", ", _fixture.Service.MoveMail(new[] { id }, LiveIds.FolderId(_fixture.Service, Hub, folder)).Items.Select(i => i.Ok ? "moved" : i.Error));
            IndexedMail now;
            do
            {
                Thread.Sleep(1000);
                now = Held(scope).First(m => m.Label == mail.Label);
            }
            while ((now.Lacks != null || !now.Url!.Contains("/" + folder + "/", StringComparison.OrdinalIgnoreCase)) && clock.Elapsed.TotalSeconds < 120);
            Say("QM " + mail.Name + " moved to " + folder + ": " + answer + " | " + (now.Lacks == null ? "whole" : "lacks " + now.Lacks) + " after " + clock.Elapsed.TotalSeconds.ToString("0.0", CultureInfo.InvariantCulture)
                + " s, in the index under " + (now.Url == null ? "nothing" : MapiItemUrl.TryParse(now.Url, out MapiItemUrl? url) ? string.Join("/", url!.FolderSegments) : "?"));
            watch.Watch("after the move to " + folder, TimeSpan.FromSeconds(1));
        }
    }

    /// <summary>What is still not whole: told as a new mail to the indexer, then the service restarted.</summary>
    private void OtherWays(string scope)
    {
        foreach ((string name, Func<IndexedMail, string, string> attempt) in new (string, Func<IndexedMail, string, string>)[]
        {
            ("the indexer told of a new mail", (m, sibling) => CatalogAsks.Notify(0, m.Url ?? m.AddressBeside(sibling))),
            ("the service restarted", (_, _) => SearchServiceRequests.Ask("stop") + ", " + SearchServiceRequests.Ask("start")),
        })
        {
            List<IndexedMail> held = Held(scope), left = held.Where(m => m.Lacks != null).ToList();
            if (left.Count == 0)
            {
                return;
            }

            var clock = Stopwatch.StartNew();
            string answer = attempt(left[0], InTheInbox(held));
            bool whole = false;
            while (!whole && clock.Elapsed.TotalSeconds < 75)
            {
                Thread.Sleep(1000);
                whole = Held(scope).First(m => m.Label == left[0].Label).Lacks == null;
            }

            Say("QM " + name + ", for " + left[0].Name + ", which lacks " + left[0].Lacks + ": " + answer + " | " + (whole ? "whole again" : "NOT whole") + " after " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");
        }
    }

    /// <summary>Fifty addresses asked for one after another, the catalog opened once: what the calls cost, and whether mails that were in the index leave it meanwhile.</summary>
    private void ManyAtOnce(string scope, StateWatch watch)
    {
        List<string> urls = Held(scope).Where(m => m.Url != null).Select(m => m.Url!).Take(50).ToList();
        var answers = new HashSet<string>(StringComparer.Ordinal);
        var clock = Stopwatch.StartNew();
        List<long> each = CatalogAsks.With(c => urls.Select(url =>
        {
            var one = Stopwatch.StartNew();
            answers.Add(CatalogAsks.Code(c.ReindexMatchingURLs(url + "*")));
            return one.ElapsedMilliseconds;
        }).ToList());
        Say("QM " + urls.Count + " addresses asked for one after another, the catalog opened once: " + clock.ElapsedMilliseconds + " ms; one call " + each.Min() + " to " + each.Max() + " ms; answers " + string.Join(", ", answers));
        int fewest = int.MaxValue, fewestWords = int.MaxValue;
        for (int n = 0; n < 60; n++)
        {
            List<IndexedMail> held = Held(scope);
            fewest = Math.Min(fewest, held.Count(m => m.Url != null));
            fewestWords = Math.Min(fewestWords, held.Count(m => m.Lacks == null));
            Thread.Sleep(500);
        }

        Say("QM while they were read again: of " + Held(scope).Count + " mails never fewer than " + fewest + " in the index and " + fewestWords + " whole");
        UntilDone(watch, "after fifty addresses", 0);
    }

    /// <summary>What the indexer's own log says of these mails, read as an ordinary program reads it.</summary>
    private void InTheLog(IReadOnlyList<IndexedMail> damaged)
    {
        var lines = new List<GatherLine>();
        foreach (string file in Directory.GetFiles(GatherLogs, "*.gthr").OrderByDescending(File.GetLastWriteTimeUtc).Take(2))
        {
            try
            {
                using var stream = new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete);
                using var reader = new StreamReader(stream, Encoding.Unicode, true);
                lines.AddRange(reader.ReadToEnd().Split('\n').Select(GatherLine.Read).OfType<GatherLine>());
            }
            catch (Exception ex) when (ex is UnauthorizedAccessException or IOException)
            {
                Say("QM the indexer's log, asked by an ordinary program: refused, " + CatalogAsks.Code(ex.HResult));
                return;
            }
        }

        foreach (IndexedMail mail in damaged)
        {
            string[] named = lines.Where(l => mail.Id.EndsWith(l.IdEnd, StringComparison.OrdinalIgnoreCase)).Select(l => l.Code + (l.Attachment ? " at its attachment" : string.Empty)).ToArray();
            Say("QM the indexer's log, read by an ordinary program, on " + mail.Name + ", which lacks " + mail.Lacks + ": " + (named.Length == 0 ? "not named" : string.Join(", ", named)));
        }
    }

    private static string Again(string address) => CatalogAsks.With(c => CatalogAsks.Code(c.ReindexMatchingURLs(address + "*")));
}
