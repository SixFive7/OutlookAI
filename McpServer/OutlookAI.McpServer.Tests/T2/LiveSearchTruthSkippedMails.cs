// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Testbed.SearchScope;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// One of the run's mails as the index holds it: its own entry and its attachment's, and whether the words of each are
/// there. <see cref="End"/> is the attachment's last word, asked of a long one only.
/// </summary>
internal sealed record IndexedMail(string Label, string Id, string? Url, bool Text, string? AttachmentUrl, bool Start, bool? End)
{
    /// <summary>What the index lacks of the mail, or null when it has all of it. Pure.</summary>
    public string? Lacks
    {
        get
        {
            var lacks = new List<string>();
            if (Url == null)
            {
                lacks.Add("the mail's entry");
            }
            else if (!Text)
            {
                lacks.Add("the words of the mail");
            }

            if (AttachmentUrl == null)
            {
                lacks.Add("the attachment's entry");
            }
            else if (!Start)
            {
                lacks.Add("the words of the attachment");
            }
            else if (End == false)
            {
                lacks.Add("the last word of the attachment");
            }

            return lacks.Count == 0 ? null : string.Join(" and ", lacks);
        }
    }

    /// <summary>Label and the end of the mail's id, which tell one mail of the run from another.</summary>
    public string Name => Label + " (" + Id[^Math.Min(8, Id.Length)..] + ")";

    /// <summary>
    /// The address the index would give this mail, made after a mail beside it: the same folder, the same four marker
    /// bytes in front, then the mail's own id. Pure.
    /// </summary>
    public string AddressBeside(string sibling)
    {
        int cut = sibling.LastIndexOf('/') + 1;
        return sibling[..(cut + 4)] + EntryIdCodec.EncodeBytes(Convert.FromHexString(Id)[4..]);
    }

    /// <summary>
    /// The same address as the indexer's own log writes it: its first four bytes are the id's, zeros. The index of the test guest has zeros there too, so
    /// both ways gave one address in the run of 2026-12-29. Pure.
    /// </summary>
    public string AddressAsLogged(string sibling) => sibling[..(sibling.LastIndexOf('/') + 1)] + EntryIdCodec.EncodeBytes(Convert.FromHexString(Id));
}

/// <summary>Every property Windows knows by name, from its own property system.</summary>
internal static class WindowsProperties
{
    public static IReadOnlyList<string> Names()
    {
        Guid list = new("1F9FC1D0-C39B-4B26-817F-011967D3440E");
        Marshal.ThrowExceptionForHR(PSEnumeratePropertyDescriptions(0, ref list, out IPropertyDescriptionList all));
        Marshal.ThrowExceptionForHR(all.GetCount(out uint count));
        var names = new List<string>();
        Guid one = new("6F79D558-3E96-4549-A1D1-7D75D2288814");
        for (uint i = 0; i < count; i++)
        {
            if (all.GetAt(i, ref one, out IPropertyDescription property) >= 0 && property.GetCanonicalName(out IntPtr name) >= 0)
            {
                names.Add(Marshal.PtrToStringUni(name)!);
                Marshal.FreeCoTaskMem(name);
            }
        }

        return names.Distinct(StringComparer.OrdinalIgnoreCase).Order(StringComparer.Ordinal).ToList();
    }

    [DllImport("propsys.dll")]
    private static extern int PSEnumeratePropertyDescriptions(int filter, ref Guid iid, out IPropertyDescriptionList list);

    /// <summary>propsys.h, IPropertyDescriptionList.</summary>
    [ComImport]
    [Guid("1F9FC1D0-C39B-4B26-817F-011967D3440E")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyDescriptionList
    {
        [PreserveSig] int GetCount(out uint count);
        [PreserveSig] int GetAt(uint index, ref Guid iid, out IPropertyDescription property);
    }

    /// <summary>propsys.h, IPropertyDescription: its first two members.</summary>
    [ComImport]
    [Guid("6F79D558-3E96-4549-A1D1-7D75D2288814")]
    [InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    private interface IPropertyDescription
    {
        [PreserveSig] int GetPropertyKey(IntPtr key);
        [PreserveSig] int GetCanonicalName(out IntPtr name);
    }
}

/// <summary>
/// What Windows Search leaves out when something breaks while it reads a mail: which mails and which attachments, what
/// the index and Windows say about them, and what brings them back, the cheapest first.
/// </summary>
public sealed partial class LiveSearchTruthMeasurementTests
{
    private static readonly string[] BesideTheLarge = { "one", "two", "three", "four", "five" };

    /// <summary>Set by the round in which nothing is broken: whether the index holds the last word of so long an attachment at all.</summary>
    private bool _endIsRead = true;

    private int _nextCure;

    [Fact]
    [Trait("Requires", "SearchIndex")]
    [Trait("Requires", "Transport")]
    [Trait("Requires", "InteractiveDesktop")]
    public void Q9_WhatABrokenReaderLeavesOut_AndWhatBringsItBack()
    {
        if (!Wanted())
        {
            return;
        }

        _cutoffMinutes = 44;
        ReportMachine();
        string scope = LiveIndexScopes.Require(IndexSearchService.CreateDefault(out _), Hub).StorePrefix;
        var watch = new StateWatch(Hub, scope, Say);
        IndexedMail? whole = null;
        bool tracedAttachment = false, tracedMail = false;
        void Broken(string stem, string what, string? verb, bool closeOutlook = false) => Phase(stem + ": " + what, () =>
        {
            List<IndexedMail> now = Round(scope, watch, stem, what, verb, closeOutlook);
            if (whole == null && _endIsRead && now.Exists(m => m.End == false && m.Start))
            {
                _endIsRead = false;
                Say("Q9 the index holds no last word of so long an attachment, though nothing was broken; it is asked for no more");
                now = Held(scope);
            }

            whole ??= now.FirstOrDefault(m => m.Label.EndsWith("large", StringComparison.Ordinal) && m.Lacks == null);
            List<IndexedMail> damaged = now.Where(m => m.Lacks != null).ToList();
            IndexedMail? wordless = damaged.FirstOrDefault(m => m.AttachmentUrl != null && !m.Start);
            if (wordless != null && whole != null && !tracedAttachment)
            {
                tracedAttachment = true;
                Phase("what an attachment without its words shows", () => Traces(scope, wordless, whole));
            }

            if (damaged.Count > 0 && (!tracedMail || (wordless != null && _clock.Elapsed.TotalMinutes < 30)))
            {
                tracedMail = true;
                Phase("what Windows wrote down", WindowsOwnRecords);
            }

            Cure(scope, damaged);
        });

        try
        {
            Phase("rest", watch.Settle);
            Broken("qa", "nothing broken", null);
            // The everyday causes first, twice over; Outlook closed at once after mail came in, once.
            foreach (string pass in new[] { "b", "c" })
            {
                Broken("q" + pass + "a", "the reader of texts crashes at its work", "end-filter");
                Broken("q" + pass + "b", "the fetcher of mails crashes at its work", "end-protocol");
                Broken("q" + pass + "c", "the indexer and both its helpers end at their work, as when the power goes", "end-all");
                Broken("q" + pass + "d", "the service is stopped at its work, as when Windows shuts down", "end-service");
                if (pass == "b")
                {
                    Broken("qbe", "Outlook is closed as soon as the mails are in", null, closeOutlook: true);
                }
            }

            Broken("qda", "the reader of texts hangs", "hang-filter-once");
            Broken("qdb", "the fetcher of mails hangs", "hang-protocol-once");
            SayHeld(scope, "at the end");
        }
        finally
        {
            Say("Q9 let go: " + SearchServiceRequests.Ask("hang-off"));
            Sweep();
        }
    }

    /// <summary>
    /// Six mails, each with an attachment, the first of them long, while <paramref name="verb"/> breaks something; then,
    /// when Windows has said for 40 seconds that it is done, every mail of the run and what the index holds of it.
    /// </summary>
    private List<IndexedMail> Round(string scope, StateWatch watch, string stem, string what, string? verb, bool closeOutlook)
    {
        SayHeld(scope, stem + " before");
        watch.Watch("before: " + what, TimeSpan.FromSeconds(1));
        int want = watch.LastOutlook + 6;
        if (verb != null)
        {
            Say("Q9 " + verb + ": " + SearchServiceRequests.Ask(verb));
        }

        string words = string.Concat(Enumerable.Range(0, 1_200_000).Select(n => "word" + (n * 7919 % 1_000_003).ToString(CultureInfo.InvariantCulture) + " "));
        Submit(new[] { Told(stem + "large", words) });
        Submit(BesideTheLarge.Select(n => Told(stem + n, "a few words ")).ToList());
        if (closeOutlook)
        {
            watch.Watch("the mails come in", TimeSpan.FromSeconds(90), (i, o, c) => o >= want, everyMs: 200);
            Say("Q9 Outlook closed and started again: " + (LiveOutlookRestart.Restart(_fixture.Settings, "question 260's skipped mails", Say)?.Describe() ?? "IT STOOD ASIDE"));
        }

        UntilDone(watch, what, want);
        Say("Q9 what was done: " + SearchServiceRequests.Ask("hang-off"));
        Say("Q9 " + stem + " the count says: Inbox in Outlook " + watch.LastOutlook + ", in the index " + watch.LastIndex);
        return SayHeld(scope, stem + " after");
    }

    /// <summary>Until Outlook holds <paramref name="want"/> mails in the Inbox and Windows has said for 40 seconds that it has nothing to do.</summary>
    private static void UntilDone(StateWatch watch, string what, int want)
    {
        var clock = Stopwatch.StartNew();
        long doneSince = -1;
        watch.Watch(what, TimeSpan.FromMinutes(7), (i, o, c) =>
        {
            bool done = o >= want && c.Status == "IDLE" && c.Queue == "0/0/0";
            doneSince = !done ? -1 : doneSince < 0 ? clock.ElapsedMilliseconds : doneSince;
            return done && clock.ElapsedMilliseconds - doneSince > 40_000;
        });
    }

    /// <summary>A mail whose text and attachment hold words of their own: one in the text, one at each end of the attachment.</summary>
    private WireMail Told(string label, string words) => new(label, LiveOutlookTestMailer.TaggedSubject(_marker, label))
    {
        Text = "heldtext" + label + " and an ordinary line",
        Attachments = new[] { (label + ".txt", "heldfile" + label + " " + words + "heldlast" + label) },
    };

    /// <summary>Every mail of the run Outlook lists, in the Inbox and in Drafts, by id, and what the index holds of it. A service that has just started is asked again for half a minute.</summary>
    private List<IndexedMail> Held(string scope)
    {
        for (var clock = Stopwatch.StartNew(); ; Thread.Sleep(1000))
        {
            try
            {
                return HeldNow(scope);
            }
            catch (System.Data.OleDb.OleDbException) when (clock.Elapsed.TotalSeconds < 30)
            {
            }
        }
    }

    private List<IndexedMail> HeldNow(string scope)
    {
        HashSet<string> Having(string word) =>
            IndexAsks.Urls(scope, "CONTAINS(System.Search.Contents, '\"" + word + "*\"')").ToHashSet(StringComparer.OrdinalIgnoreCase);
        HashSet<string> text = Having("heldtext"), start = Having("heldfile"), end = Having("heldlast");
        var mails = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        var attachments = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (string url in IndexAsks.Rows("SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "'").Select(r => IndexAsks.Text(r, "System.ItemUrl")))
        {
            if (MapiItemUrl.TryParse(url, out MapiItemUrl? parsed) && parsed!.TryDecodeEntryId(out DecodedEntryId? id))
            {
                (parsed.IsAttachment ? attachments : mails)[id!.EntryIdHex] = url;
            }
        }

        var held = new List<IndexedMail>();
        foreach ((string label, string id) in OutlookAsks.Marked(Hub, 6, _marker).Concat(OutlookAsks.Marked(Hub, 16, _marker)).OrderBy(m => m.Label, StringComparer.Ordinal))
        {
            string? url = mails.GetValueOrDefault(id), attachment = attachments.GetValueOrDefault(id);
            bool? last = !_endIsRead || !label.EndsWith("large", StringComparison.Ordinal) ? null : attachment != null && end.Contains(attachment);
            held.Add(new IndexedMail(label, id, url, url != null && text.Contains(url), attachment, attachment != null && start.Contains(attachment), last));
        }

        return held;
    }

    private List<IndexedMail> SayHeld(string scope, string when)
    {
        List<IndexedMail> held = Held(scope);
        Say("Q9 " + when + ": " + held.Count + " mails in Outlook, each with one attachment; in the index " + held.Count(m => m.Url != null) + " mails, " + held.Count(m => m.Text) + " with their words, and "
            + held.Count(m => m.AttachmentUrl != null) + " attachments, " + held.Count(m => m.Start) + " with their words; the last word of " + held.Count(m => m.End == true) + " of " + held.Count(m => m.End != null) + " long ones");
        foreach (IndexedMail mail in held.Where(m => m.Lacks != null))
        {
            Say("Q9   " + mail.Name + " lacks " + mail.Lacks);
        }

        return held;
    }

    /// <summary>
    /// What could give an attachment without its words away: each property Windows knows, beside an attachment that is
    /// whole; conditions that find entries without text, and what they cost over all mail; and what Outlook's own box shows.
    /// </summary>
    private void Traces(string scope, IndexedMail damaged, IndexedMail whole)
    {
        IReadOnlyList<string> names = WindowsProperties.Names();
        int refused = 0, empty = 0;
        foreach (string name in names.Where(n => !n.Equals("System.ItemUrl", StringComparison.OrdinalIgnoreCase)))
        {
            try
            {
                IReadOnlyList<IReadOnlyDictionary<string, object?>> rows = IndexAsks.Rows("SELECT System.ItemUrl, " + name + " FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(scope) + "'");
                string Of(IndexedMail mail) => Shown(rows.FirstOrDefault(r => IndexAsks.Text(r, "System.ItemUrl").Equals(mail.AttachmentUrl, StringComparison.OrdinalIgnoreCase))?.GetValueOrDefault(name));
                string bad = Of(damaged), good = Of(whole);
                if (bad.Length + good.Length == 0)
                {
                    empty++;
                    continue;
                }

                Say("Q9 property " + name + (bad == good ? " | the same: " + bad : " | DIFFERS | without its words: " + (bad.Length == 0 ? "-" : bad) + " | whole: " + (good.Length == 0 ? "-" : good)));
            }
            catch (Exception ex) when (ex is System.Data.OleDb.OleDbException or InvalidOperationException or COMException)
            {
                refused++;
            }
        }

        Say("Q9 properties: " + names.Count + " known to Windows, " + refused + " the index does not give, " + empty + " empty on both");
        string root = scope[..(scope.IndexOf('}', StringComparison.Ordinal) + 2)];
        string anyWord = string.Join(" OR ", "abcdefghijklmnopqrstuvwxyz0123456789".Select(c => "\"" + c + "*\""));
        foreach ((string name, string condition) in new[]
        {
            ("no summary", "System.Search.AutoSummary IS NULL"),
            ("no word that begins with a letter or a digit", "NOT CONTAINS(System.Search.Contents, '" + anyWord + "')"),
        })
        {
            Phase("entries with " + name, () =>
            {
                HashSet<string> found = IndexAsks.Urls(scope, condition).ToHashSet(StringComparer.OrdinalIgnoreCase);
                List<IndexedMail> held = Held(scope);
                Say("Q9 entries of the mailbox with " + name + ": " + found.Count + ", of them attachments " + found.Count(u => u.Contains("/at=", StringComparison.Ordinal))
                    + "; the attachments of " + List(held.Where(m => m.AttachmentUrl != null && found.Contains(m.AttachmentUrl)).Select(m => m.Label))
                    + "; the mails " + List(held.Where(m => m.Url != null && found.Contains(m.Url)).Select(m => m.Label)));
                var clock = Stopwatch.StartNew();
                int over = IndexAsks.Rows("SELECT System.ItemUrl FROM SystemIndex WHERE SCOPE='" + IndexAsks.Quote(root) + "' AND System.Message.MessageClass IS NULL AND " + condition, 200_000)
                    .Count(r => IndexAsks.Text(r, "System.ItemUrl").Contains("/at=", StringComparison.Ordinal));
                Say("Q9 attachments with " + name + " in all mail of the user: " + over + ", in " + clock.ElapsedMilliseconds + " ms");
            });
        }

        foreach (IndexedMail mail in new[] { damaged, whole })
        {
            BoxReading box = OutlookAsks.Box(Hub, "heldfile" + mail.Label, 0);
            Say("Q9 Outlook's box asked for the first word of the attachment of " + mail.Name + ": " + box.Rows + " shown " + box.Error);
        }
    }

    private static string Shown(object? value)
    {
        string text = value switch
        {
            null or DBNull => string.Empty,
            Array many => string.Join("; ", many.Cast<object?>().Select(v => Convert.ToString(v, CultureInfo.InvariantCulture))),
            _ => Convert.ToString(value, CultureInfo.InvariantCulture) ?? string.Empty,
        };
        text = text.Replace("\r", " ", StringComparison.Ordinal).Replace("\n", " ", StringComparison.Ordinal);
        return text.Length > 120 ? text[..120] + "... (" + text.Length + " characters)" : text;
    }

    /// <summary>The indexer's own log and the event log, and which of them an ordinary program may read.</summary>
    private void WindowsOwnRecords()
    {
        const string Logs = @"C:\ProgramData\Microsoft\Search\Data\Applications\Windows\GatherLogs\SystemIndex";
        try
        {
            Say("Q9 the indexer's log, asked by an ordinary program: " + Directory.GetFiles(Logs).Length + " files");
        }
        catch (Exception ex) when (ex is UnauthorizedAccessException or IOException)
        {
            Say("Q9 the indexer's log, asked by an ordinary program: refused, " + CatalogAsks.Code(ex.HResult));
        }

        Say("Q9 the indexer's log, by the elevated helper:\r\n" + SearchServiceRequests.Ask("gather"));
        Say("Q9 the event log, asked by an ordinary program:\r\n" + Command("wevtutil.exe", "qe Application /c:12 /rd:true /f:text \"/q:*[System[Provider[@Name='Microsoft-Windows-Search' or @Name='Application Error' or @Name='Windows Error Reporting']]]\""));
        foreach (string log in Command("wevtutil.exe", "el").Split('\n').Select(l => l.Trim()).Where(l => l.Contains("Search", StringComparison.OrdinalIgnoreCase)))
        {
            Say("Q9 the log " + log + ":\r\n" + Command("wevtutil.exe", "qe \"" + log + "\" /c:5 /rd:true /f:text"));
        }
    }

    private static string Command(string program, string arguments)
    {
        using Process process = Process.Start(new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, program), arguments)
        {
            UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true, RedirectStandardError = true,
        })!;
        Task<string> errors = process.StandardError.ReadToEndAsync();
        string text = process.StandardOutput.ReadToEnd() + errors.GetAwaiter().GetResult();
        process.WaitForExit();
        return text.Length > 6000 ? text[..6000] + "..." : text;
    }

    /// <summary>The address of a mail of the run that the index holds in the Inbox: it shows how one that is missing there is addressed.</summary>
    private static string InTheInbox(IEnumerable<IndexedMail> held) =>
        held.FirstOrDefault(m => m.Url != null && m.Url.Contains("/Inbox/", StringComparison.OrdinalIgnoreCase))?.Url
            ?? throw new InvalidOperationException("no mail of the run is in the index, so none shows how its address is made");

    /// <summary>
    /// One way after another to have what is left out read again, until nothing is. The next damage starts with the way
    /// after the last one used, so each is tried on a mail of its own.
    /// </summary>
    private void Cure(string scope, List<IndexedMail> damaged)
    {
        if (damaged.Count == 0)
        {
            return;
        }

        string sibling = InTheInbox(Held(scope));
        string folder = sibling[..(sibling.LastIndexOf('/') + 1)];
        string root = scope[..(scope.IndexOf('}', StringComparison.Ordinal) + 2)];
        string Address(IndexedMail m) => m.Url ?? m.AddressBeside(sibling);
        string Each(IReadOnlyList<IndexedMail> mails, Func<IndexedMail, string> ask) => string.Join(", ", mails.Select(ask).Distinct());
        (string Name, Func<IReadOnlyList<IndexedMail>, string> Try)[] cures =
        {
            ("the indexer told that the mail changed", b => Each(b, m => CatalogAsks.Notify(2, Address(m)))),
            ("the mail's address to be read again", b => Each(b, m => CatalogAsks.With(c => CatalogAsks.Code(c.ReindexMatchingURLs(Address(m) + "*"))))),
            ("the whole folder to be read again", _ => CatalogAsks.With(c => CatalogAsks.Code(c.ReindexMatchingURLs(folder + "*")))),
            ("the service restarted", _ => SearchServiceRequests.Ask("stop") + ", " + SearchServiceRequests.Ask("start")),
            ("the mail moved to another folder", b => string.Join(", ", _fixture.Service.MoveMail(b.Select(m => m.Id).ToList(), LiveIds.FolderId(_fixture.Service, Hub, "Drafts")).Items.Select(i => i.Ok ? "moved" : i.Error))),
            ("Outlook closed and started again", _ => LiveOutlookRestart.Restart(_fixture.Settings, "question 260's skipped mails", Say)?.Describe() ?? "IT STOOD ASIDE"),
            ("all mail of the user to be read again", _ => CatalogAsks.With(c => CatalogAsks.Code(c.ReindexSearchRoot(root)))),
        };
        for (int n = 0; n < cures.Length && _clock.Elapsed.TotalMinutes < _cutoffMinutes; n++)
        {
            (string name, Func<IReadOnlyList<IndexedMail>, string> attempt) = cures[_nextCure++ % cures.Length];
            Phase("cure: " + name, () =>
            {
                List<IndexedMail> broken = Held(scope).Where(m => m.Lacks != null).ToList();
                var clock = Stopwatch.StartNew();
                string answer = attempt(broken);
                var back = new List<string>();
                while (clock.Elapsed.TotalSeconds < 75 && back.Count < broken.Count)
                {
                    Thread.Sleep(2000);
                    Dictionary<string, IndexedMail> now = Held(scope).ToDictionary(m => m.Label, StringComparer.Ordinal);
                    foreach (IndexedMail mail in broken.Where(b => !back.Exists(x => x.StartsWith(b.Label + " ", StringComparison.Ordinal)) && now.TryGetValue(b.Label, out IndexedMail? m) && m.Lacks == null))
                    {
                        back.Add(mail.Label + " (lacked " + mail.Lacks + ") after " + clock.Elapsed.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s");
                    }
                }

                Say("Q9 cure '" + name + "': " + answer + " | whole again " + back.Count + " of " + broken.Count + (back.Count == 0 ? string.Empty : ": " + string.Join(", ", back)));
            });
            if (Held(scope).TrueForAll(m => m.Lacks == null))
            {
                return;
            }
        }

        SayHeld(scope, "after every cure tried here");
    }
}
