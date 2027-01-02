// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Net;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The names of the cells of the draft-text measurement and of the lines it writes. A cell is one way to write a draft, tried a
/// number of times.
/// <para>
/// The measurement compares two ways to write the text of a draft: through Outlook's Word editor in a compose window that is not
/// shown, with a hidden window that keeps Outlook running meanwhile (the pin); and as HTML through the object model, with no
/// compose window at all. The second may take the place of the first only when its drafts look the same, both opened in Outlook
/// and as received.
/// </para>
/// <para>
/// Everything in this file takes names, texts and numbers and gives texts and verdicts, without Outlook, so
/// <c>T1/Q149ComposeMeasurementTests</c> tests all of it. <see cref="LiveComposeProbe"/> and the <c>LiveQ149...Tests</c> classes do
/// the work on a test machine.
/// </para>
/// </summary>
public static class Q149Cells
{
    /// <summary>The xunit collection of the measurement's classes.</summary>
    public const string Collection = LiveCollections.ComposeSurface;

    /// <summary>The prefix every attempt line carries in the test output, the console capture and the TRX.</summary>
    public const string LinePrefix = "Q149-ATTEMPT ";

    /// <summary>The prefix of the one summary line each cell writes.</summary>
    public const string SummaryPrefix = "Q149-SUMMARY ";

    // An Outlook without a window; every trial has one of its own, started through COM.

    /// <summary>
    /// The product's own writing, reached through update_draft, without the pin. This one says whether the pin is needed.
    /// </summary>
    public const string L1 = "S1-L1-shipped-compose-no-pin";

    /// <summary>The same with the pin that the product makes, to compare L1 with.</summary>
    public const string L1Control = "S1-L1c-shipped-compose-with-pin";

    /// <summary>The inspector of a draft that was opened again, never activated, its editor read once, then closed.</summary>
    public const string L2 = "S1-L2-fetch-only-close";

    /// <summary>As L2, with the editor read again every 250 ms for 30 s.</summary>
    public const string W2 = "S1-W2-wait-and-reread";

    /// <summary>As W2, with the first read 180 s after the start.</summary>
    public const string W3 = "S1-W3-reread-after-180s";

    /// <summary>The inspector's own window shown by Windows, off the screen, without Activate.</summary>
    public const string W4 = "S1-W4-windows-show-inspector";

    /// <summary>The pin's window shown by Windows, off the screen, then the inspector's editor read.</summary>
    public const string W5 = "S1-W5-windows-show-pin";

    /// <summary>
    /// The product's promotion - a compose window activated so that Outlook gives its editor - once per process; later drafts
    /// are read without it, and saved without Activate.
    /// </summary>
    public const string W6 = "S1-W6-promote-once-per-process";

    /// <summary>
    /// As W6, with every later draft saved as B3 saves one: ModifiedFormPages.Add("Message") before the editor is read,
    /// Close(olSave) after the edit. So one promotion per process is tried to the end, the saving included.
    /// </summary>
    public const string W7 = "S1-W7-promote-once-then-formpage-olsave";

    // Ways to save a draft that was opened again, in an Outlook with a window.

    /// <summary>The product's update_draft, with its Activate, to compare the others with.</summary>
    public const string B0 = "S2-B0-product-update";

    /// <summary>Editor read without Activate; CurrentItem.Save, Close(olDiscard).</summary>
    public const string B1 = "S2-B1-save-currentitem";

    /// <summary>Editor read without Activate; Close(olSave).</summary>
    public const string B2 = "S2-B2-close-olsave";

    /// <summary>ModifiedFormPages.Add("Message") first; Close(olSave).</summary>
    public const string B3 = "S2-B3-formpages-close-olsave";

    /// <summary>Word Document.Save, then Close(olDiscard).</summary>
    public const string B4 = "S2-B4-document-save";

    // A draft made of HTML alone, against the product's.

    /// <summary>A new mail: the product's draft against the one made of HTML alone.</summary>
    public const string C2 = "S3-C2-new-mail-parity";

    /// <summary>Reply and Forward without any inspector: what the object model hands over.</summary>
    public const string C4 = "S3-C4-reply-forward-parity";

    /// <summary>update_draft across the two kinds of draft.</summary>
    public const string C3 = "S3-C3-update-parity";

    /// <summary>Both drafts sent through the test machine's own mail sink and compared as received.</summary>
    public const string C5 = "S3-C5-received-parity";

    /// <summary>What such a draft holds when it never had an inspector: whether it has a stylesheet.</summary>
    public const string C1 = "S3-C1-no-inspector-template";

    // The product's own drafts, from start to end.

    /// <summary>
    /// The product's drafts in an Outlook without a window, through update_draft: one promotion per start of Outlook, the one
    /// moment a compose window may show; then every later draft read without a window; the saved drafts read again; and the
    /// last session out closing the pin, which ends that Outlook.
    /// </summary>
    public const string P1 = "S1-P1-product-one-promotion-per-start";

    /// <summary>
    /// Two product sessions that write drafts in one Outlook without a window: one pin between them, which the first session out
    /// leaves, the second goes on with, and the last one out closes by its window, also when it did not make it.
    /// </summary>
    public const string P2 = "S1-P2-shared-pin-last-out";

    /// <summary>
    /// An Outlook that COM started and in which a main window was then shown: every draft reads its editor directly, no window is
    /// activated, and no pin is made.
    /// </summary>
    public const string P3 = "S1-P3-com-start-with-a-window";

    /// <summary>
    /// P1's drafts while a person types: keystrokes through SendInput into the program in front, from just before each draft
    /// until it returns, so that Windows' foreground lock holds, as it does at a desk. And where every key went: the person's
    /// program, Outlook or the stored draft.
    /// </summary>
    public const string P4 = "S1-P4-product-while-a-person-types";

    /// <summary>P3's drafts, in an Outlook that shows a window, while a person types as in <see cref="P4"/>.</summary>
    public const string P5 = "S1-P5-with-a-window-while-a-person-types";

    // The same once Windows' default foreground lock has run out.

    /// <summary>
    /// P1's drafts with Windows' default foreground lock of 200 s, where the test machines have one that never runs out, and
    /// more than 200 s without input before them. The lock has then run out, and Windows lets any program take the front.
    /// Whether the window of the promotion, or any later draft, takes it, and keeps it.
    /// </summary>
    public const string P6 = "S1-P6-after-the-foreground-lock-runs-out";

    /// <summary>To compare P6 with: the same lock, with a person typing all through each draft, so that the lock holds.</summary>
    public const string P6Control = "S1-P6c-the-same-lock-with-recent-input";

    /// <summary>
    /// P3's drafts under P6's lock and idle time. And a case in which the front must be lost: the shown main window's own
    /// <c>Activate()</c>, which Outlook asks for itself as it does in the promotion, with the lock run out and with the test
    /// machine's own.
    /// </summary>
    public const string P7 = "S1-P7-with-a-window-after-the-lock-runs-out";

    /// <summary>
    /// What P6 and P7 rest on. That a real loss of the front is seen: a second window of the test's own takes it for 300 ms.
    /// And that a lock that ran out lets a program take it: a program of its own asks for it under the machine's lock, under
    /// the 200 s lock run out, and under that lock with a person typing.
    /// </summary>
    public const string P8 = "S1-P8-the-controls-a-window-and-a-program-of-its-own";

    // P6 lost the front once, 249 s after the window in front had last taken it, and never within 90 s of that. So Windows' lock
    // may count from the last change of the front too, and not from input alone.

    /// <summary>
    /// The promotion after a quiet spell: the person's window takes the front once, then nothing types and nothing changes the
    /// front for 215 s, under Windows' default 200 s lock. Two starts.
    /// </summary>
    public const string P9a = "S1-P9a-promotion-after-a-quiet-spell";

    /// <summary>P9a under the test machine's own lock, which never runs out. One start.</summary>
    public const string P9b = "S1-P9b-the-same-under-the-machines-lock";

    /// <summary>
    /// P9a with the person's window in a program of its own, as in daily use: in another process than the one that calls
    /// Outlook. The test hands it the front before the quiet spell. Two starts.
    /// </summary>
    public const string P9c = "S1-P9c-with-the-person-in-another-process";

    /// <summary>
    /// One draft read without a promotion after a quiet spell, in an Outlook that had its promotion already, and a main window
    /// shown after one: whether a draft that shows no window, or the user opening Outlook, takes the front then.
    /// </summary>
    public const string P9d = "S1-P9d-a-direct-draft-and-a-display-after-a-quiet-spell";

    // P9a and P9b, with input only long before, lost the front in none of 3 trials. P6's loss came 248 s after its own window had
    // been typed into. So here the person types first, and then the quiet spell begins.

    /// <summary>
    /// P9a with the person typing into the test's own window for a second before each quiet spell, as before P6's loss.
    /// </summary>
    public const string P9e = "S1-P9e-the-person-typed-then-a-quiet-spell";

    /// <summary>
    /// P9e with the person's window in a program of its own, which gets the person's last input. In daily use the program a person
    /// types in and OutlookAI are different processes too.
    /// </summary>
    public const string P9f = "S1-P9f-the-person-in-another-process-typed-then-a-quiet-spell";

    // What Outlook does by itself.

    /// <summary>
    /// What Outlook's own compose window makes of typed text - paragraph style and spacing - in a new mail, a reply and a forward,
    /// beside the product's drafts of the same text.
    /// </summary>
    public const string Q211 = "S4-Q211-typed-text";

    /// <summary>One cold start of the run: the time until Outlook is ready, its liveness verdicts, and any hang.</summary>
    public const string Q180 = "S4-Q180-cold-start";
}

/// <summary>
/// The verdicts of <see cref="OutlookAI.Core.Com.OutlookLiveness"/> over a cold start, from the request to start until Outlook is
/// ready, reduced to what one log line carries.
/// </summary>
public static class Q180Verdicts
{
    /// <summary>
    /// The samples (milliseconds into the start, verdict) collapsed to their changes, how many said hung, the longest
    /// run of hung samples in milliseconds, and when the first "Responsive" came - null when none did.
    /// </summary>
    public static (IReadOnlyList<object[]> Changes, int HungSamples, long LongestHungMs, long? FirstResponsiveMs) Summarize(
        IReadOnlyList<(long Ms, string Verdict)> samples)
    {
        List<object[]> changes = new();
        int hung = 0;
        long longest = 0;
        long? hungSince = null;
        long? firstResponsive = null;
        string? last = null;
        foreach ((long ms, string verdict) in samples ?? Array.Empty<(long, string)>())
        {
            if (!string.Equals(verdict, last, StringComparison.Ordinal))
            {
                changes.Add(new object[] { ms, verdict });
                last = verdict;
            }

            if (string.Equals(verdict, "Hung", StringComparison.Ordinal))
            {
                hung++;
                hungSince ??= ms;
                longest = Math.Max(longest, ms - hungSince.Value);
            }
            else
            {
                hungSince = null;
            }

            if (firstResponsive == null && string.Equals(verdict, "Responsive", StringComparison.Ordinal))
            {
                firstResponsive = ms;
            }
        }

        return (changes, hung, longest, firstResponsive);
    }
}

/// <summary>
/// One attempt, written as one line of JSON. The keys are sorted, so that two runs of the same cell can be compared line by line.
/// Callers put counts, offsets, hashes, yes or no, error types, HRESULTs and words of their own here, and never a subject or a text
/// of a mail.
/// </summary>
public sealed class Q149Attempt
{
    private readonly SortedDictionary<string, object?> _fields = new(StringComparer.Ordinal);

    public Q149Attempt(string cell, int iteration)
    {
        if (string.IsNullOrWhiteSpace(cell))
        {
            throw new ArgumentException("A cell is required.", nameof(cell));
        }

        _fields["cell"] = cell;
        _fields["iteration"] = iteration;
    }

    public string Cell => (string)_fields["cell"]!;

    /// <summary>Sets a field; a null value removes it, so an unmeasured field is absent rather than null.</summary>
    public Q149Attempt Set(string key, object? value)
    {
        if (string.IsNullOrWhiteSpace(key))
        {
            throw new ArgumentException("A key is required.", nameof(key));
        }

        if (value == null)
        {
            _fields.Remove(key);
        }
        else
        {
            _fields[key] = value;
        }

        return this;
    }

    public object? Get(string key) => _fields.TryGetValue(key, out object? value) ? value : null;

    public bool Has(string key) => _fields.ContainsKey(key);

    /// <summary>The line as written: the prefix and one JSON object, no line break inside it.</summary>
    public string ToLine()
    {
        return Q149Cells.LinePrefix + JsonSerializer.Serialize(_fields);
    }

    /// <summary>Reads a line written by <see cref="ToLine"/> back into its fields - for the summaries and T1.</summary>
    public static IReadOnlyDictionary<string, JsonElement>? TryParse(string line)
    {
        if (line == null)
        {
            return null;
        }

        int at = line.IndexOf(Q149Cells.LinePrefix, StringComparison.Ordinal);
        if (at < 0)
        {
            return null;
        }

        try
        {
            return JsonSerializer.Deserialize<Dictionary<string, JsonElement>>(line.Substring(at + Q149Cells.LinePrefix.Length));
        }
        catch (JsonException)
        {
            return null;
        }
    }
}

/// <summary>What happened to OUTLOOK.EXE after a trial's treatment.</summary>
public enum Q149Lifetime
{
    /// <summary>Not observed, or the observation itself failed.</summary>
    Unknown = 0,

    /// <summary>Still running at the end of the watch, and no Quit event.</summary>
    Survived = 1,

    /// <summary>Still running, although Outlook raised Quit.</summary>
    Parked = 2,

    /// <summary>Exited after raising Quit.</summary>
    OrderlyExit = 3,

    /// <summary>Exited with exit code 0 and no Quit event seen.</summary>
    SilentExit = 4,

    /// <summary>Exited with an exception code (0xC0000000 and up).</summary>
    Crash = 5,
}

/// <summary>The lifetime classification, and the numbers it is read from.</summary>
public static class Q149LifetimeRules
{
    /// <summary>
    /// Which of these it was. An exception code (NTSTATUS) reaches .NET's <c>Process.ExitCode</c> as a negative int.
    /// </summary>
    public static Q149Lifetime Classify(bool aliveAtEnd, int? exitCode, bool quitEventSeen)
    {
        if (aliveAtEnd)
        {
            return quitEventSeen ? Q149Lifetime.Parked : Q149Lifetime.Survived;
        }

        if (exitCode == null)
        {
            return Q149Lifetime.Unknown;
        }

        if (IsExceptionCode(exitCode.Value))
        {
            return Q149Lifetime.Crash;
        }

        return quitEventSeen ? Q149Lifetime.OrderlyExit : Q149Lifetime.SilentExit;
    }

    /// <summary>True for an exception exit code (STATUS_* with severity error, 0xC0000000 and up).</summary>
    public static bool IsExceptionCode(int exitCode)
    {
        return unchecked((uint)exitCode) >= 0xC0000000u;
    }

    /// <summary>True for every class in which OUTLOOK.EXE is gone.</summary>
    public static bool Exited(Q149Lifetime lifetime)
    {
        return lifetime is Q149Lifetime.OrderlyExit or Q149Lifetime.SilentExit or Q149Lifetime.Crash;
    }

    /// <summary>
    /// When to look whether Outlook still runs, in milliseconds from the moment the treatment ended: every 50 ms to 2 s, then
    /// at 5, 10, 30 and 60 s, cut at <paramref name="watchMs"/>.
    /// </summary>
    public static IReadOnlyList<int> SampleOffsets(int watchMs)
    {
        List<int> offsets = new();
        for (int ms = 0; ms <= 2000 && ms <= watchMs; ms += 50)
        {
            offsets.Add(ms);
        }

        foreach (int ms in new[] { 5000, 10000, 30000, 60000 })
        {
            if (ms <= watchMs)
            {
                offsets.Add(ms);
            }
        }

        return offsets;
    }

    /// <summary>
    /// Whether the process was alive at each offset, worked out from when it exited (null: it did not during the watch). The
    /// process handle gives that moment exactly. Asking again and again could only find it later.
    /// </summary>
    public static IReadOnlyList<int[]> Samples(IReadOnlyList<int> offsets, long? exitedAtMs)
    {
        List<int[]> samples = new(offsets.Count);
        foreach (int offset in offsets)
        {
            bool alive = exitedAtMs == null || offset < exitedAtMs.Value;
            samples.Add(new[] { offset, alive ? 1 : 0 });
        }

        return samples;
    }
}

/// <summary>What the numbers of the cells mean. Each verdict names the rule it comes from.</summary>
public static class Q149Decisions
{
    /// <summary>Whether the pin is needed, from cell L1.</summary>
    public static string Lifetime(int exits, int trials)
    {
        if (trials <= 0)
        {
            return "not measured";
        }

        if (exits * 10 >= trials * 9)
        {
            return string.Format(
                CultureInfo.InvariantCulture,
                "D1: the window-less Outlook exited in {0} of {1} - the pin is required for as long as drafts go through an inspector",
                exits,
                trials);
        }

        if ((trials - exits) * 10 >= trials * 9)
        {
            return string.Format(
                CultureInfo.InvariantCulture,
                "D1: the window-less Outlook survived in {0} of {1} - the pin is unnecessary for the shipped compose",
                trials - exits,
                trials);
        }

        return string.Format(
            CultureInfo.InvariantCulture,
            "D1: the window-less Outlook exited in {0} of {1} - timing-dependent, keep the pin",
            exits,
            trials);
    }

    /// <summary>
    /// How the editor can be had without a window. A way works when it did in 9 of 10 trials or more; one that waits must also have
    /// shown no window at all.
    /// </summary>
    public static string Availability(
        (int Ok, int N, int Shown) wait,
        (int Ok, int N, int Shown) waitLate,
        (int Ok, int N) showInspector,
        (int Ok, int N) showPin,
        (int Ok, int N) afterOnePromotion)
    {
        static bool Works(int ok, int n) => n > 0 && ok * 10 >= n * 9;

        if ((Works(wait.Ok, wait.N) && wait.Shown == 0) || (Works(waitLate.Ok, waitLate.N) && waitLate.Shown == 0))
        {
            return "D2: a bounded re-read gives the editor with no window - replace the window with the re-read";
        }

        if (Works(showInspector.Ok, showInspector.N) || Works(showPin.Ok, showPin.N))
        {
            return "D2: a Windows-level show without Activate gives the editor - one such show per process, no Outlook Activate";
        }

        if (Works(afterOnePromotion.Ok, afterOnePromotion.N))
        {
            return "D2: only the product's promotion gives the editor, and it lasts for the process - promote once per process, not per compose";
        }

        return "D2: nothing short of the per-compose promotion gives the editor - the current design is justified on this Office, and only the HTML route (c) is window-free";
    }

    /// <summary>
    /// A way to save that worked on every draft and changed nothing else lets an Outlook with a window do without the Activate.
    /// </summary>
    public static string Commit(IReadOnlyList<(string Variant, int Committed, int N, int SideEffects)> variants)
    {
        if (variants == null || variants.Count == 0)
        {
            return "not measured";
        }

        List<string> clean = variants
            .Where(v => v.N > 0 && v.Committed == v.N && v.SideEffects == 0)
            .Select(v => v.Variant)
            .ToList();
        return clean.Count > 0
            ? "D3: " + string.Join(", ", clean) + " committed every draft with no Activate and no side effect - a windowed Outlook can drop the per-compose Activate"
            : "D3: no variant committed every draft without Activate - keep the Activate";
    }

    /// <summary>HTML alone may take Word's place only when every aspect that was compared is the same.</summary>
    public static string Parity(IReadOnlyList<(string Aspect, bool Same)> aspects)
    {
        if (aspects == null || aspects.Count == 0)
        {
            return "not measured";
        }

        List<string> different = aspects.Where(a => !a.Same).Select(a => a.Aspect).ToList();
        return different.Count == 0
            ? "D4: the HTML-only draft is indistinguishable on every aspect measured - (c) can replace Word"
            : "D4: the HTML-only draft differs in " + string.Join(", ", different) + " - (b)";
    }
}

/// <summary>Whether the draft-text measurement runs in this test run at all.</summary>
public static class Q149RunGate
{
    /// <summary>The line a test writes when the gate holds it back.</summary>
    public const string NotRunLine =
        "NOT RUN: the Q149 measurement runs only in a run that selects it alone - it bounces Outlook dozens of times "
        + "and takes over an hour - for example Invoke-LiveTierOnGuest.ps1 -FilterSuffix "
        + "'&FullyQualifiedName~OutlookAI.McpServer.Tests.T2.LiveQ149'.";

    /// <summary>
    /// True only when this run holds the measurement's collection and nothing else. It restarts Outlook for an hour, and that
    /// must not happen in a run of every test, nor under another collection. Without a published order the answer is no.
    /// </summary>
    public static bool ShouldRun(IReadOnlyList<string>? orderedCollections) =>
        LiveTierRunPlan.SelectsOnly(orderedCollections, Q149Cells.Collection);
}

/// <summary>
/// The checks on the item that every write of the measurement passes before Outlook is asked anything. Which mailbox may be written
/// to is for <see cref="LiveStoreWriteGuard"/>. T1 tests each refusal.
/// </summary>
public static class Q149ProbeGuards
{
    /// <summary>
    /// Null when <paramref name="subject"/> carries the test tag and this run's marker, letter for letter; else why not.
    /// </summary>
    public static string? RefuseSubject(string? subject, string? runMarker)
    {
        if (string.IsNullOrWhiteSpace(runMarker) || runMarker!.Length < 12)
        {
            return "the run marker is missing or too weak for a safe match (S3)";
        }

        if (string.IsNullOrEmpty(subject))
        {
            return "the item has no subject, so it cannot be this run's test item";
        }

        if (!LiveOutlookTestMailer.CarriesSubjectTag(subject))
        {
            return "the subject does not carry the test tag " + LiveOutlookTestMailer.SubjectTag;
        }

        if (!subject.Contains(runMarker, StringComparison.Ordinal))
        {
            return "the subject does not carry this run's marker";
        }

        return null;
    }

    /// <summary>Null when <paramref name="entryId"/> is one this run created and recorded; else why not.</summary>
    public static string? RefuseEntryId(string? entryId, IReadOnlyCollection<string> allowlist)
    {
        ArgumentNullException.ThrowIfNull(allowlist);
        if (string.IsNullOrWhiteSpace(entryId))
        {
            return "no EntryID";
        }

        return allowlist.Contains(entryId!, StringComparer.OrdinalIgnoreCase)
            ? null
            : "the EntryID is not one this run created";
    }

    /// <summary>Null when every recipient is the hub itself, because no test mail may reach anybody else; else why not.</summary>
    public static string? RefuseRecipients(IReadOnlyList<string>? recipients, string hubAddress)
    {
        if (string.IsNullOrWhiteSpace(hubAddress))
        {
            return "the hub's own address is unknown";
        }

        if (recipients == null || recipients.Count == 0)
        {
            return "the item has no recipient";
        }

        foreach (string recipient in recipients)
        {
            if (!string.Equals(recipient?.Trim(), hubAddress.Trim(), StringComparison.OrdinalIgnoreCase))
            {
                return "a recipient other than the hub itself";
            }
        }

        return null;
    }
}

/// <summary>What one draft's raw HTML holds: offsets, counts and hashes, never text.</summary>
public sealed record Q149HtmlFacts(
    int Length,
    int WordSectionAt,
    int MsoNormal,
    int StyleBlocks,
    string? StylesheetHash,
    int MailAutoSigAt,
    int MailOriginalAt,
    int HeaderBlockAt,
    int Images,
    int CidImages,
    int FileLinks,
    int VmlShapes,
    IReadOnlyDictionary<string, int> TokenAt)
{
    /// <summary>The fields as a JSON-friendly dictionary for an attempt line.</summary>
    public IReadOnlyDictionary<string, object> ToFields()
    {
        Dictionary<string, object> fields = new(StringComparer.Ordinal)
        {
            ["len"] = Length,
            ["wordSection1At"] = WordSectionAt,
            ["msoNormal"] = MsoNormal,
            ["styleBlocks"] = StyleBlocks,
            ["mailAutoSigAt"] = MailAutoSigAt,
            ["mailOriginalAt"] = MailOriginalAt,
            ["headerBlockAt"] = HeaderBlockAt,
            ["img"] = Images,
            ["cidImg"] = CidImages,
            ["fileLinks"] = FileLinks,
            ["vml"] = VmlShapes,
        };
        if (StylesheetHash != null)
        {
            fields["stylesheetHash"] = StylesheetHash;
        }

        foreach (KeyValuePair<string, int> token in TokenAt)
        {
            fields["at_" + token.Key] = token.Value;
        }

        return fields;
    }
}

/// <summary>Reads <see cref="Q149HtmlFacts"/> out of a draft's HTMLBody, and the stylesheet that decides its look.</summary>
public static class Q149Html
{
    private static readonly Regex StyleBlock = new(@"<style[^>]*>(?<css>.*?)</style>", RegexOptions.Singleline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex ImgTag = new(@"<img\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex CidSrc = new(@"<img\b[^>]*\bsrc\s*=\s*[""']?cid:", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex Whitespace = new(@"\s+", RegexOptions.CultureInvariant);

    /// <summary>
    /// Where Outlook's quoted original starts in a reply or forward: the bookmark anchor when Word wrote
    /// one, else the separator block Outlook puts above the original's header.
    /// </summary>
    private static readonly string[] HeaderBlockMarkers =
    {
        "id=\"divRplyFwdMsg\"",
        "id=divRplyFwdMsg",
        "border:none;border-top:solid #E1E1E1",
        "border:none;border-top:solid #B5C4DF",
    };

    public static Q149HtmlFacts Analyze(string? html, IReadOnlyDictionary<string, string>? tokens = null)
    {
        string text = html ?? string.Empty;
        Dictionary<string, int> at = new(StringComparer.Ordinal);
        if (tokens != null)
        {
            foreach (KeyValuePair<string, string> token in tokens)
            {
                at[token.Key] = string.IsNullOrEmpty(token.Value) ? -1 : text.IndexOf(token.Value, StringComparison.Ordinal);
            }
        }

        string? stylesheet = ExtractStylesheet(text);
        return new Q149HtmlFacts(
            text.Length,
            text.IndexOf("WordSection1", StringComparison.OrdinalIgnoreCase),
            CountOrdinalIgnoreCase(text, "class=MsoNormal") + CountOrdinalIgnoreCase(text, "class=\"MsoNormal\""),
            StyleBlock.Matches(text).Count,
            stylesheet == null ? null : Hash(stylesheet),
            IndexOfAnchor(text, "_MailAutoSig"),
            IndexOfAnchor(text, "_MailOriginal"),
            HeaderBlockAt(text),
            ImgTag.Matches(text).Count,
            CidSrc.Matches(text).Count,
            CountOrdinalIgnoreCase(text, "file:///"),
            CountOrdinalIgnoreCase(text, "<v:shape") + CountOrdinalIgnoreCase(text, "<v:rect") + CountOrdinalIgnoreCase(text, "<v:imagedata"),
            at);
    }

    /// <summary>
    /// Every &lt;style&gt; block's content, comment markers dropped and whitespace collapsed - the part of
    /// the stylesheet that decides how a reader renders the message. Null when there is none.
    /// </summary>
    public static string? ExtractStylesheet(string? html)
    {
        if (string.IsNullOrEmpty(html))
        {
            return null;
        }

        MatchCollection blocks = StyleBlock.Matches(html);
        if (blocks.Count == 0)
        {
            return null;
        }

        StringBuilder css = new();
        foreach (Match block in blocks)
        {
            string content = block.Groups["css"].Value.Replace("<!--", " ", StringComparison.Ordinal).Replace("-->", " ", StringComparison.Ordinal);
            css.Append(Whitespace.Replace(content, " ").Trim()).Append('\n');
        }

        return css.ToString().Trim();
    }

    /// <summary>The first 16 hex digits of a SHA-256 - enough to say two stylesheets are or are not the same.</summary>
    public static string Hash(string text)
    {
        byte[] digest = SHA256.HashData(Encoding.UTF8.GetBytes(text ?? string.Empty));
        return Convert.ToHexString(digest, 0, 8);
    }

    /// <summary>The offset of a bookmark anchor - <c>name="X"</c>, <c>name=X</c> or <c>id="X"</c> - or -1.</summary>
    public static int IndexOfAnchor(string html, string name)
    {
        int best = -1;
        foreach (string shape in new[] { "name=\"" + name + "\"", "name=" + name + ">", "name=" + name + " ", "name='" + name + "'", "id=\"" + name + "\"" })
        {
            int at = html.IndexOf(shape, StringComparison.OrdinalIgnoreCase);
            if (at >= 0 && (best < 0 || at < best))
            {
                best = at;
            }
        }

        return best;
    }

    /// <summary>Where the quoted original's header block starts, or -1.</summary>
    public static int HeaderBlockAt(string html)
    {
        int best = -1;
        foreach (string marker in HeaderBlockMarkers)
        {
            int at = html.IndexOf(marker, StringComparison.OrdinalIgnoreCase);
            if (at >= 0 && (best < 0 || at < best))
            {
                best = at;
            }
        }

        return best;
    }

    private static readonly Regex OutlineTag = new(@"<(?<close>/?)(?<tag>p|div|h[1-6]|table|ul|ol|li|a|img|hr|span|o:p)\b(?<attrs>[^>]*)>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex ClassAttr = new(@"\bclass\s*=\s*[""']?(?<c>[A-Za-z0-9_-]+)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex NameAttr = new(@"\b(?:name|id)\s*=\s*[""']?(?<n>_Mail[A-Za-z]+|divRplyFwdMsg|WordSection1)", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>
    /// The shape of a message body without its text: from the start of <c>WordSection1</c> (or the body), every block, anchor
    /// and picture as a short token - <c>p.MsoNormal</c>, <c>div[border-top]</c>, <c>a#_MailAutoSig</c>, <c>img[cid]</c>,
    /// <c>h1</c> - with <c>{name}</c> where one of <paramref name="tokens"/> occurs. Only tag names, Word's class names and
    /// these marks.
    /// </summary>
    public static string Outline(string? html, IReadOnlyDictionary<string, string>? tokens = null, int maxItems = 80)
    {
        if (string.IsNullOrEmpty(html))
        {
            return string.Empty;
        }

        int from = html.IndexOf("WordSection1", StringComparison.OrdinalIgnoreCase);
        from = from >= 0
            ? Math.Max(0, html.LastIndexOf('<', from))
            : Math.Max(0, html.IndexOf("<body", StringComparison.OrdinalIgnoreCase));

        List<(int At, string Mark)> marks = new();
        foreach (Match m in OutlineTag.Matches(html, from))
        {
            string tag = m.Groups["tag"].Value.ToLowerInvariant();
            string attrs = m.Groups["attrs"].Value;
            if (m.Groups["close"].Value.Length > 0)
            {
                if (tag is "div" or "table" or "ul" or "ol")
                {
                    marks.Add((m.Index, "/" + tag));
                }

                continue;
            }

            if (tag is "span" or "o:p")
            {
                continue;
            }

            string mark = tag;
            Match c = ClassAttr.Match(attrs);
            if (c.Success)
            {
                mark += "." + c.Groups["c"].Value;
            }

            Match n = NameAttr.Match(attrs);
            if (n.Success)
            {
                mark += "#" + n.Groups["n"].Value;
            }
            else if (tag == "a")
            {
                continue;
            }

            if (attrs.Contains("border-top", StringComparison.OrdinalIgnoreCase))
            {
                mark += "[border-top]";
            }

            if (tag == "img")
            {
                mark += attrs.Contains("cid:", StringComparison.OrdinalIgnoreCase) ? "[cid]" : attrs.Contains("file:", StringComparison.OrdinalIgnoreCase) ? "[file]" : "[other]";
            }

            marks.Add((m.Index, mark));
        }

        if (tokens != null)
        {
            foreach (KeyValuePair<string, string> token in tokens)
            {
                if (string.IsNullOrEmpty(token.Value))
                {
                    continue;
                }

                for (int at = html.IndexOf(token.Value, from, StringComparison.Ordinal); at >= 0; at = html.IndexOf(token.Value, at + token.Value.Length, StringComparison.Ordinal))
                {
                    marks.Add((at, "{" + token.Key + "}"));
                }
            }
        }

        return string.Join(" ", marks.OrderBy(x => x.At).Take(maxItems).Select(x => x.Mark));
    }

    public static int CountOrdinalIgnoreCase(string text, string needle)
    {
        int count = 0;
        for (int at = text.IndexOf(needle, StringComparison.OrdinalIgnoreCase); at >= 0; at = text.IndexOf(needle, at + needle.Length, StringComparison.OrdinalIgnoreCase))
        {
            count++;
        }

        return count;
    }
}

/// <summary>
/// The draft made of HTML alone, for the measurement; the product does not use it. It does with text what Word does with a
/// document: Outlook's mail stylesheet, the body inside <c>WordSection1</c> in <c>MsoNormal</c> paragraphs, the signature with
/// its pictures as <c>cid:</c> references and the <c>_MailAutoSig</c> marker, the text above a reply's quoted mail, and for
/// update_draft the exchange of everything above that boundary.
/// <para>
/// The <c>&lt;html&gt;</c> start tag, the whole <c>&lt;head&gt;</c> and the <c>&lt;body&gt;</c> start tag are those of a draft
/// that Word wrote in the same profile. That is the best this way can do, so whatever still differs is what it would have to
/// build itself.
/// </para>
/// </summary>
public static class HtmlOnlyDraftComposer
{
    private static readonly Regex HtmlStart = new(@"<html\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex Head = new(@"<head\b[^>]*>.*?</head>", RegexOptions.Singleline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex BodyStart = new(@"<body\b[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex BodyInner = new(@"<body\b[^>]*>(?<inner>.*)</body>", RegexOptions.Singleline | RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex WordSectionStart = new(@"<div\b[^>]*class\s*=\s*[""']?WordSection1[""']?[^>]*>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex ImgSrc = new(@"(<img\b[^>]*\bsrc\s*=\s*)(?<q>[""']?)(?<src>[^""'\s>]+)\k<q>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);
    private static readonly Regex ParagraphStart = new(@"<p\b(?<attrs>[^>]*)>", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant);

    /// <summary>The blank paragraph Word leaves between the body and the signature or the quote.</summary>
    public const string BlankParagraph = "<p class=MsoNormal><o:p>&nbsp;</o:p></p>";

    /// <summary>
    /// The start of the document a reference draft was written with: its <c>&lt;html&gt;</c> start tag
    /// (Office's namespaces), its <c>&lt;head&gt;</c> and its <c>&lt;body&gt;</c> start tag. Null when
    /// the reference lacks any of them.
    /// </summary>
    public static (string HtmlStart, string Head, string BodyStart)? ReadFrame(string? referenceHtml)
    {
        if (string.IsNullOrEmpty(referenceHtml))
        {
            return null;
        }

        Match html = HtmlStart.Match(referenceHtml);
        Match head = Head.Match(referenceHtml);
        Match body = BodyStart.Match(referenceHtml);
        if (!html.Success || !head.Success || !body.Success)
        {
            return null;
        }

        return (html.Value, head.Value, body.Value);
    }

    /// <summary>
    /// A plain text as the product writes it through Word (<c>ComposeDocument.WriteDraftText</c> with
    /// <c>DraftTextLayout.LineBreaks</c>): one paragraph, with a line break - Word's vertical tab, which it writes as
    /// &lt;br&gt; - for every new line. So an empty line is two breaks in a row, and no paragraph of its own.
    /// </summary>
    public static string ParagraphsFromText(string text)
    {
        string normalized = (text ?? string.Empty).Replace("\r\n", "\n", StringComparison.Ordinal).Replace('\r', '\n');
        string[] lines = normalized.Split('\n');
        StringBuilder html = new();
        html.Append("<p class=MsoNormal>");
        for (int i = 0; i < lines.Length; i++)
        {
            if (i > 0)
            {
                html.Append("<br>\n");
            }

            html.Append(WebUtility.HtmlEncode(lines[i]));
        }

        html.Append("<o:p></o:p></p>\n");
        return html.ToString();
    }

    /// <summary>
    /// An HTML fragment as this draft has it: every bare <c>&lt;p&gt;</c> gets Word's <c>MsoNormal</c> class, and everything else -
    /// headings, lists, tables - is left to the program that shows the mail.
    /// </summary>
    public static string ParagraphsFromHtml(string fragment)
    {
        return ParagraphsFromHtml(fragment, HtmlOnlyStyle.Message);
    }

    /// <summary>
    /// The fragment as the given <paramref name="style"/> places it: <see cref="HtmlOnlyStyle.Message"/> gives every
    /// bare paragraph the message's <c>MsoNormal</c>; <see cref="HtmlOnlyStyle.AsImported"/> leaves the markup as it
    /// came, the way Word's HTML import receives it when it inserts a file.
    /// </summary>
    public static string ParagraphsFromHtml(string fragment, HtmlOnlyStyle style)
    {
        if (style == HtmlOnlyStyle.AsImported)
        {
            return fragment ?? string.Empty;
        }

        return ParagraphStart.Replace(fragment ?? string.Empty, m =>
            m.Groups["attrs"].Value.Contains("class", StringComparison.OrdinalIgnoreCase)
                ? m.Value
                : "<p class=MsoNormal" + m.Groups["attrs"].Value + ">");
    }

    /// <summary>
    /// The signature as this draft has it: the <c>&lt;body&gt;</c> content of its .htm, every picture's <c>src</c> changed by
    /// <paramref name="srcToCid"/> (a <c>cid:</c> reference to an attachment the caller made, or null to leave it), and a
    /// <c>_MailAutoSig</c> marker at its start, as Word puts one there.
    /// </summary>
    public static string SignatureBlock(string signatureHtm, Func<string, string?> srcToCid)
    {
        return SignatureBlock(signatureHtm, srcToCid, HtmlOnlyStyle.Message);
    }

    /// <summary><see cref="SignatureBlock(string, Func{string, string})"/> in the given <paramref name="style"/>.</summary>
    public static string SignatureBlock(string signatureHtm, Func<string, string?> srcToCid, HtmlOnlyStyle style)
    {
        ArgumentNullException.ThrowIfNull(srcToCid);
        Match inner = BodyInner.Match(signatureHtm ?? string.Empty);
        string content = inner.Success ? inner.Groups["inner"].Value : signatureHtm ?? string.Empty;
        content = ImgSrc.Replace(content, m =>
        {
            string? cid = srcToCid(m.Groups["src"].Value);
            return cid == null ? m.Value : m.Groups[1].Value + "\"cid:" + cid + "\"";
        });
        content = ParagraphsFromHtml(content, style);
        return "<a name=\"_MailAutoSig\"></a>" + content.Trim();
    }

    /// <summary>A new mail: the reference's frame, then <c>WordSection1</c> holding the body, a blank line and the signature.</summary>
    public static string ComposeNew((string HtmlStart, string Head, string BodyStart) frame, string bodyParagraphs, string? signatureBlock)
    {
        StringBuilder html = new();
        html.Append(frame.HtmlStart).Append('\n').Append(frame.Head).Append('\n').Append(frame.BodyStart).Append('\n');
        html.Append("<div class=WordSection1>\n");
        html.Append(bodyParagraphs);
        if (!string.IsNullOrEmpty(signatureBlock))
        {
            html.Append(BlankParagraph).Append('\n').Append(signatureBlock).Append('\n');
        }

        html.Append("</div>\n</body>\n</html>\n");
        return html.ToString();
    }

    /// <summary>
    /// A reply or forward Outlook made with no inspector, with the body placed at the top of its
    /// <c>WordSection1</c> - above the quoted original - followed by a blank line and, when given, the
    /// signature. Null when the item's HTML has no <c>WordSection1</c> to place it in.
    /// </summary>
    public static string? InsertAboveQuote(string? replyHtml, string bodyParagraphs, string? signatureBlock)
    {
        if (string.IsNullOrEmpty(replyHtml))
        {
            return null;
        }

        Match section = WordSectionStart.Match(replyHtml);
        if (!section.Success)
        {
            return null;
        }

        string insert = bodyParagraphs + BlankParagraph + "\n"
            + (string.IsNullOrEmpty(signatureBlock) ? string.Empty : signatureBlock + "\n" + BlankParagraph + "\n");
        int at = section.Index + section.Length;
        return replyHtml.Substring(0, at) + "\n" + insert + replyHtml.Substring(at);
    }

    /// <summary>
    /// update_draft without Word: everything between the start of <c>WordSection1</c> and the boundary -
    /// the <c>_MailAutoSig</c> anchor, else the <c>_MailOriginal</c> anchor, else the quoted original's
    /// header block - replaced by the new body and a blank line. With no boundary the whole section is the
    /// draft. The boundary is moved back to the start of the element that holds it, so a paragraph is never
    /// cut in half. Null when the HTML has no <c>WordSection1</c>.
    /// </summary>
    public static string? ReplaceDraftRegion(string? html, string newBodyParagraphs)
    {
        if (string.IsNullOrEmpty(html))
        {
            return null;
        }

        Match section = WordSectionStart.Match(html);
        if (!section.Success)
        {
            return null;
        }

        int start = section.Index + section.Length;
        int boundary = FirstBoundary(html, start);
        int end;
        if (boundary < 0)
        {
            end = html.LastIndexOf("</div>", StringComparison.OrdinalIgnoreCase);
            if (end < start)
            {
                return null;
            }

            return html.Substring(0, start) + "\n" + newBodyParagraphs + html.Substring(end);
        }

        end = StartOfEnclosingElement(html, start, boundary);
        return html.Substring(0, start) + "\n" + newBodyParagraphs + BlankParagraph + "\n" + html.Substring(end);
    }

    private static int FirstBoundary(string html, int from)
    {
        foreach (string name in new[] { "_MailAutoSig", "_MailOriginal" })
        {
            int at = Q149Html.IndexOfAnchor(html, name);
            if (at >= from)
            {
                return at;
            }
        }

        int header = Q149Html.HeaderBlockAt(html);
        return header >= from ? header : -1;
    }

    /// <summary>The start of the innermost &lt;p&gt; or &lt;div&gt; that opens between <paramref name="floor"/> and <paramref name="at"/> and holds it.</summary>
    private static int StartOfEnclosingElement(string html, int floor, int at)
    {
        int tagStart = html.LastIndexOf('<', Math.Max(0, at - 1));
        while (tagStart >= floor)
        {
            string head = html.Substring(tagStart, Math.Min(5, html.Length - tagStart)).ToLowerInvariant();
            if (head.StartsWith("<p ", StringComparison.Ordinal) || head.StartsWith("<p>", StringComparison.Ordinal) || head.StartsWith("<div", StringComparison.Ordinal))
            {
                return tagStart;
            }

            if (head.StartsWith("</p", StringComparison.Ordinal) || head.StartsWith("</div", StringComparison.Ordinal))
            {
                break;
            }

            tagStart = tagStart == 0 ? -1 : html.LastIndexOf('<', tagStart - 1);
        }

        // The boundary is not inside an element that opened after the floor: cut at the tag that holds it.
        int own = html.LastIndexOf('<', at);
        return own >= floor ? own : at;
    }
}

/// <summary>How the HTML-only draft styles what it places.</summary>
public enum HtmlOnlyStyle
{
    /// <summary>Bare paragraphs given the message's <c>MsoNormal</c> class, so they take the message's own style.</summary>
    Message = 0,

    /// <summary>The markup left as it came, as Word's HTML import receives it from an inserted file.</summary>
    AsImported = 1,
}

/// <summary>One paragraph as Word lays it out when Outlook opens the item - what a reader sees, not the markup.</summary>
public sealed record WordParagraphLook(
    string Text,
    int TopBorder,
    string Style,
    string Font,
    double Size,
    int Bold,
    int Italic,
    int Color,
    int Alignment,
    double SpaceBefore,
    double SpaceAfter,
    double LineSpacing,
    double LeftIndent,
    int InlineShapes,
    double ShapeWidth,
    double ShapeHeight)
{
    /// <summary>One line describing the paragraph, the text reduced to its length and a hash.</summary>
    public string Describe()
    {
        return string.Format(
            CultureInfo.InvariantCulture,
            "len={0} h={1} border={16} style='{2}' font='{3}' {4}pt b={5} i={6} color={7} align={8} before={9} after={10} line={11} indent={12} shapes={13} {14}x{15}",
            Text.Length,
            Q149Html.Hash(Text),
            Style,
            Font,
            Size,
            Bold,
            Italic,
            Color,
            Alignment,
            SpaceBefore,
            SpaceAfter,
            LineSpacing,
            LeftIndent,
            InlineShapes,
            ShapeWidth,
            ShapeHeight,
            TopBorder);
    }
}

/// <summary>
/// A document's own style as Word defines it: its name in the user's language, font, size and spacing. The tests hold the text of a
/// draft to the draft's Normal style with it.
/// </summary>
public sealed record WordStyleFacts(string Name, string Font, double Size, double SpaceBefore, double SpaceAfter)
{
    /// <summary>One line describing the style.</summary>
    public string Describe()
    {
        return string.Format(CultureInfo.InvariantCulture, "'{0}' {1} {2} pt, {3}/{4} pt", Name, Font, Size, SpaceBefore, SpaceAfter);
    }
}

/// <summary>Compares two items as Word lays them out - the "how it looks when opened in Outlook" comparison.</summary>
public static class Q149WordLook
{
    /// <summary>
    /// Text as a reader sees it: Word's paragraph, cell and line marks, non-breaking spaces and runs of
    /// whitespace all reduced to one space, trimmed.
    /// </summary>
    public static string NormalizeText(string? text)
    {
        if (string.IsNullOrEmpty(text))
        {
            return string.Empty;
        }

        StringBuilder normalized = new(text.Length);
        bool space = false;
        foreach (char c in text)
        {
            bool isSpace = char.IsWhiteSpace(c) || c == ' ' || c == '\a' || c == '\v' || c == '\r' || c == '\u000B' || c == '\u0007';
            if (isSpace)
            {
                if (!space && normalized.Length > 0)
                {
                    normalized.Append(' ');
                }

                space = true;
                continue;
            }

            if (c == '\u0001' || c == '\u0013' || c == '\u0014' || c == '\u0015')
            {
                // Word's field and object marks carry no text of their own.
                continue;
            }

            normalized.Append(c);
            space = false;
        }

        return normalized.ToString().Trim();
    }

    /// <summary>
    /// Every difference between two layouts, paragraph by paragraph, empty paragraphs included (they are
    /// the visible blank lines). At most <paramref name="max"/> are listed; the count is always exact.
    /// </summary>
    public static (int Count, IReadOnlyList<string> Listed) Compare(
        IReadOnlyList<WordParagraphLook> expected,
        IReadOnlyList<WordParagraphLook> actual,
        int max = 12)
    {
        ArgumentNullException.ThrowIfNull(expected);
        ArgumentNullException.ThrowIfNull(actual);
        List<string> listed = new();
        int count = 0;
        void Note(string difference)
        {
            count++;
            if (listed.Count < max)
            {
                listed.Add(difference);
            }
        }

        if (expected.Count != actual.Count)
        {
            Note(string.Format(CultureInfo.InvariantCulture, "paragraphs {0} vs {1}", expected.Count, actual.Count));
        }

        int shared = Math.Min(expected.Count, actual.Count);
        for (int i = 0; i < shared; i++)
        {
            WordParagraphLook e = expected[i];
            WordParagraphLook a = actual[i];
            string where = "p" + (i + 1).ToString(CultureInfo.InvariantCulture) + " ";
            if (!string.Equals(e.Text, a.Text, StringComparison.Ordinal))
            {
                Note(where + "text " + Q149Html.Hash(e.Text) + "/" + e.Text.Length + " vs " + Q149Html.Hash(a.Text) + "/" + a.Text.Length);
            }

            Field(where + "topBorder", e.TopBorder, a.TopBorder);
            Field(where + "style", e.Style, a.Style);
            Field(where + "font", e.Font, a.Font);
            Number(where + "size", e.Size, a.Size);
            Field(where + "bold", e.Bold, a.Bold);
            Field(where + "italic", e.Italic, a.Italic);
            Field(where + "color", e.Color, a.Color);
            Field(where + "align", e.Alignment, a.Alignment);
            Number(where + "before", e.SpaceBefore, a.SpaceBefore);
            Number(where + "after", e.SpaceAfter, a.SpaceAfter);
            Number(where + "line", e.LineSpacing, a.LineSpacing);
            Number(where + "indent", e.LeftIndent, a.LeftIndent);
            Field(where + "shapes", e.InlineShapes, a.InlineShapes);
            Number(where + "shapeW", e.ShapeWidth, a.ShapeWidth);
            Number(where + "shapeH", e.ShapeHeight, a.ShapeHeight);
        }

        return (count, listed);

        void Field<T>(string what, T e, T a)
        {
            if (!EqualityComparer<T>.Default.Equals(e, a))
            {
                Note(string.Format(CultureInfo.InvariantCulture, "{0} {1} vs {2}", what, e, a));
            }
        }

        void Number(string what, double e, double a)
        {
            if (Math.Abs(e - a) > 0.05)
            {
                Note(string.Format(CultureInfo.InvariantCulture, "{0} {1} vs {2}", what, e, a));
            }
        }
    }
}
