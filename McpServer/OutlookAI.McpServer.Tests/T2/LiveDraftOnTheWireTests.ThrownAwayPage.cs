using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A measurement for question 223, about something OutlookAI does not do: in an Outlook without a window, Word loaded by
/// Outlook's "Message" page on a mail that is thrown away at once, so that no draft that is kept ever has the page. Whether
/// the drafts after it have their editor by a plain read, how they leave Outlook, whether the thrown-away mail leaves
/// anything behind, and what a person at the keyboard loses - beside what the promotion costs him, which OutlookAI does now.
/// And whether a plain read, which OutlookAI does in an Outlook with a window, takes the keys of a person typing there.
/// </summary>
public sealed partial class LiveDraftOnTheWireTests
{
    private const int TypingIntervalMs = 40;

    /// <summary>Holds the foreground in a start without a window, as the program a person works in.</summary>
    private Q149ForegroundHolder? _person;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "InteractiveDesktop")]
    [Trait("Requires", "Transport")]
    public void WordLoadedByThePageOfAThrownAwayMail_AndTheKeysOfAPersonTypingInOutlook()
    {
        Measure("page-", () =>
        {
            _htmlSource = Source(plain: false);
            _plainSource = Source(plain: true);
            using (Q149ForegroundHolder person = new())
            {
                _person = person;
                try
                {
                    for (int start = 1; start <= 8; start++)
                    {
                        Attempted("page thrown away, start " + start, () =>
                            AfterAThrownAwayPage(start, lockRunOut: start % 2 == 1, askFirst: start > 4, pauseSeconds: start is 3 or 4 ? 180 : 0));
                    }

                    for (int start = 1; start <= 4; start++)
                    {
                        Attempted("promoted, start " + start, () => AfterThePromotion(start, lockRunOut: start % 2 == 1));
                    }
                }
                finally
                {
                    _person = null;
                }
            }

            Attempted("typing, start 1", () => TypingInOutlook(1, pageFirst: false));
            Attempted("typing, start 2", () => TypingInOutlook(2, pageFirst: true));
        });
    }

    /// <summary>One start of Outlook: what fails in it is written down and fails the test at its end, and the next start goes on.</summary>
    private void Attempted(string what, Action start)
    {
        try
        {
            start();
        }
        catch (Exception ex) when (ex is not OutOfMemoryException)
        {
            string row = "PAGE FAILED " + what + ": " + ex.GetType().Name + ": " + ex.Message + "; Outlook "
                + (LiveOutlookRestart.OutlookProcessCount() == 0 ? "is gone" : "runs");
            Say(row);
            _wrong.Add(row);
        }
    }

    /// <summary>
    /// The product's lifetime pin, which its first draft in a window-less Outlook makes: without it the close of the thrown-away
    /// mail's inspector ends Outlook, as the close of any only inspector does (run 20261228-131105, start 1).
    /// </summary>
    private string Pin()
    {
        return _client!.Run((app, ns) =>
        {
            object? pin = ComposeSurface.TryPinProcess((object)app, (object)ns, out string? error);
            ComposeSurface.ForgetPin(pin);
            Q149Com.Release(pin);
            return pin == null ? "no pin made (" + (error ?? "Outlook has an Explorer") + ")" : "pinned";
        });
    }

    private void AfterAThrownAwayPage(int start, bool lockRunOut, bool askFirst, int pauseSeconds)
    {
        StartWithoutAWindow("no window, page thrown away, start " + start.ToString(CultureInfo.InvariantCulture), place =>
        {
            using IDisposable? regime = LockRunOut(lockRunOut);
            string what = "PAGE " + place + " | lock " + (lockRunOut ? "run out" : "as on the machine") + " | ";
            Say(what + Pin());
            if (askFirst)
            {
                Say(what + "a plain read before it: " + ReadTheEditorOfAMailThatIsThrownAway(page: false).What);
            }

            string before = FolderCounts();
            Say(what + Watched(() => ReadTheEditorOfAMailThatIsThrownAway(page: true)));
            string after = FolderCounts();
            Say(what + (before == after ? "no folder has more or fewer items: " + after : "FOLDERS CHANGED from " + before + " to " + after));
            Say(what + "a plain read after it: " + Watched(() => ReadTheEditorOfAMailThatIsThrownAway(page: false)));
            RecordAsPromoted();
            for (int i = 0; i < DraftsOnTheWire.Kinds.Count; i++)
            {
                Mail(place, i + 2, DraftsOnTheWire.Kinds[(start + i) % DraftsOnTheWire.Kinds.Count], Sent);
            }

            if (pauseSeconds > 0)
            {
                Thread.Sleep(TimeSpan.FromSeconds(pauseSeconds));
                Say(what + "a plain read " + pauseSeconds + " s later: " + Watched(() => ReadTheEditorOfAMailThatIsThrownAway(page: false)));
                Mail(place, 6, DraftsOnTheWire.New, Sent);
            }

            Mail(place, 7, DraftsOnTheWire.New, Revised);
        });
    }

    /// <summary>What OutlookAI does now, for the same reading of the foreground.</summary>
    private void AfterThePromotion(int start, bool lockRunOut)
    {
        StartWithoutAWindow("no window, promoted, start " + start.ToString(CultureInfo.InvariantCulture), place =>
        {
            using IDisposable? regime = LockRunOut(lockRunOut);
            Say("PAGE " + place + " | lock " + (lockRunOut ? "run out" : "as on the machine"));
            Mail(place, 1, DraftsOnTheWire.New, Sent);
            Mail(place, 2, DraftsOnTheWire.Reply, Sent);
        });
    }

    private Q149ForegroundLock? LockRunOut(bool set)
    {
        Assert.True(_person!.TakeForeground(), "wire: the person's program did not get the foreground");
        return set ? Q149ForegroundLock.Set(_person, 0, new Q149Attempt("WIRE", 0), Run.Write) : null;
    }

    /// <summary>One step, with the time it took, the windows of Outlook it showed, and how long the person's program was not in front.</summary>
    private string Watched(Func<(string What, long Ms)> step)
    {
        Assert.True(_person!.TakeForeground(), "wire: the person's program did not get the foreground");
        int shows = _windows!.Shows;
        int foreground = _windows.ForegroundToOutlook;
        long mark = _person.Mark();
        (string what, long ms) = step();
        Thread.Sleep(700);
        return what + " in " + ms + " ms, windows shown " + (_windows.Shows - shows) + ", foreground taken " + (_windows.ForegroundToOutlook - foreground) + Away(mark);
    }

    private string Away(long mark) => _person == null
        ? string.Empty
        : ", the person's program not in front for " + _person.AwaySince(mark).SampledAwayMs + " ms";

    /// <summary>A new mail that is never saved: its inspector, never shown, with the page or without; its editor; closed and thrown away.</summary>
    private (string What, long Ms) ReadTheEditorOfAMailThatIsThrownAway(bool page)
    {
        return _client!.Run((app, _) =>
        {
            Stopwatch taken = Stopwatch.StartNew();
            dynamic? item = null;
            dynamic? inspector = null;
            object? document = null;
            try
            {
                item = app.CreateItem(0); // olMailItem
                inspector = item.GetInspector;
                if (page)
                {
                    AddThePage(inspector);
                }

                document = ComposeSurface.ReadEditorDirectly((object)inspector, out string? error);
                string what = document == null ? "no editor (" + error + ")" : "the editor was there, its text " + ComposeDocument.ReadWholeText(document).Length + " long";
                inspector.Close(LiveComposeProbe.OlDiscard);
                return (what, taken.ElapsedMilliseconds);
            }
            finally
            {
                Q149Com.Release(document);
                Q149Com.Release((object?)inspector);
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>
    /// READ-ONLY: how many items each folder at the top of every store holds, the stores and folders by number. By the folders
    /// that are there: <c>GetDefaultFolder</c> makes a folder a store does not have, which put empty Drafts folders in two
    /// bystander stores of the test guest in run 20261228-131105, gone again with its checkpoint.
    /// </summary>
    private string FolderCounts()
    {
        return _client!.Run((_, ns) =>
        {
            List<string> counts = new();
            dynamic stores = ns.Stores;
            for (int i = 1; i <= (int)stores.Count; i++)
            {
                dynamic store = stores[i];
                dynamic root = store.GetRootFolder();
                dynamic folders = root.Folders;
                for (int f = 1; f <= (int)folders.Count; f++)
                {
                    dynamic folder = folders[f];
                    dynamic items = folder.Items;
                    counts.Add(i + "/" + f + "=" + (int)items.Count);
                    Q149Com.Release((object)items);
                    Q149Com.Release((object)folder);
                }

                Q149Com.Release((object)folders);
                Q149Com.Release((object)root);
                Q149Com.Release((object)store);
            }

            Q149Com.Release((object)stores);
            return string.Join(" ", counts);
        });
    }

    /// <summary>Tells the product, in the registry it keeps for the user, that this Outlook hands out its editor.</summary>
    private static void RecordAsPromoted()
    {
        Process[] running = Process.GetProcessesByName("OUTLOOK");
        try
        {
            ProcessStamp outlook = ProcessStamp.Of(Assert.Single(running)) ?? throw new InvalidOperationException("wire: Outlook's start time cannot be read");
            _ = OutlookSessionRegistry.Default.Update(
                state =>
                {
                    SessionRegistryRules.EditorOutcome(state, outlook, DraftEditorRoute.Promote, editorObtained: true, DateTime.UtcNow.Ticks);
                    return 0;
                },
                out _);
        }
        finally
        {
            foreach (Process process in running)
            {
                process.Dispose();
            }
        }
    }

    // ------------------------------------------------------------------ a person typing in Outlook's own window

    /// <summary>
    /// A fresh Outlook with its window, in front, and a key every 40 ms typed into it while a draft is made: by the product,
    /// which reads the editor plainly there, and by the harness's own steps with the page, in turn. None of these is sent.
    /// </summary>
    private void TypingInOutlook(int start, bool pageFirst)
    {
        _windows?.Dispose();
        _windows = null;
        _client?.Dispose();
        _client = null;
        _fixture.ReleaseService();
        LiveComposeProbe.StopOutlook(Run.Settings, Run.Log);
        LiveComposeProbe.EnsureWindowedOutlook(Run.Settings, Run.Log);
        _client = Q149OutlookClient.Connect(new Stopwatch(), allowStart: false);
        IntPtr main = OutlookWindowReadings.Take(Run.Marker).First(f => f.Visible && !f.Minimized && f.Kind == "main").Handle;
        using Q149ForegroundHolder typist = new();
        for (int i = 0; i < 6; i++)
        {
            bool page = i % 2 == 0 ? pageFirst : !pageFirst;
            string kind = i % 4 < 2 ? DraftsOnTheWire.New : DraftsOnTheWire.Reply;
            string label = "page-typing-" + start + "-" + i;
            string token = "TYP" + start + i + Run.Marker;
            string row = "TYPING start " + start + " | draft " + (i + 1) + " | " + kind + " | " + (page ? "with the page" : "plain read, by the product") + " | ";
            Assert.True(ClickOn(main), "wire: Outlook's window did not come to the front, so nobody could type in it");
            FocusWatch focus = new(main);
            typist.StartTyping(TypingIntervalMs, main);
            string? made = null;
            string failed = string.Empty;
            Stopwatch taken = Stopwatch.StartNew();
            try
            {
                Thread.Sleep(400);
                taken.Restart();
                if (page)
                {
                    made = kind == DraftsOnTheWire.New
                        ? Q149Drafts.CreateTaggedDraft(Run, _client, label, htmlBody: null, addressToHub: true).EntryId
                        : Q149Drafts.CreateDerivedWithoutInspector(Run, _client, _htmlSource, _storeId, forward: false, label).EntryId;
                    _ = WriteThroughWord(made, kind, token, page: true);
                }
                else
                {
                    DraftOutcome draft = _wire!.Make(Service, kind, kind == DraftsOnTheWire.New ? null : _htmlSource, token, Run.TaggedSubject(label));
                    made = draft.EntryId;
                    Run.Allow(made);
                    failed = draft.BodyPlacement == "wordEditor" ? string.Empty : "; placed by " + draft.BodyPlacement + " (" + draft.ComposeSurfaceError + ")";
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                failed = "; FAILED " + ex.GetType().Name + ": " + ex.Message;
            }

            long ms = taken.ElapsedMilliseconds;
            Thread.Sleep(700);
            (int Sent, int ToHolder, int Skipped, int Failed, string? SkippedTo)? keys = typist.StopTyping();
            string away = focus.Stop();
            Say(row + ms + " ms, " + keys?.Sent + " keys typed, " + keys?.Skipped + " held back | " + away + " | "
                + (made == null ? "no draft" : TypedInto(made)) + failed);
        }

        // Typed keys count as a person at the keyboard, and nothing closes Outlook's window until he has been away this long.
        Thread.Sleep(TimeSpan.FromSeconds(LiveOutlookRestart.IdleSecondsBeforeClosing + 10));
    }

    /// <summary>A click on the window's status bar, as a person comes back to it: its list has the keyboard then.</summary>
    private static bool ClickOn(IntPtr window)
    {
        for (int i = 0; i < 3; i++)
        {
            if (NativeWindows.GetWindowRect(window, out NativeWindows.RECT at))
            {
                _ = TestInput.Click(at.Left + 220, at.Bottom - 14);
                Thread.Sleep(400);
                if (TestWin32.GetForegroundWindow() == window)
                {
                    return true;
                }
            }
        }

        return false;
    }

    /// <summary>READ-ONLY: where in a stored draft the typist's character stands: its recipients by name, its subject, its text.</summary>
    private string TypedInto(string entryId)
    {
        const char key = Q149ForegroundHolder.TypedKey;
        return _client!.Run((_, ns) =>
        {
            dynamic? item = null;
            dynamic? recipients = null;
            try
            {
                item = ns.GetItemFromID(entryId, _storeId);
                Q149Drafts.RequireOwnUnsentDraft(Run, item);
                recipients = item.Recipients;
                int all = (int)recipients.Count;
                int typed = 0;
                for (int i = 1; i <= all; i++)
                {
                    dynamic recipient = recipients.Item(i);
                    typed += ((string?)recipient.Name ?? string.Empty).Contains(key, StringComparison.Ordinal) ? 1 : 0;
                    Q149Com.Release((object)recipient);
                }

                return "the draft has " + all + " recipient(s), " + typed + " of them typed keys; typed keys in its subject "
                    + ((string?)item.Subject ?? string.Empty).Count(c => c == key) + ", in its text " + ((string?)item.Body ?? string.Empty).Count(c => c == key);
            }
            finally
            {
                Q149Com.Release((object?)recipients);
                Q149Com.Release((object?)item);
            }
        });
    }

    /// <summary>Asks Windows every 5 ms which window has the keyboard, and adds up how long it was not <c>window</c> or one in it.</summary>
    private sealed class FocusWatch
    {
        private readonly IntPtr _window;
        private readonly Thread _thread;
        private readonly SortedDictionary<string, long> _elsewhere = new(StringComparer.Ordinal);
        private volatile bool _ended;
        private int _times;
        private long _ms;

        public FocusWatch(IntPtr window)
        {
            _window = window;
            _thread = new Thread(Watch) { IsBackground = true, Name = "Wire.FocusWatch" };
            _thread.Start();
        }

        public string Stop()
        {
            _ended = true;
            _ = _thread.Join(TimeSpan.FromSeconds(5));
            return "the keyboard was not in his window for " + _ms + " ms, " + _times + " time(s)"
                + (_elsewhere.Count == 0 ? string.Empty : ": " + string.Join(", ", _elsewhere.Select(e => e.Key + " " + e.Value + " ms")));
        }

        private void Watch()
        {
            Stopwatch clock = Stopwatch.StartNew();
            long last = 0;
            bool away = false;
            while (!_ended)
            {
                GUITHREADINFO info = new() { Size = Marshal.SizeOf<GUITHREADINFO>() };
                IntPtr focus = GetGUIThreadInfo(0, ref info) ? info.Focus : IntPtr.Zero;
                IntPtr root = focus == IntPtr.Zero ? IntPtr.Zero : GetAncestor(focus, 2); // GA_ROOT
                long now = clock.ElapsedMilliseconds;
                if (root != _window)
                {
                    string where = root == IntPtr.Zero ? "none" : NativeWindows.ClassNameOf(root) + (NativeWindows.IsWindowVisible(root) ? " (shown)" : " (not shown)");
                    _elsewhere[where] = (_elsewhere.TryGetValue(where, out long so) ? so : 0) + now - last;
                    _ms += now - last;
                    _times += away ? 0 : 1;
                }

                away = root != _window;
                last = now;
                Thread.Sleep(5);
            }
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct GUITHREADINFO
        {
            public int Size;
            public uint Flags;
            public IntPtr Active;
            public IntPtr Focus;
            public IntPtr Capture;
            public IntPtr MenuOwner;
            public IntPtr MoveSize;
            public IntPtr Caret;
            public NativeWindows.RECT CaretPlace;
        }

        [DllImport("user32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetGUIThreadInfo(uint thread, ref GUITHREADINFO info);

        [DllImport("user32.dll")]
        private static extern IntPtr GetAncestor(IntPtr window, uint which);
    }
}
