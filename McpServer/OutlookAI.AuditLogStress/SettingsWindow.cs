// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
using System.Security.AccessControl;
using System.Security.Principal;
using System.Text;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using Microsoft.Win32.SafeHandles;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;
using OutlookAI.TaskPane;

namespace OutlookAI
{
    /// <summary>What OutlookAI Settings asks of the add-in itself. No Outlook runs here, so it does not know the profile.</summary>
    internal static class ThisAddIn
    {
        internal static string? RunningProfile()
        {
            return null;
        }
    }
}

namespace OutlookAI.AuditLogStress
{
    /// <summary>
    /// This program's .NET Framework build. It opens OutlookAI Settings as a click on its button does, from the add-in's own
    /// files, which it compiles: a control that is used before it is made keeps the whole window away, and the add-in
    /// itself loads only in an Outlook (<c>T1/SettingsWindowOpensTests</c>). HKEY_CURRENT_USER is an empty key of this
    /// process's own meanwhile, so the window finds no installed OutlookAI and changes nothing, or the one of a test.
    /// <code>
    /// settings-window &lt;mailboxes left out&gt; [locked]
    ///     opens it and says what it shows; locked: after Outlook settings that an earlier OutlookAI locked were unlocked, at
    ///     the second of two starts.
    /// settings-window apps &lt;install folder&gt;
    ///     uses the approval box of the AI apps tab twice while the RegisterAI of that folder runs, and closes the window.
    /// settings-window lock
    ///     locks them for the user who runs it, on the Exchange test machine alone (T2/LiveEarlierPolicyRemovalTests).
    /// read-file &lt;path&gt;
    ///     reads an attachment as the add-in does, in its .NET, and says its text or why it goes by name only.
    /// </code>
    /// </summary>
    internal static class SettingsWindow
    {
        private const int CloseIt = 0x0010;
        private const int WheelTurned = 0x020A;
        private const int KeyDown = 0x0100;
        private const int FirstVisibleLine = 0x00CE;
        private const int ThemeChanged = 0x031A;
        private static readonly IntPtr CurrentUser = new IntPtr(unchecked((int)0x80000001));

        private static int Main(string[] args)
        {
            try
            {
                if (args.Length == 2 && args[0] == "settings-window" && args[1] == "lock")
                {
                    return LockOnTheExchangeMachine(Console.Out.WriteLine);
                }

                if (args.Length == 3 && args[0] == "settings-window" && args[1] == "apps")
                {
                    return InAnOwnRegistry(() => UseABoxTwiceAndClose(args[2], Console.Out.WriteLine));
                }

                if ((args.Length == 2 || (args.Length == 3 && args[2] == "locked")) && args[0] == "settings-window")
                {
                    return Open(int.Parse(args[1], CultureInfo.InvariantCulture), args.Length == 3, Console.Out.WriteLine);
                }

                if (args.Length == 2 && args[0] == "read-file")
                {
                    DraftFile file = new DraftFileReader((picture, view) => null).Attachment("a.docx", ContentSource.Of(File.ReadAllBytes(args[1])));
                    Console.Out.WriteLine(file.OnlyName ?? file.Text);
                    return 0;
                }

                Console.Error.WriteLine("usage: settings-window <mailboxes left out> [locked] | settings-window apps <install folder> | settings-window lock | read-file <path>");
                return 2;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("failed: " + ex);
                return 1;
            }
        }

        /// <summary>Does the work on a thread for windows, with an empty key as HKEY_CURRENT_USER.</summary>
        private static int InAnOwnRegistry(Func<int> work)
        {
            string name = @"Software\OutlookAI-SettingsWindow-" + Guid.NewGuid().ToString("N");
            using (RegistryKey own = Registry.CurrentUser.CreateSubKey(name))
            {
                Redirect(own.Handle);
            }

            try
            {
                return OnAThreadForWindows(work);
            }
            finally
            {
                using (SafeRegistryHandle back = new SafeRegistryHandle(IntPtr.Zero, false))
                {
                    Redirect(back);
                }

                Registry.CurrentUser.DeleteSubKeyTree(name, false);
            }
        }

        /// <summary>Says "opened" with what it shows, or why it did not open; 0 when it opened.</summary>
        private static int Open(int leftOut, bool locked, Action<string> say)
        {
            return InAnOwnRegistry(() =>
            {
                for (int i = 1; i <= leftOut; i++)
                {
                    new LeftOutMailboxesRegistry().LeaveOut(new LeftOutMailbox
                    {
                        StoreEntryId = "AA" + i.ToString("X2", CultureInfo.InvariantCulture),
                        Name = "Archive " + i.ToString(CultureInfo.InvariantCulture),
                        Reason = "keptOnlyPartly",
                        SinceUtc = DateTime.UtcNow,
                    });
                }

                if (locked)
                {
                    LockAndUnlock(say);
                }

                return Show(say);
            });
        }

        /// <summary>
        /// Clears the approval box while RegisterAI is asked what the apps hold, ticks it again while it registers, and closes the
        /// window. What was asked of RegisterAI stands in the file it writes (<c>T1/SettingsWindowOpensTests</c>).
        /// </summary>
        private static int UseABoxTwiceAndClose(string installDir, Action<string> say)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(AddInServerContract.AppKeyPath))
            {
                key.SetValue(AddInServerContract.InstallDirValueName, installDir);
            }

            string? problem = SettingsDialog.ShowSettings();
            if (problem != null)
            {
                say(problem);
                return 1;
            }

            string calls = Path.Combine(installDir, "RegisterAI", "calls.txt");
            CheckBox box = (CheckBox)Find(Application.OpenForms.OfType<SettingsDialog>().Single(), "approval box", c => c.Name == "chkToolsWithoutAsking");
            say("asked what the apps hold: " + Comes(() => Count(calls, "status ") == 1));
            box.Checked = false;
            say("registered: " + Comes(() => Count(calls, "register ") == 1));
            box.Checked = true;
            SettingsDialog.CloseIfOpen();
            say("closed: " + !SettingsDialog.IsOpen);
            say("registered again: " + Comes(() => Count(calls, "register ") == 2));
            say("all ended: " + Comes(() => Count(calls, "ended") == Count(calls, "") - Count(calls, "ended")));
            return 0;
        }

        private static int Count(string file, string start)
        {
            if (!File.Exists(file))
            {
                return 0;
            }

            using (StreamReader reader = new StreamReader(new FileStream(file, FileMode.Open, FileAccess.Read, FileShare.ReadWrite)))
            {
                return reader.ReadToEnd().Split(new[] { "\r\n" }, StringSplitOptions.RemoveEmptyEntries).Count(l => l.StartsWith(start, StringComparison.Ordinal));
            }
        }

        /// <summary>Whether it comes true within 20 seconds, while the window works on.</summary>
        private static bool Comes(Func<bool> condition)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (!condition())
            {
                if (clock.Elapsed > TimeSpan.FromSeconds(20))
                {
                    return false;
                }

                Application.DoEvents();
                Thread.Sleep(20);
            }

            return true;
        }

        /// <summary>
        /// The policy of an earlier OutlookAI on the settings of the person who runs this, for <c>T2/LiveEarlierPolicyRemovalTests</c>
        /// and on the test machine it runs on alone. Only an administrator can.
        /// </summary>
        private static int LockOnTheExchangeMachine(Action<string> say)
        {
            if (!Environment.MachineName.StartsWith("OAI-EXCHANGE", StringComparison.OrdinalIgnoreCase))
            {
                say("refused: this changes the Outlook settings of the person who runs it, so it runs on the Exchange test machine alone");
                return 2;
            }

            using (RegistryKey? policy = Registry.CurrentUser.OpenSubKey(CachedModeSettings.Keys().GroupPolicy))
            {
                if (policy != null && policy.ValueCount > 0)
                {
                    say("refused: a policy stands there already");
                    return 1;
                }
            }

            LockAsAnEarlierOutlookAI();
            say("locked");
            return 0;
        }

        /// <summary>
        /// The Cached Mode values and their records as OutlookAI 3.0.0.319 to 3.1.0.325 wrote them, in a key that the person may
        /// change, as on a PC where it could write them.
        /// </summary>
        private static void LockAsAnEarlierOutlookAI()
        {
            string key = CachedModeSettings.Keys().GroupPolicy;
            foreach (TuningEntry entry in CachedModeSettings.CatalogEntries())
            {
                Registry.SetValue(@"HKEY_CURRENT_USER\" + key, entry.ValueName, entry.DefaultDesired);
                foreach (string record in new[] { TuningReconciler.DesiredKeyPath, TuningReconciler.AppliedKeyPath })
                {
                    Registry.SetValue(@"HKEY_CURRENT_USER\" + record, CachedModeSettings.EarlierPolicyEntryIdPrefix + entry.ValueName, entry.DefaultDesired);
                }
            }

            ChangeRights(key, rights => rights.AddAccessRule(Rule(RegistryRights.FullControl, AccessControlType.Allow)));
        }

        private static void ChangeRights(string keyPath, Action<RegistrySecurity> change)
        {
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(keyPath, RegistryKeyPermissionCheck.ReadWriteSubTree,
                RegistryRights.ReadPermissions | RegistryRights.ChangePermissions) ?? throw new InvalidOperationException("there is no key " + keyPath))
            {
                RegistrySecurity rights = key.GetAccessControl();
                change(rights);
                key.SetAccessControl(rights);
            }
        }

        private static RegistryAccessRule Rule(RegistryRights rights, AccessControlType type)
        {
            return new RegistryAccessRule(WindowsIdentity.GetCurrent().User, rights, type);
        }

        /// <summary>
        /// Two starts of Outlook as the add-in makes them: at the first one Windows refuses the change and the window is opened, at
        /// the second it does not. The start before both writes everything else that OutlookAI keeps, which asks for a restart too.
        /// </summary>
        private static void LockAndUnlock(Action<string> say)
        {
            Start();
            LockAsAnEarlierOutlookAI();
            string policy = CachedModeSettings.Keys().GroupPolicy;
            RegistryAccessRule noChange = Rule(RegistryRights.SetValue, AccessControlType.Deny);
            ChangeRights(policy, rights => rights.AddAccessRule(noChange));
            Start();
            string? problem = SettingsDialog.ShowSettings();
            say(problem ?? WhatIsLocked(Opened()));
            SettingsDialog.CloseIfOpen();
            ChangeRights(policy, rights => rights.RemoveAccessRule(noChange));
            Start();
        }

        private static void Start()
        {
            OutlookTuningService.ReconcileOnStartup();
            OutlookTuningService.UnlockEarlierPolicy();
        }

        private static string WhatIsLocked(Form window)
        {
            Application.DoEvents();
            Control why = Find(window, "line on what is locked", c => c.Name == "lblStillLocked");
            return Below(window).OfType<ComboBox>().Count(c => c.Name.StartsWith("cmbCachedMode", StringComparison.Ordinal) && c.Enabled) + " of the settings can be changed, the line on a restart is "
                + (Find(window, "restart line", c => c.Name == "lblRestart").Visible ? "shown" : "hidden") + ", what is locked: " + (why.Visible ? why.Text : "nothing");
        }

        private static int Show(Action<string> say)
        {
            Swallowed swallowed = new Swallowed();
            Debug.Listeners.Add(swallowed);
            string? problem = SettingsDialog.ShowSettings();
            if (problem == null)
            {
                Form window = Opened();
                TabControl tabs = Find(window, "tab control", c => c is TabControl) as TabControl ?? throw new InvalidOperationException();
                Panel rows = (Panel)Find(window, "leftOutScroller", c => c.Name == "leftOutScroller");
                Application.DoEvents();
                say("opened: rows of mailboxes left out " + (rows.Visible ? "shown, " + rows.Controls[0].Controls.OfType<TableLayoutPanel>().Count() : "hidden")
                    + ", room for them " + (rows.Visible && rows.Height > 0 ? "yes" : "no"));
                say(WhatIsLocked(window));
                foreach (TabPage page in tabs.TabPages)
                {
                    tabs.SelectedTab = page;
                    Application.DoEvents();
                    say("tab: " + page.Text);
                }

                LookForTheLastRule(window, tabs, say);
                LoadTheStyleAnew(say);
                TurnTheWheelOverEveryList(window, tabs, say);
                TurnTheWheelOverEveryBox(tabs, say);
                TurnEveryTickBoxOver(tabs, say);
                int said = swallowed.Lines.Count;
                HaveWindowsRefuse(window, tabs, say);
                PostWorkThatFails(window, say);
                swallowed.Lines.RemoveRange(said, swallowed.Lines.Count - said);
                TypeAnIdThatCannotBeOne(window, tabs, say);
                CloseWithAButtonWithoutAName(window, tabs, say);
                RestoreTheButtons(say);
                KeepWhatIsTyped(Opened(), say);
            }

            foreach (string line in swallowed.Lines)
            {
                say("written to the debugger: " + line);
            }

            say(problem ?? "closed: " + (SettingsDialog.IsOpen ? "no" : "yes"));
            return problem == null ? 0 : 1;
        }

        /// <summary>
        /// Tells Windows Forms that Windows loaded its drawing style anew, as it does for another scale of the screen. What was
        /// painted just before has no edges then, so the window has to be painted again. This shows only that it was asked to:
        /// no window is painted where nobody is signed in.
        /// </summary>
        private static void LoadTheStyleAnew(Action<string> say)
        {
            int asked = 0;
            EventHandler count = (s, e) => asked++;
            ThemeService.ThemeChanged += count;
            NativeWindows.EnumWindows((h, l) =>
            {
                StringBuilder name = new StringBuilder(256);
                NativeWindows.GetClassNameW(h, name, name.Capacity);
                NativeWindows.GetWindowThreadProcessId(h, out uint process);
                if (process == NativeWindows.GetCurrentProcessId() && name.ToString().StartsWith(".NET-BroadcastEventWindow", StringComparison.Ordinal))
                {
                    SendMessage(h, ThemeChanged, IntPtr.Zero, IntPtr.Zero);
                }

                return true;
            }, IntPtr.Zero);
            Application.DoEvents();
            ThemeService.ThemeChanged -= count;
            say("the drawing style loaded anew: " + (asked == 0 ? "nobody was told to paint again" : "told to paint again"));
        }

        /// <summary>One notch of the mouse wheel over every list, as Windows sends it, and then the arrow key.</summary>
        private static void TurnTheWheelOverEveryList(Form window, TabControl tabs, Action<string> say)
        {
            // So low that every page scrolls.
            window.MinimumSize = Size.Empty;
            window.Height = 300;
            foreach (TabPage tab in tabs.TabPages)
            {
                tabs.SelectedTab = tab;
                foreach (ComboBox list in Below(tab).OfType<ComboBox>().Where(c => c.Visible && c.Enabled))
                {
                    list.SelectedIndex = 0;
                    Panel page = Above(list).OfType<Panel>().First(p => p.AutoScroll);
                    page.AutoScrollPosition = Point.Empty;
                    SendMessage(list.Handle, WheelTurned, new IntPtr(-120 << 16), IntPtr.Zero);
                    int wheel = list.SelectedIndex;
                    SendMessage(list.Handle, KeyDown, new IntPtr((int)Keys.Down), IntPtr.Zero);
                    say("list: " + list.Name + ", the wheel " + (wheel == 0 ? "left it" : "changed it")
                        + " and " + (page.AutoScrollPosition.Y < 0 ? "scrolled the page" : "left the page")
                        + ", the arrow key " + (list.SelectedIndex == wheel ? "left it" : "changed it"));
                }
            }
        }

        /// <summary>One notch over every text box of several lines on a page that scrolls: with more lines than fit, and one.</summary>
        private static void TurnTheWheelOverEveryBox(TabControl tabs, Action<string> say)
        {
            foreach (TabPage tab in tabs.TabPages)
            {
                tabs.SelectedTab = tab;
                foreach (TextBox box in Below(tab).OfType<TextBox>().Where(c => c.Multiline && c.Visible && c.Enabled))
                {
                    Panel? page = Above(box).OfType<Panel>().FirstOrDefault(p => p.AutoScroll);
                    if (page == null)
                    {
                        continue;
                    }

                    string before = box.Text;
                    box.Text = string.Join("\r\n", Enumerable.Range(1, 200));
                    string many = WhatTheWheelScrolls(box, page);
                    box.Text = "One line.";
                    say("box: " + box.Name + ", 200 lines: " + many + ", one line: " + WhatTheWheelScrolls(box, page));
                    box.Text = before;
                }
            }
        }

        private static string WhatTheWheelScrolls(TextBox box, Panel page)
        {
            page.AutoScrollPosition = Point.Empty;
            SendMessage(box.Handle, WheelTurned, new IntPtr(-120 << 16), IntPtr.Zero);
            bool itself = SendMessage(box.Handle, FirstVisibleLine, IntPtr.Zero, IntPtr.Zero) != IntPtr.Zero;
            bool scrolled = page.AutoScrollPosition.Y < 0;
            return itself ? scrolled ? "itself and the page" : "itself" : scrolled ? "the page" : "nothing";
        }

        /// <summary>
        /// The text that goes with every request is shown whole, at the window's first width and at its smallest. Asked of the place
        /// of its last character: a box without the keyboard does not scroll to its end when it is told to.
        /// </summary>
        private static void LookForTheLastRule(Form window, TabControl tabs, Action<string> say)
        {
            tabs.SelectedTab = Tab(tabs, "Prompts");
            Application.DoEvents();
            TextBox box = (TextBox)Find(window, "prompt", IsPrompt);
            int opened = window.Width;
            foreach (int width in new[] { opened, window.MinimumSize.Width })
            {
                window.Width = width;
                Application.DoEvents();
                int end = box.GetPositionFromCharIndex(box.TextLength - 1).Y + TextRenderer.MeasureText("x", box.Font).Height;
                say("always sent, " + (width == window.MinimumSize.Width ? "at the smallest width" : "as the window opens") + ": "
                    + (end <= box.ClientSize.Height ? "all of it shows" : end - box.ClientSize.Height + " pixels do not show"));
            }

            window.Width = opened;
        }

        /// <summary>Every tick box over and back, with the values of OutlookAI's own that change each time.</summary>
        private static void TurnEveryTickBoxOver(TabControl tabs, Action<string> say)
        {
            bool first = true;
            foreach (TabPage tab in tabs.TabPages)
            {
                tabs.SelectedTab = tab;
                foreach (CheckBox box in Below(tab).OfType<CheckBox>().Where(c => c.Visible && c.Enabled).ToList())
                {
                    if (first)
                    {
                        // The first time OutlookAI writes all it keeps, and not only the value of this box.
                        WhatChanges(() => box.Checked = !box.Checked);
                        WhatChanges(() => box.Checked = !box.Checked);
                        first = false;
                    }

                    say("tick box: " + box.Name + (box.Checked ? ", on" : ", off") + ", then " + WhatChanges(() => box.Checked = !box.Checked)
                        + ", then " + WhatChanges(() => box.Checked = !box.Checked));
                }
            }
        }

        private static string WhatChanges(Action change)
        {
            Dictionary<string, string> before = OwnValues();
            change();
            Application.DoEvents();
            return string.Join(" and ", OwnValues().Where(v => !before.TryGetValue(v.Key, out string? was) || was != v.Value).Select(v => v.Key + " " + v.Value));
        }

        /// <summary>What a person chose. Two values that OutlookAI keeps for itself are left out: a restart is due, and its last look.</summary>
        private static Dictionary<string, string> OwnValues()
        {
            string[] itsOwn = { AddInServerContract.TuningRestartNeededValueName, AddInServerContract.TuningLastReconcileUtcValueName };
            Dictionary<string, string> values = new Dictionary<string, string>();
            foreach (string path in new[] { AddInServerContract.AppKeyPath, AddInServerContract.TuningKeyPath, AddInServerContract.McpClientsKeyPath })
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(path))
                {
                    foreach (string name in key == null ? Array.Empty<string>() : key.GetValueNames().Except(itsOwn))
                    {
                        values[name] = Convert.ToString(key!.GetValue(name), CultureInfo.InvariantCulture);
                    }
                }
            }

            return values;
        }

        /// <summary>A choice that Windows does not let OutlookAI store: what shows is what is stored, and the footer says so.</summary>
        private static void HaveWindowsRefuse(Form window, TabControl tabs, Action<string> say)
        {
            tabs.SelectedTab = Tab(tabs, "Claude Code");
            RegistryAccessRule noChange = Rule(RegistryRights.SetValue, AccessControlType.Deny);
            ChangeRights(AddInServerContract.AppKeyPath, rights => rights.AddAccessRule(noChange));
            string footer() => ", " + Find(window, "footer line", c => c.Name == "lblStatus").Text;
            foreach (string name in new[] { "chkDraftFiles", "chkAutoSignature" })
            {
                CheckBox box = (CheckBox)Find(window, name, c => c.Name == name);
                bool was = box.Checked;
                box.Checked = !was;
                say("not stored: " + name + (box.Checked == was ? " went back" : " stayed as it was put") + footer());
            }

            ComboBox model = (ComboBox)Find(window, "model", c => c.Name == "cmbModel");
            int shown = model.SelectedIndex;
            model.SelectedIndex = shown == 1 ? 2 : 1;
            say("not stored: cmbModel" + (model.SelectedIndex == shown ? " went back" : " stayed as it was put") + footer());
            ChangeRights(AddInServerContract.AppKeyPath, rights => rights.RemoveAccessRule(noChange));
        }

        /// <summary>
        /// Work handed to the window's thread that fails ends there. In Outlook's message loop, Windows Forms would show a window
        /// for it with a button that ends Outlook.
        /// </summary>
        private static void PostWorkThatFails(Form window, Action<string> say)
        {
            int left = 0;
            ThreadExceptionEventHandler count = (s, e) => left++;
            Application.ThreadException += count;
            UiThread.Post(window, false, () => throw new InvalidOperationException("for this test"));
            Application.DoEvents();
            Application.ThreadException -= count;
            say("posted work that fails: " + (left == 0 ? "ends there" : "reaches the message loop"));
        }

        /// <summary>An id that is refused stays in its box with the line that says why, also when "Apply now" looks at the rest.</summary>
        private static void TypeAnIdThatCannotBeOne(Form window, TabControl tabs, Action<string> say)
        {
            const string typed = "claude opus";
            tabs.SelectedTab = Tab(tabs, "Claude Code");
            ComboBox model = (ComboBox)Find(window, "model", c => c.Name == "cmbModel");
            Control id = Find(window, "model id", c => c.Name == "txtModel");
            model.SelectedIndex = model.Items.Count - 1;
            id.Text = typed;
            Press(window, "btnApply");
            say("a model id that cannot be one, after Apply now: " + (id.Visible && id.Text == typed ? "still in its box" : "gone")
                + (Find(window, "note on the model", c => c.Name == "lblModelNote").Visible ? ", with why" : ", without why"));
            model.SelectedIndex = 0;
        }

        /// <summary>
        /// Outlook closes while a button has no name, which cannot be stored. Nobody is there for a message, and Outlook would wait
        /// for it: the window goes, the button keeps the name it had, and everything else that was typed is stored.
        /// </summary>
        private static void CloseWithAButtonWithoutAName(Form window, TabControl tabs, Action<string> say)
        {
            tabs.SelectedTab = Tab(tabs, "Buttons");
            ListBox buttons = (ListBox)Find(window, "list of buttons", c => c.Name == "lstButtons");
            Control name = Find(window, "name of a button", c => c.Name == "txtName");
            buttons.SelectedIndex = 0;
            string first = name.Text;
            name.Text = "";
            Press(window, "btnAdd");
            name.Text = "Mine";
            Press(window, "btnAdd");
            name.Text = " ";
            Find(window, "prompt", IsPrompt).Text = "Typed beside it.";
            bool message = ClosesAMessageDuring(SettingsDialog.CloseIfOpen);

            string left = SettingsDialog.IsOpen ? "the window is still there" : "the window is gone";
            SettingsDialog.ShowSettings();
            string[] now = ((ListBox)Find(Opened(), "list of buttons", c => c.Name == "lstButtons")).Items.Cast<string>().ToArray();
            say("closed with a button without a name: " + (message ? "a message" : "no message") + ", " + left + ", the first button "
                + (now[0] == first ? "has its name" : "is " + now[0]) + ", after the six: " + string.Join(" and ", now.Skip(6))
                + ", the other text " + (Find(Opened(), "prompt", IsPrompt).Text == "Typed beside it." ? "kept" : "gone"));
        }

        /// <summary>
        /// The six buttons as they came are stored as no list at all, so that an update can add one to them.
        /// </summary>
        private static void RestoreTheButtons(Action<string> say)
        {
            Form window = Opened();
            TabControl tabs = (TabControl)Find(window, "tab control", c => c is TabControl);
            tabs.SelectedTab = Tab(tabs, "Buttons");
            Press(window, "btnRestoredefaultbuttons");
            Press(window, "btnApply");
            say("the default buttons restored: " + (Registry.GetValue(@"HKEY_CURRENT_USER\" + PromptStore.KeyPath, PromptStore.ButtonsValueName, null) == null ? "no list stored" : "a list stored"));
        }

        /// <summary>Whether a message box came up while <paramref name="work"/> ran; each is closed, as it holds the thread that shows it.</summary>
        private static bool ClosesAMessageDuring(Action work)
        {
            bool came = false;
            using (ManualResetEventSlim over = new ManualResetEventSlim())
            {
                Thread watch = new Thread(() =>
                {
                    while (!over.Wait(100))
                    {
                        NativeWindows.EnumWindows((h, l) =>
                        {
                            StringBuilder name = new StringBuilder(256);
                            NativeWindows.GetClassNameW(h, name, name.Capacity);
                            NativeWindows.GetWindowThreadProcessId(h, out uint process);
                            if (process == NativeWindows.GetCurrentProcessId() && name.ToString() == "#32770")
                            {
                                came = true;
                                SendMessage(h, CloseIt, IntPtr.Zero, IntPtr.Zero);
                            }

                            return true;
                        }, IntPtr.Zero);
                    }
                });
                watch.Start();
                work();
                over.Set();
                watch.Join();
            }

            return came;
        }

        private static void Press(Form window, string button)
        {
            ((Button)Find(window, button, c => c.Name == button)).PerformClick();
            Application.DoEvents();
        }

        private static TabPage Tab(TabControl tabs, string text)
        {
            return tabs.TabPages.Cast<TabPage>().Single(page => page.Text == text);
        }

        private static Form Opened()
        {
            return Application.OpenForms.OfType<SettingsDialog>().Single();
        }

        /// <summary>What was typed on the Prompts tab is there again after the window closed as it does when Outlook closes.</summary>
        private static void KeepWhatIsTyped(Form window, Action<string> say)
        {
            const string typed = "Typed, and not applied.";
            Find(window, "prompt", IsPrompt).Text = typed;
            SettingsDialog.CloseIfOpen();
            string? problem = SettingsDialog.ShowSettings();
            say("typed and closed: " + (problem ?? (Find(Opened(), "prompt", IsPrompt).Text == typed ? "kept" : "gone")));
            SettingsDialog.CloseIfOpen();
        }

        private static bool IsPrompt(Control control)
        {
            return control.Name == "txtSectionPreamble";
        }

        private static IEnumerable<Control> Above(Control child)
        {
            for (Control? up = child.Parent; up != null; up = up.Parent)
            {
                yield return up;
            }
        }

        private static Control Find(Control parent, string what, Func<Control, bool> isIt)
        {
            return Below(parent).FirstOrDefault(isIt) ?? throw new InvalidOperationException("the window has no " + what);
        }

        private static IEnumerable<Control> Below(Control parent)
        {
            return parent.Controls.Cast<Control>().SelectMany(c => new[] { c }.Concat(Below(c)));
        }

        /// <summary>Windows Forms needs a single-threaded apartment, which this program's own thread is not.</summary>
        private static int OnAThreadForWindows(Func<int> work)
        {
            int result = 0;
            ExceptionDispatchInfo? failed = null;
            Thread thread = new Thread(() =>
            {
                try
                {
                    result = work();
                }
                catch (Exception ex)
                {
                    failed = ExceptionDispatchInfo.Capture(ex);
                }
            });
            thread.SetApartmentState(ApartmentState.STA);
            thread.Start();
            thread.Join();
            failed?.Throw();
            return result;
        }

        private static void Redirect(SafeRegistryHandle to)
        {
            int error = RegOverridePredefKey(CurrentUser, to);
            if (error != 0)
            {
                throw new Win32Exception(error);
            }
        }

        [DllImport("user32.dll", CharSet = CharSet.Unicode)]
        private static extern IntPtr SendMessage(IntPtr window, int message, IntPtr wParam, IntPtr lParam);

        [DllImport("advapi32.dll")]
        private static extern int RegOverridePredefKey(IntPtr key, SafeRegistryHandle newKey);

        /// <summary>
        /// What the add-in writes to the debugger where it catches a failure: each line is a part of the window that is missing.
        /// </summary>
        private sealed class Swallowed : TraceListener
        {
            internal List<string> Lines { get; } = new List<string>();

            public override void Write(string? message)
            {
                WriteLine(message);
            }

            public override void WriteLine(string? message)
            {
                lock (Lines)
                {
                    Lines.Add((message ?? string.Empty).Replace("\r\n", " | "));
                }
            }
        }
    }
}
