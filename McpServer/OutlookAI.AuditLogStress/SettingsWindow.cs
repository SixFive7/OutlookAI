// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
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
    /// process's own meanwhile, so the window finds no installed OutlookAI and changes nothing.
    /// <code>
    /// settings-window &lt;mailboxes left out&gt; [locked]
    ///     opens it and says what it shows; locked: after Outlook settings that an earlier OutlookAI locked were unlocked, at
    ///     the second of two starts.
    /// settings-window lock
    ///     locks them for the user who runs it, on the Exchange test machine alone (T2/LiveEarlierPolicyRemovalTests).
    /// </code>
    /// </summary>
    internal static class SettingsWindow
    {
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

                if ((args.Length == 2 || (args.Length == 3 && args[2] == "locked")) && args[0] == "settings-window")
                {
                    return Open(int.Parse(args[1], CultureInfo.InvariantCulture), args.Length == 3, Console.Out.WriteLine);
                }

                Console.Error.WriteLine("usage: settings-window <mailboxes left out> [locked] | settings-window lock");
                return 2;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("failed: " + ex);
                return 1;
            }
        }

        /// <summary>Says "opened" with what it shows, or why it did not open; 0 when it opened.</summary>
        private static int Open(int leftOut, bool locked, Action<string> say)
        {
            string name = @"Software\OutlookAI-SettingsWindow-" + Guid.NewGuid().ToString("N");
            using (RegistryKey own = Registry.CurrentUser.CreateSubKey(name))
            {
                Redirect(own.Handle);
            }

            try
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

                return OnAThreadForWindows(() =>
                {
                    if (locked)
                    {
                        LockAndUnlock(say);
                    }

                    return Show(say);
                });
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
                RegistryRights.ReadPermissions | RegistryRights.ChangePermissions) ?? throw new InvalidOperationException("the policy key is gone"))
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
            say(problem ?? WhatIsLocked(Application.OpenForms.OfType<SettingsDialog>().Single()));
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
                Form window = Application.OpenForms.OfType<SettingsDialog>().Single();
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

                LoadTheStyleAnew(say);
                TurnTheWheelOverEveryList(window, tabs, say);
                TurnTheWheelOverEveryBox(tabs, say);
                KeepWhatIsTyped(window, say);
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

        /// <summary>What was typed on the Prompts tab is there again after the window closed as it does when Outlook closes.</summary>
        private static void KeepWhatIsTyped(Form window, Action<string> say)
        {
            const string typed = "Typed, and not applied.";
            Find(window, "prompt", IsPrompt).Text = typed;
            SettingsDialog.CloseIfOpen();
            string? problem = SettingsDialog.ShowSettings();
            say("typed and closed: " + (problem ?? (Find(Application.OpenForms.OfType<SettingsDialog>().Single(), "prompt", IsPrompt).Text == typed ? "kept" : "gone")));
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
