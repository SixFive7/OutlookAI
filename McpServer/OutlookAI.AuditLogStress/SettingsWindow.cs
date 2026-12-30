using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Drawing;
using System.Globalization;
using System.Linq;
using System.Runtime.ExceptionServices;
using System.Runtime.InteropServices;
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
    /// <summary>What OutlookAI Settings asks of the add-in itself, where no Outlook runs: it does not know the profile.</summary>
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
    /// Opens OutlookAI Settings as a click on its button does, from the add-in's own files, which this program's .NET
    /// Framework build compiles: a control that is used before it is made keeps the whole window away, and the add-in
    /// itself loads only in an Outlook (<c>T1/SettingsWindowOpensTests</c>). HKEY_CURRENT_USER is an empty key of this
    /// process's own meanwhile, so the window finds no installed OutlookAI and changes nothing.
    /// </summary>
    internal static class SettingsWindow
    {
        private const int WheelTurned = 0x020A;
        private const int KeyDown = 0x0100;
        private const int FirstVisibleLine = 0x00CE;
        private const int ThemeChanged = 0x031A;
        private static readonly IntPtr CurrentUser = new IntPtr(unchecked((int)0x80000001));

        /// <summary>Says "opened" with what it shows, or why it did not open; 0 when it opened.</summary>
        internal static int Open(int leftOut, Action<string> say)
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

                return OnAThreadForWindows(() => Show(say));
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
        /// Tells Windows Forms, and no window of ours, that Windows loaded its drawing style anew, as it does for another scale
        /// of the screen: what was painted just before came out without edges, so the window has to be painted again. Whether
        /// it was asked to is all that shows here: no window is painted where nobody is signed in.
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

        /// <summary>One notch of the mouse wheel over every list there is, as Windows sends it, and then the arrow key.</summary>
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

        /// <summary>One notch over every text box of several lines on a page that scrolls: with more lines than it shows, and with one.</summary>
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

        /// <summary>What is typed on the Prompts tab is there again after the window closed as it does when Outlook closes.</summary>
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

        /// <summary>Windows Forms wants a single-threaded apartment, which this program's own thread is not.</summary>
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

        /// <summary>What the add-in's guarded blocks write to the debugger where they catch a failure: a part of the window that is missing.</summary>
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
