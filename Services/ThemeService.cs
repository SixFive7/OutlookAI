// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Threading;
using System.Windows.Forms;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    public static class ThemeService
    {
        private static volatile ThemePalette _palette = ThemePalette.Light;

        public static bool IsDarkMode { get { return _palette.IsDark; } }

        public static Color Background { get { return _palette.Background; } }
        public static Color TextBoxBackground { get { return _palette.TextBoxBackground; } }
        public static Color Text { get { return _palette.Text; } }
        public static Color SecondaryText { get { return _palette.SecondaryText; } }
        public static Color Accent { get { return _palette.Accent; } }
        public static Color Border { get { return _palette.Border; } }
        public static Color StatusError { get { return _palette.StatusError; } }
        public static Color StatusSuccess { get { return _palette.StatusSuccess; } }
        public static Color LinkError { get { return _palette.LinkError; } }
        public static Color ButtonFace { get { return _palette.ButtonFace; } }
        public static Color ButtonText { get { return _palette.ButtonText; } }
        public static Color RestingTab { get { return _palette.RestingTab; } }

        /// <summary>
        /// Gives a control, and all that stands in it, the look in force: one place for the pane and OutlookAI Settings. What
        /// the colour of a label means is known to whoever made it, so labels are left alone.
        /// </summary>
        public static void Paint(Control control)
        {
            switch (control)
            {
                case Button button:
                    PaintButton(button);
                    break;
                case TextBox box:
                    PaintField(box);
                    box.BorderStyle = IsDarkMode ? BorderStyle.FixedSingle : BorderStyle.Fixed3D;
                    break;
                case ListBox list:
                    PaintField(list);
                    list.BorderStyle = IsDarkMode ? BorderStyle.FixedSingle : BorderStyle.Fixed3D;
                    break;
                case ComboBox combo:
                    PaintField(combo);
                    break;
                case TabPage page:
                    // The one control that does not take its surroundings' colour: it reads its own, and only like this.
                    page.UseVisualStyleBackColor = false;
                    page.BackColor = Background;
                    page.ForeColor = Text;
                    break;
                case GroupBox group:
                    group.ForeColor = Text;
                    group.Paint -= DrawFrame;
                    group.Paint += DrawFrame;
                    break;
                case CheckBox check:
                    check.ForeColor = Text;
                    break;
                case ScrollableControl area when area.AutoScroll:
                    PaintWindowsParts(area);
                    break;
            }

            if (control.IsHandleCreated)
                NativeWindows.RedrawWindow(control.Handle, IntPtr.Zero, IntPtr.Zero, NativeWindows.RDW_INVALIDATE | NativeWindows.RDW_ERASE | NativeWindows.RDW_FRAME);
            foreach (Control child in control.Controls)
                Paint(child);
        }

        /// <summary>Windows' own button in the light look, and elsewhere one in our colours.</summary>
        private static void PaintButton(Button button)
        {
            button.ForeColor = ButtonText;
            button.Paint -= DrawSwitchedOff;
            button.Paint += DrawSwitchedOff;
            if (_palette.PlainButtons)
            {
                button.FlatStyle = FlatStyle.Flat;
                button.FlatAppearance.BorderColor = Border;
                button.BackColor = ButtonFace;
            }
            else
            {
                button.FlatStyle = FlatStyle.Standard;
                button.UseVisualStyleBackColor = true;
            }
        }

        private static void PaintField(Control field)
        {
            field.BackColor = TextBoxBackground;
            field.ForeColor = Text;
            PaintWindowsParts(field);
        }

        /// <summary>
        /// Windows draws scroll bars and lists light whatever colour the control has, unless its window asks for the dark
        /// parts. A window forgets that when it is made anew, as it is for another border. A Windows that does not know the
        /// dark parts, before Windows 10 1809, keeps the light ones.
        /// </summary>
        private static void PaintWindowsParts(Control control)
        {
            control.HandleCreated -= AskForWindowsParts;
            control.HandleCreated += AskForWindowsParts;
            if (control.IsHandleCreated)
                AskForWindowsParts(control, EventArgs.Empty);
        }

        private static void AskForWindowsParts(object sender, EventArgs e)
        {
            NativeWindows.SetWindowTheme(((Control)sender).Handle, !IsDarkMode ? null : sender is ComboBox ? "DarkMode_CFD" : "DarkMode_Explorer", null);
        }

        /// <summary>Windows draws the frame of a group in a light grey, which glares in the dark look: drawn over with ours.</summary>
        private static void DrawFrame(object sender, PaintEventArgs e)
        {
            if (!IsDarkMode)
                return;
            var group = (GroupBox)sender;
            int top = group.Font.Height / 2;
            e.Graphics.Clear(group.BackColor);
            using (var pen = new Pen(Border))
                e.Graphics.DrawRectangle(pen, 0, top, group.Width - 1, group.Height - top - 1);
            TextRenderer.DrawText(e.Graphics, group.Text, group.Font, new Point(8, 0), group.ForeColor, group.BackColor);
        }

        /// <summary>A button in our colours that is switched off: Windows Forms writes its caption in a darker shade of the button, which cannot be read.</summary>
        private static void DrawSwitchedOff(object sender, PaintEventArgs e)
        {
            var button = (Button)sender;
            if (button.Enabled || !_palette.PlainButtons)
                return;
            Rectangle inside = Rectangle.Inflate(button.ClientRectangle, -1, -1);
            using (var brush = new SolidBrush(button.BackColor))
                e.Graphics.FillRectangle(brush, inside);
            TextFormatFlags look = TextFormatFlags.HorizontalCenter | TextFormatFlags.WordBreak | TextFormatFlags.EndEllipsis | TextFormatFlags.NoPrefix;
            inside.Inflate(-2, -2);
            int height = Math.Min(inside.Height, TextRenderer.MeasureText(e.Graphics, button.Text, button.Font, inside.Size, look).Height);
            inside = new Rectangle(inside.X, inside.Y + (inside.Height - height) / 2, inside.Width, height);
            TextRenderer.DrawText(e.Graphics, button.Text, button.Font, inside, _palette.SwitchedOffText, look);
        }

        static ThemeService()
        {
            try { Detect(); } catch { }

            try
            {
                // Under any category: Windows announces light and dark under General, Color or VisualStyle. A contrast theme comes
                // this way too.
                SystemEvents.UserPreferenceChanged += (s, e) =>
                {
                    // Another scale of the screen has Windows load its style anew, and what is painted meanwhile has no
                    // button faces and no frames. Nothing else would paint it again.
                    try { Detect(e.Category == UserPreferenceCategory.VisualStyle); } catch { }
                };
            }
            catch { }
        }

        /// <summary>Raised when the look changes (light, dark, a contrast theme) or has to be painted again, also on another thread than the UI thread.</summary>
        public static event EventHandler ThemeChanged;

        public static void Detect(bool paintAgain = false)
        {
            ThemePalette palette = ThemePalette.For(SystemInformation.HighContrast, DetectDarkMode());
            bool changed = !ReferenceEquals(palette, _palette);
            _palette = palette;

            // A handler that fails must not keep the others from painting.
            if (changed || paintAgain)
            {
                var handler = ThemeChanged;
                if (handler != null)
                {
                    foreach (EventHandler h in handler.GetInvocationList())
                    {
                        try { h(null, EventArgs.Empty); } catch { }
                    }
                }
            }
        }

        /// <summary>Office's per-user "Office Theme" value, under Office's Common key.</summary>
        private const string UiThemeValueName = "UI Theme";

        private const string OfficeCommonKeyPath = OfficeSettingKeys.UserRoot + @"\Common";

        /// <summary>
        /// What Office is set to, and Windows' own light or dark where Office has no opinion: "use system" (6), or no value yet.
        /// Office itself follows Windows then.
        /// </summary>
        private static bool DetectDarkMode()
        {
            return OfficeThemeIsDark(ReadUiTheme()) ?? WindowsAppsAreDark();
        }

        /// <summary>
        /// The values: 0 Colorful, 3 Dark Gray, 4 Black, 5 White, 6 use system. Only Black is dark where a person reads and writes.
        /// Null for 6, for no value and for one that is not known.
        /// </summary>
        internal static bool? OfficeThemeIsDark(object uiTheme)
        {
            if (uiTheme is int themeValue)
            {
                if (themeValue == 4)
                    return true;
                if (themeValue == 0 || themeValue == 3 || themeValue == 5)
                    return false;
            }

            return null;
        }

        /// <summary>Null also when the key is not there or does not read.</summary>
        private static object ReadUiTheme()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(OfficeCommonKeyPath))
                {
                    return key == null ? null : key.GetValue(UiThemeValueName);
                }
            }
            catch { return null; }
        }

        /// <summary>Light where Windows does not say.</summary>
        private static bool WindowsAppsAreDark()
        {
            try
            {
                using (var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Microsoft\Windows\CurrentVersion\Themes\Personalize"))
                {
                    var value = key?.GetValue("AppsUseLightTheme");
                    if (value is int lightTheme)
                        return lightTheme == 0;
                }
            }
            catch { }

            return false;
        }

        // ===== Office's theme, changed while Outlook runs =====
        // Office writes it to the registry without a SystemEvents.UserPreferenceChanged, so the key is watched.
        private static readonly object _watchGate = new object();
        private static Thread _watchThread;
        private static ManualResetEvent _stopWatch;
        private static volatile bool _watching;

        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern int RegOpenKeyEx(IntPtr hKey, string subKey, int options, int samDesired, out IntPtr phkResult);
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern int RegNotifyChangeKeyValue(IntPtr hKey, bool watchSubtree, int notifyFilter, IntPtr hEvent, bool asynchronous);
        [DllImport("advapi32.dll", SetLastError = true)]
        private static extern int RegCloseKey(IntPtr hKey);
        private static readonly IntPtr HKEY_CURRENT_USER = new IntPtr(unchecked((int)0x80000001));
        private const int KEY_NOTIFY = 0x0010;
        private const int REG_NOTIFY_CHANGE_LAST_SET = 0x0004;

        public static void StartWatching()
        {
            lock (_watchGate)
            {
                if (_watching) return;
                _watching = true;
                var stop = new ManualResetEvent(false);
                _stopWatch = stop;
                _watchThread = new Thread(() => WatchLoop(stop)) { IsBackground = true, Name = "OfficeThemeWatcher" };
                _watchThread.Start();
            }
        }

        public static void StopWatching()
        {
            Thread t;
            ManualResetEvent stop;
            lock (_watchGate)
            {
                if (!_watching) return;
                _watching = false;
                t = _watchThread; stop = _stopWatch;
                _watchThread = null; _stopWatch = null;
            }
            try { stop?.Set(); } catch { }
            bool joined = true;
            try { joined = t == null || t.Join(2000); } catch { }
            if (joined) { try { stop?.Dispose(); } catch { } }
        }

        /// <summary>
        /// The watcher thread's own way out when there is nothing to watch: without it StartWatching would start none again this
        /// session. Only while this thread is still the watcher: otherwise StopWatching, or a later StartWatching, owns the state.
        /// </summary>
        private static void ReleaseWatchState(ManualResetEvent stop)
        {
            ManualResetEvent toDispose = null;
            lock (_watchGate)
            {
                if (_watching && ReferenceEquals(_stopWatch, stop))
                {
                    _watching = false;
                    _watchThread = null;
                    _stopWatch = null;
                    toDispose = stop;
                }
            }
            if (toDispose != null) { try { toDispose.Dispose(); } catch { } }
        }

        // The event comes as an argument, because StopWatching clears the field.
        private static void WatchLoop(ManualResetEvent stop)
        {
            IntPtr hKey;
            if (RegOpenKeyEx(HKEY_CURRENT_USER, OfficeCommonKeyPath, 0, KEY_NOTIFY, out hKey) != 0 || hKey == IntPtr.Zero)
            {
                // Office has not written its Common key yet.
                ReleaseWatchState(stop);
                return;
            }

            try
            {
                using (var changed = new AutoResetEvent(false))
                {
                    var handles = new WaitHandle[] { changed, stop };
                    while (_watching)
                    {
                        if (RegNotifyChangeKeyValue(hKey, false, REG_NOTIFY_CHANGE_LAST_SET, changed.SafeWaitHandle.DangerousGetHandle(), true) != 0)
                            break;
                        if (WaitHandle.WaitAny(handles) == 1 || !_watching)
                            break;
                        try { Detect(); } catch { }
                    }
                }
            }
            finally
            {
                RegCloseKey(hKey);
                // For when Windows refuses the watch. After StopWatching it does nothing.
                ReleaseWatchState(stop);
            }
        }
    }
}
