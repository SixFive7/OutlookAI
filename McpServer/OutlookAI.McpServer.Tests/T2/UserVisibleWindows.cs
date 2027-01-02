// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The windows that <see cref="ComposeSurface.CountUserVisibleWindows"/> counted, one by one, so that a test can name those it
/// found on the screen and those it left. Of each it gives the class (rctrl_renwnd32 is Outlook's own, for its main window and
/// its compose windows), the kind in its title with the rest reduced to the test tag and a hash and never a subject, the
/// process, the place, whether it is cloaked or minimised, and when it was read. They come from
/// <see cref="ComposeSurface.UserVisibleWindowHandles"/>, as the count does. Each list says so when the count taken a moment
/// before differs from it, and also names Outlook's visible tooltips and their shadows, which the count leaves out.
/// </summary>
internal static class UserVisibleWindows
{
    /// <summary>One counted window, as read.</summary>
    internal sealed record Window(
        IntPtr Handle,
        string ClassName,
        string Title,
        int ProcessId,
        int Left,
        int Top,
        int Right,
        int Bottom,
        bool Cloaked,
        bool Minimized,
        DateTime ReadUtc);

    /// <summary>The windows the count counts now, each read at once.</summary>
    internal static IReadOnlyList<Window> Take()
    {
        DateTime at = DateTime.UtcNow;
        List<Window> windows = new List<Window>();
        foreach (IntPtr handle in ComposeSurface.UserVisibleWindowHandles())
        {
            windows.Add(Read(handle, at));
        }

        return windows;
    }

    /// <summary>
    /// Outlook's visible windows that the count leaves out for their class, a tooltip or its shadow
    /// (<see cref="NativeWindows.IsTooltipOrItsShadow"/>), wherever they stand.
    /// </summary>
    internal static IReadOnlyList<Window> SkippedByClass()
    {
        DateTime at = DateTime.UtcNow;
        List<Window> windows = new List<Window>();
        foreach (ComposeSurface.WindowState w in ComposeSurface.SnapshotOutlookWindows())
        {
            if (w.Visible && NativeWindows.IsTooltipOrItsShadow(NativeWindows.ClassNameOf(w.Handle)))
            {
                windows.Add(Read(w.Handle, at));
            }
        }

        return windows;
    }

    /// <summary>
    /// The windows at one moment, one line each, with the count taken just before: what a test found on the screen as it
    /// started. An earlier test can have left some, and a test whose count goes from 3 to 3 passes without naming them. It
    /// starts with a line break, like <see cref="Describe"/>.
    /// </summary>
    internal static string List(string moment, IReadOnlyList<Window> windows, int counted)
    {
        StringBuilder text = new StringBuilder();
        text.Append(CultureInfo.InvariantCulture, $"{Environment.NewLine}user-visible windows {moment}: {windows.Count} listed ({counted} counted)");
        if (windows.Count != counted)
        {
            text.Append($"{Environment.NewLine}  NOTE: the count and the list taken just after it disagree - a window came or went between them, or the two filters have drifted apart");
        }

        foreach (Window w in windows)
        {
            text.Append(Environment.NewLine);
            text.Append("  ");
            text.Append(Format(w));
        }

        AppendSkipped(text, SkippedByClass());
        return text.ToString();
    }

    /// <summary>
    /// The windows after a step, one line each, the new ones marked NEW, with both counts and a note when a count differs from
    /// its list. It starts with a line break, to follow the message of a failed assertion.
    /// </summary>
    internal static string Describe(IReadOnlyList<Window> before, IReadOnlyList<Window> after, int countBefore, int countAfter)
    {
        StringBuilder text = new StringBuilder();
        text.Append(CultureInfo.InvariantCulture, $"{Environment.NewLine}user-visible windows before: {before.Count} listed ({countBefore} counted); after: {after.Count} listed ({countAfter} counted)");
        if (before.Count != countBefore || after.Count != countAfter)
        {
            text.Append($"{Environment.NewLine}  NOTE: a count and the list taken just after it disagree - a window came or went between them, or the two filters have drifted apart");
        }

        HashSet<IntPtr> known = new HashSet<IntPtr>(before.Select(w => w.Handle));
        foreach (Window w in after)
        {
            text.Append(Environment.NewLine);
            text.Append(known.Contains(w.Handle) ? "  was  " : "  NEW  ");
            text.Append(Format(w));
        }

        foreach (Window w in before.Where(b => !after.Any(a => a.Handle == b.Handle)))
        {
            text.Append(Environment.NewLine);
            text.Append("  gone ");
            text.Append(Format(w));
        }

        AppendSkipped(text, SkippedByClass());
        return text.ToString();
    }

    /// <summary>The windows that the count left out as tooltips or their shadows, read as the list was made.</summary>
    private static void AppendSkipped(StringBuilder text, IReadOnlyList<Window> skipped)
    {
        text.Append(CultureInfo.InvariantCulture, $"{Environment.NewLine}  skipped as a tooltip or its shadow, not counted: {skipped.Count}");
        foreach (Window w in skipped)
        {
            text.Append(Environment.NewLine);
            text.Append("  skip ");
            text.Append(Format(w));
        }
    }

    /// <summary>
    /// A title of which only the kind of window can be read: what stands after the last " - " ("Message (HTML)", "Outlook").
    /// The rest, which can be a subject, a folder or a mailbox, becomes a hash, with the test tag in front when it carries
    /// that.
    /// </summary>
    internal static string RedactTitle(string title)
    {
        if (string.IsNullOrEmpty(title))
        {
            return "(no title)";
        }

        string kind = string.Empty;
        string rest = title;
        int cut = title.LastIndexOf(" - ", StringComparison.Ordinal);
        if (cut >= 0)
        {
            string tail = title.Substring(cut + 3);
            if (Regex.IsMatch(tail, @"^[A-Za-z][A-Za-z ()]{0,39}$", RegexOptions.CultureInvariant))
            {
                kind = tail;
                rest = title.Substring(0, cut);
            }
        }

        string tag = LiveOutlookTestMailer.CarriesSubjectTag(rest) ? LiveOutlookTestMailer.SubjectTag + " " : string.Empty;
        string hash = Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(rest))).Substring(0, 8);
        string reduced = string.Create(CultureInfo.InvariantCulture, $"{tag}#{hash} ({rest.Length} chars)");
        return kind.Length == 0 ? reduced : $"{reduced} - {kind}";
    }

    private static string Format(Window w)
    {
        return string.Create(
            CultureInfo.InvariantCulture,
            $"0x{w.Handle.ToInt64():X} class={w.ClassName} title=\"{RedactTitle(w.Title)}\" pid={w.ProcessId} rect=({w.Left},{w.Top})-({w.Right},{w.Bottom}) cloaked={w.Cloaked} minimized={w.Minimized} at={w.ReadUtc:HH:mm:ss.fff}Z");
    }

    private static Window Read(IntPtr handle, DateTime at)
    {
        string className = NativeWindows.ClassNameOf(handle);
        int length = TestWin32.GetWindowTextLengthW(handle);
        StringBuilder title = new StringBuilder(Math.Max(length, 0) + 1);
        _ = TestWin32.GetWindowTextW(handle, title, title.Capacity);
        _ = NativeWindows.GetWindowThreadProcessId(handle, out uint pid);
        _ = NativeWindows.GetWindowRect(handle, out NativeWindows.RECT r);
        bool cloaked = TestWin32.DwmGetWindowAttribute(handle, TestWin32.DWMWA_CLOAKED, out int c, sizeof(int)) == 0 && c != 0;
        bool minimized = NativeWindows.IsIconic(handle);
        return new Window(handle, className, title.ToString(), (int)pid, r.Left, r.Top, r.Right, r.Bottom, cloaked, minimized, at);
    }
}
