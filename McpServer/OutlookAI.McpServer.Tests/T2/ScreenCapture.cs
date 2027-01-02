// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Thrown when no picture could be taken safely: Outlook did not come to the front, so its place on the screen would have shown
/// whatever window stood over it. The caller goes on without a picture and does not fail the test. A picture is useful; one of
/// somebody else's window must not exist.
/// </summary>
internal sealed class ScreenCaptureSkippedException : Exception
{
    /// <summary>Says why there is no picture.</summary>
    public ScreenCaptureSkippedException(string message)
        : base(message)
    {
    }
}

/// <summary>
/// Takes a picture of an Outlook window, never of the whole desktop, so that no other program's content gets into it. The
/// caller sees to it that the window shows the test mailbox alone, and saves it in the screenshots folder that git ignores.
/// <para>
/// It copies the part of the screen where the window stands, so it takes whatever is drawn there. Windows often refuses
/// <c>SetForegroundWindow</c> to a program that is not in front itself, and a picture can then show another program. So it asks
/// <c>GetForegroundWindow</c> before the copy and after it, because a notification can come up in between. It tries a few times,
/// and then throws <see cref="ScreenCaptureSkippedException"/> and writes no file.
/// </para>
/// </summary>
internal static class ScreenCapture
{
    /// <summary>Where the live tests put their pictures. Git ignores it.</summary>
    public static string Folder => Path.Combine(RepoPaths.TestProjectDir(), "screenshots");

    private const string OutlookExplorerWindowClass = "rctrl_renwnd32";

    /// <summary>How often the window is asked to the front before this gives up.</summary>
    private const int ForegroundAttempts = 4;

    /// <summary>How long the window gets to draw itself after it came to the front, per attempt (ms).</summary>
    private const int RepaintDelayMs = 500;

    /// <summary>
    /// Saves a picture of Outlook's main window: the one with this caption, else the largest visible window of its class.
    /// Returns the full path of the file, a PNG. Throws <see cref="ScreenCaptureSkippedException"/> when Outlook does not come
    /// to the front.
    /// </summary>
    public static string CaptureOutlookWindow(string? caption, string targetDirectory, string fileName)
    {
        IntPtr window = FindOutlookWindow(caption);
        if (window == IntPtr.Zero)
        {
            throw new InvalidOperationException("No visible Outlook Explorer window found to capture.");
        }

        return CaptureVerifiedForeground(window, targetDirectory, fileName);
    }

    /// <summary>
    /// Saves a picture of the visible Outlook window whose caption holds <paramref name="captionFragment"/>. A compose window
    /// has the same window class as the main window, so a test finds its own by its subject, which no other window has. Throws
    /// when there is no such window, and <see cref="ScreenCaptureSkippedException"/> when it does not come to the front.
    /// </summary>
    public static string CaptureOutlookWindowByCaptionFragment(string captionFragment, string targetDirectory, string fileName)
    {
        if (string.IsNullOrWhiteSpace(captionFragment))
        {
            throw new ArgumentException("Caption fragment required.", nameof(captionFragment));
        }

        IntPtr window = FindOutlookWindowByCaptionFragment(captionFragment);
        if (window == IntPtr.Zero)
        {
            throw new InvalidOperationException("No visible Outlook window with the requested caption fragment found.");
        }

        return CaptureVerifiedForeground(window, targetDirectory, fileName);
    }

    /// <summary>
    /// True when a visible Outlook window has the fragment in its caption: how a test sees that a draft it made elsewhere was
    /// never shown.
    /// </summary>
    public static bool AnyVisibleOutlookWindowWithCaptionFragment(string captionFragment)
    {
        return FindOutlookWindowByCaptionFragment(captionFragment) != IntPtr.Zero;
    }

    /// <summary>
    /// Saves a picture of a part of an Outlook window, given in screen coordinates. What else the window shows is not in the file.
    /// </summary>
    public static string CapturePart(IntPtr window, Rectangle part, string targetDirectory, string fileName) =>
        CaptureVerifiedForeground(window, targetDirectory, fileName, part);

    /// <summary>
    /// Every picture is taken here: ask the window to the front, check that it is there, copy its place on the screen, and
    /// check again that it was still in front. Only then is a file written, because otherwise it could show another program.
    /// </summary>
    private static string CaptureVerifiedForeground(IntPtr window, string targetDirectory, string fileName, Rectangle? part = null)
    {
        for (int attempt = 1; attempt <= ForegroundAttempts; attempt++)
        {
            TestWin32.SetForegroundWindow(window);
            Thread.Sleep(RepaintDelayMs); // repaint after the z-order change

            if (TestWin32.GetForegroundWindow() != window)
            {
                continue;
            }

            // The frame that DWM gives, where it gives one: GetWindowRect counts the invisible border for resizing too, and what
            // shows there belongs to the window behind Outlook.
            NativeWindows.RECT rect;
            int hr = TestWin32.DwmGetWindowAttribute(
                window, TestWin32.DWMWA_EXTENDED_FRAME_BOUNDS, out rect, Marshal.SizeOf<NativeWindows.RECT>());
            if (hr != 0 && !NativeWindows.GetWindowRect(window, out rect))
            {
                throw new InvalidOperationException("GetWindowRect failed for the Outlook window.");
            }

            if (part is Rectangle wanted)
            {
                rect = new NativeWindows.RECT { Left = wanted.Left, Top = wanted.Top, Right = wanted.Right, Bottom = wanted.Bottom };
            }

            int width = rect.Right - rect.Left;
            int height = rect.Bottom - rect.Top;
            if (width <= 0 || height <= 0)
            {
                throw new InvalidOperationException($"Outlook window has an empty rectangle ({width}x{height}).");
            }

            Directory.CreateDirectory(targetDirectory);
            string path = Path.Combine(targetDirectory, fileName);
            using (Bitmap bitmap = new(width, height))
            {
                using (Graphics graphics = Graphics.FromImage(bitmap))
                {
                    graphics.CopyFromScreen(rect.Left, rect.Top, 0, 0, new Size(width, height));
                }

                // Before anything is written: a notification or a dialog can come up between the first check and the copy, and
                // it would be in the picture.
                if (TestWin32.GetForegroundWindow() != window)
                {
                    continue;
                }

                bitmap.Save(path, ImageFormat.Png);
            }

            return path;
        }

        throw new ScreenCaptureSkippedException(
            "Outlook did not hold the foreground for the capture after " + ForegroundAttempts
            + " attempts, so the screen rectangle could have contained unrelated windows. No screenshot was written.");
    }

    private static IntPtr FindOutlookWindowByCaptionFragment(string captionFragment)
    {
        IntPtr found = IntPtr.Zero;
        NativeWindows.EnumWindows((hwnd, _) =>
        {
            if (!NativeWindows.IsWindowVisible(hwnd))
            {
                return true;
            }

            var className = new System.Text.StringBuilder(64);
            _ = NativeWindows.GetClassNameW(hwnd, className, className.Capacity);
            if (!string.Equals(className.ToString(), OutlookExplorerWindowClass, StringComparison.Ordinal))
            {
                return true;
            }

            var caption = new System.Text.StringBuilder(512);
            _ = TestWin32.GetWindowTextW(hwnd, caption, caption.Capacity);
            if (caption.ToString().IndexOf(captionFragment, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                found = hwnd;
                return false;
            }

            return true;
        }, IntPtr.Zero);

        return found;
    }

    private static IntPtr FindOutlookWindow(string? caption)
    {
        if (!string.IsNullOrEmpty(caption))
        {
            IntPtr exact = TestWin32.FindWindowW(OutlookExplorerWindowClass, caption);
            if (exact != IntPtr.Zero && NativeWindows.IsWindowVisible(exact))
            {
                return exact;
            }
        }

        // Else the largest visible window of Outlook's own class: a caption can change while a search fills its list.
        IntPtr best = IntPtr.Zero;
        long bestArea = 0;
        NativeWindows.EnumWindows((hwnd, _) =>
        {
            if (!NativeWindows.IsWindowVisible(hwnd))
            {
                return true;
            }

            var className = new System.Text.StringBuilder(64);
            _ = NativeWindows.GetClassNameW(hwnd, className, className.Capacity);
            if (!string.Equals(className.ToString(), OutlookExplorerWindowClass, StringComparison.Ordinal))
            {
                return true;
            }

            if (NativeWindows.GetWindowRect(hwnd, out NativeWindows.RECT r))
            {
                long area = (long)(r.Right - r.Left) * (r.Bottom - r.Top);
                if (area > bestArea)
                {
                    bestArea = area;
                    best = hwnd;
                }
            }

            return true;
        }, IntPtr.Zero);

        return best;
    }
}
