// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// Turns a design value for 96 DPI into pixels by the font a control has. Not by the DPI: these windows have Windows Forms'
    /// own scaling off (<see cref="Form.AutoScaleMode"/> is None), and a test shows any scale by another font.
    /// </summary>
    internal static class UiScale
    {
        /// <summary>The line height of Segoe UI 9pt at 96 DPI, which the design values are for.</summary>
        internal const int DesignLineHeight = 15;

        internal static int ScaledFor(Font font, int designPixels)
        {
            int line = font == null ? DesignLineHeight : Math.Max(1, font.Height);
            return (int)Math.Round(designPixels * (line / (double)DesignLineHeight));
        }
    }

    /// <summary>
    /// A <see cref="TabControl"/> that paints itself. Windows draws the strip, the tabs and the frame in its own light colours
    /// whatever BackColor says, and with DrawMode alone it still draws the strip beside the tabs and the frame. Everything else
    /// is Windows' own: where the tabs are, the mouse, the arrow keys, Ctrl+Tab, and what a screen reader hears.
    /// <para>
    /// The selected tab has the page's colour and no lower edge, so the two are one surface. It has a bar in the accent colour
    /// too, because in a contrast theme the fills can be equal. Every other tab is lower, darker
    /// (<see cref="ThemePalette.RestingTab"/>) and closed on all sides.
    /// </para>
    /// <para>
    /// <see cref="TabControl.ItemSize"/> is not set, so each tab is as wide as its caption. Keep the captions short: tabs that do
    /// not fit in one row bring Windows' own arrows, which stay light in the dark look, and the paint below is for one row.
    /// </para>
    /// <para>
    /// Windows still measures the tabs, and Windows Forms does not tell it the font of a control that paints itself
    /// (ControlStyles.UserPaint). Without <see cref="PushFontToNativeStrip"/> the tabs keep their size for 100% at every scale,
    /// and the captions are cut off at 150%.
    /// </para>
    /// </summary>
    internal sealed class ThemedTabControl : TabControl
    {
        private const int WM_SETFONT = 0x0030;

        /// <summary>
        /// TCM_SETPADDING. Not through TabControl.Padding, which resizes the control to take effect: inside a change of the font
        /// that starts the layout again, and the window hangs.
        /// </summary>
        private const int TCM_SETPADDING = 0x1300 + 43;

        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("gdi32.dll")]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool DeleteObject(IntPtr handle);

        /// <summary>The font Windows measures the tabs with. Made here, and freed here.</summary>
        private IntPtr _stripFont = IntPtr.Zero;

        /// <summary>Set while the font goes to Windows, because the resize at the end of that can come back to it.</summary>
        private bool _pushingFont;

        /// <summary>The tab under the pointer, or -1.</summary>
        private int _hot = -1;

        internal ThemedTabControl()
        {
            // UserPaint: every pixel is ours. AllPaintingInWmPaint: no flicker while the window is resized. ResizeRedraw: the
            // frame goes by Width and Height.
            SetStyle(ControlStyles.UserPaint
                     | ControlStyles.AllPaintingInWmPaint
                     | ControlStyles.OptimizedDoubleBuffer
                     | ControlStyles.ResizeRedraw, true);

            // Each tab as wide as its caption.
            SizeMode = TabSizeMode.Normal;
            // Paints nothing by itself, because of UserPaint. It tells whoever looks at the control that it draws its own tabs.
            DrawMode = TabDrawMode.OwnerDrawFixed;
            Multiline = false;
        }

        private int Scale(int designPixels)
        {
            return UiScale.ScaledFor(Font, designPixels);
        }

        /// <summary>Gives Windows the font and the padding it measures the tabs with (see the class).</summary>
        private void PushFontToNativeStrip()
        {
            if (_pushingFont || !IsHandleCreated || Font == null)
                return;

            _pushingFont = true;
            try
            {
                IntPtr previous = _stripFont;
                IntPtr created = IntPtr.Zero;
                try
                {
                    created = Font.ToHfont();
                    _stripFont = created;
                    // Before the old one is freed, so that Windows never holds a font that is gone.
                    SendMessage(Handle, WM_SETFONT, created, (IntPtr)1);

                    // The padding does not scale by itself either: at 150% a caption would fill its tab from edge to edge.
                    SendMessage(Handle, TCM_SETPADDING, IntPtr.Zero, MakeLParam(Scale(6), Scale(3)));
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Tab strip font: " + ex.Message);
                }
                finally
                {
                    if (previous != IntPtr.Zero && previous != created)
                    {
                        try { DeleteObject(previous); }
                        catch (Exception ex) { Debug.WriteLine("Tab strip font free: " + ex.Message); }
                    }
                }

                // Windows Forms keeps the page area it worked out from the old tabs until the control changes size.
                try
                {
                    Size was = Size;
                    Size = new Size(was.Width + 1, was.Height);
                    Size = was;
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Tab strip resize: " + ex.Message);
                }
            }
            finally
            {
                _pushingFont = false;
            }
        }

        private static IntPtr MakeLParam(int low, int high)
        {
            return (IntPtr)(((high & 0xFFFF) << 16) | (low & 0xFFFF));
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            PushFontToNativeStrip();
        }

        /// <summary>The bottom of the row of tabs, in pixels of the control.</summary>
        internal int PageTop()
        {
            int top = 0;
            try
            {
                for (int i = 0; i < TabCount; i++)
                    top = Math.Max(top, GetTabRect(i).Bottom);
            }
            catch (ArgumentOutOfRangeException)
            {
                // A tab was added or removed meanwhile.
            }
            return top;
        }

        protected override void OnPaint(PaintEventArgs e)
        {
            try
            {
                PaintStrip(e.Graphics);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Tab strip paint: " + ex.Message);
            }
        }

        private void PaintStrip(Graphics g)
        {
            Color body = ThemeService.Background;
            Color edge = ThemeService.Border;

            using (var brush = new SolidBrush(body))
                g.FillRectangle(brush, ClientRectangle);

            int count = TabCount;
            if (count == 0 || Width < 2 || Height < 2)
                return;

            var rects = new Rectangle[count];
            for (int i = 0; i < count; i++)
                rects[i] = GetTabRect(i);

            int selected = SelectedIndex;

            // The bottom of the row. Windows makes the selected tab slightly taller, so the others are drawn down to this line:
            // else a gap stays between them and the page.
            int pageTop = 0;
            for (int i = 0; i < count; i++)
                pageTop = Math.Max(pageTop, rects[i].Bottom);

            // The page's frame. The selected tab is painted over its upper edge.
            using (var pen = new Pen(edge))
                g.DrawRectangle(pen, Rectangle.FromLTRB(0, pageTop, Width - 1, Height - 1));

            for (int i = 0; i < count; i++)
            {
                if (i != selected)
                    PaintUnselectedTab(g, rects[i], pageTop, i, edge);
            }

            if (selected >= 0 && selected < count)
                PaintSelectedTab(g, rects[selected], pageTop, body, edge);
        }

        private void PaintUnselectedTab(Graphics g, Rectangle rect, int pageTop, int index, Color edge)
        {
            Rectangle tab = Rectangle.FromLTRB(
                rect.Left, rect.Top + Scale(3), rect.Right, Math.Max(rect.Bottom, pageTop));
            if (tab.Width < 2 || tab.Height < 2)
                return;

            Color resting = ThemeService.RestingTab;
            Color fill = index == _hot
                ? ThemePalette.Blend(resting, ThemeService.Accent, HoverAccentBlend) : resting;
            using (var brush = new SolidBrush(fill))
                g.FillRectangle(brush, tab);
            using (var pen = new Pen(edge))
                g.DrawRectangle(pen, new Rectangle(tab.X, tab.Y, tab.Width - 1, tab.Height - 1));

            // Not the grey of explanations, in which a tab looks switched off.
            DrawCaption(g, index, tab, ThemeService.Text);
        }

        private void PaintSelectedTab(Graphics g, Rectangle rect, int pageTop, Color body, Color edge)
        {
            int overlap = Scale(2);
            Rectangle tab = Rectangle.FromLTRB(
                rect.Left, rect.Top, rect.Right, pageTop + overlap);
            if (tab.Width < 2 || tab.Height < 2)
                return;

            using (var brush = new SolidBrush(body))
                g.FillRectangle(brush, tab);

            // No lower edge: that joins the tab to the page.
            using (var pen = new Pen(edge))
            {
                g.DrawLine(pen, tab.Left, tab.Top, tab.Right - 1, tab.Top);
                g.DrawLine(pen, tab.Left, tab.Top, tab.Left, tab.Bottom - 1);
                g.DrawLine(pen, tab.Right - 1, tab.Top, tab.Right - 1, tab.Bottom - 1);
            }

            int bar = Math.Max(2, Scale(2));
            using (var brush = new SolidBrush(ThemeService.Accent))
                g.FillRectangle(brush, new Rectangle(tab.Left + 1, tab.Top + 1, tab.Width - 2, bar));

            Rectangle caption = Rectangle.FromLTRB(tab.Left, tab.Top + bar, tab.Right, pageTop);
            DrawCaption(g, SelectedIndex, caption, ThemeService.Text);

            // Nothing else shows the keyboard focus. Windows turns ShowFocusCues on once somebody uses the keyboard.
            if (Focused && ShowFocusCues && caption.Width > Scale(8) && caption.Height > Scale(6))
            {
                ControlPaint.DrawFocusRectangle(
                    g,
                    Rectangle.Inflate(caption, -Scale(3), -Scale(2)),
                    ThemeService.Text,
                    body);
            }
        }

        private void DrawCaption(Graphics g, int index, Rectangle bounds, Color colour)
        {
            if (index < 0 || index >= TabCount || bounds.Width < 2 || bounds.Height < 2)
                return;
            string caption = TabPages[index].Text;
            if (string.IsNullOrEmpty(caption))
                return;

            TextRenderer.DrawText(g, caption, Font, bounds, colour,
                TextFormatFlags.HorizontalCenter | TextFormatFlags.VerticalCenter
                | TextFormatFlags.SingleLine | TextFormatFlags.EndEllipsis
                | TextFormatFlags.NoPrefix);
        }

        /// <summary>
        /// How much of the accent colour a tab under the pointer takes on. Chosen by eye: it has to answer the pointer and not
        /// look selected.
        /// </summary>
        private const double HoverAccentBlend = 0.22;

        protected override void OnSelectedIndexChanged(EventArgs e)
        {
            base.OnSelectedIndexChanged(e);
            // Another tab is in front, so both are painted anew.
            Invalidate();
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            SetHot(TabAt(e.Location));
        }

        protected override void OnMouseLeave(EventArgs e)
        {
            base.OnMouseLeave(e);
            SetHot(-1);
        }

        protected override void OnGotFocus(EventArgs e)
        {
            base.OnGotFocus(e);
            Invalidate();
        }

        protected override void OnLostFocus(EventArgs e)
        {
            base.OnLostFocus(e);
            Invalidate();
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            PushFontToNativeStrip();
            Invalidate();
        }

        protected override void Dispose(bool disposing)
        {
            try
            {
                if (_stripFont != IntPtr.Zero)
                {
                    DeleteObject(_stripFont);
                    _stripFont = IntPtr.Zero;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Tab strip font dispose: " + ex.Message);
            }
            base.Dispose(disposing);
        }

        private void SetHot(int index)
        {
            if (_hot == index)
                return;
            _hot = index;
            Invalidate();
        }

        private int TabAt(Point point)
        {
            try
            {
                for (int i = 0; i < TabCount; i++)
                {
                    if (GetTabRect(i).Contains(point))
                        return i;
                }
            }
            catch (ArgumentOutOfRangeException)
            {
                // A tab was added or removed meanwhile.
            }
            return -1;
        }
    }
}
