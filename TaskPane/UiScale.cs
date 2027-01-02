// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Drawing;
using System.Windows.Forms;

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
}
