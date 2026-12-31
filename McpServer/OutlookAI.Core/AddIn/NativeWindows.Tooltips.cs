// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    // The part of NativeWindows only Core's code compiles - the testbed's scripts compile NativeWindows.cs
    // alone, in C# 5 - like NativeWindows.OleWindow.cs.
    public static partial class NativeWindows
    {
        /// <summary>The class of comctl32's tooltip, which Outlook and Word use; see <see cref="IsTooltipOrItsShadow"/>.</summary>
        public const string TooltipClass = "tooltips_class32";

        /// <summary>
        /// How the class of a WinForms tooltip begins - the add-in's pane and its settings use them. WinForms registers
        /// a class of its own for every window it makes, named after the class it copies, and ends the name with a
        /// suffix that differs per process: <c>WindowsForms10.tooltips_class32.app.0.1055771_r10_ad1</c>, read
        /// from a <c>System.Windows.Forms.ToolTip</c> under .NET Framework 4.8 on 2026-12-15.
        /// </summary>
        public const string WinFormsTooltipClassPrefix = "WindowsForms10." + TooltipClass + ".";

        /// <summary>The class of the drop shadow Windows draws under a tooltip or a menu; see <see cref="IsTooltipOrItsShadow"/>.</summary>
        public const string ShadowClass = "SysShadow";

        /// <summary>
        /// Whether a window of this class is a tooltip or the drop shadow under one: not a window anybody looks at,
        /// however visible and on screen it is, so no rule that asks whether a human can see Outlook counts it -
        /// <c>ComposeSurface.CountUserVisibleWindows</c> in the mail server and the live tests' count of the windows a
        /// user can see (Q230 (a), decided on the maintainer's behalf on 2026-11-30). A tooltip comes up where the
        /// pointer rests and can stay after the window it belongs to has closed. On the test machines, where nobody
        /// moves the pointer, one of Outlook's and its shadow stood on screen while the mail server composed a draft
        /// nobody saw, and the count of windows put on screen went from 1 to 3 (runbook section 2.3). Windows compares
        /// class names without case, and so does this. An empty name - a class that could not be read - is no tooltip,
        /// so such a window counts as it did before. Until 2026-12-15 this lived beside the add-in's question about
        /// registering in Claude Code, which asked it too; that question is gone (Q250, Q252).
        /// </summary>
        public static bool IsTooltipOrItsShadow(string? className)
        {
            if (string.IsNullOrEmpty(className))
                return false;

            return string.Equals(className, TooltipClass, StringComparison.OrdinalIgnoreCase)
                || string.Equals(className, ShadowClass, StringComparison.OrdinalIgnoreCase)
                || className!.StartsWith(WinFormsTooltipClassPrefix, StringComparison.OrdinalIgnoreCase);
        }
    }
}
