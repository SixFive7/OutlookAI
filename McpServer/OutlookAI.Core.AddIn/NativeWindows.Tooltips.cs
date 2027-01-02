// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    // Only Core compiles this part: the testbed's scripts compile NativeWindows.cs alone.
    public static partial class NativeWindows
    {
        /// <summary>The class of comctl32's tooltip, which Outlook and Word use; see <see cref="IsTooltipOrItsShadow"/>.</summary>
        public const string TooltipClass = "tooltips_class32";

        /// <summary>
        /// How the class of a WinForms tooltip begins, as the add-in's pane and settings have them. WinForms registers a class of
        /// its own for every kind of window it makes, named after the class it copies, with an end that differs per process:
        /// <c>WindowsForms10.tooltips_class32.app.0.1055771_r10_ad1</c>.
        /// </summary>
        public const string WinFormsTooltipClassPrefix = "WindowsForms10." + TooltipClass + ".";

        /// <summary>The class of the drop shadow Windows draws under a tooltip or a menu; see <see cref="IsTooltipOrItsShadow"/>.</summary>
        public const string ShadowClass = "SysShadow";

        /// <summary>
        /// Whether a window of this class is a tooltip or the drop shadow under one: no window anybody looks at, so it does not
        /// count where the question is whether a person can see Outlook. A tooltip can stay after the window it belongs to has
        /// closed. Without an eye for case, as Windows compares class names. An empty name, of a class that could not be read, is
        /// no tooltip.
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
