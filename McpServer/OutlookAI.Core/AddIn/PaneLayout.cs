// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Text.RegularExpressions;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Where everything in the AI pane stands, worked out from the width the pane has at that moment and from nothing
    /// before it: the same width always gives the same layout, whatever width Outlook gave the pane on the way there. Pure;
    /// the caller measures the captions. Rectangles of the groups count from the pane's own top left corner, those inside a
    /// group from the group's.
    /// <para>
    /// Until 2026-12-28 the groups kept a remembered distance to the pane's right edge, Windows Forms' anchors. Windows Forms
    /// remembers that distance anew whenever code moves or resizes such a control, and the pane did so while it was
    /// still being given its width: a pane 0 wide holds a group 0 wide at 10, which is 10 past the right edge, and the group
    /// kept those 10 past it at every width after. So the pane's right edge cut the frames off.
    /// </para>
    /// </summary>
    public sealed class PaneLayout
    {
        // In the units of a display at 100 %: the pane multiplies them by its scale, and what the Designer sets goes through
        // Windows Forms' own scaling.

        /// <summary>
        /// A tooltip's text in lines of at most 80 characters, where its words allow it: Windows breaks a tooltip only at the
        /// edge of the screen, and a quick button's holds the whole prompt.
        /// </summary>
        public static string TipLines(string text) =>
            Regex.Replace(text, @"([^\n]{1,80})(?:([ \t]+)(?=\S)|(?=\n|$))", line => line.Groups[1].Value + (line.Groups[2].Success ? "\n" : ""));

        /// <summary>The width the pane is designed at.</summary>
        public const int DesignWidth = 260;

        /// <summary>Left and right of the groups, and inside them.</summary>
        public const int Margin = 10;

        /// <summary>From a group's top to its first control, clear of the group's caption.</summary>
        public const int GroupTopInset = 22;

        /// <summary>The top of the group of quick buttons.</summary>
        public const int QuickActionsTop = 10;

        /// <summary>The height of the group with the instruction, which the pane reads its scale off.</summary>
        public const int InstructionHeight = 170;

        /// <summary>The height of the status line while its text needs no more: two lines.</summary>
        public const int StatusHeight = 32;

        private const int GroupBottomInset = 8;        // below a group's last control
        private const int Gap = 5;                     // between neighbours, and between groups
        private const int MinQuickButtonWidth = 70;    // sets the number of columns
        private const int MinQuickButtonHeight = 28;
        private const int QuickButtonPadding = 10;     // a button's own edge left and right of its caption
        private const int QuickButtonHeightPadding = 8; // and above and below it

        private readonly Rectangle[] _quickButtons;

        private PaneLayout(
            int clientWidth, float scale, int buttons, Func<int, int, Size> measureCaption, Func<int, int> measureStatus, PaneHeights heights)
        {
            Left = Scaled(Margin, scale);
            Width = Math.Max(0, clientWidth - 2 * Left);
            InnerWidth = Math.Max(0, Width - 2 * Left);
            int gap = Scaled(Gap, scale);

            _quickButtons = QuickButtonsIn(InnerWidth, gap, scale, buttons, measureCaption);
            int rows = buttons == 0 ? 0 : _quickButtons[buttons - 1].Bottom + gap;
            QuickButtons = new Rectangle(Left, Scaled(GroupTopInset, scale), InnerWidth, rows);
            SelectSignature = new Rectangle(Left, QuickButtons.Bottom, InnerWidth, heights.SelectSignature);
            QuickActions = new Rectangle(
                Left, Scaled(QuickActionsTop, scale), Width, SelectSignature.Bottom + Scaled(GroupBottomInset, scale));
            Instruction = new Rectangle(Left, QuickActions.Bottom + gap, Width, heights.Instruction);
            Status = new Rectangle(
                Left, Instruction.Bottom + gap, Width, Math.Max(Scaled(StatusHeight, scale), measureStatus(Math.Max(1, Width))));
            Stop = new Rectangle(Left, Status.Bottom + gap, Width, heights.Stop);
        }

        /// <summary>The left edge of everything: of the groups in the pane, and of the controls in a group.</summary>
        public int Left { get; }

        /// <summary>How wide the groups are, and what stands under them: the pane without a margin on either side.</summary>
        public int Width { get; }

        /// <summary>How wide what stands in a group can be.</summary>
        public int InnerWidth { get; }

        /// <summary>The group of quick buttons.</summary>
        public Rectangle QuickActions { get; }

        /// <summary>In that group: the area of the quick buttons.</summary>
        public Rectangle QuickButtons { get; }

        /// <summary>In that group, under the last row of buttons: "Select the best signature".</summary>
        public Rectangle SelectSignature { get; }

        /// <summary>The group with the instruction.</summary>
        public Rectangle Instruction { get; }

        /// <summary>The status line, as high as its text: an error can say in five lines what to do about it.</summary>
        public Rectangle Status { get; }

        /// <summary>The Stop button.</summary>
        public Rectangle Stop { get; }

        /// <summary>One quick button, in <see cref="QuickButtons"/>.</summary>
        public Rectangle QuickButton(int index)
        {
            return _quickButtons[index];
        }

        /// <summary>The layout for one width.</summary>
        /// <param name="clientWidth">The pane's width without its scroll bar, as it is now.</param>
        /// <param name="scale">The display's scale the pane is drawn at; 1 for 100 %.</param>
        /// <param name="buttons">How many quick buttons there are; none is allowed.</param>
        /// <param name="measureCaption">The size of a button's caption, wrapped at the width it is given.</param>
        /// <param name="measureStatus">The height of the status line's text, wrapped at the width it is given.</param>
        /// <param name="heights">What follows from neither the width nor a text.</param>
        public static PaneLayout For(
            int clientWidth, float scale, int buttons, Func<int, int, Size> measureCaption, Func<int, int> measureStatus, PaneHeights heights)
        {
            return new PaneLayout(clientWidth, scale, buttons, measureCaption, measureStatus, heights);
        }

        /// <summary>
        /// Lays out until the layout fits the width that is left with it. More rows can need the scroll bar, which takes its
        /// width off the pane. Should the bar be needed at one width and not at the other, that would go on for ever: the
        /// third time the narrowest width seen is taken, which is inside the pane with the bar and without it.
        /// </summary>
        /// <param name="clientWidth">The pane's width without its scroll bar, as it is now.</param>
        /// <param name="place">Lays out for a width, and shows or hides the scroll bar for the result.</param>
        public static void Settle(Func<int> clientWidth, Action<int> place)
        {
            int narrowest = int.MaxValue;
            for (int time = 1; time <= 3; time++)
            {
                int width = clientWidth();
                narrowest = Math.Min(narrowest, width);
                if (time == 3)
                    width = narrowest;
                place(width);
                if (clientWidth() == width)
                    return;
            }
        }

        /// <summary>A length of the design at a display's scale.</summary>
        public static int Scaled(int value, float scale)
        {
            return (int)Math.Round(value * scale);
        }

        /// <summary>
        /// The buttons in rows. Widths snap to columns, so rows pack evenly: a short caption gets one column, a longer one the
        /// width it needs, up to a whole row. All get the height of the tallest caption, so no row comes out ragged.
        /// </summary>
        private static Rectangle[] QuickButtonsIn(int inner, int gap, float scale, int count, Func<int, int, Size> measureCaption)
        {
            int columns = Math.Max(1, (inner + gap) / (Scaled(MinQuickButtonWidth, scale) + gap));
            int columnWidth = Math.Max(0, (inner - (columns - 1) * gap) / columns);
            int edge = Scaled(QuickButtonPadding, scale);
            int rise = Scaled(QuickButtonHeightPadding, scale);
            int height = Scaled(MinQuickButtonHeight, scale);

            var widths = new int[count];
            for (int i = 0; i < count; i++)
            {
                int needed = measureCaption(i, Math.Max(1, inner - edge)).Width;
                int used = 1;
                while (used < columns && needed > Span(used, columnWidth, gap) - edge)
                    used++;

                // The columns are the most it gets, not what it gets: a caption a few pixels wider than one column, as a
                // scaled font makes it, takes those pixels and leaves the rest of the row.
                widths[i] = Math.Min(Span(used, columnWidth, gap), Math.Max(columnWidth, needed + edge));

                // Measured again at that width: a caption that wraps there needs a taller button.
                height = Math.Max(height, measureCaption(i, Math.Max(1, widths[i] - edge)).Height + rise);
            }

            var buttons = new Rectangle[count];
            int x = 0;
            int y = 0;
            for (int i = 0; i < count; i++)
            {
                if (x > 0 && x + widths[i] > inner)
                {
                    x = 0;
                    y += height + gap;
                }

                buttons[i] = new Rectangle(x, y, widths[i], height);
                x += widths[i] + gap;
            }

            return buttons;
        }

        private static int Span(int columns, int columnWidth, int gap)
        {
            return columns * columnWidth + (columns - 1) * gap;
        }
    }

    /// <summary>The heights in the pane that do not follow from its width: the Designer's, at the scale the pane is drawn at.</summary>
    public readonly struct PaneHeights
    {
        /// <param name="selectSignature">"Select the best signature".</param>
        /// <param name="instruction">The group with the instruction.</param>
        /// <param name="stop">The Stop button.</param>
        public PaneHeights(int selectSignature, int instruction, int stop)
        {
            SelectSignature = selectSignature;
            Instruction = instruction;
            Stop = stop;
        }

        /// <summary>"Select the best signature".</summary>
        public int SelectSignature { get; }

        /// <summary>The group with the instruction.</summary>
        public int Instruction { get; }

        /// <summary>The Stop button.</summary>
        public int Stop { get; }
    }
}
