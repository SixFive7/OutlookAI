// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Drawing;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>Where everything in the pane stands at each width and scale, and the quick buttons, which are made here.</summary>
    public partial class AITaskPane
    {
        /// <summary>The font all quick buttons share: with one each, every new set of buttons would leak as many handles.</summary>
        private Font _quickButtonFont;

        /// <summary>
        /// Where <see cref="LayoutPane"/> last put everything, for which width and at which scale; null until it has.
        /// </summary>
        private PaneLayout _placed;
        private int _placedWidth;
        private float _placedScale;

        /// <summary>Whether <see cref="LayoutPane"/> is at work: what it moves lays the pane out again.</summary>
        private bool _placing;

        // === Quick actions ===

        /// <summary>What Outlook's task pane takes around this control, measured with a pane of 280 at 96 DPI.</summary>
        private const int TaskPaneChromeWidth = 20;

        /// <summary>The caption of the group of quick buttons, and what a pane too narrow for it shows.</summary>
        private const string QuickActionsCaption = "Quick Actions (Edit Current Email)";
        private const string ShortQuickActionsCaption = "Quick Actions";

        /// <summary>Makes the quick buttons anew from the person's set, which can be empty, and lays the pane out around them.</summary>
        private void RebuildQuickActions()
        {
            RebuildQuickActions(PromptStore.Live.GetButtons());
        }

        private void RebuildQuickActions(IList<PromptButton> buttons)
        {
            pnlQuickButtons.SuspendLayout();
            try
            {
                var stale = new List<Control>();
                foreach (Control ctrl in pnlQuickButtons.Controls)
                    stale.Add(ctrl);
                pnlQuickButtons.Controls.Clear();
                foreach (Control ctrl in stale)
                {
                    var btn = ctrl as Button;
                    if (btn != null)
                        btn.Click -= QuickAction_Click;
                    // The tip too: the ToolTip keeps a list of its own of the controls it serves.
                    if (_toolTip != null)
                        _toolTip.SetToolTip(ctrl, null);
                    ctrl.Dispose();
                }

                if (_quickButtonFont == null)
                    _quickButtonFont = new Font("Segoe UI", 8F);

                int tabIndex = 0;
                foreach (PromptButton button in buttons ?? new List<PromptButton>())
                {
                    var btn = new Button();
                    // A caption that cannot be broken ends in an ellipsis, not in the middle of a letter.
                    btn.AutoEllipsis = true;
                    // The name as the person wrote it: an "&" in it is no shortcut key.
                    btn.UseMnemonic = false;
                    btn.Font = _quickButtonFont;
                    btn.Text = button.Name;
                    // Sent as the instruction, and recorded as what was asked.
                    btn.Tag = button.Prompt;
                    btn.TabIndex = tabIndex++;
                    btn.UseVisualStyleBackColor = true;
                    btn.Click += QuickAction_Click;
                    pnlQuickButtons.Controls.Add(btn);
                    if (_toolTip != null)
                        _toolTip.SetToolTip(btn, TextCut.TipLines(button.Prompt));
                }
            }
            finally
            {
                pnlQuickButtons.ResumeLayout(false);
            }

            // New buttons have the light look until they are painted.
            ThemeService.Paint(grpQuickActions);
            LayoutPane();
            if (_isProcessing)
                SetUIEnabled(false);
        }

        /// <summary>
        /// Puts everything in its place for the width the pane has now: <see cref="PaneLayout"/> works it out, and this only
        /// follows it. The height of the quick buttons comes out of how many rows they need, and the rest stands below them.
        /// </summary>
        private void LayoutPane()
        {
            if (_placing)
                return;

            _placing = true;
            SuspendLayout();
            try
            {
                PaneLayout.Settle(
                    () => ClientSize.Width,
                    width =>
                    {
                        Place(width);
                        // The scroll bar now, not at the next layout: it takes its width off the pane, and Windows Forms does nothing
                        // about it while the pane is being laid out.
                        AdjustFormScrollbars(AutoScroll);
                    });
            }
            finally
            {
                ResumeLayout(true);
                _placing = false;
            }
        }

        /// <summary>
        /// Every change of the pane's width ends here, whoever made it: the person dragging its edge, Outlook giving it its
        /// first width, a scroll bar that comes or goes, Windows Forms scaling it for the display.
        /// </summary>
        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            if (_placed == null || _placing || StandsAsPlaced())
                return;

            LayoutPane();
            // The lines at the bottom follow the scroll bar, which may have come or gone.
            base.OnLayout(e);
        }

        private bool StandsAsPlaced()
        {
            return _placedWidth == ClientSize.Width
                && _placedScale.Equals(LayoutScale)
                && grpQuickActions.Width == _placed.Width
                && grpInstruction.Width == _placed.Width
                && lblStatus.Width == _placed.Width
                && btnStop.Width == _placed.Width;
        }

        private void Place(int width)
        {
            var buttons = new List<Control>();
            foreach (Control ctrl in pnlQuickButtons.Controls)
                buttons.Add(ctrl);

            PaneLayout layout = PaneLayout.For(
                width, LayoutScale, buttons.Count, (index, available) => MeasureCaption(buttons[index], available), StatusTextHeight,
                new PaneHeights(btnSelectSignature.Height, grpInstruction.Height, btnStop.Height));
            _placed = layout;
            _placedWidth = width;
            _placedScale = LayoutScale;

            // The group's top is never set. A pane that is scrolled shows everything higher by as much as that top is.
            int scrolled = grpQuickActions.Top - layout.QuickActions.Top;
            // Windows Forms wraps a caption that does not fit, and its second line would lie under the first row of buttons.
            // TextRenderer is right here: a group's caption is painted with it, unlike a label's text or a button's.
            grpQuickActions.Text = TextRenderer.MeasureText(QuickActionsCaption, grpQuickActions.Font).Width > layout.InnerWidth
                ? ShortQuickActionsCaption
                : QuickActionsCaption;
            grpQuickActions.SetBounds(
                layout.Left, 0, layout.Width, layout.QuickActions.Height, BoundsSpecified.X | BoundsSpecified.Size);
            pnlQuickButtons.Bounds = layout.QuickButtons;
            for (int i = 0; i < buttons.Count; i++)
                buttons[i].Bounds = layout.QuickButton(i);
            btnSelectSignature.Bounds = layout.SelectSignature;

            PlaceBelow(grpInstruction, layout.Instruction, scrolled);
            foreach (Control ctrl in grpInstruction.Controls)
                ctrl.SetBounds(layout.Left, 0, layout.InnerWidth, 0, BoundsSpecified.X | BoundsSpecified.Width);
            PlaceBelow(lblStatus, layout.Status, scrolled);
            PlaceBelow(btnStop, layout.Stop, scrolled);
        }

        private static void PlaceBelow(Control ctrl, Rectangle place, int scrolled)
        {
            place.Offset(0, scrolled);
            ctrl.Bounds = place;
        }

        /// <summary>How high the status line has to be for its text.</summary>
        private int StatusTextHeight(int availableWidth)
        {
            return MeasureCaption(lblStatus, availableWidth).Height;
        }

        /// <summary>
        /// The size of a label's or a button's text, wrapped at a width, as Windows Forms paints it there. A label measures it,
        /// because both paint with GDI+ in an add-in, the .NET Framework's default. TextRenderer measures for GDI, whose lines are
        /// less high and break at other words, and a text that is too high for its place loses its last line.
        /// </summary>
        private static Size MeasureCaption(Control control, int availableWidth)
        {
            using (var ruler = new Label { AutoEllipsis = true, UseMnemonic = false, Font = control.Font, Text = control.Text })
                return ruler.GetPreferredSize(new Size(availableWidth, 0));
        }

        /// <summary>
        /// By how much Windows Forms scaled the Designer's numbers for this display, read back from one of them: the height of the
        /// instruction's group, which LayoutPane leaves as it is. What is worked out here has to be scaled by hand. Windows Forms
        /// does not say it afterwards: its AutoScaleDimensions are then those it scaled to. Never below 1.
        /// </summary>
        private float LayoutScale
        {
            get
            {
                return Math.Max(1f, (float)grpInstruction.Height / PaneLayout.InstructionHeight);
            }
        }

        /// <summary>How wide Outlook's task pane has to be for this control, at the scale in force.</summary>
        internal int PreferredHostWidth
        {
            get { return PaneLayout.Scaled(PaneLayout.DesignWidth + TaskPaneChromeWidth, LayoutScale); }
        }

        private void AITaskPane_FontChanged(object sender, EventArgs e)
        {
            // Windows Forms scales the Designer's numbers when the font changes, and what is worked out here has to follow.
            LayoutPane();
        }

        /// <summary>
        /// The person changed the buttons or prompts in OutlookAI Settings. A static event that comes on any thread, so
        /// <see cref="DisposeCustomResources"/> has to unhook it.
        /// </summary>
        private void OnPromptsChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposed, RebuildQuickActions);
        }

        /// <summary>
        /// The pane stays as it is while a button of the mouse is down. Windows Forms scrolls to what gets the keyboard, with room
        /// to spare around it, so in a low window the press would take the button from under the pointer, and the click with it.
        /// </summary>
        protected override Point ScrollToControl(Control activeControl)
        {
            return MouseButtons == MouseButtons.None ? base.ScrollToControl(activeControl) : DisplayRectangle.Location;
        }
    }
}
