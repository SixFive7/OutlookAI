// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;

namespace OutlookAI.TaskPane
{
    /// <summary>How OutlookAI Settings makes its controls and sizes them: what every tab uses.</summary>
    public partial class SettingsDialog
    {
        private bool _reflowing;

        private enum LabelRole
        {
            Body,
            Secondary,
            Warning,

            /// <summary>Whoever made it paints it: its colour says something, which a change of the look must keep.</summary>
            Dynamic,
        }

        // What a label is for, which its type does not say. NewLabel fills these, so that no label misses its colour.
        private readonly List<Label> _bodyLabels = new List<Label>();
        private readonly List<Label> _secondaryLabels = new List<Label>();
        private readonly List<Label> _warningLabels = new List<Label>();

        /// <summary>Every label whose height comes from measuring its wrapped text.</summary>
        private readonly List<Label> _wrapped = new List<Label>();

        /// <summary>Makes a label and registers it for its colour and, when it wraps, for its measure.</summary>
        private Label NewLabel(string text, LabelRole role, bool wrap)
        {
            var label = new Label
            {
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                // All text starts at one line down the page: WinForms' own margin put some of it 3 pixels further in.
                Margin = Padding.Empty,
                // An & in a folder or a name is shown, and is no shortcut key: this window has none.
                UseMnemonic = false,
            };

            if (wrap)
            {
                // Until the first layout measures it: without a bound it asks for one very long line.
                label.MaximumSize = new Size(Scaled(360), 0);
                _wrapped.Add(label);
            }

            switch (role)
            {
                case LabelRole.Secondary:
                    _secondaryLabels.Add(label);
                    break;
                case LabelRole.Warning:
                    _warningLabels.Add(label);
                    break;
                case LabelRole.Dynamic:
                    break;
                default:
                    _bodyLabels.Add(label);
                    break;
            }

            return label;
        }

        private static CheckBox NewCheck(string name, string text)
        {
            return new CheckBox
            {
                Name = name,
                Text = text,
                AutoSize = true,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                UseMnemonic = false,
            };
        }

        private static Button NewButton(string text)
        {
            return NewButton(text, "btn" + text.Replace(" ", ""));
        }

        private static Button NewButton(string text, string name)
        {
            return new Button
            {
                Name = name,
                Text = text,
                AutoSize = false,
                // A caption that does not fit ends in an ellipsis, not in half a letter.
                AutoEllipsis = true,
                UseVisualStyleBackColor = true,
            };
        }

        /// <summary>
        /// One column, which <see cref="ReflowWrappedLabels"/> counts on: it takes the width of a label's parent for the label's
        /// own.
        /// </summary>
        private static TableLayoutPanel NewStack(string name, params Control[] rows)
        {
            var stack = new TableLayoutPanel
            {
                Name = name,
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 0,
                Margin = Padding.Empty,
            };
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            foreach (Control row in rows)
                AddRow(stack, row);
            return stack;
        }

        /// <summary>Adds a row that is as high as its control.</summary>
        private static void AddRow(TableLayoutPanel stack, Control child)
        {
            stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            stack.RowCount = stack.RowStyles.Count;
            stack.Controls.Add(child, 0, stack.RowCount - 1);
        }

        /// <summary>A group box as high as what is in it.</summary>
        private static GroupBox NewGroup(string name, string caption, params Control[] rows)
        {
            var group = new GroupBox
            {
                Name = name,
                Text = caption,
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
            };
            TableLayoutPanel inner = NewStack(name + "Inner", rows);
            inner.Dock = DockStyle.Fill;
            group.Controls.Add(inner);
            return group;
        }

        /// <summary>Controls from left to right, on more lines when the window is narrow.</summary>
        private static FlowLayoutPanel NewButtonRow(string name, params Control[] controls)
        {
            var row = new FlowLayoutPanel
            {
                Name = name,
                Dock = DockStyle.Fill,
                FlowDirection = FlowDirection.LeftToRight,
                WrapContents = true,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = Padding.Empty,
            };
            foreach (Control control in controls)
                row.Controls.Add(control);
            return row;
        }

        /// <summary>
        /// Lets a stack scroll. The stack is docked at the top and so as wide as the page, and no horizontal scroll bar comes
        /// with the vertical one.
        /// </summary>
        private static Panel NewScroller(string name, Control content)
        {
            var page = new Scroller
            {
                Name = name,
                Dock = DockStyle.Fill,
                AutoScroll = true,
                Margin = Padding.Empty,
            };
            page.Controls.Add(content);
            return page;
        }

        private sealed class Scroller : Panel
        {
            /// <summary>
            /// It stays as it is while a button of the mouse is down, as the AI pane does and for the same reason.
            /// </summary>
            protected override Point ScrollToControl(Control activeControl)
            {
                return MouseButtons == MouseButtons.None ? base.ScrollToControl(activeControl) : DisplayRectangle.Location;
            }
        }

        /// <summary>
        /// A tab page with a panel in it, because a TabPage can paint Windows' own background, whatever its colour is.
        /// </summary>
        private TabPage NewPage(string text, string name, Control content)
        {
            var surface = new Panel
            {
                Name = name + "Surface",
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
            };
            surface.Controls.Add(content);
            _pageSurfaces.Add(surface);

            var page = new TabPage(text)
            {
                Name = name,
                // With Windows' own style the page is light grey in the dark look, whatever its BackColor.
                UseVisualStyleBackColor = false,
                Padding = Padding.Empty,
                Margin = Padding.Empty,
            };
            page.Controls.Add(surface);
            return page;
        }

        // ===== Metrics =====
        //
        // The design values are pixels at 96 DPI for Segoe UI 9pt, whose line is 15 high. Scaled() moves them with the font the
        // window has, so a display at 125% or 150% gets a larger layout and no text that is cut off.

        private int Scaled(int designPixels)
        {
            return UiScale.ScaledFor(Font, designPixels);
        }

        protected override void OnFontChanged(EventArgs e)
        {
            base.OnFontChanged(e);
            ApplyMetrics();
        }

        private void ApplyMetrics()
        {
            if (_root == null)
                return;

            SuspendLayout();
            try
            {
                int pad = Scaled(10);
                int gap = Scaled(6);
                int rowHeight = Scaled(27);

                // Inside the screen: a window whose smallest height is more than the screen's has its Close button out of reach,
                // as on a small laptop at 150%.
                Rectangle work = IsHandleCreated
                    ? Screen.FromControl(this).WorkingArea
                    : Screen.PrimaryScreen.WorkingArea;
                // Without a window there is no frame to measure yet, so this is an estimate.
                int chromeW = Math.Max(Width - ClientSize.Width, Scaled(16));
                int chromeH = Math.Max(Height - ClientSize.Height, Scaled(39));
                int roomW = Math.Max(Scaled(320), work.Width - chromeW);
                int roomH = Math.Max(Scaled(240), work.Height - chromeH);

                int minClientW = Math.Min(Scaled(640), roomW);
                int minClientH = Math.Min(Scaled(430), roomH);
                MinimumSize = new Size(minClientW + chromeW, minClientH + chromeH);
                ClientSize = new Size(
                    Math.Max(minClientW, Math.Min(Scaled(800), roomW)),
                    Math.Max(minClientH, Math.Min(Scaled(620), roomH)));

                _root.Padding = new Padding(pad, gap, pad, gap);

                foreach (string stackName in new[] { "outlookStack", "claudeStack", "appsStack", "updatesStack" })
                {
                    Control found = FindByName(this, stackName);
                    if (found != null)
                        found.Padding = new Padding(pad, gap, pad, gap);
                }

                foreach (GroupBox group in new[] { grpSearch, grpCaching, grpOst, grpModel, grpSignature, grpDraftFiles, grpClaude, grpVersion })
                    group.Margin = new Padding(0, 0, 0, gap);

                // A width of its own: as wide as the window, a choice of one line would look like a paragraph.
                cmbModel.Width = Scaled(360);
                cmbModel.DropDownWidth = Scaled(440);
                cmbModel.Margin = new Padding(0, 0, 0, gap);
                lblModelHelp.Margin = new Padding(0, 0, 0, gap);
                lblModelIdCaption.Margin = new Padding(0, 0, 0, 0);
                txtModel.Width = Scaled(280);
                txtModel.Margin = new Padding(0, Scaled(2), 0, gap);
                lblModelNote.Margin = new Padding(0, 0, 0, gap);
                lblModelState.Margin = new Padding(0, 0, 0, 0);

                lblHeader.Margin = new Padding(0, 0, 0, gap);
                chkMaster.Margin = new Padding(0, 0, 0, gap);
                lblRestart.Margin = new Padding(0, gap, 0, 0);

                lblCachedModeIntro.Margin = new Padding(0, gap, 0, Scaled(2));
                tblCachedMode.Margin = new Padding(0, 0, 0, 0);
                foreach (Control cell in tblCachedMode.Controls)
                    cell.Margin = new Padding(0, Scaled(2), Scaled(14), Scaled(2));
                foreach (ComboBox combo in cmbCachedModeChoice)
                {
                    // The height too, though a list sets its own: the grid goes by the height given here. Without it, it goes by
                    // the one from before the window had its font, which puts the names beside the lists too high and cuts the
                    // last list off.
                    combo.Size = new Size(Scaled(110), combo.PreferredHeight);
                    combo.DropDownWidth = Scaled(140);
                }
                lblStillLocked.Margin = new Padding(0, gap, 0, 0);
                lblCachedModeStatus.Margin = new Padding(0, gap, 0, 0);

                lblUpdateError.Margin = new Padding(0, gap, 0, 0);
                lblOpenChats.Margin = new Padding(0, gap, 0, 0);

                SizeButton(btnAddProject, Scaled(176), rowHeight);
                SizeButton(btnCopyCommand, Scaled(176), rowHeight);
                SizeButton(btnCheckUpdates, Scaled(176), rowHeight);
                foreach (Button button in new[] { btnAddProject, btnCopyCommand, btnCheckUpdates })
                    button.Margin = new Padding(0, gap, gap, 0);

                foreach (Button button in new[] { btnApply, btnClose })
                {
                    SizeButton(button, Scaled(88), rowHeight);
                    button.Margin = new Padding(gap, gap, 0, 0);
                }

                ApplyPromptMetrics(pad, gap, rowHeight);
                ApplyAiAppsMetrics(pad, gap, rowHeight);
                ApplyLeftOutMetrics(gap, rowHeight);
                ApplyExistingAccountsMetrics(gap, rowHeight);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings metrics: " + ex.Message);
            }
            finally
            {
                ResumeLayout(true);
            }
        }

        /// <summary>A button at its design width, or wider where its caption needs it.</summary>
        private static void SizeButton(Button button, int designWidth, int height)
        {
            int width = designWidth;
            try
            {
                width = Math.Max(designWidth, button.GetPreferredSize(Size.Empty).Width);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings button size: " + ex.Message);
            }
            button.Size = new Size(width, height);
        }

        private static Control FindByName(Control parent, string name)
        {
            foreach (Control child in parent.Controls)
            {
                if (child.Name == name)
                    return child;
                Control deeper = FindByName(child, name);
                if (deeper != null)
                    return deeper;
            }
            return null;
        }

        // ===== Wrapped labels =====
        //
        // The height of a wrapped text is measured, because the same sentence takes another number of lines at another scale. The
        // label does that itself, with AutoSize and a MaximumSize; this keeps that width equal to the room there is. The boxes of
        // the Prompts tab go along.

        protected override void OnLayout(LayoutEventArgs levent)
        {
            base.OnLayout(levent);
            ReflowWrappedLabels();
        }

        private void ReflowWrappedLabels()
        {
            if (_reflowing || _disposedCustom || IsDisposed)
                return;

            _reflowing = true;
            try
            {
                foreach (Label label in _wrapped)
                {
                    Control parent = label.Parent;
                    if (parent == null)
                        continue;

                    // Every wrapped label is in a container of one column, so its parent's width is its own.
                    int available = parent.ClientSize.Width
                                    - parent.Padding.Horizontal
                                    - label.Margin.Horizontal;
                    if (available < Scaled(80))
                        available = Scaled(80);

                    if (label.MaximumSize.Width != available)
                        label.MaximumSize = new Size(available, 0);
                }

                FitSectionEditors();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings reflow: " + ex.Message);
            }
            finally
            {
                _reflowing = false;
            }
        }

        /// <summary>Measures and lays out again after a text changed. Never throws.</summary>
        private void RelayoutAfterTextChange()
        {
            if (_disposedCustom || IsDisposed)
                return;
            try
            {
                ReflowWrappedLabels();
                PerformLayout();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings layout: " + ex.Message);
            }
        }
    }
}
