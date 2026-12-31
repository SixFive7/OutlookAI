// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The mailboxes left out of searches (question 270), below the switches of the Search group and only while there are
    /// any: a line for each, and a button that takes it back. Leaving one out is not offered here, because the reason for it
    /// comes from a search.
    /// <para>
    /// The button acts at once and not at Apply now, like every switch and list of this tab: it is a decision, not text being
    /// typed. The list is the one the mail server reads at every search (<see cref="LeftOutMailboxesRegistry"/>), so the next
    /// search has the mailbox again. A search can take one back while this window is open; its row then goes with the next
    /// refresh or with a click on its button.
    /// </para>
    /// <para>
    /// The rows stand in a scroller as tall as they are, up to a limit, so a long list does not push the rest of the tab away.
    /// Its height is set by hand (<see cref="FitLeftOut"/>) whenever the rows' own height changes: the lines in them wrap.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        /// <summary>From here on the rows scroll: four of one line each, and a part of the fifth, which shows that there are more.</summary>
        private const int LeftOutMostHeight = 150;

        private readonly ILeftOutMailboxes _leftOutMailboxes = new LeftOutMailboxesRegistry();

        private TableLayoutPanel _leftOutBox;
        private Label lblLeftOut;
        private Label lblLeftOutHelp;
        private Panel _leftOutScroller;
        private TableLayoutPanel _leftOutRows;

        /// <summary>Shown only when a mailbox could not be taken back.</summary>
        private Label lblLeftOutProblem;

        private readonly List<LeftOutRow> _leftOut = new List<LeftOutRow>();

        /// <summary>One mailbox: its line, in a stack of its own to wrap in, and its button.</summary>
        private sealed class LeftOutRow
        {
            public string StoreEntryId;
            public string Name;
            public TableLayoutPanel Cell;
            public Label Line;
            public Button Again;
        }

        private Control BuildLeftOutControls()
        {
            lblLeftOut = NewLabel("Left out of the AI's searches:", LabelRole.Body, wrap: true);
            lblLeftOut.Name = "lblLeftOut";
            lblLeftOutHelp = NewLabel(
                "Every answer says that a mailbox in this list was not searched. " + LeftOutTexts.BackByItself
                + ". Search again takes it back now. If it still cannot be searched, the next search says so.",
                LabelRole.Secondary, wrap: true);
            lblLeftOutHelp.Name = "lblLeftOutHelp";

            _leftOutRows = new TableLayoutPanel
            {
                Name = "leftOutRows",
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 0,
                Margin = Padding.Empty,
            };
            _leftOutRows.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _leftOutRows.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _leftOutScroller = NewScroller("leftOutScroller", _leftOutRows);
            // Not before the scroller is there, which FitLeftOut sizes: the rows change size as they are put into it.
            _leftOutRows.SizeChanged += (s, e) => FitLeftOut();
            _leftOutScroller.Dock = DockStyle.Top;
            // The scroll bar takes its width from the lines, and it comes while they are being measured: once more after that.
            _leftOutScroller.ClientSizeChanged += (s, e) => UiThread.Post(this, _disposedCustom, ReflowWrappedLabels);

            lblLeftOutProblem = NewLabel("", LabelRole.Warning, wrap: true);
            lblLeftOutProblem.Name = "lblLeftOutProblem";
            lblLeftOutProblem.Visible = false;
            lblLeftOutProblem.UseMnemonic = false;

            _leftOutBox = NewStack("leftOutBox", lblLeftOut, lblLeftOutHelp, _leftOutScroller, lblLeftOutProblem);
            _leftOutBox.Dock = DockStyle.Fill;
            _leftOutBox.Visible = false;
            return _leftOutBox;
        }

        private void ApplyLeftOutMetrics(int gap, int rowHeight)
        {
            _leftOutBox.Margin = new Padding(0, gap * 2, 0, 0);
            lblLeftOutHelp.Margin = new Padding(0, 0, 0, gap);
            lblLeftOutProblem.Margin = new Padding(0, gap, 0, 0);
            foreach (LeftOutRow row in _leftOut)
                ApplyLeftOutRowMetrics(row, gap, rowHeight);
            FitLeftOut();
        }

        private void ApplyLeftOutRowMetrics(LeftOutRow row, int gap, int rowHeight)
        {
            // Down to where the button's caption stands, which is centred in its height.
            row.Line.Margin = new Padding(0, Scaled(6), gap, gap);
            row.Again.Margin = new Padding(gap, 0, 0, gap);
            SizeButton(row.Again, Scaled(104), rowHeight);
        }

        private void FitLeftOut()
        {
            int height = Math.Min(_leftOutRows.Height, Scaled(LeftOutMostHeight));
            if (_leftOutScroller.Height != height)
                _leftOutScroller.Height = height;
        }

        /// <summary>Shows the list as it is now. The rows are made anew only where they are others than the ones shown, so a button keeps the focus.</summary>
        private void ShowLeftOut()
        {
            try
            {
                IReadOnlyList<LeftOutMailbox> leftOut = _leftOutMailboxes.Read();
                List<string> lines = leftOut.Select(m => LeftOutTexts.Line(m, TimeZoneInfo.Local, CultureInfo.CurrentCulture)).ToList();
                if (!leftOut.Select(m => m.StoreEntryId).SequenceEqual(_leftOut.Select(row => row.StoreEntryId))
                    || !lines.SequenceEqual(_leftOut.Select(row => row.Line.Text)))
                    MakeLeftOutRows(leftOut, lines);
                _leftOutBox.Visible = leftOut.Count > 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings left out: " + ex.Message);
            }
        }

        private void MakeLeftOutRows(IReadOnlyList<LeftOutMailbox> leftOut, IReadOnlyList<string> lines)
        {
            _leftOutRows.SuspendLayout();
            try
            {
                foreach (LeftOutRow old in _leftOut)
                {
                    _wrapped.Remove(old.Line);
                    _bodyLabels.Remove(old.Line);
                    old.Cell.Dispose();
                    old.Again.Dispose();
                }

                _leftOut.Clear();
                _leftOutRows.Controls.Clear();
                _leftOutRows.RowStyles.Clear();
                _leftOutRows.RowCount = 0;
                for (int i = 0; i < leftOut.Count; i++)
                {
                    var row = new LeftOutRow
                    {
                        StoreEntryId = leftOut[i].StoreEntryId,
                        Name = leftOut[i].Name,
                        Line = NewLabel(lines[i], LabelRole.Body, wrap: true),
                        Again = NewButton("Search again", "btnSearchAgain" + i.ToString(CultureInfo.InvariantCulture)),
                    };
                    // A mailbox may have an ampersand in its name.
                    row.Line.UseMnemonic = false;
                    row.Again.AccessibleName = "Search again in " + row.Name;
                    row.Again.Click += (s, e) => SearchAgain(row);
                    row.Cell = NewStack("leftOutCell" + i.ToString(CultureInfo.InvariantCulture), row.Line);
                    row.Cell.Dock = DockStyle.Fill;
                    ApplyLeftOutRowMetrics(row, Scaled(6), Scaled(27));

                    _leftOutRows.RowStyles.Add(new RowStyle(SizeType.AutoSize));
                    _leftOutRows.RowCount = _leftOutRows.RowStyles.Count;
                    _leftOutRows.Controls.Add(row.Cell, 0, i);
                    _leftOutRows.Controls.Add(row.Again, 1, i);
                    _leftOut.Add(row);
                }

                ThemeService.Paint(_leftOutRows);
            }
            finally
            {
                _leftOutRows.ResumeLayout(true);
            }
        }

        private void SearchAgain(LeftOutRow row)
        {
            bool back = false;
            try
            {
                back = _leftOutMailboxes.TakeBackNow(row.StoreEntryId);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings search again: " + ex.Message);
            }

            lblLeftOutProblem.Text = back ? "" : row.Name + " is still left out: Windows did not let OutlookAI change its list.";
            lblLeftOutProblem.Visible = !back;

            // The row goes with its button, which is still being clicked here.
            int place = _leftOut.IndexOf(row);
            UiThread.Post(this, _disposedCustom, () =>
            {
                ShowLeftOut();
                RelayoutAfterTextChange();
                if (_leftOut.Count > 0 && place >= 0)
                    _leftOut[Math.Min(place, _leftOut.Count - 1)].Again.Focus();
            });
        }
    }
}
