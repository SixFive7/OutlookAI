// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Drawing;
using System.Windows.Forms;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>The Updates tab: the version, and what became of the last look for a newer one.</summary>
    public partial class SettingsDialog
    {
        private GroupBox grpVersion;
        private Label lblVersion;
        private Label lblUpdateError;
        private Label lblOpenChats;
        private Button btnCheckUpdates;

        /// <summary>
        /// Only for the time in "checked 4m ago": everything else comes on <see cref="UpdateService.StateChanged"/>.
        /// </summary>
        private readonly Timer _versionTimer;

        /// <summary>Set from a click on "Check for updates" until that check is done, also one that ends at once.</summary>
        private bool _checkInFlight;

        /// <summary>
        /// Whether the line with the update's error is shown. Kept here, because <see cref="Control.Visible"/> also says false
        /// while another tab is in front.
        /// </summary>
        private bool _showUpdateError;

        private void BuildUpdatesControls()
        {
            // The text is UpdateService's, as the pane's is, so the two agree.
            lblVersion = NewLabel("", LabelRole.Secondary, wrap: true);
            lblVersion.Name = "lblVersion";
            lblUpdateError = NewLabel("", LabelRole.Warning, wrap: true);
            lblUpdateError.Name = "lblUpdateError";
            lblUpdateError.Visible = false;
            lblOpenChats = NewLabel(UpdateService.OpenChats, LabelRole.Secondary, wrap: true);
            lblOpenChats.Name = "lblOpenChats";
            btnCheckUpdates = NewButton("Check for updates", "btnCheckUpdates");
            grpVersion = NewGroup("grpVersion", "Version and updates",
                                  lblVersion, lblUpdateError, lblOpenChats,
                                  NewButtonRow("updateButtons", btnCheckUpdates));

            btnCheckUpdates.Click += OnCheckForUpdates;
        }

        /// <summary>
        /// Shows the version line and the update's error, and returns whether either now takes another room, so that the window
        /// has to be laid out again. Never throws.
        /// </summary>
        private bool RefreshVersionLine()
        {
            if (_disposedCustom || IsDisposed)
                return false;
            try
            {
                string line = UpdateService.VersionLine();
                string error = UpdateService.LastError;
                bool showError = !string.IsNullOrEmpty(error);
                string errorText = showError ? "Last update check failed: " + error : "";

                // Every time: a check started from the pane switches this button off too.
                btnCheckUpdates.Enabled = !_checkInFlight && !UpdateService.IsChecking;

                // A line that comes or goes moves everything under it.
                bool relayout = _showUpdateError != showError;

                relayout |= SetMeasuredText(lblVersion, line);
                relayout |= SetMeasuredText(lblUpdateError, errorText);

                _showUpdateError = showError;
                lblUpdateError.Visible = showError;
                return relayout;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Version line refresh: " + ex.Message);
                return false;
            }
        }

        /// <summary>Lays the window out again only when it has to: this comes by itself while a person reads the page.</summary>
        private void RefreshVersionLineAndRelayout()
        {
            if (RefreshVersionLine())
                RelayoutAfterTextChange();
        }

        /// <summary>Comes on any thread. A static event, so <see cref="Dispose(bool)"/> has to unhook it.</summary>
        private void OnUpdateStateChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposedCustom, RefreshVersionLineAndRelayout);
        }

        /// <summary>Sets a label's text and returns whether it now needs another height at the width it has.</summary>
        private static bool SetMeasuredText(Label label, string text)
        {
            if (label.Text == text)
                return false;
            var room = new Size(label.MaximumSize.Width > 0 ? label.MaximumSize.Width : Math.Max(1, label.Width), 0);
            int before = label.GetPreferredSize(room).Height;
            label.Text = text;
            return label.GetPreferredSize(room).Height != before;
        }

        // Nothing may leave an async void handler: it would end Outlook. What became of the check is on the lines above the
        // button.
        private async void OnCheckForUpdates(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            if (_checkInFlight)
                return;
            _checkInFlight = true;
            RefreshVersionLineAndRelayout();

            try
            {
                await UpdateService.CheckNowAsync();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Manual update check: " + ex.Message);
            }
            finally
            {
                // The window can be gone by now. RefreshVersionLine does nothing then.
                _checkInFlight = false;
                RefreshVersionLineAndRelayout();
            }
        }
    }
}
