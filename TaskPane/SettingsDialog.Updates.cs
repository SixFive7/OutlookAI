// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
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

        /// <summary>Shows the version line and the update's error. Never throws.</summary>
        private void RefreshVersionLine()
        {
            if (_disposedCustom || IsDisposed)
                return;
            try
            {
                // Every time: a check started from the pane switches this button off too.
                btnCheckUpdates.Enabled = !_checkInFlight && !UpdateService.IsChecking;

                string error = UpdateService.LastError;
                SetLabel(lblVersion, UpdateService.VersionLine());
                SetLabel(lblUpdateError, string.IsNullOrEmpty(error) ? "" : "The last update did not go through: " + error);
                lblUpdateError.Visible = !string.IsNullOrEmpty(error);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Version line refresh: " + ex.Message);
            }
        }

        /// <summary>Comes on any thread. A static event, so <see cref="Dispose(bool)"/> has to unhook it.</summary>
        private void OnUpdateStateChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposedCustom, RefreshVersionLine);
        }

        // Nothing may leave an async void handler: it would end Outlook. What became of the check is on the lines above the
        // button.
        private async void OnCheckForUpdates(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            if (_checkInFlight)
                return;
            _checkInFlight = true;
            RefreshVersionLine();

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
                RefreshVersionLine();
            }
        }
    }
}
