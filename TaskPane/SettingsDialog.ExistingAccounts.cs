// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The Exchange accounts that exist already, below the Cached Mode settings (Q145 (a)). Outlook goes by those settings only
    /// for an account that is added; one that exists has its own offline period and its own box "Download shared folders". So a
    /// choice above sets them too (<see cref="OnCachedModeChoiceChanged"/>), and a line for each says what it is set to.
    /// <para>
    /// The button is for the accounts that are set otherwise than the lists say, which a choice cannot reach while the list
    /// already shows it: the shipped "All", on a PC whose account keeps a year.
    /// </para>
    /// <para>
    /// A shorter period takes older mail off the PC, and Outlook does it as it restarts. So the window says that first, and
    /// without a Yes nothing changes. OutlookAI never restarts Outlook: the line at the end of the tab asks the person to.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        /// <summary>The profile this Outlook runs with, which stays the same for as long as it runs.</summary>
        private readonly string _profile = ThisAddIn.RunningProfile();

        private Label lblExistingAccounts;
        private Button btnExistingAccounts;

        private Control BuildExistingAccountsControls()
        {
            lblExistingAccounts = NewLabel("", LabelRole.Body, wrap: true);
            lblExistingAccounts.Name = "lblExistingAccounts";
            lblExistingAccounts.UseMnemonic = false;
            btnExistingAccounts = NewButton("Use the settings above for these accounts too", "btnExistingAccounts");
            btnExistingAccounts.Click += OnExistingAccountsFollow;
            TableLayoutPanel box = NewStack("existingAccounts", lblExistingAccounts, NewButtonRow("existingAccountsButtons", btnExistingAccounts));
            box.Dock = DockStyle.Fill;
            return box;
        }

        private void ApplyExistingAccountsMetrics(int gap, int rowHeight)
        {
            lblExistingAccounts.Margin = new Padding(0, gap, 0, 0);
            SizeButton(btnExistingAccounts, Scaled(176), rowHeight);
            btnExistingAccounts.Margin = new Padding(0, gap, gap, 0);
        }

        private void ShowExistingAccounts(CachedModeSource periodSource)
        {
            IReadOnlyList<ExistingAccount> accounts = ExistingAccounts.Of(_profile).Read();
            lblExistingAccounts.Text = CachedModeSettings.ExistingAccountAdvice(periodSource, accounts);
            lblExistingAccounts.Visible = lblExistingAccounts.Text.Length > 0;
            (OfflinePeriod period, bool? sharedFolders) = ChosenForExistingAccounts();
            btnExistingAccounts.Visible = accounts != null && ExistingAccounts.Differ(accounts, period, sharedFolders);
        }

        /// <summary>What the lists say, as far as they can be changed: what a policy sets holds for every account already.</summary>
        private (OfflinePeriod, bool?) ChosenForExistingAccounts()
        {
            OfflinePeriod period = null;
            bool? sharedFolders = null;
            for (int i = 0; i < _cachedModeSettings.Length; i++)
            {
                if (!cmbCachedModeChoice[i].Enabled)
                    continue;
                (OfflinePeriod chosen, bool? shared) = CachedModeSettings.ForExistingAccounts(_cachedModeSettings[i], cmbCachedModeChoice[i].SelectedIndex);
                period = period ?? chosen;
                sharedFolders = sharedFolders ?? shared;
            }
            return (period, sharedFolders);
        }

        private void OnExistingAccountsFollow(object sender, EventArgs e)
        {
            try
            {
                (OfflinePeriod period, bool? sharedFolders) = ChosenForExistingAccounts();
                if (MayTakeMailOffThisPc(period, sharedFolders))
                    SetExistingAccounts(period, sharedFolders);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings existing accounts: " + ex.Message);
            }
            RefreshFromState();
        }

        /// <summary>Whether to go on: yes when no mail leaves this PC by it, and else the person's answer, with No as the one a stray Enter gives.</summary>
        private bool MayTakeMailOffThisPc(OfflinePeriod period, bool? sharedFolders)
        {
            IReadOnlyList<ExistingAccount> accounts = ExistingAccounts.Of(_profile).Read();
            string question = accounts == null ? null : ExistingAccounts.QuestionBefore(accounts, period, sharedFolders);
            return question == null
                || MessageBox.Show(this, question, "OutlookAI", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
        }

        /// <summary>Sets them, and says below which could not be set. Nothing to set leaves the accounts unread.</summary>
        private void SetExistingAccounts(OfflinePeriod period, bool? sharedFolders)
        {
            ShowCachedModeStatus(period == null && sharedFolders == null
                ? ""
                : string.Join(Environment.NewLine, OutlookTuningService.SetExistingAccounts(_profile, period, sharedFolders).NotDone));
        }
    }
}
