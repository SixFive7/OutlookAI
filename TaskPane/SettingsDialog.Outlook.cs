// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The Outlook tab: search on this PC, how much mail stays on it, and the room for it. The mailboxes left out of searches are in
    /// SettingsDialog.LeftOut.cs, and the accounts that exist already in SettingsDialog.ExistingAccounts.cs.
    /// </summary>
    public partial class SettingsDialog
    {
        private readonly Label lblHeader;
        private readonly CheckBox chkMaster;
        private readonly GroupBox grpSearch;
        private readonly CheckBox chkSearch;
        private readonly Label lblSearchValues;
        private readonly GroupBox grpCaching;
        private readonly CheckBox chkCaching;

        // The Cached Mode settings, one row each, in CachedModeSettings' order.
        private readonly CachedModeSetting[] _cachedModeSettings;
        private readonly Label lblCachedModeIntro;
        private readonly TableLayoutPanel tblCachedMode;
        private readonly Label[] lblCachedModeName;
        private readonly Label[] lblCachedModeInEffect;
        private readonly ComboBox[] cmbCachedModeChoice;
        private readonly Label[] lblCachedModeState;
        private readonly Label lblStillLocked;
        private readonly Label lblCachedModeStatus;
        // As long as Windows keeps one up: the text of a setting takes longer to read than the five seconds it gets by itself.
        private readonly ToolTip _cachedModeTips = new ToolTip { AutoPopDelay = 32000 };
        private readonly GroupBox grpOst;
        private readonly CheckBox chkOst;
        private readonly Label lblOstValues;
        private readonly Label lblRestart;

        // ===== Outlook tuning =====

        private void OnToggleChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            try
            {
                OutlookTuningService.SetMasterEnabled(chkMaster.Checked);
                OutlookTuningService.SetGroupEnabled(OutlookTuningService.GroupSearch, chkSearch.Checked);
                OutlookTuningService.SetGroupEnabled(OutlookTuningService.GroupCaching, chkCaching.Checked);
                OutlookTuningService.SetGroupEnabled(OutlookTuningService.GroupOst, chkOst.Checked);
                OutlookTuningService.ReconcileFromUi();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings toggle: " + ex.Message);
            }
            RefreshFromState();
        }

        // ===== The Cached Mode settings =====

        /// <summary>A grid cell: unwrapped, vertically centred against the list beside it.</summary>
        private Label NewGridLabel(string text, LabelRole role)
        {
            Label label = NewLabel(text, role, wrap: false);
            label.Anchor = AnchorStyles.Left;
            return label;
        }

        private void AddCachedModeRow(Control name, Control inEffect, Control choice, Control state)
        {
            tblCachedMode.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            tblCachedMode.RowCount = tblCachedMode.RowStyles.Count;
            int row = tblCachedMode.RowCount - 1;
            tblCachedMode.Controls.Add(name, 0, row);
            tblCachedMode.Controls.Add(inEffect, 1, row);
            tblCachedMode.Controls.Add(choice, 2, row);
            tblCachedMode.Controls.Add(state, 3, row);
        }

        /// <summary>
        /// A value chosen from a setting's list: stored at once, and the reconcile writes it to Outlook unless a policy sets it.
        /// The accounts that exist get it too. When that takes mail off the PC the person is asked first, and after a No the list
        /// goes back with the refresh.
        /// </summary>
        private void OnCachedModeChoiceChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            try
            {
                var combo = (ComboBox)sender;
                if (combo.SelectedIndex < 0)
                    return;
                CachedModeSetting setting = _cachedModeSettings[(int)combo.Tag];
                (OfflinePeriod period, bool? sharedFolders) = CachedModeSettings.ForExistingAccounts(setting, combo.SelectedIndex);
                if (MayTakeMailOffThisPc(period, sharedFolders))
                {
                    if (OutlookTuningService.SetCachedModeChoice(setting.Key, combo.SelectedIndex))
                    {
                        SetExistingAccounts(period, sharedFolders);
                    }
                    else
                    {
                        ShowCachedModeStatus("OutlookAI could not store " + setting.Caption.ToLowerInvariant()
                                             + " = " + Convert.ToString(combo.SelectedItem) + ".");
                    }
                    OutlookTuningService.ReconcileFromUi();
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings Cached Mode choice: " + ex.Message);
            }
            RefreshFromState();
        }

        /// <summary>
        /// The line under the settings: shown only when a choice could not be stored, or did not reach an account.
        /// </summary>
        private void ShowCachedModeStatus(string message)
        {
            lblCachedModeStatus.Text = message ?? "";
            lblCachedModeStatus.Visible = !string.IsNullOrEmpty(message);
            RelayoutAfterTextChange();
        }

        /// <summary>
        /// One row for each setting. Its list is on only where OutlookAI keeps the value and no policy sets it. Below the rows:
        /// why an earlier OutlookAI still locks one, and the accounts that exist already.
        /// </summary>
        private void RefreshCachedModeGrid(TuningSnapshot snap)
        {
            List<CachedModeSettingState> states = OutlookTuningService.GetCachedModeStates(snap);
            CachedModeSource periodSource = CachedModeSource.NotSet;
            for (int i = 0; i < _cachedModeSettings.Length; i++)
            {
                CachedModeSettingState state = null;
                foreach (CachedModeSettingState s in states)
                {
                    if (s.Setting.Key == _cachedModeSettings[i].Key)
                    {
                        state = s;
                        break;
                    }
                }

                if (state == null)
                {
                    lblCachedModeInEffect[i].Text = "(unknown)";
                    lblCachedModeState[i].Text = "Unknown";
                    cmbCachedModeChoice[i].SelectedIndex = -1;
                    cmbCachedModeChoice[i].Enabled = false;
                    continue;
                }

                if (state.Setting.IsPeriod)
                    periodSource = state.Source;
                lblCachedModeInEffect[i].Text = state.InEffect;
                cmbCachedModeChoice[i].SelectedIndex = state.DesiredIndex < cmbCachedModeChoice[i].Items.Count ? state.DesiredIndex : -1;
                cmbCachedModeChoice[i].Enabled = state.Editable;
                lblCachedModeState[i].Text = state.State;
            }

            lblStillLocked.Text = OutlookTuningService.WhyStillLocked(states);
            lblStillLocked.Visible = lblStillLocked.Text.Length > 0;
            ShowExistingAccounts(periodSource);
        }
    }
}
