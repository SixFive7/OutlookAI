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
        private Label lblHeader;
        private CheckBox chkMaster;
        private GroupBox grpSearch;
        private CheckBox chkSearch;
        private Label lblSearchValues;
        private GroupBox grpCaching;
        private CheckBox chkCaching;

        // The Cached Mode settings, one row each, in CachedModeSettings' order.
        private CachedModeSetting[] _cachedModeSettings;
        private Label lblCachedModeIntro;
        private TableLayoutPanel tblCachedMode;
        private Label[] lblCachedModeName;
        private Label[] lblCachedModeInEffect;
        private ComboBox[] cmbCachedModeChoice;
        private Label[] lblCachedModeState;
        private Label lblStillLocked;
        private Label lblCachedModeStatus;
        // As long as Windows keeps one up: the text of a setting takes longer to read than the five seconds it gets by itself.
        private readonly ToolTip _cachedModeTips = new ToolTip { AutoPopDelay = 32000 };
        private GroupBox grpOst;
        private CheckBox chkOst;
        private Label lblOstValues;
        private Label lblRestart;

        private void BuildOutlookControls()
        {
            lblHeader = NewLabel(
                "OutlookAI keeps these Outlook settings for you: search on this PC, your mail kept on this PC, "
                + "and room for it in Outlook's data file. What you switch off here stays as it is, and OutlookAI no "
                + "longer looks after it.",
                LabelRole.Secondary, wrap: true);

            chkMaster = NewCheck("chkMaster", "Let OutlookAI keep these Outlook settings");

            chkSearch = NewCheck("chkSearch", "Let Outlook search on this PC");
            lblSearchValues = NewLabel("", LabelRole.Body, wrap: true);
            lblSearchValues.Name = "lblSearchValues";
            grpSearch = NewGroup("grpSearch", "Search",
                                 chkSearch, lblSearchValues, BuildLeftOutControls());

            chkCaching = NewCheck("chkCaching", "Keep the settings below in place");

            // Each row: what Outlook uses, the value OutlookAI writes, which is stored as soon as it is chosen, and who sets it.
            lblCachedModeIntro = NewLabel(
                "OutlookAI writes these as your own Outlook settings, which Outlook uses for accounts you add. When you "
                + "choose the offline period or shared folders, the Exchange accounts you already have get it too. A value "
                + "your organization sets by policy comes first in Outlook, so OutlookAI shows it and leaves it alone.",
                LabelRole.Secondary, wrap: true);
            lblCachedModeIntro.Name = "lblCachedModeIntro";

            _cachedModeSettings = new List<CachedModeSetting>(CachedModeSettings.AllSettings).ToArray();
            int rows = _cachedModeSettings.Length;
            lblCachedModeName = new Label[rows];
            lblCachedModeInEffect = new Label[rows];
            cmbCachedModeChoice = new ComboBox[rows];
            lblCachedModeState = new Label[rows];
            tblCachedMode = new TableLayoutPanel
            {
                Name = "tblCachedMode",
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 4,
                RowCount = 0,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                Margin = Padding.Empty,
            };
            for (int c = 0; c < 4; c++)
                tblCachedMode.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            AddCachedModeRow(NewGridLabel("Setting", LabelRole.Secondary), NewGridLabel("In effect", LabelRole.Secondary),
                             NewGridLabel("OutlookAI sets", LabelRole.Secondary), NewGridLabel("State", LabelRole.Secondary));
            for (int i = 0; i < rows; i++)
            {
                CachedModeSetting setting = _cachedModeSettings[i];
                lblCachedModeName[i] = NewGridLabel(setting.Caption, LabelRole.Body);
                lblCachedModeName[i].Name = "lblCachedMode" + setting.Key;
                _cachedModeTips.SetToolTip(lblCachedModeName[i], setting.Detail);
                lblCachedModeInEffect[i] = NewGridLabel("", LabelRole.Body);
                lblCachedModeInEffect[i].Name = "lblCachedModeInEffect" + setting.Key;
                cmbCachedModeChoice[i] = new ComboBox
                {
                    Name = "cmbCachedMode" + setting.Key,
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Anchor = AnchorStyles.Left,
                    FormattingEnabled = false,
                    Tag = i,
                    AccessibleName = setting.Caption + ", the value OutlookAI sets",
                    AccessibleDescription = setting.Detail,
                };
                foreach (string label in CachedModeSettings.ChoiceLabels(setting))
                    cmbCachedModeChoice[i].Items.Add(label);
                lblCachedModeState[i] = NewGridLabel("", LabelRole.Body);
                lblCachedModeState[i].Name = "lblCachedModeState" + setting.Key;
                AddCachedModeRow(lblCachedModeName[i], lblCachedModeInEffect[i], cmbCachedModeChoice[i], lblCachedModeState[i]);
            }

            // Hidden unless an earlier OutlookAI still locks a row above it.
            lblStillLocked = NewLabel("", LabelRole.Warning, wrap: true);
            lblStillLocked.Name = "lblStillLocked";
            lblStillLocked.Visible = false;

            // Hidden until a choice could not be stored, or did not reach an account.
            lblCachedModeStatus = NewLabel("", LabelRole.Warning, wrap: true);
            lblCachedModeStatus.Name = "lblCachedModeStatus";
            lblCachedModeStatus.Visible = false;

            grpCaching = NewGroup("grpCaching", "Mail kept on this PC",
                                  chkCaching, lblCachedModeIntro, tblCachedMode, lblStillLocked, BuildExistingAccountsControls(),
                                  lblCachedModeStatus);

            // Asked for, because the number can be changed in the registry.
            chkOst = NewCheck("chkOst",
                "Let Outlook's data file grow to " + OutlookTuningService.DescribeOstMaxSize());
            lblOstValues = NewLabel("", LabelRole.Body, wrap: true);
            lblOstValues.Name = "lblOstValues";
            grpOst = NewGroup("grpOst", "Room for Outlook's data file", chkOst, lblOstValues);

            lblRestart = NewLabel("Restart Outlook to apply pending changes.",
                                  LabelRole.Warning, wrap: true);
            lblRestart.Name = "lblRestart";
            lblRestart.Visible = false;

            chkMaster.CheckedChanged += OnToggleChanged;
            chkSearch.CheckedChanged += OnToggleChanged;
            chkCaching.CheckedChanged += OnToggleChanged;
            chkOst.CheckedChanged += OnToggleChanged;
            foreach (ComboBox combo in cmbCachedModeChoice)
                combo.SelectedIndexChanged += OnCachedModeChoiceChanged;
        }

        private void OnToggleChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            var box = (CheckBox)sender;
            bool wanted = box.Checked;
            try
            {
                // This one alone: a box shows no where Windows did not tell, which is not what was chosen.
                if (box == chkMaster)
                    OutlookTuningService.SetMasterEnabled(wanted);
                else
                    OutlookTuningService.SetGroupEnabled(
                        box == chkSearch ? OutlookTuningService.GroupSearch : box == chkCaching ? OutlookTuningService.GroupCaching : OutlookTuningService.GroupOst,
                        wanted);
                OutlookTuningService.ReconcileFromUi();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings toggle: " + ex.Message);
            }
            RefreshFromState();

            // The boxes show what is stored now.
            if (box.Checked != wanted)
                SetStatus(NotStored, StatusKind.Failed);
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
                if (MayTakeMailOffThisPc(period, sharedFolders, out IReadOnlyList<ExistingAccount> asked))
                {
                    if (OutlookTuningService.SetCachedModeChoice(setting.Key, combo.SelectedIndex))
                    {
                        SetExistingAccounts(asked, period, sharedFolders);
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
