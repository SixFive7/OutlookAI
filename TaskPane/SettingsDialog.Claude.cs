// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>The Claude Code tab: the model, and what the pane gives Claude and lets it choose.</summary>
    public partial class SettingsDialog
    {
        private readonly GroupBox grpModel;
        private readonly Label lblModelHelp;
        private readonly ComboBox cmbModel;
        private readonly Label lblModelIdCaption;
        private readonly TextBox txtModel;
        private readonly Label lblModelNote;
        private readonly Label lblModelState;

        private readonly GroupBox grpDraftFiles;
        private readonly CheckBox chkDraftFiles;
        private readonly Label lblDraftFilesHelp;

        private readonly GroupBox grpSignature;
        private readonly CheckBox chkAutoSignature;
        private readonly Label lblAutoSignatureHelp;

        // The next draft follows it.
        private void OnAutoSignatureChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            ClaudeService.SetAutoChooseSignature(chkAutoSignature.Checked);
        }

        // The next request follows it; one that runs has its files already.
        private void OnDraftFilesChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            ClaudeService.SetGiveDraftFiles(chkDraftFiles.Checked);
        }

        // ===== Model =====

        private void OnModelChoiceChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;

            var choice = cmbModel.SelectedItem as ModelChoice;
            if (choice == null)
                return;

            if (choice.Kind == ModelChoiceKind.Custom)
            {
                // Nothing is stored yet: the id typed next is the decision, and until then the model stays as it was.
                ShowModelBox(true);
                RefreshModelLines();
                RelayoutAfterTextChange();
                try
                {
                    txtModel.Focus();
                    txtModel.SelectAll();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Model focus: " + ex.Message);
                }
                return;
            }

            ShowModelBox(false);
            // What the entry stores; the default's Alias is null and therefore clears the value.
            ClaudeService.SetConfiguredModel(choice.Alias);
            RefreshModelLines();
            RelayoutAfterTextChange();
        }

        private void ShowModelBox(bool custom)
        {
            lblModelIdCaption.Visible = custom;
            txtModel.Visible = custom;
        }

        private void OnModelIdEdited(object sender, EventArgs e)
        {
            if (_updating)
                return;
            // Nothing is stored while it is typed.
            RefreshModelLines();
            RelayoutAfterTextChange();
        }

        private void OnModelIdKeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode != Keys.Enter)
                return;
            // Handled here, or Windows beeps: this window has no default button.
            e.Handled = true;
            e.SuppressKeyPress = true;
            CommitCustomModel();
        }

        /// <summary>
        /// Stores the id in the Custom box when it can be one. An empty box changes nothing: the list's first entry is there to
        /// clear the model, and the person may be in the middle of typing.
        /// </summary>
        private void CommitCustomModel()
        {
            if (_updating || _disposedCustom || IsDisposed)
                return;

            var choice = cmbModel.SelectedItem as ModelChoice;
            if (choice == null || choice.Kind != ModelChoiceKind.Custom)
                return;

            string typed = txtModel.Text == null ? "" : txtModel.Text.Trim();
            if (typed.Length == 0 || !ModelCatalog.IsWellFormedModelId(typed))
            {
                // The note already says why nothing was stored.
                RefreshModelLines();
                RelayoutAfterTextChange();
                return;
            }

            // Unchanged means untouched: writing it again would owe the person a warning they had.
            if (!string.Equals(typed, ClaudeService.ConfiguredModel, StringComparison.Ordinal))
                ClaudeService.SetConfiguredModel(typed);

            RefreshModelLines();
            RelayoutAfterTextChange();
        }

        /// <summary>
        /// Shows the stored model: its entry in the list, or Custom with the id in the box. Nothing stored means the first entry,
        /// the newest Opus.
        /// </summary>
        private void LoadModelFromStore()
        {
            string stored = ClaudeService.ConfiguredModel;

            _updating = true;
            try
            {
                int index = ModelCatalog.EntryFor(stored);
                cmbModel.SelectedIndex = index;
                bool custom = index == cmbModel.Items.Count - 1;
                ShowModelBox(custom);
                if (custom && stored != null)
                    txtModel.Text = stored;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Model load: " + ex.Message);
            }
            finally
            {
                _updating = false;
            }

            RefreshModelLines();
        }

        /// <summary>
        /// The lines under the list: what is asked for now, and what there is to say of an id typed by hand. An entry of the list
        /// gets no such note, because Claude Code turns it into a model itself.
        /// </summary>
        private void RefreshModelLines()
        {
            try
            {
                string stored = ClaudeService.ModelToSend;
                string sending = stored == null
                    ? "Claude Code picks the model."
                    : "OutlookAI asks Claude Code for: " + stored;

                string note = null;
                string pending = null;
                var choice = cmbModel.SelectedItem as ModelChoice;
                if (choice != null && choice.Kind == ModelChoiceKind.Custom)
                {
                    string typed = txtModel.Text == null ? "" : txtModel.Text.Trim();
                    if (typed.Length == 0)
                        note = null;
                    else if (!ModelCatalog.IsWellFormedModelId(typed))
                        note = ModelCatalog.MalformedModelNote;
                    else if (!ModelCatalog.IsKnownFamily(typed))
                        note = ModelCatalog.UnverifiedModelNote;

                    // Without this the box shows one model and the line below it another, and nothing says why.
                    if (ModelCatalog.IsWellFormedModelId(typed)
                        && !string.Equals(typed, stored, StringComparison.Ordinal))
                    {
                        pending = "Press Enter, or click outside the box, to start using \""
                                  + typed + "\" - for now, "
                                  + (stored == null
                                      ? "Claude Code picks the model."
                                      : "OutlookAI still asks Claude Code for \"" + stored + "\".");
                    }
                }

                SetLabel(lblModelState, pending == null ? sending : pending);

                SetLabel(lblModelNote, note == null ? "" : note);
                lblModelNote.Visible = note != null;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Model lines: " + ex.Message);
            }
        }
    }
}
