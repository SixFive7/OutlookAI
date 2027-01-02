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
        private GroupBox grpModel;
        private Label lblModelHelp;
        private ComboBox cmbModel;
        private Label lblModelIdCaption;
        private TextBox txtModel;
        private Label lblModelNote;
        private Label lblModelState;

        private GroupBox grpDraftFiles;
        private CheckBox chkDraftFiles;
        private Label lblDraftFilesHelp;

        private GroupBox grpSignature;
        private CheckBox chkAutoSignature;
        private Label lblAutoSignatureHelp;

        private void BuildClaudeControls()
        {
            // --- The model ---
            lblModelHelp = NewLabel(
                "Which model OutlookAI asks for, always with the highest effort. The default is "
                + "the newest Opus, also one released later, without an OutlookAI update. You can "
                + "also let Claude Code decide, or pick another model.",
                LabelRole.Secondary, wrap: true);
            lblModelHelp.Name = "lblModelHelp";

            cmbModel = new ComboBox
            {
                Name = "cmbModel",
                AccessibleName = "Model",
                // A list only: the id of a model has a box of its own below.
                DropDownStyle = ComboBoxStyle.DropDownList,
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
                // Its entries are names and no model ids, so the list does not go out of date (ModelCatalog).
                FormattingEnabled = false,
            };
            foreach (ModelChoice choice in ModelCatalog.BuildChoices())
                cmbModel.Items.Add(choice);

            lblModelIdCaption = NewLabel("Model id", LabelRole.Body, wrap: false);
            lblModelIdCaption.Name = "lblModelIdCaption";

            txtModel = new TextBox
            {
                Name = "txtModel",
                AccessibleName = "Model id",
                Anchor = AnchorStyles.Left | AnchorStyles.Top,
            };
            // There for the Custom entry only: an id typed anywhere else would not be what is sent.
            ShowModelBox(false);

            // Hidden until RefreshModelLines has something to say.
            lblModelNote = NewLabel("", LabelRole.Warning, wrap: true);
            lblModelNote.Name = "lblModelNote";
            lblModelNote.Visible = false;

            // What Claude Code is asked for, by the name it gets.
            lblModelState = NewLabel("", LabelRole.Secondary, wrap: true);
            lblModelState.Name = "lblModelState";

            grpModel = NewGroup("grpModel", "Model",
                                lblModelHelp, cmbModel, lblModelIdCaption, txtModel,
                                lblModelNote, lblModelState);

            // --- The pictures and attachments of a draft ---
            chkDraftFiles = NewCheck("chkDraftFiles", "Give Claude the pictures and attachments of your draft");
            lblDraftFilesHelp = NewLabel(
                "When you ask the AI Assistant sidebar to change a draft, Claude also gets the pictures in it "
                + "and in the mail you are answering, and the files you attached. They leave this PC then, as "
                + "your text does, and go to Anthropic. From a picture only the part that shows goes along, "
                + "without the place and the camera a photo file names. The sidebar says what goes along. "
                + "\"Draft new email\" and the choice of a signature never send any. Untick this and only the text "
                + "of your mail is sent.",
                LabelRole.Secondary, wrap: true);
            lblDraftFilesHelp.Name = "lblDraftFilesHelp";
            grpDraftFiles = NewGroup("grpDraftFiles", "Pictures and attachments", chkDraftFiles, lblDraftFilesHelp);

            // --- The signature ---
            chkAutoSignature = NewCheck("chkAutoSignature", "Allow the AI to automatically choose the correct signature");
            lblAutoSignatureHelp = NewLabel(
                "When the AI writes or rewrites a mail in the AI Assistant sidebar, it also puts in "
                + "the signature that suits the mail - its language, for one - from the signatures the "
                + "sending account can use, also where the mail had none. Nothing happens to a signature "
                + "when you open, start or edit a mail yourself, and the AI leaves a signature you "
                + "changed after it put one in or while it was writing.",
                LabelRole.Secondary, wrap: true);
            lblAutoSignatureHelp.Name = "lblAutoSignatureHelp";
            grpSignature = NewGroup("grpSignature", "Signature", chkAutoSignature, lblAutoSignatureHelp);

            chkAutoSignature.CheckedChanged += OnAutoSignatureChanged;
            chkDraftFiles.CheckedChanged += OnDraftFilesChanged;
            cmbModel.SelectedIndexChanged += OnModelChoiceChanged;
            // An id is stored when the box is left, with Enter, by Apply now and on closing, never while it is typed.
            txtModel.Leave += (s, e) => CommitCustomModel();
            txtModel.KeyDown += OnModelIdKeyDown;
            txtModel.TextChanged += OnModelIdEdited;
        }

        // The next draft follows it.
        private void OnAutoSignatureChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            if (!ClaudeService.SetAutoChooseSignature(chkAutoSignature.Checked))
                ShowClaudeChoicesNotStored();
        }

        // It holds from now on, also for a request that runs: that reads it again before anything more goes.
        private void OnDraftFilesChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            if (!ClaudeService.SetGiveDraftFiles(chkDraftFiles.Checked))
                ShowClaudeChoicesNotStored();
        }

        private void LoadClaudeChoices()
        {
            chkAutoSignature.Checked = ClaudeService.AutoChooseSignature;
            chkDraftFiles.Checked = ClaudeService.GiveDraftFiles == true;
        }

        /// <summary>
        /// Windows did not let OutlookAI store a choice. What shows is what is stored again, or a person would believe that their
        /// pictures stay here while they go to Claude.
        /// </summary>
        private void ShowClaudeChoicesNotStored()
        {
            _updating = true;
            try
            {
                LoadClaudeChoices();
            }
            finally
            {
                _updating = false;
            }

            LoadModelFromStore();
            RelayoutAfterTextChange();
            SetStatus(NotStored, StatusKind.Failed);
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
            if (!ClaudeService.SetConfiguredModel(choice.Alias))
            {
                ShowClaudeChoicesNotStored();
                return;
            }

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
            if (!string.Equals(typed, ClaudeService.ConfiguredModel, StringComparison.Ordinal) && !ClaudeService.SetConfiguredModel(typed))
            {
                ShowClaudeChoicesNotStored();
                return;
            }

            RefreshModelLines();
            RelayoutAfterTextChange();
        }

        /// <summary>Whether the Custom box holds something that is not stored: an id that cannot be one.</summary>
        private bool HasAnIdToCorrect()
        {
            return cmbModel.SelectedItem is ModelChoice choice && choice.Kind == ModelChoiceKind.Custom
                && txtModel.Text.Trim().Length > 0 && !ModelCatalog.IsWellFormedModelId(txtModel.Text.Trim());
        }

        /// <summary>
        /// Shows the stored model: its entry in the list, or Custom with the id in the box. Nothing stored means the first entry,
        /// the newest Opus. An id that was refused stays in its box with the reason, for the person to correct.
        /// </summary>
        private void LoadModelFromStore()
        {
            if (HasAnIdToCorrect())
            {
                RefreshModelLines();
                return;
            }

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
