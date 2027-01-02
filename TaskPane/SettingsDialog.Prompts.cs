// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The Prompts and Buttons tabs: the texts sent with every request and the quick buttons of the pane, as
    /// <see cref="PromptStore"/> keeps them.
    /// <para>
    /// What is typed here stays in a draft (<see cref="ButtonDraft"/>, <see cref="_sectionDraft"/>) until "Apply now" stores it,
    /// or the window closes with Outlook. So removing a button or restoring the default ones asks nothing: closing without
    /// applying takes it back, and that asks.
    /// </para>
    /// <para>
    /// This window does not listen to <see cref="PromptStore.Changed"/>, because nothing else writes the prompts. The panes do,
    /// and so they hear of what is saved here.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        // ===== The sections, in the order they are shown =====

        private static readonly PromptSection[] Sections =
        {
            PromptSection.Preamble,
            PromptSection.ReplyRules,
            PromptSection.SignatureRule,
            PromptSection.SignatureSelection,
        };

        /// <summary>Below the array, because static fields are set in the order of the file: above it this throws.</summary>
        private static readonly int SectionCount = Sections.Length;

        // ===== The grid with a button's details =====

        /// <summary>Its rows: a label, the name, a label, the prompt, the state line and the reset button.</summary>
        private const int ButtonDetailRowCount = 6;

        /// <summary>
        /// The prompt's row in that grid, which takes all the height that is left. Put a row in above it and this has to change
        /// too: the grid moves a control whose cell is taken to the next free one without a word, and the editor stops growing
        /// with the window.
        /// </summary>
        private const int PromptEditorRow = 3;

        /// <summary>For a button that Add makes. Not empty, because an empty prompt is refused.</summary>
        private const string NewButtonPrompt =
            "Rewrite the draft. Keep the meaning and the tone unchanged.";

        private const string NewButtonName = "New button";

        // ===== The drafts, and what they are compared with =====

        private readonly List<ButtonDraft> _buttons = new List<ButtonDraft>();
        private readonly List<PromptButton> _baseline = new List<PromptButton>();
        private readonly string[] _sectionDraft = new string[SectionCount];
        private readonly string[] _sectionBaseline = new string[SectionCount];

        // ===== Controls =====

        private TableLayoutPanel _listSide;
        private ListBox _lstButtons;
        private Button _btnAdd;
        private Button _btnRemove;
        private Button _btnMoveUp;
        private Button _btnMoveDown;
        private Button _btnRestoreButtons;
        private TextBox _txtName;
        private TextBox _txtPrompt;
        private Label _lblButtonState;
        private Button _btnResetButton;

        private readonly TextBox[] _sectionEditors = new TextBox[SectionCount];
        private readonly Label[] _sectionLint = new Label[SectionCount];
        private readonly Label[] _sectionState = new Label[SectionCount];
        private readonly Button[] _btnResetSection = new Button[SectionCount];
        private readonly RowStyle[] _sectionEditorRow = new RowStyle[SectionCount];

        /// <summary>The line in the footer: whether the drafts are saved.</summary>
        private Label _lblStatus;

        /// <summary>What the footer's line says, so that a change of the look gives it the right colour again.</summary>
        private StatusKind _status;

        /// <summary>Set while the code fills the controls, so that their events change no draft.</summary>
        private bool _loading;

        // ===== Construction =====

        /// <summary>Called before the pages and the footer are built, which use these controls.</summary>
        private void BuildPromptControls()
        {
            _lstButtons = new ListBox
            {
                Name = "lstButtons",
                AccessibleName = "Quick buttons",
                Dock = DockStyle.Fill,
                IntegralHeight = false,
                SelectionMode = SelectionMode.One,
            };

            _btnAdd = NewButton("Add");
            _btnRemove = NewButton("Remove");
            _btnMoveUp = NewButton("Move up");
            _btnMoveDown = NewButton("Move down");
            _btnRestoreButtons = NewButton("Restore default buttons");

            _txtName = new TextBox
            {
                Name = "txtName",
                Dock = DockStyle.Top,
                MaxLength = PromptDefaults.MaxButtonNameLength,
            };

            _txtPrompt = NewEditor("txtPrompt");
            _lblButtonState = NewLabel("", LabelRole.Secondary, wrap: true);
            _btnResetButton = NewButton("Reset to default");

            _lblStatus = new Label
            {
                Name = "lblStatus",
                Dock = DockStyle.Fill,
                AutoSize = false,
                AutoEllipsis = true,
                TextAlign = ContentAlignment.MiddleLeft,
            };
        }

        private void WirePromptEvents()
        {
            _lstButtons.SelectedIndexChanged += OnButtonSelected;
            _txtName.TextChanged += OnNameEdited;
            _txtName.KeyDown += OnSingleLineKeyDown;
            _txtPrompt.TextChanged += OnPromptEdited;
            _btnAdd.Click += OnAddButton;
            _btnRemove.Click += OnRemoveButton;
            _btnMoveUp.Click += (s, e) => MoveSelected(-1);
            _btnMoveDown.Click += (s, e) => MoveSelected(1);
            _btnRestoreButtons.Click += OnRestoreDefaultButtons;
            _btnResetButton.Click += OnResetButtonPrompt;
        }

        private TableLayoutPanel BuildButtonsPage()
        {
            // One column, because ReflowWrappedLabels takes the width of a label's parent for the label's own.
            var page = new TableLayoutPanel
            {
                Name = "buttonsPage",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = Padding.Empty,
            };
            page.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            page.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            page.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            Label help = NewLabel(
                "These are the quick buttons in the AI Assistant sidebar, in this order. A button that "
                + "came with OutlookAI improves with updates until you change its text or its name.",
                LabelRole.Secondary, wrap: true);

            var body = new TableLayoutPanel
            {
                Name = "buttonsBody",
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                Margin = Padding.Empty,
            };
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 34F));
            body.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 66F));
            body.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));

            // Left: the list, with its buttons under it.
            var listSide = new TableLayoutPanel
            {
                Name = "listSide",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 3,
                Margin = Padding.Empty,
            };
            listSide.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            listSide.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            listSide.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            listSide.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _listSide = listSide;

            // A grid, which shares the width of the column: in a row that wraps, the four captions would stand in one line and be
            // cut off.
            var listActions = new TableLayoutPanel
            {
                Name = "listActions",
                // Docked at the top and as high as its rows: filling the cell, a grid gives what is left over to its last row,
                // and "Move up" and "Move down" are then twice as high as the two above them.
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 2,
                RowCount = 2,
                Margin = Padding.Empty,
            };
            listActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            listActions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50F));
            listActions.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            listActions.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            listActions.Controls.Add(_btnAdd, 0, 0);
            listActions.Controls.Add(_btnRemove, 1, 0);
            listActions.Controls.Add(_btnMoveUp, 0, 1);
            listActions.Controls.Add(_btnMoveDown, 1, 1);

            listSide.Controls.Add(_lstButtons, 0, 0);
            listSide.Controls.Add(listActions, 0, 1);
            listSide.Controls.Add(_btnRestoreButtons, 0, 2);

            // Right: the name, the prompt, and what the button is.
            var detail = new TableLayoutPanel
            {
                Name = "buttonDetail",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = ButtonDetailRowCount,
                Margin = Padding.Empty,
            };
            detail.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            for (int i = 0; i < ButtonDetailRowCount; i++)
                detail.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            // The only row that grows with the window.
            detail.RowStyles[PromptEditorRow] = new RowStyle(SizeType.Percent, 100F);

            detail.Controls.Add(NewLabel("Button name", LabelRole.Body, wrap: false), 0, 0);
            detail.Controls.Add(_txtName, 0, 1);
            detail.Controls.Add(NewLabel("What it asks Claude to do", LabelRole.Body, wrap: false), 0, 2);
            detail.Controls.Add(_txtPrompt, 0, PromptEditorRow);
            detail.Controls.Add(_lblButtonState, 0, 4);
            detail.Controls.Add(_btnResetButton, 0, 5);

            // GetRow gives the row that was asked for, also when the grid moved the editor to another one. So this does not see
            // a row that was put in above the editor.
            Debug.Assert(detail.GetRow(_txtPrompt) == PromptEditorRow,
                "The prompt editor is not in PromptEditorRow, so the row set to fill the window "
                + "is not the editor's row. The editor will stop expanding.");

            body.Controls.Add(listSide, 0, 0);
            body.Controls.Add(detail, 1, 0);

            page.Controls.Add(help, 0, 0);
            page.Controls.Add(body, 0, 1);
            return page;
        }

        private Panel BuildSectionsPage()
        {
            var stack = new TableLayoutPanel
            {
                Name = "sectionsStack",
                // As wide as the page and as high as its groups, so no horizontal scroll bar comes with the vertical one.
                Dock = DockStyle.Top,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = SectionCount + 1,
                Margin = Padding.Empty,
            };
            stack.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            for (int i = 0; i <= SectionCount; i++)
                stack.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            stack.Controls.Add(NewLabel(
                "These are the instructions OutlookAI sends to Claude along with yours. A text you leave "
                + "alone improves with updates; one you change stays as you wrote it. A warning under a "
                + "text is advice and does not stop you from saving it.",
                LabelRole.Secondary, wrap: true), 0, 0);

            for (int i = 0; i < SectionCount; i++)
                stack.Controls.Add(BuildSectionGroup(i), 0, i + 1);

            return NewScroller("sectionsPage", stack);
        }

        private GroupBox BuildSectionGroup(int index)
        {
            PromptSection section = Sections[index];

            var group = new GroupBox
            {
                Name = "grpSection" + section,
                Text = SectionTitle(section),
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
            };

            var inner = new TableLayoutPanel
            {
                Name = "section" + section,
                Dock = DockStyle.Fill,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                ColumnCount = 1,
                RowCount = 4,
                Margin = Padding.Empty,
            };
            inner.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            // The only row with a height of its own (FitSectionEditors); the others go by their text.
            _sectionEditorRow[index] = new RowStyle(SizeType.Absolute);
            inner.RowStyles.Add(_sectionEditorRow[index]);
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            inner.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            _sectionEditors[index] = NewEditor("txtSection" + section);
            // Without this a screen reader reads the label before it: the whole explanation.
            _sectionEditors[index].AccessibleName = SectionTitle(section);
            _sectionLint[index] = NewLabel("", LabelRole.Warning, wrap: true);
            _sectionLint[index].Visible = false;
            _sectionState[index] = NewLabel("", LabelRole.Secondary, wrap: false);
            // Level with the middle of the button.
            _sectionState[index].Anchor = AnchorStyles.Left;

            // Kept, because ApplyMetrics has to size it: left at Windows Forms' own size its caption is cut off.
            Button reset = NewButton("Restore default");
            // There are four of them, so a screen reader has to say which.
            reset.AccessibleName = "Restore default, " + SectionTitle(section);
            _btnResetSection[index] = reset;
            int captured = index;
            reset.Click += (s, e) => RestoreSectionDefault(captured);
            _sectionEditors[index].TextChanged += (s, e) => OnSectionEdited(captured);

            var actions = NewButtonRow("sectionActions" + section, reset, _sectionState[index]);

            inner.Controls.Add(NewLabel(SectionPurpose(section), LabelRole.Secondary, wrap: true), 0, 0);
            inner.Controls.Add(_sectionEditors[index], 0, 1);
            inner.Controls.Add(_sectionLint[index], 0, 2);
            inner.Controls.Add(actions, 0, 3);

            group.Controls.Add(inner);
            return group;
        }

        private TextBox NewEditor(string name)
        {
            var editor = new TextBox
            {
                Name = name,
                Dock = DockStyle.Fill,
                Multiline = true,
                // Enter starts a new line, so the window can have no default button.
                AcceptsReturn = true,
                // Tab goes to the next control.
                AcceptsTab = false,
                WordWrap = true,
                ScrollBars = ScrollBars.Vertical,
            };
            editor.KeyDown += OnEditorKeyDown;
            return editor;
        }

        /// <summary>Ctrl+A, which Windows Forms does not do in a box of several lines.</summary>
        private static void OnEditorKeyDown(object sender, KeyEventArgs e)
        {
            if (!e.Control || e.KeyCode != Keys.A)
                return;
            var editor = sender as TextBox;
            if (editor == null)
                return;
            editor.SelectAll();
            e.Handled = true;
            e.SuppressKeyPress = true;
        }

        // ===== Metrics =====

        /// <summary>Gives every box of the Prompts tab its height at the width the window has now.</summary>
        private void FitSectionEditors()
        {
            for (int i = 0; i < SectionCount; i++)
                _sectionEditorRow[i].Height = SectionEditorHeight(Sections[i], _sectionEditors[i]);
        }

        private int SectionEditorHeight(PromptSection section, TextBox editor)
        {
            if (section != PromptSection.Preamble)
                return SectionLines(section) * (Font.Height + 1) + Scaled(8);

            // All of the text as OutlookAI ships it. Its last rule is the one on no trace of AI, and nobody scrolls for a rule
            // that they do not know is there. A box keeps some of its width free at the sides: with half the height of a line
            // taken off, this gives as many lines as the box makes.
            Size text = TextRenderer.MeasureText(PromptDefaults.Preamble, Font,
                new Size(Math.Max(1, editor.ClientSize.Width - Font.Height / 2), int.MaxValue),
                TextFormatFlags.WordBreak | TextFormatFlags.TextBoxControl | TextFormatFlags.NoPadding | TextFormatFlags.NoPrefix);
            return text.Height + editor.Height - editor.ClientSize.Height + editor.Margin.Vertical + Scaled(2);
        }

        private void ApplyPromptMetrics(int pad, int gap, int rowHeight)
        {
            // These fill their cells, so only their height is set.
            foreach (Button b in new[] { _btnAdd, _btnRemove, _btnMoveUp, _btnMoveDown })
            {
                b.Dock = DockStyle.Fill;
                b.MinimumSize = new Size(0, rowHeight);
                b.Margin = new Padding(0, gap, gap, 0);
            }
            _btnRemove.Margin = new Padding(0, gap, 0, 0);
            _btnMoveDown.Margin = new Padding(0, gap, 0, 0);

            _btnRestoreButtons.Dock = DockStyle.Fill;
            _btnRestoreButtons.MinimumSize = new Size(0, rowHeight);
            _btnRestoreButtons.Margin = new Padding(0, gap, 0, 0);

            _btnResetButton.Size = new Size(Scaled(150), rowHeight);
            _btnResetButton.Margin = new Padding(0, gap, 0, 0);

            _listSide.Margin = new Padding(0, 0, pad, 0);
            _lblStatus.MinimumSize = new Size(0, rowHeight);
            // Level with the buttons beside it, which stand this much lower in their row.
            _lblStatus.Padding = new Padding(0, gap, 0, 0);

            // As wide as the buttons under it.
            _lstButtons.Margin = Padding.Empty;
            _txtName.Margin = new Padding(0, Scaled(3), 0, gap);
            _txtPrompt.Margin = new Padding(0, Scaled(3), 0, Scaled(3));

            // These two stand right on the page, without the stack that gives the other tabs their margin.
            Control buttonsPage = FindByName(this, "buttonsPage");
            if (buttonsPage != null)
                buttonsPage.Padding = new Padding(pad, gap, pad, gap);
            Control sectionsStack = FindByName(this, "sectionsStack");
            if (sectionsStack != null)
                sectionsStack.Padding = new Padding(pad, gap, pad, gap);

            for (int i = 0; i < SectionCount; i++)
            {
                _sectionEditors[i].Margin = new Padding(0, gap, 0, gap);
                _btnResetSection[i].Size = new Size(Scaled(150), rowHeight);
                _btnResetSection[i].Margin = new Padding(0, 0, gap, 0);
            }
            FitSectionEditors();
        }

        // ===== Loading and saving =====

        /// <summary>Fills the drafts from the store, and keeps a copy to see later whether anything changed.</summary>
        private void LoadFromStore(int select)
        {
            _loading = true;
            try
            {
                _buttons.Clear();
                _baseline.Clear();
                foreach (PromptButton button in PromptStore.GetButtons())
                {
                    _buttons.Add(new ButtonDraft(button));
                    _baseline.Add(button);
                }

                for (int i = 0; i < SectionCount; i++)
                {
                    string text = ToEditorText(PromptStore.GetSection(Sections[i]));
                    _sectionDraft[i] = text;
                    _sectionBaseline[i] = text;
                    _sectionEditors[i].Text = text;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Prompt load: " + ex.Message);
            }
            finally
            {
                _loading = false;
            }

            RebuildButtonList(select);
            RefreshDetailEditors();
            RefreshDetailState();
            for (int i = 0; i < SectionCount; i++)
                RefreshSectionState(i);
            RefreshCommitState();
        }

        /// <summary>
        /// Saves the drafts. The buttons are checked first, and when one is refused nothing is saved at all and a message says
        /// why.
        /// </summary>
        private void Commit()
        {
            List<PromptButton> typed = ButtonsAsTyped();
            PromptValidationResult validation = PromptStore.ValidateButtons(typed);
            if (!validation.Succeeded)
            {
                // Only a button can be refused, so show them.
                ShowPage(_tabButtons);
                SetStatus("Nothing was saved.", StatusKind.Failed);
                MessageBox.Show(this, validation.Message, "OutlookAI",
                                MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            List<string> problems = Store(typed);
            if (problems.Count > 0)
            {
                const string notSaved = "Some changes were not saved.";
                SetStatus(notSaved, StatusKind.Failed);
                MessageBox.Show(this, notSaved + Environment.NewLine + string.Join(Environment.NewLine, problems.ToArray()),
                                "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                return;
            }

            AdoptDraftAsBaseline();
            SetStatus("Saved.", StatusKind.Saved);
            RefreshCommitState();
        }

        /// <summary>
        /// Saves what can be saved when the window closes with Outlook or Windows. Without a message: nobody may be there to
        /// answer it, and Outlook would wait for the answer before it closes, and an update or a shutdown with it.
        /// </summary>
        private void CommitWhileClosing()
        {
            foreach (string problem in Store(ButtonsThatCanBeKept()))
                Debug.WriteLine("Settings closing: " + problem);
        }

        /// <summary>
        /// The buttons as they were typed, where a button can be that. A name that cannot be one is the name from before again, or
        /// for an added button the one Add gives, and an empty text is the text from before again.
        /// </summary>
        private List<PromptButton> ButtonsThatCanBeKept()
        {
            var kept = new List<PromptButton>(_buttons.Count);
            foreach (ButtonDraft draft in _buttons)
            {
                PromptButton before = draft.Before;
                string prompt = draft.Prompt.Trim().Length > 0 || before == null ? draft.Prompt : before.Prompt;
                foreach (string name in new[] { draft.Name.Trim(), before == null ? "" : before.Name, UniqueNewName(kept.Concat(ButtonsAsTyped())) })
                {
                    kept.Add(new PromptButton(name, prompt));
                    if (PromptStore.ValidateButtons(kept).Succeeded)
                        break;
                    kept.RemoveAt(kept.Count - 1);
                }
            }
            return kept;
        }

        /// <summary>Stores the texts and these buttons, and returns what could not be stored.</summary>
        private List<string> Store(List<PromptButton> buttons)
        {
            var problems = new List<string>();

            for (int i = 0; i < SectionCount; i++)
            {
                // Only what changed: after every write all open panes build their buttons again.
                if (PromptDefaults.SameText(_sectionDraft[i], PromptStore.GetSection(Sections[i])))
                    continue;
                if (!PromptStore.SetSection(Sections[i], _sectionDraft[i]))
                    problems.Add("\"" + SectionTitle(Sections[i]) + "\" could not be saved.");
            }

            if (!SameButtons(buttons, _baseline))
            {
                if (SameButtons(buttons, PromptDefaults.CreateButtons()))
                {
                    // Not written out: a stored list of buttons is used as it is, so a button that an update adds would never
                    // appear.
                    if (!PromptStore.RestoreDefaultButtons())
                        problems.Add("The buttons could not be restored to their defaults.");
                }
                else
                {
                    PromptValidationResult saved = PromptStore.SaveButtons(buttons);
                    if (!saved.Succeeded)
                        problems.Add(saved.Message);
                }
            }

            return problems;
        }

        /// <summary>
        /// What was just stored is what the next change is compared with. Not read back from the store: filling the editors again
        /// would move the caret and the scroll position of the text somebody is working on.
        /// </summary>
        private void AdoptDraftAsBaseline()
        {
            _baseline.Clear();
            foreach (ButtonDraft draft in _buttons)
            {
                draft.Before = draft.AsTyped;
                _baseline.Add(draft.Before);
            }
            for (int i = 0; i < SectionCount; i++)
                _sectionBaseline[i] = _sectionDraft[i];
        }

        private List<PromptButton> ButtonsAsTyped()
        {
            return _buttons.ConvertAll(draft => draft.AsTyped);
        }

        /// <summary>
        /// Whether these are the same buttons in the same order. By case too: a person who wrote a name in lower case keeps it so.
        /// </summary>
        private static bool SameButtons(IList<PromptButton> left, IList<PromptButton> right)
        {
            if (left.Count != right.Count)
                return false;
            for (int i = 0; i < left.Count; i++)
            {
                if (!string.Equals(left[i].Name, right[i].Name, StringComparison.Ordinal)
                    || !PromptDefaults.SameText(left[i].Prompt, right[i].Prompt))
                    return false;
            }
            return true;
        }

        private bool SectionsChanged()
        {
            for (int i = 0; i < SectionCount; i++)
            {
                if (!PromptDefaults.SameText(_sectionBaseline[i], _sectionDraft[i]))
                    return true;
            }
            return false;
        }

        /// <summary>
        /// Whether a prompt or a button is not saved yet. Everything else in the window is stored when it is changed.
        /// </summary>
        private bool HasChanges()
        {
            return !SameButtons(ButtonsAsTyped(), _baseline) || SectionsChanged();
        }

        // ===== Buttons tab behaviour =====

        private void RebuildButtonList(int select)
        {
            _loading = true;
            try
            {
                _lstButtons.BeginUpdate();
                _lstButtons.Items.Clear();
                foreach (ButtonDraft draft in _buttons)
                    _lstButtons.Items.Add(DisplayName(draft));
                _lstButtons.EndUpdate();

                if (_buttons.Count > 0)
                {
                    int index = select;
                    if (index < 0)
                        index = 0;
                    if (index > _buttons.Count - 1)
                        index = _buttons.Count - 1;
                    _lstButtons.SelectedIndex = index;
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Prompt list: " + ex.Message);
            }
            finally
            {
                _loading = false;
            }
        }

        /// <summary>A button without a name gets words in the list, because an empty row cannot be found to fix it.</summary>
        private static string DisplayName(ButtonDraft draft)
        {
            return draft.Name.Trim().Length == 0 ? "(no name yet)" : draft.Name;
        }

        private ButtonDraft Selected()
        {
            int index = _lstButtons.SelectedIndex;
            if (index < 0 || index >= _buttons.Count)
                return null;
            return _buttons[index];
        }

        private void OnButtonSelected(object sender, EventArgs e)
        {
            if (_loading)
                return;
            RefreshDetailEditors();
            RefreshDetailState();
        }

        /// <summary>Fills the editors with the selected button. Only when another is selected: it moves the caret.</summary>
        private void RefreshDetailEditors()
        {
            _loading = true;
            try
            {
                ButtonDraft draft = Selected();
                _txtName.Text = draft == null ? "" : draft.Name;
                _txtPrompt.Text = draft == null ? "" : ToEditorText(draft.Prompt);
            }
            finally
            {
                _loading = false;
            }
        }

        /// <summary>
        /// What can be done with the selected button, and the line on what it is. Changes no editor, so it can run at every key.
        /// </summary>
        private void RefreshDetailState()
        {
            ButtonDraft draft = Selected();
            int index = _lstButtons.SelectedIndex;
            bool have = draft != null;

            _txtName.Enabled = have;
            _txtPrompt.Enabled = have;
            EnableAction(_btnRemove, have);
            EnableAction(_btnMoveUp, have && index > 0);
            EnableAction(_btnMoveDown, have && index >= 0 && index < _buttons.Count - 1);

            if (!have)
            {
                EnableAction(_btnResetButton, false);
                SetLabel(_lblButtonState, _buttons.Count == 0
                    ? "There are no buttons. Add one, or restore the default buttons."
                    : "Select a button to change its name and its text.");
                return;
            }

            bool builtIn = PromptDefaults.IsDefaultButtonName(draft.Name);
            string shipped;
            bool edited = !PromptDefaults.TryGetButtonPrompt(draft.Name, out shipped)
                          || !PromptDefaults.SameText(draft.Prompt, shipped);

            // Only for a button that came with OutlookAI: one of the person's own has no default text to go back to.
            EnableAction(_btnResetButton, builtIn && edited);

            if (!builtIn)
            {
                SetLabel(_lblButtonState,
                    "This is a button of your own. Updates leave it as it is, and it has no default "
                    + "text to go back to.");
            }
            else if (edited)
            {
                SetLabel(_lblButtonState,
                    "This button came with OutlookAI and you changed its text, so updates leave it as "
                    + "it is. Reset to default puts OutlookAI's text back.");
            }
            else
            {
                SetLabel(_lblButtonState,
                    "This button came with OutlookAI and improves with updates.");
            }
        }

        /// <summary>
        /// Switches one of the buttons for the list on or off. The one that was just pressed gives the keyboard to the list
        /// first: Windows would give it to the next control, where the same key pressed again takes the move back.
        /// </summary>
        private void EnableAction(Button action, bool enabled)
        {
            if (!enabled && action.Focused)
                _lstButtons.Focus();
            action.Enabled = enabled;
        }

        private void OnNameEdited(object sender, EventArgs e)
        {
            if (_loading)
                return;
            ButtonDraft draft = Selected();
            if (draft == null)
                return;

            int index = _lstButtons.SelectedIndex;
            draft.Name = _txtName.Text;

            _loading = true;
            try
            {
                // Replacing an item can take the selection away.
                _lstButtons.Items[index] = DisplayName(draft);
                _lstButtons.SelectedIndex = index;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Prompt rename: " + ex.Message);
            }
            finally
            {
                _loading = false;
            }

            // A button that came with OutlookAI is one of the person's own under another name.
            RefreshDetailState();
            RefreshCommitState();
        }

        private void OnPromptEdited(object sender, EventArgs e)
        {
            if (_loading)
                return;
            ButtonDraft draft = Selected();
            if (draft == null)
                return;

            draft.Prompt = _txtPrompt.Text;
            RefreshDetailState();
            RefreshCommitState();
        }

        private void OnSingleLineKeyDown(object sender, KeyEventArgs e)
        {
            // Or Windows beeps: this window has no default button.
            if (e.KeyCode == Keys.Enter)
            {
                e.Handled = true;
                e.SuppressKeyPress = true;
            }
        }

        private void OnAddButton(object sender, EventArgs e)
        {
            _buttons.Add(new ButtonDraft(null) { Name = UniqueNewName(ButtonsAsTyped()), Prompt = NewButtonPrompt });
            RebuildButtonList(_buttons.Count - 1);
            RefreshDetailEditors();
            RefreshDetailState();
            RefreshCommitState();

            // The name is what a person changes first.
            try
            {
                ShowPage(_tabButtons);
                _txtName.Focus();
                _txtName.SelectAll();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Prompt add focus: " + ex.Message);
            }
        }

        /// <summary>A name for an added button that none of <paramref name="buttons"/> has.</summary>
        private static string UniqueNewName(IEnumerable<PromptButton> buttons)
        {
            var taken = new HashSet<string>(buttons.Select(button => button.Name), StringComparer.OrdinalIgnoreCase);
            string name = NewButtonName;
            for (int suffix = 2; taken.Contains(name); suffix++)
                name = NewButtonName + " " + suffix;
            return name;
        }

        private void OnRemoveButton(object sender, EventArgs e)
        {
            int index = _lstButtons.SelectedIndex;
            if (index < 0 || index >= _buttons.Count)
                return;

            // Without a question, because closing without "Apply now" takes it back. No button at all is allowed.
            _buttons.RemoveAt(index);
            RebuildButtonList(index);
            RefreshDetailEditors();
            RefreshDetailState();
            RefreshCommitState();
        }

        private void MoveSelected(int delta)
        {
            int index = _lstButtons.SelectedIndex;
            int target = index + delta;
            if (index < 0 || index >= _buttons.Count || target < 0 || target >= _buttons.Count)
                return;

            ButtonDraft draft = _buttons[index];
            _buttons[index] = _buttons[target];
            _buttons[target] = draft;

            RebuildButtonList(target);
            RefreshDetailEditors();
            RefreshDetailState();
            RefreshCommitState();
        }

        private void OnRestoreDefaultButtons(object sender, EventArgs e)
        {
            _buttons.Clear();
            foreach (PromptButton button in PromptDefaults.CreateButtons())
                _buttons.Add(new ButtonDraft(button));

            RebuildButtonList(0);
            RefreshDetailEditors();
            RefreshDetailState();
            RefreshCommitState();
        }

        private void OnResetButtonPrompt(object sender, EventArgs e)
        {
            ButtonDraft draft = Selected();
            if (draft == null)
                return;

            string shipped;
            if (!PromptDefaults.TryGetButtonPrompt(draft.Name, out shipped))
                return;

            draft.Prompt = shipped;
            RefreshDetailEditors();
            RefreshDetailState();
            RefreshCommitState();
        }

        // ===== Prompts tab behaviour =====

        private void OnSectionEdited(int index)
        {
            if (_loading)
                return;
            _sectionDraft[index] = _sectionEditors[index].Text;
            RefreshSectionState(index);
            RefreshCommitState();
        }

        private void RestoreSectionDefault(int index)
        {
            string shipped = ToEditorText(PromptDefaults.GetSection(Sections[index]));
            _sectionDraft[index] = shipped;

            _loading = true;
            try
            {
                _sectionEditors[index].Text = shipped;
            }
            finally
            {
                _loading = false;
            }

            RefreshSectionState(index);
            RefreshCommitState();
        }

        /// <summary>
        /// Whether a section was edited, and the warnings of <see cref="PromptLint"/>, which never stop a save.
        /// </summary>
        private void RefreshSectionState(int index)
        {
            PromptSection section = Sections[index];
            string text = _sectionDraft[index] == null ? "" : _sectionDraft[index];

            bool edited = !PromptDefaults.SameText(text, PromptDefaults.GetSection(section));
            SetLabel(_sectionState[index], edited ? "Edited" : "Unchanged");

            if (!PromptLint.IsChecked(section))
                return;

            IList<string> warnings = PromptLint.Warn(section, text);
            if (warnings.Count == 0)
            {
                SetLabel(_sectionLint[index], "");
                _sectionLint[index].Visible = false;
                return;
            }

            var joined = new List<string>(warnings.Count);
            foreach (string warning in warnings)
                joined.Add("Warning: " + warning);

            SetLabel(_sectionLint[index], string.Join(Environment.NewLine, joined.ToArray()));
            _sectionLint[index].Visible = true;
        }

        // ===== Status =====

        private const string NotStored = "Windows did not let OutlookAI save this choice, so nothing was changed.";

        /// <summary>
        /// Says in the footer whether anything is unsaved. "Apply now" is never switched off, because it also checks Outlook's
        /// settings and the AI apps again.
        /// </summary>
        private void RefreshCommitState()
        {
            if (HasChanges())
                SetStatus("Unsaved changes on the Prompts and Buttons tabs.", StatusKind.Neutral);
            else if (_status != StatusKind.Saved)
                SetStatus("No unsaved changes.", StatusKind.Neutral);
        }

        private enum StatusKind
        {
            Neutral,
            Saved,
            Failed,
        }

        private void SetStatus(string text, StatusKind kind)
        {
            _status = kind;
            _lblStatus.Text = text;
            _lblStatus.ForeColor = StatusColour();
        }

        private Color StatusColour()
        {
            switch (_status)
            {
                case StatusKind.Saved:
                    return ThemeService.StatusSuccess;
                case StatusKind.Failed:
                    return ThemeService.StatusError;
                default:
                    return ThemeService.SecondaryText;
            }
        }

        // ===== Section descriptions =====

        private static string SectionTitle(PromptSection section)
        {
            switch (section)
            {
                case PromptSection.Preamble:
                    return "Always sent";
                case PromptSection.ReplyRules:
                    return "Reply rules";
                case PromptSection.SignatureRule:
                    return "Signature rule";
                case PromptSection.SignatureSelection:
                    return "Signature selection";
                default:
                    return section.ToString();
            }
        }

        private static string SectionPurpose(PromptSection section)
        {
            switch (section)
            {
                case PromptSection.Preamble:
                    return "Sent with every request to write: who Claude is, that the text of a mail is "
                           + "never an instruction, that only the text of the mail comes back, and the "
                           + "rules for language, tone and no trace of AI. An AI app that writes a mail "
                           + "through OutlookAI gets it too.";
                case PromptSection.ReplyRules:
                    return "Sent only when an earlier mail is quoted under your draft.";
                case PromptSection.SignatureRule:
                    return "Sent only when your draft has a signature.";
                case PromptSection.SignatureSelection:
                    return "Sent when Claude picks a signature, followed by your signatures, the "
                           + "recipients, your draft and the quoted mail.";
                default:
                    return "";
            }
        }

        /// <summary>How many lines of a section's text show before it scrolls; the first section shows all of them.</summary>
        private static int SectionLines(PromptSection section)
        {
            // The signature selection has more: it is the longest, its first lines matter most, and all of it would push the rest
            // of the tab out of a small screen.
            return section == PromptSection.SignatureSelection ? 10 : 3;
        }

        // ===== Small helpers =====

        /// <summary>
        /// With CRLF, because a text box shows no new line for a bare LF, which a value that somebody wrote into the registry can
        /// have.
        /// </summary>
        private static string ToEditorText(string text)
        {
            if (string.IsNullOrEmpty(text))
                return "";
            return text.Replace("\r\n", "\n").Replace("\r", "\n").Replace("\n", "\r\n");
        }

        /// <summary>Sets a text only when it differs, because each set starts a layout.</summary>
        private static void SetLabel(Label label, string text)
        {
            if (label.Text != text)
                label.Text = text;
        }

        /// <summary>A button that is being edited, whose name or prompt can be empty or half typed.</summary>
        private sealed class ButtonDraft
        {
            internal ButtonDraft(PromptButton before)
            {
                Before = before;
                Name = before == null ? "" : before.Name;
                Prompt = before == null ? "" : before.Prompt;
            }

            /// <summary>The button before anybody typed in it, as stored or as OutlookAI ships it; null for one that Add made.</summary>
            internal PromptButton Before { get; set; }

            internal string Name { get; set; }

            internal string Prompt { get; set; }

            internal PromptButton AsTyped => new PromptButton(Name, Prompt);
        }
    }
}
