// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Text;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// "OutlookAI Settings": one window with six tabs for everything a person can change. There is one at a time, opened from the
    /// ribbon and by the automation object, always on Outlook's UI thread. The prompts and buttons are in
    /// SettingsDialog.Prompts.cs, the AI apps in SettingsDialog.AiApps.cs, the mailboxes left out of searches in
    /// SettingsDialog.LeftOut.cs, and the accounts that exist already in SettingsDialog.ExistingAccounts.cs.
    /// <para>
    /// A tick box and a list store what is chosen at once. Text is no decision while it is being typed: the prompts and buttons
    /// are stored by "Apply now", and a model's id when its box is left, with Enter, by "Apply now" and on closing. So there is
    /// no Cancel, which could not take the tick boxes back. Closing with unsaved prompts or buttons asks first
    /// (<see cref="ConfirmDiscard"/>); when Outlook or Windows closes the window, they are saved.
    /// </para>
    /// <para>
    /// Every size is a design value for 96 DPI put through <see cref="Scaled"/>, and the height of a wrapped text is measured
    /// (<see cref="ReflowWrappedLabels"/>). The colours follow the tree of controls (<see cref="ThemeService.Paint"/>), and what
    /// a label is for is registered by <see cref="NewLabel"/>.
    /// </para>
    /// </summary>
    public partial class SettingsDialog : Form
    {
        private static SettingsDialog _open;

        // ===== Shell =====

        private readonly TableLayoutPanel _root;
        private readonly ThemedTabControl _pageTabs;
        private readonly TabPage _tabOutlook;
        private readonly TabPage _tabClaude;
        private readonly TabPage _tabPrompts;
        private readonly TabPage _tabButtons;
        private readonly TabPage _tabUpdates;

        /// <summary>The panel in each tab page, which is what shows behind the controls.</summary>
        private readonly List<Control> _pageSurfaces = new List<Control>();

        private readonly Button btnApply;
        private readonly Button btnClose;

        // ===== Outlook tab =====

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

        // ===== Claude Code tab =====

        private readonly GroupBox grpModel;
        private readonly Label lblModelHelp;
        private readonly ComboBox cmbModel;
        private readonly Label lblModelIdCaption;
        private readonly TextBox txtModel;
        private readonly Label lblModelNote;
        private readonly Label lblModelState;

        // On the AI apps tab, below the switches of every app (SettingsDialog.AiApps.cs).
        private readonly GroupBox grpClaude;

        private readonly GroupBox grpDraftFiles;
        private readonly CheckBox chkDraftFiles;
        private readonly Label lblDraftFilesHelp;

        private readonly GroupBox grpSignature;
        private readonly CheckBox chkAutoSignature;
        private readonly Label lblAutoSignatureHelp;
        private readonly Button btnAddProject;
        private readonly Button btnCopyCommand;

        // ===== Updates tab =====

        private readonly GroupBox grpVersion;
        private readonly Label lblVersion;
        private readonly Label lblUpdateError;
        private readonly Label lblOpenChats;
        private readonly Button btnCheckUpdates;

        /// <summary>
        /// Only for the time in "checked 4m ago": everything else comes on <see cref="UpdateService.StateChanged"/>.
        /// </summary>
        private readonly Timer _versionTimer;

        private bool _updating;
        private bool _disposedCustom;
        private bool _reflowing;
        private bool _closingWithoutAsking;

        /// <summary>Set from a click on "Check for updates" until that check is done, also one that ends at once.</summary>
        private bool _checkInFlight;

        /// <summary>
        /// Whether the line with the update's error is shown. Kept here, because <see cref="Control.Visible"/> also says false
        /// while another tab is in front.
        /// </summary>
        private bool _showUpdateError;

        /// <summary>
        /// The installed mail server's full path, or "" where there is none; refreshed by <see cref="RefreshFromState"/>.
        /// </summary>
        private string _resolvedServerPath = "";

        // ===== Single instance, modeless =====

        internal static bool IsOpen
        {
            get { return _open != null && !_open.IsDisposed; }
        }

        /// <summary>
        /// Opens the window, or brings the open one to the front. Null when it is there, and else a sentence that says why not.
        /// </summary>
        internal static string ShowSettings()
        {
            // Only on the UI thread: the ribbon calls it there, and the automation object goes there first.
            SettingsDialog dlg = null;
            try
            {
                if (IsOpen)
                {
                    if (_open.WindowState == FormWindowState.Minimized)
                        _open.WindowState = FormWindowState.Normal;
                    _open.Activate();
                    return null;
                }
                dlg = new SettingsDialog();
                var opened = dlg;
                dlg.FormClosed += (s, e) => { if (ReferenceEquals(_open, opened)) _open = null; };
                dlg.Show();
                dlg.Activate();
                _open = dlg;
                return null;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ShowSettings: " + ex);
                // A window that only half opened must not count as open.
                if (ReferenceEquals(_open, dlg))
                    _open = null;
                try { if (dlg != null) dlg.Dispose(); } catch { }
                return "OutlookAI Settings could not be opened: " + ex.Message;
            }
        }

        /// <summary>
        /// Closes the window if it is open, and saves unsaved prompts and buttons without asking: Outlook closes, or a program
        /// asks, and nobody is there to answer a question.
        /// </summary>
        internal static void CloseIfOpen()
        {
            try
            {
                if (IsOpen)
                    _open.CloseWithoutAsking();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("CloseIfOpen: " + ex.Message);
            }
        }

        public SettingsDialog()
        {
            SuspendLayout();

            Name = "OutlookAISettingsForm";
            Text = "OutlookAI Settings";
            using (Stream icon = typeof(SettingsDialog).Assembly.GetManifestResourceStream("OutlookAI.ico"))
                Icon = new Icon(icon);
            Font = new Font("Segoe UI", 9F);
            // Every size here goes through Scaled(). With Windows Forms scaling too, it would be done twice.
            AutoScaleMode = AutoScaleMode.None;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimizeBox = true;
            MaximizeBox = true;
            // People leave it open beside a mail, and a window without an owner is hard to find back once Outlook is in front.
            ShowInTaskbar = true;
            StartPosition = FormStartPosition.CenterScreen;

            // With a default button, Enter in a box of several lines would press it.
            AcceptButton = null;

            // --- Outlook tab ---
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

            // --- Claude Code tab: the model ---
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

            // --- Claude Code tab: the pictures and attachments of a draft ---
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

            // --- Claude Code tab: the signature ---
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

            // --- AI apps tab (SettingsDialog.AiApps.cs): a switch for every app and the one approval box ---
            BuildAiAppsControls();

            // --- AI apps tab: the mail server in one Claude Code project ---
            btnAddProject = NewButton("Add to a specific project…", "btnAddProject");
            btnCopyCommand = NewButton("Copy CLI command", "btnCopyCommand");
            grpClaude = NewGroup("grpClaude", "Mail server in one Claude Code project",
                                 lblProjectHelp,
                                 NewButtonRow("claudeButtons", btnAddProject, btnCopyCommand));

            // --- Updates tab ---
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

            // --- Prompts and Buttons tabs (SettingsDialog.Prompts.cs) ---
            BuildPromptControls();

            // --- Tabs ---
            _tabOutlook = NewPage("Outlook", "tabOutlook",
                NewScroller("outlookPage", NewStack("outlookStack",
                    lblHeader, chkMaster, grpSearch, grpCaching, grpOst, lblRestart)));
            // The Claude Code tab is for OutlookAI's own use of it, in the pane. Where the mail server is registered, and whether
            // the apps ask before its tools, is one question for all AI apps, so that has a tab of its own.
            _tabClaude = NewPage("Claude Code", "tabClaude",
                NewScroller("claudePage", NewStack("claudeStack", grpModel, grpDraftFiles, grpSignature)));
            _tabApps = NewPage("AI apps", "tabApps",
                NewScroller("appsPage", NewStack("appsStack", grpApps, grpApproval, grpClaude)));
            _tabPrompts = NewPage("Prompts", "tabPrompts", BuildSectionsPage());
            _tabButtons = NewPage("Buttons", "tabButtons", BuildButtonsPage());
            _tabUpdates = NewPage("Updates", "tabUpdates",
                NewScroller("updatesPage", NewStack("updatesStack", grpVersion)));

            _pageTabs = new ThemedTabControl
            {
                Name = "pageTabs",
                Dock = DockStyle.Fill,
                Margin = Padding.Empty,
            };
            _pageTabs.TabPages.Add(_tabOutlook);
            _pageTabs.TabPages.Add(_tabClaude);
            _pageTabs.TabPages.Add(_tabApps);
            _pageTabs.TabPages.Add(_tabPrompts);
            _pageTabs.TabPages.Add(_tabButtons);
            _pageTabs.TabPages.Add(_tabUpdates);

            // --- Footer ---
            btnApply = NewButton("Apply now", "btnApply");
            btnClose = NewButton("Close", "btnClose");

            _root = new TableLayoutPanel
            {
                Name = "root",
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2,
                Margin = Padding.Empty,
            };
            _root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            _root.RowStyles.Add(new RowStyle(SizeType.Percent, 100F));
            _root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            // The footer is outside the tabs, because Apply now and Close are for the whole window.
            _root.Controls.Add(_pageTabs, 0, 0);
            _root.Controls.Add(BuildFooter(), 0, 1);

            Controls.Add(_root);

            // Escape closes, through the same unsaved-changes question as the window's X.
            CancelButton = btnClose;

            chkMaster.CheckedChanged += OnToggleChanged;
            chkSearch.CheckedChanged += OnToggleChanged;
            chkCaching.CheckedChanged += OnToggleChanged;
            chkOst.CheckedChanged += OnToggleChanged;
            foreach (ComboBox combo in cmbCachedModeChoice)
                combo.SelectedIndexChanged += OnCachedModeChoiceChanged;
            // Not OnToggleChanged: these have nothing to do with the tuning reconcile.
            chkAutoSignature.CheckedChanged += OnAutoSignatureChanged;
            chkDraftFiles.CheckedChanged += OnDraftFilesChanged;
            cmbModel.SelectedIndexChanged += OnModelChoiceChanged;
            // An id is stored when the box is left, with Enter, by Apply now and on closing, never while it is typed.
            txtModel.Leave += (s, e) => CommitCustomModel();
            txtModel.KeyDown += OnModelIdKeyDown;
            txtModel.TextChanged += OnModelIdEdited;
            btnAddProject.Click += OnAddProject;
            btnCopyCommand.Click += OnCopyCommand;
            btnCheckUpdates.Click += OnCheckForUpdates;
            btnApply.Click += OnApplyNow;
            btnClose.Click += (s, e) => Close();
            _pageTabs.SelectedIndexChanged += OnPageChanged;
            WirePromptEvents();
            PageWheel.PassOnFrom(this);

            ResumeLayout(false);

            ApplyMetrics();
            LoadFromStore(0);

            ApplyTheme();
            ThemeService.ThemeChanged += OnThemeChanged;

            UpdateService.StateChanged += OnUpdateStateChanged;

            _versionTimer = new Timer { Interval = UpdateService.VersionLineTickMs };
            _versionTimer.Tick += (s, e) => RefreshVersionLineAndRelayout();
            _versionTimer.Start();

            RefreshFromState();
        }

        // ===== Construction helpers =====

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

        private Control BuildFooter()
        {
            var footer = new TableLayoutPanel
            {
                Name = "footer",
                Dock = DockStyle.Fill,
                ColumnCount = 2,
                RowCount = 1,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = Padding.Empty,
            };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));

            // From right to left: the first one added is the furthest to the right.
            var commit = new FlowLayoutPanel
            {
                Name = "commitButtons",
                FlowDirection = FlowDirection.RightToLeft,
                WrapContents = false,
                AutoSize = true,
                AutoSizeMode = AutoSizeMode.GrowAndShrink,
                Margin = Padding.Empty,
            };
            btnApply.TabIndex = 0;
            btnClose.TabIndex = 1;
            commit.Controls.Add(btnClose);
            commit.Controls.Add(btnApply);

            footer.Controls.Add(_lblStatus, 0, 0);
            footer.Controls.Add(commit, 1, 0);
            return footer;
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
        // label does that itself, with AutoSize and a MaximumSize; this keeps that width equal to the room there is.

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

        private void OnPageChanged(object sender, EventArgs e)
        {
            // A tab page gets its real size only once it is in front.
            ReflowWrappedLabels();
        }

        /// <summary>
        /// Brings a tab to the front where the window itself has to: for a name it refuses, and a button just added.
        /// </summary>
        private void ShowPage(TabPage page)
        {
            try
            {
                _pageTabs.SelectedTab = page;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings page: " + ex.Message);
            }
        }

        // ===== Commit =====

        /// <summary>
        /// Stores everything that was typed, and has the rest done again. The prompts and buttons go last: a name that is refused
        /// brings a message and the Buttons tab, which has to stay in front.
        /// </summary>
        private void OnApplyNow(object sender, EventArgs e)
        {
            // Before the refresh below, which reads the stored model back.
            CommitCustomModel();

            // Again, so that what a person put right meanwhile, such as a runtime that was missing, counts without a restart of
            // Outlook. The second runs RegisterAI, off the UI thread, and shows its lines when it is back.
            OutlookTuningService.ReconcileFromUi();
            ReconcileClientsNow();
            RefreshFromState();

            if (HasChanges())
                Commit();
        }

        private void CloseWithoutAsking()
        {
            _closingWithoutAsking = true;
            try
            {
                Close();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings close: " + ex.Message);
                _closingWithoutAsking = false;
            }
        }

        /// <summary>
        /// Whether unsaved prompts and buttons may be thrown away. The tick boxes are not in the question: they are stored.
        /// </summary>
        private bool ConfirmDiscard()
        {
            if (!HasChanges())
                return true;

            DialogResult answer;
            try
            {
                answer = MessageBox.Show(
                    this,
                    "Your changes to the prompts and buttons have not been saved. Close anyway?",
                    "OutlookAI",
                    MessageBoxButtons.YesNo,
                    MessageBoxIcon.Question,
                    // Keeping the window open is the answer that loses nothing.
                    MessageBoxDefaultButton.Button2);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings discard prompt: " + ex.Message);
                return true;
            }

            return answer == DialogResult.Yes;
        }

        protected override void OnFormClosing(FormClosingEventArgs e)
        {
            if (_closingWithoutAsking || e.CloseReason == CloseReason.WindowsShutDown)
            {
                if (HasChanges())
                    Commit(closing: true);
            }
            else if (!ConfirmDiscard())
            {
                e.Cancel = true;
                return;
            }

            // Not part of that question: the box of the model's id can still have the keyboard, and then nothing has stored it
            // yet.
            CommitCustomModel();

            base.OnFormClosing(e);
        }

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

        // Puts the mail server in the .mcp.json of a folder the person chooses.
        private void OnAddProject(object sender, EventArgs e)
        {
            try
            {
                string folder;
                using (var picker = new FolderBrowserDialog())
                {
                    picker.Description = "Choose the project folder that should get the OutlookAI mail server.";
                    picker.ShowNewFolderButton = false;
                    if (picker.ShowDialog(this) != DialogResult.OK)
                        return;
                    folder = picker.SelectedPath;
                }

                string configPath, error;
                bool ok;
                try
                {
                    Cursor = Cursors.WaitCursor;
                    ok = McpRegistrationService.TryRegisterInProject(folder, out configPath, out error);
                }
                finally
                {
                    Cursor = Cursors.Default;
                }

                if (!ok)
                {
                    MessageBox.Show(this, error, "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                var sb = new StringBuilder();
                sb.AppendLine("Written to:");
                sb.AppendLine(configPath);
                sb.AppendLine();
                sb.AppendLine("The first time you open Claude Code in that folder it will ask you to approve "
                              + "this server. That prompt is Claude Code's own security check and only you can "
                              + "answer it - the add-in deliberately does not.");
                sb.AppendLine();
                sb.Append(".mcp.json is normally committed to source control. ");
                if (McpConfigEditor.ContainsEnvironmentReference(McpConfigEditor.PreferredCommand(_resolvedServerPath, McpConfigEditor.ProcessEnvironmentLookup())))
                {
                    sb.Append("Because the entry points at ${LOCALAPPDATA} rather than a fixed path, it is "
                              + "portable: teammates who have OutlookAI installed get a working mail server, "
                              + "and teammates who do not simply see a failed-connection warning for this one "
                              + "server - nothing else breaks.");
                }
                else
                {
                    sb.Append("This entry names a fixed path on this machine (the mail server is not in the "
                              + "default install location here), so it will not resolve on a teammate's "
                              + "machine - they would see a failed-connection warning for this one server.");
                }

                MessageBox.Show(this, sb.ToString(), "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Add to project: " + ex.Message);
                MessageBox.Show(this, ex.Message, "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        // The same registration as a command, for people who would rather use the CLI.
        private void OnCopyCommand(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(_resolvedServerPath))
                    return;

                // Not the ${LOCALAPPDATA} form the button writes: PowerShell expands ${NAME} itself, quoted or not,
                // so the path would reach the CLI blanked out. Claude Code expands it when it reads the file.
                string command = "claude mcp add --scope project outlookai -- \"" + _resolvedServerPath + "\"";
                Clipboard.SetText(command);
                MessageBox.Show(
                    this,
                    "Copied to the clipboard. Run it from the project folder:" + Environment.NewLine
                        + Environment.NewLine + command + Environment.NewLine + Environment.NewLine
                        + "Use --scope user instead of --scope project to cover every project, which is what "
                        + "Claude Code's switch on this tab does." + Environment.NewLine + Environment.NewLine
                        + "This names the real path so it works in any shell. The \"Add to a specific project…\" "
                        + "button writes the portable ${LOCALAPPDATA} form instead, which is the one to keep if "
                        + "the file goes into source control.",
                    "OutlookAI",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Copy command: " + ex.Message);
                SetStatus("Not copied: another program is using the clipboard. Try again.", StatusKind.Failed);
            }
        }

        // ===== Version and updates =====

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

        // ===== State =====

        private void RefreshFromState()
        {
            // On their own, so that a tuning snapshot that fails leaves none of these unpainted.
            _updating = true;
            try
            {
                _resolvedServerPath = McpRegistrationService.ResolveInstalledServerPath() ?? "";
                LoadClientSettings();
                chkAutoSignature.Checked = ClaudeService.AutoChooseSignature;
                chkDraftFiles.Checked = ClaudeService.GiveDraftFiles;
                btnAddProject.Enabled = btnCopyCommand.Enabled = _resolvedServerPath.Length > 0;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("MCP settings refresh: " + ex.Message);
            }
            finally
            {
                _updating = false;
            }

            // It sets _updating itself.
            LoadModelFromStore();

            // From RegisterAI's last reading while that is fresh, else from a new one, taken off the UI thread.
            RefreshApps();
            ShowLeftOut();
            // What it returns does not matter: the window is laid out at the end.
            RefreshVersionLine();

            TuningSnapshot snap;
            try
            {
                snap = OutlookTuningService.GetSnapshot();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings refresh: " + ex.Message);
                // The tabs above were still repainted, so lay out around them.
                RelayoutAfterTextChange();
                return;
            }

            _updating = true;
            try
            {
                chkMaster.Checked = snap.MasterEnabled;
                chkSearch.Checked = snap.SearchEnabled;
                chkCaching.Checked = snap.CachingEnabled;
                chkOst.Checked = snap.OstEnabled;

                chkSearch.Enabled = snap.MasterEnabled;
                chkCaching.Enabled = snap.MasterEnabled;
                chkOst.Enabled = snap.MasterEnabled;

                lblSearchValues.Text = TuningReconciler.DescribeGroup(snap, OutlookTuningService.GroupSearch);
                lblOstValues.Text = TuningReconciler.DescribeGroup(snap, OutlookTuningService.GroupOst);
                // The caching group's values have a row each, with who sets them (RefreshCachedModeGrid).
                RefreshCachedModeGrid(snap);

                lblRestart.Visible = snap.RestartNeeded;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings Outlook tab: " + ex.Message);
            }
            finally
            {
                _updating = false;
            }

            // Last, because any text above may have another length now.
            RelayoutAfterTextChange();
        }

        // ===== Theming =====

        private void OnThemeChanged(object sender, EventArgs e)
        {
            // It can come on another thread.
            UiThread.Post(this, _disposedCustom, ApplyTheme);
        }

        protected override void OnHandleCreated(EventArgs e)
        {
            base.OnHandleCreated(e);
            ThemeTitleBar();
        }

        /// <summary>
        /// The title bar is Windows' to draw, and it draws a light one until the window asks for a dark one. A
        /// Windows that does not know the question, before Windows 10 20H1, keeps the light one.
        /// </summary>
        private void ThemeTitleBar()
        {
            if (!IsHandleCreated)
                return;
            int dark = ThemeService.IsDarkMode ? 1 : 0;
            NativeWindows.DwmSetWindowAttribute(
                Handle, NativeWindows.DWMWA_USE_IMMERSIVE_DARK_MODE, ref dark, sizeof(int));
        }

        private void ApplyTheme()
        {
            if (_disposedCustom || IsDisposed)
                return;

            ThemeTitleBar();
            SuspendLayout();
            try
            {
                BackColor = ThemeService.Background;
                ForeColor = ThemeService.Text;

                ThemeService.Paint(this);

                // By what the label is for, as NewLabel registered it.
                foreach (Label label in _bodyLabels)
                    label.ForeColor = ThemeService.Text;
                foreach (Label label in _secondaryLabels)
                    label.ForeColor = ThemeService.SecondaryText;
                foreach (Label label in _warningLabels)
                    label.ForeColor = ThemeService.StatusError;

                // The colour of these says something, which has to stay.
                PaintAppLines();
                _lblStatus.ForeColor = StatusColour();

                // The tab strip paints itself and has to do so again: a TabControl ignores its BackColor.
                _pageTabs.ForeColor = ThemeService.Text;
                foreach (Control surface in _pageSurfaces)
                    surface.BackColor = ThemeService.Background;
                _pageTabs.Invalidate();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings theme: " + ex.Message);
            }
            finally
            {
                ResumeLayout(true);
            }

            // Another look can bring another font.
            ReflowWrappedLabels();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing && !_disposedCustom)
            {
                _disposedCustom = true;
                // Static events: one left hooked keeps this window until Outlook closes.
                ThemeService.ThemeChanged -= OnThemeChanged;
                UpdateService.StateChanged -= OnUpdateStateChanged;
                try
                {
                    _cachedModeTips.Dispose();
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Settings dispose (Cached Mode): " + ex.Message);
                }
                try
                {
                    if (_versionTimer != null)
                    {
                        _versionTimer.Stop();
                        _versionTimer.Dispose();
                    }
                }
                catch (Exception ex)
                {
                    Debug.WriteLine("Settings dispose: " + ex.Message);
                }
            }
            base.Dispose(disposing);
        }
    }
}
