// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.Windows.Forms;
using OutlookAI.Services;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// "OutlookAI Settings": one window with six tabs for everything a person can change. There is one at a time, opened from the
    /// ribbon and by the automation object, always on Outlook's UI thread. This file has what belongs to the whole window, and
    /// SettingsDialog.Layout.cs how its controls are made and sized; each tab has a file of its own, such as
    /// SettingsDialog.Outlook.cs.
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

        private bool _updating;
        private bool _disposedCustom;

        private bool _closingWithoutAsking;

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

            BuildOutlookControls();
            BuildClaudeControls();
            BuildAiAppsControls();
            BuildProjectControls();
            BuildUpdatesControls();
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
