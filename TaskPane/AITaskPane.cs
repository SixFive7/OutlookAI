// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Windows.Forms;
using System.Windows.Forms.Automation;
using OutlookAI.Services;
using Outlook = Microsoft.Office.Interop.Outlook;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The AI Assistant beside a mail that is being written: it writes and edits the text through Claude Code, and picks the
    /// signature. The request is in AITaskPane.Request.cs, the signature in AITaskPane.Signature.cs, and where everything stands
    /// in AITaskPane.Layout.cs.
    /// </summary>
    public partial class AITaskPane : UserControl
    {
        /// <summary>Clicks on the version line, within <see cref="DebugClickWindowSeconds"/>, that turn debug mode on.</summary>
        private const int DebugClicksRequired = 7;

        /// <summary>How long that run of clicks may take.</summary>
        private const int DebugClickWindowSeconds = 3;

        /// <summary>How much of a bookmark's text the debug log records.</summary>
        private const int DebugBookmarkExcerptChars = 200;

        /// <summary>How much of a draft, or of a model result, the debug log records.</summary>
        private const int DebugTextExcerptChars = 300;

        /// <summary>
        /// The window the pane stands in: a mail's own, or the main window whose reading pane holds the reply. The mail is
        /// always read from it, never from the active window, which can be another one with a mail of its own. A reference
        /// of the pane's own, which it lets go of when it goes: Outlook keeps a closed window behind, hidden, while
        /// anybody holds one.
        /// </summary>
        private Outlook.Inspector _owningInspector;
        private Outlook.Explorer _owningExplorer;
        private readonly System.Windows.Forms.Timer _versionTimer;

        /// <summary>"Draft new email" on a draft that holds something asks first; the timer takes the question back.</summary>
        private readonly DraftReplacement _draftReplacement =
            new DraftReplacement(TimeSpan.FromMilliseconds(SystemInformation.DoubleClickTime));
        private readonly Stopwatch _draftClock = Stopwatch.StartNew();

        /// <summary>
        /// When the press came that is being handled, by <see cref="_draftClock"/>. The second click of a double click waits
        /// until the first is handled, and reading a long draft can take longer than a double click.
        /// </summary>
        private TimeSpan PressedAt =>
            _draftClock.Elapsed - TimeSpan.FromMilliseconds(unchecked(Environment.TickCount - NativeWindows.GetMessageTime()));

        private readonly System.Windows.Forms.Timer _draftQuestionTimer;
        private readonly string _draftButtonText;
        private ToolTip _toolTip;
        private bool _disposed;

        /// <summary>
        /// The title the mail in this window opened with and those Claude gave it since, which tell a title the person typed from
        /// both.
        /// </summary>
        private DraftTitleMemory _title;

        private bool _debug;
        private int _debugClickCount;

        /// <summary>How long the current run of clicks has been going.</summary>
        private readonly Stopwatch _debugClickWindow = new Stopwatch();

        private readonly StringBuilder _debugLog = new StringBuilder();
        private bool _lastStatusError;

        /// <summary>Set from a click on "check for updates" until that check is done, also one that ends at once.</summary>
        private bool _checkInFlight;

        /// <param name="mail">The mail the window shows; the pane reads its title and does not keep it.</param>
        /// <param name="inspector">The mail's own window; null for a reply in the reading pane.</param>
        /// <param name="explorer">The window whose reading pane the reply is in; null for a mail in its own.</param>
        public AITaskPane(object mail, Outlook.Inspector inspector = null, Outlook.Explorer explorer = null)
        {
            _owningInspector = (Outlook.Inspector)ThisAddIn.AnotherReference(inspector);
            _owningExplorer = (Outlook.Explorer)ThisAddIn.AnotherReference(explorer);
            _title = new DraftTitleMemory(TitleOf(mail));
            InitializeComponent();
            // In this order: the quick buttons ask _toolTip for their tip as they are made, and ApplyTheme has to see them.
            SetupTooltips();
            RebuildQuickActions();
            ApplyTheme();
            ThemeService.ThemeChanged += OnThemeChanged;
            PromptStore.Changed += OnPromptsChanged;
            this.FontChanged += AITaskPane_FontChanged;
            RefreshSignatureAvailability();
            PageWheel.PassOnFrom(this);
            lblVersion.Click += lblVersion_Click;
            lblVersion.DoubleClick += lblVersion_Click;

            // The timer is only for the time in "checked 4m ago". Everything else comes on the event.
            UpdateService.StateChanged += OnUpdateStateChanged;
            _requestTimer = new System.Windows.Forms.Timer { Interval = 1000 };
            _requestTimer.Tick += (s, ev) => ShowProgress();
            _draftButtonText = btnDraft.Text;
            _draftQuestionTimer = new System.Windows.Forms.Timer { Interval = (int)DraftReplacement.Window.TotalMilliseconds };
            _draftQuestionTimer.Tick += (s, ev) => ResetDraftQuestion();
            _versionTimer = new System.Windows.Forms.Timer();
            _versionTimer.Interval = UpdateService.VersionLineTickMs;
            _versionTimer.Tick += (s, ev) => UpdateVersionLabel();
            _versionTimer.Start();
            UpdateVersionLabel();
        }

        /// <summary>Comes on any thread. A static event, so <see cref="DisposeCustomResources"/> has to unhook it.</summary>
        private void OnUpdateStateChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposed, UpdateVersionLabel);
        }

        private void UpdateVersionLabel()
        {
            if (_disposed || IsDisposed) return;

            // In debug mode the label is the button that copies the log.
            if (!_debug)
                lblVersion.Text = UpdateService.VersionLine();
            lnkUpdateError.Visible = UpdateService.LastError != null;
            // Off while a check runs, wherever it was started.
            lnkCheckUpdates.Enabled = !_checkInFlight && !UpdateService.IsChecking;
        }

        // Nothing may leave an async void handler: it would end Outlook. What became of the check is on the version line.
        private async void lnkCheckUpdates_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            UiThread.ComeBackHere();
            if (_checkInFlight)
                return;
            _checkInFlight = true;
            UpdateVersionLabel();
            try
            {
                await UpdateService.CheckNowAsync();
            }
            catch (Exception ex)
            {
                DebugLog("CheckNow", null, ex.Message);
            }
            finally
            {
                // The pane can be gone by now. UpdateVersionLabel does nothing then.
                _checkInFlight = false;
                UpdateVersionLabel();
            }
        }

        private void lblVersion_Click(object sender, EventArgs e)
        {
            if (_debug) return;

            if (_debugClickCount == 0 || _debugClickWindow.Elapsed.TotalSeconds > DebugClickWindowSeconds)
            {
                _debugClickCount = 0;
                _debugClickWindow.Restart();
            }

            _debugClickCount++;
            if (_debugClickCount >= DebugClicksRequired)
            {
                _debug = true;
                _debugLog.Clear();
                _versionTimer.Stop();
                lblVersion.Text = "Debug enabled (click to copy)";
                _toolTip.SetToolTip(lblVersion, null);
                lblVersion.Click -= lblVersion_Click;
                lblVersion.Click += (s, ev) =>
                {
                    if (_debugLog.Length == 0)
                        return;
                    try
                    {
                        Clipboard.SetText(_debugLog.ToString());
                        ShowStatus("The debug log is on the clipboard.", false);
                    }
                    catch (ExternalException)
                    {
                        ShowStatus("Another program is using the clipboard. Click again to copy the debug log.", true);
                    }
                };
            }
        }

        private void DebugLog(string label, dynamic doc = null, string extra = null)
        {
            if (!_debug) return;
            try
            {
                _debugLog.AppendLine($"=== {label} at {DateTime.Now:HH:mm:ss} ===");

                if (doc != null)
                {
                    var content = doc.Content;
                    _debugLog.AppendLine($"Content.End = {content.End}");
                    ThisAddIn.ReleaseCom(content);

                    var bmks = doc.Bookmarks;
                    bmks.ShowHidden = true;
                    foreach (var bmName in new[] { ComposeDocument.SignatureBookmark, ComposeDocument.OriginalBookmark })
                    {
                        if (bmks.Exists(bmName))
                        {
                            var bmk = bmks[bmName];
                            var range = bmk.Range;
                            int start = range.Start, end = range.End;
                            string text = range.Text ?? "";
                            ThisAddIn.ReleaseCom(range);
                            ThisAddIn.ReleaseCom(bmk);
                            text = TextCut.Start(text, DebugBookmarkExcerptChars, "...");
                            _debugLog.AppendLine($"  {bmName}: [{start}, {end}] = {text}");
                        }
                        else
                        {
                            _debugLog.AppendLine($"  {bmName}: NOT FOUND");
                        }
                    }
                    ThisAddIn.ReleaseCom((object)bmks);

                    int draftEnd = ComposeDocument.FindDraftEnd((object)doc);
                    var draftRange = doc.Range(0, draftEnd);
                    string draft = draftRange.Text ?? "";
                    ThisAddIn.ReleaseCom(draftRange);
                    draft = TextCut.Start(draft, DebugTextExcerptChars, "...");
                    _debugLog.AppendLine($"  Draft [0, {draftEnd}]: {draft}");
                }

                if (extra != null)
                    _debugLog.AppendLine($"  {extra}");

                _debugLog.AppendLine();
            }
            catch (Exception ex)
            {
                _debugLog.AppendLine($"  DEBUG ERROR: {ex.Message}");
            }
        }

        private void lnkUpdateError_LinkClicked(object sender, LinkLabelLinkClickedEventArgs e)
        {
            var error = UpdateService.LastError;
            if (error != null)
                MessageBox.Show(this, "The last update did not go through: " + error + "\n\nOutlookAI keeps looking for an update by itself, so you do not have to do anything.", "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        /// <param name="mail">The mail the window shows now.</param>
        public void ResetForNewEmail(object mail)
        {
            // The request belongs to the mail before this one.
            StopRequest();
            ResetDraftQuestion();
            txtPrompt.Text = "";
            lblStatus.Visible = false;
            EndSession();
            _freshDraft = false;
            RefreshSignatureAvailability();
            // Another mail: what the pane put in the last one says nothing about this one.
            _signatureRegionWhenPut = null;
            _signatureNamePut = null;
            _title = new DraftTitleMemory(TitleOf(mail));
        }

        /// <summary>The title as the mail opens; none when Outlook does not give it, and what is there later is then the person's.</summary>
        private static string TitleOf(object mail)
        {
            try
            {
                return MailTitle.Read(mail);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                Debug.WriteLine("The title as the mail opened: " + ex.Message);
                return null;
            }
        }

        // === Button click handlers ===

        /// <summary>Every quick button. Its instruction is in its <see cref="Control.Tag"/>, because its caption is the person's to change.</summary>
        private async void QuickAction_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try
            {
                var btn = sender as Button;
                await ProcessAction(btn == null ? null : btn.Tag as string);
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnDraft_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for the email you want to draft.", true);
                    return;
                }
                if (!MayReplaceDraft())
                    return;
                // A new email starts over: Claude is to know nothing of what was asked and answered before.
                EndSession();
                _freshDraft = true;
                await ProcessAction(DraftPrompt.LabelFor(txtPrompt.Text));
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnEditDraft_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for editing the draft.", true);
                    return;
                }
                await ProcessAction(DraftPrompt.LabelFor(txtPrompt.Text));
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnEditSelection_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for editing the selection.", true);
                    return;
                }
                await ProcessAction(DraftPrompt.LabelFor(txtPrompt.Text), selectionOnly: true);
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        // === The mail in this window ===

        /// <summary>What the pane says when Outlook gives it no way to the mail's text.</summary>
        private const string NoMailText = "OutlookAI cannot reach the text of this mail. Click in it and try again.";

        /// <summary>The compose item behind the pane (Inspector item or the inline response).</summary>
        private object GetCurrentMailItem()
        {
            try
            {
                if (_disposed) return null;
                return _owningExplorer == null ? _owningInspector?.CurrentItem : ((dynamic)_owningExplorer).ActiveInlineResponse;
            }
            catch (COMException)
            {
                return null;
            }
            catch (InvalidCastException)
            {
                return null;
            }
        }

        /// <summary>The window the mail is in: its own, or Outlook's main one for a reply in the reading pane. Zero when Outlook does not say.</summary>
        private IntPtr MailWindow => NativeWindows.WindowOf((object)_owningExplorer ?? _owningInspector);

        /// <summary>What <paramref name="read"/> has of the mail in this window, which is null when Outlook does not give it.</summary>
        private T WithTheMail<T>(Func<object, T> read)
        {
            object item = null;
            try
            {
                item = GetCurrentMailItem();
                return read(item);
            }
            finally
            {
                ThisAddIn.ReleaseCom(item);
            }
        }

        /// <summary>
        /// Whether Outlook has no window open over this mail: a question before it sends it, a file to choose, the
        /// spelling. Such a window switches the mail's own off, and nothing is put in the mail until it is on again.
        /// </summary>
        private bool MailIsFree()
        {
            IntPtr window = MailWindow;
            return window == IntPtr.Zero || NativeWindows.IsWindowEnabled(window);
        }

        // === "Draft new email" on a draft that holds something ===

        /// <summary>Whether the draft may be started over: at once when it is empty, else on a second press.</summary>
        private bool MayReplaceDraft()
        {
            object doc = null;
            try
            {
                doc = GetWordDocument();
                // No document: the action itself says so.
                if (doc == null || _draftReplacement.Press(PressedAt, ComposeDocument.ReadDraftContent(doc)))
                {
                    ResetDraftQuestion();
                    return true;
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // Not readable is not empty: the text alone decides nothing, so it is asked about.
                Debug.WriteLine("Draft content: " + ex.Message);
                if (_draftReplacement.Press(PressedAt, new DraftContent("?", 0, 0)))
                {
                    ResetDraftQuestion();
                    return true;
                }
            }
            finally
            {
                ThisAddIn.ReleaseCom(doc);
            }

            btnDraft.Text = DraftReplacement.Question;
            _draftQuestionTimer.Stop();
            _draftQuestionTimer.Start();
            return false;
        }

        private void ResetDraftQuestion()
        {
            _draftQuestionTimer.Stop();
            _draftReplacement.Reset();
            btnDraft.Text = _draftButtonText;
        }

        // === Word Object Model helpers ===

        /// <summary>
        /// The draft's Word document. A plain-text mail holds no mark of its quoted mail, and once saved none of its
        /// signature, so both are marked here as the mail server marks them (<see cref="UnmarkedDraft.Mark"/>): what the pane
        /// writes then goes above them, and a signature it puts in takes the place of the one that is there.
        /// </summary>
        private object GetWordDocument()
        {
            object doc = FindWordDocument();
            try
            {
                if (doc != null)
                    WithTheMail<object>(item => { UnmarkedDraft.Mark(doc, item); return null; });
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex) || ex is System.IO.IOException || ex is UnauthorizedAccessException)
            {
                // A signature folder that cannot be read tells no signature; the text can still be written.
                Debug.WriteLine("GetWordDocument, marking the quoted mail and the signature: " + ex.Message);
            }

            return doc;
        }

        private object FindWordDocument()
        {
            try
            {
                if (_disposed) return null;
                return _owningExplorer == null ? _owningInspector?.WordEditor : ((dynamic)_owningExplorer).ActiveInlineResponseWordEditor;
            }
            catch (COMException)
            {
                return null;
            }
            catch (InvalidCastException)
            {
                return null;
            }
        }

        // === UI helpers ===

        /// <summary>Tips for the fixed controls. The quick buttons get theirs as they are made.</summary>
        private void SetupTooltips()
        {
            // A quick button's tip is its whole prompt, which takes longer to read than the five seconds a tip stands by
            // itself: the longest Windows takes.
            _toolTip = new ToolTip { AutoPopDelay = short.MaxValue };
            _toolTip.SetToolTip(btnDraft, "Draft a new email from scratch based on your instruction, with a title when it has none.\nIt replaces the draft. When there is something in it, you are asked to press again.");
            _toolTip.SetToolTip(btnStop, "Stop this request. Your draft stays as you have it.");
            _toolTip.SetToolTip(btnEditDraft, "Edit the current draft based on your instruction.\nClaude is told what you asked for before in this mail.");
            _toolTip.SetToolTip(btnEditSelection, "Edit only the selected text based on your instruction.\nLeaves the rest of the draft unchanged.");
            _toolTip.SetToolTip(btnSelectSignature, "Let Claude pick the best of your installed signatures for this email\n(matching the language of the draft, thread, and recipients) and apply it.\nYour draft text and the quoted thread stay untouched. When the signature holds\nsomething of your own, you are asked to press again.");
            // Asked for, so that the tip cannot say another interval than the updater keeps.
            _toolTip.SetToolTip(lnkCheckUpdates,
                "Look for a newer version now, instead of waiting for the next\nautomatic check. "
                + "OutlookAI checks every " + UpdateService.PollIntervalDescription + " on its own,\n"
                + "and less often while checks keep failing.");
            _toolTip.SetToolTip(lblVersion, UpdateService.OpenChats);
        }

        private void InvokeOnUI(Action action)
        {
            if (_disposed || this.IsDisposed || !this.IsHandleCreated)
                return;

            try
            {
                if (this.InvokeRequired)
                    this.Invoke(action);
                else
                    action();
            }
            catch (ObjectDisposedException) { }
            catch (InvalidOperationException) { }
        }

        private void OnThemeChanged(object sender, EventArgs e)
        {
            // It can come on another thread, which must not wait for a busy UI thread.
            UiThread.Post(this, _disposed, ApplyTheme);
        }

        private void ApplyTheme()
        {
            // All of it at every change of the look: the Designer reads the colours only once.
            this.BackColor = ThemeService.Background;
            this.ForeColor = ThemeService.Text;
            lblVersion.ForeColor = ThemeService.SecondaryText;
            lnkUpdateError.LinkColor = ThemeService.LinkError;
            lnkCheckUpdates.LinkColor = ThemeService.Accent;
            lnkCheckUpdates.DisabledLinkColor = ThemeService.SecondaryText;
            if (lblStatus.Visible)
                lblStatus.ForeColor = _lastStatusError ? ThemeService.StatusError : ThemeService.StatusSuccess;

            ThemeService.Paint(this);
        }

        /// <param name="spoken">Whether a screen reader says it: every message, but not the clock of a running request.</param>
        private void ShowStatus(string message, bool isError, bool spoken = true)
        {
            // Off while the text changes, or Windows Forms has the clock said too.
            lblStatus.LiveSetting = AutomationLiveSetting.Off;
            lblStatus.Text = message;
            lblStatus.ForeColor = isError ? ThemeService.StatusError : ThemeService.StatusSuccess;
            _lastStatusError = isError;
            lblStatus.Visible = true;
            // The line is as high as its text, and what stands below it moves along. Looked at first: a running request says
            // its time here every second, in a line that stays as high as it is.
            if (_placed != null && lblStatus.Height != Math.Max(PaneLayout.Scaled(PaneLayout.StatusHeight, UiScale), StatusTextHeight(_placed.Width)))
                LayoutPane();
            if (spoken && lblStatus.IsHandleCreated)
            {
                ScrollControlIntoView(lblStatus);
                lblStatus.LiveSetting = AutomationLiveSetting.Polite;
                lblStatus.AccessibilityObject.RaiseLiveRegionChanged();
            }
        }

        /// <summary>
        /// Switches the pane off while a request runs, except the links on the version line: a check for updates has nothing to do
        /// with the draft. By walking the controls, because the quick buttons are no fields.
        /// </summary>
        private void SetUIEnabled(bool enabled)
        {
            SetInputEnabled(this, enabled);
            btnSelectSignature.Enabled = enabled && _signaturesAvailable;
            // The one button that is for while a request runs.
            btnStop.Enabled = _stop != null && !_stop.IsCancellationRequested;
        }

        private const int WM_MOUSEACTIVATE = 0x0021;
        private static readonly IntPtr MA_ACTIVATE = (IntPtr)1;
        private static readonly IntPtr MA_ACTIVATEANDEAT = (IntPtr)2;

        /// <summary>
        /// Lets the click through with which a person comes to the pane from another program. Office answers for the pane that such
        /// a click only brings the window to the front, and the button that was clicked does nothing. Every control in the pane is
        /// asked through this one.
        /// </summary>
        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_MOUSEACTIVATE && m.Result == MA_ACTIVATEANDEAT)
                m.Result = MA_ACTIVATE;
        }

        private void SetInputEnabled(Control parent, bool enabled)
        {
            foreach (Control ctrl in parent.Controls)
            {
                if (ctrl is Button || ctrl is TextBox)
                    ctrl.Enabled = enabled;
                if (ctrl.HasChildren)
                    SetInputEnabled(ctrl, enabled);
            }
        }

        partial void DisposeCustomResources()
        {
            _disposed = true;
            // The draft's window is gone: nobody waits for the answer, and no Claude Code may be left running.
            StopRequest();
            EndSession();
            _requestTimer?.Dispose();
            _draftQuestionTimer?.Dispose();
            ThemeService.ThemeChanged -= OnThemeChanged;
            // Static events: one left hooked keeps this pane, and the mail's window behind it, until Outlook closes.
            PromptStore.Changed -= OnPromptsChanged;
            UpdateService.StateChanged -= OnUpdateStateChanged;
            this.FontChanged -= AITaskPane_FontChanged;
            _versionTimer?.Stop();
            _versionTimer?.Dispose();
            _toolTip?.Dispose();
            // Shared by the quick buttons, so none of them disposes it.
            _quickButtonFont?.Dispose();
            _quickButtonFont = null;
            object window = (object)_owningInspector ?? _owningExplorer;
            _owningInspector = null;
            _owningExplorer = null;
            ThisAddIn.ReleaseCom(window);
        }
    }
}
