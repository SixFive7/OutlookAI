// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.Automation;
using OutlookAI.Services;
using Outlook = Microsoft.Office.Interop.Outlook;
using OutlookAI.Core.AddIn;

namespace OutlookAI.TaskPane
{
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
        /// How much of an unusable model answer is quoted back at the user. Short, because this
        /// one goes on the status line rather than into a log.
        /// </summary>
        private const int AnswerExcerptChars = 60;

        /// <summary>
        /// The window the pane stands in: a mail's own, or the main window whose reading pane holds the reply. The mail is
        /// always read from it, never from the active window, which can be another one with a mail of its own. The pane
        /// lets go of an Inspector; an Explorer is the add-in's to release.
        /// </summary>
        private Outlook.Inspector _owningInspector;
        private Outlook.Explorer _owningExplorer;
        private readonly System.Windows.Forms.Timer _versionTimer;

        /// <summary>Ends the request that runs, or null while none does. Only the UI thread sets it.</summary>
        private CancellationTokenSource _stop;

        /// <summary>
        /// What had the keyboard when an action began, or null: it is off while the action runs, and a control that is off has no
        /// keyboard. Stop has it meanwhile, and it comes back here at the end.
        /// </summary>
        private Control _pressed;

        /// <summary>When the press came that began that action: <see cref="PressedAt"/>.</summary>
        private TimeSpan _beganAt;

        /// <summary>Whether the last request ended because the person pressed Stop.</summary>
        private bool _stoppedByPerson;

        /// <summary>
        /// How long the running request has been going, what Claude Code last said it was doing, which pictures and
        /// attachments went along, and whether it is asked again because the person went on working in the draft.
        /// </summary>
        private readonly Stopwatch _requestClock = new Stopwatch();
        private volatile string _requestDetail;
        private volatile string _requestFiles;
        private bool _incorporating;

        /// <summary>What the person has to know about a file once the request is over, or null.</summary>
        private string _requestNotice;
        private readonly System.Windows.Forms.Timer _requestTimer;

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

        /// <summary>"Select the best signature" on a signature with something of the person's own: asked in the status line, as long as it says so.</summary>
        private readonly DraftReplacement _signatureReplacement =
            new DraftReplacement(TimeSpan.FromMilliseconds(SystemInformation.DoubleClickTime), stands: TimeSpan.MaxValue);
        private readonly System.Windows.Forms.Timer _draftQuestionTimer;
        private readonly string _draftButtonText;
        private ToolTip _toolTip;
        private bool _disposed;

        /// <summary>
        /// The one font every quick button shares. Owned by the pane, not by the buttons: the
        /// button set is rebuilt whenever the user edits it, and a font per button would leak one
        /// handle per button per rebuild for the life of the process.
        /// </summary>
        private Font _quickButtonFont;

        /// <summary>
        /// Where <see cref="LayoutPane"/> last put everything, for which width and at which scale; null until it has.
        /// </summary>
        private PaneLayout _placed;
        private int _placedWidth;
        private float _placedScale;

        /// <summary>Whether <see cref="LayoutPane"/> is at work: what it moves lays the pane out again.</summary>
        private bool _placing;

        /// <summary>
        /// The conversation with Claude about the draft in this window and what goes with it; null until the first request.
        /// Only the UI thread sets it.
        /// </summary>
        private DraftSession _session;

        /// <summary>
        /// The title the mail in this window opened with and those Claude gave it since, which tell a title the person
        /// typed from both (question 285).
        /// </summary>
        private DraftTitleMemory _title;
        private bool _freshDraft;
        private bool _isProcessing;

        // D38: "Select the best signature" needs at least one installed signature.
        private bool _signaturesAvailable;

        /// <summary>
        /// The signature region's text when this pane last put a signature in, and that signature's
        /// name: a region that reads otherwise now was changed by a person, and stays (Q162 (b)), and
        /// that very signature is not put in over itself. Null until the pane has put one in this mail.
        /// Nothing is read as the compose window opens (Q225): until the pane acts, the mail is the
        /// person's alone.
        /// </summary>
        private string _signatureRegionWhenPut;
        private string _signatureNamePut;

        /// <summary>One automatic choice at a time.</summary>
        private bool _autoSignatureBusy;

        // Debug: DebugClicksRequired clicks within DebugClickWindowSeconds to enable
        private bool _debug;
        private int _debugClickCount;

        /// <summary>
        /// How long the current run of clicks has been going. A <see cref="Stopwatch"/> and not
        /// a pair of <c>DateTime.Now</c> readings, because this is a DURATION: wall clock jumps
        /// at a DST boundary, an NTP correction or a manual clock change, and subtracting two
        /// readings across one of those makes the three-second window either enormous or
        /// negative. Cosmetic here - it is an easter egg - but it is the same defect as the
        /// update line's, and there is no reason to keep one instance of it.
        /// </summary>
        private readonly Stopwatch _debugClickWindow = new Stopwatch();

        private readonly StringBuilder _debugLog = new StringBuilder();
        private bool _lastStatusError;

        /// <summary>
        /// Set between "check for updates" being clicked and that check completing. Held apart
        /// from <see cref="UpdateService.IsChecking"/> so the link stays off across the whole
        /// round trip, including a check that ended the instant it began — a developer build,
        /// or one already running when the click landed.
        /// </summary>
        private bool _checkInFlight;

        /// <param name="mail">The mail the window shows; the pane reads its title and does not keep it.</param>
        /// <param name="inspector">The mail's own window; null for a reply in the reading pane.</param>
        /// <param name="explorer">The window whose reading pane the reply is in; null for a mail in its own.</param>
        public AITaskPane(object mail, Outlook.Inspector inspector = null, Outlook.Explorer explorer = null)
        {
            _owningInspector = inspector;
            _owningExplorer = explorer;
            _title = new DraftTitleMemory(TitleOf(mail));
            InitializeComponent();
            // Order matters twice over: the quick buttons ask _toolTip for their tip as they are
            // built, so SetupTooltips comes first, and ApplyTheme has to see the buttons that
            // RebuildQuickActions created or the pane opens with unthemed buttons in dark mode.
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

            // Every state change arrives on the event; the timer is only here for the one thing
            // no event can announce, the "checked 4m ago" rollover. See VersionLineTickMs.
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

        /// <summary>
        /// The update state moved. Marshalled the same fire-and-forget way
        /// <see cref="OnThemeChanged"/> marshals a theme switch, and for the same reason:
        /// <see cref="UpdateService.StateChanged"/> is raised from the poll's thread-pool thread
        /// and from the worker a manual check runs on, so it arrives on a thread with no business
        /// touching controls, and a busy UI thread must not be able to stall the raiser.
        ///
        /// Like <see cref="OnPromptsChanged"/> this hooks a STATIC event, so
        /// <see cref="DisposeCustomResources"/> unhooking it is not optional - there is one of
        /// these panes per open compose window.
        /// </summary>
        private void OnUpdateStateChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposed, UpdateVersionLabel);
        }

        // The wording moved into UpdateService so this indicator and the one in OutlookAI
        // Settings cannot describe the same update state in two different ways.
        private void UpdateVersionLabel()
        {
            if (_disposed || IsDisposed) return;

            // Debug mode takes the version label over as its copy button, so its text is left
            // alone from then on. The timer is stopped by that point, but a manual check still
            // comes back through here.
            if (!_debug)
                lblVersion.Text = UpdateService.VersionLine();
            lnkUpdateError.Visible = UpdateService.LastError != null;
            // Off while a check is running, wherever it was started from — including one
            // started in the settings dialog.
            lnkCheckUpdates.Enabled = !_checkInFlight && !UpdateService.IsChecking;
        }

        // "check for updates": the UpdateService poll, on demand, and the same trigger the
        // "Version and updates" group in OutlookAI Settings offers. async void is what an event
        // handler is, and it swallows everything — the outcome of a check belongs on the version
        // line above, not in a crash dialog.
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
                // The await can outlive the pane — Outlook disposes it when the inspector
                // closes. UpdateVersionLabel is a no-op by then.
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
                MessageBox.Show(this, "OutlookAI could not update itself. It tries again by itself, so you do not have to do anything.\n\n" + error, "OutlookAI", MessageBoxButtons.OK, MessageBoxIcon.Warning);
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

        /// <summary>
        /// The signature button is enabled only while at least one signature is installed; looked at when the pane is
        /// built and when it is reused. A folder that cannot be read holds none, and must not keep the pane from opening.
        /// </summary>
        private void RefreshSignatureAvailability()
        {
            try
            {
                _signaturesAvailable = SignatureCatalog.AnySignature();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("AnySignature: " + ex.Message);
                _signaturesAvailable = false;
            }
            btnSelectSignature.Enabled = _signaturesAvailable && !_isProcessing;
        }

        // === Quick actions: built from the store, laid out by measurement ===

        /// <summary>
        /// What the CustomTaskPane adds around this control: its border and the docked pane's
        /// own chrome. Measured once against the shipped 280-wide pane at 96 DPI.
        /// </summary>
        private const int TaskPaneChromeWidth = 20;

        /// <summary>The caption of the group of quick buttons, and what a pane too narrow for it shows.</summary>
        private const string QuickActionsCaption = "Quick Actions (Edit Current Email)";
        private const string ShortQuickActionsCaption = "Quick Actions";

        /// <summary>
        /// Replaces the quick buttons with one per entry in the user's saved button set, then lays
        /// the pane out around however many that turned out to be. Zero is a legitimate answer -
        /// the user is allowed to delete every button - and it renders as a group holding nothing
        /// but the signature action.
        ///
        /// The old buttons are disposed and unhooked rather than just removed: this runs again
        /// every time the button set is edited, for the whole life of a compose window.
        /// </summary>
        private void RebuildQuickActions()
        {
            RebuildQuickActions(PromptStore.GetButtons());
        }

        /// <summary>
        /// The rebuild itself, over a given set. Split from the store read above so the layout can
        /// be driven over button counts and caption lengths that whatever is in HKCU right now does
        /// not happen to cover - zero buttons, twenty of them, and a name at the store's
        /// MaxButtonNameLength cap all have to come out laid out rather than clipped.
        /// </summary>
        private void RebuildQuickActions(IList<PromptButton> buttons)
        {
            pnlQuickButtons.SuspendLayout();
            try
            {
                var stale = new List<Control>();
                foreach (Control ctrl in pnlQuickButtons.Controls)
                    stale.Add(ctrl);
                pnlQuickButtons.Controls.Clear();
                foreach (Control ctrl in stale)
                {
                    var btn = ctrl as Button;
                    if (btn != null)
                        btn.Click -= QuickAction_Click;
                    // Drop the tip too: ToolTip keeps its own map of the controls it serves, and
                    // this pane's ToolTip outlives every button set it ever showed.
                    if (_toolTip != null)
                        _toolTip.SetToolTip(ctrl, null);
                    ctrl.Dispose();
                }

                if (_quickButtonFont == null)
                    _quickButtonFont = new Font("Segoe UI", 8F);

                int tabIndex = 0;
                foreach (PromptButton button in buttons ?? new List<PromptButton>())
                {
                    var btn = new Button();
                    // Wrap where the caption can be broken, ellipsis where it cannot. A name at the
                    // store's MaxButtonNameLength cap with no spaces in it does not fit any button this
                    // pane can offer at any width, so the honest end of that road is "MMMM..." plus
                    // a tooltip, not a caption sliced off mid-glyph.
                    btn.AutoEllipsis = true;
                    // The name as the person wrote it: an "&" in it is no shortcut key.
                    btn.UseMnemonic = false;
                    btn.Font = _quickButtonFont;
                    btn.Text = button.Name;
                    // The instruction, and also the label this turn goes into the edit history
                    // under - one string, so what was sent and what is recorded cannot diverge.
                    btn.Tag = button.Prompt;
                    btn.TabIndex = tabIndex++;
                    btn.UseVisualStyleBackColor = true;
                    btn.Click += QuickAction_Click;
                    pnlQuickButtons.Controls.Add(btn);
                    // The tip IS the prompt. It used to be a second hand-written copy of the same
                    // wording, which could only ever drift once the prompt became editable.
                    if (_toolTip != null)
                        _toolTip.SetToolTip(btn, PaneLayout.TipLines(button.Prompt));
                }
            }
            finally
            {
                pnlQuickButtons.ResumeLayout(false);
            }

            // New buttons start with the Designer's light-mode look, so they need the current
            // palette before they are ever painted.
            ThemeService.Paint(grpQuickActions);
            LayoutPane();
            if (_isProcessing)
                SetUIEnabled(false);
        }

        /// <summary>
        /// Puts everything in its place for the width the pane has now: <see cref="PaneLayout"/> works it out, and this only
        /// follows it. The height of the quick buttons comes out of how many rows they need, and the rest stands below them.
        /// </summary>
        private void LayoutPane()
        {
            if (_placing)
                return;

            _placing = true;
            SuspendLayout();
            try
            {
                PaneLayout.Settle(
                    () => ClientSize.Width,
                    width =>
                    {
                        Place(width);
                        // The scroll bar now, not at the next layout: it takes its width off the pane. Left to Windows Forms,
                        // which does nothing about it while the pane is being laid out, it also stayed on a pane that no
                        // longer needed it.
                        AdjustFormScrollbars(AutoScroll);
                    });
            }
            finally
            {
                ResumeLayout(true);
                _placing = false;
            }
        }

        /// <summary>
        /// Every change of the pane's width ends here, whoever made it: the person dragging its edge, Outlook giving it its
        /// first width, a scroll bar that comes or goes, Windows Forms scaling it for the display.
        /// </summary>
        protected override void OnLayout(LayoutEventArgs e)
        {
            base.OnLayout(e);
            if (_placed == null || _placing || StandsAsPlaced())
                return;

            LayoutPane();
            // The lines at the bottom follow the scroll bar, which may have come or gone.
            base.OnLayout(e);
        }

        private bool StandsAsPlaced()
        {
            return _placedWidth == ClientSize.Width
                && _placedScale.Equals(UiScale)
                && grpQuickActions.Width == _placed.Width
                && grpInstruction.Width == _placed.Width
                && lblStatus.Width == _placed.Width
                && btnStop.Width == _placed.Width;
        }

        private void Place(int width)
        {
            var buttons = new List<Control>();
            foreach (Control ctrl in pnlQuickButtons.Controls)
                buttons.Add(ctrl);

            PaneLayout layout = PaneLayout.For(
                width, UiScale, buttons.Count, (index, available) => MeasureCaption(buttons[index], available), StatusTextHeight,
                new PaneHeights(btnSelectSignature.Height, grpInstruction.Height, btnStop.Height));
            _placed = layout;
            _placedWidth = width;
            _placedScale = UiScale;

            // The group's top is never set. A pane that is scrolled shows everything higher by as much as that top is.
            int scrolled = grpQuickActions.Top - layout.QuickActions.Top;
            // Windows Forms wraps a caption that does not fit, and its second line would lie under the first row of buttons.
            // TextRenderer is right here: a group's caption is painted with it, unlike a label's text or a button's.
            grpQuickActions.Text = TextRenderer.MeasureText(QuickActionsCaption, grpQuickActions.Font).Width > layout.InnerWidth
                ? ShortQuickActionsCaption
                : QuickActionsCaption;
            grpQuickActions.SetBounds(
                layout.Left, 0, layout.Width, layout.QuickActions.Height, BoundsSpecified.X | BoundsSpecified.Size);
            pnlQuickButtons.Bounds = layout.QuickButtons;
            for (int i = 0; i < buttons.Count; i++)
                buttons[i].Bounds = layout.QuickButton(i);
            btnSelectSignature.Bounds = layout.SelectSignature;

            PlaceBelow(grpInstruction, layout.Instruction, scrolled);
            foreach (Control ctrl in grpInstruction.Controls)
                ctrl.SetBounds(layout.Left, 0, layout.InnerWidth, 0, BoundsSpecified.X | BoundsSpecified.Width);
            PlaceBelow(lblStatus, layout.Status, scrolled);
            PlaceBelow(btnStop, layout.Stop, scrolled);
        }

        private static void PlaceBelow(Control ctrl, Rectangle place, int scrolled)
        {
            place.Offset(0, scrolled);
            ctrl.Bounds = place;
        }

        /// <summary>How high the status line has to be for its text.</summary>
        private int StatusTextHeight(int availableWidth)
        {
            return MeasureCaption(lblStatus, availableWidth).Height;
        }

        /// <summary>
        /// The size of a label's or a button's text, wrapped at a width, as Windows Forms paints it there. A label measures it,
        /// because both paint with GDI+ in an add-in: that is the .NET Framework's default, and nothing changes it here.
        /// TextRenderer measures for the other way, GDI, whose lines are less high and break at other words. Until
        /// 2026-12-28 it did the measuring here, and a text that is too high for its place loses its last line.
        /// </summary>
        private static Size MeasureCaption(Control control, int availableWidth)
        {
            using (var ruler = new Label { AutoEllipsis = true, UseMnemonic = false, Font = control.Font, Text = control.Text })
                return ruler.GetPreferredSize(new Size(availableWidth, 0));
        }

        /// <summary>
        /// The factor AutoScaleMode.Font applied to every literal in the Designer, read back off
        /// one of them. Values computed at runtime never went through that pass, so they have to be
        /// scaled by hand or a 125% display keeps 96 DPI paddings around text that grew by a
        /// quarter.
        ///
        /// It is read back rather than recomputed because it cannot be recomputed afterwards:
        /// ContainerControl sets AutoScaleDimensions to the dimensions it just scaled TO, so the
        /// ratio it reports once the scaling has happened is always 1. The probe is the height of the
        /// instruction's group: a Designer value that LayoutPane hands back as it is, high enough
        /// to be exact, and the same wherever the pane is scrolled to.
        /// Floored at 1; shrinking below the shipped geometry is not a case worth having.
        /// </summary>
        private float UiScale
        {
            get
            {
                return Math.Max(1f, (float)grpInstruction.Height / PaneLayout.InstructionHeight);
            }
        }

        /// <summary>
        /// How wide the host CustomTaskPane should be made for this control, at the display
        /// scaling actually in force.
        ///
        /// It used to be the bare literal 280, written out at four separate call sites and
        /// scaled by nothing - the only user-visible geometry in the add-in that ignored
        /// <see cref="UiScale"/>. At 150% display scaling the pane's CONTENTS grew by half
        /// while the pane stayed 280 units wide, which is precisely the clipping the whole
        /// LayoutPane/UiScale machinery exists to prevent. Derived here instead, from the
        /// design width the Designer assigns plus the host's chrome, so there is one number
        /// and it tracks the scale.
        /// </summary>
        internal int PreferredHostWidth
        {
            get { return PaneLayout.Scaled(PaneLayout.DesignWidth + TaskPaneChromeWidth, UiScale); }
        }

        private void AITaskPane_FontChanged(object sender, EventArgs e)
        {
            // The pane's font changing IS the display-scaling event: AutoScaleMode.Font rescales
            // the Designer's literals off the back of it, and UiScale has to be read again for the
            // computed half to keep up.
            LayoutPane();
        }

        /// <summary>
        /// The user changed their buttons or prompts somewhere else - the settings dialog, opened
        /// from the Explorer ribbon - so this pane is stale. Every open compose window has its own
        /// pane and they all get this, because PromptStore.Changed is static and process-wide.
        ///
        /// Three things about that event: it is static, so <see cref="DisposeCustomResources"/>
        /// MUST unhook it or every compose window ever opened stays rooted for the life of the
        /// process; <paramref name="sender"/> is always null and says nothing; and it can arrive
        /// on whatever thread did the save, so the rebuild is marshalled the same fire-and-forget
        /// way <see cref="OnThemeChanged"/> marshals a theme switch.
        /// </summary>
        private void OnPromptsChanged(object sender, EventArgs e)
        {
            UiThread.Post(this, _disposed, RebuildQuickActions);
        }

        // === Button click handlers ===

        /// <summary>
        /// Every quick button, whatever the user called it, arrives here. The instruction rides
        /// on the button's <see cref="Control.Tag"/> rather than being looked up by caption: the
        /// caption is the user's to change, and a lookup would go stale the moment the store is
        /// edited between the pane being built and the click landing.
        /// </summary>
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

        private async void btnSelectSignature_Click(object sender, EventArgs e)
        {
            UiThread.ComeBackHere();
            try { await ProcessSelectSignature(); }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        /// <summary>What the pane says when Outlook gives it no way to the mail's text.</summary>
        private const string NoMailText = "OutlookAI cannot reach the text of this mail. Click in it and try again.";

        // === D38: Select the best signature ===

        /// <summary>
        /// Gathers the draft context (recipients + draft body + quoted thread), lets
        /// the AI pick the best installed signature (skipped when only one exists),
        /// and applies it through the SAME _MailAutoSig bookmark machinery that
        /// anchors every other pane action - draft text and quoted thread are never
        /// touched, only the signature region is replaced (or inserted above the
        /// quote / at the end when none exists yet). A region that holds something of
        /// the person's own is replaced on a second press only.
        /// </summary>
        private async Task ProcessSelectSignature()
        {
            IReadOnlyList<SignatureInfo> signatures = null;
            string draftText = null;
            string threadText = null;
            string region = null;
            await RunDocumentActionAsync(
                "SelectSignature",
                ready: () =>
                {
                    signatures = ListSignatures();
                    if (signatures.Count > 0)
                        return true;
                    RefreshSignatureAvailability();
                    ShowStatus("No signatures are installed in Outlook.", true);
                    return false;
                },
                read: doc =>
                {
                    region = ComposeDocument.ReadSignatureText(doc);
                    if (region.Length == 0 && WithTheMail(item => UnmarkedDraft.QuoteIsNotTold(doc, item)))
                    {
                        ShowStatus(UnmarkedDraft.NoSignature, true);
                        return false;
                    }
                    if (!MayReplaceSignature(region, signatures))
                        return false;
                    draftText = ComposeDocument.ReadDraftText(doc);
                    threadText = ComposeDocument.ReadThreadText(doc);
                    return true;
                },
                run: async doc =>
                {
                    string recipientsText = GetRecipientSummary();
                    return await RunRequestAsync(async (stop, progress) =>
                    {
                        // One signature installed: the choice is trivial - no AI call.
                        SignatureInfo chosen = signatures[0];
                        if (signatures.Count > 1)
                        {
                            ShowStatus("Selecting the best signature...", false);
                            string answer = await ClaudeService.SelectSignatureAsync(
                                signatures, draftText, threadText, recipientsText, stop, progress);
                            chosen = SignatureAutoChoice.FindNamed(signatures, answer);
                            if (chosen == null)
                            {
                                string shown = TextCut.Start(answer ?? "", AnswerExcerptChars, "...");
                                InvokeOnUI(() =>
                                {
                                    _requestTimer.Stop();
                                    ShowStatus("AI answered \"" + shown + "\", which matches no installed signature.", true);
                                });
                                return false;
                            }
                        }

                        bool applied = false;
                        await WhenOutlookIsFree.RunAsync(
                            InvokeOnUI, MailIsFree, SayTheAnswerWaits,
                            () =>
                            {
                                // From here the status line says how it ended.
                                _requestTimer.Stop();
                                string now = ComposeDocument.ReadSignatureText(doc);
                                if (SignatureAutoChoice.ChangedByPerson(now, region) && !MayReplaceSignature(now, signatures))
                                    return;
                                if (!ApplySignatureToDocument(doc, chosen.PreferredFilePath))
                                    return;

                                // Asked for by the user, but chosen by the AI: a later automatic choice
                                // may still change it, as it may change the one Outlook put in.
                                RememberSignature(doc, chosen.Name);
                                ShowStatus("Applied signature \"" + chosen.Name + "\".", false);
                                applied = true;
                            },
                            stop);
                        return applied;
                    });
                });
        }

        /// <summary>
        /// Whether the signature may go: at once when it is a signature and nothing else, whoever chose it (Q248), else on
        /// a second press. Word takes what is typed right in front of the signature into it, so it can hold a paragraph of
        /// the mail.
        /// </summary>
        private bool MayReplaceSignature(string region, IReadOnlyList<SignatureInfo> signatures)
        {
            // Only a question that can still be read is answered.
            if (!lblStatus.Visible || lblStatus.Text != DraftReplacement.SignatureQuestion)
                _signatureReplacement.Reset();
            bool nothingElse = SignatureAutoChoice.IsNothingButASignature(region, _signatureRegionWhenPut, _signatureNamePut, signatures);
            if (_signatureReplacement.Press(PressedAt, new DraftContent(nothingElse ? null : region, 0, 0)))
                return true;

            ShowStatus(DraftReplacement.SignatureQuestion, true);
            return false;
        }

        /// <summary>
        /// Puts the chosen signature in the signature region, through OutlookAI.Core's
        /// <see cref="ComposeDocument.ApplySignature"/>: the region replaced when there is one, else
        /// inserted above the quoted thread, else at the end, and the marker recreated over it. The
        /// draft and the quoted thread are never modified. It is one step for Ctrl+Z, apart from the text's.
        /// A picture Word inserted as a link to the signature's folder is then embedded, so that the mail
        /// carries it (D47) - what the MCP server's drafts have done since they were written, and what the
        /// pane did not do until the code-sharing refactor's stage S4.
        /// </summary>
        private bool ApplySignatureToDocument(object capturedDoc, string signatureFilePath)
        {
            if (capturedDoc == null)
            {
                ShowStatus(NoMailText, true);
                return false;
            }

            DebugLog("ApplySignature BEFORE", capturedDoc);
            var applied = ComposeDocument.ApplySignatureAsOneStep(capturedDoc, signatureFilePath, out bool partlyChanged);
            DebugLog("ApplySignature AFTER", capturedDoc);

            if (applied.Applied)
                return true;

            DebugLog("ApplySignature failed", extra: applied.Error);
            if (partlyChanged)
                ShowStatus("The signature did not go in as it should (" + applied.Error + "). Check it before you send the mail.", true);
            else if (applied.Error == ComposeDocument.SignatureFileMissing)
                ShowStatus("The signature's file no longer exists.", true);
            else if (applied.Error == "InsertFileAddedNothing")
                ShowStatus("The signature file inserted no content.", true);
            else
                ShowStatus("The signature could not be put in. Click in the text of the mail and try again.", true);
            return false;
        }

        /// <summary>
        /// The installed signatures, name-sorted: OutlookAI.Core's catalog, the one the MCP server
        /// reads. None when the folder cannot be read.
        /// </summary>
        private static IReadOnlyList<SignatureInfo> ListSignatures()
        {
            try
            {
                return SignatureCatalog.ListSignatures();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("ListSignatures: " + ex.Message);
                return new SignatureInfo[0];
            }
        }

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

        // === The AI's own signature choice (Q158, Q162 (b); since Q225, Q226 and Q231 only after the pane wrote) ===

        /// <summary>
        /// After the pane wrote or rewrote the body, and only then (Q225): when the tick box is on and
        /// <see cref="SignatureAutoChoice.Plan"/> leaves it a choice, the AI chooses the draft's signature among
        /// the signatures the sending account can use (<see cref="SignatureSelector.Candidates"/>, the MCP
        /// server's rule), with the draft, the mail being answered and the recipients to judge by, through the
        /// same prompt as "Select the best signature" - and puts it in, replacing the draft's signature, whoever
        /// chose that one (Q248), or adding one where it has none (Q226), also while an administrator's setting
        /// names a default (Q231). A signature a person changed since the pane last put one in, or since this
        /// action began, is never replaced, checked again after the AI answered; and the AI's choice is not put
        /// in over itself. Nothing here runs as a mail opens, as a person edits it, or as it is sent. Never shown
        /// as an error: nobody asked for it.
        /// </summary>
        /// <param name="regionAtActionStart">The signature region's text when this action read the draft.</param>
        /// <param name="said">What the pane said of the text it wrote, which has to stay readable.</param>
        private async Task ChooseSignatureAutomaticallyAsync(string regionAtActionStart, string said)
        {
            if (_disposed || IsDisposed || _autoSignatureBusy || !ClaudeService.AutoChooseSignature)
                return;

            // What a person's change is told by: the signature this pane last put in, else the draft's as this
            // action began - which may be one a person picked by hand before the pane was first used.
            string before = _signatureRegionWhenPut ?? regionAtActionStart;
            _autoSignatureBusy = true;
            try
            {
                IReadOnlyList<SignatureInfo> candidates;
                string draftText;
                string threadText;
                object doc = GetWordDocument();
                if (doc == null)
                    return;
                try
                {
                    string region = ComposeDocument.ReadSignatureText(doc);
                    SignatureCandidates available = ReadSignatureCandidates();
                    if (available == null)
                        return;
                    SignatureAutoChoicePlan plan = SignatureAutoChoice.Plan(
                        true, available, region.Length > 0, !SignatureAutoChoice.MayBeReplaced(region, before, _signatureNamePut, available.Usable));
                    DebugLog("Automatic signature: " + plan.Outcome);
                    if (plan.Outcome != SignatureAutoChoiceOutcome.Choose)
                        return;
                    candidates = plan.Candidates;
                    draftText = ComposeDocument.ReadDraftText(doc);
                    threadText = ComposeDocument.ReadThreadText(doc);
                }
                finally
                {
                    ThisAddIn.ReleaseCom(doc);
                }

                // One signature to add to a draft that has none needs no choice, but it is put in like a chosen one, under
                // Stop: a reply that goes away takes what is on its way to it along.
                string recipientsText = GetRecipientSummary();
                await RunRequestAsync(async (stop, progress) =>
                {
                    SignatureInfo chosen = candidates[0];
                    if (candidates.Count > 1)
                    {
                        string answer = await ClaudeService.SelectSignatureAsync(
                            candidates, draftText, threadText, recipientsText, stop, progress);
                        chosen = SignatureAutoChoice.FindNamed(candidates, answer);
                        DebugLog("Automatic signature, the AI answered", extra: chosen == null ? "nothing on the list" : chosen.Name);
                    }

                    // It waits without a word: "Done!" stands there for the text, and nobody asked for this.
                    return chosen != null && await WhenOutlookIsFree.RunAsync(
                        InvokeOnUI, MailIsFree, () => { }, () => PutAutomaticSignature(chosen, before, candidates, said), stop);
                }, showsProgress: false);
            }
            catch (OperationCanceledException)
            {
                if (_stoppedByPerson)
                    InvokeOnUI(() => ShowStatus("Stopped. The text is in your draft; its signature is unchanged.", false));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Automatic signature: " + ex.Message);
            }
            finally
            {
                _autoSignatureBusy = false;
            }
        }

        /// <summary>
        /// Puts the automatic choice in. A person may have changed the signature while the AI chose: theirs stays. And a
        /// signature that is the AI's choice already is not put in over itself.
        /// </summary>
        private void PutAutomaticSignature(
            SignatureInfo chosen, string before, IReadOnlyList<SignatureInfo> candidates, string said)
        {
            object doc = GetWordDocument();
            if (doc == null)
                return;
            try
            {
                string region = ComposeDocument.ReadSignatureText(doc);
                if (!SignatureAutoChoice.GoesIn(chosen, region, before, _signatureNamePut, candidates))
                    return;
                if (ApplySignatureToDocument(doc, chosen.PreferredFilePath))
                {
                    RememberSignature(doc, chosen.Name);
                    ShowStatus(DraftAnswer.WithSignature(said, chosen.Name), false);
                }
            }
            finally
            {
                ThisAddIn.ReleaseCom(doc);
            }
        }

        /// <summary>What the signature region holds now that this pane put <paramref name="name"/> there.</summary>
        private void RememberSignature(object doc, string name)
        {
            try
            {
                _signatureRegionWhenPut = ComposeDocument.ReadSignatureText(doc);
                _signatureNamePut = name;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                _signatureRegionWhenPut = null;
                _signatureNamePut = null;
            }
        }

        /// <summary>
        /// The signatures the draft's sending account can use and the policy limits -
        /// <see cref="SignatureSelector.Candidates"/>, the rule the MCP server's drafts use. Null when
        /// they cannot be read.
        /// </summary>
        private SignatureCandidates ReadSignatureCandidates()
        {
            object item = null;
            object account = null;
            try
            {
                item = GetCurrentMailItem();
                SignatureSendingAccount sending = null;
                if (item != null)
                {
                    try
                    {
                        account = ((dynamic)item).SendUsingAccount;
                        if (account != null)
                            sending = new SignatureSendingAccount(
                                (string)((dynamic)account).SmtpAddress, (string)((dynamic)account).DisplayName);
                    }
                    catch (Exception ex) when (ComObjects.IsCallFailure(ex)) { }
                }

                return SignatureSelector.Candidates(SignatureEnvironment.ReadCurrent(), sending);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Signature candidates: " + ex.Message);
                return null;
            }
            finally
            {
                ThisAddIn.ReleaseCom(account);
                ThisAddIn.ReleaseCom(item);
            }
        }

        /// <summary>
        /// The mail's recipients for the AI, one "Name &lt;address&gt;" a line, through OutlookAI.Core's
        /// <see cref="MailRecipients"/>: an Exchange recipient's SMTP address where Outlook knows it,
        /// not the X.500 address the pane read until the code-sharing refactor's stage S4.
        /// </summary>
        private string GetRecipientSummary()
        {
            object item = null;
            try
            {
                item = GetCurrentMailItem();
                if (item == null) return "";

                var sb = new StringBuilder();
                foreach (var recipient in MailRecipients.Read(item))
                {
                    string name = recipient.Name;
                    string address = recipient.Address;
                    if (string.IsNullOrWhiteSpace(name) && string.IsNullOrWhiteSpace(address))
                        continue;

                    if (sb.Length > 0) sb.AppendLine();
                    sb.Append(name ?? "");
                    if (!string.IsNullOrWhiteSpace(address) && !string.Equals(address, name, StringComparison.OrdinalIgnoreCase))
                        sb.Append(" <").Append(address).Append(">");
                }

                return sb.ToString();
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return "";
            }
            finally
            {
                ThisAddIn.ReleaseCom(item);
            }
        }

        // === Core processing ===

        /// <summary>
        /// Runs one edit. <paramref name="actionLabel"/> is the resolved instruction, whatever it
        /// came from - a quick button's stored prompt, or what the user typed wrapped by
        /// <see cref="DraftPrompt.LabelFor"/> - and the SAME string is what the edit
        /// history records, so a prompt edited later cannot rewrite what a past turn asked for.
        /// With <paramref name="selectionOnly"/> the answer takes the place of the selected text and nothing
        /// else in the mail changes, its signature neither. An edit gives Claude the pictures and attachments of the draft
        /// too, unless the person switched that off; a new email starts from nothing.
        /// </summary>
        private async Task ProcessAction(string actionLabel, bool selectionOnly = false)
        {
            DraftSelection selection = null;
            DraftSession session = null;
            bool freshDraft = false;
            bool withFiles = false;
            DraftRound first = null;
            string said = null;
            bool bodyWritten = await RunDocumentActionAsync(
                "ProcessAction(" + actionLabel + ")",
                ready: () =>
                {
                    // Consume the one-shot "fresh draft" signal exactly once per invocation, up
                    // front, so an early return or read error can't leave it set and then silently
                    // blank the draft on the next unrelated action.
                    freshDraft = _freshDraft;
                    _freshDraft = false;
                    withFiles = !freshDraft && ClaudeService.GiveDraftFiles;
                    session = _session ?? (_session = ClaudeService.NewSession());
                    _requestNotice = null;
                    ShowStatus("Processing...", false);
                    return true;
                },
                read: doc =>
                {
                    if (selectionOnly)
                    {
                        selection = DraftSelection.Take(doc, out string refusal);
                        if (selection == null)
                        {
                            ShowStatus(refusal, true);
                            return false;
                        }
                    }

                    // A selection is the person's own choice of what may change; the whole draft is not.
                    if (selection == null && WithTheMail(item => UnmarkedDraft.QuoteIsNotTold(doc, item)))
                    {
                        ShowStatus(UnmarkedDraft.NoNewText, true);
                        return false;
                    }

                    string whyNot = selection == null ? ComposeDocument.WhyNoAnswerGoesIn(doc, startsOver: freshDraft) : null;
                    if (whyNot != null)
                    {
                        // Said now, and not after the minutes an answer takes.
                        ShowStatus(DraftWriteReport.Nothing.Explain(whyNot), true);
                        return false;
                    }

                    // With its pictures and attachments it takes longer, and is read under the running clock and Stop.
                    if (!withFiles)
                        first = DraftRound.First(ReadDraftVersion(doc, selection, null), startsOver: freshDraft);
                    return true;
                },
                // One request to the person, however many calls it takes: one Stop, one running time. The answer goes in
                // when nobody touched the draft while it was made; else the AI gets the draft as it stands and what
                // changed (question 264).
                run: doc => RunRequestAsync(async (stop, progress) =>
                {
                    Func<DraftVersion> read = () =>
                    {
                        selection?.ReadAgain(doc);
                        return ReadDraftVersion(doc, selection, withFiles ? session : null);
                    };
                    if (first == null)
                    {
                        progress(ClaudeProgressText.Reads);
                        DraftVersion draft = await DraftSession.ReadAsync(
                            InvokeOnUI, MailIsFree, () => WithTheMail(item => session.ReadFilesAhead(doc, item)), read, stop);
                        if (draft == null)
                            return false;
                        first = DraftRound.First(draft, startsOver: false);
                    }

                    return await DraftRound.RunAsync(
                        first,
                        ask: round => AskForDraftAsync(session, actionLabel, round, stop, progress),
                        onOutlooksThread: InvokeOnUI,
                        isFree: MailIsFree,
                        waits: SayTheAnswerWaits,
                        read: read,
                        put: (round, answer) => PutAnswerIntoDraft(session, doc, actionLabel, round, answer, selection, out said),
                        stop);
                }));

            selection?.Dispose();
            if (bodyWritten && !selectionOnly)
                await ChooseSignatureAutomaticallyAsync(first.Draft.Signature, said);
        }

        /// <summary>
        /// What a request is given from the draft, read fresh for every call. Caching the signature and the thread
        /// across the pane's lifetime sent stale context to the AI when Outlook reused an inspector window for a
        /// different mail item. A selection is read again too: what is typed in it meanwhile is a change like another.
        /// </summary>
        /// <param name="filesFor">The session whose request gets the pictures and attachments as well; null for none.</param>
        private DraftVersion ReadDraftVersion(object doc, DraftSelection selection, DraftSession filesFor)
        {
            return new DraftVersion(
                ComposeDocument.ReadDraftText(doc),
                ComposeDocument.ReadSignatureText(doc),
                filesFor == null ? ComposeDocument.ReadThreadText(doc) : filesFor.ReadThread(doc),
                selection?.Text,
                filesFor == null ? null : WithTheMail(item => filesFor.ReadFiles(doc, item)),
                selection == null ? WithTheMail(item => item == null ? null : _title.Read(MailTitle.Read(item, MailWindow))) : null);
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

        /// <summary>One call of an edit's request, with what the pane says while it runs.</summary>
        private async Task<string> AskForDraftAsync(
            DraftSession session, string actionLabel, DraftRound round, CancellationToken stop, Action<string> progress)
        {
            _incorporating = round.PreviousAnswer != null;
            _requestDetail = null;
            _requestFiles = null;
            ShowProgress();
            _requestTimer.Start();
            DebugLog("Sending to Claude", extra:
                $"draftText ({round.Draft.Text.Length} chars), sigText ({round.Draft.Signature.Length} chars), "
                + $"threadText ({round.Draft.Thread.Length} chars), {round.Changes.Count} change(s) since the last call");

            ClaudeRun run = await ClaudeService.EditAsync(session, actionLabel, round, stop, progress, files =>
            {
                // Said before they go, and it stays in the line while Claude works.
                _requestFiles = files;
                InvokeOnUI(ShowProgress);
            });
            _requestNotice = run.FileNotice ?? _requestNotice;
            string result = run.Answer.Text;

            DebugLog("Claude returned", extra: $"result ({result.Length} chars): {TextCut.Start(result, DebugTextExcerptChars, "...")}");
            return result;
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

        private void SayTheAnswerWaits()
        {
            _requestTimer.Stop();
            ShowStatus(ClaudeProgressText.WaitsForOutlook, false);
        }

        /// <summary>
        /// The one place an edit's answer goes into the draft: the text, the turn the next request is told about, and
        /// the pane's word that it is done. On the UI thread, in one go with the look that the draft is still the one
        /// the answer was made for; false, having said why, when the text did not go in.
        /// </summary>
        private bool PutAnswerIntoDraft(
            DraftSession session, object doc, string actionLabel, DraftRound round, string answer, DraftSelection selection, out string said)
        {
            // From here the status line says how it ended, and the clock has nothing more to add.
            _requestTimer.Stop();
            if (!WriteAnswerToDocument(answer, doc, actionLabel, round, selection, out said))
                return false;

            session.Edited(actionLabel, round, answer);

            // A model warning the CLI printed on an otherwise successful run: the request DID work,
            // so this is not an error - but it is the one thing a successful reply can be hiding, and
            // ClaudeService only hands it over once per session per distinct warning.
            string modelNotice = ClaudeService.TakeModelNotice();
            if (modelNotice != null)
                said = said.TrimEnd('!', '.') + " - " + modelNotice;
            if (_requestNotice != null)
                said += " " + _requestNotice;
            ShowStatus(said, false);
            return true;
        }

        /// <summary>
        /// The scaffold the pane's AI actions - the three edits and "Select the best signature" - run
        /// in, each of which wrote it out for itself until the code-sharing refactor's A12: one action
        /// at a time, a click while one runs doing nothing, and the pane's controls off while it runs;
        /// <paramref name="ready"/> first, before the compose document is asked for; the document read
        /// by <paramref name="read"/> on the UI thread before the request goes out, and held across it,
        /// so the answer goes into the document that was read; <paramref name="run"/> asks, and puts the
        /// answer in that document on the UI thread; a failure shown in the status
        /// line; and, whatever happened, the document released and the controls back on. Any step
        /// stops the action by returning false, having said why. True when the answer was
        /// applied.
        /// </summary>
        private async Task<bool> RunDocumentActionAsync(
            string name, Func<bool> ready, Func<object, bool> read, Func<object, Task<bool>> run)
        {
            if (_isProcessing) return false;
            ResetDraftQuestion();
            _isProcessing = true;
            object preAsyncDoc = null;
            bool applied = false;
            _pressed = ContainsFocus ? ActiveControl : null;
            _beganAt = PressedAt;
            try
            {
                SetUIEnabled(false);
                if (!ready())
                    return false;

                object doc = null;
                try
                {
                    doc = GetWordDocument();
                    if (doc == null)
                    {
                        ShowStatus(NoMailText, true);
                        return false;
                    }

                    DebugLog(name + " BEFORE read", doc);
                    if (!read(doc))
                        return false;
                    preAsyncDoc = doc;
                    doc = null;
                }
                finally
                {
                    ThisAddIn.ReleaseCom(doc);
                }

                applied = await run(preAsyncDoc);
            }
            catch (OperationCanceledException ex)
            {
                // Stopped because the draft closed or another mail came: this pane has nobody to tell.
                if (_stoppedByPerson)
                    InvokeOnUI(() => ShowStatus(ex.Message, false));
            }
            catch (Exception ex)
            {
                InvokeOnUI(() =>
                {
                    string msg = ex.InnerException != null ? ex.InnerException.Message : ex.Message;
                    ShowStatus(msg, true);
                });
            }
            finally
            {
                // Always release the captured doc and clear the processing/UI state,
                // even if the pane was disposed during the await (so the UI can never
                // latch permanently disabled with _isProcessing stuck true).
                ThisAddIn.ReleaseCom(preAsyncDoc);
                _isProcessing = false;
                if (!_disposed && !IsDisposed)
                {
                    SetUIEnabled(true);
                    _pressed?.Focus();
                    ScrollControlIntoView(lblStatus);
                }
                _pressed = null;
            }

            return applied;
        }

        // === The running request: its clock, its Stop, its end ===

        /// <summary>
        /// Runs one request with the Stop button and the running time on, whatever number of calls it makes. The signature
        /// choice that follows a body the pane wrote has no line of its own to show the time on, and stays under Stop all
        /// the same.
        /// </summary>
        private async Task<T> RunRequestAsync<T>(
            Func<CancellationToken, Action<string>, Task<T>> request, bool showsProgress = true)
        {
            StopRequest();
            var stop = new CancellationTokenSource();
            _stop = stop;
            _stoppedByPerson = false;
            _incorporating = false;
            _requestDetail = null;
            _requestFiles = null;
            _requestClock.Restart();
            btnStop.Visible = true;
            btnStop.Enabled = true;
            if (showsProgress)
            {
                if (_pressed != null)
                    btnStop.Focus();
                ShowProgress();
                _requestTimer.Start();
            }

            try
            {
                return await request(stop.Token, detail => _requestDetail = detail);
            }
            finally
            {
                InvokeOnUI(() =>
                {
                    if (_stop != stop)
                        return;
                    _stop = null;
                    _requestTimer.Stop();
                    // The person went on in the mail meanwhile, and the keyboard stays there.
                    if (!btnStop.Focused && !_stoppedByPerson)
                        _pressed = null;
                    btnStop.Visible = false;
                });
                stop.Dispose();
            }
        }

        private void ShowProgress()
        {
            // A request that is being ended has nothing more to say: the mail in the pane may be another one by now.
            if (_stop != null && !_stop.IsCancellationRequested && !_disposed && !IsDisposed)
                ShowStatus(ClaudeProgressText.Working(_requestClock.Elapsed, _requestDetail, _incorporating, _requestFiles), false, spoken: false);
        }

        /// <summary>
        /// Ends the request that runs, if one does. It only says so: the process is ended on the request's own thread,
        /// so Outlook's never waits.
        /// </summary>
        internal void StopRequest()
        {
            CancellationTokenSource stop = _stop;
            if (stop == null)
                return;
            try { stop.Cancel(); }
            catch (ObjectDisposedException) { }
        }

        /// <summary>
        /// Ends what runs because its reply left the reading pane. True when that was a request whose answer now goes
        /// nowhere; the choice of a signature for an answer that is in the reply already is none.
        /// </summary>
        internal bool EndRequestWithItsReply()
        {
            bool ran = _isProcessing && _stop != null && !_stop.IsCancellationRequested;
            StopRequest();
            EndSession();
            return ran;
        }

        /// <summary>
        /// Ends the conversation about this draft, and the request it is at. It returns at once; the next request begins a
        /// new one, which is told and given everything.
        /// </summary>
        private void EndSession()
        {
            _session?.Dispose();
            _session = null;
        }

        /// <summary>Tells the person what became of it (<see cref="RequestLeftBehind"/>).</summary>
        internal void SayTheRequestLeft()
        {
            if (!_disposed && !IsDisposed)
                ShowStatus(ClaudeProgressText.LeftWithItsReply, true);
        }

        private void btnStop_Click(object sender, EventArgs e)
        {
            // The second click of a double click on the button that began it: in a low window the pane scrolls to Stop, which
            // can come to stand under the pointer.
            if (PressedAt - _beganAt <= TimeSpan.FromMilliseconds(SystemInformation.DoubleClickTime))
                return;
            btnStop.Enabled = false;
            _stoppedByPerson = true;
            _requestTimer.Stop();
            ShowStatus("Stopping...", false);
            StopRequest();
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

        /// <summary>
        /// Puts the AI's answer in the draft through OutlookAI.Core: in place of <paramref name="selection"/>
        /// (<see cref="DraftSelection.Replace"/>), or without one in place of the whole draft region
        /// (<see cref="ComposeDocument.WriteDraftText"/>) - the region before the signature or the quoted
        /// thread, or the whole document when there is neither. Pictures, tables and other objects stay
        /// unless the answer takes one out (<see cref="DraftAnswer"/>), which <paramref name="done"/> then
        /// says, and only what differs from the draft is written. A new draft starts over: it takes the
        /// place of all that was there when its button was pressed. The answer's bold, italics, links and
        /// lists become Outlook's. One step for Ctrl+Z, and a write that fails is taken back. One paragraph
        /// a line, as the pane has always written; the MCP server writes soft line breaks instead.
        /// The title the answer names goes in after the text (<see cref="DraftTitleMemory.Put"/>), and an answer that
        /// is a title alone leaves the text as it is.
        /// </summary>
        private bool WriteAnswerToDocument(
            string answer, object doc, string request, DraftRound round, DraftSelection selection, out string done)
        {
            done = null;
            try
            {
                DraftAnswer read = round.StartsOver
                    ? DraftAnswer.ReadNew(answer, sent: round.Draft.Text, request)
                    : DraftAnswer.Read(answer, sent: round.Draft.Selected ?? round.Draft.Text, request);
                if (read.IsTitleAlone)
                {
                    if (round.StartsOver)
                    {
                        ShowStatus("The AI wrote a title and no text. Your draft is as it was; try again.", true);
                        return false;
                    }

                    done = read.Done(DraftWriteReport.TextStays, PutTitle(round.Draft.Title, read.Title));
                    return true;
                }

                DebugLog("WriteDraft BEFORE", doc);
                DraftWriteReport report;
                var written = selection != null
                    ? selection.Replace(doc, read.Text, read.Options, out report)
                    : ComposeDocument.WriteDraftText(
                        doc, read.Text, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true, read.Options, out report);
                DebugLog("WriteDraft AFTER", doc);
                if (written.Item1)
                {
                    done = read.Done(report, PutTitle(round.Draft.Title, read.Title));
                    return true;
                }

                Debug.WriteLine("WriteAnswerToDocument: " + written.Item2);
                ShowStatus(report.Explain(written.Item2), true);
                return false;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex) || ex is InvalidOperationException)
            {
                Debug.WriteLine("WriteAnswerToDocument error: " + ex.Message);
                ShowStatus("Could not update email: " + ex.Message, true);
                return false;
            }
        }

        /// <summary>
        /// Gives the mail the title <paramref name="named"/> in an answer to a request that was given
        /// <paramref name="given"/>, and returns what the pane says of it; null when the title stays, and for a request about
        /// a selection, which is given none.
        /// </summary>
        private string PutTitle(DraftTitle given, string named) =>
            given == null ? null : WithTheMail(item => item == null ? null : _title.Put(item, given, named, MailWindow));

        // === UI helpers ===

        /// <summary>
        /// Tips for the fixed controls. The quick buttons get theirs in
        /// <see cref="RebuildQuickActions"/> instead, straight from the prompt each one sends -
        /// the six that used to be listed here were a second copy of that wording, and a copy is
        /// exactly what cannot survive the prompts becoming editable.
        /// </summary>
        private void SetupTooltips()
        {
            // A quick button's tip is its whole prompt, which takes longer to read than the five seconds a tip stands by
            // itself: the longest Windows takes.
            _toolTip = new ToolTip { AutoPopDelay = short.MaxValue };
            _toolTip.SetToolTip(btnDraft, "Draft a new email from scratch based on your instruction, with a title when it has none.\nIt replaces the draft. When there is something in it, you are asked to press again.");
            _toolTip.SetToolTip(btnStop, "Stop this request. Your draft stays as you have it.");
            _toolTip.SetToolTip(btnEditDraft, "Edit the current draft based on your instruction.\nClaude is told what you asked for before in this mail.");
            _toolTip.SetToolTip(btnEditSelection, "Edit only the selected text based on your instruction.\nLeaves the rest of the draft unchanged.");
            _toolTip.SetToolTip(btnSelectSignature, "Let the AI pick the best of your installed signatures for this email\n(matching the language of the draft, thread, and recipients) and apply it.\nYour draft text and the quoted thread stay untouched. When the signature holds\nsomething of your own, you are asked to press again.");
            // The interval is asked for, never restated: it used to be spelled out here in
            // English, on screen, where changing PollInterval would have left it lying. The
            // trailing clause is there for the same reason - the automatic check now slows down
            // while it keeps failing (UpdatePollSchedule), so a flat "every 10 minutes" would be
            // untrue on exactly the machine whose user is reading this tooltip.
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
            // ThemeService may raise this on a non-UI (SystemEvents) thread. Fire-and-forget
            // marshal via BeginInvoke so a busy UI thread can't stall the SystemEvents thread.
            UiThread.Post(this, _disposed, ApplyTheme);
        }

        private void ApplyTheme()
        {
            // Two-way: apply the current ThemeService palette (dark or light) so the pane
            // tracks a runtime theme switch. The Designer binds BackColor/lblVersion
            // to ThemeService once at construction, so they must be re-applied here too.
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
        /// Locks the pane down for the duration of a request. Found by walking the tree rather
        /// than by naming fields: the quick buttons are not fields any more, and a named list
        /// would leave every one of them clickable during a request - where the _isProcessing gate
        /// then drops the second click silently, with no status line to say why nothing happened.
        /// The update links are deliberately not in scope; a check for updates is unrelated to a
        /// draft being rewritten.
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
        /// Lets the click through with which a person comes to the pane from another program. Office answers for the pane that
        /// such a click only brings the window to the front, so the button that was clicked did nothing (measured
        /// 2026-12-29). Every control in the pane is asked through this one.
        /// </summary>
        protected override void WndProc(ref Message m)
        {
            base.WndProc(ref m);
            if (m.Msg == WM_MOUSEACTIVATE && m.Result == MA_ACTIVATEANDEAT)
                m.Result = MA_ACTIVATE;
        }

        /// <summary>
        /// The pane stays as it is while a button of the mouse is down. Windows Forms scrolls to what gets the keyboard, with
        /// room to spare around it, so in a low window the press took the button from under the pointer, and the click with it
        /// (measured 2026-12-29).
        /// </summary>
        protected override Point ScrollToControl(Control activeControl)
        {
            return MouseButtons == MouseButtons.None ? base.ScrollToControl(activeControl) : DisplayRectangle.Location;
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
            // Static event, so this is not optional: left hooked, it roots this pane - and the
            // compose window behind it - for the life of the Outlook process, once per window
            // ever opened.
            PromptStore.Changed -= OnPromptsChanged;
            // Static for the same reason and with the same consequence: one pane per compose
            // window, and a pane left subscribed is a pane that never goes away.
            UpdateService.StateChanged -= OnUpdateStateChanged;
            this.FontChanged -= AITaskPane_FontChanged;
            _versionTimer?.Stop();
            _versionTimer?.Dispose();
            _toolTip?.Dispose();
            // Shared by every quick button, so it outlives each individual button and is the
            // pane's to dispose. The buttons themselves go with the control tree.
            _quickButtonFont?.Dispose();
            _quickButtonFont = null;
            var inspector = _owningInspector;
            _owningInspector = null;
            _owningExplorer = null;
            ThisAddIn.ReleaseCom(inspector);
        }
    }
}
