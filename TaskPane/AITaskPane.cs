using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Drawing;
using System.Runtime.InteropServices;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;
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

        private readonly bool _isInlineResponse;
        private Outlook.Inspector _owningInspector;
        private readonly System.Windows.Forms.Timer _versionTimer;

        /// <summary>Ends the request that runs, or null while none does. Only the UI thread sets it.</summary>
        private CancellationTokenSource _stop;

        /// <summary>Whether the last request ended because the person pressed Stop.</summary>
        private bool _stoppedByPerson;

        /// <summary>
        /// How long the running request has been going, what Claude Code last said it was doing, and whether it is
        /// asked again because the person went on working in the draft.
        /// </summary>
        private readonly Stopwatch _requestClock = new Stopwatch();
        private volatile string _requestDetail;
        private bool _incorporating;
        private readonly System.Windows.Forms.Timer _requestTimer;

        /// <summary>"Draft new email" on a draft that holds something asks first; the timer takes the question back.</summary>
        private readonly DraftReplacement _draftReplacement = new DraftReplacement();
        private readonly Stopwatch _draftClock = Stopwatch.StartNew();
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
        /// Guards <see cref="LayoutPane"/> against itself. It resizes the very group whose
        /// SizeChanged brings it back, so without this the first pass would recurse.
        /// </summary>
        private bool _layingOut;

        /// <summary>Set when a pass was re-entered, meaning its own result changed its input.</summary>
        private bool _layoutDirty;

        /// <summary>Quick-action group width the last layout pass worked from.</summary>
        private int _layoutWidth = -1;

        // Iterative editing state
        private readonly List<EditTurn> _editHistory = new List<EditTurn>();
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

        public AITaskPane(bool isInlineResponse = false, Outlook.Inspector inspector = null)
        {
            _isInlineResponse = isInlineResponse;
            _owningInspector = inspector;
            InitializeComponent();
            // Order matters twice over: the quick buttons ask _toolTip for their tip as they are
            // built, so SetupTooltips comes first, and ApplyTheme has to see the buttons that
            // RebuildQuickActions created or the pane opens with unthemed buttons in dark mode.
            SetupTooltips();
            RebuildQuickActions();
            ApplyTheme();
            ThemeService.ThemeChanged += OnThemeChanged;
            PromptStore.Changed += OnPromptsChanged;
            // A width change reaches the buttons only through here: the group is anchored, so
            // widening the pane widens it, and how many buttons fit on a row follows from that.
            grpQuickActions.SizeChanged += grpQuickActions_SizeChanged;
            this.FontChanged += AITaskPane_FontChanged;
            RefreshSignatureAvailability();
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
                lblVersion.Click -= lblVersion_Click;
                lblVersion.Click += (s, ev) =>
                {
                    if (_debugLog.Length > 0)
                        Clipboard.SetText(_debugLog.ToString());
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
                            text = Excerpt(text, DebugBookmarkExcerptChars);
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
                    draft = Excerpt(draft, DebugTextExcerptChars);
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
                MessageBox.Show(error, "Update Error", MessageBoxButtons.OK, MessageBoxIcon.Warning);
        }

        public void ResetForNewEmail()
        {
            // The request belongs to the mail before this one.
            StopRequest();
            ResetDraftQuestion();
            txtPrompt.Text = "";
            lblStatus.Visible = false;
            _editHistory.Clear();
            _freshDraft = false;
            RefreshSignatureAvailability();
            // Another mail: what the pane put in the last one says nothing about this one.
            _signatureRegionWhenPut = null;
            _signatureNamePut = null;
        }

        /// <summary>
        /// The signature button is enabled only while at least one signature is
        /// installed (cheap directory listing; re-checked when the pane is reused).
        /// </summary>
        private void RefreshSignatureAvailability()
        {
            _signaturesAvailable = ListSignatures().Count > 0;
            btnSelectSignature.Enabled = _signaturesAvailable && !_isProcessing;
        }

        // === Quick actions: built from the store, laid out by measurement ===

        // The design-time units the layout is written in, at the 96 DPI / default-font baseline
        // the Designer's own literals assume. LayoutPane scales them by UiScale, because nothing
        // computed at runtime goes through the AutoScaleMode.Font pass the Designer's do.
        private const int PaneMargin = 10;             // pane and group inner left margin
        private const int GroupTopInset = 22;          // first row, clear of the group caption
        private const int QuickActionsDesignTop = 40;  // the group's own Y, set in the Designer
        private const int GroupBottomInset = 8;        // below a group's last control
        private const int ControlGap = 5;              // between neighbours, and between groups
        private const int MinQuickButtonWidth = 70;    // narrowest quick button; sets the columns
        private const int MinQuickButtonHeight = 28;
        private const int QuickButtonPadding = 10;     // button chrome around its caption

        /// <summary>
        /// This control's design width, the same number <c>AITaskPane.Designer.cs</c> assigns
        /// to <c>this.Size</c>. Named on both sides so the pane's own width and the width the
        /// host is asked for cannot drift apart.
        /// </summary>
        internal const int DesignWidth = 260;

        /// <summary>
        /// What the CustomTaskPane adds around this control: its border and the docked pane's
        /// own chrome. Measured once against the shipped 280-wide pane at 96 DPI.
        /// </summary>
        private const int TaskPaneChromeWidth = 20;

        /// <summary>Measuring a caption the way a Button paints it: wrapped, not clipped.</summary>
        private const TextFormatFlags QuickButtonMeasureFlags = TextFormatFlags.WordBreak;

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
            flowQuickActions.SuspendLayout();
            try
            {
                var stale = new List<Control>();
                foreach (Control ctrl in flowQuickActions.Controls)
                    stale.Add(ctrl);
                flowQuickActions.Controls.Clear();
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
                    btn.Font = _quickButtonFont;
                    btn.Text = button.Name;
                    // The instruction, and also the label this turn goes into the edit history
                    // under - one string, so what was sent and what is recorded cannot diverge.
                    btn.Tag = button.Prompt;
                    btn.TabIndex = tabIndex++;
                    btn.UseVisualStyleBackColor = true;
                    btn.Click += QuickAction_Click;
                    flowQuickActions.Controls.Add(btn);
                    // The tip IS the prompt. It used to be a second hand-written copy of the same
                    // wording, which could only ever drift once the prompt became editable.
                    if (_toolTip != null)
                        _toolTip.SetToolTip(btn, button.Prompt);
                }
            }
            finally
            {
                flowQuickActions.ResumeLayout(false);
            }

            // New buttons start with the Designer's light-mode look, so they need the current
            // palette before they are ever painted.
            ApplyThemeToButtons(grpQuickActions);
            LayoutPane();
            if (_isProcessing)
                SetUIEnabled(false);
        }

        /// <summary>
        /// Sizes the quick-action group to the buttons it holds and slides everything below it
        /// down to match. Nothing here is a literal position: the group's height falls out of how
        /// many rows the buttons wrapped onto, and grpInstruction and lblStatus are placed from
        /// that measured bottom. The old fixed geometry clipped a seventh button and overlapped
        /// anything taller than the two rows it was drawn for.
        ///
        /// For the six shipped buttons this reproduces the previous layout exactly (group 122 tall,
        /// instruction at y=167, status at y=342), which is the check that the constants above are
        /// the same ones the literals encoded.
        /// </summary>
        private void LayoutPane()
        {
            if (_layingOut)
            {
                // Re-entered from inside a pass. Do not lay out on top of a half-finished pass;
                // note that the width moved and let the driver below run another one.
                _layoutDirty = true;
                return;
            }

            _layingOut = true;
            try
            {
                // A pass can invalidate its own input: making the group taller can push the pane
                // past its height, and the scrollbar that then appears takes its own width off the client
                // width, which narrows this anchored group and changes how many buttons fit a row.
                // That arrives re-entrantly, so it is recorded rather than acted on, and answered
                // by running again. Capped, because a scrollbar that is needed at one width and
                // not at the other would otherwise alternate forever.
                for (int pass = 0; pass < 4; pass++)
                {
                    _layoutDirty = false;
                    LayoutQuickActions();
                    if (!_layoutDirty)
                        break;
                }
            }
            finally
            {
                _layingOut = false;
                _layoutDirty = false;
            }
        }

        private void LayoutQuickActions()
        {
            float scale = UiScale;
            int pad = Scaled(PaneMargin, scale);
            int gap = Scaled(ControlGap, scale);
            int minWidth = Scaled(MinQuickButtonWidth, scale);

            // Recorded so grpQuickActions_SizeChanged can tell this group being resized BY this
            // method - its height, which changes nothing here - from it being resized by anything
            // else, which means its width, which changes everything.
            _layoutWidth = grpQuickActions.ClientSize.Width;

            int inner = _layoutWidth - 2 * pad;
            if (inner < minWidth)
                inner = minWidth;

            // The panel is one gap wider than the content it holds. Every button carries a right
            // margin to space it from its neighbour, and FlowLayoutPanel counts that margin when
            // deciding where to wrap - so a panel exactly `inner` wide would fit one button fewer
            // per row than there is room for. The extra width is margin, so nothing draws in it.
            int panelWidth = inner + gap;
            flowQuickActions.SuspendLayout();
            try
            {
                SizeQuickButtons(inner, gap, minWidth, scale);
                flowQuickActions.Location = new Point(pad, Scaled(GroupTopInset, scale));
                // Asking the layout engine for the height at a known width rather than letting
                // AutoSize find it: this answers now, with no dependency on when the next layout
                // pass happens to run.
                flowQuickActions.Size = new Size(
                    panelWidth,
                    flowQuickActions.GetPreferredSize(new Size(panelWidth, 0)).Height);
            }
            finally
            {
                flowQuickActions.ResumeLayout(true);
            }

            // No gap added here: the bottom margin of the last button row is already in the panel's
            // height, and with no buttons at all there is nothing to space away from.
            btnSelectSignature.Location = new Point(pad, flowQuickActions.Bottom);
            btnSelectSignature.Width = inner;
            grpQuickActions.Height = btnSelectSignature.Bottom + Scaled(GroupBottomInset, scale);

            grpInstruction.Location = new Point(pad, grpQuickActions.Bottom + gap);
            lblStatus.Location = new Point(pad, grpInstruction.Bottom + gap);
            btnStop.Location = new Point(pad, lblStatus.Bottom + gap);
        }

        /// <summary>
        /// Widths and one shared height for the current buttons. Widths snap to a column grid so
        /// rows pack evenly: a short caption gets one column (the same 70px the six shipped
        /// buttons always had), and a caption too long for that spans two or three rather than
        /// being cut off. The height is the tallest caption's wrapped height, applied to all of
        /// them, so no row comes out ragged.
        /// </summary>
        private void SizeQuickButtons(int inner, int gap, int minWidth, float scale)
        {
            int columns = (inner + gap) / (minWidth + gap);
            if (columns < 1)
                columns = 1;
            int columnWidth = (inner - (columns - 1) * gap) / columns;
            if (columnWidth < 1)
                columnWidth = 1;

            int chrome = Scaled(QuickButtonPadding, scale);
            var margin = new Padding(0, 0, gap, gap);
            int height = Scaled(MinQuickButtonHeight, scale);

            foreach (Control ctrl in flowQuickActions.Controls)
            {
                var btn = ctrl as Button;
                if (btn == null)
                    continue;

                Size needed = MeasureCaption(btn, Math.Max(1, inner - chrome));
                int columnsUsed = 1;
                while (columnsUsed < columns &&
                       needed.Width > SpanWidth(columnsUsed, columnWidth, gap) - chrome)
                    columnsUsed++;

                btn.Margin = margin;
                // The span is the ceiling, not the width. A caption that overflows one column by a
                // few pixels - which is what a display-scaled font does to a caption sized for 96
                // DPI - gets those pixels rather than a whole extra column it would not fill.
                btn.Width = Math.Min(
                    SpanWidth(columnsUsed, columnWidth, gap),
                    Math.Max(columnWidth, needed.Width + chrome));

                // Re-measure at the width it actually got: a caption that wrapped onto a second
                // line there needs a taller button, and a name at the store's MaxButtonNameLength cap
                // does exactly that.
                int wrapped = MeasureCaption(btn, Math.Max(1, btn.Width - chrome)).Height + chrome;
                if (wrapped > height)
                    height = wrapped;
            }

            foreach (Control ctrl in flowQuickActions.Controls)
                ctrl.Height = height;
        }

        private Size MeasureCaption(Button btn, int availableWidth)
        {
            return TextRenderer.MeasureText(
                btn.Text ?? string.Empty,
                btn.Font ?? Font,
                new Size(availableWidth, int.MaxValue),
                QuickButtonMeasureFlags);
        }

        private static int SpanWidth(int columns, int columnWidth, int gap)
        {
            return columns * columnWidth + (columns - 1) * gap;
        }

        private static int Scaled(int value, float scale)
        {
            return (int)Math.Round(value * scale);
        }

        /// <summary>
        /// Text cut to a limit, with an ellipsis marking that it was cut. One helper rather than
        /// four hand-written <c>Substring</c> expressions with four different literals in them:
        /// the limits are now named constants at the top of the file, and the "..." that says a
        /// cut happened cannot be forgotten at one site and not another.
        /// </summary>
        private static string Excerpt(string text, int maxLength)
        {
            if (string.IsNullOrEmpty(text) || text.Length <= maxLength)
                return text ?? string.Empty;
            return text.Substring(0, maxLength) + "...";
        }

        /// <summary>
        /// The factor AutoScaleMode.Font applied to every literal in the Designer, read back off
        /// one of them. Values computed at runtime never went through that pass, so they have to be
        /// scaled by hand or a 125% display keeps 96 DPI paddings around text that grew by a
        /// quarter.
        ///
        /// It is read back rather than recomputed because it cannot be recomputed afterwards:
        /// ContainerControl sets AutoScaleDimensions to the dimensions it just scaled TO, so the
        /// ratio it reports once the scaling has happened is always 1. The probe is
        /// grpQuickActions.Top because that is a Designer literal nothing else ever assigns -
        /// LayoutPane moves everything BELOW that group and never the group itself.
        ///
        /// AutoScrollPosition has to come back out of it. This pane scrolls, and a scrolled
        /// ScrollableControl reports its children's positions relative to the scrolled viewport, so
        /// a pane the user had scrolled down would otherwise report a smaller scale than the one
        /// actually in force - which is exactly what it did: 20 long-named buttons scrolled the pane
        /// far enough to make a 150% display measure as 100% and lay itself out with 96 DPI gaps.
        /// Floored at 1; shrinking below the shipped geometry is not a case worth having.
        /// </summary>
        private float UiScale
        {
            get
            {
                float top = grpQuickActions.Top - AutoScrollPosition.Y;
                float scale = top / QuickActionsDesignTop;
                return scale < 1f ? 1f : scale;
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
            get { return Scaled(DesignWidth + TaskPaneChromeWidth, UiScale); }
        }

        private void grpQuickActions_SizeChanged(object sender, EventArgs e)
        {
            // Only a width change is news. LayoutPane sets this group's height itself, and
            // answering that with another layout would mean every pass triggering the next.
            if (grpQuickActions.ClientSize.Width == _layoutWidth)
                return;
            LayoutPane();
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
            try
            {
                var btn = sender as Button;
                await ProcessAction(btn == null ? null : btn.Tag as string);
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnDraft_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for the email you want to draft.", true);
                    return;
                }
                if (!MayReplaceDraft())
                    return;
                _editHistory.Clear();
                _freshDraft = true;
                await ProcessAction(ClaudeService.BuildDraftLabel(txtPrompt.Text));
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnEditDraft_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for editing the draft.", true);
                    return;
                }
                await ProcessAction(ClaudeService.BuildDraftLabel(txtPrompt.Text));
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnEditSelection_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(txtPrompt.Text))
                {
                    ShowStatus("Please enter instructions for editing the selection.", true);
                    return;
                }
                string selectedText = GetSelectedText();
                if (string.IsNullOrWhiteSpace(selectedText))
                {
                    ShowStatus("Please select text in the email editor first.", true);
                    return;
                }
                await ProcessAction(ClaudeService.BuildDraftLabel(txtPrompt.Text), selectedText);
            }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        private async void btnSelectSignature_Click(object sender, EventArgs e)
        {
            try { await ProcessSelectSignature(); }
            catch (Exception ex) { ShowStatus(ex.Message, true); }
        }

        // === D38: Select the best signature ===

        /// <summary>
        /// Gathers the draft context (recipients + draft body + quoted thread), lets
        /// the AI pick the best installed signature (skipped when only one exists),
        /// and applies it through the SAME _MailAutoSig bookmark machinery that
        /// anchors every other pane action - draft text and quoted thread are never
        /// touched, only the signature region is replaced (or inserted above the
        /// quote / at the end when none exists yet).
        /// </summary>
        private async Task ProcessSelectSignature()
        {
            IReadOnlyList<SignatureInfo> signatures = null;
            string draftText = null;
            string threadText = null;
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
                    draftText = ComposeDocument.ReadDraftText(doc);
                    threadText = ComposeDocument.ReadThreadText(doc);
                    return true;
                },
                run: async doc =>
                {
                    string recipientsText = GetRecipientSummary();

                    SignatureInfo chosen;
                    if (signatures.Count == 1)
                    {
                        // One signature installed: the choice is trivial - no AI call.
                        chosen = signatures[0];
                    }
                    else
                    {
                        ShowStatus("Selecting the best signature...", false);
                        string answer = await RunRequestAsync((stop, progress) => ClaudeService.SelectSignatureAsync(
                            signatures, draftText, threadText, recipientsText, stop, progress));
                        chosen = SignatureAutoChoice.FindNamed(signatures, answer);
                        if (chosen == null)
                        {
                            string shown = answer ?? "";
                            shown = Excerpt(shown, AnswerExcerptChars);
                            InvokeOnUI(() => ShowStatus("AI answered \"" + shown + "\", which matches no installed signature.", true));
                            return false;
                        }
                    }

                    bool applied = false;
                    InvokeOnUI(() =>
                    {
                        if (_disposed || !ApplySignatureToDocument(doc, chosen.PreferredFilePath))
                            return;

                        // Asked for by the user, but chosen by the AI: a later automatic choice
                        // may still change it, as it may change the one Outlook put in.
                        RememberSignature(doc, chosen.Name);
                        ShowStatus("Applied signature \"" + chosen.Name + "\".", false);
                        applied = true;
                    });
                    return applied;
                });
        }

        /// <summary>
        /// Puts the chosen signature in the signature region, through OutlookAI.Core's
        /// <see cref="ComposeDocument.ApplySignature"/>: the region replaced when there is one, else
        /// inserted above the quoted thread, else at the end, and the marker recreated over it. The
        /// draft and the quoted thread are never modified. A picture Word inserted as a link to the
        /// signature's folder is then embedded, so that the mail carries it (D47) - what the MCP
        /// server's drafts have done since they were written, and what the pane did not do until the
        /// code-sharing refactor's stage S4.
        /// </summary>
        private bool ApplySignatureToDocument(object capturedDoc, string signatureFilePath)
        {
            if (capturedDoc == null)
            {
                ShowStatus("Could not access email editor.", true);
                return false;
            }

            DebugLog("ApplySignature BEFORE", capturedDoc);
            var applied = ComposeDocument.ApplySignature(capturedDoc, signatureFilePath);
            if (applied.Applied)
                ComposeDocument.EmbedLinkedPictures(capturedDoc);
            DebugLog("ApplySignature AFTER", capturedDoc);

            if (applied.Applied)
                return true;

            Debug.WriteLine("ApplySignatureToDocument: " + applied.Error);
            if (applied.Error == "SignatureFileMissing")
                ShowStatus("The signature's file no longer exists.", true);
            else if (applied.Error == "InsertFileAddedNothing")
                ShowStatus("The signature file inserted no content.", true);
            else
                ShowStatus("Could not apply signature (" + applied.Error + ").", true);
            return false;
        }

        /// <summary>
        /// The installed signatures, name-sorted: OutlookAI.Core's catalog, the one the MCP server
        /// reads. None when the folder cannot be read - the pane asks while it is being built, and
        /// must not throw then.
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
                if (!_isInlineResponse)
                    return _owningInspector?.CurrentItem;

                var explorer = Globals.ThisAddIn.Application.ActiveExplorer();
                if (explorer == null) return null;
                try
                {
                    return ((dynamic)explorer).ActiveInlineResponse;
                }
                finally
                {
                    ThisAddIn.ReleaseCom(explorer);
                }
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
        private async Task ChooseSignatureAutomaticallyAsync(string regionAtActionStart)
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
                        true, available, region.Length > 0, SignatureAutoChoice.ChangedByPerson(region, before));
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

                SignatureInfo chosen;
                if (candidates.Count == 1)
                {
                    // One signature to add to a draft that has none: the choice needs no request.
                    chosen = candidates[0];
                }
                else
                {
                    string recipientsText = GetRecipientSummary();
                    string answer = await RunRequestAsync((stop, progress) => ClaudeService.SelectSignatureAsync(
                        candidates, draftText, threadText, recipientsText, stop, progress), showsProgress: false);
                    chosen = SignatureAutoChoice.FindNamed(candidates, answer);
                    DebugLog("Automatic signature, the AI answered", extra: chosen == null ? "nothing on the list" : chosen.Name);
                }

                if (chosen == null || _disposed || IsDisposed)
                    return;

                doc = GetWordDocument();
                if (doc == null)
                    return;
                try
                {
                    // A person may have changed the signature while the AI chose: theirs stays. And a signature
                    // that is the AI's choice already is not put in over itself.
                    string region = ComposeDocument.ReadSignatureText(doc);
                    if (!SignatureAutoChoice.GoesIn(chosen, region, before, _signatureNamePut, candidates))
                        return;
                    if (ApplySignatureToDocument(doc, chosen.PreferredFilePath))
                    {
                        RememberSignature(doc, chosen.Name);
                        ShowStatus("The AI chose the signature \"" + chosen.Name + "\".", false);
                    }
                }
                finally
                {
                    ThisAddIn.ReleaseCom(doc);
                }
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
        /// <see cref="ClaudeService.BuildDraftLabel"/> - and the SAME string is what the edit
        /// history records, so a prompt edited later cannot rewrite what a past turn asked for.
        /// </summary>
        private async Task ProcessAction(string actionLabel, string selectedText = null)
        {
            bool freshDraft = false;
            DraftRound first = null;
            string signatureText = null;
            bool bodyWritten = await RunDocumentActionAsync(
                "ProcessAction(" + actionLabel + ")",
                ready: () =>
                {
                    // Consume the one-shot "fresh draft" signal exactly once per invocation, up
                    // front, so an early return or read error can't leave it set and then silently
                    // blank the draft on the next unrelated action.
                    freshDraft = _freshDraft;
                    _freshDraft = false;
                    ShowStatus("Processing...", false);
                    return true;
                },
                read: doc =>
                {
                    DraftVersion draft = ReadDraftVersion(doc, selectedText);
                    signatureText = draft.Signature;
                    first = DraftRound.First(draft, startsOver: freshDraft);
                    return true;
                },
                // One request to the person, however many calls it takes: one Stop, one running time. The answer goes in
                // when nobody touched the draft while it was made; else the AI gets the draft as it stands and what
                // changed (question 264).
                run: doc => RunRequestAsync((stop, progress) => DraftRound.RunAsync(
                    first,
                    ask: round => AskForDraftAsync(actionLabel, round, stop, progress),
                    onOutlooksThread: InvokeOnUI,
                    read: () => ReadDraftVersion(doc, selectedText),
                    put: (round, answer) => PutAnswerIntoDraft(doc, new EditTurn
                    {
                        Label = actionLabel,
                        SelectedText = selectedText,
                        Result = answer
                    }),
                    stop)));

            if (bodyWritten)
                await ChooseSignatureAutomaticallyAsync(signatureText);
        }

        /// <summary>
        /// What a request is given from the draft, read fresh for every call. Caching the signature and the thread
        /// across the pane's lifetime sent stale context to the AI when Outlook reused an inspector window for a
        /// different mail item.
        /// </summary>
        private static DraftVersion ReadDraftVersion(object doc, string selectedText)
        {
            return new DraftVersion(
                ComposeDocument.ReadDraftText(doc),
                ComposeDocument.ReadSignatureText(doc),
                ComposeDocument.ReadThreadText(doc),
                selectedText);
        }

        /// <summary>One call of an edit's request, with what the pane says while it runs.</summary>
        private async Task<string> AskForDraftAsync(
            string actionLabel, DraftRound round, CancellationToken stop, Action<string> progress)
        {
            _incorporating = round.PreviousAnswer != null;
            _requestDetail = null;
            ShowProgress();
            DebugLog("Sending to Claude", extra:
                $"draftText ({round.Draft.Text.Length} chars), sigText ({round.Draft.Signature.Length} chars), "
                + $"threadText ({round.Draft.Thread.Length} chars), {round.Changes.Count} change(s) since the last call");

            string result = await ClaudeService.ProcessEmailAsync(actionLabel, _editHistory, round, stop, progress);

            DebugLog("Claude returned", extra: $"result ({result.Length} chars): {Excerpt(result, DebugTextExcerptChars)}");
            return result;
        }

        /// <summary>
        /// The one place an edit's answer goes into the draft: the text, the turn the next request is told about, and
        /// the pane's word that it is done. On the UI thread, in one go with the look that the draft is still the one
        /// the answer was made for; false, having said why, when the text did not go in.
        /// </summary>
        private bool PutAnswerIntoDraft(object doc, EditTurn turn)
        {
            // From here the status line says how it ended, and the clock has nothing more to add.
            _requestTimer.Stop();
            if (!WriteDraftToDocument(turn.Result, doc))
                return false;

            _editHistory.Add(turn);

            // A model warning the CLI printed on an otherwise successful run: the request DID work,
            // so this is not an error - but it is the one thing a successful reply can be hiding, and
            // ClaudeService only hands it over once per session per distinct warning.
            string modelNotice = ClaudeService.TakeModelNotice();
            ShowStatus(modelNotice == null ? "Done!" : "Done - " + modelNotice, false);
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
            // What follows a wait goes on where it was only when the thread says where that is, and Windows Forms takes its
            // word for this thread away when a message loop of its own ends, as a dialog's does.
            if (SynchronizationContext.Current == null)
                SynchronizationContext.SetSynchronizationContext(new WindowsFormsSynchronizationContext());
            ResetDraftQuestion();
            _isProcessing = true;
            object preAsyncDoc = null;
            bool applied = false;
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
                        ShowStatus("Could not access email editor.", true);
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
                    SetUIEnabled(true);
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
            _requestClock.Restart();
            btnStop.Visible = true;
            btnStop.Enabled = true;
            if (showsProgress)
            {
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
                    btnStop.Visible = false;
                });
                stop.Dispose();
            }
        }

        private void ShowProgress()
        {
            // A request that is being ended has nothing more to say: the mail in the pane may be another one by now.
            if (_stop != null && !_stop.IsCancellationRequested && !_disposed && !IsDisposed)
                ShowStatus(ClaudeProgressText.Working(_requestClock.Elapsed, _requestDetail, _incorporating), false);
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

        private void btnStop_Click(object sender, EventArgs e)
        {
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
                if (doc == null || _draftReplacement.Press(_draftClock.Elapsed, ComposeDocument.ReadDraftContent(doc)))
                {
                    ResetDraftQuestion();
                    return true;
                }
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // Not readable is not empty: the text alone decides nothing, so it is asked about.
                Debug.WriteLine("Draft content: " + ex.Message);
                if (_draftReplacement.Press(_draftClock.Elapsed, new DraftContent("?", 0, 0)))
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
        /// The draft's Word document. In a reply to a plain-text mail Outlook marks no quoted mail, so it is marked
        /// here (<see cref="UnmarkedQuote"/>): what the pane writes then goes above it, as in any other reply. In an HTML
        /// draft Outlook marks it itself, and a mark of ours would be stored with the mail.
        /// </summary>
        private object GetWordDocument()
        {
            object doc = FindWordDocument();
            try
            {
                if (doc != null && !IsHtmlDraft())
                    UnmarkedQuote.MarkFromItsHeader(doc);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                Debug.WriteLine("GetWordDocument, marking the quoted mail: " + ex.Message);
            }

            return doc;
        }

        /// <summary>Whether the draft is an HTML one; true too when Outlook will not say.</summary>
        private bool IsHtmlDraft()
        {
            object item = null;
            try
            {
                item = GetCurrentMailItem();
                return item == null || (int)((dynamic)item).BodyFormat == (int)Outlook.OlBodyFormat.olFormatHTML;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return true;
            }
            finally
            {
                ThisAddIn.ReleaseCom(item);
            }
        }

        private object FindWordDocument()
        {
            try
            {
                if (_disposed) return null;
                if (!_isInlineResponse)
                    return _owningInspector?.WordEditor;

                var explorer = Globals.ThisAddIn.Application.ActiveExplorer();
                if (explorer == null) return null;
                try
                {
                    return ((dynamic)explorer).ActiveInlineResponseWordEditor;
                }
                finally
                {
                    ThisAddIn.ReleaseCom(explorer);
                }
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
        /// Replaces the draft region with <paramref name="newDraftText"/>, through OutlookAI.Core's
        /// <see cref="ComposeDocument.WriteDraftText"/>: the region before the signature or the quoted
        /// thread, or the whole document when there is neither, with the boundary marker recreated
        /// over the region below it. One paragraph a line, as the pane has always written; the MCP
        /// server writes soft line breaks instead, and which of the two the pane should write is
        /// measured on a test machine before it changes (Q165 (c)).
        /// </summary>
        private bool WriteDraftToDocument(string newDraftText, object capturedDoc = null)
        {
            object doc = capturedDoc;
            bool ownDoc = false;
            try
            {
                if (doc == null)
                {
                    doc = GetWordDocument();
                    ownDoc = true;
                }
                if (doc == null)
                {
                    ShowStatus("Could not access email editor.", true);
                    return false;
                }

                DebugLog("WriteDraft BEFORE", doc);
                var written = ComposeDocument.WriteDraftText(
                    doc, newDraftText, DraftTextLayout.Paragraphs, replaceToEndWhenNoBoundary: true);
                DebugLog("WriteDraft AFTER", doc);
                if (written.Inserted)
                    return true;

                Debug.WriteLine("WriteDraftToDocument: " + written.Error);
                ShowStatus("Could not update email (" + written.Error + ").", true);
                return false;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex) || ex is InvalidOperationException)
            {
                Debug.WriteLine("WriteDraftToDocument error: " + ex.Message);
                ShowStatus("Could not update email: " + ex.Message, true);
                return false;
            }
            finally
            {
                if (ownDoc) ThisAddIn.ReleaseCom(doc);
            }
        }

        // === Selection support ===

        private string GetSelectedText()
        {
            object doc = null;
            object app = null;
            object sel = null;
            try
            {
                doc = GetWordDocument();
                if (doc == null) return null;
                app = ((dynamic)doc).Application;
                sel = ((dynamic)app).Selection;
                string text = ((dynamic)sel).Text as string;
                if (!string.IsNullOrEmpty(text) && text.EndsWith("\r"))
                    text = text.Substring(0, text.Length - 1);
                return string.IsNullOrWhiteSpace(text) ? null : text;
            }
            catch (COMException)
            {
                return null;
            }
            catch (InvalidCastException)
            {
                return null;
            }
            finally
            {
                ThisAddIn.ReleaseCom(sel);
                ThisAddIn.ReleaseCom(app);
                ThisAddIn.ReleaseCom(doc);
            }
        }

        // === UI helpers ===

        /// <summary>
        /// Tips for the fixed controls. The quick buttons get theirs in
        /// <see cref="RebuildQuickActions"/> instead, straight from the prompt each one sends -
        /// the six that used to be listed here were a second copy of that wording, and a copy is
        /// exactly what cannot survive the prompts becoming editable.
        /// </summary>
        private void SetupTooltips()
        {
            _toolTip = new ToolTip();
            _toolTip.SetToolTip(btnDraft, "Draft a new email from scratch based on your instruction.\nClears any previous AI draft.");
            _toolTip.SetToolTip(btnStop, "Stop this request. Your draft stays as you have it.");
            _toolTip.SetToolTip(btnEditDraft, "Edit the current draft based on your instruction.\nPreserves conversation history for iterative refinement.");
            _toolTip.SetToolTip(btnEditSelection, "Edit only the selected text based on your instruction.\nLeaves the rest of the draft unchanged.");
            _toolTip.SetToolTip(btnSelectSignature, "Let the AI pick the best of your installed signatures for this email\n(matching the language of the draft, thread, and recipients) and apply it.\nYour draft text and the quoted thread stay untouched.");
            // The interval is asked for, never restated: it used to be spelled out here in
            // English, on screen, where changing PollInterval would have left it lying. The
            // trailing clause is there for the same reason - the automatic check now slows down
            // while it keeps failing (UpdatePollSchedule), so a flat "every 10 minutes" would be
            // untrue on exactly the machine whose user is reading this tooltip.
            _toolTip.SetToolTip(lnkCheckUpdates,
                "Look for a newer version now, instead of waiting for the next\nautomatic check. "
                + "OutlookAI checks every " + UpdateService.PollIntervalDescription + " on its own,\n"
                + "and less often while checks keep failing.");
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
            // tracks a runtime theme switch. The Designer binds BackColor/lblTitle/lblVersion
            // to ThemeService once at construction, so they must be re-applied here too.
            this.BackColor = ThemeService.Background;
            this.ForeColor = ThemeService.Text;
            lblTitle.ForeColor = ThemeService.Accent;
            lblVersion.ForeColor = ThemeService.SecondaryText;
            lnkUpdateError.LinkColor = ThemeService.LinkError;
            lnkCheckUpdates.LinkColor = ThemeService.Accent;
            lnkCheckUpdates.DisabledLinkColor = ThemeService.SecondaryText;
            if (lblStatus.Visible)
                lblStatus.ForeColor = _lastStatusError ? ThemeService.StatusError : ThemeService.StatusSuccess;

            foreach (var grp in new[] { grpQuickActions, grpInstruction })
            {
                grp.ForeColor = ThemeService.Text;
            }

            foreach (var txt in new[] { txtPrompt })
            {
                txt.BackColor = ThemeService.TextBoxBackground;
                txt.ForeColor = ThemeService.Text;
            }

            ApplyThemeToButtons(this);
        }

        private void ApplyThemeToButtons(Control parent)
        {
            foreach (Control ctrl in parent.Controls)
            {
                if (ctrl is Button btn)
                {
                    if (ThemeService.IsDarkMode)
                    {
                        btn.FlatStyle = FlatStyle.Flat;
                        btn.FlatAppearance.BorderColor = ThemeService.Border;
                        btn.BackColor = ThemeService.ButtonFace;
                        btn.ForeColor = ThemeService.ButtonText;
                    }
                    else
                    {
                        // Restore the native visual-styled light appearance (Designer default).
                        btn.FlatStyle = FlatStyle.Standard;
                        btn.UseVisualStyleBackColor = true;
                        btn.ForeColor = ThemeService.ButtonText;
                    }
                }
                if (ctrl.HasChildren)
                    ApplyThemeToButtons(ctrl);
            }
        }

        private void ShowStatus(string message, bool isError)
        {
            lblStatus.Text = message;
            lblStatus.ForeColor = isError ? ThemeService.StatusError : ThemeService.StatusSuccess;
            _lastStatusError = isError;
            lblStatus.Visible = true;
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
            grpQuickActions.SizeChanged -= grpQuickActions_SizeChanged;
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
            ThisAddIn.ReleaseCom(inspector);
        }
    }
}
