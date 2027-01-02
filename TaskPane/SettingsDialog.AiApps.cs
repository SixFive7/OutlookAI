// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Windows.Forms.Automation;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The AI apps tab: a switch for every app RegisterAI reports, with a line on what that app holds, and one switch for all of
    /// them, whether they run OutlookAI's tools without asking. All are on until a person switches them off.
    /// <para>
    /// No app is named here. The switches come from RegisterAI's own results, by the names it gives, so an app that RegisterAI
    /// learns has a switch by itself. What a line says is made in OutlookAI.Core.AddIn (<see cref="McpClientRegistrar.Lines"/>).
    /// </para>
    /// <para>
    /// A change is stored (<see cref="McpClientSettingsStore"/>) and applied at once, by the same pass that setup and every start
    /// of Outlook run (<see cref="McpClientReconciler"/>). Opening the window runs nothing while the reading that all processes
    /// of this user share is at most <see cref="McpClientStatusCache.MaxAge"/> old.
    /// </para>
    /// <para>
    /// RegisterAI takes about a second when nothing has to change and up to half a minute, so it runs on the thread pool and its
    /// answer comes back through <see cref="UiThread.Post"/>. A change made meanwhile is applied right after it, also when the window
    /// has been closed by then (<see cref="OneRunAtATime"/>), so the last choice wins.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        private TabPage _tabApps;
        private GroupBox grpApps;
        private Label lblAppsHelp;

        /// <summary>One switch and one line per app, in RegisterAI's order (<see cref="ShowApps"/>).</summary>
        private TableLayoutPanel _appRows;
        private readonly List<AppRow> _apps = new List<AppRow>();

        /// <summary>When the apps were last checked, and what went wrong with that check.</summary>
        private Label lblAppsState;
        private Button btnCheckApps;
        private GroupBox grpApproval;
        private CheckBox chkToolsWithoutAsking;
        private Label lblToolsWithoutAskingNote;
        private Label lblProjectHelp;

        /// <summary>RegisterAI's last answer this window has, or null: a refresh that runs keeps showing it.</summary>
        private RegisterAiDocument _appsDocument;

        /// <summary>The runs of RegisterAI, each asked for by a change or by <b>Check again</b>, or started to read what the apps hold.</summary>
        private readonly OneRunAtATime _clientRuns = new OneRunAtATime();

        /// <summary>Whether the state line says a problem. Kept for its colour, which a change of the look sets again.</summary>
        private bool _appsProblem;

        /// <summary>One app: its switch and the line under it.</summary>
        private sealed class AppRow
        {
            public string Client;
            public CheckBox Switch;
            public Label Line;
            public bool Problem;
        }

        private void BuildAiAppsControls()
        {
            lblAppsHelp = NewLabel(
                "Switched on, an AI app can search, read, draft and send your mail through OutlookAI, from the next "
                + "conversation you start in it. OutlookAI checks this at every install, update and Outlook start. "
                + "Switched off, OutlookAI takes itself out of that app and stays out.",
                LabelRole.Secondary, wrap: true);
            lblAppsHelp.Name = "lblAppsHelp";

            _appRows = NewStack("appRows");
            _appRows.Dock = DockStyle.Fill;

            // Dynamic: red while it says a problem.
            lblAppsState = NewLabel("", LabelRole.Dynamic, wrap: true);
            lblAppsState.Name = "lblAppsState";
            // Never switched off: Windows gives the keyboard of a control that goes off to the next one, which is the box below,
            // and one more press of the space bar would change that for every app. A press during a check asks for one more.
            btnCheckApps = NewButton("Check again", "btnCheckApps");
            grpApps = NewGroup("grpApps", "Mail server in the AI apps",
                               lblAppsHelp, _appRows, lblAppsState, NewButtonRow("appsButtons", btnCheckApps));

            // Ticked until a person clears it. Until they use it, an app they set by hand to ask keeps asking; a click sets it
            // in every app.
            chkToolsWithoutAsking = NewCheck("chkToolsWithoutAsking", "Let the AI apps run OutlookAI's tools without asking each time");
            lblToolsWithoutAskingNote = NewLabel("", LabelRole.Secondary, wrap: true);
            lblToolsWithoutAskingNote.Name = "lblToolsWithoutAskingNote";
            grpApproval = NewGroup("grpApproval", "Asking before OutlookAI's tools", chkToolsWithoutAsking, lblToolsWithoutAskingNote);

            lblProjectHelp = NewLabel(
                "Registered above, Claude Code has the mail server in every project. To have it in one project only, switch Claude Code off above and add it to that project here.",
                LabelRole.Secondary, wrap: true);
            lblProjectHelp.Name = "lblProjectHelp";

            chkToolsWithoutAsking.CheckedChanged += OnToolsWithoutAskingChanged;
            btnCheckApps.Click += (s, e) => ReconcileClientsNow();
            ShowApprovalNote();
        }

        private void ApplyAiAppsMetrics(int pad, int gap, int rowHeight)
        {
            grpApps.Margin = new Padding(0, 0, 0, gap);
            grpApproval.Margin = new Padding(0, 0, 0, gap);
            lblAppsHelp.Margin = new Padding(0, 0, 0, gap);
            // Under the caption of its box, as a row's line is.
            lblToolsWithoutAskingNote.Margin = new Padding(Scaled(20), 0, 0, 0);
            foreach (AppRow row in _apps)
                ApplyRowMetrics(row);
            SizeButton(btnCheckApps, Scaled(120), rowHeight);
            btnCheckApps.Margin = new Padding(0, gap, gap, 0);
        }

        private void ApplyRowMetrics(AppRow row)
        {
            // Under the caption of its switch. The reflow takes the margin off, so the line wraps at the width it has.
            row.Line.Margin = new Padding(Scaled(20), 0, 0, Scaled(8));
        }

        /// <summary>
        /// Puts the stored approval in its box; the switches of the apps are <see cref="ShowApps"/>'s. The caller has set
        /// <c>_updating</c>, so nothing is stored again.
        /// </summary>
        private void LoadClientSettings()
        {
            McpClientSettings settings = McpClientSettingsStore.Read();
            chkToolsWithoutAsking.Checked = settings.RunsToolsWithoutAsking;
            _toolsWithoutAskingChosen = settings.ToolsWithoutAsking.HasValue;
            ShowApprovalNote();
        }

        /// <summary>Whether a person ever used the approval box. Until then a line written into an app by hand stays.</summary>
        private bool _toolsWithoutAskingChosen;

        /// <summary>Stores one app's switch and applies it now: a person who clears it expects the entry gone.</summary>
        private void ChangeClientSetting(string client, bool wanted)
        {
            if (McpClientSettingsStore.WriteWanted(client, wanted))
                ReconcileClientsNow();
            else
                ShowNotStored();
        }

        private void OnToolsWithoutAskingChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            if (!McpClientSettingsStore.WriteToolsWithoutAsking(chkToolsWithoutAsking.Checked))
            {
                ShowNotStored();
                return;
            }

            _toolsWithoutAskingChosen = true;
            ShowApprovalNote();
            ReconcileClientsNow();
        }

        /// <summary>
        /// Windows did not let OutlookAI store a choice: every box goes back to what is stored and the state line says so.
        /// Otherwise the approval box would say that the apps ask before they send a mail, while they do not.
        /// </summary>
        private void ShowNotStored()
        {
            bool updating = _updating;
            _updating = true;
            try
            {
                LoadClientSettings();
            }
            finally
            {
                _updating = updating;
            }

            ShowApps();
            SetAppsState("Windows did not let OutlookAI save this choice, so nothing was changed.", true);
            RelayoutAfterTextChange();
        }

        /// <summary>What the approval box does in the apps, sending included. How one app stands is in its own line.</summary>
        private void ShowApprovalNote()
        {
            if (lblToolsWithoutAskingNote == null)
                return;

            lblToolsWithoutAskingNote.Text = (chkToolsWithoutAsking.Checked
                    ? "The AI apps run every OutlookAI tool without asking first, sending mail included. A rule you set in an app yourself for one tool stays. "
                      + (_toolsWithoutAskingChosen ? "" : "The box is ticked from the start: an app that you set by hand to ask keeps asking until you use it. ")
                      + "Clear the box to leave it to each app whether it asks. "
                    : "OutlookAI takes its approval out of the AI apps, so each app decides whether it asks before a tool. At every Outlook start it also takes out an approval of all its tools that you gave in an app yourself; one for a single tool stays. An app that cannot ask says so in its own line above. ")
                + "Either way, OutlookAI's own instructions tell the AI to ask you before it sends a mail, unless you told it to send without asking.";
        }

        /// <summary>
        /// Brings every app to the settings on the thread pool and shows what they hold when it is back. A call while something runs
        /// is taken up right after it.
        /// </summary>
        private void ReconcileClientsNow()
        {
            if (McpClientRegistrar.InstalledDirectory() == null)
            {
                RefreshApps();
                return;
            }

            SetAppsState("Bringing the AI apps to these settings...", false);
            RelayoutAfterTextChange();
            // The kept reading is from before this pass: a window opened meanwhile has to wait for the pass.
            RegistryMcpClientStatusStore.Invalidate();
            if (_clientRuns.Ask())
                RunForTheApps(() => null);
        }

        /// <summary>
        /// Runs RegisterAI on the thread pool, once the turn is taken: for <paramref name="first"/>, and then for every change that was
        /// asked for. Only what the window shows needs the window.
        /// </summary>
        private void RunForTheApps(Func<McpClientStatusReading> first)
        {
            Task.Run(() =>
            {
                McpClientStatusReading reading = first();
                // A pass reads every app at its end, unless it did not get its turn.
                while (_clientRuns.GoOn())
                    reading = McpRegistrationService.ReconcileClients(McpClientPass.Settings)?.Reading;

                UiThread.Post(this, _disposedCustom, () =>
                {
                    // A later run shows its own answer.
                    if (_clientRuns.Runs)
                        return;
                    if (reading != null)
                        ShowReading(reading);
                    else
                        RefreshApps();
                });
            });
        }

        /// <summary>
        /// Shows what every app holds: the shared reading while it is fresh, else a new one, taken on the thread pool and kept
        /// for the other processes too. While a pass runs, its answer is the next one.
        /// </summary>
        private void RefreshApps()
        {
            ShowApps();
            if (_clientRuns.Runs)
                return;

            // Called from the constructor too, before there is a window for an answer to come back to. OnShown asks again.
            if (!IsHandleCreated)
            {
                SetAppsState(AskingText, false);
                return;
            }

            string installDir = McpClientRegistrar.InstalledDirectory();
            if (installDir == null)
            {
                SetAppsState("No installed OutlookAI was found: setup records its folder, and there is none on this "
                             + "machine, so there is no RegisterAI to ask. A developer build registers nothing here.", true);
                RelayoutAfterTextChange();
                return;
            }

            McpClientStatusReading kept;
            DateTime keptUtc;
            if (new RegistryMcpClientStatusStore().TryRead(out kept, out keptUtc) && McpClientStatusCache.IsFresh(keptUtc, DateTime.UtcNow))
            {
                ShowReading(kept);
                return;
            }

            SetAppsState(AskingText, false);
            RelayoutAfterTextChange();
            if (_clientRuns.Start())
                RunForTheApps(() => McpClientStatusCache.ForInstall(installDir).Read());
        }

        private const string AskingText = "Asking RegisterAI what the AI apps hold...";

        protected override void OnShown(EventArgs e)
        {
            base.OnShown(e);
            RefreshApps();
        }

        private void ShowReading(McpClientStatusReading reading)
        {
            if (_disposedCustom || IsDisposed)
                return;

            try
            {
                _appsDocument = reading.Document;
                ShowApps();

                McpClientPassReport problem = McpClientRecord.ReadProblem();
                string text = LastCheck(problem);
                if (problem != null)
                    text += Environment.NewLine + InWords(problem.Detail, !problem.IsWhatWasAskedFor);
                if (reading.Document == null)
                {
                    if (problem == null)
                        text += Environment.NewLine + InWords("OutlookAI could not ask RegisterAI what is registered: " + reading.Problem + ".", true);
                    text += " What the AI apps hold now is unknown, which is not the same as nothing being registered.";
                }

                SetAppsState(text, reading.Document == null || (problem != null && !problem.IsWhatWasAskedFor));
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings client reading: " + ex.Message);
            }
            finally
            {
                RelayoutAfterTextChange();
            }
        }

        /// <summary>
        /// A switch and a line for every app, from RegisterAI's last answer and each app's last check. The rows are made anew
        /// only when the apps are others than those shown, so that a switch keeps the keyboard when it is used.
        /// </summary>
        private void ShowApps()
        {
            bool updating = _updating;
            _updating = true;
            try
            {
                IReadOnlyList<McpClientLine> lines = McpClientRegistrar.Lines(_appsDocument, McpClientRecord.ReadAll(), McpClientSettingsStore.Read());
                if (!lines.Select(line => line.Client).SequenceEqual(_apps.Select(row => row.Client)))
                    MakeAppRows(lines);

                for (int i = 0; i < lines.Count; i++)
                {
                    AppRow row = _apps[i];
                    row.Switch.Text = "Keep OutlookAI registered in " + lines[i].Name + (lines[i].Found ? "" : " (not on this PC)");
                    row.Switch.Checked = lines[i].Wanted;
                    row.Line.Text = InWords(lines[i].Text, lines[i].Problem);
                    // A screen reader stops at the switch and not at the line below it.
                    row.Switch.AccessibleDescription = row.Line.Text;
                    row.Problem = lines[i].Problem;
                }

                PaintAppLines();
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings apps: " + ex.Message);
            }
            finally
            {
                _updating = updating;
            }
        }

        private void MakeAppRows(IReadOnlyList<McpClientLine> lines)
        {
            _appRows.SuspendLayout();
            try
            {
                foreach (AppRow old in _apps)
                {
                    _wrapped.Remove(old.Line);
                    old.Switch.Dispose();
                    old.Line.Dispose();
                }

                _apps.Clear();
                _appRows.Controls.Clear();
                _appRows.RowStyles.Clear();
                _appRows.RowCount = 0;
                foreach (McpClientLine line in lines)
                {
                    string client = line.Client;
                    var row = new AppRow
                    {
                        Client = client,
                        Switch = NewCheck("chkApp-" + client, line.Name),
                        // Dynamic: red while there is something to fix in that app.
                        Line = NewLabel("", LabelRole.Dynamic, wrap: true),
                    };
                    row.Line.Name = "lblApp-" + client;
                    row.Switch.CheckedChanged += (s, e) =>
                    {
                        if (!_updating)
                            ChangeClientSetting(client, row.Switch.Checked);
                    };
                    ApplyRowMetrics(row);
                    AddRow(_appRows, row.Switch);
                    AddRow(_appRows, row.Line);
                    _apps.Add(row);
                }

                ThemeService.Paint(_appRows);
            }
            finally
            {
                _appRows.ResumeLayout(true);
            }
        }

        /// <summary>When the apps were last checked, by setup, an Outlook start or this window.</summary>
        /// <param name="problem">What went wrong with that check, or null. It has a time too.</param>
        private static string LastCheck(McpClientPassReport problem)
        {
            McpClientPassReport last = McpClientRecord.ReadAll().Concat(new[] { problem }).Where(r => r != null).OrderByDescending(r => r.Utc).FirstOrDefault();
            if (last == null)
                return "OutlookAI has not checked the AI apps yet. It does at the next Outlook start, or now with Check again.";
            return "Last checked "
                + (last.Utc == default(DateTime) ? "" : last.Utc.ToLocalTime().ToString("g", CultureInfo.CurrentCulture) + ", ")
                + PassWords(last.Pass) + ".";
        }

        private static string PassWords(McpClientPass pass)
        {
            switch (pass)
            {
                case McpClientPass.Install: return "when OutlookAI was installed";
                case McpClientPass.Update: return "when OutlookAI was updated";
                case McpClientPass.Launch: return "when Outlook started";
                case McpClientPass.Settings: return "from this window";
                default: return "when OutlookAI was uninstalled";
            }
        }

        /// <summary>Says in words that it is a problem, for whoever does not see the colour.</summary>
        private static string InWords(string text, bool problem)
        {
            return problem ? "Needs attention: " + text : text;
        }

        private void SetAppsState(string text, bool problem)
        {
            _appsProblem = problem;
            lblAppsState.LiveSetting = AutomationLiveSetting.Off;
            lblAppsState.Text = text;
            PaintAppLines();
            if (problem && lblAppsState.Visible && lblAppsState.IsHandleCreated)
            {
                // A screen reader passes over a text that changes, unless it is told.
                lblAppsState.LiveSetting = AutomationLiveSetting.Polite;
                lblAppsState.AccessibilityObject.RaiseLiveRegionChanged();
            }
        }

        /// <summary>The colours that say something, which a change of the look would paint over.</summary>
        private void PaintAppLines()
        {
            if (lblAppsState != null)
                lblAppsState.ForeColor = _appsProblem ? ThemeService.StatusError : ThemeService.SecondaryText;
            foreach (AppRow row in _apps)
                row.Line.ForeColor = row.Problem ? ThemeService.StatusError : ThemeService.SecondaryText;
        }
    }
}
