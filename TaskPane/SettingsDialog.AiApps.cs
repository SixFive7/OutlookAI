using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The AI apps tab: one switch for every app RegisterAI reports, each with one line on what that app holds, and
    /// one switch for all of them, whether they run OutlookAI's tools without asking. Every one is on by default - the
    /// maintainer's answer of 2026-12-15 to Q250 and Q252, in his words: "I want registration (if enabled in the
    /// browserai settings and by default it is) to make sure the registration is re-done if need be on every
    /// install, update and launch so that it follows the settings as set in browserai"; his answers of 2026-12-21
    /// to BrowserAI's questions 231 and 232 on asking: "for every tool from every mcp on every harness for every
    /// llm registerd by RegisterAI".
    /// <para>
    /// <b>No app is named here.</b> The switches are drawn from RegisterAI's own results, by the name it gives, so an app a
    /// later RegisterAI adds has a switch by itself (decided by the maintainer 2026-12-26 and 2026-12-27). What a line
    /// says is OutlookAI.Core's (<see cref="McpClientRegistrar.Lines"/>), from RegisterAI's answer, with its error
    /// and its advice. A change is stored (<see cref="McpClientSettingsStore"/>) and applied at once by the pass
    /// setup and every Outlook start run (<see cref="McpClientReconciler"/>).
    /// </para>
    /// <para>
    /// <b>RegisterAI runs when a person changes something or asks, not whenever the tab is shown.</b>
    /// Opening the window shows the reading every process of the user shares
    /// (<see cref="RegistryMcpClientStatusStore"/>) when it is at most <see cref="McpClientStatusCache.MaxAge"/>
    /// old, and takes a new one only when there is none.
    /// </para>
    /// <para>
    /// <b>Nothing here runs on the UI thread but the painting.</b> A pass runs RegisterAI, which takes
    /// about a second when nothing has to change and up to half a minute at worst, so it goes to the thread
    /// pool and its answer comes back through <see cref="UiThread.Post"/>. A change made while one runs starts
    /// another once it is back, so the last one always wins.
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

        /// <summary>When the apps were last checked, and what kept that check from its work.</summary>
        private Label lblAppsState;
        private Button btnCheckApps;
        private GroupBox grpApproval;
        private CheckBox chkToolsWithoutAsking;
        private Label lblToolsWithoutAskingNote;
        private Label lblProjectHelp;

        /// <summary>RegisterAI's last answer this window has, or null: a refresh that runs keeps showing it.</summary>
        private RegisterAiDocument _appsDocument;

        /// <summary>A RegisterAI run is going.</summary>
        private bool _clientsBusy;

        /// <summary>A change came in while one ran: run once more when it is back.</summary>
        private bool _clientsAgain;

        /// <summary>Whether the state line shows a problem, for its colour; kept so a theme switch keeps it.</summary>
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
                "OutlookAI registers its mail server in the AI apps below, for your Windows user, so a new "
                + "conversation there can search and read your mail. It checks the entries at every install, update and "
                + "Outlook start and puts one back if need be. Switch an app off, and OutlookAI removes its own entry "
                + "there and keeps it out. It never changes an entry it did not write. The program that does this is "
                + "RegisterAI, which comes with OutlookAI.",
                LabelRole.Secondary, wrap: true);
            lblAppsHelp.Name = "lblAppsHelp";

            _appRows = NewStack("appRows");
            _appRows.Dock = DockStyle.Fill;

            // Dynamic: red while something kept the last check from its work.
            lblAppsState = NewLabel("", LabelRole.Dynamic, wrap: true);
            lblAppsState.Name = "lblAppsState";
            // Never disabled: Windows moves the focus of a control that is switched off to the next one, and that is the
            // box below, which lets every app run every tool, so one more press of the space bar changed it. A press while
            // a check runs asks for one more after it.
            btnCheckApps = NewButton("Check again", "btnCheckApps");
            grpApps = NewGroup("grpApps", "Mail server in the AI apps",
                               lblAppsHelp, _appRows, lblAppsState, NewButtonRow("appsButtons", btnCheckApps));

            // One switch for every app, ticked until a person clears it. Ticked as installed, it leaves a line
            // somebody wrote into an app by hand; a click ticks or clears it for good, in every app.
            chkToolsWithoutAsking = NewCheck("chkToolsWithoutAsking", "Let the AI apps run OutlookAI's tools without asking each time");
            lblToolsWithoutAskingNote = NewLabel("", LabelRole.Secondary, wrap: true);
            lblToolsWithoutAskingNote.Name = "lblToolsWithoutAskingNote";
            grpApproval = NewGroup("grpApproval", "Asking before OutlookAI's tools", chkToolsWithoutAsking, lblToolsWithoutAskingNote);

            lblProjectHelp = NewLabel(
                "Registered above, Claude Code has the mail server in every project. This writes it into one project's own .mcp.json instead.",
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
            // Indented like a row's line, below.
            lblToolsWithoutAskingNote.Margin = new Padding(Scaled(20), 0, 0, 0);
            foreach (AppRow row in _apps)
                ApplyRowMetrics(row);
            SizeButton(btnCheckApps, Scaled(120), rowHeight);
            btnCheckApps.Margin = new Padding(0, gap, gap, 0);
        }

        private void ApplyRowMetrics(AppRow row)
        {
            // Indented to sit under the switch's caption. The reflow subtracts the margin, so an
            // indented label wraps at the width it really has.
            row.Line.Margin = new Padding(Scaled(20), 0, 0, Scaled(8));
        }

        /// <summary>Puts the stored approval switch in its box; the apps' own are <see cref="ShowApps"/>'s. Called with <c>_updating</c> set, so no change event writes.</summary>
        private void LoadClientSettings()
        {
            McpClientSettings settings = McpClientSettingsStore.Read();
            chkToolsWithoutAsking.Checked = settings.RunsToolsWithoutAsking;
            _toolsWithoutAskingChosen = settings.ToolsWithoutAsking.HasValue;
            ShowApprovalNote();
        }

        /// <summary>Whether a person has used the approval box, ever: until then a line written into an app by hand stays.</summary>
        private bool _toolsWithoutAskingChosen;

        /// <summary>
        /// Stores one app's switch and applies it now, not at Apply now: a person who unticks it expects the entry gone.
        /// </summary>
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
        /// A choice Windows did not let OutlookAI store: every box goes back to what is stored, the state line says so,
        /// and no pass runs. The approval box would otherwise show that the apps ask before a mail is sent, while they do not.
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

        /// <summary>
        /// What the approval box does - the coordinator's wish of 2026-12-21: the text says plainly what is true in
        /// the apps, sending included, and how to switch it off. How one app stands is in its own line.
        /// </summary>
        private void ShowApprovalNote()
        {
            if (lblToolsWithoutAskingNote == null)
                return;

            lblToolsWithoutAskingNote.Text = (chkToolsWithoutAsking.Checked
                    ? "The AI apps run every OutlookAI tool without asking first, sending mail included. A rule you set in an app yourself for one tool stays. "
                      + (_toolsWithoutAskingChosen ? "" : "Ticked as installed: where somebody set an app by hand to ask, that stays until you use this box. ")
                      + "Clear the box to leave it to each app whether it asks. "
                    : "OutlookAI takes its approval out of the AI apps, so each app decides whether it asks before a tool. At every Outlook start it also takes out an approval of all its tools that you gave in an app yourself; one for a single tool stays. An app that cannot ask says so in its own line above. ")
                + "Either way, OutlookAI's own instructions tell the AI to ask you before it sends a mail.";
        }

        /// <summary>
        /// Brings every app to the settings now, on the thread pool, records each app's pass and repaints
        /// the lines when it is back. A call while one runs is kept and run once more afterwards.
        /// </summary>
        private void ReconcileClientsNow()
        {
            if (_clientsBusy)
            {
                _clientsAgain = true;
                return;
            }

            if (McpClientRegistrar.InstalledDirectory() == null)
            {
                RefreshApps(false);
                return;
            }

            _clientsBusy = true;
            SetAppsState("Bringing the AI apps to these settings...", false);
            RelayoutAfterTextChange();

            Task.Run(() =>
            {
                McpClientReconcileResult result = McpRegistrationService.ReconcileClients(McpClientPass.Settings);
                UiThread.Post(this, _disposedCustom, () =>
                {
                    _clientsBusy = false;
                    if (_clientsAgain)
                    {
                        _clientsAgain = false;
                        ReconcileClientsNow();
                        return;
                    }

                    // A pass whose own answer says what every app holds now is shown as it is; after any
                    // other, RegisterAI is asked.
                    if (result != null && result.Reading != null)
                        ShowReading(result.Reading);
                    else
                        RefreshApps(true);
                });
            });
        }

        /// <summary>Set while a first reading waits for the window's handle.</summary>
        private bool _appsRefreshWhenShown;

        /// <summary>Whether the reading that waits for the handle was asked for anew.</summary>
        private bool _appsAskWhenShown;

        /// <summary>
        /// Shows what every app holds: the shared reading when it is fresh and
        /// <paramref name="ask"/> is false, else a new one - RegisterAI's <c>status</c>, which writes
        /// nothing - taken on the thread pool and kept for the other processes too.
        /// </summary>
        private void RefreshApps(bool ask)
        {
            ShowApps();
            if (_clientsBusy)
                return;

            // The constructor refreshes before the window has a handle, and an answer from the thread
            // pool can only come back through one (UiThread.Post skips a control without it). So the
            // first reading starts once the handle is there.
            if (!IsHandleCreated)
            {
                if (!_appsRefreshWhenShown)
                {
                    _appsRefreshWhenShown = true;
                    _appsAskWhenShown = ask;
                    HandleCreated += RefreshAppsOnceShown;
                }
                else if (ask)
                {
                    _appsAskWhenShown = true;
                }

                SetAppsState("Asking RegisterAI what the AI apps hold...", false);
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

            var store = new RegistryMcpClientStatusStore();
            McpClientStatusReading kept;
            DateTime keptUtc;
            if (!ask && store.TryRead(out kept, out keptUtc) && McpClientStatusCache.IsFresh(keptUtc, DateTime.UtcNow))
            {
                ShowReading(kept);
                return;
            }

            _clientsBusy = true;
            SetAppsState("Asking RegisterAI what the AI apps hold...", false);
            RelayoutAfterTextChange();

            Task.Run(() =>
            {
                McpClientStatusReading reading;
                try
                {
                    reading = McpClientRegistrar.ReadStatus(installDir, RegisterAiTool.Under(installDir));
                    store.Write(reading, DateTime.UtcNow);
                }
                catch (Exception ex)
                {
                    reading = new McpClientStatusReading(RegisterAiTool.PathUnder(installDir), null, new RegisterAiProblem(ex.Message));
                }

                UiThread.Post(this, _disposedCustom, () =>
                {
                    _clientsBusy = false;
                    if (_clientsAgain)
                    {
                        _clientsAgain = false;
                        ReconcileClientsNow();
                        return;
                    }

                    ShowReading(reading);
                });
            });
        }

        private void RefreshAppsOnceShown(object sender, EventArgs e)
        {
            HandleCreated -= RefreshAppsOnceShown;
            _appsRefreshWhenShown = false;
            RefreshApps(_appsAskWhenShown);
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
                    text += Environment.NewLine + problem.Detail;
                if (reading.Document == null)
                {
                    if (problem == null)
                        text += Environment.NewLine + "OutlookAI could not ask RegisterAI what is registered: " + reading.Problem + ".";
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
        /// One switch and one line for every app, from RegisterAI's last answer and each app's last check. The rows are
        /// made anew only where the apps are others than the ones shown, so a switch keeps the focus when it is used.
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
                    row.Line.Text = lines[i].Text;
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

                ApplyThemeTo(_appRows);
            }
            finally
            {
                _appRows.ResumeLayout(true);
            }
        }

        /// <summary>When the apps were last checked, by setup, an Outlook start or this window.</summary>
        /// <param name="problem">What kept that check from its work, or null; it has a time too.</param>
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

        private void SetAppsState(string text, bool problem)
        {
            _appsProblem = problem;
            lblAppsState.Text = text;
            PaintAppLines();
        }

        /// <summary>The colours a theme switch would otherwise flatten.</summary>
        private void PaintAppLines()
        {
            if (lblAppsState != null)
                lblAppsState.ForeColor = _appsProblem ? ThemeService.StatusError : ThemeService.SecondaryText;
            foreach (AppRow row in _apps)
                row.Line.ForeColor = row.Problem ? ThemeService.StatusError : ThemeService.SecondaryText;
        }
    }
}
