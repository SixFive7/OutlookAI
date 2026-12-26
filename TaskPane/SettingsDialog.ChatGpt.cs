using System;
using System.Diagnostics;
using System.Globalization;
using System.Threading.Tasks;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>
    /// The AI apps tab: the Claude Code group, the ChatGPT group and the one box for both - one switch per
    /// app, on by default, the maintainer's answer of 2026-12-15 to Q250 and Q252, in his words: "I want
    /// registration (if enabled in the browserai settings and by default it is) to make sure the
    /// registration is re-done if need be on every install, update and launch so that it follows the
    /// settings as set in browserai"; and whether the apps run OutlookAI's tools without asking, one switch
    /// for every app and on by default, his answers of 2026-12-21 to BrowserAI's questions 231 and 232: "for
    /// every tool from every mcp on every harness for every llm registerd by RegisterAI". A change is stored
    /// (<see cref="McpClientSettingsStore"/>) and applied at once by the reconcile setup and every Outlook
    /// start run (<see cref="McpClientReconciler"/>), which writes only where an entry differs. The status
    /// lines are RegisterAI's own reading, and the record of the last check.
    /// <para>
    /// <b>RegisterAI runs when a person changes something or asks, not whenever the tab is shown.</b>
    /// Opening the window shows the reading every process of the user shares
    /// (<see cref="RegistryMcpClientStatusStore"/>) when it is at most <see cref="McpClientStatusCache.MaxAge"/>
    /// old, and takes a new one only when there is none.
    /// </para>
    /// <para>
    /// <b>Nothing here runs on the UI thread but the painting.</b> A reconcile runs RegisterAI, which reads
    /// both apps in under a second and may take up to its own budget per write, so it goes to the thread pool
    /// and its answer comes back through <see cref="UiThread.Post"/>. A change made while one runs starts
    /// another once it is back, so the last one always wins.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        private TabPage _tabApps;
        private GroupBox grpCodex;
        private Label lblCodexHelp;
        private CheckBox chkCodexRegistered;
        private GroupBox grpApproval;
        private CheckBox chkToolsWithoutAsking;
        private Label lblToolsWithoutAskingNote;
        private Label lblCodexState;
        private Label lblCodexLast;
        private Button btnCodexCheck;

        /// <summary>RegisterAI's reading of Claude Code's entry, in the Claude Code group.</summary>
        private Label lblClaudeRegisterAi;

        /// <summary>A RegisterAI run is going.</summary>
        private bool _clientsBusy;

        /// <summary>A change came in while one ran: run once more when it is back.</summary>
        private bool _clientsAgain;

        /// <summary>Whether the Codex line shows a problem, for its colour; kept so a theme switch keeps it.</summary>
        private bool _codexProblem;

        /// <summary>The RegisterAI version of the last reading shown, for the approval note.</summary>
        private string _registerAiVersion;

        /// <summary>Whether the RegisterAI of the last reading shown takes the options beside the command (<see cref="RegisterAiOptions.TakenBy"/>).</summary>
        private bool _registerAiTakesOptions;

        /// <summary>Whether that reading gave Claude Code's entry an approval word: a RegisterAI that sets it there too.</summary>
        private bool _claudeApprovalSet;

        /// <summary>Whether a reading has been shown at all, so the note does not claim what RegisterAI can do before it was asked.</summary>
        private bool _registerAiRead;

        private void BuildChatGptControls()
        {
            chkCodexRegistered = NewCheck("chkCodexRegistered", "Keep OutlookAI registered in the ChatGPT app");
            lblCodexHelp = NewLabel(
                "Registers the mail server in Codex, the ChatGPT app's agent, for your Windows user, so a new "
                + "conversation there can search and read your mail. While this is on, OutlookAI checks the entry "
                + "at every install, update and Outlook start and puts it back if need be; turned off, OutlookAI "
                + "removes its own entry and keeps it out. It never changes an entry it did not write.",
                LabelRole.Secondary, wrap: true);
            lblCodexHelp.Name = "lblCodexHelp";

            // Dynamic: red while there is something to fix, like the Claude Code line.
            lblCodexState = NewLabel("", LabelRole.Dynamic, wrap: true);
            lblCodexState.Name = "lblCodexState";

            lblCodexLast = NewLabel("", LabelRole.Secondary, wrap: true);
            lblCodexLast.Name = "lblCodexLast";
            lblCodexLast.Visible = false;

            btnCodexCheck = NewButton("Check again", "btnCodexCheck");

            grpCodex = NewGroup("grpCodex", "Mail server in the ChatGPT app (Codex)",
                                chkCodexRegistered, lblCodexHelp,
                                lblCodexState, lblCodexLast,
                                NewButtonRow("codexButtons", btnCodexCheck));

            // One switch for every app, ticked until a person clears it. Ticked as installed, it leaves a line
            // somebody wrote into an app by hand; a click ticks or clears it for good, in every app.
            chkToolsWithoutAsking = NewCheck("chkToolsWithoutAsking", "Let the AI apps run OutlookAI's tools without asking each time");
            lblToolsWithoutAskingNote = NewLabel("", LabelRole.Secondary, wrap: true);
            lblToolsWithoutAskingNote.Name = "lblToolsWithoutAskingNote";
            grpApproval = NewGroup("grpApproval", "Asking before OutlookAI's tools", chkToolsWithoutAsking, lblToolsWithoutAskingNote);

            lblClaudeRegisterAi = NewLabel("", LabelRole.Secondary, wrap: true);
            lblClaudeRegisterAi.Name = "lblClaudeRegisterAi";
            lblClaudeRegisterAi.Visible = false;

            chkCodexRegistered.CheckedChanged += (s, e) =>
            {
                if (!_updating)
                    ChangeClientSetting(McpClients.Codex, chkCodexRegistered.Checked);
            };
            chkToolsWithoutAsking.CheckedChanged += OnToolsWithoutAskingChanged;
            btnCodexCheck.Click += (s, e) => ReconcileClientsNow();
            ShowApprovalNote();
        }

        private void ApplyChatGptMetrics(int pad, int gap, int rowHeight)
        {
            grpCodex.Margin = new Padding(0, 0, 0, gap);
            grpApproval.Margin = new Padding(0, 0, 0, gap);
            lblCodexHelp.Margin = new Padding(0, 0, 0, gap);
            // Under the tick box's caption, as the Claude Code group's help is.
            lblToolsWithoutAskingNote.Margin = new Padding(Scaled(20), 0, 0, 0);
            lblCodexState.Margin = new Padding(0, 0, 0, gap);
            lblCodexLast.Margin = new Padding(0, 0, 0, gap);
            lblClaudeRegisterAi.Margin = new Padding(0, 0, 0, gap);
            SizeButton(btnCodexCheck, Scaled(120), rowHeight);
            btnCodexCheck.Margin = new Padding(0, gap, gap, 0);
        }

        /// <summary>Puts the stored settings in both switches and the approval box. Called with <c>_updating</c> set, so no change event writes.</summary>
        private void LoadClientSettings()
        {
            McpClientSettings settings = McpClientSettingsStore.Read();
            chkGlobalMcp.Checked = settings.ClaudeCode;
            chkCodexRegistered.Checked = settings.Codex;
            chkToolsWithoutAsking.Checked = settings.RunsToolsWithoutAsking;
            _toolsWithoutAskingChosen = settings.ToolsWithoutAsking.HasValue;
            ShowApprovalNote();
        }

        /// <summary>Whether a person has used the approval box, ever: until then a line written into an app by hand stays.</summary>
        private bool _toolsWithoutAskingChosen;

        /// <summary>Stores one app's switch and applies it now.</summary>
        private void ChangeClientSetting(string client, bool wanted)
        {
            if (!McpClientSettingsStore.WriteWanted(client, wanted))
                Debug.WriteLine("MCP client setting not stored: " + client);
            ReconcileClientsNow();
        }

        private void OnToolsWithoutAskingChanged(object sender, EventArgs e)
        {
            if (_updating)
                return;
            if (!McpClientSettingsStore.WriteToolsWithoutAsking(chkToolsWithoutAsking.Checked))
                Debug.WriteLine("Tools-without-asking setting not stored");
            _toolsWithoutAskingChosen = true;
            ShowApprovalNote();
            ReconcileClientsNow();
        }

        /// <summary>
        /// What the approval box does in each app with the RegisterAI this install has - the coordinator's wish of
        /// 2026-12-21: the text says what is true for each app, plainly, sending included, and how to switch it off.
        /// </summary>
        private void ShowApprovalNote()
        {
            if (lblToolsWithoutAskingNote == null)
                return;

            bool on = chkToolsWithoutAsking.Checked;
            string version = string.IsNullOrEmpty(_registerAiVersion) ? "" : " (" + _registerAiVersion + ")";
            string chatGpt;
            if (!_registerAiRead)
                chatGpt = "";
            else if (!_registerAiTakesOptions)
                chatGpt = "The RegisterAI this OutlookAI carries" + version + " cannot set this in any app yet, so each app asks as it is set to; OutlookAI applies "
                          + "this choice once it carries a RegisterAI that can. ";
            else if (on)
                chatGpt = "ChatGPT: Codex runs every OutlookAI tool without asking first, sending mail included. A rule you set in Codex "
                          + "for one tool, such as asking before send, stays until a later OutlookAI moves its mail server; RegisterAI then "
                          + "writes the entry anew without it. ";
            else
                chatGpt = "ChatGPT: Codex asks before OutlookAI's tools, unless you set it otherwise in Codex itself. ";

            string claude = !_registerAiRead || !_registerAiTakesOptions
                ? ""
                : _claudeApprovalSet
                    ? (on ? "Claude Code: runs every OutlookAI tool without asking first, sending mail included. "
                          : "Claude Code: asks before OutlookAI's tools, unless you set it otherwise in Claude Code itself. ")
                    : "Claude Code: asks as its own permission settings say; a later RegisterAI sets this there too. ";

            string kept = on && !_toolsWithoutAskingChosen
                ? "Ticked as installed: where somebody set an app by hand to ask, that stays until you use this box. "
                : "";
            lblToolsWithoutAskingNote.Text = chatGpt + claude + kept
                + "Either way, OutlookAI's own instructions tell the AI to ask you before it sends a mail. Clear the box to have the apps ask before each tool.";
        }

        /// <summary>An entry's approval word as a clause, or nothing where RegisterAI gave none.</summary>
        private static string ApprovalWords(string word)
        {
            if (word == null)
                return "";
            if (word == RegisterAiOptions.Approve)
                return " It runs OutlookAI's tools without asking.";
            if (word == RegisterAiOptions.NoLine)
                return " It says nothing about asking, so the app decides.";
            return " It asks as set by hand (\"" + word + "\").";
        }

        /// <summary>
        /// Brings every app to the settings now, on the thread pool, records each app's pass and repaints
        /// both groups when it is back. A call while one runs is kept and run once more afterwards.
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
                RefreshChatGpt(false);
                return;
            }

            _clientsBusy = true;
            btnCodexCheck.Enabled = false;
            SetCodexLine("Bringing Claude Code and the ChatGPT app to these settings...", false);
            RelayoutAfterTextChange();

            Task.Run(() =>
            {
                McpClientReconcileResult result = McpRegistrationService.ReconcileClients(McpClientPass.Settings);
                UiThread.Post(this, _disposedCustom, () =>
                {
                    _clientsBusy = false;
                    RefreshMcpLine();
                    if (_clientsAgain)
                    {
                        _clientsAgain = false;
                        ReconcileClientsNow();
                        return;
                    }

                    // A reconcile that wrote forgot the shared reading, since what an app holds changed;
                    // one that did not kept the reading it took, which is fresh.
                    if (result != null && result.Writes == 0)
                        ShowCodexReading(result.Reading);
                    else
                        RefreshChatGpt(true);
                });
            });
        }

        /// <summary>Set while a first reading waits for the window's handle.</summary>
        private bool _codexRefreshWhenShown;

        /// <summary>Whether the reading that waits for the handle was asked for anew.</summary>
        private bool _codexAskWhenShown;

        /// <summary>
        /// Shows what Codex and Claude Code hold: the shared reading when it is fresh and
        /// <paramref name="ask"/> is false, else a new one - RegisterAI's <c>status</c>, which writes
        /// nothing - taken on the thread pool and kept for the other processes too.
        /// </summary>
        private void RefreshChatGpt(bool ask)
        {
            ShowLastCodexPass();
            if (_clientsBusy)
                return;

            // The constructor refreshes before the window has a handle, and an answer from the thread
            // pool can only come back through one (UiThread.Post skips a control without it). So the
            // first reading starts once the handle is there.
            if (!IsHandleCreated)
            {
                if (!_codexRefreshWhenShown)
                {
                    _codexRefreshWhenShown = true;
                    _codexAskWhenShown = ask;
                    HandleCreated += RefreshChatGptOnceShown;
                }
                else if (ask)
                {
                    _codexAskWhenShown = true;
                }

                SetCodexLine("Asking RegisterAI what Codex holds...", false);
                return;
            }

            string installDir = McpClientRegistrar.InstalledDirectory();
            if (installDir == null)
            {
                SetCodexLine("No installed OutlookAI was found: setup records its folder, and there is none on this "
                             + "machine, so there is no RegisterAI to ask. A developer build registers nothing here.", true);
                btnCodexCheck.Enabled = false;
                lblClaudeRegisterAi.Visible = false;
                RelayoutAfterTextChange();
                return;
            }

            var store = new RegistryMcpClientStatusStore();
            McpClientStatusReading kept;
            DateTime keptUtc;
            if (!ask && store.TryRead(out kept, out keptUtc) && McpClientStatusCache.IsFresh(keptUtc, DateTime.UtcNow))
            {
                ShowCodexReading(kept);
                return;
            }

            _clientsBusy = true;
            btnCodexCheck.Enabled = false;
            SetCodexLine("Asking RegisterAI what Codex holds...", false);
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
                    reading = new McpClientStatusReading(RegisterAiTool.PathUnder(installDir), false, ex.Message, Array.Empty<McpClientReading>());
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

                    ShowCodexReading(reading);
                });
            });
        }

        private void RefreshChatGptOnceShown(object sender, EventArgs e)
        {
            HandleCreated -= RefreshChatGptOnceShown;
            _codexRefreshWhenShown = false;
            RefreshChatGpt(_codexAskWhenShown);
        }

        private void ShowCodexReading(McpClientStatusReading reading)
        {
            if (_disposedCustom || IsDisposed)
                return;

            try
            {
                ShowLastCodexPass();
                btnCodexCheck.Enabled = true;
                if (!reading.Answered)
                {
                    SetCodexLine("OutlookAI could not ask RegisterAI what is registered: " + reading.Problem
                                 + ". What Codex holds is unknown, which is not the same as nothing being registered.", true);
                    lblClaudeRegisterAi.Visible = false;
                    return;
                }

                McpClientReading codex = reading.For(McpClients.Codex);
                McpClientReading claude = reading.For(McpClients.ClaudeCode);
                _registerAiRead = true;
                _registerAiVersion = reading.Version;
                _registerAiTakesOptions = reading.TakesOptions;
                _claudeApprovalSet = claude != null && claude.ToolApproval != null;
                ShowApprovalNote();

                bool wanted = chkCodexRegistered.Checked;
                string state = codex == null ? "unknown" : codex.State;
                string text = McpClientRegistrar.Describe(codex) + Hint(McpClients.Codex, codex, wanted) + ApprovalWords(codex == null ? null : codex.ToolApproval);
                SetCodexLine(text, state == "ours-stale" || state == "foreign" || state == "unreadable"
                                   || (!wanted && (state == "ours" || state == "ours-stale")));

                lblClaudeRegisterAi.Text = claude == null
                    ? ""
                    : "RegisterAI reads: " + McpClientRegistrar.Describe(claude) + Hint(McpClients.ClaudeCode, claude, chkGlobalMcp.Checked) + ApprovalWords(claude.ToolApproval);
                lblClaudeRegisterAi.Visible = claude != null;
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

        /// <summary>What the next check does about a reading that differs from the settings, as a sentence, or nothing.</summary>
        private static string Hint(string client, McpClientReading reading, bool wanted)
        {
            if (reading == null)
                return "";

            bool found = !string.IsNullOrEmpty(reading.ClientPath);
            string again = client == McpClients.ClaudeCode ? " Apply now " : " Check again ";
            switch (reading.State)
            {
                case "absent":
                    if (!wanted)
                        return "";
                    return found
                        ? again + "registers it now; so does the next Outlook start."
                        : " OutlookAI registers itself there at the first Outlook start after it is installed.";
                case "ours-stale":
                    return wanted
                        ? (found ? again + "points it at this install." : "")
                        : (found ? again + "removes it." : "");
                case "ours":
                    return wanted ? "" : (found ? again + "removes it, as the switch says." : "");
                case "foreign":
                    return " To use this install instead, run '" + McpClientRegistrar.ManualRemoveCommand(client) + "'; OutlookAI registers itself at the next check.";
                case "unknown":
                    return found ? "" : " Once it is installed, OutlookAI registers itself there at the next Outlook start.";
                default:
                    return "";
            }
        }

        /// <summary>The record of Codex's last check, from setup, an Outlook start or this window.</summary>
        private void ShowLastCodexPass()
        {
            try
            {
                McpClientPassReport last = McpClientRecord.Read(McpClients.Codex);
                if (last == null)
                {
                    lblCodexLast.Visible = false;
                    return;
                }

                lblCodexLast.Text = "Last check (" + PassTime(last) + PassWords(last.Pass) + "): " + last.Detail;
                lblCodexLast.Visible = true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings Codex record: " + ex.Message);
                lblCodexLast.Visible = false;
            }
        }

        private static string PassTime(McpClientPassReport last)
        {
            return last.Utc == default(DateTime)
                ? ""
                : last.Utc.ToLocalTime().ToString("g", CultureInfo.CurrentCulture) + ", ";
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

        private void SetCodexLine(string text, bool problem)
        {
            _codexProblem = problem;
            lblCodexState.Text = text;
            PaintChatGptLines();
        }

        /// <summary>The one colour a theme switch would otherwise flatten.</summary>
        private void PaintChatGptLines()
        {
            if (lblCodexState != null)
                lblCodexState.ForeColor = _codexProblem ? ThemeService.StatusError : ThemeService.SecondaryText;
        }
    }
}
