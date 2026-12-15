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
    /// The ChatGPT tab: the mail server's entry in Codex, the ChatGPT app's agent, which setup makes
    /// through RegisterAI on every install and update and removes on uninstall (Q246, decided by the
    /// maintainer 2026-12-15: "do it the same as browserai"). Register and Remove run the same pass as
    /// setup (<see cref="McpClientRegistrar"/>), and the status line is RegisterAI's own reading. The
    /// Claude Code group gets one line from the same reading, so each app's entry is shown where that
    /// app is managed.
    /// <para>
    /// <b>RegisterAI runs when a person asks, not whenever the tab is shown.</b> Opening the window shows
    /// the reading every process of the user shares (<see cref="RegistryMcpClientStatusStore"/>) when it is
    /// at most <see cref="McpClientStatusCache.MaxAge"/> old, and takes a new one only when there is none;
    /// Check again, Register and Remove always take one, and write it there for <c>outlook_health</c>.
    /// </para>
    /// <para>
    /// <b>Nothing here runs on the UI thread but the painting.</b> RegisterAI starts Codex's command
    /// line, which takes about a second and may take up to its own budget, so every run goes to the
    /// thread pool and its answer comes back through <see cref="UiThread.Post"/>. While one runs the
    /// buttons are off, so two passes cannot cross.
    /// </para>
    /// <para>
    /// <b>Register passes no <c>--replace</c></b> - where BrowserAI's page does - because Codex builds a
    /// fresh entry on every add and so drops the timeouts and tool approvals a person set on it
    /// (measured 2026-12-15). A current entry is left exactly as it is.
    /// </para>
    /// </summary>
    public partial class SettingsDialog
    {
        private TabPage _tabChatGpt;
        private GroupBox grpCodex;
        private Label lblCodexHelp;
        private Label lblCodexState;
        private Label lblCodexLast;
        private Button btnCodexRegister;
        private Button btnCodexRemove;
        private Button btnCodexCheck;

        /// <summary>RegisterAI's reading of Claude Code's entry, in the Claude Code group.</summary>
        private Label lblClaudeRegisterAi;

        /// <summary>A RegisterAI run is going: the buttons stay off until it is back.</summary>
        private bool _codexBusy;

        /// <summary>Whether the Codex line shows a problem, for its colour; kept so a theme switch keeps it.</summary>
        private bool _codexProblem;

        private void BuildChatGptControls()
        {
            lblCodexHelp = NewLabel(
                "Registers the mail server in Codex, the ChatGPT app's agent, for your Windows user, so a new "
                + "conversation there can search and read your mail. Setup does this when it installs or updates "
                + "OutlookAI, and the uninstaller removes it. OutlookAI never changes an entry it did not write.",
                LabelRole.Secondary, wrap: true);
            lblCodexHelp.Name = "lblCodexHelp";

            // Dynamic: red while there is something to fix, like the Claude Code line.
            lblCodexState = NewLabel("", LabelRole.Dynamic, wrap: true);
            lblCodexState.Name = "lblCodexState";

            lblCodexLast = NewLabel("", LabelRole.Secondary, wrap: true);
            lblCodexLast.Name = "lblCodexLast";
            lblCodexLast.Visible = false;

            btnCodexRegister = NewButton("Register", "btnCodexRegister");
            btnCodexRemove = NewButton("Remove", "btnCodexRemove");
            btnCodexCheck = NewButton("Check again", "btnCodexCheck");

            grpCodex = NewGroup("grpCodex", "Mail server in the ChatGPT app (Codex)",
                                lblCodexHelp, lblCodexState, lblCodexLast,
                                NewButtonRow("codexButtons", btnCodexRegister, btnCodexRemove, btnCodexCheck));

            lblClaudeRegisterAi = NewLabel("", LabelRole.Secondary, wrap: true);
            lblClaudeRegisterAi.Name = "lblClaudeRegisterAi";
            lblClaudeRegisterAi.Visible = false;

            btnCodexRegister.Click += (s, e) => RunCodexPass(McpClientPass.SettingsRegister);
            btnCodexRemove.Click += (s, e) => RunCodexPass(McpClientPass.SettingsRemove);
            btnCodexCheck.Click += (s, e) => RefreshChatGpt(true);
        }

        private void ApplyChatGptMetrics(int pad, int gap, int rowHeight)
        {
            grpCodex.Margin = new Padding(0, 0, 0, gap);
            lblCodexHelp.Margin = new Padding(0, 0, 0, gap);
            lblCodexState.Margin = new Padding(0, 0, 0, gap);
            lblCodexLast.Margin = new Padding(0, 0, 0, gap);
            lblClaudeRegisterAi.Margin = new Padding(0, 0, 0, gap);
            foreach (Button button in new[] { btnCodexRegister, btnCodexRemove, btnCodexCheck })
            {
                SizeButton(button, Scaled(120), rowHeight);
                button.Margin = new Padding(0, gap, gap, 0);
            }
        }

        /// <summary>Set while a first reading waits for the window's handle.</summary>
        private bool _codexRefreshWhenShown;

        /// <summary>
        /// Shows what Codex and Claude Code hold: the shared reading when it is fresh and
        /// <paramref name="ask"/> is false, else a new one taken on the thread pool and kept for the
        /// other processes too.
        /// </summary>
        private void RefreshChatGpt(bool ask)
        {
            ShowLastCodexPass();
            if (_codexBusy)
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

                SetCodexButtons(false);
                SetCodexLine("Asking RegisterAI what Codex holds...", false);
                return;
            }

            string installDir = McpClientRegistrar.InstalledDirectory();
            if (installDir == null)
            {
                SetCodexLine("No installed OutlookAI was found: setup records its folder, and there is none on this "
                             + "machine, so there is no RegisterAI to ask. A developer build registers nothing here.", true);
                SetCodexButtons(false);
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

            _codexBusy = true;
            SetCodexButtons(false);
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

                UiThread.Post(this, _disposedCustom, () => ShowCodexReading(reading));
            });
        }

        /// <summary>Whether the reading that waits for the handle was asked for with Check again.</summary>
        private bool _codexAskWhenShown;

        private void RefreshChatGptOnceShown(object sender, EventArgs e)
        {
            HandleCreated -= RefreshChatGptOnceShown;
            _codexRefreshWhenShown = false;
            RefreshChatGpt(_codexAskWhenShown);
        }

        /// <summary>Register or Remove, on the thread pool; then the record, the answer and a fresh reading.</summary>
        private void RunCodexPass(McpClientPass pass)
        {
            if (_codexBusy)
                return;

            string installDir = McpClientRegistrar.InstalledDirectory();
            if (installDir == null)
            {
                RefreshChatGpt(false);
                return;
            }

            _codexBusy = true;
            SetCodexButtons(false);
            SetCodexLine(pass == McpClientPass.SettingsRemove ? "Removing the mail server from Codex..." : "Registering the mail server in Codex...", false);
            RelayoutAfterTextChange();

            Task.Run(() =>
            {
                McpClientPassReport report = McpClientRegistrar.ApplyToCodex(
                    pass, installDir, RegisterAiTool.Under(installDir), ServerDotnetRuntime.IsAvailable, DateTime.UtcNow);
                McpClientRecord.Write(McpClients.Codex, report);
                UiThread.Post(this, _disposedCustom, () =>
                {
                    _codexBusy = false;
                    // The reading that follows repaints the state line - a new one, since the pass may
                    // have changed what Codex holds; the pass's own sentence stays on the "last change"
                    // line, from the record just written.
                    RefreshChatGpt(true);
                });
            });
        }

        private void ShowCodexReading(McpClientStatusReading reading)
        {
            if (_disposedCustom || IsDisposed)
                return;

            _codexBusy = false;
            try
            {
                if (!reading.Answered)
                {
                    SetCodexLine("OutlookAI could not ask RegisterAI what is registered: " + reading.Problem
                                 + ". What Codex holds is unknown, which is not the same as nothing being registered.", true);
                    lblClaudeRegisterAi.Visible = false;
                    SetCodexButtons(true);
                    return;
                }

                McpClientReading codex = reading.For(McpClients.Codex);
                string state = codex == null ? "unknown" : codex.State;
                string text = McpClientRegistrar.Describe(codex);
                switch (state)
                {
                    case "absent":
                        text += " Click Register to add it.";
                        break;
                    case "ours-stale":
                        text += " Click Register to point it at this install.";
                        break;
                    case "foreign":
                        text += " To use this install instead, run '" + McpClientRegistrar.ManualRemoveCommand + "' and click Register.";
                        break;
                    case "unknown":
                        text += " Once the ChatGPT app with Codex is installed, click Register.";
                        break;
                }

                SetCodexLine(text, state == "ours-stale" || state == "foreign" || state == "unreadable");

                McpClientReading claude = reading.For(McpClients.ClaudeCode);
                lblClaudeRegisterAi.Text = claude == null ? "" : "RegisterAI reads: " + McpClientRegistrar.Describe(claude);
                lblClaudeRegisterAi.Visible = claude != null;

                SetCodexButtons(true);
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings Codex reading: " + ex.Message);
            }
            finally
            {
                RelayoutAfterTextChange();
            }
        }

        /// <summary>The record of the last pass, from setup or from this window.</summary>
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

                string when = last.Utc == default(DateTime)
                    ? ""
                    : last.Utc.ToLocalTime().ToString("g", CultureInfo.CurrentCulture) + ", ";
                lblCodexLast.Text = "Last change (" + when + PassWords(last.Pass) + "): " + last.Detail;
                lblCodexLast.Visible = true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Settings Codex record: " + ex.Message);
                lblCodexLast.Visible = false;
            }
        }

        private static string PassWords(McpClientPass pass)
        {
            switch (pass)
            {
                case McpClientPass.Install: return "when OutlookAI was installed";
                case McpClientPass.Update: return "when OutlookAI was updated";
                case McpClientPass.Uninstall: return "when OutlookAI was uninstalled";
                case McpClientPass.SettingsRegister: return "Register in this window";
                default: return "Remove in this window";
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

        private void SetCodexButtons(bool enabled)
        {
            btnCodexRegister.Enabled = enabled && !_codexBusy;
            btnCodexRemove.Enabled = enabled && !_codexBusy;
            btnCodexCheck.Enabled = !_codexBusy;
        }
    }
}
