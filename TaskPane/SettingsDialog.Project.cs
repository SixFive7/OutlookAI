// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Text;
using System.Windows.Forms;
using OutlookAI.Core.AddIn;
using OutlookAI.Services;

namespace OutlookAI.TaskPane
{
    /// <summary>The group on the AI apps tab that puts the mail server in one Claude Code project.</summary>
    public partial class SettingsDialog
    {
        // On the AI apps tab, below the switches of every app (SettingsDialog.AiApps.cs).
        private GroupBox grpClaude;

        private Button btnAddProject;
        private Button btnCopyCommand;

        /// <summary>
        /// The installed mail server's full path, or "" where there is none; refreshed by <see cref="RefreshFromState"/>.
        /// </summary>
        private string _resolvedServerPath = "";

        private void BuildProjectControls()
        {
            btnAddProject = NewButton("Add to a specific project…", "btnAddProject");
            btnCopyCommand = NewButton("Copy CLI command", "btnCopyCommand");
            grpClaude = NewGroup("grpClaude", "Mail server in one Claude Code project",
                                 lblProjectHelp,
                                 NewButtonRow("claudeButtons", btnAddProject, btnCopyCommand));

            btnAddProject.Click += OnAddProject;
            btnCopyCommand.Click += OnCopyCommand;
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
    }
}
