// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.IO;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// OutlookAI's mail server in the AI apps on this PC, from the add-in's side: every app kept as OutlookAI Settings say
    /// (<see cref="McpClientReconciler"/>), and the <c>.mcp.json</c> of one project, which a button in the settings window writes
    /// (<see cref="McpProjectConfig"/>). It uses no Outlook object, so it may run on a worker thread.
    /// </summary>
    internal static class McpRegistrationService
    {
        /// <summary>
        /// Brings every app to what OutlookAI Settings say. Only an install that setup recorded is registered: nobody is asked first,
        /// so a developer build must never register its own server. Never throws; null when it could not run at all. Not on the UI
        /// thread: it runs RegisterAI, and at an Outlook start it first waits for the download of the mail server's .NET runtime where
        /// that is missing.
        /// </summary>
        internal static McpClientReconcileResult ReconcileClients(McpClientPass pass)
        {
            try
            {
                return McpClientReconciler.Run(pass);
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP client reconcile: " + ex.Message);
                return null;
            }
            finally
            {
                if (pass == McpClientPass.Launch)
                    WriteStartupMarker(DateTime.UtcNow);
            }
        }

        /// <summary>
        /// When the pass of an Outlook start was done, failed or not. Nothing in the product reads it: the testbed's
        /// <c>Install-OutlookAIAddIn.ps1</c> looks for it as a sign that the add-in started.
        /// </summary>
        private static void WriteStartupMarker(DateTime utc)
        {
            WindowsRegistry.Live.TryWrite(AddInServerContract.McpKeyPath, AddInServerContract.McpLastReconcileUtcValueName, utc.ToString("o", CultureInfo.InvariantCulture));
        }

        /// <summary>
        /// Puts the mail server into the <c>.mcp.json</c> of one project, which the person picked
        /// (<see cref="McpProjectConfig.TryAddServer"/>). Never throws.
        /// </summary>
        internal static bool TryRegisterInProject(string folderPath, out string configPath, out string command, out string error)
        {
            string serverPath = ResolveInstalledServerPath();
            if (serverPath != null)
                return McpProjectConfig.TryAddServer(folderPath, serverPath, out configPath, out command, out error);

            configPath = "";
            command = "";
            error = "The OutlookAI mail server was not found next to the installed add-in, so there is nothing to register.";
            return false;
        }

        /// <summary>How far up from this assembly to look for the McpServer folder. An installed add-in lies beside it.</summary>
        private const int ServerSearchParentLevels = 4;

        /// <summary>The installed server's program, or null when there is none: under the folder setup recorded, else near this assembly.</summary>
        internal static string ResolveInstalledServerPath()
        {
            try
            {
                string installDir = McpClientRegistrar.InstalledDirectory();
                if (installDir != null)
                {
                    string candidate = McpClientRegistrar.ServerPathUnder(installDir);
                    if (File.Exists(candidate))
                        return Path.GetFullPath(candidate);
                }

                string dir = Path.GetDirectoryName(typeof(McpRegistrationService).Assembly.Location);
                for (int i = 0; i < ServerSearchParentLevels && !string.IsNullOrEmpty(dir); i++)
                {
                    string candidate = McpClientRegistrar.ServerPathUnder(dir);
                    if (File.Exists(candidate))
                        return Path.GetFullPath(candidate);
                    dir = Path.GetDirectoryName(dir);
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Debug.WriteLine("MCP server path resolve: " + ex.Message);
            }

            return null;
        }
    }
}
