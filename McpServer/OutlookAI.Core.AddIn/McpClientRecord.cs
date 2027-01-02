// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The record of the last pass, under <see cref="AddInServerContract.McpClientsKeyPath"/>: each app's in a subkey with
    /// RegisterAI's id for it, and what kept the pass as a whole from its work on the key itself. OutlookAI Settings and
    /// <c>outlook_health</c> show it. Never read to decide anything: what an app holds is in its own configuration, which RegisterAI
    /// reads. Never throws.
    /// </summary>
    public static class McpClientRecord
    {
        /// <summary>Records every app's report, and the problem of the pass as a whole, or that there was none.</summary>
        public static void Write(McpClientReconcileResult result)
        {
            try
            {
                foreach (McpClientPassReport report in result.Reports)
                    Write(report);
                if (result.Problem != null)
                {
                    Write(result.Problem);
                    return;
                }

                WindowsRegistry.Live.Delete(AddInServerContract.McpClientsKeyPath, AddInServerContract.McpClientLastOutcomeValueName);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
            }
        }

        private static void Write(McpClientPassReport report)
        {
            IWindowsRegistry registry = WindowsRegistry.Live;
            string keyPath = KeyPath(report.Client);
            registry.Write(keyPath, AddInServerContract.McpClientNameValueName, report.Name);
            registry.Write(keyPath, AddInServerContract.McpClientLastPassValueName, McpClientPassReport.Word(report.Pass));
            registry.Write(keyPath, AddInServerContract.McpClientLastOutcomeValueName, McpClientPassReport.Word(report.Outcome));
            registry.Write(keyPath, AddInServerContract.McpClientLastActionValueName, report.Action ?? "");
            registry.Write(keyPath, AddInServerContract.McpClientLastDetailValueName, report.Detail);
            if (report.Log == report.Detail)
                registry.Delete(keyPath, AddInServerContract.McpClientLastLogValueName);
            else
                registry.Write(keyPath, AddInServerContract.McpClientLastLogValueName, report.Log);
            registry.Write(keyPath, AddInServerContract.McpClientLastCommandValueName, report.Command ?? "");
            registry.Write(keyPath, AddInServerContract.McpClientLastPassUtcValueName, DateTime.SpecifyKind(report.Utc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture));
        }

        /// <summary>The last report recorded for every app that has one.</summary>
        public static IReadOnlyList<McpClientPassReport> ReadAll()
        {
            var reports = new List<McpClientPassReport>();
            foreach (string client in WindowsRegistry.Live.TryKeyNames(AddInServerContract.McpClientsKeyPath))
            {
                McpClientPassReport? report = Read(client);
                if (report != null)
                    reports.Add(report);
            }

            return reports;
        }

        /// <summary>What kept the last pass from doing its work in any app, or null.</summary>
        public static McpClientPassReport? ReadProblem()
        {
            return Read("");
        }

        /// <summary>The last report recorded for <paramref name="client"/>, or null when there is none.</summary>
        public static McpClientPassReport? Read(string client)
        {
            string? Text(string valueName) => WindowsRegistry.Live.TryReadText(KeyPath(client), valueName);

            McpClientPass? pass = McpClientPassReport.ParsePass(Text(AddInServerContract.McpClientLastPassValueName));
            McpClientOutcome? outcome = McpClientPassReport.ParseOutcome(Text(AddInServerContract.McpClientLastOutcomeValueName));
            if (!pass.HasValue || !outcome.HasValue)
                return null;
            DateTime.TryParse(Text(AddInServerContract.McpClientLastPassUtcValueName), CultureInfo.InvariantCulture,
                DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime utc);
            return new McpClientPassReport(
                client,
                Blank(Text(AddInServerContract.McpClientNameValueName)) ?? client,
                pass.Value,
                outcome.Value,
                Blank(Text(AddInServerContract.McpClientLastActionValueName)),
                Text(AddInServerContract.McpClientLastDetailValueName) ?? "",
                Blank(Text(AddInServerContract.McpClientLastCommandValueName)),
                utc,
                Blank(Text(AddInServerContract.McpClientLastLogValueName)));
        }

        private static string KeyPath(string client)
        {
            return client.Length == 0 ? AddInServerContract.McpClientsKeyPath : AddInServerContract.McpClientsKeyPath + "\\" + client;
        }

        /// <summary>Null for a value that is kept as empty because there is none.</summary>
        internal static string? Blank(string? value)
        {
            return string.IsNullOrEmpty(value) ? null : value;
        }
    }
}
