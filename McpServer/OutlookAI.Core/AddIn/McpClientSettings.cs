using System;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What OutlookAI keeps each app at - the maintainer's model of 2026-12-15, in his words: <i>"I want
    /// registration (if enabled in the browserai settings and by default it is) to make sure the
    /// registration is re-done if need be on every install, update and launch so that it follows the
    /// settings as set in browserai. Communicate to outlookai that I want it to function there the same
    /// way."</i> One switch per app; one for every app at once, whether it runs OutlookAI's tools without
    /// asking; and for Codex its two timeouts. Every switch starts on.
    /// <see cref="McpClientReconciler"/> brings each app's entry to these, writing only where it differs.
    /// </summary>
    public sealed class McpClientSettings
    {
        public McpClientSettings(bool claudeCode, bool codex, bool? toolsWithoutAsking, int? codexStartupTimeoutSeconds, int? codexToolTimeoutSeconds)
        {
            ClaudeCode = claudeCode;
            Codex = codex;
            ToolsWithoutAsking = toolsWithoutAsking;
            CodexStartupTimeoutSeconds = codexStartupTimeoutSeconds;
            CodexToolTimeoutSeconds = codexToolTimeoutSeconds;
        }

        /// <summary>Whether OutlookAI keeps itself registered in Claude Code.</summary>
        public bool ClaudeCode { get; }

        /// <summary>Whether OutlookAI keeps itself registered in Codex, the ChatGPT app's agent.</summary>
        public bool Codex { get; }

        /// <summary>
        /// The one switch for every app, as a person left it: true, the apps run OutlookAI's tools without
        /// asking; false, OutlookAI takes that approval away again. Null while nobody used it, which is on:
        /// RegisterAI then approves where an app's entry says nothing of it, and a line somebody wrote there
        /// stays (<see cref="McpClientDefaults.ToolsWithoutAsking"/>).
        /// </summary>
        public bool? ToolsWithoutAsking { get; }

        /// <summary>The least Codex's <c>startup_timeout_sec</c> may be for the entry, in seconds, or null to leave it as it is.</summary>
        public int? CodexStartupTimeoutSeconds { get; }

        /// <summary>The least Codex's <c>tool_timeout_sec</c> may be for the entry, in seconds, or null to leave it as it is.</summary>
        public int? CodexToolTimeoutSeconds { get; }

        /// <summary>Whether OutlookAI keeps itself registered in <paramref name="client"/>.</summary>
        public bool Wants(string client)
        {
            if (string.Equals(client, McpClients.ClaudeCode, StringComparison.Ordinal))
                return ClaudeCode;
            if (string.Equals(client, McpClients.Codex, StringComparison.Ordinal))
                return Codex;
            return false;
        }

        /// <summary>
        /// That switch in one word, for <c>outlook_health</c>: <c>approve</c> where a person turned it on,
        /// <c>unset</c> where a person turned it off - the words OutlookAI passes RegisterAI - and
        /// <see cref="NobodyChose"/> while nobody used it.
        /// </summary>
        public string ToolApprovalWord
        {
            get
            {
                return ToolsWithoutAsking.HasValue
                    ? (ToolsWithoutAsking.Value ? RegisterAiOptions.Approve : RegisterAiOptions.Unset)
                    : NobodyChose;
            }
        }

        /// <summary>The word for a switch nobody used, which is on.</summary>
        public const string NobodyChose = "default";

        /// <summary>Whether that switch shows on. It starts on, and only a person turns it off.</summary>
        public bool RunsToolsWithoutAsking
        {
            get { return ToolsWithoutAsking ?? McpClientDefaults.ToolsWithoutAsking; }
        }

        /// <summary>These settings with every app kept out: the uninstaller's.</summary>
        public static McpClientSettings NoneWanted
        {
            get { return new McpClientSettings(false, false, null, null, null); }
        }
    }

    /// <summary>The defaults, in one place. Each is a decision.</summary>
    public static class McpClientDefaults
    {
        /// <summary>Every app is on until a person turns it off: "and by default it is".</summary>
        public const bool Registered = true;

        /// <summary>
        /// Every app runs OutlookAI's tools without asking until a person turns it off, <c>send</c> included.
        /// Decided by the maintainer 2026-12-21, in his words: <i>"I want this true for everything RegisterAI
        /// registers. All mcp servers all tools, all projects. So also outlookai."</i>, and the same day, for
        /// Claude Code too: <i>"for every tool from every mcp on every harness for every llm registerd by
        /// RegisterAI. Coordinate with outlookai to get this always works everywhere without asking setup
        /// across the board."</i> RegisterAI writes that default itself, in the apps it can.
        /// </summary>
        public const bool ToolsWithoutAsking = true;

        /// <summary>
        /// How long Codex waits for the mail server to start: its answer to <c>initialize</c>, in seconds.
        /// </summary>
        public const int CodexStartupTimeoutSeconds = 60;

        /// <summary>
        /// How long Codex waits for one tool call of OutlookAI's, in seconds.
        /// </summary>
        public const int CodexToolTimeoutSeconds = 700;
    }

    /// <summary>
    /// Where the settings live, under <see cref="AddInServerContract.McpClientsKeyPath"/>: read by setup's
    /// helper, the add-in and the mail server, written by OutlookAI Settings. Reading never throws: a key
    /// that cannot be read gives the defaults.
    /// </summary>
    public static class McpClientSettingsStore
    {
        /// <summary>The settings as stored, with the defaults where nothing is.</summary>
        public static McpClientSettings Read()
        {
            int? claudeCode = null, codex = null, legacy = null, toolsWithoutAsking = null;
            try
            {
                using (RegistryKey? mcp = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpKeyPath, writable: false))
                    legacy = mcp?.GetValue(AddInServerContract.McpGlobalRegistrationValueName) as int?;
                using (RegistryKey? clients = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath, writable: false))
                    toolsWithoutAsking = clients?.GetValue(AddInServerContract.McpToolsWithoutAskingValueName) as int?;
                claudeCode = ReadRegistered(McpClients.ClaudeCode);
                codex = ReadRegistered(McpClients.Codex);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings read: " + ex.Message);
            }

            return From(claudeCode, legacy, codex, toolsWithoutAsking);
        }

        /// <summary>
        /// The settings from the stored values (pure, T1-pinned). <paramref name="legacyClaudeCode"/> is the
        /// add-in's old opt-in, 1 on, 0 off, absent never asked: only its 0 carries over, and only while
        /// Claude Code's own switch was never set.
        /// </summary>
        public static McpClientSettings From(int? claudeCode, int? legacyClaudeCode, int? codex, int? toolsWithoutAsking)
        {
            bool claude = claudeCode.HasValue ? claudeCode.Value != 0 : legacyClaudeCode != 0 && McpClientDefaults.Registered;
            bool chatGpt = codex.HasValue ? codex.Value != 0 : McpClientDefaults.Registered;
            bool? withoutAsking = toolsWithoutAsking.HasValue ? toolsWithoutAsking.Value != 0 : (bool?)null;
            return new McpClientSettings(claude, chatGpt, withoutAsking, McpClientDefaults.CodexStartupTimeoutSeconds, McpClientDefaults.CodexToolTimeoutSeconds);
        }

        /// <summary>Records whether OutlookAI keeps itself registered in <paramref name="client"/>. Never throws; false when it could not be written.</summary>
        public static bool WriteWanted(string client, bool wanted)
        {
            return Write(AddInServerContract.McpClientsKeyPath + "\\" + client, AddInServerContract.McpClientRegisteredValueName, wanted);
        }

        /// <summary>Records whether every app runs OutlookAI's tools without asking. Never throws; false when it could not be written.</summary>
        public static bool WriteToolsWithoutAsking(bool withoutAsking)
        {
            return Write(AddInServerContract.McpClientsKeyPath, AddInServerContract.McpToolsWithoutAskingValueName, withoutAsking);
        }

        private static bool Write(string keyPath, string valueName, bool on)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(keyPath))
                {
                    if (key == null)
                        return false;
                    key.SetValue(valueName, on ? 1 : 0, RegistryValueKind.DWord);
                    return true;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client setting write: " + ex.Message);
                return false;
            }
        }

        private static int? ReadRegistered(string client)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client, writable: false))
                return key?.GetValue(AddInServerContract.McpClientRegisteredValueName) as int?;
        }
    }
}
