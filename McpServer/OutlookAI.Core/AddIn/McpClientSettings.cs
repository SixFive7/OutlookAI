// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The two apps OutlookAI knows by RegisterAI's id, each for something an earlier OutlookAI left behind: Claude
    /// Code for the add-in's old opt-in (<see cref="McpClientSettingsStore.From"/>) and the copy it kept of that app's
    /// configuration (<see cref="OldClaudeConfigCopy"/>), Codex for the time limits once
    /// written on its entry (<see cref="RegisterAiOptions.LimitsToTakeOff"/>). <b>No list of where OutlookAI
    /// registers, nor of the switches in OutlookAI Settings:</b> both come from RegisterAI (decided by the maintainer
    /// 2026-12-26: <i>"If at a later date we add more providers and harnesses to registerai I do not want to have to
    /// change the code of browserai or outlookai other than including the latest registerai."</i>).
    /// </summary>
    public static class McpClients
    {
        /// <summary>Claude Code.</summary>
        public const string ClaudeCode = "claude-code";

        /// <summary>Codex, the ChatGPT app's coding agent.</summary>
        public const string Codex = "codex";
    }

    /// <summary>
    /// What a person chose in OutlookAI Settings about the AI apps - the maintainer's model of 2026-12-15, in
    /// his words: <i>"I want registration (if enabled in the browserai settings and by default it is) to make
    /// sure the registration is re-done if need be on every install, update and launch so that it follows the
    /// settings as set in browserai. Communicate to outlookai that I want it to function there the same
    /// way."</i> OutlookAI registers in every app but the ones a person switched off, an app nobody here has heard of
    /// included; and one switch for all of them says whether they run OutlookAI's tools without asking.
    /// <see cref="McpClientReconciler"/> brings the apps to these.
    /// </summary>
    public sealed class McpClientSettings
    {
        public McpClientSettings(IEnumerable<string>? switchedOff = null, bool? toolsWithoutAsking = null, IEnumerable<string>? removalOwed = null)
        {
            SwitchedOff = (switchedOff ?? Enumerable.Empty<string>()).ToList();
            ToolsWithoutAsking = toolsWithoutAsking;
            RemovalOwed = SwitchedOff.Intersect(removalOwed ?? Enumerable.Empty<string>(), StringComparer.Ordinal).ToList();
        }

        /// <summary>The apps a person switched off, by RegisterAI's ids.</summary>
        public IReadOnlyList<string> SwitchedOff { get; }

        /// <summary>
        /// The switched-off apps OutlookAI still has to take its entry out of, whatever RegisterAI reads there
        /// (<see cref="AddInServerContract.McpClientRemovalOwedValueName"/>).
        /// </summary>
        public IReadOnlyList<string> RemovalOwed { get; }

        /// <summary>
        /// The one switch for every app, as a person left it: true, the apps run OutlookAI's tools without
        /// asking; false, OutlookAI takes that approval away again. Null while nobody used it, which is on:
        /// RegisterAI then approves where an app's entry says nothing of it, and a line somebody wrote there
        /// stays (<see cref="McpClientDefaults.ToolsWithoutAsking"/>).
        /// </summary>
        public bool? ToolsWithoutAsking { get; }

        /// <summary>Whether OutlookAI keeps itself registered in <paramref name="client"/>: in every app, unless a person switched it off.</summary>
        public bool Wants(string client)
        {
            return !SwitchedOff.Contains(client, StringComparer.Ordinal);
        }

        /// <summary>
        /// The approval switch in one word, for <c>outlook_health</c>: <c>approve</c> where a person turned it on,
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
    }

    /// <summary>The default of the approval switch. Every app is registered by default too: <see cref="McpClientSettings.Wants"/>.</summary>
    public static class McpClientDefaults
    {
        /// <summary>
        /// Every app runs OutlookAI's tools without asking until a person turns it off, <c>send</c> included.
        /// Decided by the maintainer 2026-12-21, in his words: <i>"I want this true for everything RegisterAI
        /// registers. All mcp servers all tools, all projects. So also outlookai."</i>, and the same day, for
        /// Claude Code too: <i>"for every tool from every mcp on every harness for every llm registerd by
        /// RegisterAI. Coordinate with outlookai to get this always works everywhere without asking setup
        /// across the board."</i> RegisterAI writes that default itself, in every app.
        /// </summary>
        public const bool ToolsWithoutAsking = true;
    }

    /// <summary>
    /// Where the settings live, under <see cref="AddInServerContract.McpClientsKeyPath"/>: read by setup's
    /// helper, the add-in and the mail server, written by OutlookAI Settings.
    /// </summary>
    public static class McpClientSettingsStore
    {
        /// <summary>
        /// The settings as stored, with the defaults where nothing is, to show them. Never throws: what cannot be read
        /// shows as its default.
        /// </summary>
        public static McpClientSettings Read()
        {
            return Read(toShow: true);
        }

        /// <summary>
        /// The settings as stored, to act on them. Throws where they cannot be read: taken for the defaults, a pass would
        /// register OutlookAI in an app a person switched off, and let it send without asking.
        /// </summary>
        public static McpClientSettings ReadToActOn()
        {
            return Read(toShow: false);
        }

        private static McpClientSettings Read(bool toShow)
        {
            var registered = new Dictionary<string, int>(StringComparer.Ordinal);
            var owed = new List<string>();
            int? legacy = null, toolsWithoutAsking = null;
            try
            {
                using (RegistryKey? mcp = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpKeyPath, writable: false))
                    legacy = mcp?.GetValue(AddInServerContract.McpGlobalRegistrationValueName) as int?;
                using (RegistryKey? clients = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath, writable: false))
                {
                    toolsWithoutAsking = clients?.GetValue(AddInServerContract.McpToolsWithoutAskingValueName) as int?;
                    foreach (string client in clients?.GetSubKeyNames() ?? Array.Empty<string>())
                    {
                        using (RegistryKey? key = clients!.OpenSubKey(client, writable: false))
                        {
                            if (key?.GetValue(AddInServerContract.McpClientRegisteredValueName) is int value)
                                registered[client] = value;
                            if (key?.GetValue(AddInServerContract.McpClientRemovalOwedValueName) is int still && still != 0)
                                owed.Add(client);
                        }
                    }
                }
            }
            catch (Exception ex) when (toShow && !(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings read: " + ex.Message);
            }

            return From(registered, legacy, toolsWithoutAsking, owed);
        }

        /// <summary>
        /// The settings from the stored values (pure, T1-pinned): each app's own switch by its id, where one was
        /// ever used. <paramref name="legacyClaudeCode"/> is the add-in's old opt-in, 1 on, 0 off, absent never
        /// asked: only its 0 carries over, and only while Claude Code's own switch was never set.
        /// </summary>
        public static McpClientSettings From(IReadOnlyDictionary<string, int> registered, int? legacyClaudeCode, int? toolsWithoutAsking, IEnumerable<string>? removalOwed = null)
        {
            List<string> off = registered.Where(pair => pair.Value == 0).Select(pair => pair.Key).ToList();
            if (legacyClaudeCode == 0 && !registered.ContainsKey(McpClients.ClaudeCode))
                off.Add(McpClients.ClaudeCode);
            return new McpClientSettings(off, toolsWithoutAsking.HasValue ? toolsWithoutAsking.Value != 0 : (bool?)null, removalOwed);
        }

        /// <summary>
        /// A person's switch for <paramref name="client"/>. Off is kept, with the removal the next pass owes; on is
        /// keeping nothing, Claude Code's old opt-in included, whose 0 would switch it off again. Never throws; false
        /// when it could not be written.
        /// </summary>
        public static bool WriteWanted(string client, bool wanted)
        {
            string keyPath = AddInServerContract.McpClientsKeyPath + "\\" + client;
            if (!wanted)
                return Write(keyPath, AddInServerContract.McpClientRegisteredValueName, false) && Write(keyPath, AddInServerContract.McpClientRemovalOwedValueName, true);
            return Delete(keyPath, AddInServerContract.McpClientRegisteredValueName)
                && Delete(keyPath, AddInServerContract.McpClientRemovalOwedValueName)
                && (client != McpClients.ClaudeCode || Delete(AddInServerContract.McpKeyPath, AddInServerContract.McpGlobalRegistrationValueName));
        }

        /// <summary>Records whether the next pass still owes <paramref name="client"/>, which is off, a removal. Never throws; false when it could not be written.</summary>
        public static bool WriteRemovalOwed(string client, bool owed)
        {
            string keyPath = AddInServerContract.McpClientsKeyPath + "\\" + client;
            return owed
                ? Write(keyPath, AddInServerContract.McpClientRemovalOwedValueName, true)
                : Delete(keyPath, AddInServerContract.McpClientRemovalOwedValueName);
        }

        /// <summary>Records whether every app runs OutlookAI's tools without asking. Never throws; false when it could not be written.</summary>
        public static bool WriteToolsWithoutAsking(bool withoutAsking)
        {
            return Write(AddInServerContract.McpClientsKeyPath, AddInServerContract.McpToolsWithoutAskingValueName, withoutAsking);
        }

        /// <summary>Deletes one value; there being none, or no key, is done already.</summary>
        private static bool Delete(string keyPath, string valueName)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(keyPath, writable: true))
                    key?.DeleteValue(valueName, throwOnMissingValue: false);
                return true;
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client setting delete: " + ex.Message);
                return false;
            }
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
    }
}
