using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// What OutlookAI keeps each app at - the maintainer's model of 2026-12-15, in his words: <i>"I want
    /// registration (if enabled in the browserai settings and by default it is) to make sure the
    /// registration is re-done if need be on every install, update and launch so that it follows the
    /// settings as set in browserai. Communicate to outlookai that I want it to function there the same
    /// way."</i> One switch per app, on by default, and for Codex its approval line and its two timeouts.
    /// <see cref="McpClientReconciler"/> brings each app's entry to these, writing only where it differs.
    /// </summary>
    public sealed class McpClientSettings
    {
        public McpClientSettings(bool claudeCode, bool codex, string? codexToolApproval, int? codexStartupTimeoutSeconds, int? codexToolTimeoutSeconds)
        {
            ClaudeCode = claudeCode;
            Codex = codex;
            CodexToolApproval = codexToolApproval;
            CodexStartupTimeoutSeconds = codexStartupTimeoutSeconds;
            CodexToolTimeoutSeconds = codexToolTimeoutSeconds;
        }

        /// <summary>Whether OutlookAI keeps itself registered in Claude Code.</summary>
        public bool ClaudeCode { get; }

        /// <summary>Whether OutlookAI keeps itself registered in Codex, the ChatGPT app's agent.</summary>
        public bool Codex { get; }

        /// <summary>
        /// The approval mode for Codex's <c>default_tools_approval_mode</c> line - a word of
        /// <see cref="RegisterAiCodexOptions.ToolApprovalWords"/>, or <see cref="RegisterAiCodexOptions.Unset"/>
        /// to keep the line out - or null to leave the line as it is.
        /// </summary>
        public string? CodexToolApproval { get; }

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

        /// <summary>Whether any Codex setting beyond the entry itself is set.</summary>
        public bool HasCodexOptions
        {
            get { return CodexToolApproval != null || CodexStartupTimeoutSeconds.HasValue || CodexToolTimeoutSeconds.HasValue; }
        }

        /// <summary>These settings with every app kept out: the uninstaller's.</summary>
        public static McpClientSettings NoneWanted
        {
            get { return new McpClientSettings(false, false, null, null, null); }
        }
    }

    /// <summary>
    /// The defaults, in one place. Each is a decision; where none has been made, the value leaves the app
    /// as it is.
    /// </summary>
    public static class McpClientDefaults
    {
        /// <summary>Every app is on until a person turns it off: "and by default it is".</summary>
        public const bool Registered = true;

        /// <summary>
        /// Codex's approval line when nobody chose: null, which leaves it as it is. BrowserAI's question
        /// 231 - off by default, or on for everyone - is the maintainer's, and OutlookAI follows his answer
        /// there (the coordinator, 2026-12-15). Until then a line written by hand, his PC's among them,
        /// stays.
        /// </summary>
        public static readonly string? CodexToolApproval = null;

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
            int? claudeCode = null, codex = null, legacy = null;
            string? toolApproval = null;
            try
            {
                using (RegistryKey? mcp = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpKeyPath, writable: false))
                    legacy = mcp?.GetValue(AddInServerContract.McpGlobalRegistrationValueName) as int?;
                claudeCode = ReadDword(McpClients.ClaudeCode, AddInServerContract.McpClientRegisteredValueName);
                codex = ReadDword(McpClients.Codex, AddInServerContract.McpClientRegisteredValueName);
                toolApproval = ReadString(McpClients.Codex, AddInServerContract.McpClientToolApprovalValueName);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client settings read: " + ex.Message);
            }

            return From(claudeCode, legacy, codex, toolApproval);
        }

        /// <summary>
        /// The settings from the stored values (pure, T1-pinned). <paramref name="legacyClaudeCode"/> is the
        /// add-in's old opt-in, 1 on, 0 off, absent never asked: only its 0 carries over, and only while
        /// Claude Code's own switch was never set. A word Codex does not know for the approval line is
        /// ignored, which leaves the line as it is.
        /// </summary>
        public static McpClientSettings From(int? claudeCode, int? legacyClaudeCode, int? codex, string? toolApproval)
        {
            bool claude = claudeCode.HasValue ? claudeCode.Value != 0 : legacyClaudeCode != 0 && McpClientDefaults.Registered;
            bool chatGpt = codex.HasValue ? codex.Value != 0 : McpClientDefaults.Registered;
            string? approval = RegisterAiCodexOptions.IsToolApprovalValue(toolApproval) ? toolApproval : McpClientDefaults.CodexToolApproval;
            return new McpClientSettings(claude, chatGpt, approval, McpClientDefaults.CodexStartupTimeoutSeconds, McpClientDefaults.CodexToolTimeoutSeconds);
        }

        /// <summary>Records whether OutlookAI keeps itself registered in <paramref name="client"/>. Never throws; false when it could not be written.</summary>
        public static bool WriteWanted(string client, bool wanted)
        {
            return Write(client, key => key.SetValue(AddInServerContract.McpClientRegisteredValueName, wanted ? 1 : 0, RegistryValueKind.DWord));
        }

        /// <summary>Records Codex's approval line, or with null leaves it to the default again. Never throws; false when it could not be written.</summary>
        public static bool WriteCodexToolApproval(string? value)
        {
            if (value != null && !RegisterAiCodexOptions.IsToolApprovalValue(value))
                return false;
            return Write(McpClients.Codex, key =>
            {
                if (value == null)
                    key.DeleteValue(AddInServerContract.McpClientToolApprovalValueName, throwOnMissingValue: false);
                else
                    key.SetValue(AddInServerContract.McpClientToolApprovalValueName, value, RegistryValueKind.String);
            });
        }

        private static bool Write(string client, Action<RegistryKey> write)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client))
                {
                    if (key == null)
                        return false;
                    write(key);
                    return true;
                }
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                System.Diagnostics.Debug.WriteLine("MCP client setting write: " + ex.Message);
                return false;
            }
        }

        private static int? ReadDword(string client, string name)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client, writable: false))
                return key?.GetValue(name) as int?;
        }

        private static string? ReadString(string client, string name)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client, writable: false))
                return key?.GetValue(name) as string;
        }
    }

    /// <summary>
    /// THE SEAM FOR REGISTERAI 0.4.0 (the coordinator, 2026-12-15): the options that set Codex's approval
    /// line and timeouts, in one place. RegisterAI 0.3.0, which this OutlookAI carries, has none of them,
    /// and refuses a command line it does not know - so they are passed only to a RegisterAI that has them
    /// (<see cref="TakenBy"/>), and only for a value that is set. Moving to the release that has them is the
    /// pin in <c>Testbed/host/Publish-AddInPayload.ps1</c> and <c>Testbed/MEDIA.md</c>.
    /// <para>
    /// The shape is RegisterAI's commit 4f9b5e7 of 2026-12-15, committed and not yet released, as the
    /// coordinating chat relayed it: <c>register</c> takes <c>--codex-tool-approval</c> with <c>auto</c>,
    /// <c>prompt</c>, <c>writes</c>, <c>approve</c> or <c>unset</c>, case-sensitive, and the two timeouts with
    /// whole seconds from 1 to 86400 or <c>unset</c>; an option left out leaves its key alone. A wrong word, a
    /// bad number, an option twice, or one on a run without Codex, at project scope, on <c>status</c> or on
    /// <c>unregister</c> is a usage error, exit 2. Every result carries <c>codex</c>, null or the three keys
    /// and an error; a write of the settings alone is the action <c>updated</c>, and a setting that did not
    /// take is the advice <c>codex-settings-not-set</c> beside the entry's own action. It writes through
    /// <c>codex app-server</c>, only when a value differs, reads each back with <c>codex mcp get</c>, keeps
    /// the old values a rewrite of our entry does not name, and counts our entry spelled another way as
    /// current. Measured there at codex 0.178: an add with three settings 1.18 s, the same again 0.22 s,
    /// one setting changed 0.55 s.
    /// </para>
    /// </summary>
    public static class RegisterAiCodexOptions
    {
        /// <summary>The first RegisterAI version planned to have the options.</summary>
        public static readonly Version FirstVersion = new Version(0, 4, 0);

        /// <summary>The option for Codex's <c>default_tools_approval_mode</c>.</summary>
        public const string ToolApprovalOption = "--codex-tool-approval";

        /// <summary>The option for Codex's <c>startup_timeout_sec</c>.</summary>
        public const string StartupTimeoutOption = "--codex-startup-timeout";

        /// <summary>The option for Codex's <c>tool_timeout_sec</c>.</summary>
        public const string ToolTimeoutOption = "--codex-tool-timeout";

        /// <summary>The value that takes a key out of the entry.</summary>
        public const string Unset = "unset";

        /// <summary>The longest timeout RegisterAI takes, in seconds.</summary>
        public const int LongestTimeoutSeconds = 86400;

        /// <summary>Codex's approval modes, as Codex spells them.</summary>
        public static readonly IReadOnlyList<string> ToolApprovalWords = new[] { "auto", "prompt", "writes", "approve" };

        /// <summary>The word RegisterAI uses for a write of Codex's settings alone.</summary>
        public const string UpdatedAction = "updated";

        /// <summary>The advice RegisterAI gives when a setting did not take; the entry itself stands.</summary>
        public const string SettingsNotSetAdvice = "codex-settings-not-set";

        /// <summary>Whether <paramref name="value"/> may be stored for Codex's approval line.</summary>
        public static bool IsToolApprovalValue(string? value)
        {
            if (value == null)
                return false;
            if (string.Equals(value, Unset, StringComparison.Ordinal))
                return true;
            foreach (string word in ToolApprovalWords)
            {
                if (string.Equals(value, word, StringComparison.Ordinal))
                    return true;
            }

            return false;
        }

        /// <summary>
        /// Whether the RegisterAI that wrote <paramref name="document"/> takes the options: its results carry
        /// the member <c>codex</c>, which 0.3.0 never writes, or its version is one that has them. Passing
        /// them to a RegisterAI without them fails the whole command line, so anything else does not.
        /// </summary>
        public static bool TakenBy(RegisterAiDocument? document)
        {
            return document != null && (document.CarriesCodexSettings || IsSupportedBy(document.Version));
        }

        /// <summary>
        /// Whether a RegisterAI that gave <paramref name="version"/> in its answer takes the options. A
        /// version that cannot be read does not.
        /// </summary>
        public static bool IsSupportedBy(string? version)
        {
            if (string.IsNullOrWhiteSpace(version))
                return false;

            // MinVer's form: 0.4.0, 0.4.0+abc, or 0.4.0-alpha.0.3 for a build before the tag - which comes
            // before 0.4.0 and is not taken to have them.
            string text = version!.Trim();
            if (text.StartsWith("v", StringComparison.OrdinalIgnoreCase))
                text = text.Substring(1);
            int plus = text.IndexOf('+');
            if (plus >= 0)
                text = text.Substring(0, plus);
            int dash = text.IndexOf('-');
            bool preRelease = dash >= 0;
            if (preRelease)
                text = text.Substring(0, dash);

            Version? parsed;
            if (!Version.TryParse(text, out parsed) || parsed == null)
                return false;

            var release = new Version(parsed.Major, parsed.Minor, Math.Max(parsed.Build, 0));
            return preRelease ? release > FirstVersion : release >= FirstVersion;
        }

        /// <summary>
        /// The options one write to an entry of ours needs (pure, T1-pinned) - the one place that decides
        /// them. The reconcile plans a write of the settings alone exactly when this is not empty
        /// (<see cref="Differs"/>), so one that runs right after another finds nothing to write.
        /// <para>
        /// <b>The approval line is exact:</b> passed when the entry's own differs. <b>A timeout is a floor</b>
        /// (agreed with the BrowserAI chat 2026-12-21, under the maintainer's answer to Q251): passed when the
        /// entry has none or a lower one, and left out when it has ours or more, so a higher value somebody
        /// set by hand stays. RegisterAI leaves a key alone whose option is left out, and carries its value
        /// over when it writes an entry of ours again.
        /// </para>
        /// <para>
        /// <b>What was not read is not written over.</b> An entry that is kept and whose settings RegisterAI
        /// could not read gets no option: a timeout there may be higher than ours, and RegisterAI writes
        /// what it is asked whatever it could read. An entry that is written, new or again, gets every set
        /// value then: the write itself starts from an entry with none.
        /// </para>
        /// </summary>
        /// <param name="settings">What OutlookAI keeps the entry at.</param>
        /// <param name="observed">Codex's settings on the entry as RegisterAI read them; null where there is no entry.</param>
        /// <param name="entryKept">Whether the entry itself is this install's already and stays as it is.</param>
        public static List<string> Arguments(McpClientSettings settings, RegisterAiCodexSettings? observed, bool entryKept)
        {
            var arguments = new List<string>();
            if (settings == null)
                return arguments;

            bool read = observed != null && observed.Error == null;
            if (entryKept && !read)
                return arguments;

            if (settings.CodexToolApproval != null)
            {
                string? want = string.Equals(settings.CodexToolApproval, Unset, StringComparison.Ordinal) ? null : settings.CodexToolApproval;
                if (!read || !string.Equals(want, observed!.ToolApproval, StringComparison.Ordinal))
                {
                    arguments.Add(ToolApprovalOption);
                    arguments.Add(settings.CodexToolApproval);
                }
            }

            AddTimeout(arguments, StartupTimeoutOption, settings.CodexStartupTimeoutSeconds, read ? observed!.StartupTimeoutSeconds : null);
            AddTimeout(arguments, ToolTimeoutOption, settings.CodexToolTimeoutSeconds, read ? observed!.ToolTimeoutSeconds : null);
            return arguments;
        }

        /// <summary>Whether an entry that is this install's already needs its settings written: <see cref="Arguments"/> is not empty for it.</summary>
        public static bool Differs(McpClientSettings settings, RegisterAiCodexSettings? observed)
        {
            return Arguments(settings, observed, entryKept: true).Count > 0;
        }

        private static void AddTimeout(List<string> arguments, string option, int? floor, double? observed)
        {
            if (!floor.HasValue || observed >= floor.Value)
                return;
            arguments.Add(option);
            arguments.Add(Seconds(floor.Value));
        }

        private static string Seconds(int seconds)
        {
            return Math.Max(1, Math.Min(seconds, LongestTimeoutSeconds)).ToString(CultureInfo.InvariantCulture);
        }
    }
}
