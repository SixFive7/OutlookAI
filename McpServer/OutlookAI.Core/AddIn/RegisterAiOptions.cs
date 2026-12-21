using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// WHAT OUTLOOKAI ASKS FOR ON AN ENTRY BESIDE ITS COMMAND, through RegisterAI, in one place: that the app
    /// runs OutlookAI's tools without asking, in every app, and Codex's two timeouts. The form is RegisterAI
    /// 0.4.0's, as the chat that builds it confirmed it on 2026-12-21. RegisterAI 0.3.0, which this OutlookAI
    /// carries, has none of it and refuses a command line it does not know, so an option goes only to a
    /// RegisterAI that takes it (<see cref="TakenBy"/>). Moving to the release is the pin in
    /// <c>Testbed/host/Publish-AddInPayload.ps1</c> and <c>Testbed/MEDIA.md</c>.
    /// <para>
    /// <b>The approval is one question, the same for every app.</b> Every entry RegisterAI reads carries the
    /// member <see cref="ToolApprovalMember"/>: <c>approve</c>, another word as it stands, <c>none</c> where the
    /// entry has no line, or null where this RegisterAI does not set it in that app or there is no entry of
    /// ours it could read. <c>register</c> takes <c>--tool-approval</c> with <c>approve</c> or <c>unset</c> for
    /// any app, and says nothing of it where it has nothing to set there. Left out, it writes <c>approve</c>
    /// where there is no line and leaves one that is there; <c>unset</c> takes an <c>approve</c> away and
    /// nothing else. So OutlookAI follows by itself when it carries a release that handles one app more:
    /// 0.4.0 does Codex, a later one Claude Code too.
    /// </para>
    /// <para>
    /// <b>The timeouts are options of Codex's own</b>, whole seconds from 1 to 86400. One that is left out is
    /// left alone, also when RegisterAI writes an entry of ours again.
    /// </para>
    /// <para>
    /// RegisterAI writes only what differs, and reads it back. A write of settings alone is the action
    /// <c>updated</c>; one that did not take is the advice <c>codex-settings-not-set</c> beside the entry's own
    /// action, with exit code 0. Measured on the build VM 2026-12-21, with RegisterAI's build fae2a21 and
    /// codex-cli 0.179: an add with its settings 0.75 s, the same again 0.13 s, one setting changed 0.5 s.
    /// </para>
    /// </summary>
    public static class RegisterAiOptions
    {
        /// <summary>The first RegisterAI version that has the options.</summary>
        public static readonly Version FirstVersion = new Version(0, 4, 0);

        /// <summary>
        /// The member of every entry in RegisterAI's answers that says whether the app asks before the entry's
        /// tools. Named here and nowhere else.
        /// </summary>
        public const string ToolApprovalMember = "toolApproval";

        /// <summary>That member's word for an entry with no approval line.</summary>
        public const string NoLine = "none";

        /// <summary>The option for the approval, for every app a <c>register</c> covers.</summary>
        public const string ToolApprovalOption = "--tool-approval";

        /// <summary>The app asks before none of the entry's tools: the member's word for it, and the option's.</summary>
        public const string Approve = "approve";

        /// <summary>The option's word that takes an <see cref="Approve"/> away, and leaves any other line.</summary>
        public const string Unset = "unset";

        /// <summary>The option for Codex's <c>startup_timeout_sec</c>.</summary>
        public const string StartupTimeoutOption = "--codex-startup-timeout";

        /// <summary>The option for Codex's <c>tool_timeout_sec</c>.</summary>
        public const string ToolTimeoutOption = "--codex-tool-timeout";

        /// <summary>The longest timeout RegisterAI takes, in seconds.</summary>
        public const int LongestTimeoutSeconds = 86400;

        /// <summary>The word RegisterAI uses for a write of an entry's settings alone.</summary>
        public const string UpdatedAction = "updated";

        /// <summary>The advice RegisterAI gives when a Codex setting did not take; the entry itself stands.</summary>
        public const string SettingsNotSetAdvice = "codex-settings-not-set";

        /// <summary>
        /// Whether the RegisterAI that wrote <paramref name="document"/> takes the options: its entries carry
        /// <see cref="ToolApprovalMember"/>, which 0.3.0 never writes, or its version is one that has them.
        /// Passing them to a RegisterAI without them fails the whole command line, so anything else does not.
        /// </summary>
        public static bool TakenBy(RegisterAiDocument? document)
        {
            return document != null && (document.CarriesToolApproval || IsSupportedBy(document.Version));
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
        /// Whether an entry that is this install's already needs a <c>register</c> for its settings alone
        /// (pure, T1-pinned). The reconcile makes that write only then, so one that runs right after another
        /// finds nothing to do.
        /// <para>
        /// <b>The approval</b> differs when nobody used the switch and the entry has no line, when a person
        /// turned it on and the entry says anything but <c>approve</c>, and when a person turned it off and the
        /// entry says <c>approve</c>. A line somebody wrote that asks stays in the first case and the last.
        /// <b>A timeout is a floor</b> (agreed with the BrowserAI chat 2026-12-21, under the maintainer's answer
        /// to Q251): it differs when the entry has none or a lower one, so a higher value set by hand stays.
        /// </para>
        /// <para>
        /// <b>What was not read is not written over.</b> An entry whose settings RegisterAI could not read
        /// never differs: a timeout there may be higher than ours, and RegisterAI writes what it is asked
        /// whatever it could read. Neither does one RegisterAI says nothing of, which is an app this version
        /// does not handle.
        /// </para>
        /// </summary>
        /// <param name="settings">What OutlookAI keeps the entry at.</param>
        /// <param name="entry">The entry as RegisterAI read it.</param>
        public static bool Differs(McpClientSettings settings, RegisterAiEntry? entry)
        {
            if (settings == null || entry == null || entry.Codex?.Error != null)
                return false;

            return ApprovalDiffers(settings.ToolsWithoutAsking, entry.ToolApproval)
                || (entry.Codex != null
                    && (Below(settings.CodexStartupTimeoutSeconds, entry.Codex.StartupTimeoutSeconds)
                        || Below(settings.CodexToolTimeoutSeconds, entry.Codex.ToolTimeoutSeconds)));
        }

        /// <summary>
        /// The options one <c>register</c> of an entry of ours carries, for a RegisterAI that takes them (pure,
        /// T1-pinned).
        /// <para>
        /// <b>What a person chose about asking goes on every register, of every app</b>, also where the entry
        /// has it already: with the option left out RegisterAI approves where there is no line, so a switch
        /// that is off and not said would be on again. While nobody chose, it is left out. <b>A timeout is
        /// passed</b> to Codex only where the entry has none or a lower one.
        /// </para>
        /// </summary>
        /// <param name="client">RegisterAI's id for the app.</param>
        /// <param name="settings">What OutlookAI keeps the entry at.</param>
        /// <param name="entry">The entry as RegisterAI read it, or null where there is none.</param>
        public static List<string> Arguments(string client, McpClientSettings settings, RegisterAiEntry? entry)
        {
            var arguments = new List<string>();
            if (settings == null)
                return arguments;

            if (settings.ToolsWithoutAsking.HasValue)
            {
                arguments.Add(ToolApprovalOption);
                arguments.Add(settings.ToolsWithoutAsking.Value ? Approve : Unset);
            }

            if (client == McpClients.Codex)
            {
                // An entry that is written again though its settings could not be read has lost them: it gets ours.
                RegisterAiCodexSettings? read = entry?.Codex?.Error == null ? entry?.Codex : null;
                AddTimeout(arguments, StartupTimeoutOption, settings.CodexStartupTimeoutSeconds, read?.StartupTimeoutSeconds);
                AddTimeout(arguments, ToolTimeoutOption, settings.CodexToolTimeoutSeconds, read?.ToolTimeoutSeconds);
            }

            return arguments;
        }

        /// <summary>
        /// Whether a <c>register</c> left a setting as it was (pure, T1-pinned): RegisterAI says a Codex setting
        /// did not take, or the entry it read back still differs from <paramref name="settings"/>.
        /// </summary>
        public static bool DidNotTake(McpClientSettings settings, RegisterAiResult result)
        {
            if (result == null)
                return false;
            foreach (RegisterAiAdvice advice in result.Advice)
            {
                if (string.Equals(advice.Code, SettingsNotSetAdvice, StringComparison.Ordinal))
                    return true;
            }

            return Differs(settings, result.After);
        }

        private static bool ApprovalDiffers(bool? toolsWithoutAsking, string? line)
        {
            if (line == null)
                return false;
            return toolsWithoutAsking.HasValue
                ? toolsWithoutAsking.Value != string.Equals(line, Approve, StringComparison.Ordinal)
                : string.Equals(line, NoLine, StringComparison.Ordinal);
        }

        private static bool Below(int? floor, double? observed)
        {
            return floor.HasValue && !(observed >= floor.Value);
        }

        private static void AddTimeout(List<string> arguments, string option, int? floor, double? observed)
        {
            if (!Below(floor, observed))
                return;
            arguments.Add(option);
            arguments.Add(Math.Max(1, Math.Min(floor!.Value, LongestTimeoutSeconds)).ToString(CultureInfo.InvariantCulture));
        }
    }
}
