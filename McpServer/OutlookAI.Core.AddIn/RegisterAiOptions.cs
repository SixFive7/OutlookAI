// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The options and words of RegisterAI that OutlookAI uses beside the command, as RegisterAI publishes them.
    /// <para>
    /// The approval is one question, the same for every app. Left out, RegisterAI lets the app run the server's tools without asking
    /// where the entry says nothing of it; <c>approve</c> also writes over a line that asks, and <c>unset</c> takes an approval away.
    /// </para>
    /// <para>
    /// OutlookAI sets no time limit. The two options for one serve <see cref="LimitsToTakeOff"/> alone.
    /// </para>
    /// </summary>
    public static class RegisterAiOptions
    {
        /// <summary>One app by RegisterAI's id for it. Left out, RegisterAI does every app it knows.</summary>
        public const string HarnessOption = "--harness";

        /// <summary>
        /// One app a <c>register</c> leaves out, by RegisterAI's id for it: its entry is read and not changed. <c>status</c> and
        /// <c>unregister</c> do not take this option, and an id RegisterAI does not know is a usage error that registers nothing.
        /// </summary>
        public const string ExceptHarnessOption = "--except-harness";

        public const string ToolApprovalOption = "--tool-approval";

        /// <summary>The app runs the server's tools without asking: the entry's word for it, and the option's.</summary>
        public const string Approve = "approve";

        /// <summary>The option's word that takes an approval, or a time limit, off the entry.</summary>
        public const string Unset = "unset";

        /// <summary>The entry's word where it says nothing about asking.</summary>
        public const string NoLine = "none";

        /// <summary>The advice of a <c>register</c> that kept an entry with other arguments or variables than it was given.</summary>
        public const string EntryDiffers = "entry-differs";

        /// <summary>The option for how long an app waits for the server to start. OutlookAI gives it <see cref="Unset"/> alone.</summary>
        public const string StartupTimeoutOption = "--startup-timeout";

        /// <summary>The option for how long an app waits for one call of a tool. OutlookAI gives it <see cref="Unset"/> alone.</summary>
        public const string ToolTimeoutOption = "--tool-timeout";

        /// <summary>
        /// The two limits, in seconds, that builds of OutlookAI between two releases wrote on Codex's entry. No release wrote them. They
        /// stay on a PC that ran such a build until they are taken off, because RegisterAI keeps a limit that no option names.
        /// </summary>
        private const double OldStartupLimit = 60, OldToolLimit = 700;

        /// <summary><c>--tool-approval</c> as a person chose it in OutlookAI Settings, or nothing while nobody has.</summary>
        public static IEnumerable<string> Approval(McpClientSettings settings)
        {
            return settings.ToolsWithoutAsking.HasValue
                ? new[] { ToolApprovalOption, settings.ToolsWithoutAsking.Value ? Approve : Unset }
                : Enumerable.Empty<string>();
        }

        /// <summary>
        /// The arguments that take those limits off an entry of ours, or none. Only Codex's entry ever got them, so a limit in another
        /// app is a person's, whatever its value. In Codex a limit of another value is a person's too, and stays; one that a person set
        /// to exactly this value cannot be told from OutlookAI's, and goes.
        /// </summary>
        /// <param name="harness">RegisterAI's id for the app.</param>
        /// <param name="entry">What it holds.</param>
        public static IReadOnlyList<string> LimitsToTakeOff(string harness, RegisterAiEntry entry)
        {
            var arguments = new List<string>();
            if (harness != McpClients.Codex)
                return arguments;
            if (entry.Settings?.StartupTimeout == OldStartupLimit)
                arguments.AddRange(new[] { StartupTimeoutOption, Unset });
            if (entry.Settings?.ToolTimeout == OldToolLimit)
                arguments.AddRange(new[] { ToolTimeoutOption, Unset });
            return arguments;
        }
    }
}
