// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// RegisterAI's options and words that OutlookAI uses beside the command, in one place, as its contract for
    /// 1.0.1 has them.
    /// <para>
    /// <b>The approval is one question, the same for every app.</b> Left out, RegisterAI lets the app run the
    /// server's tools without asking where the entry says nothing of it; <c>approve</c> also writes over a
    /// line that asks, and <c>unset</c> takes an approval away.
    /// </para>
    /// <para>
    /// <b>OutlookAI passes no time limit</b> (decided by the maintainer 2026-12-26: <i>"all harnesses no specific
    /// timeouts"</i>). The two options for one are here for one purpose: <see cref="LimitsToTakeOff"/>.
    /// </para>
    /// </summary>
    public static class RegisterAiOptions
    {
        /// <summary>One app by RegisterAI's id for it. Left out, RegisterAI does every app it knows.</summary>
        public const string HarnessOption = "--harness";

        /// <summary>
        /// One app a <c>register</c> leaves out, by RegisterAI's id for it: it reads that app's entry and changes
        /// nothing in it. <c>status</c> and <c>unregister</c> do not take it, and an id RegisterAI does not know is a
        /// usage error that registers nothing.
        /// </summary>
        public const string ExceptHarnessOption = "--except-harness";

        /// <summary>The option for the approval.</summary>
        public const string ToolApprovalOption = "--tool-approval";

        /// <summary>The app asks before none of the server's tools: the entry's word for it, and the option's.</summary>
        public const string Approve = "approve";

        /// <summary>The option's word that takes an approval, or a time limit, off the entry.</summary>
        public const string Unset = "unset";

        /// <summary>The entry's word where it says nothing about asking.</summary>
        public const string NoLine = "none";

        /// <summary>The advice of a <c>register</c> that kept an entry with other arguments or variables than it was given.</summary>
        public const string EntryDiffers = "entry-differs";

        /// <summary>The option for how long an app waits for the server to start. OutlookAI passes it <see cref="Unset"/> alone.</summary>
        public const string StartupTimeoutOption = "--startup-timeout";

        /// <summary>The option for how long an app waits for one call of a tool. OutlookAI passes it <see cref="Unset"/> alone.</summary>
        public const string ToolTimeoutOption = "--tool-timeout";

        /// <summary>
        /// The two limits OutlookAI wrote on Codex's entry from 2026-12-21 to 2026-12-26, in seconds. Only builds
        /// from this repository ever did - no release has them - and a machine that ran one keeps them on its
        /// entry until they are taken off, because a limit nobody names stays.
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
        /// The arguments that take OutlookAI's old limits off an entry of ours, or none. It asks what the entry
        /// says and keeps no "done once". Codex's entry is the only one that ever got them, so a limit in
        /// any other app is a person's, whatever its value - 60 s is a likely one to choose. In Codex a limit
        /// of another value is a person's too and stays; one a person set to exactly the old value cannot
        /// be told from OutlookAI's, and goes.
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
