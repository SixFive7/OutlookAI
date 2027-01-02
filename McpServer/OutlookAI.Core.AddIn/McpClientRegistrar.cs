// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Registers OutlookAI's mail server in the AI apps through RegisterAI, and says in sentences what came of it. Never throws;
    /// nothing here touches Outlook, and the add-in runs it off its UI thread.
    /// <para>
    /// <b>No app is listed here.</b> The call that registers names only the apps a person switched off, to leave them out
    /// (<see cref="McpClientReconciler.HarnessArguments"/>). Only a call that takes something away names an app: one that was switched
    /// off, and the one with time limits to take off. Every app RegisterAI reports is shown by the name, the error and the advice
    /// RegisterAI gives. So an app that a later RegisterAI adds needs no change here.
    /// </para>
    /// <para>
    /// <b>What is whose.</b> RegisterAI finds the apps, decides whether an entry is this install's own, writes only where it
    /// differs, and reads it back. What is OutlookAI's: the install folder that makes an entry ours (<c>--owned-root</c>), the
    /// command an entry names, and the sentences. No call passes <c>--replace</c> or <c>--take-over</c>: an entry OutlookAI did not
    /// write is never touched. One of ours that is right keeps what a person added to it; one that named another file is written
    /// anew, and when that loses such an addition OutlookAI says so.
    /// </para>
    /// </summary>
    public static class McpClientRegistrar
    {
        /// <summary>The name of OutlookAI's entry in every app.</summary>
        public const string ServerName = AddInServerContract.ServerName;

        /// <summary>The installed mail server, under the install folder.</summary>
        public const string InstalledServerRelativePath = @"McpServer\OutlookAI.McpServer.exe";

        /// <summary>
        /// How long one run of RegisterAI is waited for: the 30 s it gives itself, and a margin for it to stop what it started and
        /// answer. For three apps it takes 2.5 s when it has to write, and 0.6 s when nothing has to change.
        /// </summary>
        public static readonly TimeSpan RunWait = TimeSpan.FromSeconds(32);

        public static string ServerPathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", InstalledServerRelativePath);
        }

        /// <summary>The install folder setup recorded (<c>HKCU\Software\OutlookAI\InstallDir</c>), or null.</summary>
        public static string? InstalledDirectory()
        {
            string? dir = WindowsRegistry.Live.TryReadText(AddInServerContract.AppKeyPath, AddInServerContract.InstallDirValueName);
            return string.IsNullOrWhiteSpace(dir) ? null : dir;
        }

        /// <summary><c>status</c>: what every app holds.</summary>
        public static List<string> StatusArguments(string installDir)
        {
            return Arguments("status", installDir, Enumerable.Empty<string>(), true);
        }

        /// <summary><c>describe</c>: what this RegisterAI knows, its apps among it. It changes nothing on the PC.</summary>
        public static List<string> DescribeArguments()
        {
            return new List<string> { "describe" };
        }

        /// <summary><c>register</c> with <paramref name="options"/>, in every app unless they name one or leave one out.</summary>
        public static List<string> RegisterArguments(string installDir, IEnumerable<string> options)
        {
            return Arguments("register", installDir, options, true);
        }

        /// <summary><c>unregister</c> with <paramref name="options"/>, in every app unless they name one: only an entry of ours goes.</summary>
        public static List<string> UnregisterArguments(string installDir, IEnumerable<string> options)
        {
            return Arguments("unregister", installDir, options, false);
        }

        private static List<string> Arguments(string verb, string installDir, IEnumerable<string> options, bool command)
        {
            var arguments = new List<string> { verb, "--name", ServerName, "--owned-root", installDir };
            arguments.AddRange(options);
            if (command)
                arguments.AddRange(new[] { "--", ServerPathUnder(installDir) });
            return arguments;
        }

        /// <summary>
        /// What every app holds under OutlookAI's name, by RegisterAI's <c>status</c>, which writes nothing. Never throws: when
        /// RegisterAI could not be asked, the reading says why.
        /// </summary>
        public static McpClientStatusReading ReadStatus(string installDir, IRegisterAi tool)
        {
            try
            {
                if (!tool.Exists)
                    return new McpClientStatusReading(null, new RegisterAiProblem("RegisterAI is not installed at '" + tool.Executable + "'"));
                return RegisterAiDocument.TryRead(tool.Run(StatusArguments(installDir), RunWait), out RegisterAiDocument? document, out RegisterAiProblem? problem)
                    ? new McpClientStatusReading(document, null)
                    : new McpClientStatusReading(null, NoAnswer(tool, problem!));
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return new McpClientStatusReading(null, new RegisterAiProblem("asking RegisterAI failed: " + ex.Message));
            }
        }

        /// <summary>That a run of RegisterAI gave no answer, and why.</summary>
        public static RegisterAiProblem NoAnswer(IRegisterAi tool, RegisterAiProblem problem)
        {
            string before = "RegisterAI at '" + tool.Executable + "' gave no answer: ";
            return new RegisterAiProblem(before + problem.Text.Trim().TrimEnd('.'), before + problem.Log.Trim().TrimEnd('.'));
        }

        /// <summary>
        /// One line of the window for each app, in RegisterAI's order: what it holds, or what its last check met while that is still
        /// so. Without an answer there is only the last check of each app, so that a switch does not go when RegisterAI does.
        /// </summary>
        /// <param name="document">What RegisterAI answered, or null while there is no answer.</param>
        /// <param name="records">The last check of every app that had one.</param>
        /// <param name="settings">The switches.</param>
        public static IReadOnlyList<McpClientLine> Lines(RegisterAiDocument? document, IReadOnlyList<McpClientPassReport> records, McpClientSettings settings)
        {
            if (document == null)
            {
                return records.Select(r =>
                {
                    bool wanted = settings.Wants(r.Client);
                    return new McpClientLine(r.Client, r.Name, r.Outcome != McpClientOutcome.ClientNotFound, wanted, Remembered(r, wanted), !r.IsWhatWasAskedFor);
                }).ToList();
            }

            return document.Results.Select(result =>
            {
                bool wanted = settings.Wants(result.Harness);
                McpClientPassReport? last = records.FirstOrDefault(r => string.Equals(r.Client, result.Harness, StringComparison.OrdinalIgnoreCase) && !r.IsWhatWasAskedFor);
                bool still = last != null && !AsAsked(result, last, settings);
                return new McpClientLine(result.Harness, result.Name, result.Path != null, wanted,
                    still ? last!.Detail : Describe(result, wanted), still || IsProblem(result, wanted));
            }).ToList();
        }

        /// <summary>
        /// What the last check of an app said, where RegisterAI gives no answer now. When that check was made with the switch the other
        /// way, its own words, "as OutlookAI Settings say", would be untrue, so this says it in others.
        /// </summary>
        private static string Remembered(McpClientPassReport last, bool wanted)
        {
            switch (last.Outcome)
            {
                case McpClientOutcome.Unregistered:
                case McpClientOutcome.NothingToUnregister:
                    return wanted ? "The last check left " + last.Name + " without an entry of OutlookAI's. What it holds now is not known." : last.Detail;
                case McpClientOutcome.Registered:
                case McpClientOutcome.AlreadyRegistered:
                case McpClientOutcome.SettingsUpdated:
                    return wanted ? last.Detail : "The last check left OutlookAI's mail server registered in " + last.Name + ". What it holds now is not known.";
                default:
                    return last.Detail;
            }
        }

        /// <summary>Whether an app now holds what its last check asked for and did not get.</summary>
        private static bool AsAsked(RegisterAiResult now, McpClientPassReport last, McpClientSettings settings)
        {
            if (NotFound(now))
                return true;
            if (now.Error != null)
                return false;
            if (!settings.Wants(now.Harness))
                return !now.After.MayBeOurs && !settings.OwesRemoval(now.Harness);
            if (now.After.State != "ours")
                return false;
            return last.Outcome != McpClientOutcome.SettingsNotSet || now.After.ToolApproval == null
                || (now.After.ToolApproval == RegisterAiOptions.Approve) == settings.RunsToolsWithoutAsking;
        }

        /// <summary>
        /// What one app holds, in sentences, for OutlookAI Settings: the entry, whether the app asks before the tools, RegisterAI's
        /// error and advice, and what the next check does where that differs from the person's choice.
        /// </summary>
        /// <param name="result">RegisterAI's result for the app.</param>
        /// <param name="wanted">Whether OutlookAI keeps itself registered there.</param>
        public static string Describe(RegisterAiResult result, bool wanted)
        {
            string app = result.Name;
            RegisterAiEntry entry = result.After;
            if (Stranded(result) && (!wanted || entry.State != "ours"))
                return StaysAsItIs(result, wanted);

            string text;
            switch (entry.State)
            {
                case "ours":
                    // Without its path, which is this install's, or the entry would not be ours. Setup's log and outlook_health have it.
                    text = app + " has OutlookAI's mail server registered." + (wanted ? "" : " The next check removes it, as the switch says.") + Lost(result);
                    // A status does not say so; a register does, in its own words.
                    if (entry.HasMore && result.Advice.All(a => a.Code != RegisterAiOptions.EntryDiffers))
                        text += " Somebody added arguments or variables to that entry, and OutlookAI leaves them there.";
                    break;
                case "ours-stale":
                    text = app + "'s entry for OutlookAI names '" + entry.Command + "', which is gone or is not this install's mail server. The next check "
                        + (wanted ? "points it at this install." : "removes it.");
                    break;
                case "foreign":
                    return (Foreign(result) + Asking(entry.ToolApproval) + Notes(result) + (wanted ? InsteadOfIt(result) : "")).TrimStart();
                case "absent":
                case "unknown":
                    text = result.Path == null
                        ? app + " was not found for this user."
                        : app + " has no OutlookAI entry for this user." + (wanted ? " The next check registers it." : "");
                    break;
                case "unreadable":
                    text = Unreadable(result);
                    break;
                default:
                    text = app + "'s entry for OutlookAI reads '" + entry.State + "'.";
                    break;
            }

            return (text + Asking(entry.ToolApproval) + (NotFound(result) ? "" : Notes(result))).TrimStart();
        }

        /// <summary>Whether what an app holds is something a person has to look at.</summary>
        public static bool IsProblem(RegisterAiResult result, bool wanted)
        {
            if (NotFound(result) || (result.After.State == "foreign" && !wanted) || (Stranded(result) && wanted))
                return false;
            return result.Error != null || result.After.State == "ours-stale" || result.After.State == "foreign" || (result.After.IsOurs && !wanted);
        }

        /// <summary>What a <c>register</c> came to in one app.</summary>
        public static McpClientPassReport RegistrationReport(McpClientPass pass, RegisterAiResult result, DateTime utc)
        {
            string app = result.Name;
            string? command = result.After.Command;
            McpClientOutcome outcome;
            string text;
            switch (result.Action)
            {
                case "added":
                    outcome = McpClientOutcome.Registered;
                    text = "Registered OutlookAI's mail server in " + app + " for this user: " + command + ".";
                    break;
                case "replaced":
                    outcome = McpClientOutcome.Registered;
                    text = app + "'s entry for OutlookAI named '" + result.Before.Command + "'; it now names '" + command + "'." + Lost(result);
                    break;
                case "updated":
                    outcome = McpClientOutcome.SettingsUpdated;
                    text = app + "'s entry for OutlookAI was this install's already; only its approval or a time limit was written.";
                    break;
                case "none":
                    outcome = McpClientOutcome.AlreadyRegistered;
                    text = app + " has OutlookAI's mail server registered: " + command + ".";
                    break;
                case "refused-foreign":
                    return Report(result, pass, McpClientOutcome.Refused, Foreign(result) + Notes(result) + InsteadOfIt(result), command, utc);
                case "refused-unreadable":
                    outcome = McpClientOutcome.Refused;
                    text = Unreadable(result);
                    break;
                case "harness-not-found":
                    return Report(result, pass, McpClientOutcome.ClientNotFound,
                        Stranded(result)
                            ? StaysAsItIs(result, true)
                            : app + " was not found for this user. OutlookAI registers itself there at the first Outlook start after it is installed.", result.After.Command, utc);
                case "failed":
                    outcome = McpClientOutcome.Failed;
                    text = "OutlookAI could not register its mail server in " + app + ".";
                    break;
                default:
                    // A word this OutlookAI does not know: shown as it stands, and judged by the entry that is there.
                    outcome = result.After.State == "ours" ? McpClientOutcome.Registered : McpClientOutcome.Failed;
                    text = "RegisterAI says '" + result.Action + "' of " + app + ", where OutlookAI's entry now reads '" + result.After.State + "'.";
                    break;
            }

            if (outcome != McpClientOutcome.Refused && outcome != McpClientOutcome.Failed)
            {
                if (result.After.State == "ours-stale")
                {
                    outcome = McpClientOutcome.Failed;
                    text += " There is no program at that path.";
                }
                else if (result.Error != null)
                {
                    outcome = McpClientOutcome.SettingsNotSet;
                }
            }

            // The line to run by hand adds a new entry. Where the old one is still there, it would write over it and lose what a
            // person set in it, such as the switch that kept it off.
            bool byHand = outcome == McpClientOutcome.Failed && result.After.State == "absent";
            return Report(result, pass, outcome, text + Notes(result) + (byHand ? ByHand(result) : ""), command, utc);
        }

        /// <summary>What an <c>unregister</c> came to in one app.</summary>
        public static McpClientPassReport RemovalReport(McpClientPass pass, RegisterAiResult result, DateTime utc)
        {
            string app = result.Name;
            switch (result.Action)
            {
                case "removed":
                    return Report(result, pass, result.Error == null ? McpClientOutcome.Unregistered : McpClientOutcome.SettingsNotSet,
                        "Removed OutlookAI's mail server from " + app + " for this user." + (pass == McpClientPass.Uninstall ? "" : " It stays out while OutlookAI Settings say so.") + Notes(result), null, utc);
                case "none":
                    return Report(result, pass, result.Error == null ? McpClientOutcome.NothingToUnregister : McpClientOutcome.SettingsNotSet,
                        app + " has no OutlookAI entry to remove." + Notes(result), null, utc);
                case "refused-foreign":
                    // It was never OutlookAI's, so there is nothing to remove.
                    return Report(result, pass, McpClientOutcome.NothingToUnregister, Foreign(result) + Notes(result), result.Before.Command, utc);
                case "refused-unreadable":
                    return Report(result, pass, McpClientOutcome.Refused, Unreadable(result) + Notes(result), null, utc);
                case "harness-not-found":
                    return Stranded(result)
                        ? Report(result, pass, McpClientOutcome.Failed, StaysAsItIs(result, pass == McpClientPass.Uninstall ? (bool?)null : false), result.After.Command, utc)
                        : Report(result, pass, McpClientOutcome.ClientNotFound, app + " was not found for this user, so there was nothing to remove.", null, utc);
                default:
                    return Report(result, pass, McpClientOutcome.Failed,
                        "OutlookAI could not remove its mail server from " + app + ", which may still have it." + Notes(result) + ByHand(result), result.After.Command, utc);
            }
        }

        /// <summary>An app that is switched off and has no entry of ours: nothing was run there.</summary>
        public static McpClientPassReport KeptOutReport(McpClientPass pass, RegisterAiResult result, DateTime utc)
        {
            string app = result.Name;
            return NotFound(result)
                ? Report(result, pass, McpClientOutcome.ClientNotFound, app + " was not found for this user, and is switched off in OutlookAI Settings.", null, utc)
                : Report(result, pass, McpClientOutcome.NothingToUnregister, app + " has no entry of OutlookAI's, as OutlookAI Settings say.", null, utc);
        }

        private static McpClientPassReport Report(RegisterAiResult result, McpClientPass pass, McpClientOutcome outcome, string detail, string? command, DateTime utc)
        {
            return new McpClientPassReport(result.Harness, result.Name, pass, outcome, result.Action, detail.TrimStart(), command, utc);
        }

        /// <summary>
        /// Whether the app is not on this PC: RegisterAI found no program, and no entry to speak of. RegisterAI gives such a result an
        /// error too, which is no problem to show.
        /// </summary>
        private static bool NotFound(RegisterAiResult result)
        {
            return result.Path == null && (result.After.State == "absent" || result.After.State == "unknown");
        }

        /// <summary>Whether an entry of ours is left of an app that is not on this PC: without the app's own program nothing can change it.</summary>
        private static bool Stranded(RegisterAiResult result)
        {
            return result.Path == null && result.After.IsOurs;
        }

        /// <summary>What there is to say of such an entry, in a report and in the window.</summary>
        /// <param name="wanted">Whether the app is on; null at an uninstall, after which nothing more is done.</param>
        private static string StaysAsItIs(RegisterAiResult result, bool? wanted)
        {
            return result.Name + " itself was not found for this user, so OutlookAI's entry there, which names '" + result.After.Command + "', stays as it is."
                + (wanted == null ? "" : " The first Outlook start after " + result.Name + " is installed " + (wanted.Value ? "brings it up to date." : "takes it out."));
        }

        /// <summary>That what a person had added to an entry of ours went with it, because RegisterAI wrote a new one in its place.</summary>
        private static string Lost(RegisterAiResult result)
        {
            return result.Action == "replaced" && result.Before.HasMore && !result.After.HasMore
                ? " The arguments or variables somebody had added to the old entry were not carried over."
                : "";
        }

        /// <summary>
        /// That what an app holds could not be read. Empty when RegisterAI's own error names the app: it then says this, with the file
        /// and the place in it.
        /// </summary>
        private static string Unreadable(RegisterAiResult result)
        {
            return result.Error != null && result.Error.IndexOf(result.Name, StringComparison.Ordinal) >= 0
                ? ""
                : "What " + result.Name + " has registered is not known.";
        }

        /// <summary>That the entry is somebody else's. Empty when RegisterAI's own error names the app, which then says this.</summary>
        private static string Foreign(RegisterAiResult result)
        {
            return result.Error != null && result.Error.IndexOf(result.Name, StringComparison.Ordinal) >= 0
                ? ""
                : result.Name + " has an '" + ServerName + "' entry that OutlookAI did not write, naming '" + (result.Before.Command ?? "<no local command>") + "'. OutlookAI leaves it alone.";
        }

        /// <summary>What a person does who wants this install where somebody else's entry is.</summary>
        private static string InsteadOfIt(RegisterAiResult result)
        {
            return " To use this install instead, take that entry out of " + result.Name + "; OutlookAI registers itself at the next Outlook start.";
        }

        /// <summary>Whether the app asks before the tools, as a sentence, or nothing where RegisterAI does not say.</summary>
        private static string Asking(string? word)
        {
            switch (word)
            {
                case null: return "";
                case RegisterAiOptions.Approve: return " It runs OutlookAI's tools without asking.";
                case RegisterAiOptions.NoLine: return " Its entry says nothing about asking, so the app decides.";
                default: return " Before OutlookAI's tools it does what was set there by hand: \"" + word + "\".";
            }
        }

        /// <summary>RegisterAI's error, and every advice that the error does not say already.</summary>
        private static string Notes(RegisterAiResult result)
        {
            string text = string.IsNullOrWhiteSpace(result.Error) ? "" : " " + result.Error!.Trim();
            foreach (RegisterAiAdvice advice in result.Advice)
            {
                if (advice.Text.Length > 0 && text.IndexOf(advice.Text, StringComparison.Ordinal) < 0)
                    text += " " + advice.Text.Trim();
            }

            return text;
        }

        private static string ByHand(RegisterAiResult result)
        {
            return string.IsNullOrEmpty(result.Manual) ? "" : " By hand, in PowerShell: " + result.Manual;
        }
    }
}
