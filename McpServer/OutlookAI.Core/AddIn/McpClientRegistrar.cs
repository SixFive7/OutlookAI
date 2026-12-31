// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Which event asked for a registration pass.</summary>
    public enum McpClientPass
    {
        /// <summary>Setup, on a machine where OutlookAI was not installed.</summary>
        Install,

        /// <summary>Setup again over an installed OutlookAI - the silent run the updater starts, among others.</summary>
        Update,

        /// <summary>The add-in, at an Outlook start.</summary>
        Launch,

        /// <summary>OutlookAI Settings, when a setting changed or Check again was clicked.</summary>
        Settings,

        /// <summary>The uninstaller, before it removes the files.</summary>
        Uninstall,
    }

    /// <summary>What one pass came to.</summary>
    public enum McpClientOutcome
    {
        /// <summary>The entry was written, where there was none or where ours named another file.</summary>
        Registered,

        /// <summary>The entry was this install's already, and only its approval or a time limit was written.</summary>
        SettingsUpdated,

        /// <summary>
        /// The entry is there, and its approval or a time limit is not as OutlookAI asked - RegisterAI's exit code 6.
        /// The detail has its reason.
        /// </summary>
        SettingsNotSet,

        /// <summary>An entry of ours that names this install was there and was left as it is.</summary>
        AlreadyRegistered,

        /// <summary>Our entry was removed.</summary>
        Unregistered,

        /// <summary>There was no entry to remove, and none is wanted.</summary>
        NothingToUnregister,

        /// <summary>The app is not installed for this user. Nothing to do, and nothing wrong.</summary>
        ClientNotFound,

        /// <summary>An entry OutlookAI did not write, or a configuration that could not be read: nothing was changed.</summary>
        Refused,

        /// <summary>RegisterAI ran and the change was not made, or it gave no answer.</summary>
        Failed,

        /// <summary>Nothing was run: RegisterAI, the mail server or its runtime is not installed.</summary>
        NotAttempted,
    }

    /// <summary>What a registration pass did in one app, or why the pass as a whole did nothing, as the record and a person read it.</summary>
    public sealed class McpClientPassReport
    {
        /// <param name="client">RegisterAI's id for the app, or "" for the pass as a whole.</param>
        /// <param name="name">The app's name, RegisterAI's <c>harnessName</c>, or "".</param>
        /// <param name="pass">Which pass.</param>
        /// <param name="outcome">What it came to.</param>
        /// <param name="action">RegisterAI's own word for what it did, or null.</param>
        /// <param name="detail">The sentences a person reads.</param>
        /// <param name="command">The command the entry names afterwards, or null.</param>
        /// <param name="utc">When.</param>
        /// <param name="log">The same for setup's log and <c>outlook_health</c>, where that is another text.</param>
        public McpClientPassReport(string client, string name, McpClientPass pass, McpClientOutcome outcome, string? action, string detail, string? command, DateTime utc, string? log = null)
        {
            Client = client;
            Name = name;
            Pass = pass;
            Outcome = outcome;
            Action = action;
            Detail = detail ?? "";
            Log = log ?? Detail;
            Command = command;
            Utc = utc;
        }

        /// <summary>RegisterAI's id for the app, or "" for the pass as a whole.</summary>
        public string Client { get; }

        /// <summary>What a sentence calls the app: the name RegisterAI gave it.</summary>
        public string Name { get; }

        public McpClientPass Pass { get; }

        public McpClientOutcome Outcome { get; }

        /// <summary>RegisterAI's own word for what it did, or null when it did not run or gave no answer.</summary>
        public string? Action { get; }

        /// <summary>The sentences a person reads: what was done, RegisterAI's error and its advice, and the line to run by hand when a change failed.</summary>
        public string Detail { get; }

        /// <summary><see cref="Detail"/> as setup's log and <c>outlook_health</c> have it: the same, or with what only a program's maker can use (<see cref="RegisterAiProblem"/>).</summary>
        public string Log { get; }

        /// <summary>The command the entry names afterwards, or null.</summary>
        public string? Command { get; }

        public DateTime Utc { get; }

        /// <summary>
        /// Whether the machine is as the pass was asked to leave it. An app that is not installed counts:
        /// a machine without Codex is correctly set up for the Codex it does not have, as BrowserAI counts it.
        /// </summary>
        public bool IsWhatWasAskedFor
        {
            get
            {
                return Outcome != McpClientOutcome.Refused && Outcome != McpClientOutcome.Failed
                    && Outcome != McpClientOutcome.NotAttempted && Outcome != McpClientOutcome.SettingsNotSet;
            }
        }

        /// <summary>Whether the app has this install's entry after a pass that registers, its approval as asked or not.</summary>
        public bool HasTheEntry
        {
            get
            {
                return Outcome == McpClientOutcome.Registered || Outcome == McpClientOutcome.AlreadyRegistered
                    || Outcome == McpClientOutcome.SettingsUpdated || Outcome == McpClientOutcome.SettingsNotSet;
            }
        }

        /// <summary>The record's word for a pass.</summary>
        public static string Word(McpClientPass pass)
        {
            switch (pass)
            {
                case McpClientPass.Install: return "install";
                case McpClientPass.Update: return "update";
                case McpClientPass.Launch: return "launch";
                case McpClientPass.Settings: return "settings";
                default: return "uninstall";
            }
        }

        /// <summary>The record's word for an outcome. Published in McpServer/README.md, as <c>outlook_health</c> reports it.</summary>
        public static string Word(McpClientOutcome outcome)
        {
            switch (outcome)
            {
                case McpClientOutcome.Registered: return "registered";
                case McpClientOutcome.SettingsUpdated: return "settings_updated";
                case McpClientOutcome.SettingsNotSet: return "settings_not_set";
                case McpClientOutcome.AlreadyRegistered: return "already_registered";
                case McpClientOutcome.Unregistered: return "unregistered";
                case McpClientOutcome.NothingToUnregister: return "nothing_to_unregister";
                case McpClientOutcome.ClientNotFound: return "client_not_found";
                case McpClientOutcome.Refused: return "refused";
                case McpClientOutcome.Failed: return "failed";
                default: return "not_attempted";
            }
        }

        /// <summary>Every pass word, in the enum's order.</summary>
        public static IReadOnlyList<string> PassWords
        {
            get { return Enum.GetValues(typeof(McpClientPass)).Cast<McpClientPass>().Select(Word).ToList(); }
        }

        /// <summary>Every outcome word, in the enum's order.</summary>
        public static IReadOnlyList<string> OutcomeWords
        {
            get { return Enum.GetValues(typeof(McpClientOutcome)).Cast<McpClientOutcome>().Select(Word).ToList(); }
        }

        /// <summary>The pass a word names, or null.</summary>
        public static McpClientPass? ParsePass(string? word)
        {
            foreach (McpClientPass pass in Enum.GetValues(typeof(McpClientPass)))
            {
                if (Word(pass) == word)
                    return pass;
            }

            return null;
        }

        /// <summary>The outcome a word names, or null.</summary>
        public static McpClientOutcome? ParseOutcome(string? word)
        {
            foreach (McpClientOutcome outcome in Enum.GetValues(typeof(McpClientOutcome)))
            {
                if (Word(outcome) == word)
                    return outcome;
            }

            return null;
        }
    }

    /// <summary>What RegisterAI last said every app holds under OutlookAI's name, or why it said nothing.</summary>
    public sealed class McpClientStatusReading
    {
        public McpClientStatusReading(RegisterAiDocument? document, RegisterAiProblem? problem)
        {
            Document = document;
            Problem = problem?.Text;
            Log = problem?.Log;
        }

        /// <summary>Its answer, or null. Null means nothing is known about any app - which is not "nothing registered".</summary>
        public RegisterAiDocument? Document { get; }

        /// <summary>Why it did not answer, for a person, or null.</summary>
        public string? Problem { get; }

        /// <summary>The same for <c>outlook_health</c>, or null.</summary>
        public string? Log { get; }
    }

    /// <summary>One app as OutlookAI Settings show it: its switch, and one line under it.</summary>
    public sealed class McpClientLine
    {
        public McpClientLine(string client, string name, bool found, bool wanted, string text, bool problem)
        {
            Client = client;
            Name = name;
            Found = found;
            Wanted = wanted;
            Text = text;
            Problem = problem;
        }

        /// <summary>RegisterAI's id for the app, which its switch is stored under.</summary>
        public string Client { get; }

        /// <summary>RegisterAI's name for it, which its switch is called by.</summary>
        public string Name { get; }

        /// <summary>Whether RegisterAI found it on this PC.</summary>
        public bool Found { get; }

        /// <summary>Whether its switch is on.</summary>
        public bool Wanted { get; }

        /// <summary>What it holds, or what its last check met.</summary>
        public string Text { get; }

        /// <summary>Whether that is something a person has to look at.</summary>
        public bool Problem { get; }
    }

    /// <summary>
    /// REGISTERING OUTLOOKAI'S MAIL SERVER IN THE AI APPS THROUGH REGISTERAI (Q246, decided by the
    /// maintainer 2026-12-15, in his words: "do it the same as browserai").
    /// <para>
    /// <b>No app is named here.</b> Decided by the maintainer 2026-12-26: <i>"I'd rather have outlookai and
    /// browserai not specify any speccific harness and just call registerai. Registerai then registers everything it
    /// supports and reports it if there is any issue."</i> So a call names no app, but for the ones a person switched
    /// off (<see cref="McpClientReconciler.HarnessArguments"/>), and every app RegisterAI reports is shown by
    /// the name, the error and the advice it gives, one that did not exist when this was written included.
    /// </para>
    /// <para>
    /// <b>What is OutlookAI's and what is RegisterAI's.</b> RegisterAI finds the apps, reads each one's entry,
    /// decides whether it is this install's own, writes only where it differs, reads it back, and answers with one
    /// JSON document. What stays here is what makes it OutlookAI's: the install folder that makes an entry
    /// ours (<c>--owned-root</c>), the command an entry names, and the sentences a person reads. No call
    /// passes <c>--replace</c> or <c>--take-over</c>: an entry of ours that names this install is kept with what a
    /// person added to it, and one OutlookAI did not write is never touched.
    /// </para>
    /// <para>
    /// Never throws. Nothing here touches Outlook (Q164 (a)); the add-in runs it off its UI thread.
    /// </para>
    /// </summary>
    public static class McpClientRegistrar
    {
        /// <summary>The name every app is given.</summary>
        public const string ServerName = AddInServerContract.ServerName;

        /// <summary>The installed server, under the install folder.</summary>
        public const string InstalledServerRelativePath = @"McpServer\OutlookAI.McpServer.exe";

        /// <summary>
        /// How long one run of RegisterAI is waited for: the 30 s it gives itself, and a margin for it to stop
        /// what it started and answer. Its own measurement of 2026-12-26 for three apps: 2.5 s when it had to
        /// write, 0.6 s when nothing had to change.
        /// </summary>
        public static readonly TimeSpan RunWait = TimeSpan.FromSeconds(32);

        /// <summary>The server an install folder holds.</summary>
        public static string ServerPathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", InstalledServerRelativePath);
        }

        /// <summary>The install folder setup recorded (<c>HKCU\Software\OutlookAI\InstallDir</c>), or null.</summary>
        public static string? InstalledDirectory()
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.AppKeyPath))
                {
                    string? dir = key?.GetValue(AddInServerContract.InstallDirValueName) as string;
                    return string.IsNullOrWhiteSpace(dir) ? null : dir;
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }

        /// <summary><c>status</c>: what every app holds.</summary>
        public static List<string> StatusArguments(string installDir)
        {
            return Arguments("status", installDir, Enumerable.Empty<string>(), true);
        }

        /// <summary><c>describe</c>: what this RegisterAI knows, its apps among it. It reads and changes nothing on the PC.</summary>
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
        /// What every app holds under OutlookAI's name, through RegisterAI's <c>status</c>, which writes
        /// nothing. Never throws: a RegisterAI that could not be asked is a reading that says why.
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
        /// One line of the window per app, in RegisterAI's order: what it holds, from RegisterAI's own answer, and once
        /// what its last check met where that is still so. With no answer there is the last check of each app alone,
        /// so that a switch does not go when RegisterAI does. No list of apps: one a later RegisterAI adds is a line.
        /// </summary>
        /// <param name="document">What RegisterAI answered, or null while there is none.</param>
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
                McpClientPassReport? last = records.FirstOrDefault(r => r.Client == result.Harness && !r.IsWhatWasAskedFor);
                bool still = last != null && !AsAsked(result, last, settings);
                return new McpClientLine(result.Harness, result.Name, result.Path != null, wanted,
                    still ? last!.Detail : Describe(result, wanted), still || IsProblem(result, wanted));
            }).ToList();
        }

        /// <summary>
        /// What the last check of an app said, where RegisterAI gives no answer now. A check made while the switch stood
        /// the other way is said to be one: its own words, "as OutlookAI Settings say", are not true any more.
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

        /// <summary>Whether what an app holds now is what its last check asked for and did not get.</summary>
        private static bool AsAsked(RegisterAiResult now, McpClientPassReport last, McpClientSettings settings)
        {
            if (NotFound(now))
                return true;
            if (now.Error != null)
                return false;
            if (!settings.Wants(now.Harness))
                return !now.After.MayBeOurs && !settings.RemovalOwed.Contains(now.Harness, StringComparer.Ordinal);
            if (now.After.State != "ours")
                return false;
            return last.Outcome != McpClientOutcome.SettingsNotSet || now.After.ToolApproval == null
                || (now.After.ToolApproval == RegisterAiOptions.Approve) == settings.RunsToolsWithoutAsking;
        }

        /// <summary>
        /// What one app holds, in sentences, for OutlookAI Settings: the entry, whether the app asks before the
        /// tools, RegisterAI's error and advice, and what the next check does where that differs from the
        /// person's choice.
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
                    // Without its path: that is this install's, or the entry would not be ours. Setup's log and outlook_health have it.
                    text = app + " has OutlookAI's mail server registered." + (wanted ? "" : " The next check removes it, as the switch says.") + Lost(result);
                    // A status does not say so, and a register does, in its own words.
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
                    // A word a later RegisterAI adds: shown as it stands, and judged by the entry that is there.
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

            // The line to run by hand adds a new entry. Where the old one is still there, it would go over it and lose
            // what a person set in it, such as the switch that kept it off.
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
                    // It was never OutlookAI's, so there is nothing of OutlookAI's to remove.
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

        /// <summary>An app a person switched off that holds no entry of ours: a register left it out, and nothing was run there.</summary>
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
        /// Whether the app is not on this PC: RegisterAI found no program, and no entry to say something about. It
        /// gives such a result an error too, which is no problem to show.
        /// </summary>
        private static bool NotFound(RegisterAiResult result)
        {
            return result.Path == null && (result.After.State == "absent" || result.After.State == "unknown");
        }

        /// <summary>Whether an entry of ours is left of an app that is not on this PC: no change goes without the app's own program.</summary>
        private static bool Stranded(RegisterAiResult result)
        {
            return result.Path == null && result.After.IsOurs;
        }

        /// <summary>What there is to say of such an entry, in a report and in the window alike.</summary>
        /// <param name="wanted">Whether the app is on; null at an uninstall, after which nothing is done any more.</param>
        private static string StaysAsItIs(RegisterAiResult result, bool? wanted)
        {
            return result.Name + " itself was not found for this user, so OutlookAI's entry there, which names '" + result.After.Command + "', stays as it is."
                + (wanted == null ? "" : " The first Outlook start after " + result.Name + " is installed " + (wanted.Value ? "brings it up to date." : "takes it out."));
        }

        /// <summary>That what a person had added to an entry of ours went with it: RegisterAI writes a new one in its place.</summary>
        private static string Lost(RegisterAiResult result)
        {
            return result.Action == "replaced" && result.Before.HasMore && !result.After.HasMore
                ? " The arguments or variables somebody had added to the old entry were not carried over."
                : "";
        }

        /// <summary>
        /// That what an app holds could not be read. RegisterAI's error says it with the app, the file and the place in
        /// it, and is then not said twice; one that does not name the app gets this sentence before it.
        /// </summary>
        private static string Unreadable(RegisterAiResult result)
        {
            return result.Error != null && result.Error.IndexOf(result.Name, StringComparison.Ordinal) >= 0
                ? ""
                : "What " + result.Name + " has registered is not known.";
        }

        /// <summary>That the entry is somebody else's. RegisterAI's error for it says the same with the app's name, and is then not said twice.</summary>
        private static string Foreign(RegisterAiResult result)
        {
            return result.Error != null && result.Error.IndexOf(result.Name, StringComparison.Ordinal) >= 0
                ? ""
                : result.Name + " has an '" + ServerName + "' entry that OutlookAI did not write, naming '" + (result.Before.Command ?? "<no local command>") + "'. OutlookAI leaves it alone.";
        }

        /// <summary>What a person does who wants this install in place of somebody else's entry.</summary>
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

        /// <summary>RegisterAI's error and every advice the error does not say already, each after a space.</summary>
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

    /// <summary>
    /// The record of the last registration pass, under <see cref="AddInServerContract.McpClientsKeyPath"/>:
    /// each app's in a subkey named by RegisterAI's id for it, and what kept the pass as a whole from doing its work on the
    /// key itself. Written for a person - Settings shows it and <c>outlook_health</c> reports it - and never
    /// read to decide anything: what an app holds is in its own configuration, and RegisterAI reads it
    /// there. Never throws.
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

                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath, writable: true))
                    key?.DeleteValue(AddInServerContract.McpClientLastOutcomeValueName, throwOnMissingValue: false);
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
            }
        }

        private static void Write(McpClientPassReport report)
        {
            using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(KeyPath(report.Client)))
            {
                if (key == null)
                    return;
                key.SetValue(AddInServerContract.McpClientNameValueName, report.Name, RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastPassValueName, McpClientPassReport.Word(report.Pass), RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastOutcomeValueName, McpClientPassReport.Word(report.Outcome), RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastActionValueName, report.Action ?? "", RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastDetailValueName, report.Detail, RegistryValueKind.String);
                if (report.Log == report.Detail)
                    key.DeleteValue(AddInServerContract.McpClientLastLogValueName, throwOnMissingValue: false);
                else
                    key.SetValue(AddInServerContract.McpClientLastLogValueName, report.Log, RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastCommandValueName, report.Command ?? "", RegistryValueKind.String);
                key.SetValue(AddInServerContract.McpClientLastPassUtcValueName, DateTime.SpecifyKind(report.Utc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture), RegistryValueKind.String);
            }
        }

        /// <summary>The last pass recorded for every app that has one.</summary>
        public static IReadOnlyList<McpClientPassReport> ReadAll()
        {
            var reports = new List<McpClientPassReport>();
            try
            {
                using (RegistryKey? clients = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath))
                {
                    foreach (string client in clients?.GetSubKeyNames() ?? Array.Empty<string>())
                    {
                        McpClientPassReport? report = Read(client);
                        if (report != null)
                            reports.Add(report);
                    }
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client records: " + ex.Message);
            }

            return reports;
        }

        /// <summary>What kept the last pass from doing its work in any app, or null.</summary>
        public static McpClientPassReport? ReadProblem()
        {
            return Read("");
        }

        /// <summary>The last pass recorded for <paramref name="client"/>, or null when none was.</summary>
        public static McpClientPassReport? Read(string client)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(KeyPath(client)))
                {
                    if (key == null)
                        return null;
                    McpClientPass? pass = McpClientPassReport.ParsePass(key.GetValue(AddInServerContract.McpClientLastPassValueName) as string);
                    McpClientOutcome? outcome = McpClientPassReport.ParseOutcome(key.GetValue(AddInServerContract.McpClientLastOutcomeValueName) as string);
                    if (!pass.HasValue || !outcome.HasValue)
                        return null;
                    DateTime.TryParse(key.GetValue(AddInServerContract.McpClientLastPassUtcValueName) as string, CultureInfo.InvariantCulture,
                        DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime utc);
                    return new McpClientPassReport(
                        client,
                        Blank(key.GetValue(AddInServerContract.McpClientNameValueName) as string) ?? client,
                        pass.Value,
                        outcome.Value,
                        Blank(key.GetValue(AddInServerContract.McpClientLastActionValueName) as string),
                        key.GetValue(AddInServerContract.McpClientLastDetailValueName) as string ?? "",
                        Blank(key.GetValue(AddInServerContract.McpClientLastCommandValueName) as string),
                        utc,
                        Blank(key.GetValue(AddInServerContract.McpClientLastLogValueName) as string));
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }

        private static string KeyPath(string client)
        {
            return client.Length == 0 ? AddInServerContract.McpClientsKeyPath : AddInServerContract.McpClientsKeyPath + "\\" + client;
        }

        /// <summary>A value the registry keeps as empty where there is none.</summary>
        internal static string? Blank(string? value)
        {
            return string.IsNullOrEmpty(value) ? null : value;
        }
    }
}
