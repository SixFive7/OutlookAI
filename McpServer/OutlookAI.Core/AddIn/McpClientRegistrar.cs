using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The apps RegisterAI registers a server with, by RegisterAI's own ids.</summary>
    public static class McpClients
    {
        /// <summary>Claude Code. The add-in registers OutlookAI there itself (McpRegistrationService); RegisterAI only reads it.</summary>
        public const string ClaudeCode = "claude-code";

        /// <summary>Codex - the ChatGPT app's coding agent, whose command line RegisterAI runs.</summary>
        public const string Codex = "codex";

        /// <summary>Both, in the order RegisterAI reports them.</summary>
        public static readonly IReadOnlyList<string> All = new[] { ClaudeCode, Codex };

        /// <summary>What a sentence calls the app.</summary>
        public static string DisplayName(string client)
        {
            if (client == ClaudeCode)
                return "Claude Code";
            if (client == Codex)
                return "Codex";
            return client;
        }
    }

    /// <summary>Which event asked for a registration pass.</summary>
    public enum McpClientPass
    {
        /// <summary>Setup, on a machine where OutlookAI was not installed.</summary>
        Install,

        /// <summary>Setup again over an installed OutlookAI - the silent run the updater starts, among others.</summary>
        Update,

        /// <summary>The uninstaller, before it removes the files.</summary>
        Uninstall,

        /// <summary>OutlookAI Settings' Register button.</summary>
        SettingsRegister,

        /// <summary>OutlookAI Settings' Remove button.</summary>
        SettingsRemove,
    }

    /// <summary>What one pass came to.</summary>
    public enum McpClientOutcome
    {
        /// <summary>The entry was written, where there was none or where ours named another file.</summary>
        Registered,

        /// <summary>An entry of ours that names this install was there and was left as it is.</summary>
        AlreadyRegistered,

        /// <summary>Our entry was removed.</summary>
        Unregistered,

        /// <summary>There was no entry to remove.</summary>
        NothingToUnregister,

        /// <summary>The app is not installed for this user. Nothing to do, and nothing wrong.</summary>
        ClientNotFound,

        /// <summary>An entry OutlookAI did not write, or a configuration that could not be read: nothing was changed.</summary>
        Refused,

        /// <summary>RegisterAI or the app ran and the change was not made, or RegisterAI gave no answer.</summary>
        Failed,

        /// <summary>Nothing was run: RegisterAI, the mail server or its runtime is not installed.</summary>
        NotAttempted,
    }

    /// <summary>What a registration pass did, as the record and a person read it.</summary>
    public sealed class McpClientPassReport
    {
        public McpClientPassReport(McpClientPass pass, McpClientOutcome outcome, string? action, string detail, string? command, string? clientPath, DateTime utc)
        {
            Pass = pass;
            Outcome = outcome;
            Action = action;
            Detail = detail ?? "";
            Command = command;
            ClientPath = clientPath;
            Utc = utc;
        }

        public McpClientPass Pass { get; }

        public McpClientOutcome Outcome { get; }

        /// <summary>RegisterAI's own word for what it did, or null when it did not run or gave no answer.</summary>
        public string? Action { get; }

        /// <summary>One sentence or a few a person can act on, with the line to run by hand when something was not done.</summary>
        public string Detail { get; }

        /// <summary>The command the entry names afterwards, or that would have been registered.</summary>
        public string? Command { get; }

        /// <summary>The app's executable RegisterAI used, when it found one.</summary>
        public string? ClientPath { get; }

        public DateTime Utc { get; }

        /// <summary>
        /// Whether the machine is as the pass was asked to leave it. An app that is not installed counts:
        /// a machine without Codex is correctly set up for the Codex it does not have, as BrowserAI counts it.
        /// </summary>
        public bool IsWhatWasAskedFor
        {
            get { return Outcome != McpClientOutcome.Refused && Outcome != McpClientOutcome.Failed && Outcome != McpClientOutcome.NotAttempted; }
        }

        /// <summary>The record's word for a pass.</summary>
        public static string Word(McpClientPass pass)
        {
            switch (pass)
            {
                case McpClientPass.Install: return "install";
                case McpClientPass.Update: return "update";
                case McpClientPass.Uninstall: return "uninstall";
                case McpClientPass.SettingsRegister: return "settings_register";
                default: return "settings_remove";
            }
        }

        /// <summary>The record's word for an outcome. Published in McpServer/README.md, as <c>outlook_health</c> reports it.</summary>
        public static string Word(McpClientOutcome outcome)
        {
            switch (outcome)
            {
                case McpClientOutcome.Registered: return "registered";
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

    /// <summary>What RegisterAI reads one app to hold under OutlookAI's name.</summary>
    public sealed class McpClientReading
    {
        public McpClientReading(string client, string state, string? command, string? resolvesTo, string? clientPath, string? config, string? error, IReadOnlyList<string> adviceCodes)
        {
            Client = client;
            State = state;
            Command = command;
            ResolvesTo = resolvesTo;
            ClientPath = clientPath;
            Config = config;
            Error = error;
            AdviceCodes = adviceCodes;
        }

        /// <summary>RegisterAI's id for the app.</summary>
        public string Client { get; }

        /// <summary>RegisterAI's state word: <c>absent</c>, <c>ours</c>, <c>ours-stale</c>, <c>foreign</c>, <c>unreadable</c> or <c>unknown</c>.</summary>
        public string State { get; }

        public string? Command { get; }

        public string? ResolvesTo { get; }

        public string? ClientPath { get; }

        public string? Config { get; }

        public string? Error { get; }

        public IReadOnlyList<string> AdviceCodes { get; }
    }

    /// <summary>One <c>status</c> run of RegisterAI: every app's reading, or why there is none.</summary>
    public sealed class McpClientStatusReading
    {
        public McpClientStatusReading(string registerAi, bool answered, string? problem, IReadOnlyList<McpClientReading> readings)
        {
            RegisterAi = registerAi;
            Answered = answered;
            Problem = problem;
            Readings = readings;
        }

        /// <summary>The RegisterAI that was asked.</summary>
        public string RegisterAi { get; }

        /// <summary>Whether it answered. When it did not, nothing is known about any app - which is not "nothing registered".</summary>
        public bool Answered { get; }

        /// <summary>Why it did not answer, or null.</summary>
        public string? Problem { get; }

        public IReadOnlyList<McpClientReading> Readings { get; }

        public McpClientReading? For(string client)
        {
            return Readings.FirstOrDefault(r => r.Client == client);
        }
    }

    /// <summary>
    /// REGISTERING OUTLOOKAI'S MAIL SERVER IN OTHER APPS THROUGH REGISTERAI (Q246, decided by the
    /// maintainer 2026-12-15, in his words: "do it the same as browserai").
    /// <para>
    /// <b>What is OutlookAI's and what is RegisterAI's.</b> RegisterAI reads an app's entry, decides
    /// whether it is this install's own, runs the app's own <c>mcp add</c> or <c>mcp remove</c>, reads
    /// the entry back, and answers with one JSON document. What stays here is what makes it OutlookAI's:
    /// the install folder that makes an entry ours (<c>--owned-root</c>), the command each pass hands
    /// over, when a pass may run at all, and the sentences a person reads - BrowserAI's
    /// <c>McpRegistrar</c>, cut to the one app OutlookAI writes to.
    /// </para>
    /// <para>
    /// <b>Codex only, for writing.</b> Codex is the ChatGPT app's agent. Claude Code keeps the add-in's
    /// own registration, with the user's choice (McpRegistrationService); whether that moves to
    /// RegisterAI as well is the maintainer's to decide. <c>status</c> asks about both, so Settings and
    /// <c>outlook_health</c> show what each app holds.
    /// </para>
    /// <para>
    /// <b>The same rules as BrowserAI's passes.</b> Install and update register: an absent entry is
    /// added, an entry of ours naming another file - an older install's - is pointed at this one, an
    /// entry of ours naming this install is left exactly as it is, and an entry OutlookAI did not write
    /// is never touched. "Naming this install" is RegisterAI's comparison of the command as written,
    /// case aside: this install's server in forward slashes is ours-stale and written again, which drops
    /// what a person set on it (measured 2026-12-15). Uninstall removes only an entry of ours. <b>Settings' Register passes no
    /// <c>--replace</c></b>, where BrowserAI's page does: <c>codex mcp add</c> builds a fresh entry, so a
    /// rewrite drops whatever a person set on it - its startup and tool timeouts and its tool approval
    /// mode among them (measured 2026-12-15 at codex-cli 0.166.0-alpha.6) - and a current entry needs
    /// no rewrite.
    /// </para>
    /// <para>
    /// <b>Status passes the install folder alone.</b> With the server's command after <c>--</c>,
    /// RegisterAI reads an entry of ours spelled differently as <c>ours-stale</c>, and the add-in writes
    /// Claude Code's entry as <c>${LOCALAPPDATA}/...</c> on purpose: measured 2026-12-15, that entry
    /// read <c>ours</c> with the folder alone and <c>ours-stale</c> with the command.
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

        /// <summary>RegisterAI's own <c>--timeout</c> for a pass that writes: its default.</summary>
        public const int PassTimeoutSeconds = 30;

        /// <summary>How long a pass waits for RegisterAI: its own budget and a margin for it to stop its clients and answer.</summary>
        public static readonly TimeSpan PassWait = TimeSpan.FromSeconds(PassTimeoutSeconds + 2);

        /// <summary>RegisterAI's own <c>--timeout</c> for a <c>status</c> read. Measured 0.7 to 0.9 s on 2026-12-15.</summary>
        public const int StatusTimeoutSeconds = 10;

        /// <summary>How long a <c>status</c> read waits for RegisterAI.</summary>
        public static readonly TimeSpan StatusWait = TimeSpan.FromSeconds(StatusTimeoutSeconds + 2);

        /// <summary>The line that removes the entry by hand.</summary>
        public const string ManualRemoveCommand = "codex mcp remove " + ServerName;

        /// <summary>The server an install folder holds.</summary>
        public static string ServerPathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", InstalledServerRelativePath);
        }

        /// <summary>The line that adds the entry by hand.</summary>
        public static string ManualAddCommand(string serverPath)
        {
            return "codex mcp add " + ServerName + " -- \"" + serverPath + "\"";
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

        /// <summary><c>status</c> for every app, judged by the install folder alone (see the class remarks).</summary>
        public static List<string> StatusArguments(string installDir)
        {
            return new List<string>
            {
                "status", "--name", ServerName, "--owned-root", installDir,
                "--timeout", StatusTimeoutSeconds.ToString(CultureInfo.InvariantCulture),
            };
        }

        /// <summary><c>register</c> for Codex, at user scope, naming the installed server.</summary>
        public static List<string> RegisterArguments(string installDir)
        {
            return new List<string>
            {
                "register", "--name", ServerName, "--client", McpClients.Codex, "--scope", "user", "--owned-root", installDir,
                "--timeout", PassTimeoutSeconds.ToString(CultureInfo.InvariantCulture), "--", ServerPathUnder(installDir),
            };
        }

        /// <summary><c>unregister</c> for Codex, at user scope: only an entry of ours goes.</summary>
        public static List<string> UnregisterArguments(string installDir)
        {
            return new List<string>
            {
                "unregister", "--name", ServerName, "--client", McpClients.Codex, "--scope", "user", "--owned-root", installDir,
                "--timeout", PassTimeoutSeconds.ToString(CultureInfo.InvariantCulture), "--", ServerPathUnder(installDir),
            };
        }

        /// <summary>
        /// One pass for Codex: register for <see cref="McpClientPass.Install"/>, <see cref="McpClientPass.Update"/>
        /// and <see cref="McpClientPass.SettingsRegister"/>, unregister for the other two. Registering needs the
        /// server on disk and a runtime it can start on - a server that cannot start would fail in every new
        /// Codex conversation, the same reason the add-in holds back Claude Code's entry. Never throws.
        /// </summary>
        /// <param name="runtimeAvailable">Whether the server's .NET runtime is there; the product passes <see cref="ServerDotnetRuntime.IsAvailable"/>.</param>
        public static McpClientPassReport ApplyToCodex(McpClientPass pass, string installDir, IRegisterAi tool, Func<bool> runtimeAvailable, DateTime utc)
        {
            bool removing = pass == McpClientPass.Uninstall || pass == McpClientPass.SettingsRemove;
            string server = ServerPathUnder(installDir);
            try
            {
                if (tool == null || !tool.Exists)
                {
                    return new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                        "RegisterAI is not installed at '" + (tool == null ? RegisterAiTool.PathUnder(installDir) : tool.Executable) + "', so OutlookAI did not "
                        + (removing ? "remove its mail server from" : "register its mail server in") + " Codex. Running the OutlookAI installer again puts it there.",
                        server, null, utc);
                }

                if (!removing)
                {
                    if (!File.Exists(server))
                    {
                        return new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                            "The mail server is not installed at '" + server + "', so there is nothing to register in Codex.", server, null, utc);
                    }

                    if (runtimeAvailable != null && !runtimeAvailable())
                    {
                        return new McpClientPassReport(pass, McpClientOutcome.NotAttempted, null,
                            "The .NET 11 runtime the mail server needs is not installed, so OutlookAI did not register it in Codex, where it could not start. "
                            + "Running the OutlookAI installer again sets the runtime up, and then registers it.",
                            server, null, utc);
                    }
                }

                RegisterAiRun run = tool.Run(removing ? UnregisterArguments(installDir) : RegisterArguments(installDir), PassWait);
                if (!RegisterAiDocument.TryRead(run, out RegisterAiDocument? document, out string problem))
                    return NoAnswer(pass, removing, tool, problem, server, utc);

                RegisterAiResult? result = document!.For(McpClients.Codex);
                if (result == null)
                    return NoAnswer(pass, removing, tool, "its answer carried nothing about Codex", server, utc);

                return removing ? RemovalReport(pass, result, server, utc) : RegistrationReport(pass, result, server, utc);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    (removing ? "Removing OutlookAI's mail server from Codex failed: " : "Registering OutlookAI's mail server in Codex failed: ")
                    + ex.Message.TrimEnd('.') + ". "
                    + (removing ? "Codex may still point at it. To remove it by hand, run: " + ManualRemoveCommand : "To add it by hand, run: " + ManualAddCommand(server)),
                    server, null, utc);
            }
        }

        /// <summary>
        /// What every app holds under OutlookAI's name, through RegisterAI's <c>status</c>, which writes
        /// nothing. A RegisterAI that could not be asked is never "nothing registered": every app then reads
        /// as unknown, with the reason in <see cref="McpClientStatusReading.Problem"/>. Never throws.
        /// </summary>
        public static McpClientStatusReading ReadStatus(string installDir, IRegisterAi tool)
        {
            string executable = tool == null ? RegisterAiTool.PathUnder(installDir) : tool.Executable;
            try
            {
                if (tool == null || !tool.Exists)
                    return Unanswered(executable, "RegisterAI is not installed at '" + executable + "'");

                RegisterAiRun run = tool.Run(StatusArguments(installDir), StatusWait);
                if (!RegisterAiDocument.TryRead(run, out RegisterAiDocument? document, out string problem))
                    return Unanswered(executable, "RegisterAI at '" + executable + "' gave no answer: " + problem);

                var readings = new List<McpClientReading>();
                foreach (string client in McpClients.All)
                {
                    RegisterAiResult? result = document!.For(client);
                    if (result == null)
                    {
                        readings.Add(new McpClientReading(client, "unknown", null, null, null, null, "RegisterAI's answer carried nothing about " + McpClients.DisplayName(client) + ".", Array.Empty<string>()));
                        continue;
                    }

                    readings.Add(new McpClientReading(
                        client,
                        result.Before.State,
                        result.Before.Command,
                        result.Before.ResolvesTo,
                        result.ClientPath,
                        result.Config,
                        result.Error,
                        result.Advice.Select(a => a.Code).ToList()));
                }

                return new McpClientStatusReading(executable, true, null, readings);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                return Unanswered(executable, "asking RegisterAI failed: " + ex.Message);
            }
        }

        /// <summary>One sentence about one app's reading, for OutlookAI Settings.</summary>
        public static string Describe(McpClientReading reading)
        {
            if (reading == null)
                return "";

            string app = McpClients.DisplayName(reading.Client);
            switch (reading.State)
            {
                case "ours":
                    return app + " has OutlookAI's mail server registered for this user, pointing at this install: " + reading.Command;
                case "ours-stale":
                    return app + "'s entry for OutlookAI names '" + reading.Command + "', which is gone or is not this install's mail server.";
                case "foreign":
                    return app + " has an 'outlookai' entry that OutlookAI did not write, naming '" + (reading.Command ?? "<no local command>") + "'. OutlookAI leaves it alone.";
                case "absent":
                    return app + " has no OutlookAI entry for this user.";
                case "unreadable":
                    return (reading.Error ?? app + "'s configuration could not be read.") + " What " + app + " has registered is unknown.";
                default:
                    return app + " was not found for this user.";
            }
        }

        private static McpClientStatusReading Unanswered(string executable, string problem)
        {
            var readings = McpClients.All
                .Select(c => new McpClientReading(c, "unknown", null, null, null, null, null, Array.Empty<string>()))
                .ToList();
            return new McpClientStatusReading(executable, false, problem, readings);
        }

        private static McpClientPassReport RegistrationReport(McpClientPass pass, RegisterAiResult result, string server, DateTime utc)
        {
            string manual = !string.IsNullOrEmpty(result.Manual) ? result.Manual! : ManualAddCommand(server);
            switch (result.Action)
            {
                case "added":
                    return new McpClientPassReport(pass, McpClientOutcome.Registered, result.Action,
                        "Registered OutlookAI's mail server in Codex for this user, pointing at '" + server + "'. "
                        + "A conversation already open in Codex does not see it; a new one does.",
                        result.After.Command ?? server, result.ClientPath, utc);
                case "replaced":
                    return new McpClientPassReport(pass, McpClientOutcome.Registered, result.Action,
                        "Codex's entry for OutlookAI named '" + (result.Before.Command ?? "<none>") + "', which is gone or is not this install's mail server; "
                        + "it now points at '" + server + "'. A conversation already open in Codex does not see the change; a new one does.",
                        result.After.Command ?? server, result.ClientPath, utc);
                case "none":
                    return new McpClientPassReport(pass, McpClientOutcome.AlreadyRegistered, result.Action,
                        "Codex already has OutlookAI's mail server at '" + (result.Before.Command ?? server) + "', and it was left exactly as it is.",
                        result.Before.Command ?? server, result.ClientPath, utc);
                case "refused-foreign":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        "Codex has an 'outlookai' entry that OutlookAI did not write, naming '" + (result.Before.Command ?? "<no local command>") + "'. "
                        + "Nothing was changed: OutlookAI never adopts, overwrites or removes an entry it did not write. "
                        + "To use this install instead, run '" + ManualRemoveCommand + "' and register again in OutlookAI Settings.",
                        result.Before.Command, result.ClientPath, utc);
                case "refused-unreadable":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        (result.Error ?? "Codex's configuration could not be read.") + " What Codex has registered is unknown, and OutlookAI changes nothing it could not read.",
                        null, result.ClientPath, utc);
                case "client-not-found":
                    return new McpClientPassReport(pass, McpClientOutcome.ClientNotFound, result.Action,
                        "Codex was not found for this user, so there is nothing to register with. Once it is installed, register in OutlookAI Settings, or run: " + manual,
                        server, null, utc);
                default:
                    return new McpClientPassReport(pass, McpClientOutcome.Failed, result.Action,
                        "OutlookAI could not register its mail server in Codex. " + What(result)
                        + "The mail server is installed and working; what is missing is Codex's pointer at it. To add it by hand, run: " + manual,
                        server, result.ClientPath, utc);
            }
        }

        private static McpClientPassReport RemovalReport(McpClientPass pass, RegisterAiResult result, string server, DateTime utc)
        {
            switch (result.Action)
            {
                case "removed":
                    // BrowserAI's rule, and so OutlookAI's (Q246): an update registers an absent entry
                    // again, so a removal from Settings lasts until the next install or update.
                    return new McpClientPassReport(pass, McpClientOutcome.Unregistered, result.Action,
                        "Removed OutlookAI's mail server from Codex for this user. A conversation already open in Codex does not see the change; a new one does."
                        + (pass == McpClientPass.SettingsRemove ? " Setup registers it again the next time OutlookAI is installed or updated." : ""),
                        result.Before.Command, result.ClientPath, utc);
                case "none":
                    return new McpClientPassReport(pass, McpClientOutcome.NothingToUnregister, result.Action,
                        "Codex had no OutlookAI entry to remove.", null, result.ClientPath, utc);
                case "refused-foreign":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        "Codex's 'outlookai' entry names '" + (result.Before.Command ?? "<no local command>") + "', which OutlookAI did not write, so it was left as it is.",
                        result.Before.Command, result.ClientPath, utc);
                case "refused-unreadable":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        (result.Error ?? "Codex's configuration could not be read.") + " What Codex has registered is unknown, so nothing was removed.",
                        null, result.ClientPath, utc);
                case "client-not-found":
                    return new McpClientPassReport(pass, McpClientOutcome.ClientNotFound, result.Action,
                        "Codex was not found for this user, so there was nothing to remove OutlookAI from.", null, null, utc);
                default:
                    return new McpClientPassReport(pass, McpClientOutcome.Failed, result.Action,
                        "OutlookAI could not remove its mail server from Codex. " + What(result)
                        + "Codex may still point at it. To remove it by hand, run: " + ManualRemoveCommand,
                        result.Before.Command, result.ClientPath, utc);
            }
        }

        private static McpClientPassReport NoAnswer(McpClientPass pass, bool removing, IRegisterAi tool, string problem, string server, DateTime utc)
        {
            string said = "RegisterAI at '" + tool.Executable + "' gave no answer: " + problem.TrimEnd('.') + ". ";
            return removing
                ? new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    "OutlookAI could not remove its mail server from Codex. " + said + "Codex may still point at it. To remove it by hand, run: " + ManualRemoveCommand,
                    null, null, utc)
                : new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    "OutlookAI could not register its mail server in Codex. " + said + "To add it by hand, run: " + ManualAddCommand(server),
                    server, null, utc);
        }

        /// <summary>RegisterAI's reason and what Codex printed, each a sentence, or nothing.</summary>
        private static string What(RegisterAiResult result)
        {
            string text = "";
            if (!string.IsNullOrWhiteSpace(result.Error))
                text += result.Error!.Trim().TrimEnd('.') + ". ";
            if (!string.IsNullOrWhiteSpace(result.Said))
                text += "What Codex printed: " + result.Said!.Trim().TrimEnd('.') + ". ";
            return text;
        }
    }

    /// <summary>
    /// The record of the last registration pass for one app, under
    /// <see cref="AddInServerContract.McpClientsKeyPath"/>. Written for a person - Settings shows it and
    /// <c>outlook_health</c> reports it - and never read to decide anything: what an app holds is in its
    /// own configuration, and RegisterAI's <c>status</c> reads it there. Never throws.
    /// </summary>
    public static class McpClientRecord
    {
        public static void Write(string client, McpClientPassReport report)
        {
            if (report == null)
                return;
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client))
                {
                    if (key == null)
                        return;
                    key.SetValue(AddInServerContract.McpClientLastPassValueName, McpClientPassReport.Word(report.Pass), RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientLastOutcomeValueName, McpClientPassReport.Word(report.Outcome), RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientLastActionValueName, report.Action ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientLastDetailValueName, report.Detail, RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientLastCommandValueName, report.Command ?? "", RegistryValueKind.String);
                    key.SetValue(AddInServerContract.McpClientLastPassUtcValueName, DateTime.SpecifyKind(report.Utc, DateTimeKind.Utc).ToString("o", CultureInfo.InvariantCulture), RegistryValueKind.String);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                System.Diagnostics.Debug.WriteLine("MCP client record: " + ex.Message);
            }
        }

        /// <summary>The last pass recorded for <paramref name="client"/>, or null when none was.</summary>
        public static McpClientPassReport? Read(string client)
        {
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.McpClientsKeyPath + "\\" + client))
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
                        pass.Value,
                        outcome.Value,
                        Blank(key.GetValue(AddInServerContract.McpClientLastActionValueName) as string),
                        key.GetValue(AddInServerContract.McpClientLastDetailValueName) as string ?? "",
                        Blank(key.GetValue(AddInServerContract.McpClientLastCommandValueName) as string),
                        null,
                        utc);
                }
            }
            catch (Exception ex) when (ex is System.Security.SecurityException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return null;
            }
        }

        private static string? Blank(string? value)
        {
            return string.IsNullOrEmpty(value) ? null : value;
        }
    }
}
