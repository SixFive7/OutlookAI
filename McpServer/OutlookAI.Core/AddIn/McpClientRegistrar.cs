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
        /// <summary>Claude Code, whose command line RegisterAI runs.</summary>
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

        /// <summary>The entry was this install's already, and only Codex's settings on it were written.</summary>
        SettingsUpdated,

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
        public McpClientReading(string client, string state, string? command, string? resolvesTo, string? clientPath, string? config, string? error, IReadOnlyList<string> adviceCodes, string? toolApproval = null)
        {
            ToolApproval = toolApproval;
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

        /// <summary>
        /// Whether the app asks before the entry's tools, in RegisterAI's word - <c>approve</c>, another word as
        /// it stands, <c>none</c> for no line - or null where RegisterAI says nothing of it
        /// (<see cref="RegisterAiEntry.ToolApproval"/>).
        /// </summary>
        public string? ToolApproval { get; }
    }

    /// <summary>One <c>status</c> run of RegisterAI: every app's reading, or why there is none.</summary>
    public sealed class McpClientStatusReading
    {
        public McpClientStatusReading(string registerAi, bool answered, string? problem, IReadOnlyList<McpClientReading> readings, string? version = null, bool takesOptions = false)
        {
            Version = version;
            TakesOptions = takesOptions;
            RegisterAi = registerAi;
            Answered = answered;
            Problem = problem;
            Readings = readings;
        }

        /// <summary>The RegisterAI that was asked.</summary>
        public string RegisterAi { get; }

        /// <summary>The version it gave for itself, or null.</summary>
        public string? Version { get; }

        /// <summary>Whether that RegisterAI takes the options beside the entry (<see cref="RegisterAiOptions.TakenBy"/>).</summary>
        public bool TakesOptions { get; }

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
    /// maintainer 2026-12-15, in his words: "do it the same as browserai"), for Claude Code and for Codex,
    /// the ChatGPT app's agent, as his answer of the same day asks (Q250, Q252).
    /// <para>
    /// <b>What is OutlookAI's and what is RegisterAI's.</b> RegisterAI reads an app's entry, decides
    /// whether it is this install's own, runs the app's own <c>mcp add</c> or <c>mcp remove</c>, reads
    /// the entry back, and answers with one JSON document. What stays here is what makes it OutlookAI's:
    /// the install folder that makes an entry ours (<c>--owned-root</c>), the command a write hands over,
    /// and the sentences a person reads - BrowserAI's <c>McpRegistrar</c>. When to write, and what, is
    /// <see cref="McpClientReconciler"/>'s.
    /// </para>
    /// <para>
    /// <b>RegisterAI's rules stand.</b> An absent entry is added; an entry of ours naming another file - an
    /// older install's - is pointed at this one; an entry OutlookAI did not write is never touched, and
    /// neither is a configuration RegisterAI could not read. No write passes <c>--replace</c>:
    /// <c>codex mcp add</c> builds a fresh entry, so a rewrite drops whatever a person set on it - its
    /// timeouts and its tool approval mode among them (measured 2026-12-15 at codex-cli 0.166.0-alpha.6).
    /// </para>
    /// <para>
    /// <b>Status passes the install folder alone.</b> With the server's command after <c>--</c>,
    /// RegisterAI reads an entry of ours spelled differently as <c>ours-stale</c>, and the add-in wrote
    /// Claude Code's entry as <c>${LOCALAPPDATA}/...</c> until 2026-12-15: measured that day, such an
    /// entry reads <c>ours</c> with the folder alone and <c>ours-stale</c> with the command. So a reconcile
    /// leaves it as it is, and only a write - which names the command - would replace it.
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

        /// <summary>RegisterAI's own <c>--timeout</c> for a run that writes: its default.</summary>
        public const int PassTimeoutSeconds = 30;

        /// <summary>How long a write waits for RegisterAI: its own budget and a margin for it to stop its clients and answer.</summary>
        public static readonly TimeSpan PassWait = TimeSpan.FromSeconds(PassTimeoutSeconds + 2);

        /// <summary>RegisterAI's own <c>--timeout</c> for a <c>status</c> read. Measured 0.2 to 0.9 s on 2026-12-15.</summary>
        public const int StatusTimeoutSeconds = 10;

        /// <summary>How long a <c>status</c> read waits for RegisterAI.</summary>
        public static readonly TimeSpan StatusWait = TimeSpan.FromSeconds(StatusTimeoutSeconds + 2);

        /// <summary>The server an install folder holds.</summary>
        public static string ServerPathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", InstalledServerRelativePath);
        }

        /// <summary>The line that adds the entry to <paramref name="client"/> by hand.</summary>
        public static string ManualAddCommand(string client, string serverPath)
        {
            return client == McpClients.ClaudeCode
                ? "claude mcp add " + ServerName + " --scope user -- \"" + serverPath + "\""
                : "codex mcp add " + ServerName + " -- \"" + serverPath + "\"";
        }

        /// <summary>The line that removes the entry from <paramref name="client"/> by hand.</summary>
        public static string ManualRemoveCommand(string client)
        {
            return client == McpClients.ClaudeCode
                ? "claude mcp remove " + ServerName + " --scope user"
                : "codex mcp remove " + ServerName;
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

        /// <summary>
        /// <c>register</c> for one app, at user scope, naming the installed server, with the
        /// <paramref name="options"/> a RegisterAI that takes them is given (<see cref="RegisterAiOptions"/>).
        /// </summary>
        public static List<string> RegisterArguments(string client, string installDir, IReadOnlyList<string>? options = null)
        {
            var arguments = new List<string>
            {
                "register", "--name", ServerName, "--client", client, "--scope", "user", "--owned-root", installDir,
                "--timeout", PassTimeoutSeconds.ToString(CultureInfo.InvariantCulture),
            };
            if (options != null)
                arguments.AddRange(options);
            arguments.Add("--");
            arguments.Add(ServerPathUnder(installDir));
            return arguments;
        }

        /// <summary><c>unregister</c> for one app, at user scope: only an entry of ours goes.</summary>
        public static List<string> UnregisterArguments(string client, string installDir)
        {
            return new List<string>
            {
                "unregister", "--name", ServerName, "--client", client, "--scope", "user", "--owned-root", installDir,
                "--timeout", PassTimeoutSeconds.ToString(CultureInfo.InvariantCulture), "--", ServerPathUnder(installDir),
            };
        }

        /// <summary>
        /// What every app holds under OutlookAI's name, through RegisterAI's <c>status</c>, which writes
        /// nothing. A RegisterAI that could not be asked is never "nothing registered": every app then reads
        /// as unknown, with the reason in <see cref="McpClientStatusReading.Problem"/>. Never throws.
        /// </summary>
        public static McpClientStatusReading ReadStatus(string installDir, IRegisterAi tool)
        {
            return ReadStatus(installDir, tool, out _);
        }

        /// <summary><see cref="ReadStatus(string, IRegisterAi)"/>, and the document it was read from, or null.</summary>
        public static McpClientStatusReading ReadStatus(string installDir, IRegisterAi tool, out RegisterAiDocument? document)
        {
            document = null;
            string executable = tool == null ? RegisterAiTool.PathUnder(installDir) : tool.Executable;
            try
            {
                if (tool == null || !tool.Exists)
                    return Unanswered(executable, "RegisterAI is not installed at '" + executable + "'");

                RegisterAiRun run = tool.Run(StatusArguments(installDir), StatusWait);
                if (!RegisterAiDocument.TryRead(run, out document, out string problem))
                    return Unanswered(executable, "RegisterAI at '" + executable + "' gave no answer: " + problem);

                return ReadingFrom(executable, document!);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                document = null;
                return Unanswered(executable, "asking RegisterAI failed: " + ex.Message);
            }
        }

        /// <summary>Every app's reading in a <c>status</c> document.</summary>
        public static McpClientStatusReading ReadingFrom(string executable, RegisterAiDocument document)
        {
            var readings = new List<McpClientReading>();
            foreach (string client in McpClients.All)
            {
                RegisterAiResult? result = document.For(client);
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
                    result.Advice.Select(a => a.Code).ToList(),
                    result.Before.ToolApproval));
            }

            return new McpClientStatusReading(executable, true, null, readings, document.Version, RegisterAiOptions.TakenBy(document));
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

        /// <summary>What a write that registers came to, from RegisterAI's answer about <paramref name="client"/>.</summary>
        public static McpClientPassReport RegistrationReport(string client, McpClientPass pass, RegisterAiResult result, string server, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            string manual = !string.IsNullOrEmpty(result.Manual) ? result.Manual! : ManualAddCommand(client, server);
            string settingsNote = SettingsNotSet(result);
            switch (result.Action)
            {
                case "added":
                    return new McpClientPassReport(pass, McpClientOutcome.Registered, result.Action,
                        "Registered OutlookAI's mail server in " + app + " for this user, pointing at '" + server + "'. " + NewSessionNote(client) + settingsNote,
                        result.After.Command ?? server, result.ClientPath, utc);
                case "replaced":
                    return new McpClientPassReport(pass, McpClientOutcome.Registered, result.Action,
                        app + "'s entry for OutlookAI named '" + (result.Before.Command ?? "<none>") + "', which is gone or is not this install's mail server; "
                        + "it now points at '" + server + "'. " + NewSessionNote(client) + settingsNote,
                        result.After.Command ?? server, result.ClientPath, utc);
                case RegisterAiOptions.UpdatedAction:
                    return new McpClientPassReport(pass, McpClientOutcome.SettingsUpdated, result.Action,
                        app + "'s entry for OutlookAI was already this install's; only its settings were brought to OutlookAI Settings'. " + NewSessionNote(client) + settingsNote,
                        result.After.Command ?? result.Before.Command ?? server, result.ClientPath, utc);
                case "none":
                    return new McpClientPassReport(pass, McpClientOutcome.AlreadyRegistered, result.Action,
                        app + " already has OutlookAI's mail server at '" + (result.Before.Command ?? server) + "', and it was left exactly as it is." + settingsNote,
                        result.Before.Command ?? server, result.ClientPath, utc);
                case "refused-foreign":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        app + " has an 'outlookai' entry that OutlookAI did not write, naming '" + (result.Before.Command ?? "<no local command>") + "'. "
                        + "Nothing was changed: OutlookAI never adopts, overwrites or removes an entry it did not write. "
                        + "To use this install instead, run '" + ManualRemoveCommand(client) + "'; OutlookAI registers itself at the next Outlook start.",
                        result.Before.Command, result.ClientPath, utc);
                case "refused-unreadable":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        (result.Error ?? app + "'s configuration could not be read.") + " What " + app + " has registered is unknown, and OutlookAI changes nothing it could not read.",
                        null, result.ClientPath, utc);
                case "client-not-found":
                    return ClientNotFound(client, pass, false, server, utc);
                default:
                    return new McpClientPassReport(pass, McpClientOutcome.Failed, result.Action,
                        "OutlookAI could not register its mail server in " + app + ". " + What(client, result)
                        + "The mail server is installed and working; what is missing is " + app + "'s pointer at it. To add it by hand, run: " + manual,
                        server, result.ClientPath, utc);
            }
        }

        /// <summary>What a write that removes came to, from RegisterAI's answer about <paramref name="client"/>.</summary>
        public static McpClientPassReport RemovalReport(string client, McpClientPass pass, RegisterAiResult result, string server, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            switch (result.Action)
            {
                case "removed":
                    return new McpClientPassReport(pass, McpClientOutcome.Unregistered, result.Action,
                        "Removed OutlookAI's mail server from " + app + " for this user. " + NewSessionNote(client)
                        + (pass == McpClientPass.Uninstall ? "" : " It stays out while OutlookAI Settings say so."),
                        result.Before.Command, result.ClientPath, utc);
                case "none":
                    return NothingToUnregister(client, pass, utc);
                case "refused-foreign":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        app + "'s 'outlookai' entry names '" + (result.Before.Command ?? "<no local command>") + "', which OutlookAI did not write, so it was left as it is.",
                        result.Before.Command, result.ClientPath, utc);
                case "refused-unreadable":
                    return new McpClientPassReport(pass, McpClientOutcome.Refused, result.Action,
                        (result.Error ?? app + "'s configuration could not be read.") + " What " + app + " has registered is unknown, so nothing was removed.",
                        null, result.ClientPath, utc);
                case "client-not-found":
                    return ClientNotFound(client, pass, true, server, utc);
                default:
                    return new McpClientPassReport(pass, McpClientOutcome.Failed, result.Action,
                        "OutlookAI could not remove its mail server from " + app + ". " + What(client, result)
                        + app + " may still point at it. To remove it by hand, run: " + ManualRemoveCommand(client),
                        result.Before.Command, result.ClientPath, utc);
            }
        }

        /// <summary>A RegisterAI run that gave no document.</summary>
        public static McpClientPassReport NoAnswer(string client, McpClientPass pass, bool removing, IRegisterAi tool, string problem, string server, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            string said = "RegisterAI at '" + tool.Executable + "' gave no answer: " + problem.TrimEnd('.') + ". ";
            return removing
                ? new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    "OutlookAI could not remove its mail server from " + app + ". " + said + app + " may still point at it. To remove it by hand, run: " + ManualRemoveCommand(client),
                    null, null, utc)
                : new McpClientPassReport(pass, McpClientOutcome.Failed, null,
                    "OutlookAI could not register its mail server in " + app + ". " + said + "To add it by hand, run: " + ManualAddCommand(client, server),
                    server, null, utc);
        }

        /// <summary>An app RegisterAI did not find: nothing to do, and nothing wrong.</summary>
        public static McpClientPassReport ClientNotFound(string client, McpClientPass pass, bool removing, string server, DateTime utc)
        {
            string app = McpClients.DisplayName(client);
            return new McpClientPassReport(pass, McpClientOutcome.ClientNotFound, "client-not-found",
                removing
                    ? app + " was not found for this user, so there was nothing to remove OutlookAI from."
                    : app + " was not found for this user, so there is nothing to register with. OutlookAI registers itself there at the first Outlook start after it is installed.",
                removing ? null : server, null, utc);
        }

        /// <summary>No entry to remove, and none wanted.</summary>
        public static McpClientPassReport NothingToUnregister(string client, McpClientPass pass, DateTime utc)
        {
            return new McpClientPassReport(pass, McpClientOutcome.NothingToUnregister, null,
                McpClients.DisplayName(client) + " has no OutlookAI entry"
                + (pass == McpClientPass.Uninstall ? " to remove." : ", as OutlookAI Settings say."),
                null, null, utc);
        }

        private static McpClientStatusReading Unanswered(string executable, string problem)
        {
            var readings = McpClients.All
                .Select(c => new McpClientReading(c, "unknown", null, null, null, null, null, Array.Empty<string>()))
                .ToList();
            return new McpClientStatusReading(executable, false, problem, readings);
        }

        /// <summary>The sentence about sessions that were open before a change.</summary>
        private static string NewSessionNote(string client)
        {
            return client == McpClients.ClaudeCode
                ? "A Claude Code session already open does not see the change; a new one does."
                : "A conversation already open in Codex does not see the change; a new one does.";
        }

        /// <summary>RegisterAI's advice that a Codex setting did not take, as a sentence, or nothing.</summary>
        private static string SettingsNotSet(RegisterAiResult result)
        {
            RegisterAiAdvice? advice = result.Advice.FirstOrDefault(a => a.Code == RegisterAiOptions.SettingsNotSetAdvice);
            return advice == null ? "" : " " + (string.IsNullOrWhiteSpace(advice.Text) ? "A Codex setting did not take; the entry itself stands." : advice.Text.Trim());
        }

        /// <summary>RegisterAI's reason and what the app printed, each a sentence, or nothing.</summary>
        private static string What(string client, RegisterAiResult result)
        {
            string text = "";
            if (!string.IsNullOrWhiteSpace(result.Error))
                text += result.Error!.Trim().TrimEnd('.') + ". ";
            if (!string.IsNullOrWhiteSpace(result.Said))
                text += "What " + McpClients.DisplayName(client) + " printed: " + result.Said!.Trim().TrimEnd('.') + ". ";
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
