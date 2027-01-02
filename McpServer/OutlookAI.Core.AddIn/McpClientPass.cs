// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Which event asked for a registration pass.</summary>
    public enum McpClientPass
    {
        /// <summary>Setup, on a machine where OutlookAI was not installed.</summary>
        Install,

        /// <summary>Setup over an installed OutlookAI, as the updater runs it.</summary>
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
        /// The entry is there, and its approval or a time limit is not as OutlookAI asked (RegisterAI's exit code 6). The detail has
        /// the reason.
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

    /// <summary>What a pass did in one app, or why the pass as a whole did nothing, as it is recorded and shown.</summary>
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

        /// <summary>What a person reads: what was done, RegisterAI's error and its advice, and the line to run by hand when a change failed.</summary>
        public string Detail { get; }

        /// <summary>
        /// The same for setup's log and <c>outlook_health</c>, which also get what only a program's maker can use
        /// (<see cref="RegisterAiProblem"/>).
        /// </summary>
        public string Log { get; }

        /// <summary>The command the entry names afterwards, or null.</summary>
        public string? Command { get; }

        public DateTime Utc { get; }

        /// <summary>
        /// Whether the PC is as the pass was asked to leave it. An app that is not installed counts: there is nothing to do for it.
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

        /// <summary>The record's word for an outcome, which <c>outlook_health</c> reports too. McpServer/README.md lists them.</summary>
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

        /// <summary>Its answer, or null. Null means that nothing is known of any app, which is not the same as nothing registered.</summary>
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
}
