using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One entry as RegisterAI reports it.</summary>
    public sealed class RegisterAiEntry
    {
        public RegisterAiEntry(string state, string? command, string? resolvesTo, string? toolApproval = null, RegisterAiCodexSettings? codex = null)
        {
            State = state;
            Command = command;
            ResolvesTo = resolvesTo;
            ToolApproval = toolApproval;
            Codex = codex;
        }

        /// <summary><c>absent</c>, <c>ours</c>, <c>ours-stale</c>, <c>foreign</c>, <c>unreadable</c> or <c>unknown</c>.</summary>
        public string State { get; }

        /// <summary>The command the entry names, or null.</summary>
        public string? Command { get; }

        /// <summary>The file that command resolves to, or null.</summary>
        public string? ResolvesTo { get; }

        /// <summary>
        /// Whether the app asks before the entry's tools, in RegisterAI's word: <c>approve</c>, another word as
        /// it stands, or <c>none</c> when the entry has no line. Null where RegisterAI says nothing: a version
        /// that does not set it in this app, no entry of ours, or one it could not read
        /// (<see cref="RegisterAiOptions.ToolApprovalMember"/>).
        /// </summary>
        public string? ToolApproval { get; }

        /// <summary>
        /// Codex's timeouts on the entry, from a RegisterAI that reads them (0.4.0, on an own Codex entry);
        /// null from one that does not, for every other entry, and where there is no entry.
        /// </summary>
        public RegisterAiCodexSettings? Codex { get; }
    }

    /// <summary>
    /// The timeouts of a Codex entry, as RegisterAI's <c>codex</c> object gives them
    /// (<see cref="RegisterAiOptions"/>). A key that is absent from the entry is null here, and every key
    /// is null beside an <see cref="Error"/>. Codex takes a timeout as a fraction of a second too, so the two
    /// are numbers and not whole ones: a hand-written 900.5 read as "none" would be written over.
    /// </summary>
    public sealed class RegisterAiCodexSettings
    {
        public RegisterAiCodexSettings(double? startupTimeoutSeconds, double? toolTimeoutSeconds, string? error)
        {
            StartupTimeoutSeconds = startupTimeoutSeconds;
            ToolTimeoutSeconds = toolTimeoutSeconds;
            Error = error;
        }

        /// <summary><c>startup_timeout_sec</c>, or null.</summary>
        public double? StartupTimeoutSeconds { get; }

        /// <summary><c>tool_timeout_sec</c>, or null.</summary>
        public double? ToolTimeoutSeconds { get; }

        /// <summary>Why the entry's settings could not be read, or null.</summary>
        public string? Error { get; }
    }

    /// <summary>A condition RegisterAI tells its caller about, by its published code.</summary>
    public sealed class RegisterAiAdvice
    {
        public RegisterAiAdvice(string code, string text, string? command)
        {
            Code = code;
            Text = text;
            Command = command;
        }

        public string Code { get; }

        public string Text { get; }

        public string? Command { get; }
    }

    /// <summary>What RegisterAI found and did for one client.</summary>
    public sealed class RegisterAiResult
    {
        public RegisterAiResult(
            string client,
            string? clientPath,
            string? config,
            RegisterAiEntry before,
            string? action,
            RegisterAiEntry after,
            string? said,
            IReadOnlyList<RegisterAiAdvice> advice,
            string? manual,
            string? error)
        {
            Client = client;
            ClientPath = clientPath;
            Config = config;
            Before = before;
            Action = action;
            After = after;
            Said = said;
            Advice = advice;
            Manual = manual;
            Error = error;
        }

        /// <summary>RegisterAI's id for the client: <c>claude-code</c> or <c>codex</c>.</summary>
        public string Client { get; }

        /// <summary>The client executable RegisterAI found, or null when it found none.</summary>
        public string? ClientPath { get; }

        /// <summary>The file the entry lives in.</summary>
        public string? Config { get; }

        /// <summary>The entry before anything ran; for <c>status</c>, the answer.</summary>
        public RegisterAiEntry Before { get; }

        /// <summary>What was done (<c>added</c>, <c>replaced</c>, <c>removed</c>, <c>none</c>, <c>refused-foreign</c>, <c>refused-unreadable</c>, <c>client-not-found</c>, <c>failed</c>), or null for <c>status</c>.</summary>
        public string? Action { get; }

        /// <summary>The entry afterwards; for <c>status</c>, the same as <see cref="Before"/>.</summary>
        public RegisterAiEntry After { get; }

        /// <summary>What the client printed while writing.</summary>
        public string? Said { get; }

        /// <summary>What a person still has to do.</summary>
        public IReadOnlyList<RegisterAiAdvice> Advice { get; }

        /// <summary>The PowerShell line that makes the same change by hand.</summary>
        public string? Manual { get; }

        /// <summary>Why the result is not what was asked for, or null.</summary>
        public string? Error { get; }
    }

    /// <summary>
    /// The document one run of RegisterAI wrote, as far as OutlookAI reads it, and the reader that
    /// refuses a document written to a schema this build was not written against - BrowserAI's
    /// <c>ToolDocuments</c>, on <see cref="JsonTree"/> so the add-in can read it on .NET Framework.
    /// <para>
    /// <b>Schema 1 is the contract.</b> RegisterAI publishes it with <c>describe</c> and promises a new
    /// number for any key or word it renames or removes; new keys can arrive within a number, so
    /// everything not read here is ignored. <b>Never throws:</b> a document that cannot be read is an
    /// answer, a sentence saying why.
    /// </para>
    /// </summary>
    public sealed class RegisterAiDocument
    {
        /// <summary>The schema number this reader was written for.</summary>
        public const int Schema = 1;

        /// <summary>The tool's name every document carries.</summary>
        public const string ToolName = "registerai";

        public RegisterAiDocument(string? verb, int exitCode, string? error, IReadOnlyList<RegisterAiResult> results, string? version = null, bool carriesToolApproval = false)
        {
            Verb = verb;
            ExitCode = exitCode;
            Error = error;
            Results = results;
            Version = version;
            CarriesToolApproval = carriesToolApproval;
        }

        /// <summary>
        /// Whether an entry in it carries the member <see cref="RegisterAiOptions.ToolApprovalMember"/>, null
        /// included, which a RegisterAI that takes the options writes on every entry and 0.3.0 never does. It
        /// tells such a RegisterAI by what it writes, whatever its release is numbered.
        /// </summary>
        public bool CarriesToolApproval { get; }

        /// <summary>The version RegisterAI gives for itself, or null (<see cref="RegisterAiOptions.IsSupportedBy"/>).</summary>
        public string? Version { get; }

        /// <summary>The verb it answers: <c>status</c>, <c>register</c> or <c>unregister</c>.</summary>
        public string? Verb { get; }

        /// <summary>The exit code it states.</summary>
        public int ExitCode { get; }

        /// <summary>Why the whole run failed, or null.</summary>
        public string? Error { get; }

        /// <summary>One per client.</summary>
        public IReadOnlyList<RegisterAiResult> Results { get; }

        /// <summary>The result for one client, or null when the document carries none.</summary>
        public RegisterAiResult? For(string client)
        {
            foreach (RegisterAiResult result in Results)
            {
                if (string.Equals(result.Client, client, StringComparison.Ordinal))
                    return result;
            }

            return null;
        }

        /// <summary>Reads one run's output.</summary>
        /// <param name="run">The run.</param>
        /// <param name="document">The document, when there is one this build can read.</param>
        /// <param name="problem">Why there is not, as the end of the sentence "RegisterAI gave no answer: ...".</param>
        public static bool TryRead(RegisterAiRun run, out RegisterAiDocument? document, out string problem)
        {
            document = null;
            if (run == null)
            {
                problem = "there was no run";
                return false;
            }

            if (run.Failure != null)
            {
                problem = "it could not be started: " + run.Failure;
                return false;
            }

            if (run.TimedOut)
            {
                problem = "it did not answer in time, and was left to finish on its own";
                return false;
            }

            object? root;
            try
            {
                root = JsonTree.Parse(run.Output);
            }
            catch (FormatException ex)
            {
                problem = "it exited " + Describe(run.ExitCode) + " and printed no document OutlookAI could read (" + ex.Message + "): " + Clip(run);
                return false;
            }

            if (!(root is Dictionary<string, object?>) || JsonTree.Text(root, "tool") != ToolName)
            {
                problem = "it exited " + Describe(run.ExitCode) + " and printed something that is not a RegisterAI document: " + Clip(run);
                return false;
            }

            int? schema = JsonTree.Integer(root, "schema");
            if (schema != Schema)
            {
                problem = "it writes schema " + (schema.HasValue ? schema.Value.ToString(CultureInfo.InvariantCulture) : "<none>")
                    + ", and this OutlookAI reads schema " + Schema.ToString(CultureInfo.InvariantCulture);
                return false;
            }

            int? exitCode = JsonTree.Integer(root, "exitCode");
            if (!exitCode.HasValue)
            {
                problem = "its document states no exit code: " + Clip(run);
                return false;
            }

            if (exitCode.Value == 2)
            {
                problem = "it did not understand the command line OutlookAI gave it: " + (JsonTree.Text(root, "error") ?? "<no reason given>");
                return false;
            }

            var results = new List<RegisterAiResult>();
            bool approvalMember = false;
            foreach (object? item in JsonTree.Items(root, "results"))
            {
                if (item is Dictionary<string, object?> result)
                {
                    results.Add(ReadResult(item));
                    approvalMember = approvalMember || CarriesApproval(result) || CarriesApproval(JsonTree.Member(result, "before")) || CarriesApproval(JsonTree.Member(result, "after"));
                }
            }

            document = new RegisterAiDocument(JsonTree.Text(root, "verb"), exitCode.Value, JsonTree.Text(root, "error"), results, JsonTree.Text(root, "version"), approvalMember);
            problem = "";
            return true;
        }

        private static RegisterAiResult ReadResult(object? result)
        {
            // A status result carries the entry at its own level; a register or unregister result
            // carries it twice, before and after.
            object? was = JsonTree.Member(result, "before");
            object? now = JsonTree.Member(result, "after");
            RegisterAiEntry before = ReadEntry(was is Dictionary<string, object?> ? was : result);
            RegisterAiEntry after = now is Dictionary<string, object?> ? ReadEntry(now) : before;

            var advice = new List<RegisterAiAdvice>();
            foreach (object? item in JsonTree.Items(result, "advice"))
            {
                if (item is Dictionary<string, object?>)
                    advice.Add(new RegisterAiAdvice(JsonTree.Text(item, "code") ?? "", JsonTree.Text(item, "text") ?? "", JsonTree.Text(item, "command")));
            }

            return new RegisterAiResult(
                JsonTree.Text(result, "client") ?? "",
                JsonTree.Text(result, "clientPath"),
                JsonTree.Text(result, "config"),
                before,
                JsonTree.Text(result, "action"),
                after,
                JsonTree.Text(result, "said"),
                advice,
                JsonTree.Text(result, "manual"),
                JsonTree.Text(result, "error"));
        }

        private static bool CarriesApproval(object? entry)
        {
            return entry is Dictionary<string, object?> members && members.ContainsKey(RegisterAiOptions.ToolApprovalMember);
        }

        private static RegisterAiEntry ReadEntry(object? entry)
        {
            object? codex = JsonTree.Member(entry, "codex");
            RegisterAiCodexSettings? settings = codex is Dictionary<string, object?>
                ? new RegisterAiCodexSettings(JsonTree.Number(codex, "startupTimeout"), JsonTree.Number(codex, "toolTimeout"), JsonTree.Text(codex, "error"))
                : null;
            return new RegisterAiEntry(
                JsonTree.Text(entry, "state") ?? "unknown",
                JsonTree.Text(entry, "command"),
                JsonTree.Text(entry, "resolvesTo"),
                JsonTree.Text(entry, RegisterAiOptions.ToolApprovalMember),
                settings);
        }

        private static string Describe(int? exitCode)
        {
            return exitCode.HasValue ? exitCode.Value.ToString(CultureInfo.InvariantCulture) : "<none>";
        }

        /// <summary>What a run printed, both streams, cut to a length a sentence can carry.</summary>
        private static string Clip(RegisterAiRun run)
        {
            string output = run.Output.Trim();
            string error = run.Error.Trim();
            string said = output.Length > 0 && error.Length > 0 ? output + " | " + error : output + error;
            if (said.Length == 0)
                return "<nothing>";
            return said.Length <= 300 ? said : said.Substring(0, 300) + " (cut)";
        }
    }
}
