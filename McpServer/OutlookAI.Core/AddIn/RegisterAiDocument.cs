using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One entry as RegisterAI reports it.</summary>
    public sealed class RegisterAiEntry
    {
        public RegisterAiEntry(string state, string? command, string? resolvesTo, string? toolApproval = null, RegisterAiLimits? settings = null)
        {
            State = state;
            Command = command;
            ResolvesTo = resolvesTo;
            ToolApproval = toolApproval;
            Settings = settings;
        }

        /// <summary><c>absent</c>, <c>ours</c>, <c>ours-stale</c>, <c>foreign</c>, <c>unreadable</c> or <c>unknown</c>, or a word a later RegisterAI adds.</summary>
        public string State { get; }

        /// <summary>The command the entry names, or null.</summary>
        public string? Command { get; }

        /// <summary>The file that command resolves to, or null.</summary>
        public string? ResolvesTo { get; }

        /// <summary>
        /// Whether the app runs the server's tools without asking, in RegisterAI's word: <c>approve</c> when it
        /// does, <c>none</c> when the entry says nothing, or the app's own word. Null where RegisterAI does not say.
        /// </summary>
        public string? ToolApproval { get; }

        /// <summary>The entry's time limits, or null for an app without them and for an entry that is not ours.</summary>
        public RegisterAiLimits? Settings { get; }

        /// <summary>Whether it is an entry of OutlookAI's, right or not.</summary>
        public bool IsOurs
        {
            get { return State == "ours" || State == "ours-stale"; }
        }
    }

    /// <summary>
    /// An entry's time limits in seconds, each null when it is not set. An app takes a fraction of a second too,
    /// so they are numbers and not whole ones: a hand-written 700.5 is not 700.
    /// </summary>
    public sealed class RegisterAiLimits
    {
        public RegisterAiLimits(double? startupTimeout, double? toolTimeout)
        {
            StartupTimeout = startupTimeout;
            ToolTimeout = toolTimeout;
        }

        public double? StartupTimeout { get; }

        public double? ToolTimeout { get; }
    }

    /// <summary>What a person still has to do or know, by RegisterAI's published code.</summary>
    public sealed class RegisterAiAdvice
    {
        public RegisterAiAdvice(string code, string text)
        {
            Code = code;
            Text = text;
        }

        public string Code { get; }

        public string Text { get; }
    }

    /// <summary>What RegisterAI found and did in one app.</summary>
    public sealed class RegisterAiResult
    {
        public RegisterAiResult(
            string harness,
            string name,
            string? path,
            string? config,
            RegisterAiEntry before,
            string? action,
            RegisterAiEntry after,
            string? said,
            IReadOnlyList<RegisterAiAdvice> advice,
            string? manual,
            string? error)
        {
            Harness = harness;
            Name = name;
            Path = path;
            Config = config;
            Before = before;
            Action = action;
            After = after;
            Said = said;
            Advice = advice;
            Manual = manual;
            Error = error;
        }

        /// <summary>RegisterAI's id for the app, for a program.</summary>
        public string Harness { get; }

        /// <summary>The app's name, for a person: RegisterAI's <c>harnessName</c>.</summary>
        public string Name { get; }

        /// <summary>The app's program RegisterAI used, or null when it found none.</summary>
        public string? Path { get; }

        /// <summary>The file the entry lives in, or would.</summary>
        public string? Config { get; }

        /// <summary>The entry before anything ran; for <c>status</c>, the answer.</summary>
        public RegisterAiEntry Before { get; }

        /// <summary>What was done, in RegisterAI's word, or null for <c>status</c>.</summary>
        public string? Action { get; }

        /// <summary>The entry as it was read back; for <c>status</c>, the same as <see cref="Before"/>.</summary>
        public RegisterAiEntry After { get; }

        /// <summary>What the app printed while it wrote.</summary>
        public string? Said { get; }

        /// <summary>What a person still has to do or know.</summary>
        public IReadOnlyList<RegisterAiAdvice> Advice { get; }

        /// <summary>The PowerShell line that makes the same change by hand; null for an app that has no command for it.</summary>
        public string? Manual { get; }

        /// <summary>What went wrong in this app, or null.</summary>
        public string? Error { get; }
    }

    /// <summary>
    /// The document one run of RegisterAI wrote, as far as OutlookAI reads it, and the reader that
    /// refuses a document written to a schema this build was not written against - BrowserAI's
    /// <c>ToolDocuments</c>, on <see cref="JsonTree"/> so the add-in can read it on .NET Framework.
    /// <para>
    /// <b>Schema 1 is the contract.</b> RegisterAI publishes it with <c>describe</c> and promises a new
    /// number for any key or word it renames or removes after 1.0.0; new keys, words and apps can arrive
    /// within a number, so what is not known here is taken as it stands. <b>Never throws:</b> a document
    /// that cannot be read is an answer, a sentence saying why.
    /// </para>
    /// </summary>
    public sealed class RegisterAiDocument
    {
        /// <summary>The schema number this reader was written for.</summary>
        public const int Schema = 1;

        /// <summary>The tool's name every document carries.</summary>
        public const string ToolName = "registerai";

        private RegisterAiDocument(string text, string? version, int exitCode, IReadOnlyList<RegisterAiResult> results)
        {
            Text = text;
            Version = version;
            ExitCode = exitCode;
            Results = results;
        }

        /// <summary>The document as RegisterAI printed it, which <see cref="TryParse"/> reads again.</summary>
        public string Text { get; }

        /// <summary>The version RegisterAI gives for itself, or null.</summary>
        public string? Version { get; }

        /// <summary>The exit code it states.</summary>
        public int ExitCode { get; }

        /// <summary>One per app, in RegisterAI's order.</summary>
        public IReadOnlyList<RegisterAiResult> Results { get; }

        /// <summary>The result for one app, or null when the document carries none.</summary>
        public RegisterAiResult? For(string harness)
        {
            foreach (RegisterAiResult result in Results)
            {
                if (string.Equals(result.Harness, harness, StringComparison.Ordinal))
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

            if (TryParse(run.Output, out document, out problem))
                return true;

            problem = "it exited " + (run.ExitCode.HasValue ? run.ExitCode.Value.ToString(CultureInfo.InvariantCulture) : "<none>") + ", and " + problem;
            string error = run.Error.Trim();
            if (error.Length > 0)
                problem += " | " + Clip(error);
            return false;
        }

        /// <summary>Reads one document.</summary>
        public static bool TryParse(string text, out RegisterAiDocument? document, out string problem)
        {
            document = null;
            object? root;
            try
            {
                root = JsonTree.Parse(text);
            }
            catch (FormatException ex)
            {
                problem = "it printed no document OutlookAI could read (" + ex.Message + "): " + Clip(text);
                return false;
            }

            if (!(root is Dictionary<string, object?>) || JsonTree.Text(root, "tool") != ToolName)
            {
                problem = "it printed something that is not a RegisterAI document: " + Clip(text);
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
                problem = "its document states no exit code: " + Clip(text);
                return false;
            }

            string? error = JsonTree.Text(root, "error");
            if (exitCode.Value == 2)
            {
                problem = "it did not understand the command line OutlookAI gave it: " + (error ?? "<no reason given>");
                return false;
            }

            string? version = JsonTree.Text(root, "version");
            var results = new List<RegisterAiResult>();
            foreach (object? item in JsonTree.Items(root, "results"))
            {
                string? harness = JsonTree.Text(item, "harness");
                if (string.IsNullOrEmpty(harness))
                {
                    // RegisterAI before 1.0.0 calls the key "client". Its answer read half would say nothing is registered.
                    problem = "its answer does not say which app it is about; it is version " + (version ?? "<none>") + ", and this OutlookAI needs 1.0.0 or later";
                    return false;
                }

                results.Add(ReadResult(harness!, item));
            }

            if (error != null || results.Count == 0)
            {
                problem = "it stopped: " + (error ?? "its answer is about no app at all");
                return false;
            }

            document = new RegisterAiDocument(text, version, exitCode.Value, results);
            problem = "";
            return true;
        }

        private static RegisterAiResult ReadResult(string harness, object? result)
        {
            // A status result carries the entry at its own level; a register or unregister result
            // carries it twice, before and after.
            object? was = JsonTree.Member(result, "before");
            object? now = JsonTree.Member(result, "after");
            RegisterAiEntry before = ReadEntry(was is Dictionary<string, object?> ? was : result);
            RegisterAiEntry after = now is Dictionary<string, object?> ? ReadEntry(now) : before;

            var advice = new List<RegisterAiAdvice>();
            foreach (object? item in JsonTree.Items(result, "advice"))
                advice.Add(new RegisterAiAdvice(JsonTree.Text(item, "code") ?? "", JsonTree.Text(item, "text") ?? ""));

            string? name = JsonTree.Text(result, "harnessName");
            return new RegisterAiResult(
                harness,
                string.IsNullOrEmpty(name) ? harness : name!,
                JsonTree.Text(result, "harnessPath"),
                JsonTree.Text(result, "config"),
                before,
                JsonTree.Text(result, "action"),
                after,
                JsonTree.Text(result, "said"),
                advice,
                JsonTree.Text(result, "manual"),
                JsonTree.Text(result, "error"));
        }

        private static RegisterAiEntry ReadEntry(object? entry)
        {
            object? limits = JsonTree.Member(entry, "settings");
            return new RegisterAiEntry(
                JsonTree.Text(entry, "state") ?? "unknown",
                JsonTree.Text(entry, "command"),
                JsonTree.Text(entry, "resolvesTo"),
                JsonTree.Text(entry, "toolApproval"),
                limits is Dictionary<string, object?>
                    ? new RegisterAiLimits(JsonTree.Number(limits, "startupTimeout"), JsonTree.Number(limits, "toolTimeout"))
                    : null);
        }

        /// <summary>What a run printed, cut to a length a sentence can carry.</summary>
        private static string Clip(string text)
        {
            string said = text.Trim();
            if (said.Length == 0)
                return "<nothing>";
            return said.Length <= 300 ? said : said.Substring(0, 300) + " (cut)";
        }
    }
}
