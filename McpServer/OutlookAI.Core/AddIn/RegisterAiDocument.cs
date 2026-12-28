using System;
using System.Collections.Generic;
using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>One entry as RegisterAI reports it.</summary>
    public sealed class RegisterAiEntry
    {
        public RegisterAiEntry(string state, string? command, string? resolvesTo, string? toolApproval = null, RegisterAiLimits? settings = null, bool hasMore = false)
        {
            HasMore = hasMore;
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

        /// <summary>
        /// Whether it starts the command with arguments or variables. OutlookAI gives none, so on an entry of ours a
        /// person added them, and RegisterAI keeps them.
        /// </summary>
        public bool HasMore { get; }

        /// <summary>Whether it is an entry of OutlookAI's, right or not.</summary>
        public bool IsOurs
        {
            get { return State == "ours" || State == "ours-stale"; }
        }

        /// <summary>
        /// Whether it can be an entry of OutlookAI's: not where RegisterAI says there is none, that it is somebody
        /// else's, or that the app is not there. A word a later RegisterAI adds says none of that. An
        /// <c>unregister</c> takes out nothing but our own, so it can be asked of every such app.
        /// </summary>
        public bool MayBeOurs
        {
            get { return State != "absent" && State != "foreign" && State != "unknown"; }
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
    /// Why a run of RegisterAI gave no answer, as the end of the sentence "RegisterAI gave no answer: ...". A call
    /// RegisterAI did not understand is answered with its options, which say nothing to a person, so what the window
    /// shows and what setup's log and <c>outlook_health</c> have are two texts there. For every other cause they are one.
    /// </summary>
    public sealed class RegisterAiProblem
    {
        public RegisterAiProblem(string text, string? log = null)
        {
            Text = text;
            Log = log ?? text;
        }

        /// <summary>For a person.</summary>
        public string Text { get; }

        /// <summary>For setup's log and <c>outlook_health</c>.</summary>
        public string Log { get; }

        /// <summary>With RegisterAI's own words for it in the log alone.</summary>
        internal static RegisterAiProblem NotUnderstood(string? usage)
        {
            return NotOurs("it did not understand the command line OutlookAI gave it: " + (usage ?? "<no reason given>"));
        }

        /// <summary>A RegisterAI of another release than the one this OutlookAI came with, with what shows it in the log alone.</summary>
        internal static RegisterAiProblem NotOurs(string log)
        {
            return new RegisterAiProblem(
                "it did not understand what this OutlookAI asked, so the two do not belong together. Running the OutlookAI installer again puts the right RegisterAI there", log);
        }

        /// <summary>Put into a sentence, in both texts.</summary>
        internal RegisterAiProblem Said(string before, string after = "")
        {
            return new RegisterAiProblem(before + Text + after, before + Log + after);
        }

        /// <summary>With what a run printed around it: in the log always, for a person only where the two texts are one.</summary>
        internal RegisterAiProblem Logged(string before, string after)
        {
            return new RegisterAiProblem(Text == Log ? before + Text + after : Text, before + Log + after);
        }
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
        /// <param name="problem">Why there is not, or null.</param>
        public static bool TryRead(RegisterAiRun run, out RegisterAiDocument? document, out RegisterAiProblem? problem)
        {
            document = null;
            problem = NoOutput(run);
            if (problem != null)
                return false;
            if (TryParse(run.Output, out document, out problem))
                return true;
            problem = WithRun(run, problem!);
            return false;
        }

        /// <summary>
        /// Reads the output of <c>describe</c>, the contract RegisterAI prints for itself, for the one thing OutlookAI
        /// asks of it: the ids of the apps this RegisterAI knows.
        /// </summary>
        /// <param name="run">The run.</param>
        /// <param name="harnesses">The ids, in RegisterAI's order, when there are any.</param>
        /// <param name="problem">Why there are none, or null.</param>
        public static bool TryReadHarnesses(RegisterAiRun run, out IReadOnlyList<string>? harnesses, out RegisterAiProblem? problem)
        {
            harnesses = null;
            problem = NoOutput(run);
            if (problem != null)
                return false;

            object? root = ReadRoot(run.Output, out problem);
            if (root != null)
            {
                var ids = new List<string>();
                foreach (object? item in JsonTree.Items(root, "harnesses"))
                {
                    string? id = JsonTree.Text(item, "id");
                    if (!string.IsNullOrEmpty(id))
                        ids.Add(id!);
                }

                if (ids.Count > 0)
                {
                    harnesses = ids;
                    return true;
                }

                problem = JsonTree.Integer(root, "exitCode") == UsageError
                    ? RegisterAiProblem.NotUnderstood(JsonTree.Text(root, "error"))
                    : RegisterAiProblem.NotOurs("it does not say which apps it knows: " + Clip(run.Output));
            }

            problem = WithRun(run, problem!);
            return false;
        }

        /// <summary>Reads one document.</summary>
        public static bool TryParse(string text, out RegisterAiDocument? document, out RegisterAiProblem? problem)
        {
            document = null;
            object? root = ReadRoot(text, out problem);
            if (root == null)
                return false;

            int? exitCode = JsonTree.Integer(root, "exitCode");
            if (!exitCode.HasValue)
            {
                problem = new RegisterAiProblem("its document states no exit code: " + Clip(text));
                return false;
            }

            string? error = JsonTree.Text(root, "error");
            if (exitCode.Value == UsageError)
            {
                problem = RegisterAiProblem.NotUnderstood(error);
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
                    problem = new RegisterAiProblem("its answer does not say which app it is about; it is version " + (version ?? "<none>") + ", and this OutlookAI needs 1.0.0 or later");
                    return false;
                }

                results.Add(ReadResult(harness!, item));
            }

            if (error != null || results.Count == 0)
            {
                problem = new RegisterAiProblem("it stopped: " + (error ?? "its answer is about no app at all"));
                return false;
            }

            document = new RegisterAiDocument(text, version, exitCode.Value, results);
            return true;
        }

        /// <summary>RegisterAI's exit code for a call it did not understand. It changes nothing then.</summary>
        private const int UsageError = 2;

        /// <summary>Why a run has no output to read, or null when it has.</summary>
        private static RegisterAiProblem? NoOutput(RegisterAiRun run)
        {
            if (run == null)
                return new RegisterAiProblem("there was no run");
            if (run.Failure != null)
                return new RegisterAiProblem("it could not be started: " + run.Failure);
            return run.TimedOut ? new RegisterAiProblem("it did not answer in time, and was left to finish on its own") : null;
        }

        /// <summary>With the run's exit code and what it printed on standard error.</summary>
        private static RegisterAiProblem WithRun(RegisterAiRun run, RegisterAiProblem problem)
        {
            string error = run.Error.Trim();
            return problem.Logged("it exited " + (run.ExitCode.HasValue ? run.ExitCode.Value.ToString(CultureInfo.InvariantCulture) : "<none>") + ", and ",
                error.Length > 0 ? " | " + Clip(error) : "");
        }

        /// <summary>The document's root, where it is RegisterAI's and of the schema this build reads; else null, and why.</summary>
        private static object? ReadRoot(string text, out RegisterAiProblem? problem)
        {
            object? root;
            try
            {
                root = JsonTree.Parse(text);
            }
            catch (FormatException ex)
            {
                problem = new RegisterAiProblem("it printed no document OutlookAI could read (" + ex.Message + "): " + Clip(text));
                return null;
            }

            if (!(root is Dictionary<string, object?>) || JsonTree.Text(root, "tool") != ToolName)
            {
                problem = new RegisterAiProblem("it printed something that is not a RegisterAI document: " + Clip(text));
                return null;
            }

            int? schema = JsonTree.Integer(root, "schema");
            if (schema != Schema)
            {
                problem = new RegisterAiProblem("it writes schema " + (schema.HasValue ? schema.Value.ToString(CultureInfo.InvariantCulture) : "<none>")
                    + ", and this OutlookAI reads schema " + Schema.ToString(CultureInfo.InvariantCulture));
                return null;
            }

            problem = null;
            return root;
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
                    : null,
                JsonTree.Items(entry, "args").Count + JsonTree.Items(entry, "env").Count > 0);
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
