using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    /// <summary>
    /// One completed edit in this compose session: what was asked for, and what came back.
    ///
    /// <see cref="Label"/> is the RENDERED instruction text as it stood when the turn ran, not an
    /// identity a label is derived from later. That is the point of it. Prompts are editable now,
    /// so re-deriving a label at send time would let one edit in settings retroactively rewrite
    /// what every past turn claims to have asked for - and the model is told this history is what
    /// actually happened.
    /// </summary>
    public class EditTurn
    {
        /// <summary>Instruction text this turn ran with, verbatim, exactly as rendered then.</summary>
        public string Label { get; set; }

        /// <summary>The selection it was applied to, or null when it applied to the whole draft.</summary>
        public string SelectedText { get; set; }

        /// <summary>What the model returned, which is what the draft was set to.</summary>
        public string Result { get; set; }
    }

    public static class ClaudeService
    {
        /// <summary>
        /// Where the machine's settings live: HKCU\Software\OutlookAI, values <c>Model</c> (string; what it means is
        /// <see cref="ClaudeCommand.ModelToSend"/>) and <c>RequestTimeoutSeconds</c> (DWORD, registry only). Since
        /// 2026-12-26 the second is how long a request may be SILENT, not how long it may take: the maintainer's
        /// "just let claude code run for however long it needs".
        /// </summary>
        private const string AppKeyPath = AddInServerContract.AppKeyPath;
        private const string ModelValueName = "Model";
        private const string RequestTimeoutValueName = "RequestTimeoutSeconds";

        /// <summary>
        /// How long Claude Code may give no sign of life: 15 minutes, the maintainer's number. A healthy request stays
        /// well under it - Claude Code itself gives up on a silent API after about five minutes and says so in an event.
        /// </summary>
        private const int DefaultSilenceSeconds = 15 * 60;

        /// <summary>Bounds on the override, so a typo cannot end every request or leave a dead one for good.</summary>
        private const int MinSilenceSeconds = 10;
        private const int MaxSilenceSeconds = 3600;

        /// <summary>
        /// Head of the label for the three free-text buttons. Not a section: it is the one word
        /// that says which of the two shapes the request has (a bare "Draft", or a quoted
        /// instruction), and it names nothing a user would want to rewrite.
        /// </summary>
        private const string DraftLabel = "Draft";

        /// <summary>
        /// Where the Claude Code CLI is expected. Public within the assembly because
        /// <see cref="McpRegistrationService"/> asks the same question ("is Claude Code
        /// installed?") and used to spell the same path a second way - so a move would fix the
        /// executing path, which fails loudly, and leave the detecting one quietly wrong.
        /// </summary>
        internal static readonly string ClaudePath = System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.UserProfile),
            ".local", "bin", "claude.exe");

        /// <summary>
        /// What is stored as the model, or null when nothing usable is: a model id, or
        /// <see cref="ClaudeCommand.ClaudeCodeDecides"/>. What a request then asks for is <see cref="ModelToSend"/>.
        /// </summary>
        internal static string ConfiguredModel
        {
            get
            {
                string stored = ReadAppString(ModelValueName);
                if (stored == null)
                    return null;
                stored = stored.Trim();
                return stored == ClaudeCommand.ClaudeCodeDecides || ModelCatalog.IsWellFormedModelId(stored) ? stored : null;
            }
        }

        /// <summary>The model the next request asks for, or null when Claude Code decides.</summary>
        internal static string ModelToSend
        {
            get { return ClaudeCommand.ModelToSend(ConfiguredModel); }
        }

        /// <summary>
        /// Stores the chosen model, or clears it when <paramref name="model"/> is null or blank -
        /// absent means the default, the newest Opus. Returns whether the choice landed; a value that
        /// could not be a model id is refused rather than written. The next request runs on it:
        /// every request starts its own Claude Code process, with the arguments of that moment.
        /// </summary>
        internal static bool SetConfiguredModel(string model)
        {
            string trimmed = model == null ? string.Empty : model.Trim();
            bool clearing = trimmed.Length == 0;
            if (!clearing && trimmed != ClaudeCommand.ClaudeCodeDecides && !ModelCatalog.IsWellFormedModelId(trimmed))
                return false;

            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(AppKeyPath))
                {
                    if (key == null)
                        return false;
                    if (clearing)
                        key.DeleteValue(ModelValueName, false);
                    else
                        key.SetValue(ModelValueName, trimmed, Microsoft.Win32.RegistryValueKind.String);
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Model preference: " + ex.Message);
                return false;
            }

            // A different model is a different situation: its warning is owed again.
            lock (_noticeLock)
            {
                _shownModelWarning = null;
                _pendingModelNotice = null;
            }
            return true;
        }

        /// <summary>How long a request may be silent: the machine's override, clamped, or the default.</summary>
        internal static TimeSpan SilenceLimit
        {
            get
            {
                int seconds = ReadAppDword(RequestTimeoutValueName) ?? DefaultSilenceSeconds;
                return TimeSpan.FromSeconds(Math.Max(MinSilenceSeconds, Math.Min(MaxSilenceSeconds, seconds)));
            }
        }

        /// <summary>
        /// Whether the AI may choose a draft's signature by itself (Q158, Q162 (b)): the tick box
        /// "Allow the AI to automatically choose the correct signature", on unless it was unticked.
        /// </summary>
        internal static bool AutoChooseSignature
        {
            get { return SignatureAutoChoice.IsOn(ReadAppDword(SignatureAutoChoice.SettingValueName)); }
        }

        /// <summary>Stores the tick box; false when the value could not be written.</summary>
        internal static bool SetAutoChooseSignature(bool on)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(AppKeyPath))
                {
                    if (key == null)
                        return false;
                    key.SetValue(SignatureAutoChoice.SettingValueName, on ? 1 : 0, Microsoft.Win32.RegistryValueKind.DWord);
                }
                return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine("Signature choice preference: " + ex.Message);
                return false;
            }
        }

        private static string ReadAppString(string valueName)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(AppKeyPath))
                    return key?.GetValue(valueName) as string;
            }
            catch { return null; }
        }

        private static int? ReadAppDword(string valueName)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.OpenSubKey(AppKeyPath))
                    return key?.GetValue(valueName) as int?;
            }
            catch { return null; }
        }

        // ===== The silent fallback =====
        //
        // A model the CLI cannot serve does not fail. It prints a warning on stderr, runs the
        // request on its own default instead, and exits 0 - so the user gets a perfectly good
        // reply and never learns it came from a different model than the one they picked. That
        // is the one failure this feature can produce that looks exactly like success, so the
        // warning is kept and shown rather than discarded with the rest of a successful run's
        // stderr. It is NOT an error: the request worked, and the pane says so.

        private static readonly object _noticeLock = new object();

        /// <summary>Waiting to be shown once, by whoever asks next.</summary>
        private static string _pendingModelNotice;

        /// <summary>The raw warning already surfaced this session, so it is not repeated.</summary>
        private static string _shownModelWarning;

        /// <summary>
        /// Records a model warning printed by a run that SUCCEEDED. Shown once per distinct
        /// warning per session: a bad pin produces the identical warning on every single
        /// request, and a status line that says the same thing forever is one the user stops
        /// reading. A DIFFERENT warning is a new thing to say and is shown.
        /// </summary>
        private static void NoteModelWarning(ClaudeRun run)
        {
            string warning = run.ModelNotice ?? FindModelWarning(run.Error);
            if (warning == null)
                return;
            lock (_noticeLock)
            {
                if (string.Equals(warning, _shownModelWarning, StringComparison.Ordinal))
                    return;
                _shownModelWarning = warning;
                _pendingModelNotice = DescribeModelWarning(warning);
            }
        }

        /// <summary>
        /// The pending model notice, and clears it - so the pane shows it once rather than
        /// decorating every later reply with a warning about a request that already happened.
        /// Null when there is nothing to say, which is the normal case.
        /// </summary>
        internal static string TakeModelNotice()
        {
            lock (_noticeLock)
            {
                string notice = _pendingModelNotice;
                _pendingModelNotice = null;
                return notice;
            }
        }

        /// <summary>
        /// The first stderr line that mentions the model. Matching on that word alone is
        /// deliberate: the CLI's exact wording is not documented, and a precise pattern would
        /// silently stop matching the day it is reworded - which is the same silence this exists
        /// to break. A successful run normally prints nothing at all on stderr, so a false
        /// positive costs one status line, once.
        /// </summary>
        private static string FindModelWarning(string stderr)
        {
            if (string.IsNullOrWhiteSpace(stderr))
                return null;
            foreach (string line in stderr.Split('\n'))
            {
                string trimmed = line.Trim();
                if (trimmed.Length == 0)
                    continue;
                if (trimmed.IndexOf("model", StringComparison.OrdinalIgnoreCase) < 0)
                    continue;
                return ClaudeFailure.Cut(trimmed);
            }
            return null;
        }

        /// <summary>
        /// The warning in the user's terms. Careful about what it asserts: we know the CLI said
        /// something about the model and that the request nonetheless succeeded. We do not know
        /// which model actually answered, so it says "may have" rather than claiming a fallback
        /// we cannot see.
        /// </summary>
        private static string DescribeModelWarning(string warning)
        {
            string chosen = ModelToSend;
            string opening = chosen == null
                ? "Claude Code reported a problem with the model it was set to use"
                : "Claude Code reported a problem with the model OutlookAI asked for (" + chosen + ")";
            return opening + ", so this reply may have come from a different one. It said: " + warning;
        }

        /// <summary>
        /// Processes an email action using iterative editing with full conversation history.
        ///
        /// <paramref name="actionLabel"/> is the fully resolved instruction, not the name of an
        /// action: for a quick button it is that button's stored prompt, and for the three
        /// free-text buttons it is <see cref="BuildDraftLabel"/> over what the user typed. The
        /// caller resolves it because the caller is also what records it in the edit history, and
        /// the two have to be the same string for the history to stay honest.
        ///
        /// A blank label is refused rather than sent. It would produce a request naming no action
        /// at all, and the model would then do something arbitrary to a real draft.
        ///
        /// One call of the request (<see cref="DraftRound"/>): it is given the draft as that round has it, and
        /// after the first the answer before it and what the person changed since. Each is a run of its own -
        /// Claude Code keeps no conversation to go on in, because a request saves no transcript.
        /// </summary>
        public static async Task<string> ProcessEmailAsync(
            string actionLabel, List<EditTurn> editHistory,
            DraftRound round, CancellationToken stop, Action<string> progress)
        {
            if (string.IsNullOrWhiteSpace(actionLabel))
                throw new Exception("This action has no instruction text, so there is nothing to ask for. Check the button's prompt in OutlookAI Settings.");

            var prompt = BuildIterativePrompt(actionLabel, editHistory, round);

            return await AskAsync(prompt, stop, progress);
        }

        /// <summary>
        /// The instruction label for the three free-text buttons: a bare "Draft" when the box is
        /// empty, otherwise Draft: "what the user typed". The quotes are what keep a typed
        /// instruction visibly separate from the prompt text around it.
        ///
        /// Public because the pane needs the same string twice - once to send and once to record
        /// in the edit history - and both copies must be identical.
        /// </summary>
        public static string BuildDraftLabel(string instruction)
        {
            string typed = instruction == null ? string.Empty : instruction.Trim();
            return typed.Length == 0
                ? DraftLabel
                : DraftLabel + ": \"" + typed + "\"";
        }

        /// <summary>
        /// Picks the best installed signature for the current draft (D38 "Select the
        /// best signature" pane action). Same safety contract as the writing actions:
        /// draft, thread, recipients, and signature excerpts are fenced untrusted
        /// content; the model must answer with EXACTLY one signature name (plain text,
        /// nothing else). The caller matches the answer against the installed names.
        /// </summary>
        internal static async Task<string> SelectSignatureAsync(
            IReadOnlyList<SignatureInfo> signatures,
            string draftText, string threadText, string recipientsText, CancellationToken stop, Action<string> progress)
        {
            var prompt = BuildSignatureSelectionPrompt(signatures, draftText, threadText, recipientsText);

            return await AskAsync(prompt, stop, progress);
        }

        private static async Task<string> AskAsync(string prompt, CancellationToken stop, Action<string> progress)
        {
            string answer = await Task.Run(() => ExecutePrompt(prompt, stop, progress));
            // Stopped as the answer came: the person said no.
            if (stop.IsCancellationRequested)
                throw new OperationCanceledException(ClaudeProgressText.Stopped);
            return answer;
        }

        private static string BuildSignatureSelectionPrompt(
            IReadOnlyList<SignatureInfo> signatures,
            string draftText, string threadText, string recipientsText)
        {
            var sb = new StringBuilder();

            // The editable section holds the whole instruction half INCLUDING its closing line,
            // because that is what a user editing it reads as one prompt. In the assembled prompt
            // that line belongs after the data instead: it is the output contract, and last is
            // where a one-line contract survives a long signature list and a quoted thread. So the
            // trailing copy is stripped out of the section here and the shipped line is re-emitted
            // at the end - never both, or the model is told twice in two different places.
            string instructions = WithoutTrailingClosingLine(
                PromptStore.GetSection(PromptSection.SignatureSelection));
            if (instructions.Length > 0)
            {
                sb.AppendLine(instructions);
                sb.AppendLine();
            }

            sb.AppendLine("## Available Signatures (name + excerpt)");
            sb.AppendLine();
            var listing = new StringBuilder();
            foreach (var signature in signatures)
            {
                listing.AppendLine("Name: " + signature.Name);
                if (!string.IsNullOrWhiteSpace(signature.Excerpt))
                    listing.AppendLine("Excerpt: " + signature.Excerpt);
                listing.AppendLine();
            }
            Fence(sb, listing.ToString().TrimEnd());
            sb.AppendLine();

            if (!string.IsNullOrWhiteSpace(recipientsText))
            {
                sb.AppendLine("## Recipients");
                sb.AppendLine();
                Fence(sb, recipientsText);
                sb.AppendLine();
            }

            sb.AppendLine("## Current Draft");
            sb.AppendLine();
            if (string.IsNullOrWhiteSpace(draftText))
                sb.AppendLine("(empty - nothing typed yet)");
            else
                Fence(sb, draftText);
            sb.AppendLine();

            if (!string.IsNullOrWhiteSpace(threadText))
            {
                sb.AppendLine("## Quoted Thread");
                sb.AppendLine();
                Fence(sb, threadText);
                sb.AppendLine();
            }

            sb.AppendLine(PromptDefaults.SignatureSelectionClosingLine);

            return sb.ToString();
        }

        /// <summary>
        /// One editable section, trimmed and followed by a newline; reports whether anything was
        /// written. Two rules live here rather than at each call site:
        ///
        ///  - A section the user has cleared writes nothing at all, not a blank line. An empty
        ///    override means "drop this block", and a stray blank line in the middle of the rules
        ///    is the visible residue of a block that was supposed to be gone.
        ///  - The ends are trimmed, because a multiline text box hands back the trailing newline
        ///    the user never sees, and two of those in a row would separate blocks the assembled
        ///    prompt means to keep adjacent.
        /// </summary>
        private static bool AppendSection(StringBuilder sb, PromptSection section)
        {
            string text = PromptStore.GetSection(section);
            if (string.IsNullOrWhiteSpace(text))
                return false;
            sb.AppendLine(text.Trim());
            return true;
        }

        /// <summary>
        /// The signature-selection instructions with a trailing copy of the closing line removed,
        /// so re-emitting that line after the data cannot leave a duplicate stranded above it.
        /// Case-insensitive: a user who retypes the line may well shift its capitalisation, and a
        /// contradictory-looking duplicate costs more than a strip that was not needed.
        /// </summary>
        private static string WithoutTrailingClosingLine(string text)
        {
            string trimmed = text == null ? string.Empty : text.Trim();
            string closing = PromptDefaults.SignatureSelectionClosingLine;
            if (trimmed.EndsWith(closing, StringComparison.OrdinalIgnoreCase))
                trimmed = trimmed.Substring(0, trimmed.Length - closing.Length).TrimEnd();
            return trimmed;
        }

        private static void Fence(StringBuilder sb, string content)
        {
            PromptFence.Append(sb, content);
        }

        private static string BuildIterativePrompt(string actionLabel, List<EditTurn> editHistory, DraftRound round)
        {
            string draftText = round.Draft.Text;
            string signatureText = round.Draft.Signature;
            string threadText = round.Draft.Thread;
            string selectedText = round.Draft.Selected;
            var sb = new StringBuilder();

            // The rules, from the editable sections: the preamble always, then each conditional
            // block only when the thing it talks about is actually in this prompt. Order note:
            // the hard-coded version interleaved these lines - reply, then signature, then
            // thread-is-preserved - because they were three separate AppendLine calls with two
            // separate conditions. As editable blocks the two reply lines have to travel together,
            // so the signature line now follows both of them instead of sitting between them.
            // Same rules under the same conditions; only their order on the page moved.
            bool wroteRules = AppendSection(sb, PromptSection.Preamble);
            if (!string.IsNullOrWhiteSpace(threadText))
                wroteRules |= AppendSection(sb, PromptSection.ReplyRules);
            if (!string.IsNullOrWhiteSpace(signatureText))
                wroteRules |= AppendSection(sb, PromptSection.SignatureRule);
            if (wroteRules)
                sb.AppendLine();

            // Edit history from previous turns
            if (editHistory != null && editHistory.Count > 0)
            {
                sb.AppendLine("## Edit History");
                sb.AppendLine();
                for (int i = 0; i < editHistory.Count; i++)
                {
                    var turn = editHistory[i];
                    // Verbatim, never re-derived: the label is what this turn asked for at the
                    // time, and a prompt edited since then must not rewrite the past. Trimmed only
                    // at the ends, so padding a stored prompt happens to carry cannot run the
                    // heading onto a second line.
                    string label = turn.Label == null ? string.Empty : turn.Label.Trim();
                    if (!string.IsNullOrEmpty(turn.SelectedText))
                        label += " (only for the part of the draft that was selected then)";
                    sb.AppendLine($"### Turn {i + 1} - {label}");
                    sb.AppendLine("Result:");
                    Fence(sb, turn.Result);
                    sb.AppendLine();
                }
            }

            // Current draft
            sb.AppendLine("## Current Draft");
            sb.AppendLine();
            if (string.IsNullOrWhiteSpace(draftText))
            {
                sb.AppendLine("(empty - this is a new email, compose from scratch)");
            }
            else
            {
                if (round.StartsOver)
                    sb.AppendLine(DraftRound.TypedIntoANewEmail);
                Fence(sb, draftText);
            }

            // How its format is written, and what the markers in it stand for when it has any. Not one of the
            // editable sections: it is what the pane reads the answer by.
            sb.AppendLine();
            sb.AppendLine(DraftAnswer.Rules(draftText, selectedText));
            sb.AppendLine();

            // Signature context
            if (!string.IsNullOrWhiteSpace(signatureText))
            {
                sb.AppendLine("## Signature (for context - do NOT include in your response)");
                sb.AppendLine();
                Fence(sb, signatureText);
                sb.AppendLine();
            }

            // Thread context
            if (!string.IsNullOrWhiteSpace(threadText))
            {
                sb.AppendLine("## Quoted Thread (for context - do NOT include in your response)");
                sb.AppendLine();
                Fence(sb, threadText);
                sb.AppendLine();
            }

            // The answer before this one and what the person changed since, when they did (question 264).
            round.AppendWhatChanged(sb);

            // Current request
            sb.AppendLine("## Current Request");
            sb.AppendLine();
            sb.AppendLine($"Action: {actionLabel.Trim()}");
            sb.AppendLine();
            if (round.Request.Length > 0)
            {
                sb.AppendLine(round.Request);
                sb.AppendLine();
            }

            // Selection constraint
            if (!string.IsNullOrWhiteSpace(selectedText))
            {
                sb.AppendLine("The user selected this part of the draft. Your answer takes its place, and nothing else in the draft changes:");
                Fence(sb, selectedText);
                sb.AppendLine();
                sb.AppendLine("Write only the new text for that part. Do not repeat the text before or after it.");
                return sb.ToString();
            }

            sb.AppendLine("Write the updated draft text only.");

            return sb.ToString();
        }

        /// <summary>
        /// One request, on a pool thread: its own Claude Code process (224 (a)), started and ended by
        /// <see cref="ClaudeProcess"/>, in an empty folder of OutlookAI's own. Throws the words for the person when there
        /// is no answer, and <see cref="OperationCanceledException"/> when it was stopped.
        /// </summary>
        private static string ExecutePrompt(string userMessage, CancellationToken stop, Action<string> progress)
        {
            ClaudeRun run = new ClaudeProcess(ClaudePath, ClaudeWorkFolder.Prepare())
                .Ask(ModelToSend, userMessage, SilenceLimit, stop, progress);
            if (run.Stopped)
                throw new OperationCanceledException(run.Answer.Error);
            if (run.Answer.Text == null)
                throw new Exception(run.Answer.Error);

            // The run succeeded, so nothing here is an error - but it may have come from another model than asked for.
            NoteModelWarning(run);
            return run.Answer.Text;
        }
    }
}
