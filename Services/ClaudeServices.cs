// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Services
{
    public static class ClaudeService
    {
        /// <summary>
        /// The add-in's key under HKEY_CURRENT_USER. Its value <c>RequestTimeoutSeconds</c>, which no window sets, is how long a
        /// request may be silent, not how long it may take.
        /// </summary>
        private const string AppKeyPath = AddInServerContract.AppKeyPath;
        private const string ModelValueName = "Model";
        private const string RequestTimeoutValueName = "RequestTimeoutSeconds";

        /// <summary>
        /// How long Claude Code may give no sign of life. A healthy request stays well under it: Claude Code itself gives up on a
        /// silent API after about five minutes and says so in an event.
        /// </summary>
        private const int DefaultSilenceSeconds = 15 * 60;

        /// <summary>Bounds on the override, so a typo cannot end every request or leave a dead one for good.</summary>
        private const int MinSilenceSeconds = 10;
        private const int MaxSilenceSeconds = 3600;

        /// <summary>Where Claude Code's own installer puts it.</summary>
        private static readonly string ClaudePath = System.IO.Path.Combine(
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
        /// Stores the chosen model, or clears it when <paramref name="model"/> is null or blank, which means the newest Opus. False
        /// when it was not stored, also because it cannot be a model id. The next request runs on it, in a new conversation
        /// (<see cref="DraftConversation"/>).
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

            // What Claude Code says about another model is new, also when it reads the same.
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

        /// <summary>Whether the AI may choose a draft's signature by itself: on unless the person unticked it.</summary>
        internal static bool AutoChooseSignature
        {
            get { return SignatureAutoChoice.IsOn(ReadAppDword(SignatureAutoChoice.SettingValueName)); }
        }

        /// <summary>Stores the tick box; false when the value could not be written.</summary>
        internal static bool SetAutoChooseSignature(bool on)
        {
            return WriteSwitch(SignatureAutoChoice.SettingValueName, on);
        }

        /// <summary>Whether Claude gets the pictures and attachments of a draft it is asked to change: on unless the person unticked it.</summary>
        internal static bool GiveDraftFiles
        {
            get { return DraftSession.GivesFiles(ReadAppDword(DraftSession.FilesSettingValueName)); }
        }

        /// <summary>Stores the tick box; false when the value could not be written.</summary>
        internal static bool SetGiveDraftFiles(bool on)
        {
            return WriteSwitch(DraftSession.FilesSettingValueName, on);
        }

        private static bool WriteSwitch(string valueName, bool on)
        {
            try
            {
                using (var key = Microsoft.Win32.Registry.CurrentUser.CreateSubKey(AppKeyPath))
                {
                    if (key == null)
                        return false;
                    key.SetValue(valueName, on ? 1 : 0, Microsoft.Win32.RegistryValueKind.DWord);
                }
                return true;
            }
            catch (Exception ex)
            {
                Debug.WriteLine(valueName + ": " + ex.Message);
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

        // ===== A model Claude Code could not use =====
        //
        // Claude Code does not fail on a model it cannot serve. It prints a warning on stderr, answers with its own default and exits
        // 0, so the person would never learn that the reply came from another model than the one they chose. The pane shows the
        // warning. The request worked, so it is no error.

        private static readonly object _noticeLock = new object();

        /// <summary>Waiting to be shown once, by whoever asks next.</summary>
        private static string _pendingModelNotice;

        /// <summary>The raw warning already surfaced this session, so it is not repeated.</summary>
        private static string _shownModelWarning;

        /// <summary>
        /// Keeps the model warning of a run that succeeded, each warning once per session: a model that cannot be used gives the same
        /// one at every request.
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

        /// <summary>The warning to show, or null. Taking it clears it, so that it is shown once.</summary>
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
        /// The first line of stderr with the word "model". Claude Code's wording is not documented, so a closer pattern could stop
        /// matching without a sign. A run that succeeds prints nothing on stderr as a rule.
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

        /// <summary>The warning for the person. "May have", because which model answered is not known here.</summary>
        private static string DescribeModelWarning(string warning)
        {
            string chosen = ModelToSend;
            string opening = chosen == null
                ? "Claude Code reported a problem with the model it was set to use"
                : "Claude Code reported a problem with the model OutlookAI asked for (" + chosen + ")";
            return opening + ", so this reply may have come from a different one. It said: " + warning;
        }

        /// <summary>The requests about one open draft, which it goes on with in one conversation until the draft goes.</summary>
        internal static DraftSession NewSession()
        {
            return new DraftSession(ClaudePath, ClaudeWorkFolder.Prepare, PictureDrawing.Draw);
        }

        /// <summary>
        /// One call of an edit (<see cref="DraftRound"/>). <paramref name="label"/> is the whole instruction and not the name
        /// of a button, because the caller records the same string as what was asked. A blank one is refused: Claude would do
        /// something arbitrary to a real draft.
        /// </summary>
        internal static Task<ClaudeRun> EditAsync(
            DraftSession session, string label, DraftRound round, CancellationToken stop, Action<string> progress, Action<string> goesAlong)
        {
            if (string.IsNullOrWhiteSpace(label))
                throw new Exception("This action has no instruction text, so there is nothing to ask for. Check the button's prompt in OutlookAI Settings.");
            return AskAsync(() => session.Ask(ModelToSend, label, round, SilenceLimit, stop, progress, goesAlong), stop);
        }

        /// <summary>
        /// Picks the best of <paramref name="signatures"/> for the draft: a question of its own, without files. The answer is
        /// a name, which the caller looks for among the installed ones.
        /// </summary>
        internal static async Task<string> SelectSignatureAsync(
            IReadOnlyList<SignatureInfo> signatures,
            string draftText, string threadText, string recipientsText, CancellationToken stop, Action<string> progress)
        {
            string question = DraftPrompt.ChooseSignature(signatures, draftText, threadText, recipientsText);
            ClaudeRun run = await AskAsync(
                () => ClaudeConversation.AskOnce(ClaudePath, ClaudeWorkFolder.Prepare(), ModelToSend, question, SilenceLimit, stop, progress), stop);
            return run.Answer.Text;
        }

        /// <summary>
        /// Asks on a pool thread. Throws the words for the person when there is no answer, and
        /// <see cref="OperationCanceledException"/> when it was stopped.
        /// </summary>
        private static async Task<ClaudeRun> AskAsync(Func<ClaudeRun> ask, CancellationToken stop)
        {
            ClaudeRun run = await Task.Run(ask);
            // Also when it was stopped as the answer came: the person said no.
            if (run.Stopped || stop.IsCancellationRequested)
                throw new OperationCanceledException(ClaudeProgressText.Stopped);
            if (run.Answer.Text == null)
                throw new Exception(run.Answer.Error);

            NoteModelWarning(run);
            return run;
        }
    }
}
