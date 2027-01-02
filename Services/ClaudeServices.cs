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

            if (!(clearing ? WindowsRegistry.Live.TryDelete(AppKeyPath, ModelValueName) : WindowsRegistry.Live.TryWrite(AppKeyPath, ModelValueName, trimmed)))
                return false;

            // What Claude Code says about another model is new, also when it reads the same.
            _shownModelWarning = null;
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
        /// Whether the AI may choose a draft's signature by itself: on unless the person unticked it, and off when Windows does not
        /// tell.
        /// </summary>
        internal static bool AutoChooseSignature
        {
            get { return WindowsRegistry.Live.TryReadSwitch(AppKeyPath, SignatureAutoChoice.SettingValueName) == true; }
        }

        /// <summary>Stores the tick box; false when the value could not be written.</summary>
        internal static bool SetAutoChooseSignature(bool on)
        {
            return WriteSwitch(SignatureAutoChoice.SettingValueName, on);
        }

        /// <summary>
        /// Whether Claude gets the pictures and attachments of a draft it is asked to change: on unless the person unticked it. Null
        /// when Windows does not tell: then it gets none, and the person is told (<see cref="DraftSession.FilesSettingNotRead"/>).
        /// </summary>
        internal static bool? GiveDraftFiles
        {
            get { return WindowsRegistry.Live.TryReadSwitch(AppKeyPath, DraftSession.FilesSettingValueName); }
        }

        /// <summary>Stores the tick box; false when the value could not be written.</summary>
        internal static bool SetGiveDraftFiles(bool on)
        {
            return WriteSwitch(DraftSession.FilesSettingValueName, on);
        }

        private static bool WriteSwitch(string valueName, bool on)
        {
            return WindowsRegistry.Live.TryWrite(AppKeyPath, valueName, on ? 1 : 0);
        }

        private static string ReadAppString(string valueName)
        {
            return WindowsRegistry.Live.TryReadText(AppKeyPath, valueName);
        }

        private static int? ReadAppDword(string valueName)
        {
            return WindowsRegistry.Live.TryReadNumber(AppKeyPath, valueName);
        }

        /// <summary>The warning about a model that was shown last. Only Outlook's own thread uses it.</summary>
        private static string _shownModelWarning;

        /// <summary>
        /// What the person has to know of the model that answered (<see cref="ClaudeRun.ModelWarning"/>), for the answer that is
        /// being shown, or null. Each warning once per session: a model that cannot be used gives the same one at every request.
        /// </summary>
        internal static string ModelWarningToShow(ClaudeRun run)
        {
            string warning = run?.ModelWarning;
            if (warning == null || warning == _shownModelWarning)
                return null;
            _shownModelWarning = warning;
            return warning;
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
            DraftSession session, string label, DraftRound round, Func<bool> mayHaveFiles, CancellationToken stop, Action<string> progress,
            Action<string> goesAlong)
        {
            if (string.IsNullOrWhiteSpace(label))
                throw new Exception("This action has no instruction text, so there is nothing to ask for. Check the button's prompt in OutlookAI Settings.");
            return AskAsync(() => session.Ask(ModelToSend, label, round, mayHaveFiles, SilenceLimit, stop, progress, goesAlong), stop);
        }

        /// <summary>
        /// Picks the best of <paramref name="signatures"/> for the draft: a question of its own, without files. The answer is
        /// a name, which the caller looks for among the installed ones.
        /// </summary>
        internal static Task<ClaudeRun> SelectSignatureAsync(
            IReadOnlyList<SignatureInfo> signatures,
            string draftText, string threadText, string recipientsText, CancellationToken stop, Action<string> progress)
        {
            string question = DraftPrompt.ChooseSignature(signatures, draftText, threadText, recipientsText);
            return AskAsync(
                () => ClaudeConversation.AskOnce(ClaudePath, ClaudeWorkFolder.Prepare(), ModelToSend, question, SilenceLimit, stop, progress), stop);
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
            return run;
        }
    }
}
