using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What kind of trouble left a request without an answer, for whoever may ask again.</summary>
    public enum ClaudeTrouble
    {
        /// <summary>None: it answered, or it was stopped.</summary>
        None,

        /// <summary>What it was given is more than Claude takes at once.</summary>
        TooMuch,

        /// <summary>Anthropic refused what it was given, for another reason than its size.</summary>
        Refused,

        /// <summary>It may lie in what the conversation holds, or Claude Code has gone: a new one that gets everything may do.</summary>
        Conversation,

        /// <summary>Anything a new conversation does not change: the sign-in, a limit, the service, a refusal, silence.</summary>
        Other,
    }

    /// <summary>What a pane request came to.</summary>
    public sealed class ClaudeRun
    {
        internal ClaudeRun(ClaudeAnswer answer, bool stopped, string? modelNotice, string error, ClaudeTrouble trouble, string? removedMedia)
        {
            Answer = answer;
            Stopped = stopped;
            ModelNotice = modelNotice;
            Error = error;
            Trouble = trouble;
            RemovedMedia = removedMedia;
        }

        internal static ClaudeRun Failed(string words, string error = "", ClaudeTrouble trouble = ClaudeTrouble.Other)
        {
            return new ClaudeRun(ClaudeAnswer.Failed(words), false, null, error, trouble, null);
        }

        internal static ClaudeRun StoppedByCaller(string error = "")
        {
            return new ClaudeRun(ClaudeAnswer.Failed(ClaudeProgressText.Stopped), true, null, error, ClaudeTrouble.None, null);
        }

        /// <summary>The text, or the words for the person.</summary>
        public ClaudeAnswer Answer { get; }

        /// <summary>Whether the caller stopped it.</summary>
        public bool Stopped { get; }

        /// <summary>What Claude Code said about using another model, or null.</summary>
        public string? ModelNotice { get; }

        /// <summary>What Claude Code wrote to stderr.</summary>
        public string Error { get; }

        /// <summary>What kind of trouble left it without an answer.</summary>
        public ClaudeTrouble Trouble { get; }

        /// <summary>
        /// "document" or "image" when Claude Code took a file out of the request because Anthropic refused it, and went on
        /// without; else null. It drops every other file of that message too from the next request on (measured on 2.1.358,
        /// 2026-12-28), so such a conversation has ended.
        /// </summary>
        public string? RemovedMedia { get; }

        /// <summary>What the person has to know about a file that Claude could not read, or null.</summary>
        public string? FileNotice { get; private set; }

        internal ClaudeRun WithFileNotice(string notice)
        {
            return new ClaudeRun(Answer, Stopped, ModelNotice, Error, Trouble, RemovedMedia) { FileNotice = notice };
        }
    }

    /// <summary>
    /// One request to the Claude Code CLI, in a process of its own (<see cref="ClaudeRunning"/>), with the prompt on stdin.
    /// <para>
    /// <b>There is no limit on how long a request may take, only on how long it may be silent.</b> A request without a sign
    /// of life for the limit, or one the caller stops, is ended with every process it started.
    /// </para>
    /// <para>
    /// <see cref="Ask"/> blocks its thread until the request is over, so the add-in never calls it on Outlook's own.
    /// </para>
    /// </summary>
    public sealed class ClaudeProcess
    {
        /// <summary>The only file name that is started.</summary>
        public const string FileName = "claude.exe";

        private readonly string _executable;
        private readonly string _workFolder;
        private readonly IDictionary<string, string>? _environment;

        /// <param name="executable">Claude Code's full path.</param>
        /// <param name="workFolder">The folder it runs in: <see cref="ClaudeWorkFolder.Prepare()"/>.</param>
        /// <param name="environment">Variables on top of this process's own; the product passes none.</param>
        public ClaudeProcess(string executable, string workFolder, IDictionary<string, string>? environment = null)
        {
            _executable = executable ?? "";
            _workFolder = workFolder ?? "";
            _environment = environment;
        }

        /// <summary>Whether <paramref name="path"/> is one that may be started: a full path to a file named claude.exe.</summary>
        public static bool MayStart(string path)
        {
            if (!RegisterAiTool.IsFullPath(path))
                return false;
            try
            {
                return string.Equals(Path.GetFileName(path), FileName, StringComparison.OrdinalIgnoreCase);
            }
            catch (ArgumentException)
            {
                return false;
            }
        }

        /// <summary>
        /// Sends <paramref name="prompt"/> and waits for the answer. A Claude Code that does not know an option the
        /// request can do without is asked again without it; any other is too old to be asked safely.
        /// </summary>
        /// <param name="model">The model, or null to let Claude Code decide.</param>
        /// <param name="prompt">The whole prompt.</param>
        /// <param name="silence">How long without a sign of life is too long.</param>
        /// <param name="stop">Ends the request.</param>
        /// <param name="progress">Told what Claude Code is doing, on a background thread; may be null.</param>
        public ClaudeRun Ask(string? model, string prompt, TimeSpan silence, CancellationToken stop, Action<string?>? progress)
        {
            return WithOptionsItKnows((List<string> without, out string? unknown) =>
                RunOnce(ClaudeCommand.Arguments(model, without), prompt, silence, stop, progress, out unknown));
        }

        /// <summary>One request, without the options in <paramref name="without"/>; says which one Claude Code did not know.</summary>
        internal delegate ClaudeRun Attempt(List<string> without, out string? unknownOption);

        /// <summary>
        /// Asks, and asks again without an option this Claude Code does not know when the request can do without it.
        /// </summary>
        internal static ClaudeRun WithOptionsItKnows(Attempt ask)
        {
            var without = new List<string>();
            while (true)
            {
                ClaudeRun run = ask(without, out string? unknown);
                if (unknown == null)
                    return run;
                if (!ClaudeCommand.MayRunWithout(unknown) || without.Contains(unknown))
                    return ClaudeRun.Failed(ClaudeFailure.TooOld(unknown), run.Error);
                without.Add(unknown);
            }
        }

        private ClaudeRun RunOnce(
            IReadOnlyList<string> arguments, string prompt, TimeSpan silence, CancellationToken stop, Action<string?>? progress, out string? unknownOption)
        {
            unknownOption = null;
            var turn = new ClaudeTurn(progress);
            Func<bool> stopped = () => stop.IsCancellationRequested;
            using (ClaudeRunning? running = ClaudeRunning.Start(_executable, _workFolder, _environment, arguments, turn, out string? notStarted))
            {
                if (running == null)
                    return ClaudeRun.Failed(notStarted!);

                running.Send(input => WritePrompt(input, prompt), last: true);
                TurnEnd end = running.Await(turn, silence, stopped);
                int? exitCode = null;
                if (end == TurnEnd.Stopped || end == TurnEnd.Silent)
                    running.End();
                else
                {
                    // The code of one that lingers after its answer says nothing about the answer.
                    if (end == TurnEnd.Exited || running.ExitsWithin(ClaudeRunning.PollMs))
                        exitCode = running.ExitCode;
                    if (!running.Leave(stopped) || stopped())
                        end = TurnEnd.Stopped;
                }

                string said = running.Error;
                if (end == TurnEnd.Stopped)
                    return ClaudeRun.StoppedByCaller(said);
                if (end == TurnEnd.Silent)
                    return ClaudeRun.Failed(ClaudeProgressText.NoSignOfLife(silence), said);

                if (!turn.HasResult)
                    unknownOption = ClaudeCommand.UnknownOption(said);
                return turn.Run(said, exitCode);
            }
        }

        private static void WritePrompt(Stream input, string prompt)
        {
            // Not disposed: stdin is closed by the one that opened it.
            var writer = new StreamWriter(input, new UTF8Encoding(false));
            writer.Write(prompt);
            writer.Flush();
        }
    }
}
