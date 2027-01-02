// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A conversation with Claude Code: one process that stays open and answers one message after another, so that what
    /// it was given once, files above all, need not be given or paid for again. Nothing of it is on disk.
    /// <para>
    /// <b>It ends</b> with <see cref="Dispose"/>, with Outlook (<see cref="ClaudeRunning"/>), an hour after its last
    /// answer (<see cref="KeptFor"/>), and with any message that brought no answer. That last one is a must: Claude
    /// Code goes on after a request that failed, but leaves the files of that message out of every later one without a
    /// word (seen with 2.1.358). A message the person stopped is no failure; its files stay.
    /// </para>
    /// <para>
    /// A conversation that has ended says so (<see cref="IsOpen"/>, <see cref="ClaudeTrouble.Conversation"/>), and the
    /// caller begins a new one with everything in it. One message at a time; <see cref="Dispose"/> and
    /// <see cref="End"/> may be called while one is answered, from any thread, and return at once.
    /// </para>
    /// <para>
    /// A single question is a conversation of one message (<see cref="AskOnce"/>). Each of these blocks its thread
    /// until the answer is there, so the add-in never calls one on Outlook's own.
    /// </para>
    /// </summary>
    public sealed class ClaudeConversation : IDisposable
    {
        /// <summary>
        /// How long it stays open after an answer. The next message after that begins a new one and sends everything again.
        /// </summary>
        public static readonly TimeSpan KeptFor = TimeSpan.FromHours(1);

        /// <summary>
        /// How long Claude Code gets to act on an interrupt before it is given another: one that comes before it has
        /// begun with the message is confirmed and does nothing (seen with 2.1.358).
        /// </summary>
        private const int InterruptEveryMs = 1000;

        private readonly string _executable;
        private readonly Func<string> _workFolder;
        private readonly TimeSpan _keptFor;
        private readonly bool _once;

        /// <summary>How long a stopped answer gets to end, before Claude Code is ended.</summary>
        private readonly TimeSpan _stopsWithin;
        private readonly object _gate = new object();
        private readonly Timer _timer;

        private ClaudeRunning? _open;
        private string? _model;

        /// <summary>Runs from the last answer. Not the time of day: that jumps when a PC sets its clock.</summary>
        private readonly Stopwatch _idle = new Stopwatch();
        private bool _busy;
        private bool _endAfterThis;
        private volatile bool _disposed;

        /// <param name="executable">The full path of claude.exe.</param>
        /// <param name="workFolder">Gives the empty folder it runs in, asked as it starts (<see cref="ClaudeWorkFolder"/>).</param>
        public ClaudeConversation(string executable, Func<string> workFolder)
            : this(executable, workFolder, KeptFor)
        {
        }

        internal ClaudeConversation(string executable, Func<string> workFolder, TimeSpan keptFor, bool once = false, TimeSpan? stopsWithin = null)
        {
            _executable = executable ?? "";
            _workFolder = workFolder ?? throw new ArgumentNullException(nameof(workFolder));
            _keptFor = keptFor;
            _once = once;
            _stopsWithin = stopsWithin ?? ClaudeRunning.Grace;
            _timer = new Timer(state => EndWhenOver(), null, Timeout.Infinite, Timeout.Infinite);
        }

        /// <summary>
        /// Asks one question in a Claude Code of its own, which is gone afterwards; one that is stopped is ended at once.
        /// </summary>
        /// <param name="executable">The full path of claude.exe.</param>
        /// <param name="workFolder">The empty folder it runs in (<see cref="ClaudeWorkFolder"/>).</param>
        /// <param name="model">The model, or null to let Claude Code decide.</param>
        /// <param name="words">The whole question.</param>
        /// <param name="silence">How long without a sign of life is too long.</param>
        /// <param name="stop">Ends it.</param>
        /// <param name="progress">Told what Claude Code is doing, on a background thread; may be null.</param>
        public static ClaudeRun AskOnce(
            string executable, string workFolder, string? model, string words, TimeSpan silence, CancellationToken stop, Action<string?>? progress)
        {
            using (var conversation = new ClaudeConversation(executable, () => workFolder, KeptFor, once: true))
                return conversation.Begin(model, new[] { ClaudeBlock.Text(words) }, silence, stop, progress);
        }

        /// <summary>Whether a message for <paramref name="model"/> can go on in the conversation there is.</summary>
        public bool IsOpen(string? model)
        {
            lock (_gate)
            {
                return !_disposed && _open != null && !_open.HasExited && _idle.Elapsed < _keptFor
                    && string.Equals(_model, model, StringComparison.Ordinal);
            }
        }

        /// <summary>Ends the conversation there is, begins a new one with <paramref name="message"/> and waits for the answer.</summary>
        /// <param name="model">The model, or null to let Claude Code decide.</param>
        /// <param name="message">The files, and last the words.</param>
        /// <param name="silence">How long without a sign of life is too long.</param>
        /// <param name="stop">Stops the answer.</param>
        /// <param name="progress">Told what Claude Code is doing, on a background thread; may be null.</param>
        public ClaudeRun Begin(string? model, IReadOnlyList<ClaudeBlock> message, TimeSpan silence, CancellationToken stop, Action<string?>? progress)
        {
            End();
            return OneAtATime(() =>
            {
                var without = new List<string>();
                while (true)
                {
                    if (IsStopped(stop))
                        return ClaudeRun.StoppedByCaller();
                    var turn = new ClaudeTurn(progress);
                    ClaudeRunning? running = ClaudeRunning.Start(
                        _executable, _workFolder(), ClaudeCommand.Arguments(model, without), turn, out string? notStarted);
                    if (running == null)
                        return ClaudeRun.Failed(notStarted!);

                    lock (_gate)
                    {
                        _model = model;
                    }

                    // A Claude Code that does not know an option is asked again without it when the request can do without;
                    // any other is too old to be asked safely.
                    ClaudeRun run = Say(running, turn, message, silence, stop);
                    string? unknown = turn.HasResult || run.Stopped ? null : ClaudeCommand.UnknownOption(run.Error);
                    if (unknown == null)
                        return run;
                    if (!ClaudeCommand.MayRunWithout(unknown) || without.Contains(unknown))
                        return ClaudeRun.Failed(ClaudeFailure.TooOld(unknown), run.Error);
                    without.Add(unknown);
                }
            });
        }

        /// <summary>
        /// Goes on in the conversation there is. One that is over comes back as <see cref="ClaudeTrouble.Conversation"/>.
        /// </summary>
        public ClaudeRun GoOn(IReadOnlyList<ClaudeBlock> message, TimeSpan silence, CancellationToken stop, Action<string?>? progress)
        {
            return OneAtATime(() =>
            {
                ClaudeRunning? running;
                lock (_gate)
                {
                    running = _open;
                    _open = null;
                }

                if (running == null)
                    return ClaudeRun.Failed("The conversation with Claude Code was over.", trouble: ClaudeTrouble.Conversation);

                var turn = new ClaudeTurn(progress);
                running.Begin(turn);
                return Say(running, turn, message, silence, stop);
            });
        }

        /// <summary>Ends the conversation; one that is answering ends after the answer.</summary>
        public void End()
        {
            ClaudeRunning? running;
            lock (_gate)
            {
                _endAfterThis = _busy;
                running = _open;
                _open = null;
            }

            if (running != null)
                Close(running);
        }

        /// <summary>Ends the conversation, and the answer it is at.</summary>
        public void Dispose()
        {
            _disposed = true;
            End();
            _timer.Dispose();
        }

        private ClaudeRun OneAtATime(Func<ClaudeRun> say)
        {
            lock (_gate)
            {
                if (_busy)
                    throw new InvalidOperationException("Claude Code is still at the message before this one.");
                _busy = true;
                _endAfterThis = false;
            }

            try
            {
                return say();
            }
            finally
            {
                lock (_gate)
                {
                    _busy = false;
                }
            }
        }

        private bool IsStopped(CancellationToken stop) => _disposed || stop.IsCancellationRequested;

        /// <summary>
        /// Sends a message, waits for what comes of it, and keeps the conversation when it can go on. A message that is stopped
        /// before it is sent is not sent, and the conversation ends: its caller counts on what the message would have brought.
        /// </summary>
        private ClaudeRun Say(ClaudeRunning running, ClaudeTurn turn, IReadOnlyList<ClaudeBlock> message, TimeSpan silence, CancellationToken stop)
        {
            if (IsStopped(stop))
            {
                EndNow(running);
                return ClaudeRun.StoppedByCaller();
            }

            running.Send(input => ClaudeBlock.WriteMessage(input, message), last: false);
            TurnEnd end = running.Await(turn, silence, () => IsStopped(stop));
            switch (end)
            {
                case TurnEnd.Stopped:
                    if (!_once && Interrupt(running, turn))
                        KeepOrClose(running);
                    else
                        EndNow(running);
                    return ClaudeRun.StoppedByCaller(running.Error);

                case TurnEnd.Silent:
                    EndNow(running);
                    return ClaudeRun.Failed(ClaudeProgressText.NoSignOfLife(silence), running.Error);

                default:
                    ClaudeRun run = turn.Run(running.Error, end == TurnEnd.Exited ? running.ExitCode : null).AskedOf(_model);
                    if (end == TurnEnd.Result && run.Trouble == ClaudeTrouble.None && run.RemovedMedia == null)
                        KeepOrClose(running);
                    else
                        Close(running);
                    return run;
            }
        }

        /// <summary>
        /// Stops the answer and leaves the conversation as it is. False when Claude Code did not within
        /// <see cref="_stopsWithin"/>, for instance because it does not read.
        /// </summary>
        private bool Interrupt(ClaudeRunning running, ClaudeTurn turn)
        {
            for (int waited = 0; waited < _stopsWithin.TotalMilliseconds; waited += InterruptEveryMs)
            {
                if (_disposed || running.HasExited)
                    return false;
                running.Send(WriteInterrupt, last: false);
                if (turn.WaitForResult(InterruptEveryMs))
                    return true;
            }

            return false;
        }

        private static void WriteInterrupt(Stream input)
        {
            string id = Guid.NewGuid().ToString("N", CultureInfo.InvariantCulture);
            byte[] line = Encoding.ASCII.GetBytes(
                "{\"type\":\"control_request\",\"request_id\":\"" + id + "\",\"request\":{\"subtype\":\"interrupt\"}}\n");
            input.Write(line, 0, line.Length);
        }

        private void KeepOrClose(ClaudeRunning running)
        {
            lock (_gate)
            {
                if (!_disposed && !_endAfterThis)
                {
                    _open = running;
                    _idle.Restart();
                    _timer.Change(_keptFor, Timeout.InfiniteTimeSpan);
                    return;
                }
            }

            Close(running);
        }

        private void EndWhenOver()
        {
            ClaudeRunning over;
            lock (_gate)
            {
                // It went on meanwhile, and the timer is set again.
                if (_open == null || _idle.Elapsed < _keptFor - TimeSpan.FromSeconds(1))
                    return;
                over = _open;
                _open = null;
            }

            // This one alone: a message that comes now has begun another.
            Close(over);
        }

        private static void EndNow(ClaudeRunning running)
        {
            running.End();
            running.Dispose();
        }

        /// <summary>Lets it leave by itself, on another thread: closing its stdin ends it within a second.</summary>
        private static void Close(ClaudeRunning running)
        {
            running.Send(null, last: true);
            Task.Run(() =>
            {
                running.Leave();
                running.Dispose();
            });
        }
    }
}
