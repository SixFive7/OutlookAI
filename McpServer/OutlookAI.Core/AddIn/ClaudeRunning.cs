// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What a wait for an answer came to.</summary>
    internal enum TurnEnd
    {
        /// <summary>The result is in.</summary>
        Result,

        /// <summary>Claude Code has gone, with or without a result.</summary>
        Exited,

        /// <summary>The caller stopped it.</summary>
        Stopped,

        /// <summary>It gave no sign of life for the limit.</summary>
        Silent,

        /// <summary>A file could not be read while it was sent, so what Claude Code got is half a message.</summary>
        Unreadable,
    }

    /// <summary>
    /// One question to Claude Code and what it printed since. Fed by the thread that reads its output, asked by the one
    /// that waits.
    /// </summary>
    internal sealed class ClaudeTurn
    {
        private readonly object _gate = new object();
        private readonly ClaudeStream _stream = new ClaudeStream();
        private readonly ManualResetEventSlim _result = new ManualResetEventSlim();
        private readonly Action<string?>? _progress;

        internal ClaudeTurn(Action<string?>? progress)
        {
            _progress = progress;
        }

        internal bool HasResult
        {
            get { return _result.IsSet; }
        }

        internal bool WaitForResult(int milliseconds)
        {
            return _result.Wait(milliseconds);
        }

        internal void Read(string line)
        {
            string? detail;
            bool over;
            lock (_gate)
            {
                _stream.Read(line);
                detail = _stream.Detail;
                over = _stream.HasResult;
            }

            if (over)
                _result.Set();
            _progress?.Invoke(detail);
        }

        /// <summary>What it came to.</summary>
        internal ClaudeRun Run(string stderr, int? exitCode)
        {
            lock (_gate)
            {
                return new ClaudeRun(_stream.Answer(stderr, exitCode), false, _stream.ModelNotice, stderr, _stream.Trouble(exitCode), _stream.RemovedMedia);
            }
        }
    }

    /// <summary>
    /// A Claude Code that runs: started directly, never through a shell, with no window, in the folder it is given, its
    /// messages on stdin and its events on stdout. The one place that starts it, for <see cref="ClaudeConversation"/>.
    /// <para>
    /// It and all it starts are in a job (<see cref="ChildJobObject"/>) that Windows ends when this process does, so none
    /// outlives Outlook, also when Outlook crashes. One that left by itself lets go of the job instead: what a person's
    /// own hook left running is theirs.
    /// </para>
    /// </summary>
    internal sealed class ClaudeRunning : IDisposable
    {
        /// <summary>The only file name that is started.</summary>
        internal const string FileName = "claude.exe";

        internal const int PollMs = 250;

        /// <summary>How many characters of stderr are kept: its first words say what went wrong, and a flood must not fill Outlook's memory.</summary>
        internal const int ErrorKept = 64 * 1024;

        /// <summary>How long Claude Code gets to exit, or to stop an answer, and its pipes to close.</summary>
        internal static readonly TimeSpan Grace = TimeSpan.FromSeconds(10);

        private readonly object _gate = new object();
        private readonly Process _process;
        private readonly ChildJobObject _job;
        private readonly StringBuilder _error = new StringBuilder();
        private readonly ManualResetEventSlim _outputEnded = new ManualResetEventSlim();
        private bool _inJob;
        private Stream _input = Stream.Null;
        private Task _sending = Task.FromResult(true);
        private ClaudeTurn _turn;
        private bool _heard;
        private string? _unreadable;

        private ClaudeRunning(ProcessStartInfo start, ClaudeTurn turn)
        {
            _turn = turn;
            _process = new Process { StartInfo = start };
            _job = ChildJobObject.CreateOrInert();

            // Both run on a pool thread, where an exception that gets out ends Outlook. So none does: not over what a line
            // holds, not from the caller's progress, not over a line that comes when the request is over.
            _process.OutputDataReceived += (s, e) =>
            {
                try
                {
                    if (e.Data == null)
                    {
                        _outputEnded.Set();
                        return;
                    }

                    ClaudeTurn current;
                    lock (_gate)
                    {
                        _heard = true;
                        current = _turn;
                    }

                    current.Read(e.Data);
                }
                catch (Exception)
                {
                    // The answer does not depend on it: progress only shows what goes on.
                }
            };
            _process.ErrorDataReceived += (s, e) =>
            {
                try
                {
                    if (e.Data == null)
                        return;
                    lock (_gate)
                    {
                        _heard = true;
                        ClaudeStream.Keep(_error, e.Data, ErrorKept);
                    }
                }
                catch (Exception)
                {
                    // No memory for it.
                }
            };
        }

        /// <summary>
        /// Starts it, or says in <paramref name="error"/> why not. Only a file named claude.exe, by its full path, is ever
        /// started (<see cref="MayStart"/>).
        /// </summary>
        internal static ClaudeRunning? Start(
            string executable, string workFolder, IReadOnlyList<string> arguments, ClaudeTurn turn, out string? error)
        {
            if (!MayStart(executable) || !File.Exists(executable))
            {
                error = ClaudeFailure.NotInstalled(executable);
                return null;
            }

            var utf8 = new UTF8Encoding(false);
            var start = new ProcessStartInfo(executable)
            {
                Arguments = WindowsCommandLine.Join(arguments),
                WorkingDirectory = workFolder,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = utf8,
                StandardErrorEncoding = utf8,
            };
            var running = new ClaudeRunning(start, turn);
            try
            {
#if NETFRAMEWORK
                // Start opens the input as text in this encoding and at once writes that encoding's byte order mark, which
                // Claude Code would read in front of our first line. UTF-8 has one, and is the input encoding where Windows'
                // "Beta: Use Unicode UTF-8" is on. UTF-16 is the one encoding .NET only notes down, in this application domain
                // - the add-in's own - where every other would be set on the console. Nothing is written as text here.
                Console.InputEncoding = new UnicodeEncoding(bigEndian: false, byteOrderMark: false);
#endif
                running._process.Start();
            }
            catch (Win32Exception ex)
            {
                running.Dispose();
                error = "Claude Code could not be started: " + ex.Message;
                return null;
            }

            running._inJob = running._job.TryAssign(running._process);
            running._process.BeginOutputReadLine();
            running._process.BeginErrorReadLine();
            running._input = running._process.StandardInput.BaseStream;
            error = null;
            return running;
        }

        /// <summary>Whether <paramref name="path"/> is one that may be started: a full path to a file named claude.exe.</summary>
        internal static bool MayStart(string path)
        {
            return RegisterAiTool.IsProgram(path, FileName);
        }

        /// <summary>Whether it has gone.</summary>
        internal bool HasExited
        {
            get { return _process.HasExited; }
        }

        /// <summary>Its exit code, or null while it runs.</summary>
        internal int? ExitCode
        {
            get { return _process.HasExited ? _process.ExitCode : (int?)null; }
        }

        /// <summary>What it wrote to stderr since the last <see cref="Begin"/>, the first <see cref="ErrorKept"/> characters of it.</summary>
        internal string Error
        {
            get
            {
                lock (_gate)
                {
                    return _error.ToString();
                }
            }
        }

        /// <summary>What it prints from here on belongs to <paramref name="turn"/>.</summary>
        internal void Begin(ClaudeTurn turn)
        {
            lock (_gate)
            {
                _turn = turn;
                _error.Clear();
                _heard = false;
            }
        }

        /// <summary>
        /// Writes to its stdin on a thread of its own, after everything given to this method before: a Claude Code that does
        /// not read would hold a long message, and then neither Stop nor the silence limit would be reached.
        /// </summary>
        /// <param name="write">Writes the message; null to write nothing.</param>
        /// <param name="last">Whether stdin closes behind it.</param>
        internal void Send(Action<Stream>? write, bool last)
        {
            lock (_gate)
            {
                _sending = _sending.ContinueWith(before => Write(write, last), CancellationToken.None, TaskContinuationOptions.None, TaskScheduler.Default);
            }
        }

        private void Write(Action<Stream>? write, bool last)
        {
            try
            {
                if (write != null)
                {
                    write(_input);
                    _input.Flush();
                }

                if (last)
                    _input.Dispose();
            }
            catch (ContentUnreadableException ex)
            {
                lock (_gate)
                {
                    _unreadable = ex.Message;
                }
            }
            catch (Exception ex) when (ex is IOException || ex is ObjectDisposedException || ex is InvalidOperationException)
            {
                // It ended first; what it said is the answer.
            }
        }

        /// <summary>Why the message could not be sent whole, when <see cref="TurnEnd.Unreadable"/> says so.</summary>
        internal string Unreadable
        {
            get
            {
                lock (_gate)
                {
                    return _unreadable ?? "";
                }
            }
        }

        /// <summary>
        /// Waits for the result. There is no limit on how long that takes, only on how long Claude Code may be silent: every
        /// line it writes is a sign of life.
        /// </summary>
        internal TurnEnd Await(ClaudeTurn turn, TimeSpan silence, Func<bool> stop)
        {
            Stopwatch clock = Stopwatch.StartNew();
            var watch = new SilenceWatch(silence, TimeSpan.Zero);
            while (true)
            {
                bool result = turn.WaitForResult(PollMs);
                if (stop())
                    return TurnEnd.Stopped;
                if (result)
                    return TurnEnd.Result;
                if (_process.HasExited)
                    return WaitForLastLines(turn, stop) ? TurnEnd.Exited : TurnEnd.Stopped;

                bool heard;
                lock (_gate)
                {
                    if (_unreadable != null)
                        return TurnEnd.Unreadable;
                    heard = _heard;
                    _heard = false;
                }

                if (watch.Look(clock.Elapsed, heard))
                    return TurnEnd.Silent;
            }
        }

        /// <summary>
        /// It has exited, and its last lines may still be on their way. The end of its output is not worth waiting for once
        /// the answer is in: a process that a hook left behind can hold it open for good. False when
        /// <paramref name="stop"/> said so first.
        /// </summary>
        private bool WaitForLastLines(ClaudeTurn turn, Func<bool> stop)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (!_outputEnded.Wait(PollMs) && !turn.HasResult && clock.Elapsed < Grace)
            {
                if (stop())
                    return false;
            }

            return true;
        }

        /// <summary>
        /// Lets it leave by itself, now that its stdin is closed, and ends it when it does not within <see cref="Grace"/>.
        /// False when <paramref name="stop"/> said so first.
        /// </summary>
        internal bool Leave(Func<bool> stop)
        {
            Stopwatch clock = Stopwatch.StartNew();
            while (!_process.WaitForExit(PollMs))
            {
                if (stop())
                {
                    End();
                    return false;
                }

                if (clock.Elapsed >= Grace)
                {
                    End();
                    return true;
                }
            }

            _job.LetGo();
            return true;
        }

        /// <summary>Ends Claude Code and every process it started.</summary>
        internal void End()
        {
            End(_process, _inJob ? _job.End : (Func<bool>)(() => TaskKill(_process)));
        }

        /// <summary>Ends a process and what it started by <paramref name="endAll"/>, and the process alone where that fails.</summary>
        internal static void End(Process process, Func<bool> endAll)
        {
            try
            {
                bool asked;
                try
                {
                    asked = endAll();
                }
                catch (Win32Exception)
                {
                    // There is no taskkill here, or Windows would not start it.
                    asked = false;
                }

                if (!asked || !process.WaitForExit((int)Grace.TotalMilliseconds))
                    process.Kill();
            }
            catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException)
            {
                // Gone already.
            }
        }

        private static bool TaskKill(Process process)
        {
            if (process.HasExited)
                return true;
            using (Process? taskkill = Process.Start(new ProcessStartInfo
            {
                FileName = Path.Combine(Environment.SystemDirectory, "taskkill.exe"),
                Arguments = "/T /F /PID " + process.Id.ToString(CultureInfo.InvariantCulture),
                UseShellExecute = false,
                CreateNoWindow = true,
            }))
            {
                taskkill?.WaitForExit((int)Grace.TotalMilliseconds);
            }

            return true;
        }

        public void Dispose()
        {
            _job.Dispose();
            _process.Dispose();
        }
    }
}
