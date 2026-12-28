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
    /// <summary>What a pane request came to.</summary>
    public sealed class ClaudeRun
    {
        internal ClaudeRun(ClaudeAnswer answer, bool stopped, string? modelNotice, string error)
        {
            Answer = answer;
            Stopped = stopped;
            ModelNotice = modelNotice;
            Error = error;
        }

        /// <summary>The text, or the words for the person.</summary>
        public ClaudeAnswer Answer { get; }

        /// <summary>Whether the caller stopped it.</summary>
        public bool Stopped { get; }

        /// <summary>What Claude Code said about using another model, or null.</summary>
        public string? ModelNotice { get; }

        /// <summary>What Claude Code wrote to stderr, the first <see cref="ClaudeProcess.ErrorKept"/> characters of it.</summary>
        public string Error { get; }
    }

    /// <summary>
    /// One request to the Claude Code CLI, in a process of its own: started directly, never through a shell, with no
    /// window, in the folder it is given, the prompt on stdin and the events on stdout.
    /// <para>
    /// <b>There is no limit on how long a request may take, only on how long it may be silent.</b> Every line Claude Code
    /// writes is a sign of life (<see cref="ClaudeStream"/>). A request without one for the limit, or one the caller
    /// stops, is ended with every process it started. All of them are in a job (<see cref="ChildJobObject"/>) that
    /// Windows ends when this process does, so none outlives Outlook, also when Outlook crashes. A request that
    /// answered lets go of the job instead: what a person's own hook left running is theirs.
    /// </para>
    /// <para>
    /// <see cref="Ask"/> blocks its thread until the request is over, so the add-in never calls it on Outlook's own.
    /// </para>
    /// </summary>
    public sealed class ClaudeProcess
    {
        /// <summary>The only file name this class starts.</summary>
        public const string FileName = "claude.exe";

        /// <summary>How many characters of stderr are kept: its first words say what went wrong, and a flood must not fill Outlook's memory.</summary>
        internal const int ErrorKept = 64 * 1024;

        private const int PollMs = 250;

        /// <summary>How long Claude Code gets to exit, and its pipes to close, once there is nothing more to wait for.</summary>
        private static readonly TimeSpan Grace = TimeSpan.FromSeconds(10);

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

        /// <summary>Whether <paramref name="path"/> is one this class may start: a full path to a file named claude.exe.</summary>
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
            if (!MayStart(_executable) || !File.Exists(_executable))
                return new ClaudeRun(ClaudeAnswer.Failed(ClaudeFailure.NotInstalled(_executable)), false, null, "");

            var without = new List<string>();
            while (true)
            {
                ClaudeRun run = RunOnce(ClaudeCommand.Arguments(model, without), prompt, silence, stop, progress, out string? unknown);
                if (unknown == null)
                    return run;
                if (!ClaudeCommand.MayRunWithout(unknown) || without.Contains(unknown))
                    return new ClaudeRun(ClaudeAnswer.Failed(ClaudeFailure.TooOld(unknown)), false, null, run.Error);
                without.Add(unknown);
            }
        }

        private ClaudeRun RunOnce(
            IReadOnlyList<string> arguments, string prompt, TimeSpan silence, CancellationToken stop, Action<string?>? progress, out string? unknownOption)
        {
            unknownOption = null;
            var utf8 = new UTF8Encoding(false);
            var start = new ProcessStartInfo(_executable)
            {
                Arguments = WindowsCommandLine.Join(arguments),
                WorkingDirectory = _workFolder,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = utf8,
                StandardErrorEncoding = utf8,
            };
            if (_environment != null)
            {
                foreach (KeyValuePair<string, string> pair in _environment)
                    start.EnvironmentVariables[pair.Key] = pair.Value;
            }

            using (var process = new Process { StartInfo = start })
            using (ChildJobObject job = ChildJobObject.CreateOrInert())
            using (var outputEnded = new ManualResetEventSlim())
            {
                var gate = new object();
                var stream = new ClaudeStream();
                var error = new StringBuilder();
                bool heard = false;

                // Both run on a pool thread, where an exception that gets out ends Outlook. So none does: not over what a
                // line holds, not from the caller's progress, not over a line that comes when the request is over.
                process.OutputDataReceived += (s, e) =>
                {
                    try
                    {
                        if (e.Data == null)
                        {
                            outputEnded.Set();
                            return;
                        }

                        string? detail;
                        lock (gate)
                        {
                            heard = true;
                            stream.Read(e.Data);
                            detail = stream.Detail;
                        }

                        progress?.Invoke(detail);
                    }
                    catch (Exception)
                    {
                        // The answer does not depend on it: progress only shows what goes on.
                    }
                };
                process.ErrorDataReceived += (s, e) =>
                {
                    try
                    {
                        if (e.Data == null)
                            return;
                        lock (gate)
                        {
                            heard = true;
                            ClaudeStream.Keep(error, e.Data, ErrorKept);
                        }
                    }
                    catch (Exception)
                    {
                        // No memory for it.
                    }
                };

                try
                {
                    process.Start();
                }
                catch (Win32Exception ex)
                {
                    return new ClaudeRun(ClaudeAnswer.Failed("Claude Code could not be started: " + ex.Message), false, null, "");
                }

                bool inJob = job.TryAssign(process);
                process.BeginOutputReadLine();
                process.BeginErrorReadLine();
                SendPrompt(process, prompt, utf8);

                Stopwatch clock = Stopwatch.StartNew();
                var watch = new SilenceWatch(silence, TimeSpan.Zero);
                TimeSpan? answered = null;
                bool stopped = false;
                bool silent = false;
                while (!process.WaitForExit(PollMs))
                {
                    bool signOfLife;
                    bool hasResult;
                    lock (gate)
                    {
                        signOfLife = heard;
                        heard = false;
                        hasResult = stream.HasResult;
                    }

                    if (stop.IsCancellationRequested)
                        stopped = true;
                    else if (hasResult)
                    {
                        // The answer is in: Claude Code gets a moment to exit, and the person does not wait for more.
                        answered = answered ?? clock.Elapsed;
                        if (clock.Elapsed - answered.Value < Grace)
                            continue;
                    }
                    else if (watch.Look(clock.Elapsed, signOfLife))
                        silent = true;
                    else
                        continue;

                    End(process, job, inJob);
                    break;
                }

                // It has exited, and its last lines may still be on their way. The end of its output is not worth waiting for
                // once the answer is in or on Stop: a process that a hook left behind can hold it open for good.
                TimeSpan exited = clock.Elapsed;
                while (!silent && !stop.IsCancellationRequested && !outputEnded.Wait(PollMs))
                {
                    lock (gate)
                    {
                        if (stream.HasResult || clock.Elapsed - exited >= Grace)
                            break;
                    }
                }

                stopped = stopped || stop.IsCancellationRequested;
                if (stopped || silent)
                {
                    End(process, job, inJob);
                    return new ClaudeRun(
                        ClaudeAnswer.Failed(stopped ? ClaudeProgressText.Stopped : ClaudeProgressText.NoSignOfLife(silence)), stopped, null, Text(gate, error));
                }

                int? exitCode = answered.HasValue || !process.HasExited ? (int?)null : process.ExitCode;
                job.LetGo();
                lock (gate)
                {
                    string said = error.ToString();
                    if (!stream.HasResult)
                        unknownOption = ClaudeCommand.UnknownOption(said);
                    return new ClaudeRun(stream.Answer(said, exitCode), false, stream.ModelNotice, said);
                }
            }
        }

        private static string Text(object gate, StringBuilder text)
        {
            lock (gate)
            {
                return text.ToString();
            }
        }

        /// <summary>
        /// Writes the prompt and closes stdin, on a thread of its own: a Claude Code that does not read would hold a long
        /// one, and then neither Stop nor the silence limit would be reached.
        /// </summary>
        private static void SendPrompt(Process process, string prompt, Encoding encoding)
        {
            Stream input = process.StandardInput.BaseStream;
            Task.Run(() =>
            {
                try
                {
                    using (var writer = new StreamWriter(input, encoding))
                        writer.Write(prompt);
                }
                catch (Exception ex) when (ex is IOException || ex is ObjectDisposedException || ex is InvalidOperationException)
                {
                    // It ended first; what it said is the answer.
                }
            });
        }

        /// <summary>Ends Claude Code and every process it started.</summary>
        private static void End(Process process, ChildJobObject job, bool inJob)
        {
            End(process, inJob ? job.End : (Func<bool>)(() => TaskKill(process)));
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
    }
}
