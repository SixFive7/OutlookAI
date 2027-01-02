// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one run of RegisterAI gave, before anything is read out of it.</summary>
    public sealed class RegisterAiRun
    {
        public RegisterAiRun(int? exitCode, string output, string error, bool timedOut, string? failure)
        {
            ExitCode = exitCode;
            Output = output ?? "";
            Error = error ?? "";
            TimedOut = timedOut;
            Failure = failure;
        }

        /// <summary>Its exit code; null when it did not exit within the wait, or never started.</summary>
        public int? ExitCode { get; }

        /// <summary>What it wrote to stdout: one JSON document, when it ran to the end.</summary>
        public string Output { get; }

        /// <summary>What it wrote to stderr.</summary>
        public string Error { get; }

        /// <summary>Whether the wait ran out first. RegisterAI was then left running.</summary>
        public bool TimedOut { get; }

        /// <summary>Why it could not be started, when that is what happened.</summary>
        public string? Failure { get; }
    }

    /// <summary>
    /// Runs RegisterAI and gives back what it printed: <see cref="RegisterAiTool"/>, or in a test a stand-in that answers with
    /// RegisterAI's own documents.
    /// </summary>
    public interface IRegisterAi
    {
        /// <summary>The executable, for a sentence a person reads.</summary>
        string Executable { get; }

        /// <summary>Whether the executable is there to be run.</summary>
        bool Exists { get; }

        /// <summary>
        /// Runs it once, and waits at most <paramref name="wait"/> for it to end and then a few seconds for its output. Never throws
        /// for a tool that is missing, fails or hangs.
        /// </summary>
        RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait);
    }

    /// <summary>
    /// RegisterAI.exe, the registrar that the installer puts in <c>{app}\RegisterAI\</c>. It is started directly, without a shell or
    /// a window, and only by its full path and under that name (<see cref="MayStart"/>).
    /// <para>
    /// <b>It is never ended here.</b> Windows holds the first thread of a new process until the call that creates it returns, so a
    /// RegisterAI ended inside that call would leave the app's program it was starting suspended for good; and one ended while it
    /// writes would leave that write half done. So every caller waits a little longer than the 30 s RegisterAI gives itself, and when
    /// that runs out too it reports <see cref="RegisterAiRun.TimedOut"/> and leaves RegisterAI to end by itself.
    /// </para>
    /// <para>
    /// <b>Its output is kept as it arrives.</b> A program RegisterAI starts inherits its pipes, and one that outlives it holds them
    /// open, so reading to the end may never end. Once RegisterAI has exited, its output is taken as soon as it ends or reads as one
    /// whole JSON value, and at the latest after <see cref="OutputDrain"/>.
    /// </para>
    /// </summary>
    public sealed class RegisterAiTool : IRegisterAi
    {
        /// <summary>The folder it is in, under the install folder.</summary>
        public const string FolderName = "RegisterAI";

        /// <summary>The executable's file name.</summary>
        public const string FileName = "RegisterAI.exe";

        /// <summary>The longest wait for its answer once RegisterAI has exited. Its error text gets a quarter of a second more.</summary>
        public static readonly TimeSpan OutputDrain = TimeSpan.FromSeconds(5);

        private static readonly Encoding Utf8 = new UTF8Encoding(false);

        private readonly IDictionary<string, string>? _environment;

        /// <param name="executable">The tool's full path.</param>
        /// <param name="environment">
        /// Variables every run gets on top of this process's own, or null: a test points the apps at scratch folders with them.
        /// </param>
        public RegisterAiTool(string executable, IDictionary<string, string>? environment = null)
        {
            Executable = executable ?? "";
            _environment = environment;
        }

        /// <inheritdoc/>
        public string Executable { get; }

        /// <inheritdoc/>
        public bool Exists
        {
            get { return MayStart(Executable) && File.Exists(Executable); }
        }

        /// <summary>
        /// Whether this class may start <paramref name="path"/>: a full path to a file named <see cref="FileName"/>, and never a bare
        /// name, which Windows would look for on PATH or in a working directory. The build's list of risky calls lets this class
        /// start RegisterAI and no other program.
        /// </summary>
        public static bool MayStart(string path)
        {
            return IsProgram(path, FileName);
        }

        /// <summary>Whether <paramref name="path"/> is a full path to a file named <paramref name="fileName"/>.</summary>
        public static bool IsProgram(string path, string fileName)
        {
            if (!IsFullPath(path))
                return false;
            try
            {
                return string.Equals(Path.GetFileName(path), fileName, StringComparison.OrdinalIgnoreCase);
            }
            catch (ArgumentException)
            {
                // .NET Framework cannot take this path apart, so it names no file to start.
                return false;
            }
        }

        /// <summary>The RegisterAI of an install folder.</summary>
        public static RegisterAiTool Under(string installDir)
        {
            return new RegisterAiTool(PathUnder(installDir));
        }

        /// <summary>Its path: <c>&lt;installDir&gt;\RegisterAI\RegisterAI.exe</c>.</summary>
        public static string PathUnder(string installDir)
        {
            return Path.Combine(installDir ?? "", FolderName, FileName);
        }

        /// <inheritdoc/>
        public RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait)
        {
            if (arguments == null)
                throw new ArgumentNullException(nameof(arguments));

            if (IsFullPath(Executable) && !MayStart(Executable))
                return new RegisterAiRun(null, "", "", false, "'" + Executable + "' was refused: OutlookAI starts RegisterAI.exe this way and no other program");

            if (!Exists)
                return new RegisterAiRun(null, "", "", false, "'" + Executable + "' is not there");

            var start = new ProcessStartInfo(Executable)
            {
                Arguments = WindowsCommandLine.Join(arguments),
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                StandardOutputEncoding = Utf8,
                StandardErrorEncoding = Utf8,
                WorkingDirectory = Path.GetDirectoryName(Executable) ?? "",
            };

            if (_environment != null)
            {
                foreach (KeyValuePair<string, string> pair in _environment)
                    start.EnvironmentVariables[pair.Key] = pair.Value;
            }

            Process? process;
            try
            {
                process = Process.Start(start);
            }
            catch (Exception ex) when (ex is Win32Exception || ex is InvalidOperationException || ex is IOException || ex is UnauthorizedAccessException)
            {
                return new RegisterAiRun(null, "", "", false, ex.Message);
            }

            if (process == null)
                return new RegisterAiRun(null, "", "", false, "Windows started no process for it");

            var output = new PipeText(process.StandardOutput);
            var error = new PipeText(process.StandardError);
            try
            {
                // RegisterAI never reads stdin, and closing it tells that to a program it starts.
                process.StandardInput.Close();
            }
            catch (IOException)
            {
            }

            bool exited;
            try
            {
                // This overload waits for the process alone, and not for its pipes to close.
                exited = process.WaitForExit(Milliseconds(wait));
            }
            catch (SystemException)
            {
                exited = false;
            }

            if (!exited)
            {
                // Left alone, as the summary of this class says: it ends by its own time limit.
                ReleaseOnExit(process);
                return new RegisterAiRun(null, output.Snapshot(), error.Snapshot(), true, null);
            }

            // On top of the wait: a RegisterAI that took all of that has a whole answer to hand over too.
            output.WaitForDocument(OutputDrain);
            error.WaitForEnd(TimeSpan.FromMilliseconds(250));

            int? exitCode = null;
            try
            {
                exitCode = process.ExitCode;
            }
            catch (InvalidOperationException)
            {
            }

            process.Dispose();
            return new RegisterAiRun(exitCode, output.Snapshot(), error.Snapshot(), false, null);
        }

        /// <summary>Whether a path starts with a drive or a share, so that nothing is looked for in a working directory.</summary>
        internal static bool IsFullPath(string path)
        {
            if (string.IsNullOrEmpty(path))
                return false;
            if (path.StartsWith(@"\\", StringComparison.Ordinal))
                return true;
            return path.Length >= 3 && char.IsLetter(path[0]) && path[1] == ':' && (path[2] == '\\' || path[2] == '/');
        }

        private static int Milliseconds(TimeSpan wait)
        {
            double ms = wait.TotalMilliseconds;
            if (ms <= 0)
                return 0;
            return ms >= int.MaxValue ? int.MaxValue : (int)ms;
        }

        /// <summary>Lets go of a process that still runs once it exits, without ending it.</summary>
        private static void ReleaseOnExit(Process process)
        {
            try
            {
                process.EnableRaisingEvents = true;
                process.Exited += (s, e) => process.Dispose();
                if (process.HasExited)
                    process.Dispose();
            }
            catch (SystemException)
            {
                process.Dispose();
            }
        }

        /// <summary>One pipe, read on the thread pool as it arrives.</summary>
        private sealed class PipeText
        {
            private readonly StringBuilder _text = new StringBuilder();
            private readonly object _gate = new object();
            private readonly Task _reading;

            public PipeText(StreamReader reader)
            {
                _reading = Task.Run(() => Drain(reader));
            }

            public string Snapshot()
            {
                lock (_gate)
                {
                    return _text.ToString();
                }
            }

            public void WaitForEnd(TimeSpan bound)
            {
                try
                {
                    _reading.Wait(bound);
                }
                catch (AggregateException)
                {
                }
            }

            /// <summary>Waits until the pipe ends, or what it holds reads as one whole JSON value, or the time runs out.</summary>
            public void WaitForDocument(TimeSpan bound)
            {
                Stopwatch clock = Stopwatch.StartNew();
                while (!_reading.IsCompleted && clock.Elapsed < bound)
                {
                    string text = Snapshot().Trim();
                    if (text.Length > 0 && text[text.Length - 1] == '}' && ReadsAsJson(text))
                        return;
                    WaitForEnd(TimeSpan.FromMilliseconds(25));
                }
            }

            private static bool ReadsAsJson(string text)
            {
                try
                {
                    JsonTree.Parse(text);
                    return true;
                }
                catch (FormatException)
                {
                    return false;
                }
            }

            private void Drain(StreamReader reader)
            {
                var buffer = new char[4096];
                try
                {
                    int read;
                    while ((read = reader.Read(buffer, 0, buffer.Length)) > 0)
                    {
                        lock (_gate)
                        {
                            _text.Append(buffer, 0, read);
                        }
                    }
                }
                catch (Exception ex) when (ex is IOException || ex is ObjectDisposedException || ex is InvalidOperationException)
                {
                    // The pipe was closed under its reader; what was read is kept.
                }
            }
        }
    }
}
