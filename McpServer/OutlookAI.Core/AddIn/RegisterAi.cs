using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Diagnostics;
using System.IO;
using System.Text;
using System.Threading;
using System.Threading.Tasks;

namespace OutlookAI.Core.AddIn
{
    /// <summary>What one run of RegisterAI did, before anything is read out of it.</summary>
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

        /// <summary>Its exit code, or null when it did not exit within the wait or never started.</summary>
        public int? ExitCode { get; }

        /// <summary>What it wrote to stdout: one JSON document, when it ran to the end.</summary>
        public string Output { get; }

        /// <summary>What it wrote to stderr.</summary>
        public string Error { get; }

        /// <summary>Whether the wait ran out first. RegisterAI was then left running, never ended.</summary>
        public bool TimedOut { get; }

        /// <summary>Why it could not be started, when that is what happened.</summary>
        public string? Failure { get; }
    }

    /// <summary>
    /// The one thing OutlookAI asks of RegisterAI: run this command line and hand back what it printed.
    /// A seam, as BrowserAI's is: the product passes <see cref="RegisterAiTool"/>, and the T1 suite a
    /// fake that answers with RegisterAI's own documents, so the registrar is tested without a client,
    /// an install or a configuration file.
    /// </summary>
    public interface IRegisterAi
    {
        /// <summary>The executable, for a sentence a person reads.</summary>
        string Executable { get; }

        /// <summary>Whether the executable is there to be run.</summary>
        bool Exists { get; }

        /// <summary>Runs the tool once and waits at most <paramref name="wait"/>. Never throws for a tool that is missing, fails or hangs.</summary>
        RegisterAiRun Run(IReadOnlyList<string> arguments, TimeSpan wait);
    }

    /// <summary>
    /// RegisterAI.exe, the maintainer's own registrar (Q246, decided 2026-12-15: "do it the same as
    /// browserai"), which the installer puts in <c>{app}\RegisterAI\</c> - started directly, never
    /// through a shell, with no window, stdin closed, both pipes read as UTF-8 and its own folder as the
    /// working directory. Only a file named <c>RegisterAI.exe</c>, given by its full path, is ever started
    /// (<see cref="MayStart"/>).
    /// <para>
    /// <b>IT IS NEVER ENDED HERE.</b> RegisterAI starts each client with <c>Process.Start</c>, and
    /// Windows holds a new process's first thread suspended until the call that creates it returns: a
    /// RegisterAI ended inside that call leaves the client suspended for good, its image locked and
    /// nothing to end it (measured by BrowserAI on 2026-11-18, 10 of 10, its
    /// <c>docs/evidence/2026-11-18-registerai-orphan</c>). RegisterAI 1.0.0 takes what it started along
    /// when it is ended, and the rule stays, because one ended while it writes leaves that write half
    /// done. So every caller waits a little longer than the 30 s RegisterAI gives itself, and when the wait
    /// runs out anyway the run is abandoned: it reports <see cref="RegisterAiRun.TimedOut"/>, and
    /// RegisterAI goes on to its own budget's end and exits by itself.
    /// </para>
    /// <para>
    /// <b>Each pipe's text is kept as it arrives.</b> A client RegisterAI starts inherits RegisterAI's
    /// own output pipes, so one that outlives RegisterAI holds them open and a read to the end may not
    /// end. Once RegisterAI has exited, the output is taken as soon as it ends or reads as one whole
    /// JSON value, and at the latest after <see cref="OutputDrain"/> - BrowserAI found exactly this at
    /// its gate of a557aa0f.
    /// </para>
    /// <para>
    /// Nothing here touches Outlook: the add-in starts this from its own background thread (Q164 (a)).
    /// </para>
    /// </summary>
    public sealed class RegisterAiTool : IRegisterAi
    {
        /// <summary>The folder under the install folder the installer puts it in.</summary>
        public const string FolderName = "RegisterAI";

        /// <summary>The executable's file name.</summary>
        public const string FileName = "RegisterAI.exe";

        /// <summary>The longest wait for the pipes once RegisterAI has exited.</summary>
        public static readonly TimeSpan OutputDrain = TimeSpan.FromSeconds(5);

        private static readonly Encoding Utf8 = new UTF8Encoding(false);

        private readonly IDictionary<string, string>? _environment;

        /// <param name="executable">The tool's full path.</param>
        /// <param name="environment">
        /// Variables every run gets on top of this process's own, or null. The product passes none; a
        /// test that points the clients at scratch homes passes them here.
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
        /// Whether <paramref name="path"/> is one this class may start at all: a full path - never a bare
        /// name looked for on PATH or in a working directory - whose file name is <see cref="FileName"/>.
        /// The build vets this class as the one that starts RegisterAI, and only RegisterAI (the
        /// coordinator's rule of 2026-12-15, after stream S listed it): any other program is refused, so the
        /// tests run their stand-in under that name.
        /// </summary>
        public static bool MayStart(string path)
        {
            return IsProgram(path, FileName);
        }

        /// <summary>Whether <paramref name="path"/> is a full path to a file named <paramref name="fileName"/>: the one test every program OutlookAI starts passes.</summary>
        internal static bool IsProgram(string path, string fileName)
        {
            if (!IsFullPath(path))
                return false;
            try
            {
                return string.Equals(Path.GetFileName(path), fileName, StringComparison.OrdinalIgnoreCase);
            }
            catch (ArgumentException)
            {
                // A path .NET Framework cannot take apart names no file this could start.
                return false;
            }
        }

        /// <summary>
        /// The tool an install carries, <c>&lt;installDir&gt;\RegisterAI\RegisterAI.exe</c>. Nothing is
        /// looked for on PATH or in a working directory: a missing file is reported as missing.
        /// </summary>
        public static RegisterAiTool Under(string installDir)
        {
            return new RegisterAiTool(PathUnder(installDir));
        }

        /// <summary>The path <see cref="Under"/> uses.</summary>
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
                // It never reads stdin; closing it says so to anything that would.
                process.StandardInput.Close();
            }
            catch (IOException)
            {
            }

            Stopwatch clock = Stopwatch.StartNew();
            bool exited;
            try
            {
                // The overload with a bound waits for the process alone, not for its pipes to close.
                exited = process.WaitForExit(Milliseconds(wait));
            }
            catch (SystemException)
            {
                exited = false;
            }

            if (!exited)
            {
                // Abandoned, never ended: see the class remarks. It ends at its own --timeout.
                ReleaseOnExit(process);
                return new RegisterAiRun(null, output.Snapshot(), error.Snapshot(), true, null);
            }

            TimeSpan left = wait - clock.Elapsed;
            TimeSpan drain = left < TimeSpan.Zero ? TimeSpan.Zero : left < OutputDrain ? left : OutputDrain;
            output.WaitForDocument(drain);
            error.WaitForEnd(TimeSpan.FromMilliseconds(Math.Min(250, drain.TotalMilliseconds)));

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

        /// <summary>Whether a path is absolute with a drive or a share, so nothing is looked for in a working directory.</summary>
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

        /// <summary>Lets go of a process that is still running once it exits, without ending it.</summary>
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

        /// <summary>One pipe, read on the thread pool as it arrives, its text kept.</summary>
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

            /// <summary>Until the pipe ends, what it holds reads as one whole JSON value, or the bound runs out.</summary>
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
                    // A pipe disposed under its reader ends the read; what was read is kept.
                }
            }
        }
    }
}
