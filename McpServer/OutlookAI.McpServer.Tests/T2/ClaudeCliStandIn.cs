// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text;

using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A stand-in for the Claude Code CLI, put where the add-in runs it, so that the live tests of the task pane need no Claude.
/// It gives a signature's name to a signature request and the body to any other, or says nothing, waits or fails
/// (<see cref="Behave"/>). It keeps every message, with the pictures and files in it byte for byte, and every argument it
/// was given.
/// <para>
/// Only on a test machine, and only while the test that installed it runs. <see cref="LiveTestSettings.Load"/> refuses a
/// real machine and a run without the live opt-in before anything is written. A claude.exe that this class did not make
/// stops the install, so a real CLI is never replaced. <see cref="Dispose"/> ends its processes and removes every file it
/// wrote.
/// </para>
/// <para>
/// It is compiled on the machine, from <see cref="Source"/>, by the .NET Framework's own C# compiler, which needs no SDK.
/// </para>
/// </summary>
internal sealed class ClaudeCliStandIn : IDisposable
{
    /// <summary>The file beside the stand-in that says that this class made it.</summary>
    private const string MarkerFileName = "outlookai-claude-standin.marker";

    private const string SignatureAnswerFileName = "outlookai-claude-standin-signature.txt";
    private const string BodyAnswerFileName = "outlookai-claude-standin-body.txt";
    private const string CallLogFileName = "outlookai-claude-standin-calls.log";
    private const string BehaviourFileName = "outlookai-claude-standin-behaviour.txt";

    /// <summary>With the number of a message behind it: the process that got it, and the message as it came.</summary>
    private const string MessageFilePrefix = "outlookai-claude-standin-message-";

    /// <summary>A message that is still being written.</summary>
    private const string WritingFileName = "outlookai-claude-standin-writing.tmp";

    /// <summary>With the number of a held message behind it: the file that lets its answer go.</summary>
    private const string ReleaseFilePrefix = "outlookai-claude-standin-release-";

    /// <summary>What Claude Code says when the API was too busy for a request; the pane has to show it.</summary>
    public const string FailureText = "API Error: Repeated 529 Overloaded errors.";

    /// <summary>
    /// The stand-in, in C# 5 for the .NET Framework's compiler: one message after another from stdin, the answer from the
    /// file the test wrote, and Claude Code's JSON on stdout. Like Claude Code it stays until its stdin is closed, also
    /// after a request that failed or was stopped.
    /// </summary>
    private const string Source = """
        using System;
        using System.Diagnostics;
        using System.IO;
        using System.Text;
        using System.Threading;

        internal static class Program
        {
            private static readonly string Here = AppDomain.CurrentDomain.BaseDirectory;

            private static int Main(string[] args)
            {
                if (args.Length == 1 && args[0] == "wait")
                {
                    Thread.Sleep(TimeSpan.FromMinutes(20));
                    return 0;
                }

                StringBuilder call = new StringBuilder(Encode(Environment.CurrentDirectory));
                foreach (string arg in args) { call.Append(' ').Append(Encode(arg)); }
                File.AppendAllText(In("%CALLS%"), call.Append("\r\n").ToString());

                Talk.Start(null);
                string line;
                while ((line = Talk.Next()) != null)
                {
                    // One that comes before there is anything to stop does nothing.
                    if (!Talk.IsInterrupt(line)) Answer(line);
                }

                return 0;
            }

            private static void Answer(string line)
            {
                // Two of these programs can get a message at the same moment, and no two messages may take one number.
                int number;
                using (Mutex oneAtATime = new Mutex(false, "OutlookAI-McpTest-stand-in-message"))
                {
                    try { oneAtATime.WaitOne(); } catch (AbandonedMutexException) { }
                    try
                    {
                        number = Directory.GetFiles(Here, "%MESSAGE%*").Length + 1;
                        File.WriteAllText(In("%WRITING%"), Process.GetCurrentProcess().Id + "\n" + line, new UTF8Encoding(false));
                        File.Move(In("%WRITING%"), In("%MESSAGE%" + number.ToString("D4")));
                    }
                    finally { oneAtATime.ReleaseMutex(); }
                }

                bool signature = line.IndexOf("## Available Signatures", StringComparison.Ordinal) >= 0;
                string behaviour = signature || !File.Exists(In("%BEHAVIOUR%")) ? "" : File.ReadAllText(In("%BEHAVIOUR%"));
                if (behaviour == "%SILENT%")
                {
                    Talk.Say("{\"type\":\"stream_event\",\"event\":{\"type\":\"content_block_start\",\"content_block\":{\"type\":\"thinking\"}}}");
                    ProcessStartInfo child = new ProcessStartInfo(Process.GetCurrentProcess().MainModule.FileName, "wait");
                    child.UseShellExecute = false;
                    child.CreateNoWindow = true;
                    Process.Start(child);
                    Thread.Sleep(TimeSpan.FromMinutes(20));
                    return;
                }

                if (behaviour == "%HOLDING%")
                {
                    string release = In("%RELEASE%" + number);
                    for (int look = 0; look < 12000 && !File.Exists(release); look++)
                    {
                        string next;
                        if (!Talk.Next(100, out next)) continue;
                        if (next == null) Environment.Exit(0);
                        if (Talk.IsInterrupt(next)) { Talk.SayStopped(); return; }
                    }
                }

                if (behaviour == "%FAILING%")
                {
                    Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"result\":\"%FAILURE%\"}");
                    return;
                }

                string answer = File.ReadAllText(In(signature ? "%SIGNATURE%" : "%BODY%"), Encoding.UTF8);
                Talk.Say("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":false,\"result\":\"" + Escape(answer) + "\"}");
            }

            private static string In(string name) { return Path.Combine(Here, name); }

            private static string Encode(string text)
            {
                return "=" + Convert.ToBase64String(Encoding.UTF8.GetBytes(text));
            }

            private static string Escape(string text)
            {
                StringBuilder escaped = new StringBuilder(text.Length + 16);
                foreach (char c in text)
                {
                    switch (c)
                    {
                        case '"': escaped.Append("\\\""); break;
                        case '\\': escaped.Append("\\\\"); break;
                        case '\n': escaped.Append("\\n"); break;
                        case '\r': escaped.Append("\\r"); break;
                        case '\t': escaped.Append("\\t"); break;
                        default:
                            if (c < ' ')
                            {
                                escaped.Append("\\u").Append(((int)c).ToString("x4"));
                            }
                            else
                            {
                                escaped.Append(c);
                            }

                            break;
                    }
                }

                return escaped.ToString();
            }
        }
        """;

    private readonly string _directory;
    private readonly bool _createdDirectory;
    private readonly List<StandInMessage> _messages = new List<StandInMessage>();

    private ClaudeCliStandIn(string directory, bool createdDirectory)
    {
        _directory = directory;
        _createdDirectory = createdDirectory;
    }

    /// <summary>Where the add-in runs the CLI from.</summary>
    public static string CliPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".local", "bin", "claude.exe");

    /// <summary>
    /// Compiles the stand-in to <see cref="CliPath"/> and gives it its answers. On a machine that is no test machine, or
    /// that has a real CLI, it throws before it writes anything.
    /// </summary>
    public static ClaudeCliStandIn Install(string signatureAnswer, string bodyAnswer)
    {
        LiveTestSettings.Load();

        string directory = Path.GetDirectoryName(CliPath)!;
        if (File.Exists(CliPath) && !File.Exists(Path.Combine(directory, MarkerFileName)))
        {
            throw new InvalidOperationException(
                "A Claude Code CLI is installed at " + CliPath + ", and the stand-in never replaces one. "
                + "The pane tests run only on a test machine without Claude Code.");
        }

        bool created = !Directory.Exists(directory);
        Directory.CreateDirectory(directory);
        ClaudeCliStandIn standIn = new ClaudeCliStandIn(directory, created);
        try
        {
            File.WriteAllText(Path.Combine(directory, MarkerFileName), "made by OutlookAI's live tests; removed when they end", new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(directory, SignatureAnswerFileName), signatureAnswer, new UTF8Encoding(false));
            File.WriteAllText(Path.Combine(directory, BodyAnswerFileName), bodyAnswer, new UTF8Encoding(false));
            standIn.Forget();

            string source = (Source + T1.StubProgram.Talk)
                .Replace("%SIGNATURE%", SignatureAnswerFileName, StringComparison.Ordinal)
                .Replace("%BODY%", BodyAnswerFileName, StringComparison.Ordinal)
                .Replace("%MESSAGE%", MessageFilePrefix, StringComparison.Ordinal)
                .Replace("%WRITING%", WritingFileName, StringComparison.Ordinal)
                .Replace("%CALLS%", CallLogFileName, StringComparison.Ordinal)
                .Replace("%BEHAVIOUR%", BehaviourFileName, StringComparison.Ordinal)
                .Replace("%RELEASE%", ReleaseFilePrefix, StringComparison.Ordinal)
                .Replace("%SILENT%", nameof(StandInBehaviour.Silent), StringComparison.Ordinal)
                .Replace("%HOLDING%", nameof(StandInBehaviour.Holding), StringComparison.Ordinal)
                .Replace("%FAILING%", nameof(StandInBehaviour.Failing), StringComparison.Ordinal)
                .Replace("%FAILURE%", FailureText, StringComparison.Ordinal);
            string sourcePath = Path.Combine(directory, "outlookai-claude-standin.cs");
            File.WriteAllText(sourcePath, source, new UTF8Encoding(false));
            Compile(sourcePath, CliPath);
            File.Delete(sourcePath);
            SelfCheck();
            standIn.Forget();
            return standIn;
        }
        catch
        {
            standIn.Dispose();
            throw;
        }
    }

    /// <summary>
    /// What the stand-in answers to a signature request from now on. It reads the answer at each request, so a process that
    /// already runs gives it too.
    /// </summary>
    public void AnswerSignaturesWith(string signatureName) =>
        File.WriteAllText(Path.Combine(_directory, SignatureAnswerFileName), signatureName, new UTF8Encoding(false));

    /// <summary>What the stand-in answers to any other request from now on.</summary>
    public void AnswerBodiesWith(string body) =>
        File.WriteAllText(Path.Combine(_directory, BodyAnswerFileName), body, new UTF8Encoding(false));

    /// <summary>
    /// Lets the answer to the last message go, which is held now (<see cref="StandInBehaviour.Holding"/>):
    /// <paramref name="body"/>. Call it once that message is in <see cref="Messages"/>, because then it has its number.
    /// </summary>
    public void Release(string body)
    {
        AnswerBodiesWith(body);
        File.WriteAllText(
            Path.Combine(_directory, ReleaseFilePrefix + Messages().Count.ToString(System.Globalization.CultureInfo.InvariantCulture)), "", new UTF8Encoding(false));
    }

    /// <summary>Removes what it noted and was told, except its answers.</summary>
    private void Forget()
    {
        foreach (string file in new[] { CallLogFileName + "*", BehaviourFileName + "*", WritingFileName + "*", MessageFilePrefix + "*", ReleaseFilePrefix + "*" }
            .SelectMany(pattern => Directory.GetFiles(_directory, pattern)))
        {
            File.Delete(file);
        }

        _messages.Clear();
    }

    /// <summary>What the stand-in does from now on with every request that is not for a signature.</summary>
    public void Behave(StandInBehaviour behaviour) =>
        File.WriteAllText(Path.Combine(_directory, BehaviourFileName), behaviour.ToString(), new UTF8Encoding(false));

    /// <summary>The folder and the arguments of every Claude Code the pane started, oldest first, as the stand-in got them.</summary>
    public IReadOnlyList<(string Folder, IReadOnlyList<string> Arguments)> Calls()
    {
        string log = Path.Combine(_directory, CallLogFileName);
        if (!File.Exists(log))
        {
            return Array.Empty<(string, IReadOnlyList<string>)>();
        }

        return File.ReadAllLines(log)
            .Select(line => line.Split(' ').Select(word => Encoding.UTF8.GetString(Convert.FromBase64String(word.Substring(1)))).ToList())
            .Select(words => (words[0], (IReadOnlyList<string>)words.Skip(1).ToList()))
            .ToList();
    }

    /// <summary>Every message the stand-in was sent, oldest first, whichever of its processes got it.</summary>
    public IReadOnlyList<StandInMessage> Messages()
    {
        // A message gets this name once it is whole, and never changes after that.
        while (Path.Combine(_directory, MessageFilePrefix + (_messages.Count + 1).ToString("D4", System.Globalization.CultureInfo.InvariantCulture)) is string next
            && File.Exists(next))
        {
            string[] lines = File.ReadAllLines(next);
            _messages.Add(new StandInMessage(int.Parse(lines[0], System.Globalization.CultureInfo.InvariantCulture), T1.SentMessage.Of(lines[1])));
        }

        return _messages.ToList();
    }

    /// <summary>The words of every message the stand-in was sent, oldest first.</summary>
    public IReadOnlyList<string> Prompts() => Messages().Select(message => message.Sent.Words).ToList();

    /// <summary>
    /// How many stand-in processes run now, each one a Claude Code that the add-in started. One stays for each open draft
    /// that had an answer and ends with it. One that was asked for a signature ends once it has answered.
    /// </summary>
    public int RunningCount()
    {
        int count = 0;
        ForEachRunning(_ => count++);
        return count;
    }

    /// <summary>Ends every stand-in process that still runs and removes what <see cref="Install"/> wrote, and the folder when it made it.</summary>
    public void Dispose()
    {
        for (int attempt = 0; attempt < 10; attempt++)
        {
            ForEachRunning(process =>
            {
                process.Kill();
                process.WaitForExit(5000);
            });

            try
            {
                if (Directory.Exists(_directory))
                {
                    Forget();
                    foreach (string name in new[] { "claude.exe", SignatureAnswerFileName, BodyAnswerFileName, "outlookai-claude-standin.cs", MarkerFileName })
                    {
                        File.Delete(Path.Combine(_directory, name));
                    }
                }

                if (_createdDirectory && Directory.Exists(_directory) && !Directory.EnumerateFileSystemEntries(_directory).Any())
                {
                    Directory.Delete(_directory);
                }

                return;
            }
            catch (Exception ex) when ((ex is IOException or UnauthorizedAccessException) && attempt < 9)
            {
                Thread.Sleep(500);
            }
        }
    }

    /// <summary>
    /// Runs the stand-in once as the add-in does, and throws unless it answered. Without this, a stand-in that does not
    /// start, or that something on the machine removed, would only show two minutes later as the pane's "not found".
    /// </summary>
    private static void SelfCheck()
    {
        ProcessStartInfo start = new ProcessStartInfo(CliPath)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardInput = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        string output;
        using (Process process = Process.Start(start)!)
        {
            ClaudeBlock.WriteMessage(process.StandardInput.BaseStream, new[] { ClaudeBlock.Text("stand-in self-check") });
            process.StandardInput.Close();
            output = process.StandardOutput.ReadToEnd();
            if (!process.WaitForExit(30000) || process.ExitCode != 0)
            {
                throw new InvalidOperationException("The Claude CLI stand-in did not run: exit "
                    + (process.HasExited ? process.ExitCode.ToString(System.Globalization.CultureInfo.InvariantCulture) : "none in 30 s")
                    + ", stderr: " + process.StandardError.ReadToEnd());
            }
        }

        if (!output.Contains("\"result\"", StringComparison.Ordinal))
        {
            throw new InvalidOperationException("The Claude CLI stand-in answered something the add-in cannot read: " + output);
        }
    }

    /// <summary>Whether the stand-in is still where the add-in runs it.</summary>
    public static bool IsInPlace => File.Exists(CliPath);

    /// <summary>Runs <paramref name="act"/> on each process of the stand-in; one that is gone or cannot be read is passed over.</summary>
    private static void ForEachRunning(Action<Process> act)
    {
        foreach (Process process in Process.GetProcessesByName("claude"))
        {
            using (process)
            {
                try
                {
                    if (string.Equals(process.MainModule?.FileName, CliPath, StringComparison.OrdinalIgnoreCase))
                    {
                        act(process);
                    }
                }
                catch (Exception ex) when (ex is InvalidOperationException or System.ComponentModel.Win32Exception)
                {
                }
            }
        }
    }

    internal static void Compile(string sourcePath, string exePath)
    {
        string csc = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.Windows), "Microsoft.NET", "Framework64", "v4.0.30319", "csc.exe");
        if (!File.Exists(csc))
        {
            throw new InvalidOperationException("The .NET Framework's C# compiler is not at " + csc + ".");
        }

        ProcessStartInfo start = new ProcessStartInfo(csc)
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        start.ArgumentList.Add("/nologo");
        start.ArgumentList.Add("/target:exe");
        start.ArgumentList.Add("/out:" + exePath);
        start.ArgumentList.Add(sourcePath);
        using Process process = Process.Start(start)!;
        string output = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
        if (!process.WaitForExit(60000) || process.ExitCode != 0 || !File.Exists(exePath))
        {
            throw new InvalidOperationException("The Claude CLI stand-in did not compile: " + output);
        }
    }
}

/// <summary>A message that reached the <see cref="ClaudeCliStandIn"/>.</summary>
/// <param name="Process">The process it was sent to: the same one for the same conversation.</param>
/// <param name="Sent">What it is made of.</param>
internal sealed record StandInMessage(int Process, T1.SentMessage Sent);

/// <summary>What the <see cref="ClaudeCliStandIn"/> does with a request.</summary>
internal enum StandInBehaviour
{
    /// <summary>Answers it.</summary>
    Answering,

    /// <summary>Says once that it is thinking, starts a second process and does nothing more for 20 minutes, whatever it is sent.</summary>
    Silent,

    /// <summary>Says that it failed, as Claude Code does.</summary>
    Failing,

    /// <summary>Answers when the test says so (<see cref="ClaudeCliStandIn.Release"/>), or after 20 minutes. An interrupt stops it.</summary>
    Holding,
}
