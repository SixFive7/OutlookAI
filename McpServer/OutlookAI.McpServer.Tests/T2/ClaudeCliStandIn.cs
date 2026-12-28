using System.Diagnostics;
using System.Text;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// A stand-in for the Claude Code CLI, put where the add-in runs it, for the live tests that drive the
/// task pane (Q168 (b), decided 2026-11-18): the pane's AI requests reach it instead of Claude, it answers
/// what the test told it to - a signature's name to a signature request, the body to any other, or it says
/// nothing, waits for the test's word or fails (<see cref="Behave"/>) - and it keeps every prompt and every argument it was given, for the test
/// to read. The product has no automation entry point; this
/// is the one thing the tests put on the machine.
/// <para>
/// Only on a test machine, and only for the test that installs it: <see cref="LiveTestSettings.Load"/>
/// refuses a Production profile and a run without the per-run opt-in before anything is written, a
/// claude.exe that this class did not make refuses the install - a real CLI is never replaced - and
/// <see cref="Dispose"/> ends the stand-in's processes and removes every file it wrote. It is compiled on
/// the machine, from <see cref="Source"/>, by the .NET Framework's own C# compiler, which needs no SDK.
/// </para>
/// </summary>
internal sealed class ClaudeCliStandIn : IDisposable
{
    /// <summary>The file beside the stand-in that says this class made it.</summary>
    private const string MarkerFileName = "outlookai-claude-standin.marker";

    private const string SignatureAnswerFileName = "outlookai-claude-standin-signature.txt";
    private const string BodyAnswerFileName = "outlookai-claude-standin-body.txt";
    private const string PromptLogFileName = "outlookai-claude-standin-prompts.log";
    private const string CallLogFileName = "outlookai-claude-standin-calls.log";
    private const string BehaviourFileName = "outlookai-claude-standin-behaviour.txt";

    /// <summary>With the number of a held call behind it: the file that lets that call go on.</summary>
    private const string ReleaseFilePrefix = "outlookai-claude-standin-release-";

    /// <summary>What Claude Code itself says of a request the API was too busy for, and what the pane has to show of it.</summary>
    public const string FailureText = "API Error: Repeated 529 Overloaded errors.";

    /// <summary>The line the stand-in writes before every prompt it logs.</summary>
    private const string PromptSeparator = "===== OUTLOOKAI CLAUDE STAND-IN PROMPT =====";

    /// <summary>
    /// The stand-in, in C# 5 for the .NET Framework's compiler: the prompt from stdin, the answer from the
    /// file the test wrote, and the CLI's JSON shape on stdout - what <c>ClaudeService.ParseResult</c> reads.
    /// </summary>
    private const string Source = """
        using System;
        using System.Diagnostics;
        using System.IO;
        using System.Text;
        using System.Threading;

        internal static class Program
        {
            private static int Main(string[] args)
            {
                string dir = AppDomain.CurrentDomain.BaseDirectory;
                if (args.Length == 1 && args[0] == "wait")
                {
                    Thread.Sleep(TimeSpan.FromMinutes(20));
                    return 0;
                }
                string prompt;
                using (StreamReader reader = new StreamReader(Console.OpenStandardInput(), Encoding.UTF8))
                {
                    prompt = reader.ReadToEnd();
                }

                bool signature = prompt.IndexOf("## Available Signatures", StringComparison.Ordinal) >= 0;
                string answer = File.ReadAllText(Path.Combine(dir, signature ? "%SIGNATURE%" : "%BODY%"), Encoding.UTF8);
                StringBuilder call = new StringBuilder(Encode(Environment.CurrentDirectory));
                foreach (string arg in args) { call.Append(' ').Append(Encode(arg)); }
                string calls = Path.Combine(dir, "%CALLS%");
                File.AppendAllText(calls, call.Append("\r\n").ToString());
                string release = Path.Combine(dir, "%RELEASE%" + File.ReadAllLines(calls).Length);
                File.AppendAllText(Path.Combine(dir, "%LOG%"), "%SEPARATOR%\r\n" + prompt + "\r\n", Encoding.UTF8);

                StreamWriter stdout = new StreamWriter(Console.OpenStandardOutput(), new UTF8Encoding(false));
                string behaviourFile = Path.Combine(dir, "%BEHAVIOUR%");
                string behaviour = signature || !File.Exists(behaviourFile) ? "" : File.ReadAllText(behaviourFile);
                if (behaviour == "%SILENT%")
                {
                    stdout.WriteLine("{\"type\":\"stream_event\",\"event\":{\"type\":\"content_block_start\",\"content_block\":{\"type\":\"thinking\"}}}");
                    stdout.Flush();
                    ProcessStartInfo child = new ProcessStartInfo(Process.GetCurrentProcess().MainModule.FileName, "wait");
                    child.UseShellExecute = false;
                    child.CreateNoWindow = true;
                    Process.Start(child);
                    Thread.Sleep(TimeSpan.FromMinutes(20));
                    return 0;
                }

                if (behaviour == "%HOLDING%")
                {
                    for (int look = 0; look < 12000 && !File.Exists(release); look++) { Thread.Sleep(100); }
                    answer = File.ReadAllText(Path.Combine(dir, "%BODY%"), Encoding.UTF8);
                }

                if (behaviour == "%FAILING%")
                {
                    stdout.Write("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":true,\"result\":\"%FAILURE%\"}");
                    stdout.Flush();
                    return 1;
                }

                stdout.Write("{\"type\":\"result\",\"subtype\":\"success\",\"is_error\":false,\"result\":\"" + Escape(answer) + "\"}");
                stdout.Flush();
                return 0;
            }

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

    private ClaudeCliStandIn(string directory, bool createdDirectory)
    {
        _directory = directory;
        _createdDirectory = createdDirectory;
    }

    /// <summary>Where the add-in runs the CLI from: <c>ClaudeService.ClaudePath</c>.</summary>
    public static string CliPath => Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.UserProfile), ".local", "bin", "claude.exe");

    /// <summary>
    /// Compiles the stand-in to <see cref="CliPath"/> and tells it its answers. Throws, having written
    /// nothing, on a machine that is not a test machine or where a real CLI is installed.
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
            File.Delete(Path.Combine(directory, PromptLogFileName));
            File.Delete(Path.Combine(directory, CallLogFileName));
            File.Delete(Path.Combine(directory, BehaviourFileName));
            standIn.ForgetReleases();

            string source = Source
                .Replace("%SIGNATURE%", SignatureAnswerFileName, StringComparison.Ordinal)
                .Replace("%BODY%", BodyAnswerFileName, StringComparison.Ordinal)
                .Replace("%LOG%", PromptLogFileName, StringComparison.Ordinal)
                .Replace("%SEPARATOR%", PromptSeparator, StringComparison.Ordinal)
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
            SelfCheck(directory);
            return standIn;
        }
        catch
        {
            standIn.Dispose();
            throw;
        }
    }

    /// <summary>
    /// What the stand-in answers a signature request with from now on. It reads the answer as each request
    /// comes, so a stand-in process that is already running answers it too.
    /// </summary>
    public void AnswerSignaturesWith(string signatureName) =>
        File.WriteAllText(Path.Combine(_directory, SignatureAnswerFileName), signatureName, new UTF8Encoding(false));

    /// <summary>What the stand-in answers any other request with from now on.</summary>
    public void AnswerBodiesWith(string body) =>
        File.WriteAllText(Path.Combine(_directory, BodyAnswerFileName), body, new UTF8Encoding(false));

    /// <summary>
    /// Lets the call that is held now (<see cref="StandInBehaviour.Holding"/>) answer with <paramref name="body"/>. Asked
    /// for once its prompt is in <see cref="Prompts"/>: by then the call has its number.
    /// </summary>
    public void Release(string body)
    {
        AnswerBodiesWith(body);
        File.WriteAllText(Path.Combine(_directory, ReleaseFilePrefix + Calls().Count), "", new UTF8Encoding(false));
    }

    private void ForgetReleases()
    {
        foreach (string file in Directory.GetFiles(_directory, ReleaseFilePrefix + "*"))
        {
            File.Delete(file);
        }
    }

    /// <summary>What the stand-in does with every request from now on but one for a signature.</summary>
    public void Behave(StandInBehaviour behaviour) =>
        File.WriteAllText(Path.Combine(_directory, BehaviourFileName), behaviour.ToString(), new UTF8Encoding(false));

    /// <summary>The folder and the arguments of every request, oldest first, as the stand-in itself was given them.</summary>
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

    /// <summary>Every prompt the stand-in was sent, oldest first.</summary>
    public IReadOnlyList<string> Prompts()
    {
        string log = Path.Combine(_directory, PromptLogFileName);
        if (!File.Exists(log))
        {
            return Array.Empty<string>();
        }

        string text;
        using (FileStream stream = new FileStream(log, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
        using (StreamReader reader = new StreamReader(stream, Encoding.UTF8))
        {
            text = reader.ReadToEnd();
        }

        return text.Split(PromptSeparator, StringSplitOptions.RemoveEmptyEntries)
            .Select(p => p.Trim())
            .Where(p => p.Length > 0)
            .ToList();
    }

    /// <summary>
    /// How many stand-in processes are running now - each a Claude Code process the add-in started. Each
    /// ends once it has answered, so with no request in flight it is 0 (224 (a): until 2026-11-30 the add-in
    /// started one more after every request, ahead of the next, and the stand-in, which waits on stdin for
    /// good where Claude Code sends the bare prompt after a few seconds, kept it running).
    /// </summary>
    public int RunningCount()
    {
        int count = 0;
        ForEachRunning(_ => count++);
        return count;
    }

    /// <summary>
    /// Ends every stand-in process still running and removes what <see cref="Install"/> wrote, the folder too
    /// when it made it.
    /// </summary>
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
                foreach (string name in new[] { "claude.exe", SignatureAnswerFileName, BodyAnswerFileName, PromptLogFileName, CallLogFileName, BehaviourFileName, "outlookai-claude-standin.cs", MarkerFileName })
                {
                    File.Delete(Path.Combine(_directory, name));
                }

                if (Directory.Exists(_directory))
                {
                    ForgetReleases();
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
    /// Runs the stand-in once, the way the add-in does - a prompt on stdin, the CLI's JSON on stdout - and
    /// throws unless it answered: a stand-in that does not start, or that something on the machine removed,
    /// would otherwise show only as the pane's "not found" two minutes later. Its prompt is taken out of the
    /// log again, so the test reads only the pane's.
    /// </summary>
    private static void SelfCheck(string directory)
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
            process.StandardInput.Write("stand-in self-check");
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

        File.Delete(Path.Combine(directory, PromptLogFileName));
        File.Delete(Path.Combine(directory, CallLogFileName));
    }

    /// <summary>Whether the stand-in is still where the add-in runs it.</summary>
    public static bool IsInPlace => File.Exists(CliPath);

    /// <summary>Runs <paramref name="act"/> on each running process of the stand-in; one that is gone or unreadable is passed over.</summary>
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

/// <summary>What the <see cref="ClaudeCliStandIn"/> does with a request.</summary>
internal enum StandInBehaviour
{
    /// <summary>Answers it.</summary>
    Answering,

    /// <summary>Says once that it is thinking, starts a second process and then says nothing more for 20 minutes.</summary>
    Silent,

    /// <summary>Says that it failed, as Claude Code does, and exits with 1.</summary>
    Failing,

    /// <summary>Answers it when the test says so (<see cref="ClaudeCliStandIn.Release"/>), or after 20 minutes.</summary>
    Holding,
}
