// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Hears what a screen reader is told of a window, and of everything in it, from when it is made until <see cref="Heard"/>:
/// a program of its own (<see cref="HiddenWindowsPowerShell"/>) listens through UI Automation for the texts that say
/// themselves. A text is read as it stands when the word arrives, as a screen reader reads it, and can be there twice.
/// </summary>
internal sealed class ScreenReaderEar : IDisposable
{
    private const string Program = """
        $ErrorActionPreference = 'Stop'
        Add-Type -ReferencedAssemblies UIAutomationClient, UIAutomationTypes, WindowsBase -TypeDefinition @'
        using System; using System.Collections.Generic; using System.Diagnostics; using System.IO; using System.Threading; using System.Windows.Automation;
        public static class Ear
        {
            public static string[] Listen(long window, string up, string done)
            {
                List<string> heard = new List<string>();
                Stopwatch quiet = new Stopwatch();
                Thread listener = new Thread(delegate()
                {
                    AutomationElement element = AutomationElement.FromHandle(new IntPtr(window));
                    AutomationEventHandler hear = delegate(object sender, AutomationEventArgs e)
                    {
                        string said;
                        try { said = ((AutomationElement)sender).Current.Name; }
                        catch (Exception ex) { said = "(" + ex.GetType().Name + ")"; }
                        lock (heard) { heard.Add(said); quiet.Restart(); }
                    };
                    Automation.AddAutomationEventHandler(AutomationElementIdentifiers.LiveRegionChangedEvent, element, TreeScope.Subtree, hear);
                    File.WriteAllText(up, "");
                    while (!File.Exists(done)) Thread.Sleep(100);
                    lock (heard) quiet.Restart();
                    Stopwatch asked = Stopwatch.StartNew();
                    for (bool ended = false; !ended && asked.Elapsed < TimeSpan.FromSeconds(10); )
                    {
                        Thread.Sleep(100);
                        lock (heard) ended = quiet.Elapsed > TimeSpan.FromSeconds(1);
                    }
                    Automation.RemoveAllEventHandlers();
                });
                listener.SetApartmentState(ApartmentState.MTA);
                listener.Start();
                listener.Join();
                lock (heard) return heard.ToArray();
            }
        }
        '@
        [Ear]::Listen(WINDOW, 'SIGNAL.up', 'SIGNAL.done')
        """;

    private readonly string _signal = Path.Combine(Path.GetTempPath(), "outlookai-ear-" + Guid.NewGuid().ToString("N"));
    private readonly Task<(string Output, string Errors)?> _listening;

    /// <summary>Listens once this returns.</summary>
    internal ScreenReaderEar(IntPtr window)
    {
        string script = Program
            .Replace("WINDOW", window.ToInt64().ToString(System.Globalization.CultureInfo.InvariantCulture), StringComparison.Ordinal)
            .Replace("SIGNAL", _signal, StringComparison.Ordinal);
        _listening = Task.Run(() => HiddenWindowsPowerShell.Run(script, TimeSpan.FromMinutes(10)));
        if (!SpinWait.SpinUntil(() => File.Exists(_signal + ".up") || _listening.IsCompleted, TimeSpan.FromMinutes(2)) || _listening.IsCompleted)
        {
            Dispose();
            throw new InvalidOperationException("no screen reader's ear on the window: " + (_listening.IsCompleted ? _listening.Result?.Errors : "it did not come up in 2 minutes"));
        }
    }

    /// <summary>
    /// What was said so far, in order; it listens no more. The last word can be on its way, so the ear goes on until nothing came
    /// for a second, ten seconds at the most.
    /// </summary>
    internal IReadOnlyList<string> Heard()
    {
        File.WriteAllText(_signal + ".done", string.Empty);
        (string output, string errors) = _listening.Result ?? throw new InvalidOperationException("the screen reader's ear did not end");
        return errors.Trim().Length == 0
            ? output.Split('\n', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries)
            : throw new InvalidOperationException("the screen reader's ear failed: " + errors);
    }

    public void Dispose()
    {
        if (!_listening.IsCompleted)
        {
            File.WriteAllText(_signal + ".done", string.Empty);
            _ = _listening.Wait(TimeSpan.FromSeconds(30));
        }

        File.Delete(_signal + ".up");
        File.Delete(_signal + ".done");
    }
}
