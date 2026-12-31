// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Globalization;
using System.Text.Encodings.Web;
using System.Text.Json;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;
using Xunit.Abstractions;
using Xunit.Sdk;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the contact tests (<see cref="LiveCollections.Contacts"/>): the settings, the count tripwire's baseline, the
/// marker every contact carries, a folder for the files, the product's service, and the results. Its end removes every contact,
/// group, birthday and folder of the run and fails when one is left, before the collection's own sweep looks.
/// </summary>
public sealed class LiveContactFixture : IDisposable
{
    /// <summary>What every result line starts with: one JSON object a line, in console.txt and in the TRX file.</summary>
    internal const string LinePrefix = "CONTACT-MEASURE ";

    /// <summary>The line a measurement writes when the run did not select the contacts alone.</summary>
    internal const string NotRunLine =
        "NOT RUN: the contact measurement runs only in a run that selects the contact tests alone, for example "
        + "Invoke-LiveTierOnGuest.ps1 -FilterSuffix '&FullyQualifiedName~LiveContactMeasurementTests'.";

    private readonly JsonSerializerOptions _readable;
    private ITestOutputHelper? _output;
    private MailService? _service;
    private bool _used;

    public LiveContactFixture()
    {
        Settings = LiveTestSettings.Load();
        LiveStoreCountTripwire.EnsureBaseline(Settings);
        Marker = LiveRunMarker.ForFixture("ct");
        Files = Path.Combine(Path.GetTempPath(), "OutlookAI-contacts-" + Marker);
        Directory.CreateDirectory(Files);
        Samples = new LiveContactSamples(Files);

        // Made here, not in a static field: that would run before the settings above have refused a machine that may not write.
        _readable = new JsonSerializerOptions { Encoder = JavaScriptEncoder.UnsafeRelaxedJsonEscaping };
    }

    public LiveTestSettings Settings { get; }

    /// <summary>The marker in the name of everything the contact tests make.</summary>
    public string Marker { get; }

    /// <summary>The folder for pictures and .msg files.</summary>
    public string Files { get; }

    /// <summary>What the tests fill a contact with.</summary>
    internal LiveContactSamples Samples { get; }

    /// <summary>The product's own service, made on first use.</summary>
    public MailService Service => _service ??= LiveMailServices.CreateDefault();

    /// <summary>Binds this test's output: from here on the run may have made something, so its end cleans up.</summary>
    internal void Begin(ITestOutputHelper output)
    {
        _output = output ?? throw new ArgumentNullException(nameof(output));
        _used = true;
    }

    /// <summary>One result, on the console and in the test's own output.</summary>
    internal void Write(IReadOnlyDictionary<string, object?> seen)
    {
        string line = LinePrefix + JsonSerializer.Serialize(seen, _readable);
        Console.WriteLine(line);
        _output?.WriteLine(line);
    }

    public void Dispose()
    {
        _output = null;
        _service?.Dispose();
        try
        {
            if (_used)
            {
                int left = LiveContacts.RemoveAll(Settings, Marker);
                Console.WriteLine("contacts: " + left.ToString(CultureInfo.InvariantCulture) + " item(s) of this run left after the cleanup");
                Assert.True(left == 0, left + " contact(s), group(s) or birthday(s) of this run are still there after the cleanup.");
            }
        }
        finally
        {
            ScratchFiles.TryDeleteTree(Files);
            LiveStoreCountTripwire.CollectionFinished(LiveCollections.Contacts);
        }
    }
}

/// <summary>The contact tests, one after another in one Outlook.</summary>
[CollectionDefinition(LiveCollections.Contacts)]
public sealed class LiveContactCollection : ICollectionFixture<LiveContactFixture>
{
}

/// <summary>Runs a class's tests in the order of their names: the question that matters most comes first when a run is cut short.</summary>
public sealed class ByMethodName : ITestCaseOrderer
{
    /// <summary>This type's name, as <see cref="TestCaseOrdererAttribute"/> asks for it.</summary>
    public const string TypeName = "OutlookAI.McpServer.Tests.T2.ByMethodName";

    /// <summary>The name of its assembly.</summary>
    public const string AssemblyName = "OutlookAI.McpServer.Tests";

    /// <inheritdoc />
    public IEnumerable<TTestCase> OrderTestCases<TTestCase>(IEnumerable<TTestCase> testCases)
        where TTestCase : ITestCase
    {
        return testCases.OrderBy(c => c.TestMethod.Method.Name, StringComparer.Ordinal);
    }
}

/// <summary>
/// Watches Outlook's dialogs while a measurement runs. A dialog that waits for a person would hold a call until its time is up
/// and take the later questions with it, so one that stands for five seconds is written down and closed as its Cancel would.
/// </summary>
internal sealed class ContactDialogWatch : IDisposable
{
    private static readonly TimeSpan Patience = TimeSpan.FromSeconds(5);

    private readonly Action<string> _closed;
    private readonly CancellationTokenSource _stop = new();
    private readonly Thread _thread;

    internal ContactDialogWatch(Action<string> closed)
    {
        _closed = closed;
        _thread = new Thread(Watch) { IsBackground = true, Name = "Contacts.DialogWatch" };
        _thread.Start();
    }

    public void Dispose()
    {
        _stop.Cancel();
        _thread.Join(TimeSpan.FromSeconds(10));
    }

    private void Watch()
    {
        Stopwatch? standing = null;
        while (!_stop.Token.WaitHandle.WaitOne(TimeSpan.FromSeconds(1)))
        {
            string[] dialogs = Q149Native.DescribeVisibleOutlookWindows().Where(w => Q149Native.IsDialogClass(w.Split(' ')[0])).ToArray();
            if (dialogs.Length == 0)
            {
                standing = null;
                continue;
            }

            standing ??= Stopwatch.StartNew();
            if (standing.Elapsed >= Patience)
            {
                _closed(string.Join(" / ", dialogs));
                _ = Q149Native.CloseVisibleOutlookDialogs();
                standing = null;
            }
        }
    }
}
