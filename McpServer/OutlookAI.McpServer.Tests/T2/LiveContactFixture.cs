// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using OutlookAI.Core.Services;
using OutlookAI.McpServer.Tests.T1;
using Xunit;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Shared state of the contact tests (<see cref="LiveCollections.Contacts"/>): the settings, the count tripwire's baseline, the
/// marker every contact carries, a folder for the files and the product's service. Its end removes every contact, group, birthday
/// and folder of the run and fails when one is left, before the collection's own sweep looks.
/// </summary>
public sealed class LiveContactFixture : IDisposable
{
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
    }

    public LiveTestSettings Settings { get; }

    /// <summary>The marker in the name of everything the contact tests make.</summary>
    public string Marker { get; }

    /// <summary>The folder for pictures and other files.</summary>
    public string Files { get; }

    /// <summary>What the tests fill a contact with.</summary>
    internal LiveContactSamples Samples { get; }

    /// <summary>The product's own service, made on first use.</summary>
    public MailService Service => _service ??= LiveMailServices.CreateDefault();

    /// <summary>From here on the run may have made something, so its end cleans up.</summary>
    internal void Begin() => _used = true;

    public void Dispose()
    {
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
