// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Has Outlook refuse every move out of one folder for as long as this stands, by a cancel to the folder's own event
/// <c>BeforeItemMove</c>, which is how an add-in keeps a mail where it is. It changes nothing itself. A test can also have it
/// do something just before each move, and let the move go on.
/// </summary>
internal sealed class MovesRefused : IDisposable
{
    private readonly PumpedStaRunner _runner = new("MovesRefused.Sta");
    private readonly MovesRefusedSink _sink = new();
    private readonly List<object> _held = new();
    private OutlookQuitSinkRegistration? _registration;

    /// <summary>Stands on the folder with this EntryID, in the store with this StoreID.</summary>
    /// <param name="folderEntryId">The folder's EntryID.</param>
    /// <param name="storeId">The StoreID of its store.</param>
    /// <param name="refuses">Asked before each move, with the Outlook session of this object's own thread; null refuses every one.</param>
    public MovesRefused(string folderEntryId, string storeId, Func<object, bool>? refuses = null)
    {
        try
        {
            _runner.Run(() =>
            {
                dynamic app = Hold(LiveOutlookTestMailer.CreateOutlookApplication());
                dynamic session = Hold(app.GetNamespace("MAPI"));
                _sink.Refuses = refuses == null ? () => true : () => refuses((object)session);
                object folder = Hold(session.GetFolderFromID(folderEntryId, storeId));
                Guid events = typeof(IOutlookFolderEventsSink).GUID;
                ((IConnectionPointContainer)folder).FindConnectionPoint(ref events, out IConnectionPoint? point);
                point!.Advise(_sink, out int cookie);
                _registration = new OutlookQuitSinkRegistration(point, cookie);
            });
        }
        catch
        {
            Dispose();
            throw;
        }
    }

    /// <summary>How many moves it refused.</summary>
    public int Times => Volatile.Read(ref _sink.Refused);

    public void Dispose()
    {
        _runner.Run(() =>
        {
            _registration?.Unadvise();
            _held.Reverse();
            _held.ForEach(o => Marshal.ReleaseComObject(o));
            _held.Clear();
        });
        _runner.Dispose();
    }

    private object Hold(object com)
    {
        _held.Add(com);
        return com;
    }
}

/// <summary>Outlook's <c>MAPIFolderEvents_12</c>, with the one event that <see cref="MovesRefused"/> answers.</summary>
[ComImport]
[Guid("000630F7-0000-0000-C000-000000000046")]
[InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
public interface IOutlookFolderEventsSink
{
    [DispId(64425)]
    void BeforeItemMove([MarshalAs(UnmanagedType.IDispatch)] object item, [MarshalAs(UnmanagedType.IDispatch)] object? moveTo, ref bool cancel);
}

/// <summary>What <see cref="MovesRefused"/> hands Outlook. A public type of its own, or COM does not get to see it.</summary>
[ComVisible(true)]
[ClassInterface(ClassInterfaceType.None)]
public sealed class MovesRefusedSink : IOutlookFolderEventsSink
{
    internal int Refused;

    internal Func<bool> Refuses { get; set; } = () => true;

    public void BeforeItemMove(object item, object? moveTo, ref bool cancel)
    {
        if (Refuses())
        {
            cancel = true;
            _ = Interlocked.Increment(ref Refused);
        }
    }
}
