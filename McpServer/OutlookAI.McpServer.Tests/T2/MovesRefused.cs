using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Has Outlook refuse every move out of one folder for as long as this stands, by a cancel to the folder's own event
/// <c>BeforeItemMove</c>, which is how an add-in keeps a mail where it is. It changes nothing itself.
/// </summary>
internal sealed class MovesRefused : IDisposable
{
    private readonly PumpedStaRunner _runner = new("MovesRefused.Sta");
    private readonly Sink _sink = new();
    private readonly List<object> _held = new();
    private OutlookQuitSinkRegistration? _registration;

    /// <summary>Stands on the folder with this EntryID, in the store with this StoreID.</summary>
    public MovesRefused(string folderEntryId, string storeId)
    {
        try
        {
            _runner.Run(() =>
            {
                dynamic app = Hold(LiveOutlookTestMailer.CreateOutlookApplication());
                dynamic session = Hold(app.GetNamespace("MAPI"));
                object folder = Hold(session.GetFolderFromID(folderEntryId, storeId));
                Guid events = typeof(IFolderEvents).GUID;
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

    /// <summary>Outlook's <c>MAPIFolderEvents_12</c>, with the one event that is answered here.</summary>
    [ComImport]
    [Guid("000630F7-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IFolderEvents
    {
        [DispId(64425)]
        void BeforeItemMove([MarshalAs(UnmanagedType.IDispatch)] object item, [MarshalAs(UnmanagedType.IDispatch)] object? moveTo, ref bool cancel);
    }

    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class Sink : IFolderEvents
    {
        internal int Refused;

        public void BeforeItemMove(object item, object? moveTo, ref bool cancel)
        {
            cancel = true;
            _ = Interlocked.Increment(ref Refused);
        }
    }
}
