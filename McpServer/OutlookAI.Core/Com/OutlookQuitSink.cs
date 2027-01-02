// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Hears that Outlook quits, so that a session lets go of it: Outlook's process does not end while a program holds its
    /// objects. Advised on the pumped STA, because events arrive as window messages.
    /// <para>
    /// Outlook raises the event when a person closes its last window. It raises none when another program calls
    /// <c>Application.Quit</c> while this one is connected; then the end of the process, which
    /// <see cref="OutlookComSession"/> watches as well, or the supervisor's look at a closing Outlook is the signal. Every
    /// other event resolves to DISP_E_MEMBERNOTFOUND, which COM event sources ignore.
    /// </para>
    /// </summary>
    [ComVisible(true)]
    [ClassInterface(ClassInterfaceType.None)]
    public sealed class OutlookQuitSink : IOutlookApplicationEventsSink
    {
        private readonly Action _onQuit;

        /// <summary>
        /// Creates the sink; <paramref name="onQuit"/> runs on the thread pool, because Outlook waits for the handler to
        /// return.
        /// </summary>
        public OutlookQuitSink(Action onQuit)
        {
            _onQuit = onQuit ?? throw new ArgumentNullException(nameof(onQuit));
        }

        /// <summary>Outlook's Quit event.</summary>
        public void Quit()
        {
            System.Threading.ThreadPool.QueueUserWorkItem(_ => _onQuit());
        }

        /// <summary>
        /// Advises <paramref name="sink"/> on <paramref name="application"/>'s event connection point, trying the source
        /// interfaces of each Outlook version, newest first; the id of Quit is the same in all of them. Returns null when
        /// there is no connection point: then only the end of the process tells.
        /// </summary>
        public static OutlookQuitSinkRegistration? TryAdvise(object application, OutlookQuitSink sink)
        {
            if (application == null || sink == null || !(application is IConnectionPointContainer container))
            {
                return null;
            }

            foreach (Guid sourceIid in new[]
            {
                new Guid("0006302C-0000-0000-C000-000000000046"), // ApplicationEvents_11 (Outlook 2003+)
                new Guid("0006300E-0000-0000-C000-000000000046"), // ApplicationEvents_10
                new Guid("0006304E-0000-0000-C000-000000000046"), // ApplicationEvents
            })
            {
                IConnectionPoint? point = null;
                try
                {
                    Guid iid = sourceIid;
                    container.FindConnectionPoint(ref iid, out point);
                    if (point == null)
                    {
                        continue;
                    }

                    point.Advise(sink, out int cookie);
                    return new OutlookQuitSinkRegistration(point, cookie);
                }
                catch (Exception ex) when (!(ex is OutOfMemoryException))
                {
                    if (point != null && Marshal.IsComObject(point))
                    {
                        Marshal.ReleaseComObject(point);
                    }
                }
            }

            return null;
        }
    }

    /// <summary>
    /// Outlook's Application events, with Quit alone: the runtime maps incoming calls by their <c>DispId</c>, so the others
    /// need no declaration.
    /// </summary>
    [ComImport]
    [Guid("0006302C-0000-0000-C000-000000000046")]
    [InterfaceType(ComInterfaceType.InterfaceIsIDispatch)]
    public interface IOutlookApplicationEventsSink
    {
        /// <summary>Fires when Outlook begins shutting down.</summary>
        [DispId(61447)]
        void Quit();
    }

    /// <summary>What an advised sink has to give back. Outlook may be gone by then.</summary>
    public sealed class OutlookQuitSinkRegistration
    {
        private IConnectionPoint? _point;
        private readonly int _cookie;

        internal OutlookQuitSinkRegistration(IConnectionPoint point, int cookie)
        {
            _point = point;
            _cookie = cookie;
        }

        /// <summary>Takes the sink back and releases the connection point.</summary>
        public void Unadvise()
        {
            IConnectionPoint? point = _point;
            _point = null;
            if (point == null)
            {
                return;
            }

            try
            {
                point.Unadvise(_cookie);
            }
            catch (Exception ex) when (!(ex is OutOfMemoryException))
            {
                // Outlook is gone already: there is nothing to take back.
            }
            finally
            {
                if (Marshal.IsComObject(point))
                {
                    Marshal.ReleaseComObject(point);
                }
            }
        }
    }
}
