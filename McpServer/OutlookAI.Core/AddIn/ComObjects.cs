// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The one way OutlookAI.Core and the add-in let go of a COM reference and tell a failed COM call
    /// from a bug (the code-sharing refactor's stage S4, survey group A05). Until then the add-in kept
    /// its own release, which skipped the <see cref="Marshal.IsComObject"/> test, and OutlookComSession
    /// kept the rest; OutlookComSession's members of the same names forward here.
    /// </summary>
    public static class ComObjects
    {
        /// <summary>What <see cref="DescribeFailure"/> writes before a COMException's eight hexadecimal digits.</summary>
        private const string FailureHResultPrefix = "COMException 0x";

        /// <summary>Releases a COM reference; null and objects that are not COM objects are left alone.</summary>
        public static void Release(object? comObject)
        {
            if (comObject != null && Marshal.IsComObject(comObject))
            {
                Marshal.ReleaseComObject(comObject);
            }
        }

        /// <summary>
        /// Late-bound COM failures do not always surface as COMException: the dynamic
        /// binder maps E_INVALIDARG to ArgumentException, E_POINTER to
        /// ArgumentNullException, and binding problems to RuntimeBinderException. Optional
        /// COM paths must treat all of these as "that call did not work here". Every
        /// caller with an optional COM path (Phase 2 fact 2) uses this same test.
        /// </summary>
        public static bool IsCallFailure(Exception ex)
        {
            // MissingMemberException: the dynamic COM binder's shape for a failed
            // GetIDsOfNames ("Could not get dispatch ID for X") - live-observed with
            // 0x800706BA (RPC_S_SERVER_UNAVAILABLE) when Outlook exited mid-call
            // (soak, 2026-07-24). InvalidComObjectException: a detached RCW - what a
            // released-by-the-exit-watcher reference throws when used mid-flight
            // (ComGateway already treats it as a disconnect shape).
            // UnauthorizedAccessException: what .NET makes of E_ACCESSDENIED, a mail or folder the
            // profile may not write (measured on a test guest, 2026-09-27).
            return ex is COMException
                || ex is ArgumentException
                || ex is InvalidCastException
                || ex is MissingMemberException
                || ex is InvalidComObjectException
                || ex is UnauthorizedAccessException
                || ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException;
        }

        /// <summary>
        /// Whether Outlook went away under a call: it exited, or is exiting, under a live reference. The references that were
        /// let go of when it ended are among it.
        /// </summary>
        public static bool IsDisconnect(Exception ex)
        {
            return ex is InvalidComObjectException || ex is ObjectDisposedException
                || (ex is COMException com && IsDisconnectHResult(com.HResult));
        }

        /// <summary>Whether this is what a call into an Outlook that went away answers (<see cref="IsDisconnect"/>).</summary>
        public static bool IsDisconnectHResult(int hresult)
        {
            const int RpcDisconnected = unchecked((int)0x80010108); // RPC_E_DISCONNECTED
            const int RpcServerUnavailable = unchecked((int)0x800706BA); // HRESULT_FROM_WIN32(RPC_S_SERVER_UNAVAILABLE)
            const int RpcCallFailed = unchecked((int)0x800706BE); // RPC_S_CALL_FAILED
            const int RpcServerDied = unchecked((int)0x80010007); // RPC_E_SERVER_DIED
            const int RpcServerDiedDne = unchecked((int)0x80010012); // RPC_E_SERVER_DIED_DNE
            return hresult == RpcDisconnected
                || hresult == RpcServerUnavailable
                || hresult == RpcCallFailed
                || hresult == RpcServerDied
                || hresult == RpcServerDiedDne;
        }

        /// <summary>
        /// Whether Outlook refused this one call and is still there: a store or a folder that does not open, a property that does
        /// not read. Whoever reads on past it names what it passed over, or leaves it unknown. An Outlook that went away is no
        /// refusal: it leaves whatever is being read, so that half of it is never taken for the whole, and the gateway sees it. The
        /// dynamic binder's <see cref="MissingMemberException"/> is one too: a name the object does not have comes as another
        /// exception, and this one when the question itself did not get through (<see cref="IsCallFailure"/>).
        /// </summary>
        public static bool IsRefusal(Exception ex)
        {
            return IsCallFailure(ex) && !IsDisconnect(ex) && ex is not MissingMemberException;
        }

        /// <summary>
        /// Reads one value Outlook may refuse, and says whether it gave it. Every reader that passes over a failed call goes through
        /// here, so that one field that does not read never costs the rest of a mail, and an Outlook that went away is an error and
        /// never a mail without values (<see cref="IsRefusal"/>).
        /// </summary>
        public static bool TryRead<T>(Func<T> read, out T value)
        {
            if (read == null)
            {
                throw new ArgumentNullException(nameof(read));
            }

            try
            {
                value = read();
                return true;
            }
            catch (Exception ex) when (IsRefusal(ex))
            {
                value = default!;
                return false;
            }
        }

        /// <summary>A text; null when Outlook refuses it.</summary>
        public static string? TryGetString(Func<string?> read) => TryRead(read, out string? text) ? text : null;

        /// <summary>A number, a moment or a yes or no; null when Outlook refuses it.</summary>
        public static T? TryGetValue<T>(Func<T> read)
            where T : struct
        {
            return TryRead(read, out T value) ? value : (T?)null;
        }

        /// <summary>How many there are in one of Outlook's lists, which is given back; null when it refuses the list or its count.</summary>
        public static int? TryCount(Func<object?> list)
        {
            object? all = null;
            try
            {
                return TryGetValue(() => (int)((dynamic)(all = list())!).Count);
            }
            finally
            {
                Release(all);
            }
        }

        /// <summary>
        /// A property of a store, a folder, an item or an attachment by its MAPI name. Fails as Outlook does, also for one the object
        /// does not have (<see cref="TryRead"/>).
        /// </summary>
        public static object? GetProperty(object owner, string schemaName)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)owner).PropertyAccessor;
                return ((dynamic)accessor!).GetProperty(schemaName);
            }
            finally
            {
                Release(accessor);
            }
        }

        /// <summary>Writes one, which fails as Outlook does.</summary>
        public static void SetProperty(object owner, string schemaName, object value)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)owner).PropertyAccessor;
                ((dynamic)accessor!).SetProperty(schemaName, value);
            }
            finally
            {
                Release(accessor);
            }
        }

        /// <summary>
        /// The pointer that identifies a COM object: its IUnknown. Two references to one object - two
        /// runtime callable wrappers, or one object reached through two interfaces - give the same pointer,
        /// which makes it the only sound COM identity test. The pointer is released before it is returned:
        /// it is a value to compare, never one to call through, and it identifies the object only while a
        /// reference keeps the object alive. Zero for null and when the object cannot give one.
        /// </summary>
        public static IntPtr IdentityOf(object? comObject)
        {
            if (comObject == null)
            {
                return IntPtr.Zero;
            }

            IntPtr p = IntPtr.Zero;
            try
            {
                p = Marshal.GetIUnknownForObject(comObject);
                return p;
            }
            catch (Exception)
            {
                return IntPtr.Zero;
            }
            finally
            {
                if (p != IntPtr.Zero)
                {
                    _ = Marshal.Release(p);
                }
            }
        }

        /// <summary>Whether two references are to one COM object, by <see cref="IdentityOf"/>.</summary>
        public static bool SameObject(object? a, object? b)
        {
            if (ReferenceEquals(a, b))
            {
                return true;
            }

            if (a == null || b == null)
            {
                return false;
            }

            IntPtr identity = IdentityOf(a);
            return identity != IntPtr.Zero && identity == IdentityOf(b);
        }

        /// <summary>A failed call in a few words: the HRESULT of a COMException, the exception's type otherwise.</summary>
        public static string DescribeFailure(Exception ex)
        {
            return ex is COMException com
                ? string.Format(CultureInfo.InvariantCulture, FailureHResultPrefix + "{0:X8}", com.HResult)
                : ex.GetType().Name;
        }

        /// <summary>
        /// The HRESULT a failure <see cref="DescribeFailure"/> wrote carries - <c>COMException 0x80040111</c> carries
        /// 0x80040111, also inside a longer message - or null when it names none. The one reader of that token: what a
        /// store that would not open answered, and whether a draft failed because Outlook went away, are both read here.
        /// </summary>
        public static int? HResultOf(string? failure)
        {
            int at = failure == null ? -1 : failure.IndexOf(FailureHResultPrefix, StringComparison.Ordinal);
            if (at < 0 || failure!.Length < at + FailureHResultPrefix.Length + 8)
            {
                return null;
            }

            return uint.TryParse(
                    failure.Substring(at + FailureHResultPrefix.Length, 8), NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out uint value)
                ? unchecked((int)value)
                : null;
        }
    }
}
