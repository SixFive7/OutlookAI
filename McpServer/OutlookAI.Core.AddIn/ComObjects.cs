// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// How OutlookAI lets go of a COM object, reads a value Outlook may refuse, and tells a failed call from an Outlook that
    /// went away and from a bug.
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
        /// Whether a call to Outlook failed, for a path that can do without it. A late-bound call does not always fail with a
        /// COMException: the dynamic binder makes E_INVALIDARG an ArgumentException, E_POINTER an ArgumentNullException, and a
        /// name the object does not have a RuntimeBinderException.
        /// </summary>
        public static bool IsCallFailure(Exception ex)
        {
            // MissingMemberException: the binder could not ask for the name at all ("Could not get dispatch ID for X"), as when
            // Outlook exits in the middle of the call (0x800706BA). InvalidComObjectException: a reference that was let go of
            // when Outlook ended, used in flight. UnauthorizedAccessException: what .NET makes of E_ACCESSDENIED, a mail or
            // folder the profile may not write.
            return ex is COMException
                || ex is ArgumentException
                || ex is InvalidCastException
                || ex is MissingMemberException
                || ex is InvalidComObjectException
                || ex is UnauthorizedAccessException
                || ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException;
        }

        /// <summary>
        /// Whether Outlook went away under a call: it exited, or is exiting. The references that were let go of when it ended
        /// count too.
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
        /// Whether Outlook refused this one call and is still there: a store or a folder that does not open, a property that
        /// does not read. Whoever reads on names what it passed over, or leaves it unknown. An Outlook that went away is no
        /// refusal, so that half of what is being read is never taken for the whole. Nor is a
        /// <see cref="MissingMemberException"/>, which says that the question did not get through (<see cref="IsCallFailure"/>).
        /// </summary>
        public static bool IsRefusal(Exception ex)
        {
            return IsCallFailure(ex) && !IsDisconnect(ex) && ex is not MissingMemberException;
        }

        /// <summary>
        /// Whether Outlook was too busy for this call, as it is while it shows a window that waits for an answer. The call was
        /// not looked at, so it says nothing about what was asked for.
        /// </summary>
        public static bool IsBusy(Exception ex)
        {
            const int CallRejected = unchecked((int)0x80010001); // RPC_E_CALL_REJECTED
            const int RetryLater = unchecked((int)0x8001010A); // RPC_E_SERVERCALL_RETRYLATER
            return ex is COMException com && (com.HResult == CallRejected || com.HResult == RetryLater);
        }

        /// <summary>
        /// Reads one value Outlook may refuse, and says whether it gave it: one field that does not read does not cost the rest
        /// of a mail. An Outlook that went away or is too busy to answer stays an error, and is never a mail without values
        /// (<see cref="IsRefusal"/>, <see cref="IsBusy"/>).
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
            catch (Exception ex) when (IsRefusal(ex) && !IsBusy(ex))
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

        /// <summary>How many there are in one of Outlook's lists; null when it refuses the list or its count.</summary>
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
        /// A property of a store, a folder, an item or an attachment by its MAPI name. Fails as Outlook does, also for one the
        /// object does not have.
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

        /// <summary>Writes such a property. Fails as Outlook does.</summary>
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
        /// The pointer that identifies a COM object, its IUnknown: the same for every reference to one object, also through
        /// another interface. It is already released when it is returned: a value to compare, never one to call through, and
        /// it identifies the object only while a reference keeps the object alive. Zero for null and when there is none.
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
        /// The HRESULT in what <see cref="DescribeFailure"/> wrote, also inside a longer message: 0x80040111 for
        /// <c>COMException 0x80040111</c>. Null when it names none.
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
