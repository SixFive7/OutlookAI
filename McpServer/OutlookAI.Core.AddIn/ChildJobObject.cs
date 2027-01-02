// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.ComponentModel;
using System.Diagnostics;
using System.Runtime.InteropServices;
using System.Threading;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A Windows job that ends every process in it when its last handle closes: the mail server's Outlook process goes with
    /// the server, and a pane request's Claude Code with Outlook. A killed or crashed parent runs no cleanup of its own,
    /// so Windows has to do it.
    /// <para>
    /// Without a job - Windows refuses one under a job with other limits, or with a restricted token - everything works,
    /// and only the parent's own clean-up and the child's own check on its parent are left.
    /// </para>
    /// </summary>
    public sealed class ChildJobObject : IDisposable
    {
        private IntPtr _handle;
        private bool _disposed;

        private ChildJobObject(IntPtr handle)
        {
            _handle = handle;
        }

        /// <summary>Whether there is a job behind this instance.</summary>
        public bool IsActive => _handle != IntPtr.Zero;

        /// <summary>A job, or an instance that does nothing when Windows refuses one. Never throws.</summary>
        public static ChildJobObject CreateOrInert()
        {
            try
            {
                IntPtr handle = NativeMethods.CreateJobObject(IntPtr.Zero, null);
                if (handle == IntPtr.Zero)
                {
                    return new ChildJobObject(IntPtr.Zero);
                }

                if (!SetLimit(handle, NativeMethods.JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE))
                {
                    _ = NativeMethods.CloseHandle(handle);
                    return new ChildJobObject(IntPtr.Zero);
                }

                return new ChildJobObject(handle);
            }
            catch (Exception)
            {
                // Losing the job must not keep the server from working.
                return new ChildJobObject(IntPtr.Zero);
            }
        }

        /// <summary>Puts <paramref name="process"/> in the job. False when it could not, which stops nobody.</summary>
        public bool TryAssign(Process process)
        {
            if (process == null)
                throw new ArgumentNullException(nameof(process));

            if (!IsActive)
            {
                return false;
            }

            try
            {
                return NativeMethods.AssignProcessToJobObject(_handle, process.Handle);
            }
            catch (Win32Exception)
            {
                return false;
            }
            catch (InvalidOperationException)
            {
                // The process ended before it was put in.
                return false;
            }
        }

        /// <summary>Ends every process in the job now. False when there is no job or Windows refused.</summary>
        public bool End()
        {
            return IsActive && NativeMethods.TerminateJobObject(_handle, 1);
        }

        /// <summary>
        /// Takes the kill-on-close limit off, so that what is still in the job outlives this instance: a pane request that
        /// answered leaves what a person's own hook started alone.
        /// </summary>
        public void LetGo()
        {
            if (IsActive)
                _ = SetLimit(_handle, 0);
        }

        private static bool SetLimit(IntPtr handle, uint limitFlags)
        {
            NativeMethods.JOBOBJECT_EXTENDED_LIMIT_INFORMATION info = default;
            info.BasicLimitInformation.LimitFlags = limitFlags;

            int length = Marshal.SizeOf<NativeMethods.JOBOBJECT_EXTENDED_LIMIT_INFORMATION>();
            IntPtr buffer = Marshal.AllocHGlobal(length);
            try
            {
                Marshal.StructureToPtr(info, buffer, fDeleteOld: false);
                return NativeMethods.SetInformationJobObject(
                    handle, NativeMethods.JobObjectExtendedLimitInformation, buffer, (uint)length);
            }
            finally
            {
                Marshal.FreeHGlobal(buffer);
            }
        }

        public void Dispose()
        {
            if (_disposed)
            {
                return;
            }

            _disposed = true;
            IntPtr handle = Interlocked.Exchange(ref _handle, IntPtr.Zero);
            if (handle != IntPtr.Zero)
            {
                _ = NativeMethods.CloseHandle(handle);
            }
        }

        private static class NativeMethods
        {
            internal const uint JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x00002000;
            internal const int JobObjectExtendedLimitInformation = 9;

            [StructLayout(LayoutKind.Sequential)]
            internal struct JOBOBJECT_BASIC_LIMIT_INFORMATION
            {
                public long PerProcessUserTimeLimit;
                public long PerJobUserTimeLimit;
                public uint LimitFlags;
                public nuint MinimumWorkingSetSize;
                public nuint MaximumWorkingSetSize;
                public uint ActiveProcessLimit;
                public nuint Affinity;
                public uint PriorityClass;
                public uint SchedulingClass;
            }

            [StructLayout(LayoutKind.Sequential)]
            internal struct IO_COUNTERS
            {
                public ulong ReadOperationCount;
                public ulong WriteOperationCount;
                public ulong OtherOperationCount;
                public ulong ReadTransferCount;
                public ulong WriteTransferCount;
                public ulong OtherTransferCount;
            }

            [StructLayout(LayoutKind.Sequential)]
            internal struct JOBOBJECT_EXTENDED_LIMIT_INFORMATION
            {
                public JOBOBJECT_BASIC_LIMIT_INFORMATION BasicLimitInformation;
                public IO_COUNTERS IoInfo;
                public nuint ProcessMemoryLimit;
                public nuint JobMemoryLimit;
                public nuint PeakProcessMemoryUsed;
                public nuint PeakJobMemoryUsed;
            }

            [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
            internal static extern IntPtr CreateJobObject(IntPtr lpJobAttributes, string? lpName);

            [DllImport("kernel32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool SetInformationJobObject(
                IntPtr hJob, int jobObjectInformationClass, IntPtr lpJobObjectInformation, uint cbJobObjectInformationLength);

            [DllImport("kernel32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool AssignProcessToJobObject(IntPtr hJob, IntPtr hProcess);

            [DllImport("kernel32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool TerminateJobObject(IntPtr hJob, uint uExitCode);

            [DllImport("kernel32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool CloseHandle(IntPtr hObject);
        }
    }
}
