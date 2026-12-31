// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Diagnostics;
using System.Globalization;
using System.Runtime.InteropServices;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A process, told apart from a later one that reuses its id by its start time (UTC ticks). The start time is the
    /// kernel's creation time, read as UTC (<c>GetProcessTimes</c>): <see cref="Process.StartTime"/> converts it to the
    /// machine's local time, and back would read the machine's time zone, which nothing here needs (Q144).
    /// </summary>
    public readonly struct ProcessStamp : IEquatable<ProcessStamp>
    {
        /// <summary>Creates the stamp.</summary>
        public ProcessStamp(int pid, long startedUtcTicks)
        {
            Pid = pid;
            StartedUtcTicks = startedUtcTicks;
        }

        /// <summary>The process id.</summary>
        public int Pid { get; }

        /// <summary>When the process started, as UTC ticks.</summary>
        public long StartedUtcTicks { get; }

        /// <summary>True for the default value, which names no process.</summary>
        public bool IsEmpty => Pid == 0 && StartedUtcTicks == 0;

        /// <summary>The stamp of <paramref name="process"/>, or null when its start time cannot be read.</summary>
        public static ProcessStamp? Of(Process process)
        {
            if (process == null)
            {
                return null;
            }

            int pid;
            try
            {
                pid = process.Id;
            }
            catch (InvalidOperationException)
            {
                return null;
            }

            long? created = CreationUtcTicks(pid);
            return created == null ? (ProcessStamp?)null : new ProcessStamp(pid, created.Value);
        }

        /// <summary>When the process with <paramref name="pid"/> was created, as UTC ticks; null when it cannot be read.</summary>
        internal static long? CreationUtcTicks(int pid)
        {
            IntPtr handle = NativeMethods.OpenProcess(NativeMethods.ProcessQueryLimitedInformation, false, pid);
            if (handle == IntPtr.Zero)
            {
                return null;
            }

            try
            {
                return NativeMethods.GetProcessTimes(handle, out long creation, out _, out _, out _) && creation > 0
                    ? DateTime.FromFileTimeUtc(creation).Ticks
                    : (long?)null;
            }
            finally
            {
                _ = Kernel32.CloseHandle(handle);
            }
        }

        private static readonly Lazy<ProcessStamp> ThisProcess = new Lazy<ProcessStamp>(() =>
        {
            using (Process self = Process.GetCurrentProcess())
            {
                return new ProcessStamp(self.Id, CreationUtcTicks(self.Id) ?? 0);
            }
        });

        /// <summary>The stamp of this process.</summary>
        public static ProcessStamp Current()
        {
            return ThisProcess.Value;
        }

        /// <summary>
        /// Whether the process this stamp names is still running: a process with its id that started at its time.
        /// A process this one may not read counts as running - nothing is ever closed on a guess.
        /// </summary>
        public static bool IsRunning(ProcessStamp stamp)
        {
            if (stamp.Pid <= 0)
            {
                return false;
            }

            IntPtr handle = NativeMethods.OpenProcess(
                NativeMethods.ProcessQueryLimitedInformation | NativeMethods.Synchronize, false, stamp.Pid);
            if (handle == IntPtr.Zero)
            {
                // No process with that id - or one this process may not open, which counts as running.
                return Marshal.GetLastWin32Error() == NativeMethods.ErrorAccessDenied;
            }

            try
            {
                if (stamp.StartedUtcTicks != 0
                    && NativeMethods.GetProcessTimes(handle, out long creation, out _, out _, out _)
                    && creation > 0
                    && DateTime.FromFileTimeUtc(creation).Ticks != stamp.StartedUtcTicks)
                {
                    // A later process that reuses the id.
                    return false;
                }

                return NativeMethods.WaitForSingleObject(handle, 0) == NativeMethods.WaitTimeout;
            }
            finally
            {
                _ = Kernel32.CloseHandle(handle);
            }
        }

        /// <inheritdoc />
        public bool Equals(ProcessStamp other)
        {
            return Pid == other.Pid && StartedUtcTicks == other.StartedUtcTicks;
        }

        /// <inheritdoc />
        public override bool Equals(object? obj)
        {
            return obj is ProcessStamp other && Equals(other);
        }

        /// <inheritdoc />
        public override int GetHashCode()
        {
            unchecked
            {
                return (Pid * 397) ^ StartedUtcTicks.GetHashCode();
            }
        }

        /// <summary>"pid@ticks" - the form the registry file writes.</summary>
        public override string ToString()
        {
            return Pid.ToString(CultureInfo.InvariantCulture) + "@" + StartedUtcTicks.ToString(CultureInfo.InvariantCulture);
        }

        /// <summary>Reads the "pid@ticks" form back; null when it is not one.</summary>
        public static ProcessStamp? TryParse(string? text)
        {
            if (string.IsNullOrEmpty(text))
            {
                return null;
            }

            int at = text!.IndexOf('@');
            if (at <= 0
                || !int.TryParse(text.Substring(0, at), NumberStyles.None, CultureInfo.InvariantCulture, out int pid)
                || !long.TryParse(text.Substring(at + 1), NumberStyles.None, CultureInfo.InvariantCulture, out long ticks)
                || pid <= 0)
            {
                return null;
            }

            return new ProcessStamp(pid, ticks);
        }

        /// <summary>Equality.</summary>
        public static bool operator ==(ProcessStamp left, ProcessStamp right)
        {
            return left.Equals(right);
        }

        /// <summary>Inequality.</summary>
        public static bool operator !=(ProcessStamp left, ProcessStamp right)
        {
            return !left.Equals(right);
        }

        private static class NativeMethods
        {
            internal const uint ProcessQueryLimitedInformation = 0x1000;
            internal const uint Synchronize = 0x00100000;
            internal const int ErrorAccessDenied = 5;
            internal const uint WaitTimeout = 0x102;

            [DllImport("kernel32.dll", SetLastError = true)]
            internal static extern IntPtr OpenProcess(uint desiredAccess, [MarshalAs(UnmanagedType.Bool)] bool inheritHandle, int processId);

            [DllImport("kernel32.dll", SetLastError = true)]
            [return: MarshalAs(UnmanagedType.Bool)]
            internal static extern bool GetProcessTimes(IntPtr process, out long creationTime, out long exitTime, out long kernelTime, out long userTime);

            [DllImport("kernel32.dll")]
            internal static extern uint WaitForSingleObject(IntPtr handle, uint milliseconds);
        }
    }
}
