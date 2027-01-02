// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Threading;
using Microsoft.Win32.SafeHandles;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Interop;

namespace OutlookAI.Core.Audit
{
    /// <summary>
    /// The audit log's file handle, opened through Windows itself, because what makes an append safe is an
    /// access right that .NET's <c>FileStream</c> does not ask for.
    /// <para>
    /// .NET opens a <c>FileMode.Append</c> stream with full write access, notes the end of the file as it
    /// opens it and writes there. Two writers whose opens overlap then write at the same place, and one
    /// line overwrites the other: without a lock, 5,883 of 6,000 lines survived a test with two processes.
    /// </para>
    /// <para>
    /// This asks for <c>FILE_APPEND_DATA</c> without <c>FILE_WRITE_DATA</c>. Windows then ignores the offset
    /// of every write on the handle and puts it at the end of the file as the write runs ("If only the
    /// FILE_APPEND_DATA and SYNCHRONIZE flags are set, the caller can write only to the end of file",
    /// CreateFileW). Adding <c>FILE_WRITE_DATA</c> would undo that; <c>FILE_READ_DATA</c> does not, and is
    /// there to see whether the last line was finished, and <c>FILE_READ_ATTRIBUTES</c> for the file's
    /// identity. The handle shares reading and writing but not deleting, so the file cannot be renamed in
    /// the middle of an append.
    /// </para>
    /// </summary>
    internal static class AuditLogFile
    {
        private const uint FileReadData = 0x0001;
        private const uint FileAppendData = 0x0004;
        private const uint FileReadAttributes = 0x0080;
        private const uint Synchronize = 0x00100000;
        private const uint FileShareRead = 0x00000001;
        private const uint FileShareWrite = 0x00000002;
        private const uint OpenAlways = 4;
        private const uint FileAttributeNormal = 0x00000080;
        private const uint FileFlagWriteThrough = 0x80000000;
        private const int FileIdInfoClass = 18;

        private const int ErrorFileNotFound = 2;
        private const int ErrorPathNotFound = 3;
        private const int ErrorAccessDenied = 5;
        private const int ErrorSharingViolation = 32;
        private const int ErrorLockViolation = 33;

        /// <summary>
        /// Opens (creating when absent) the log at <paramref name="path"/> for appending, the way every
        /// writer opens it. False with the Win32 error when it could not be opened.
        /// </summary>
        /// <param name="path">The log file.</param>
        /// <param name="writeThrough">
        /// <c>FILE_FLAG_WRITE_THROUGH</c>: a write returns once it is on the disk, not in the cache.
        /// </param>
        /// <param name="handle">The open handle, or null.</param>
        /// <param name="win32Error">0, or why the open failed.</param>
        internal static bool TryOpenForAppend(string path, bool writeThrough, out SafeFileHandle? handle, out int win32Error)
        {
            SafeFileHandle opened = Win32File.CreateFileW(
                Win32Path(path),
                FileAppendData | FileReadData | FileReadAttributes | Synchronize,
                FileShareRead | FileShareWrite,
                IntPtr.Zero,
                OpenAlways,
                FileAttributeNormal | (writeThrough ? FileFlagWriteThrough : 0u),
                IntPtr.Zero);
            if (opened.IsInvalid)
            {
                win32Error = Marshal.GetLastWin32Error();
                opened.Dispose();
                handle = null;
                return false;
            }

            win32Error = 0;
            handle = opened;
            return true;
        }

        /// <summary>Whether an open failed only because another handle is in the way, so that it can be tried again.</summary>
        internal static bool IsSharingViolation(int win32Error)
        {
            return win32Error == ErrorSharingViolation || win32Error == ErrorLockViolation;
        }

        /// <summary>
        /// The exception a <c>FileStream</c> throws for <paramref name="win32Error"/>: the callers catch those
        /// types, and <c>outlook_health</c> reports the name.
        /// </summary>
        internal static Exception ErrorFor(int win32Error, string path)
        {
            string message = new Win32Exception(win32Error).Message + " (" + path + ")";
            int hresult = unchecked((int)0x80070000 | (win32Error & 0xFFFF));
            switch (win32Error)
            {
                case ErrorAccessDenied:
                    return new UnauthorizedAccessException(message);
                case ErrorFileNotFound:
                    return new FileNotFoundException(message, path);
                case ErrorPathNotFound:
                    return new DirectoryNotFoundException(message);
                default:
                    return new IOException(message, hresult);
            }
        }

        /// <summary>
        /// True when the file is not empty and does not end with a line feed: a crash or a power cut left the
        /// last line unfinished. The next line then has to begin with a line feed of its own, or it would be
        /// one line with the fragment and be lost with it.
        /// </summary>
        internal static bool EndsMidLine(SafeFileHandle handle)
        {
            if (!GetFileSizeEx(handle, out long size))
            {
                throw ErrorFor(Marshal.GetLastWin32Error(), "audit log");
            }

            if (size <= 0)
            {
                return false;
            }

            long at = size - 1;
            NativeOverlapped position = new NativeOverlapped
            {
                OffsetLow = unchecked((int)(at & 0xFFFFFFFFL)),
                OffsetHigh = unchecked((int)(at >> 32)),
            };
            byte[] last = new byte[1];
            if (!ReadFile(handle, last, 1, out int read, ref position))
            {
                throw ErrorFor(Marshal.GetLastWin32Error(), "audit log");
            }

            return read == 1 && last[0] != (byte)'\n';
        }

        /// <summary>
        /// Writes <paramref name="count"/> bytes in one <c>WriteFile</c> call, so that no other writer's line
        /// can land inside this one. Throws when the write fails or is short. It is not tried again, because
        /// that would write a part of the line twice.
        /// </summary>
        internal static void Append(SafeFileHandle handle, byte[] bytes, int count)
        {
            if (!WriteFile(handle, bytes, count, out int written, IntPtr.Zero))
            {
                throw ErrorFor(Marshal.GetLastWin32Error(), "audit log");
            }

            if (written != count)
            {
                throw new IOException(
                    "Only " + written.ToString(CultureInfo.InvariantCulture) + " of " + count.ToString(CultureInfo.InvariantCulture)
                    + " bytes of the audit line were written.");
            }
        }

        /// <summary>
        /// The file's identity: its volume and its file id, which a rename keeps and a new file of the same
        /// name does not have; null when the file system does not say. The time of creation cannot be used:
        /// NTFS gives a file made within fifteen seconds under the name of a renamed one the old file's time.
        /// </summary>
        internal static string? TryGetIdentity(SafeFileHandle handle)
        {
            if (GetFileInformationByHandleEx(handle, FileIdInfoClass, out FileIdInfo id, Marshal.SizeOf(typeof(FileIdInfo))))
            {
                return "v" + Hex.Lower(id.VolumeSerialNumber, 16) + "-" + Hex.Lower(id.FileIdHigh, 16) + Hex.Lower(id.FileIdLow, 16);
            }

            if (Win32File.GetFileInformationByHandle(handle, out Win32File.ByHandleFileInformation info))
            {
                return "v" + Hex.Lower(info.VolumeSerialNumber, 8) + "-" + Hex.Lower(info.FileIndexHigh, 8) + Hex.Lower(info.FileIndexLow, 8);
            }

            return null;
        }

        /// <summary>This process's id; .NET Framework has no <c>Environment.ProcessId</c>.</summary>
        internal static int CurrentProcessId()
        {
            return unchecked((int)NativeWindows.GetCurrentProcessId());
        }

        /// <summary>
        /// The UTC time from <c>GetSystemTimePreciseAsFileTime</c>. <c>DateTime.UtcNow</c> is that on .NET 11,
        /// but on .NET Framework it lags by up to 15.6 ms, so a line from the one could get an earlier time than
        /// the line from the other before it.
        /// </summary>
        internal static DateTime PreciseUtcNow()
        {
            GetSystemTimePreciseAsFileTime(out long fileTime);
            return DateTime.FromFileTimeUtc(fileTime);
        }

        private static string Win32Path(string path)
        {
            // CreateFileW, unlike FileStream, does not add the prefix for long paths itself.
            string full = Path.GetFullPath(path);
            if (full.Length < 260 || full.StartsWith(@"\\?\", StringComparison.Ordinal))
            {
                return full;
            }

            return full.StartsWith(@"\\", StringComparison.Ordinal) ? @"\\?\UNC\" + full.Substring(2) : @"\\?\" + full;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct FileIdInfo
        {
            public ulong VolumeSerialNumber;
            public ulong FileIdLow;
            public ulong FileIdHigh;
        }

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool WriteFile(
            SafeFileHandle hFile, byte[] lpBuffer, int nNumberOfBytesToWrite, out int lpNumberOfBytesWritten, IntPtr lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ReadFile(
            SafeFileHandle hFile, byte[] lpBuffer, int nNumberOfBytesToRead, out int lpNumberOfBytesRead, ref NativeOverlapped lpOverlapped);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetFileSizeEx(SafeFileHandle hFile, out long lpFileSize);

        [DllImport("kernel32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetFileInformationByHandleEx(
            SafeFileHandle hFile, int fileInformationClass, out FileIdInfo lpFileInformation, int dwBufferSize);

        [DllImport("kernel32.dll")]
        private static extern void GetSystemTimePreciseAsFileTime(out long lpSystemTimeAsFileTime);
    }
}
