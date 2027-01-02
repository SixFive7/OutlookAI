// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using Microsoft.Win32.SafeHandles;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Audit
{
    /// <summary>
    /// The audit log: every write operation of the mail server appends one line to one file in the
    /// user's OutlookAI folder (<see cref="DefaultLogPath"/>). <see cref="Append"/> throws when the line
    /// cannot be written, because a change of mail without its audit line has to be reported.
    ///
    /// <para>
    /// The form of a line:
    ///   ts=2026-07-23T10:11:12.345Z op=new_draft key="value" key2="value2" pid="4242" run="0a1b2c3d" seq="17" crc="89abcdef"
    /// Values are quoted, with backslash escapes for '\', '"', CR, LF and TAB; a field whose value is null
    /// is left out.
    /// </para>
    ///
    /// <para>
    /// <b>The trailer.</b> The writer ends every line with fields no caller may use
    /// (<see cref="TrailerKeys"/>), which <see cref="AuditLogReader"/> checks:
    /// <c>pid</c>, the writing process; <c>run</c>, eight hex digits drawn once per process, because
    /// Windows uses process ids again; <c>seq</c>, that writer's line number in this file, from 1, so a
    /// number that is missing is a line that was lost; <c>lock</c>, only when the writer lock was not held
    /// normally (<see cref="LockStates"/>); and <c>crc</c>, the CRC-32 of every byte of the line before it.
    /// </para>
    ///
    /// <para>
    /// <b>The file can be renamed at any time.</b> Each append opens the file, writes one line in one
    /// write and closes it again, so no handle is held between two lines, and the next append starts a
    /// new file. During an append the file cannot be renamed or deleted. Windows itself puts every write
    /// at the end of the file (<see cref="AuditLogFile"/>), so no writer can overwrite another's line. The
    /// named mutex around an append only keeps the lines in the order of their time: the timestamp is
    /// taken while it is held.
    /// </para>
    ///
    /// <para>
    /// <b>A test process writes elsewhere.</b> The tests run the real write paths, which all end in
    /// <see cref="Append"/>, so the test assembly calls <see cref="RedirectThisProcess"/> before any test
    /// runs. It is internal and no setting: nothing a user or an installed process can reach changes it.
    /// </para>
    /// </summary>
    public static class AuditLog
    {
        /// <summary>The file name the log has in whichever directory holds it.</summary>
        public const string LogFileName = "audit.log";

        /// <summary>The <c>error</c> a probe reports for a directory a redirected process may not touch.</summary>
        internal const string RedirectRefusalError = "RedirectedForTests";

        private const int WriteRetries = 3;

        /// <summary>
        /// How long an append waits for another writer of the same log before it appends anyway. An append
        /// holds the lock for about a millisecond, so only a writer that is stuck makes another wait this
        /// long, and it must not hold up every other session's drafts and sends. Without the lock only the
        /// order of the lines is not certain, and the line says so: <see cref="LockTimeout"/>.
        /// </summary>
        internal const int WriterLockWaitMilliseconds = 2000;

        /// <summary>
        /// <c>FILE_FLAG_WRITE_THROUGH</c> on the append handle: an append returns once its line is on the disk,
        /// so a power cut right after a draft or a send cannot take the line that records it. It costs about
        /// one millisecond, on top of ten for opening, writing and closing (measured with a line of 400 bytes;
        /// <c>T1/AuditLogStressTests</c> prints it on every run).
        /// </summary>
        internal const bool WriteThrough = true;

        /// <summary>
        /// The fields the writer appends to every line itself, in this order (<c>lock</c> only when it
        /// applies). A caller that passes one of them is refused (<see cref="FormatLine"/>).
        /// </summary>
        internal static readonly string[] TrailerKeys = { PidKey, RunKey, SeqKey, LockKey, CrcKey };

        internal const string PidKey = "pid";
        internal const string RunKey = "run";
        internal const string SeqKey = "seq";
        internal const string LockKey = "lock";
        internal const string CrcKey = "crc";

        /// <summary><c>lock="timeout"</c>: another writer held the lock longer than <see cref="WriterLockWaitMilliseconds"/>.</summary>
        internal const string LockTimeout = "timeout";

        /// <summary><c>lock="unavailable"</c>: the named mutex could not be created or opened (e.g. another account's object of that name).</summary>
        internal const string LockUnavailable = "unavailable";

        /// <summary>
        /// <c>lock="abandoned"</c>: the lock was held, but the writer before died holding it, possibly in the
        /// middle of an append, so the line before this one may be a fragment.
        /// </summary>
        internal const string LockAbandoned = "abandoned";

        /// <summary><c>lock="disabled"</c>: the lock was not asked for. Only the stress test with many processes does that.</summary>
        internal const string LockDisabled = "disabled";

        /// <summary>The <c>lock</c> values a line may carry; anything else is not something the writer wrote.</summary>
        internal static readonly string[] LockStates = { LockTimeout, LockUnavailable, LockAbandoned, LockDisabled };

        /// <summary>This process's id, as every line it writes records it.</summary>
        internal static readonly int WriterPid = Environment.ProcessId;

        /// <summary>
        /// Eight hex digits drawn once per process: what tells this writer from an earlier process that had the
        /// same pid.
        /// </summary>
        internal static readonly string WriterRun = NewRunId();

        private static readonly object SequenceGate = new object();

        // For each log this process writes, by its full path in capitals: the identity of the file it last
        // appended to there, and the last seq it gave a line in it.
        private static readonly Dictionary<string, KeyValuePair<string?, long>> Sequences =
            new Dictionary<string, KeyValuePair<string?, long>>(StringComparer.Ordinal);

        private static long _lockTimeouts;
        private static long _lockUnavailable;
        private static long _lockAbandoned;

        /// <summary>Appends by this process that waited out <see cref="WriterLockWaitMilliseconds"/> and wrote without the lock (outlook_health).</summary>
        internal static long WriterLockTimeouts => Interlocked.Read(ref _lockTimeouts);

        /// <summary>Appends by this process that could not create or open the lock at all (outlook_health).</summary>
        internal static long WriterLockUnavailable => Interlocked.Read(ref _lockUnavailable);

        /// <summary>Appends by this process that inherited a lock another writer died holding (outlook_health).</summary>
        internal static long WriterLockAbandoned => Interlocked.Read(ref _lockAbandoned);

        /// <summary>
        /// The throwaway directory this process was redirected to (<see cref="RedirectThisProcess"/>); null in
        /// every shipped process.
        /// </summary>
        private static string? _redirectedDirectory;

        /// <summary>The user's OutlookAI folder: <see cref="SharedState.Root"/>.</summary>
        public static string DefaultDirectory => SharedState.Root;

        /// <summary>Full path of the user's audit log.</summary>
        public static string DefaultLogPath => Path.Combine(DefaultDirectory, LogFileName);

        /// <summary>
        /// The directory this process appends to: <see cref="DefaultDirectory"/>, or the throwaway directory
        /// of a test process. What writes, probes or reads the log takes it from here, so that all three mean
        /// the same file.
        /// </summary>
        internal static string EffectiveDirectory => Volatile.Read(ref _redirectedDirectory) ?? DefaultDirectory;

        /// <summary>Full path of the log this process appends to (see <see cref="EffectiveDirectory"/>).</summary>
        internal static string EffectiveLogPath => Path.Combine(EffectiveDirectory, LogFileName);

        /// <summary>True only in a test process that redirected its audit lines.</summary>
        internal static bool IsRedirected => Volatile.Read(ref _redirectedDirectory) != null;

        /// <summary>
        /// Sends every audit line this process writes from now on to <paramref name="directory"/>. For test
        /// processes only.
        /// <para>
        /// The directory has to be under the temp directory, and outside the real audit directory. It is set
        /// once: the same directory again does nothing, and another one throws, because a run whose lines are
        /// in two directories cannot be shown to have stayed out of the real log.
        /// </para>
        /// </summary>
        internal static void RedirectThisProcess(string directory)
        {
            string? refusal = DescribeRedirectRefusal(directory);
            if (refusal != null)
            {
                throw new ArgumentException(refusal, nameof(directory));
            }

            string target = NormalizeDirectory(directory);
            string? previous = Interlocked.CompareExchange(ref _redirectedDirectory, target, null);
            if (previous != null && !string.Equals(previous, target, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException(
                    "This process already sends its audit lines to '" + previous + "'. A second redirect to '" + target
                    + "' would split one run's lines across two directories.");
            }
        }

        /// <summary>
        /// Why <paramref name="directory"/> cannot receive a test process's audit lines, or null when it can.
        /// </summary>
        internal static string? DescribeRedirectRefusal(string directory)
        {
            if (string.IsNullOrWhiteSpace(directory))
            {
                return "The redirect directory must not be blank.";
            }

            if (!Path.IsPathRooted(directory))
            {
                return "The redirect directory must be an absolute path: '" + directory + "' is not.";
            }

            try
            {
                if (IsSameOrUnder(directory, DefaultDirectory))
                {
                    return "'" + directory + "' is the real audit directory or inside it, which is exactly what a redirect exists to keep a test process out of.";
                }

                if (!IsSameOrUnder(directory, Path.GetTempPath()))
                {
                    return "'" + directory + "' is not under the temp directory ('" + Path.GetTempPath()
                        + "'), so it is not throwaway.";
                }
            }
            catch (Exception ex) when (ex is ArgumentException || ex is NotSupportedException || ex is PathTooLongException)
            {
                return "'" + directory + "' is not a usable path (" + ex.GetType().Name + ").";
            }

            return null;
        }

        /// <summary>
        /// Why a redirected process may not touch an audit log under <paramref name="directory"/>, or null
        /// when it may; always null in a process that was not redirected. Asked before anything is created or
        /// opened.
        /// <para>
        /// Everything outside the temp directory is refused, not only the real directory: so a short name, a
        /// <c>\\?\</c> prefix or a path built by hand from <c>%LOCALAPPDATA%</c> is refused as well.
        /// </para>
        /// </summary>
        internal static string? DescribeRefusalWhileRedirected(string directory)
        {
            string? redirectedTo = Volatile.Read(ref _redirectedDirectory);
            if (redirectedTo == null)
            {
                return null;
            }

            if (IsSameOrUnder(directory, DefaultDirectory))
            {
                return "This is a test process: its audit lines go to '" + redirectedTo + "', and the real audit log under '"
                    + DefaultDirectory + "' is refused, so no test can write or read it.";
            }

            if (!IsSameOrUnder(directory, Path.GetTempPath()))
            {
                return "This is a test process: its audit lines go to '" + redirectedTo + "', and it may write or read an audit "
                    + "log only under the temp directory - '" + directory + "' is outside it.";
            }

            return null;
        }

        /// <summary>
        /// Appends one line for <paramref name="operation"/> to this process's audit log
        /// (<see cref="EffectiveDirectory"/>). Throws <see cref="InvalidOperationException"/> when the line
        /// cannot be written; the caller reports that.
        /// </summary>
        public static void Append(string operation, params (string Key, string? Value)[] fields)
        {
            AppendTo(EffectiveDirectory, operation, fields);
        }

        /// <summary>
        /// Appends one line to the audit log in <paramref name="directory"/>, which is made when it is
        /// missing. For tests; the product calls <see cref="Append"/>.
        /// </summary>
        public static void AppendTo(string directory, string operation, IReadOnlyList<(string Key, string? Value)> fields)
        {
            AppendTo(directory, operation, fields, useWriterLock: true);
        }

        /// <summary>
        /// <see cref="AppendTo(string, string, IReadOnlyList{ValueTuple{string, string}})"/>, with or without
        /// the writer lock. Only the stress test passes false, to see what the file system does with appends
        /// that nothing orders; such a line says so (<see cref="LockDisabled"/>).
        /// </summary>
        internal static void AppendTo(
            string directory, string operation, IReadOnlyList<(string Key, string? Value)> fields, bool useWriterLock)
        {
            if (string.IsNullOrWhiteSpace(directory))
            {
                throw new ArgumentException("Audit directory must not be blank.", nameof(directory));
            }

            // What a caller can get wrong is refused before the lock is taken or a seq is used.
            string body = FormatBody(operation, fields);
            string path = Path.Combine(directory, LogFileName);
            try
            {
                // Before CreateDirectory, so a refused directory is not even created.
                string? refusal = DescribeRefusalWhileRedirected(directory);
                if (refusal != null)
                {
                    throw new InvalidOperationException("Audit line was not written to '" + path + "'. " + refusal);
                }

                Directory.CreateDirectory(directory);

                // The lock only orders the lines; the append handle keeps them whole (AuditLogFile). So a
                // writer that does not get the lock in time still appends, and its line says so.
                using (AuditWriterLock writerLock = useWriterLock ? AuditWriterLock.Acquire(path) : AuditWriterLock.Skipped())
                {
                    WriteOneLine(path, body, writerLock.LineState);
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException
                || ex is NotSupportedException || ex is ArgumentException)
            {
                // For example a file that has the directory's name. When the file stays locked,
                // WriteOneLine throws an InvalidOperationException itself, which passes through here.
                throw new InvalidOperationException("Audit line could not be written to '" + path + "'.", ex);
            }
        }

        /// <summary>
        /// Opens the log, takes the time and the next seq, and writes the line. The time is taken under the
        /// writer lock, which keeps the lines in the order of their time.
        /// </summary>
        private static void WriteOneLine(string path, string body, string? lockState)
        {
            SafeFileHandle? handle = OpenForAppend(path, PauseBetweenTries, out int win32Error);
            if (handle == null)
            {
                Exception error = AuditLogFile.ErrorFor(win32Error, path);
                throw !AuditLogFile.IsSharingViolation(win32Error) ? error : new InvalidOperationException(
                    "Audit line could not be written to '" + path + "' after " +
                    WriteRetries.ToString(CultureInfo.InvariantCulture) + " attempts.", error);
            }

            using (handle)
            {
                string? identity = AuditLogFile.TryGetIdentity(handle);
                bool repairTail = AuditLogFile.EndsMidLine(handle);

                // From here a failure loses a line this writer meant to write. Its seq stays used, and the
                // gap that leaves is how a reader sees the loss.
                long seq = NextSequence(path, identity);
                byte[] line = EncodeSealedLine(DateTime.UtcNow, body, WriterPid, WriterRun, seq, lockState, repairTail, out int count);
                AuditLogFile.Append(handle, line, count);
            }
        }

        /// <summary>
        /// Opens the log to append to it, and tries again while another program is in the way, as a virus scanner can be for a
        /// moment. Null, with Windows' error, when it does not open.
        /// </summary>
        private static SafeFileHandle? OpenForAppend(string path, Action pause, out int win32Error)
        {
            for (int attempt = 1; ; attempt++)
            {
                if (AuditLogFile.TryOpenForAppend(path, WriteThrough, out SafeFileHandle? handle, out win32Error))
                {
                    return handle;
                }

                if (attempt == WriteRetries || !AuditLogFile.IsSharingViolation(win32Error))
                {
                    return null;
                }

                pause();
            }
        }

        private static void PauseBetweenTries() => Thread.Sleep(15);

        /// <summary>
        /// The next <c>seq</c> for <paramref name="path"/>: one more than the last, or 1 when the file there is
        /// another one than this process last appended to, because the log was renamed.
        /// </summary>
        private static long NextSequence(string path, string? identity)
        {
            string key = Path.GetFullPath(path).ToUpperInvariant();
            lock (SequenceGate)
            {
                long last = 0;
                if (Sequences.TryGetValue(key, out KeyValuePair<string?, long> state)
                    && string.Equals(state.Key, identity, StringComparison.Ordinal))
                {
                    last = state.Value;
                }

                long next = last + 1;
                Sequences[key] = new KeyValuePair<string?, long>(identity, next);
                return next;
            }
        }

        /// <summary>
        /// Whether an audit line could be appended under <paramref name="directory"/>, for
        /// <c>outlook_health</c>: opens the log the way an append does, making the directory and the file when
        /// they are missing, and writes nothing. <paramref name="error"/> is the type of the failure only, so
        /// it holds no path. A test process gets <see cref="RedirectRefusalError"/> for a directory it may not
        /// touch.
        /// </summary>
        public static bool TryProbeWritable(string directory, out string? error) => TryProbeWritable(directory, PauseBetweenTries, out error);

        /// <summary>The same with a pause between two tries that a test gives.</summary>
        internal static bool TryProbeWritable(string directory, Action pause, out string? error)
        {
            try
            {
                if (DescribeRefusalWhileRedirected(directory) != null)
                {
                    error = RedirectRefusalError;
                    return false;
                }

                Directory.CreateDirectory(directory);
                string path = Path.Combine(directory, LogFileName);
                using (SafeFileHandle? handle = OpenForAppend(path, pause, out int win32Error))
                {
                    error = handle == null ? AuditLogFile.ErrorFor(win32Error, path).GetType().Name : null;
                    return handle != null;
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException
                || ex is NotSupportedException || ex is ArgumentException)
            {
                error = ex.GetType().Name;
                return false;
            }
        }

        /// <summary>
        /// Whether <paramref name="path"/> is <paramref name="root"/> or lies under it: compared as full paths,
        /// in any case, without a <c>\\?\</c> prefix and trailing separators. Throws what
        /// <see cref="Path.GetFullPath(string)"/> throws for a path that cannot be used.
        /// </summary>
        internal static bool IsSameOrUnder(string path, string root)
        {
            string candidate = NormalizeDirectory(path);
            string container = NormalizeDirectory(root);
            if (string.Equals(candidate, container, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }

            return candidate.StartsWith(container + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizeDirectory(string path)
        {
            // The prefix comes off before GetFullPath, which leaves a \\?\ path exactly as it is written,
            // its '..' parts included.
            string spelled = path.Replace(Path.AltDirectorySeparatorChar, Path.DirectorySeparatorChar);
            if (spelled.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase))
            {
                spelled = @"\\" + spelled.Substring(8);
            }
            else if (spelled.StartsWith(@"\\?\", StringComparison.Ordinal) || spelled.StartsWith(@"\\.\", StringComparison.Ordinal))
            {
                spelled = spelled.Substring(4);
            }

            return Path.GetFullPath(spelled).TrimEnd(Path.DirectorySeparatorChar);
        }

        /// <summary>
        /// The name of the mutex that orders the appends to the log at <paramref name="path"/>: one for every
        /// Windows session of the PC, because a scheduled task or a second logon can write the same log, and
        /// another for each log, so that the real one and a test's never wait for each other.
        /// </summary>
        internal static string WriterMutexName(string path)
        {
            return ProcessClaim.NameFor("AuditLog", path);
        }

        /// <summary>
        /// The lock that keeps one writer at a time, for the order of the lines. A writer that cannot get it
        /// within <see cref="WriterLockWaitMilliseconds"/>, or cannot make it at all, appends anyway, so that
        /// the draft or send does not fail on it; the line says so (<see cref="LineState"/>), and
        /// <c>outlook_health</c> counts it. A writer that died holding it passes it on, which is noted the same
        /// way. Internal so that the stress test can hold it as a writer that dies does.
        /// </summary>
        internal sealed class AuditWriterLock : IDisposable
        {
            private readonly ProcessClaim? _claim;

            private AuditWriterLock(ProcessClaim? claim, string? lineState)
            {
                _claim = claim;
                LineState = lineState;
            }

            /// <summary>What the line written under this lock says about it; null when it was held normally.</summary>
            internal string? LineState { get; }

            /// <summary>Whether this writer holds the mutex, also when it was taken over from a writer that died.</summary>
            internal bool Owned => _claim != null;

            internal static AuditWriterLock Acquire(string path)
            {
                try
                {
                    ProcessClaim? claim = ProcessClaim.Take(WriterMutexName(path), TimeSpan.FromMilliseconds(WriterLockWaitMilliseconds));
                    if (claim == null)
                    {
                        Interlocked.Increment(ref _lockTimeouts);
                        return new AuditWriterLock(null, lineState: LockTimeout);
                    }

                    if (!claim.PreviousHolderDied)
                    {
                        return new AuditWriterLock(claim, lineState: null);
                    }

                    Interlocked.Increment(ref _lockAbandoned);
                    return new AuditWriterLock(claim, lineState: LockAbandoned);
                }
                catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
                {
                    // Only the order against other writers is not certain now, and the line says so.
                    Interlocked.Increment(ref _lockUnavailable);
                    return new AuditWriterLock(null, lineState: LockUnavailable);
                }
            }

            /// <summary>No lock at all, for the stress test.</summary>
            internal static AuditWriterLock Skipped()
            {
                return new AuditWriterLock(null, lineState: LockDisabled);
            }

            public void Dispose() => _claim?.Dispose();
        }

        /// <summary>
        /// One audit line without its trailer. The operation name and the keys must be simple tokens, a null
        /// value is left out, and the trailer's own keys (<see cref="TrailerKeys"/>) are refused.
        /// </summary>
        public static string FormatLine(DateTime utcTimestamp, string operation, IReadOnlyList<(string Key, string? Value)> fields)
        {
            return FormatTimestamp(utcTimestamp) + FormatBody(operation, fields);
        }

        /// <summary>
        /// A whole line as <see cref="AppendTo(string, string, IReadOnlyList{ValueTuple{string, string}})"/>
        /// writes it, with its trailer and without its line end, for tests that need the exact bytes.
        /// </summary>
        internal static string FormatSealedLine(
            DateTime utcTimestamp, string operation, IReadOnlyList<(string Key, string? Value)> fields, int pid, string run, long seq, string? lockState)
        {
            byte[] bytes = EncodeSealedLine(utcTimestamp, FormatBody(operation, fields), pid, run, seq, lockState, repairTail: false, out int count);
            return Encoding.UTF8.GetString(bytes, 0, count - 1);
        }

        /// <summary>
        /// The bytes of one whole line: a line feed first when a crash left a fragment at the end of the file,
        /// then the line, its trailer and its line end.
        /// </summary>
        private static byte[] EncodeSealedLine(
            DateTime utcTimestamp, string body, int pid, string run, long seq, string? lockState, bool repairTail, out int count)
        {
            StringBuilder sb = new StringBuilder(body.Length + 96);
            sb.Append(FormatTimestamp(utcTimestamp));
            sb.Append(body);
            sb.Append(' ').Append(PidKey).Append("=\"").Append(pid.ToString(CultureInfo.InvariantCulture)).Append('"');
            sb.Append(' ').Append(RunKey).Append("=\"").Append(run).Append('"');
            sb.Append(' ').Append(SeqKey).Append("=\"").Append(seq.ToString(CultureInfo.InvariantCulture)).Append('"');
            if (lockState != null)
            {
                sb.Append(' ').Append(LockKey).Append("=\"").Append(lockState).Append('"');
            }

            UTF8Encoding utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
            string covered = sb.ToString();
            int lead = repairTail ? 1 : 0;
            int coveredBytes = utf8.GetByteCount(covered);

            // ' crc="' + 8 hex digits + '"' + '\n', all of it ASCII.
            byte[] bytes = new byte[lead + coveredBytes + CrcFieldBytes + 1];
            if (repairTail)
            {
                bytes[0] = (byte)'\n';
            }

            utf8.GetBytes(covered, 0, covered.Length, bytes, lead);
            string crcField = " " + CrcKey + "=\"" + AuditCrc32.ToHex(AuditCrc32.Compute(bytes, lead, coveredBytes)) + "\"";
            for (int i = 0; i < CrcFieldBytes; i++)
            {
                bytes[lead + coveredBytes + i] = (byte)crcField[i];
            }

            bytes[bytes.Length - 1] = (byte)'\n';
            count = bytes.Length;
            return bytes;
        }

        /// <summary>The length of <c> crc="xxxxxxxx"</c>, the field every sealed line ends with.</summary>
        internal const int CrcFieldBytes = 15;

        /// <summary>The form of a line's time, always 24 characters long.</summary>
        internal const string TimestampFormat = "yyyy-MM-dd'T'HH:mm:ss.fff'Z'";

        private static string FormatTimestamp(DateTime utcTimestamp)
        {
            return "ts=" + utcTimestamp.ToString(TimestampFormat, CultureInfo.InvariantCulture);
        }

        /// <summary>What the name of an operation or a field can hold.</summary>
        internal static bool IsTokenChar(char c) => char.IsLetterOrDigit(c) || c == '_' || c == '-';

        /// <summary>
        /// <c>op</c> and the caller's fields: everything of a line between its timestamp and its trailer.
        /// Checks the operation and every key.
        /// </summary>
        private static string FormatBody(string operation, IReadOnlyList<(string Key, string? Value)> fields)
        {
            if (string.IsNullOrWhiteSpace(operation))
            {
                throw new ArgumentException("Operation must not be blank.", nameof(operation));
            }

            if (!operation.All(IsTokenChar))
            {
                throw new ArgumentException("Operation must be a simple token (letters, digits, '_', '-').", nameof(operation));
            }

            if (fields == null)
            {
                throw new ArgumentNullException(nameof(fields));
            }

            StringBuilder sb = new StringBuilder(128);
            sb.Append(" op=");
            sb.Append(operation);
            for (int i = 0; i < fields.Count; i++)
            {
                (string key, string? value) = fields[i];
                if (value == null)
                {
                    continue;
                }

                if (string.IsNullOrWhiteSpace(key))
                {
                    throw new ArgumentException("Field keys must not be blank.", nameof(fields));
                }

                if (!key.All(IsTokenChar))
                {
                    throw new ArgumentException(
                        "Field key '" + key + "' must be a simple token (letters, digits, '_', '-').", nameof(fields));
                }

                if (Array.IndexOf(TrailerKeys, key) >= 0)
                {
                    throw new ArgumentException(
                        "Field key '" + key + "' is reserved: the writer appends it to every line itself.", nameof(fields));
                }

                sb.Append(' ');
                sb.Append(key);
                sb.Append("=\"");
                AppendEscaped(sb, value);
                sb.Append('"');
            }

            return sb.ToString();
        }

        private static string NewRunId()
        {
            byte[] bytes = new byte[4];
            using (RandomNumberGenerator rng = RandomNumberGenerator.Create())
            {
                rng.GetBytes(bytes);
            }

            return AuditCrc32.ToHex(BitConverter.ToUInt32(bytes, 0));
        }

        private static void AppendEscaped(StringBuilder sb, string value)
        {
            foreach (char c in value)
            {
                switch (c)
                {
                    case '\\':
                        sb.Append("\\\\");
                        break;
                    case '"':
                        sb.Append("\\\"");
                        break;
                    case '\r':
                        sb.Append("\\r");
                        break;
                    case '\n':
                        sb.Append("\\n");
                        break;
                    case '\t':
                        sb.Append("\\t");
                        break;
                    default:
                        sb.Append(c);
                        break;
                }
            }
        }
    }
}
