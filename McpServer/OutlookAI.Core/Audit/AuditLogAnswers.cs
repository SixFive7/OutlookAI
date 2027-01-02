// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

namespace OutlookAI.Core.Audit
{
    /// <summary>What the tool audit_log answers: which lines of the log, in pages, and what could not be read of it.</summary>
    public static class AuditLogAnswers
    {
        /// <summary>The most entries one audit_log call gives. For more, narrow the time or the operation.</summary>
        public const int AuditLogTopCap = 100;

        /// <summary>The entries audit_log gives when <c>top</c> is not set, the newest first.</summary>
        public const int AuditLogTopDefault = 25;

        /// <summary>
        /// The kind in the <see cref="Paging"/> tokens of audit_log, which tells them from those of another tool.
        /// </summary>
        internal const string AuditLogTokenKind = "audit_log";

        /// <summary>How many gaps in the log the answer describes; missingLines counts all.</summary>
        internal const int AuditLogGapsShown = 10;

        /// <summary>
        /// What audit_log answers: the newest lines of the log that this process writes to, as filtered, and what could
        /// not be read of it. <paramref name="resumeToken"/> goes on where the page before ended, by the place in the
        /// file. By time it could skip or repeat lines that have the same millisecond.
        /// <para>
        /// It asks Outlook nothing and needs no service, so it works also when Outlook hangs or is not there. The
        /// arguments are checked before the log is opened.
        /// </para>
        /// <para>
        /// Only <c>AuditLog.EffectiveLogPath</c> is read. A token from before that file was moved away is refused, and
        /// an older log beside it is never opened. Reading does not hold up what the server writes
        /// (<see cref="AuditLogReader"/>).
        /// </para>
        /// </summary>
        public static AuditLogOutcome ReadAuditLog(
            DateTime? afterUtc = null,
            DateTime? beforeUtc = null,
            string? operation = null,
            string? entryId = null,
            int top = AuditLogTopDefault,
            string? resumeToken = null)
        {
            if (afterUtc.HasValue && beforeUtc.HasValue && afterUtc.Value >= beforeUtc.Value)
            {
                throw new ArgumentException(
                    "'after' must be earlier than 'before': no entry can be at or after "
                    + afterUtc.Value.ToString("o", CultureInfo.InvariantCulture) + " and before "
                    + beforeUtc.Value.ToString("o", CultureInfo.InvariantCulture) + ".");
            }

            IReadOnlyList<string>? operations = ParseAuditOperations(operation);
            string? entryIdFilter = ParseAuditEntryId(entryId);
            int effectiveTop = Math.Clamp(top, 1, AuditLogTopCap);
            string fingerprint = AuditLogFingerprint(afterUtc, beforeUtc, operations, entryIdFilter);
            AuditLogPosition? resumeFrom = string.IsNullOrWhiteSpace(resumeToken)
                ? null
                : ResolveAuditResumeToken(resumeToken!.Trim(), fingerprint);

            string path = AuditLog.EffectiveLogPath;
            AuditLogScan scan = AuditLogReader.Read(
                path, new AuditLogFilter(afterUtc, beforeUtc, operations, entryIdFilter), effectiveTop, resumeFrom);
            if (resumeFrom != null && scan.Resume != AuditLogResumeStatus.Resumed)
            {
                throw new ArgumentException(DescribeAuditResumeRefusal(scan.Resume));
            }

            string? nextToken = scan.NextPosition == null ? null : IssueAuditResumeToken(fingerprint, scan.NextPosition);
            return DescribeAuditLogScan(path, scan, top, operations != null, nextToken);
        }

        /// <summary>
        /// The arguments that decide which lines a listing goes through (<see cref="PagingFingerprint"/>), written so
        /// that what filters the same is the same: operations in any order and any case, the EntryID in any case, times
        /// to the tick. <c>top</c> is not part of it, because it can change from page to page.
        /// </summary>
        internal static string AuditLogFingerprint(
            DateTime? afterUtc, DateTime? beforeUtc, IReadOnlyList<string>? operations, string? entryId)
        {
            List<string>? normalized = operations?
                .Select(o => o.ToLowerInvariant())
                .Distinct(StringComparer.Ordinal)
                .OrderBy(o => o, StringComparer.Ordinal)
                .ToList();
            return new PagingFingerprint()
                .Add("after", afterUtc?.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture))
                .Add("before", beforeUtc?.ToUniversalTime().Ticks.ToString(CultureInfo.InvariantCulture))
                .AddList("operation", normalized)
                .Add("entry_id", entryId?.ToUpperInvariant())
                .ToString();
        }

        /// <summary>The nextToken for a page that stopped at <paramref name="next"/>.</summary>
        internal static string IssueAuditResumeToken(string fingerprint, AuditLogPosition next)
        {
            return Paging.IssueToken(AuditLogTokenKind, fingerprint, new[]
            {
                next.FileIdentity ?? string.Empty,
                next.Offset.ToString(CultureInfo.InvariantCulture),
                AuditCrc32.ToHex(next.Anchor),
            });
        }

        /// <summary>
        /// The place a resume_token stands for, or an <see cref="ArgumentException"/> that says why it stands for none.
        /// The log is not opened for it. The filters have to be those of the first page; top can differ.
        /// </summary>
        internal static AuditLogPosition ResolveAuditResumeToken(string token, string fingerprint)
        {
            PageTokenDecision decision = Paging.ResolveToken(
                token, AuditLogTokenKind, fingerprint, out IReadOnlyList<string> position, out IReadOnlyList<string> changed);
            if (decision == PageTokenDecision.RequestChanged)
            {
                throw new ArgumentException(
                    "resume_token continues an audit_log listing made with different filters: "
                    + (changed.Count > 0 ? string.Join(", ", changed) : "a filter") + " changed. Repeat every filter of the "
                    + "call that returned it (top may differ), or leave resume_token out to start again from the newest entry.");
            }

            if (decision == PageTokenDecision.Valid && position.Count == 3
                && long.TryParse(position[1], NumberStyles.None, CultureInfo.InvariantCulture, out long offset)
                && AuditCrc32.TryParseHex(position[2], out uint anchor))
            {
                return new AuditLogPosition(position[0].Length > 0 ? position[0] : null, offset, anchor);
            }

            throw new ArgumentException(
                "resume_token is not a token audit_log issued"
                + (decision == PageTokenDecision.OtherKind
                    ? " - it belongs to another tool's paging"
                    : string.Empty)
                + ". Pass the nextToken of a previous audit_log result exactly as it was returned, or leave resume_token "
                + "out to start from the newest entry.");
        }

        /// <summary>Why a token that reads well has nothing to go on with.</summary>
        internal static string DescribeAuditResumeRefusal(AuditLogResumeStatus status)
        {
            const string StartAgain = " Leave resume_token out to read the live log again from its newest entry.";
            switch (status)
            {
                case AuditLogResumeStatus.FileMissing:
                    return "The audit log was archived after this resume_token was issued and no new log has been started "
                        + "since, so there is nothing left to continue - an archived log is not readable through this tool."
                        + StartAgain;
                case AuditLogResumeStatus.FileReplaced:
                    return "The audit log was archived or replaced after this resume_token was issued: the live log is now "
                        + "a different file, and the entries the token pointed into are not in it - an archived log is not "
                        + "readable through this tool." + StartAgain;
                default:
                    return "The audit log no longer matches this resume_token - it was truncated or edited after the token "
                        + "was issued, so where the next page starts is unknown." + StartAgain;
            }
        }

        /// <summary>
        /// What audit_log answers for one reading of the log, with the advice. It stands by itself so that a test can
        /// give it a reading of every kind.
        /// </summary>
        internal static AuditLogOutcome DescribeAuditLogScan(
            string path, AuditLogScan scan, int requestedTop, bool operationFiltered, string? nextToken = null)
        {
            List<string> advice = new List<string>();
            if (requestedTop > AuditLogTopCap)
            {
                advice.Add("top=" + requestedTop.ToString(CultureInfo.InvariantCulture) + " was reduced to "
                    + AuditLogTopCap.ToString(CultureInfo.InvariantCulture) + ", the most one answer gives. Page through the rest with "
                    + "resume_token=nextToken, or narrow with after/before/operation/entry_id.");
            }

            bool resumed = scan.Resume == AuditLogResumeStatus.Resumed;
            if (!scan.FileFound)
            {
                advice.Add("There is no audit log at this path yet, so nothing has been recorded since it was started "
                    + "(or since it was last archived). Every change this server makes adds a line.");
            }
            else if (scan.OlderMatches > 0)
            {
                string older = scan.OlderMatches.ToString(CultureInfo.InvariantCulture);
                advice.Add((resumed
                        ? "This page continues the previous one with " + scan.Entries.Count.ToString(CultureInfo.InvariantCulture)
                            + " older matching entries; " + older + " older still remain."
                        : "These are the newest " + scan.Entries.Count.ToString(CultureInfo.InvariantCulture) + " of "
                            + scan.Matched.ToString(CultureInfo.InvariantCulture) + " matching entries; " + older
                            + " older ones remain.")
                    + " For the next page call again with resume_token=nextToken and the same filters, and page until "
                    + "nextToken is absent.");
            }
            else if (resumed)
            {
                advice.Add("This is the last page: no older entry matches.");
            }
            else if (scan.Matched == 0 && scan.LinesScanned > 0)
            {
                advice.Add(operationFiltered && scan.OperationsSeen.Count > 0
                    ? "No entry matched. Operations this log does contain: " + string.Join(", ", scan.OperationsSeen) + "."
                    : "No entry matched these filters.");
            }

            long unparsable = scan.MalformedLines - scan.ChecksumFailures;
            if (unparsable > 0)
            {
                advice.Add(unparsable.ToString(CultureInfo.InvariantCulture) + " line(s) of the log are not in the "
                    + "format this server writes and were skipped - an older version's unstructured lines, or a line "
                    + "damaged by a crash. They are counted, never guessed at.");
            }

            if (scan.ChecksumFailures > 0)
            {
                advice.Add(scan.ChecksumFailures.ToString(CultureInfo.InvariantCulture) + " line(s) failed their checksum - "
                    + "cut short by a crash and joined to the next line, overwritten, or edited - and were left out "
                    + "(damagedLines). Whatever they recorded cannot be trusted.");
            }

            if (scan.MissingLines > 0)
            {
                advice.Add(scan.MissingLines.ToString(CultureInfo.InvariantCulture) + " line(s) are MISSING from the log by "
                    + "the writers' own numbering (sequenceGaps): every writer numbers its lines in this file from 1, and "
                    + "these numbers never arrived - a write that failed, or a crash. Whatever they recorded is not in this "
                    + "answer, so do not read an absence here as proof that something did not happen.");
            }

            if (scan.UnverifiedLines > 0)
            {
                advice.Add(scan.UnverifiedLines.ToString(CultureInfo.InvariantCulture) + " line(s) were written before lines "
                    + "carried a checksum, so they are returned unverified.");
            }

            if (scan.LinesWithoutWriterLock > 0)
            {
                advice.Add(scan.LinesWithoutWriterLock.ToString(CultureInfo.InvariantCulture) + " line(s) were written "
                    + "without the writers' lock (it timed out or could not be taken), so their place in the order is not "
                    + "guaranteed; their content is checksummed like any other line.");
            }

            if (scan.IncompleteLastLine)
            {
                advice.Add("The log's last line was still being written when it was read (or a crash cut it short), so it "
                    + "was left out. Call again to include it.");
            }

            List<AuditLogEntryView> entries = new List<AuditLogEntryView>(scan.Entries.Count);
            foreach (AuditLogEntry entry in scan.Entries)
            {
                Dictionary<string, string> fields = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (KeyValuePair<string, string> field in entry.Fields)
                {
                    // The first one counts. The server never writes a field twice in a line.
                    if (!fields.ContainsKey(field.Key))
                    {
                        fields.Add(field.Key, field.Value);
                    }
                }

                entries.Add(new AuditLogEntryView
                {
                    Utc = entry.TimestampUtc,
                    Operation = entry.Operation,
                    Pid = entry.Pid,
                    Fields = fields,
                });
            }

            return new AuditLogOutcome
            {
                Path = path,
                Entries = entries,
                Returned = entries.Count,
                Matched = scan.Matched,
                Truncated = scan.OlderMatches > 0,
                OlderMatches = scan.OlderMatches > 0 ? scan.OlderMatches : (long?)null,
                NextToken = nextToken,
                LinesScanned = scan.LinesScanned,
                MalformedLines = scan.MalformedLines > 0 ? scan.MalformedLines : (long?)null,
                DamagedLines = scan.ChecksumFailures > 0 ? scan.ChecksumFailures : (long?)null,
                MissingLines = scan.MissingLines > 0 ? scan.MissingLines : (long?)null,
                SequenceGaps = DescribeAuditGaps(scan),
                UnverifiedLines = scan.UnverifiedLines > 0 ? scan.UnverifiedLines : (long?)null,
                LinesWithoutWriterLock = scan.LinesWithoutWriterLock > 0 ? scan.LinesWithoutWriterLock : (long?)null,
                IncompleteLastLine = scan.IncompleteLastLine ? true : (bool?)null,
                LogMissing = scan.FileFound ? (bool?)null : true,
                Advice = advice.Count > 0 ? advice : null,
            };
        }

        /// <summary>
        /// The gaps in words, such as "pid 4242 run 0a1b2c3d: seq 17-19 (3 lines)", at most
        /// <see cref="AuditLogGapsShown"/>, and a last line when there are more. Null when there are none.
        /// </summary>
        internal static IReadOnlyList<string>? DescribeAuditGaps(AuditLogScan scan)
        {
            if (scan.Gaps.Count == 0)
            {
                return null;
            }

            List<string> gaps = new List<string>();
            foreach (AuditLogGap gap in scan.Gaps.Take(AuditLogGapsShown))
            {
                gaps.Add("pid " + gap.Pid.ToString(CultureInfo.InvariantCulture) + " run " + gap.Run + ": seq "
                    + gap.FirstMissing.ToString(CultureInfo.InvariantCulture)
                    + (gap.Count > 1 ? "-" + gap.LastMissing.ToString(CultureInfo.InvariantCulture) : string.Empty)
                    + " (" + gap.Count.ToString(CultureInfo.InvariantCulture) + (gap.Count == 1 ? " line)" : " lines)"));
            }

            if (scan.Gaps.Count > AuditLogGapsShown || scan.Gaps.Count >= AuditLogReader.GapsCap)
            {
                gaps.Add("more runs are missing than are listed here; missingLines counts every missing line");
            }

            return gaps;
        }

        /// <summary>
        /// Reads the <c>operation</c> of audit_log: names with commas between them, each with <c>*</c> at its end for a
        /// family. Null when there is none. A name that no line can have is refused, so that a typing mistake is not
        /// taken for an operation without lines.
        /// </summary>
        internal static IReadOnlyList<string>? ParseAuditOperations(string? operation)
        {
            if (string.IsNullOrWhiteSpace(operation))
            {
                return null;
            }

            List<string> patterns = new List<string>();
            foreach (string part in operation!.Split(','))
            {
                string pattern = part.Trim();
                if (pattern.Length == 0)
                {
                    continue;
                }

                string name = pattern.EndsWith("*", StringComparison.Ordinal) ? pattern.Substring(0, pattern.Length - 1) : pattern;
                foreach (char c in name)
                {
                    if (!char.IsLetterOrDigit(c) && c != '_' && c != '-')
                    {
                        throw new ArgumentException(
                            "operation '" + pattern + "' is not an operation name: names are letters, digits, '_' and '-', "
                            + "with an optional trailing * for a family (send* matches every send step). Separate several "
                            + "with commas.");
                    }
                }

                patterns.Add(pattern);
            }

            return patterns.Count > 0 ? patterns : null;
        }

        /// <summary>
        /// Reads the <c>entry_id</c> of audit_log: a whole EntryID in hex, or null when there is none. The id of a hit
        /// is refused: to follow it, Outlook can be needed, which this tool never asks.
        /// </summary>
        internal static string? ParseAuditEntryId(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return null;
            }

            string id = entryId!.Trim();
            if (id.Length > 1 && (id[0] == 'h' || id[0] == 'H') && id.Skip(1).All(char.IsDigit))
            {
                throw new ArgumentException(
                    "entry_id takes an EntryID, not a hit id: '" + id + "' names a search result of one session, and the "
                    + "audit log records EntryIDs. read the hit (or take entryId from the result that created the item) "
                    + "and pass that.");
            }

            if (id.Length < MailService.MinRawEntryIdHexChars || id.Length % 2 != 0 || !Hex.IsAllDigits(id))
            {
                throw new ArgumentException(
                    "entry_id must be a full EntryID in hex (at least "
                    + MailService.MinRawEntryIdHexChars.ToString(CultureInfo.InvariantCulture)
                    + " hex digits), as read, the draft tools and move results return it.");
            }

            return id;
        }
    }
}
