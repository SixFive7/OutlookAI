// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Security.Cryptography;
using System.Text;

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// One <c>update_draft</c> whose outcome nobody can state, with what a repeat of it needs to finish it.
    /// </summary>
    public sealed class DraftUpdateIntent
    {
        public DraftUpdateIntent(string key, string entryId, ComDraftUpdateResume preImage, DateTime issuedUtc)
        {
            Key = key;
            EntryId = entryId;
            PreImage = preImage;
            IssuedUtc = issuedUtc;
        }

        /// <summary>This draft and this exact request (<see cref="DraftUpdateIntents.KeyFor"/>).</summary>
        public string Key { get; }

        public string EntryId { get; }

        /// <summary>The draft before the first attempt touched it.</summary>
        public ComDraftUpdateResume PreImage { get; }

        /// <summary>By <see cref="MonotonicClock"/>: only its age counts.</summary>
        public DateTime IssuedUtc { get; }
    }

    /// <summary>
    /// What a call of <c>update_draft</c> was going to do, written down before it starts. When the answer stays out, a
    /// repeat of the same request finishes the remaining steps, and nothing is done twice.
    /// <para>
    /// <b>Why it is in this process and not on the draft.</b> What goes wrong is that the time limit runs out and the
    /// COM host process is ended, and only that process can write to the draft. A mark on the draft would be lost in
    /// the same way, would need a second write to take it off, and would put the server's bookkeeping in the user's
    /// mail.
    /// </para>
    /// <para>
    /// <b>Why it is not kept on disk.</b> A server that starts has not read the draft as it was before, so it cannot go
    /// on from there. Without a record the caller hears that the outcome is unknown and that the draft is to be read.
    /// </para>
    /// <para>
    /// <b>What counts as a repeat.</b> Exactly the same request for the same draft, while the outcome of the earlier
    /// attempt is unknown. A call that answered, with an update or a refusal, settles its record, so the same call
    /// after it is a new update. Any other update of the draft drops the record, because the draft is then another one
    /// than it describes.
    /// </para>
    /// </summary>
    public sealed class DraftUpdateIntents
    {
        /// <summary>
        /// How long a record can still be used. The longer it stands, the more likely the user has changed the draft in
        /// Outlook, and finishing the update would then start from a draft that is gone. Ten minutes is twice the time
        /// limit of the calls <c>update_draft</c> makes (<see cref="ComOperationBudgets.OperationDeadlineMs"/>), so it
        /// covers an agent that repeats the call that just failed.
        /// </summary>
        public static readonly TimeSpan DefaultTimeToLive = TimeSpan.FromMinutes(10);

        /// <summary>The oldest record goes when there are more.</summary>
        public const int Capacity = 32;

        private readonly object _lock = new object();
        private readonly Dictionary<string, DraftUpdateIntent> _pending = new Dictionary<string, DraftUpdateIntent>(StringComparer.Ordinal);
        private readonly Func<DateTime> _utcNow;

        public DraftUpdateIntents()
            : this(DefaultTimeToLive, null)
        {
        }

        /// <summary>
        /// A store with its own time limit and clock, for the tests. The default clock is <see cref="MonotonicClock"/>:
        /// when the system clock is set back, <see cref="DateTime.UtcNow"/> would keep old records usable.
        /// </summary>
        public DraftUpdateIntents(TimeSpan timeToLive, Func<DateTime>? utcNowProvider = null)
        {
            if (timeToLive <= TimeSpan.Zero)
            {
                throw new ArgumentOutOfRangeException(nameof(timeToLive), "Intent time-to-live must be positive.");
            }

            TimeToLive = timeToLive;
            _utcNow = utcNowProvider ?? (() => MonotonicClock.UtcNow);
        }

        public TimeSpan TimeToLive { get; }

        /// <summary>For the tests.</summary>
        public int PendingCount
        {
            get
            {
                lock (_lock)
                {
                    return _pending.Count;
                }
            }
        }

        /// <summary>
        /// What makes one request the same as another. The server works it out, so that a repeat is known for one
        /// without the caller doing anything: the caller is often an agent that sends the failed call again. A key from
        /// the caller could also give two different requests one identity.
        /// <para>
        /// Everything the request asks is in it, in a fixed order, so that one changed character of the text, one more
        /// recipient or another file makes another request.
        /// </para>
        /// </summary>
        public static string KeyFor(
            string entryId,
            ComDraftBody? body,
            string? subject,
            IReadOnlyList<string>? to,
            IReadOnlyList<string>? cc,
            IReadOnlyList<string>? bcc,
            int? importance,
            bool? requestReadReceipt,
            ComSignatureOverride? signature,
            IReadOnlyList<string> attachmentPaths,
            IReadOnlyList<string> removeNames,
            bool display)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryId));
            }

            StringBuilder canonical = new StringBuilder(256);
            canonical.Append("entry=").Append(entryId.Trim()).Append('\n');
            canonical.Append("bodyKind=").Append(body == null ? "none" : body.IsHtml ? "html" : "text").Append('\n');
            Append(canonical, "body", body == null ? null : body.IsHtml ? body.Html : body.Text);
            AppendList(canonical, "removeObjects", body?.Options.Remove);
            Append(canonical, "subject", subject);
            AppendList(canonical, "to", to);
            AppendList(canonical, "cc", cc);
            AppendList(canonical, "bcc", bcc);
            Append(canonical, "importance", importance?.ToString(CultureInfo.InvariantCulture));
            Append(canonical, "readReceipt", requestReadReceipt?.ToString());
            Append(canonical, "signature", signature?.Name);
            Append(canonical, "signaturePath", signature?.FilePath);
            Append(canonical, "signatureNone", signature != null && signature.None ? "1" : null);

            // In the order of the request: a repeat uses them up in that order, so another order is another request.
            AppendList(canonical, "attach", attachmentPaths);
            AppendList(canonical, "remove", removeNames);
            canonical.Append("display=").Append(display ? "1" : "0").Append('\n');

            return Hex.Sha256Lower(Encoding.UTF8.GetBytes(canonical.ToString()));
        }

        /// <summary>
        /// Records a request before its first attempt, and drops the other records of the same draft: after another
        /// update they describe a draft that is gone.
        /// </summary>
        public void Begin(string key, string entryId, ComDraftUpdateResume preImage)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                throw new ArgumentException("Intent key must not be blank.", nameof(key));
            }

            if (string.IsNullOrWhiteSpace(entryId))
            {
                throw new ArgumentException("EntryID must not be blank.", nameof(entryId));
            }

            if (preImage == null)
            {
                throw new ArgumentNullException(nameof(preImage));
            }

            DateTime now = _utcNow();
            lock (_lock)
            {
                PruneLocked(now);
                foreach (string stale in _pending
                    .Where(p => string.Equals(p.Value.EntryId, entryId, StringComparison.OrdinalIgnoreCase)
                        && !string.Equals(p.Key, key, StringComparison.Ordinal))
                    .Select(p => p.Key)
                    .ToList())
                {
                    _ = _pending.Remove(stale);
                }

                // A record of the same request stays as it is: it holds the draft before anything was done to it, and
                // reading the draft again would take in what the interrupted attempt did.
                if (_pending.ContainsKey(key))
                {
                    return;
                }

                if (_pending.Count >= Capacity)
                {
                    string oldest = _pending.OrderBy(p => p.Value.IssuedUtc).First().Key;
                    _ = _pending.Remove(oldest);
                }

                _pending[key] = new DraftUpdateIntent(key, entryId, preImage, now);
            }
        }

        /// <summary>
        /// The draft as it was before the first attempt, or null when this is not a repeat. The record stays, because
        /// the repeat can be interrupted too; only an answer settles it.
        /// </summary>
        public ComDraftUpdateResume? Resume(string key, string entryId)
        {
            if (string.IsNullOrWhiteSpace(key) || string.IsNullOrWhiteSpace(entryId))
            {
                return null;
            }

            DateTime now = _utcNow();
            lock (_lock)
            {
                PruneLocked(now);
                if (!_pending.TryGetValue(key, out DraftUpdateIntent? intent))
                {
                    return null;
                }

                return string.Equals(intent.EntryId, entryId, StringComparison.OrdinalIgnoreCase)
                    ? intent.PreImage
                    : null;
            }
        }

        /// <summary>The call answered, so there is nothing left to finish.</summary>
        public void Settle(string key)
        {
            if (string.IsNullOrWhiteSpace(key))
            {
                return;
            }

            lock (_lock)
            {
                _ = _pending.Remove(key);
            }
        }

        /// <summary>Drops every record of a draft, because it was discarded or has another EntryID now.</summary>
        public void Forget(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return;
            }

            lock (_lock)
            {
                foreach (string key in _pending
                    .Where(p => string.Equals(p.Value.EntryId, entryId, StringComparison.OrdinalIgnoreCase))
                    .Select(p => p.Key)
                    .ToList())
                {
                    _ = _pending.Remove(key);
                }
            }
        }

        private void PruneLocked(DateTime now)
        {
            foreach (string key in ExpiringEntries.ExpiredKeys(_pending, p => p.IssuedUtc, now, TimeToLive))
            {
                _ = _pending.Remove(key);
            }
        }

        /// <summary>
        /// Adds one value, with first whether it was given: for update_draft "leave this alone" and "set it to this"
        /// are different requests, whatever text the caller gives.
        /// </summary>
        private static void Append(StringBuilder canonical, string label, string? value)
        {
            _ = canonical.Append(label).Append('=');
            _ = value == null ? canonical.Append('0') : canonical.Append('1').Append('|').Append(value);
            _ = canonical.Append('\n');
        }

        /// <summary>Adds a list, with first whether it was given.</summary>
        private static void AppendList(StringBuilder canonical, string label, IReadOnlyList<string>? values)
        {
            if (values == null)
            {
                _ = canonical.Append(label).Append("=0").Append('\n');
                return;
            }

            _ = canonical.Append(label).Append("=1|")
                .Append(values.Count.ToString(CultureInfo.InvariantCulture)).Append('\n');
            foreach (string value in values)
            {
                _ = canonical.Append(label).Append('=').Append(value ?? string.Empty).Append('\n');
            }
        }
    }
}
