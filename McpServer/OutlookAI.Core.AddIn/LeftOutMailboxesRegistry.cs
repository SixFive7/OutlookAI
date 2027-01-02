// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The mailboxes left out of searches, under <see cref="AddInServerContract.LeftOutKeyPath"/>: the mail server of every
    /// session and OutlookAI Settings share this list. What does not read as a mark is skipped, so nothing that stands there
    /// can stop a search.
    /// </summary>
    public sealed class LeftOutMailboxesRegistry : ILeftOutMailboxes
    {
        private readonly IWindowsRegistry _registry;

        /// <summary>The list of the user this runs as.</summary>
        public LeftOutMailboxesRegistry()
            : this(WindowsRegistry.Live)
        {
        }

        /// <summary>The list in <paramref name="registry"/>.</summary>
        public LeftOutMailboxesRegistry(IWindowsRegistry registry)
        {
            _registry = registry ?? throw new ArgumentNullException(nameof(registry));
        }

        /// <inheritdoc/>
        public IReadOnlyList<LeftOutMailbox> Read()
        {
            return _registry.TryValueNames(AddInServerContract.LeftOutKeyPath)
                .Select(name => Parse(name, _registry.TryRead(AddInServerContract.LeftOutKeyPath, name) as string[]))
                .OfType<LeftOutMailbox>()
                .OrderBy(mailbox => mailbox.Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(mailbox => mailbox.StoreEntryId, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// Leaves one out from now on; one that is left out already keeps its date. Throws when it could not be written, so
        /// that nobody hears that a mailbox is left out when it is not.
        /// </summary>
        public void LeaveOut(LeftOutMailbox mailbox)
        {
            if (mailbox == null)
            {
                throw new ArgumentNullException(nameof(mailbox));
            }

            if (!IsStoreId(mailbox.StoreEntryId))
            {
                throw new ArgumentException("A mailbox is left out by its store id, in hex, or by its place when Outlook does not open it.", nameof(mailbox));
            }

            string id = NameOf(mailbox.StoreEntryId);
            DateTime since = DateTime.SpecifyKind(Read().Of(id)?.SinceUtc ?? mailbox.SinceUtc, DateTimeKind.Utc);
            _registry.Write(AddInServerContract.LeftOutKeyPath, id, new[]
            {
                Line(AddInServerContract.LeftOutNameField, mailbox.Name),
                Line(AddInServerContract.LeftOutReasonField, mailbox.Reason),
                Line(AddInServerContract.LeftOutSinceField, since.ToString("o", CultureInfo.InvariantCulture)),
            });
        }

        /// <inheritdoc/>
        public bool TakeBack(string storeEntryId)
        {
            if (!IsStoreId(storeEntryId))
            {
                return false;
            }

            try
            {
                return _registry.Delete(AddInServerContract.LeftOutKeyPath, NameOf(storeEntryId));
            }
            catch (Exception ex)
            {
                // The mark stands, so the mailbox is still left out: that is what the caller hears.
                Debug.WriteLine("LeftOutMailboxesRegistry.TakeBack: " + ex.Message);
                return false;
            }
        }

        /// <inheritdoc/>
        public bool TakeBackNow(string storeEntryId)
        {
            return !IsStoreId(storeEntryId) || _registry.TryDelete(AddInServerContract.LeftOutKeyPath, NameOf(storeEntryId));
        }

        private static bool IsStoreId(string? storeEntryId) => Hex.TryDecode(storeEntryId, out _) || UnopenedMailbox.PlaceOf(storeEntryId) != null;

        /// <summary>
        /// A value's name is the store id itself: Windows allows 16,383 characters, and an id with a file's path in it has
        /// some 1,200.
        /// </summary>
        private static string NameOf(string storeEntryId) => storeEntryId.ToUpperInvariant();

        // Windows ends a line at a NUL, so one in a name would cut off what comes after it.
        private static string Line(string field, string value) => field + "=" + value.Replace('\0', ' ');

        private static LeftOutMailbox? Parse(string storeEntryId, string[]? lines)
        {
            if (lines == null)
            {
                return null;
            }

            string? name = Field(lines, AddInServerContract.LeftOutNameField);
            string? reason = Field(lines, AddInServerContract.LeftOutReasonField);
            return IsStoreId(storeEntryId) && !string.IsNullOrWhiteSpace(name) && !string.IsNullOrWhiteSpace(reason)
                && DateTime.TryParse(
                    Field(lines, AddInServerContract.LeftOutSinceField), CultureInfo.InvariantCulture,
                    DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out DateTime since)
                ? new LeftOutMailbox
                {
                    StoreEntryId = NameOf(storeEntryId),
                    Name = name!,
                    Reason = reason!,
                    SinceUtc = since,
                }
                : null;
        }

        private static string? Field(string[] lines, string field)
        {
            string start = field + "=";
            return lines.FirstOrDefault(line => line != null && line.StartsWith(start, StringComparison.Ordinal))?.Substring(start.Length);
        }
    }
}
