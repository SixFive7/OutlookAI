using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.Linq;

using Microsoft.Win32;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The registry values behind <see cref="LeftOutMailboxesRegistry"/>, which a test replaces.</summary>
    public interface ILeftOutMailboxValues
    {
        /// <summary>Every value that is a list of lines, by its name. Never throws: what does not read is not there.</summary>
        IReadOnlyDictionary<string, string[]> ReadAll();

        /// <summary>Writes one, whole. Throws when it could not be written.</summary>
        void Write(string name, string[] lines);

        /// <summary>
        /// Deletes one. Of several callers at the same moment, in one process or in several, true for the one that took it
        /// away; false when it was not there. Throws when it could not be deleted.
        /// </summary>
        bool Delete(string name);
    }

    /// <summary>
    /// The mailboxes left out of searches (question 270), under <see cref="AddInServerContract.LeftOutKeyPath"/>: the list
    /// the mail server of every session and OutlookAI Settings share. What does not read as a mark is skipped, so nothing
    /// that stands there can stop a search.
    /// </summary>
    public sealed class LeftOutMailboxesRegistry : ILeftOutMailboxes
    {
        private readonly ILeftOutMailboxValues _values;

        /// <summary>The list of the user this runs as.</summary>
        public LeftOutMailboxesRegistry()
            : this(new HkcuLeftOutMailboxValues())
        {
        }

        /// <summary>The list in <paramref name="values"/>.</summary>
        public LeftOutMailboxesRegistry(ILeftOutMailboxValues values)
        {
            _values = values ?? throw new ArgumentNullException(nameof(values));
        }

        /// <inheritdoc/>
        public IReadOnlyList<LeftOutMailbox> Read()
        {
            return _values.ReadAll()
                .Select(value => Parse(value.Key, value.Value))
                .OfType<LeftOutMailbox>()
                .OrderBy(mailbox => mailbox.Name, StringComparer.OrdinalIgnoreCase)
                .ThenBy(mailbox => mailbox.StoreEntryId, StringComparer.Ordinal)
                .ToList();
        }

        /// <summary>
        /// Leaves one out from now on; one that is left out already keeps its date. Throws when it could not be written:
        /// nobody is to be told that a mailbox is left out when it is not.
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
            List<string> lines = new List<string>
            {
                Line(AddInServerContract.LeftOutNameField, mailbox.Name),
                Line(AddInServerContract.LeftOutReasonField, mailbox.Reason),
                Line(AddInServerContract.LeftOutSinceField, since.ToString("o", CultureInfo.InvariantCulture)),
            };
            if (!string.IsNullOrWhiteSpace(mailbox.UserDirection))
            {
                lines.Add(Line(AddInServerContract.LeftOutUserDirectionField, mailbox.UserDirection!));
            }

            _values.Write(id, lines.ToArray());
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
                return _values.Delete(NameOf(storeEntryId));
            }
            catch (Exception ex)
            {
                // The mark stands, so the mailbox is still left out: that is what the caller hears.
                Debug.WriteLine("LeftOutMailboxesRegistry.TakeBack: " + ex.Message);
                return false;
            }
        }

        private static bool IsStoreId(string? storeEntryId) => Hex.TryDecode(storeEntryId, out _) || UnopenedMailbox.PlaceOf(storeEntryId) != null;

        /// <summary>A value's name is the store id itself: a name may have 16,383 characters, and an id with a file's path in it has some 1,200.</summary>
        private static string NameOf(string storeEntryId) => storeEntryId.ToUpperInvariant();

        // Windows ends a line at a NUL, so one in a name would cut off what comes after it.
        private static string Line(string field, string value) => field + "=" + value.Replace('\0', ' ');

        private static LeftOutMailbox? Parse(string storeEntryId, string[] lines)
        {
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
                    UserDirection = Field(lines, AddInServerContract.LeftOutUserDirectionField),
                }
                : null;
        }

        private static string? Field(string[] lines, string field)
        {
            string start = field + "=";
            return lines.FirstOrDefault(line => line != null && line.StartsWith(start, StringComparison.Ordinal))?.Substring(start.Length);
        }
    }

    /// <summary>The values in the registry of the user this runs as.</summary>
    public sealed class HkcuLeftOutMailboxValues : ILeftOutMailboxValues
    {
        /// <inheritdoc/>
        public IReadOnlyDictionary<string, string[]> ReadAll()
        {
            Dictionary<string, string[]> values = new Dictionary<string, string[]>(StringComparer.OrdinalIgnoreCase);
            try
            {
                using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.LeftOutKeyPath))
                {
                    foreach (string name in key?.GetValueNames() ?? Array.Empty<string>())
                    {
                        if (key!.GetValue(name) is string[] lines)
                        {
                            values[name] = lines;
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Debug.WriteLine("HkcuLeftOutMailboxValues.ReadAll: " + ex.Message);
            }

            return values;
        }

        /// <inheritdoc/>
        public void Write(string name, string[] lines)
        {
            using (RegistryKey? key = Registry.CurrentUser.CreateSubKey(AddInServerContract.LeftOutKeyPath))
            {
                if (key == null)
                {
                    throw new InvalidOperationException("Could not open HKCU\\" + AddInServerContract.LeftOutKeyPath + " for writing.");
                }

                key.SetValue(name, lines, RegistryValueKind.MultiString);
            }
        }

        /// <inheritdoc/>
        public bool Delete(string name)
        {
            using (RegistryKey? key = Registry.CurrentUser.OpenSubKey(AddInServerContract.LeftOutKeyPath, writable: true))
            {
                if (key == null)
                {
                    return false;
                }

                try
                {
                    key.DeleteValue(name, throwOnMissingValue: true);
                    return true;
                }
                catch (ArgumentException)
                {
                    // Windows' own answer that the value is not there, which every caller but the first one gets.
                    return false;
                }
            }
        }
    }
}
