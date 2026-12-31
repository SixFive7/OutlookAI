// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Contacts
{
    /// <summary>One run of changes to contacts, as its journal tells it.</summary>
    internal sealed class ContactRun
    {
        /// <summary>Its name: its moment in UTC and a few random characters.</summary>
        public string Name { get; set; } = string.Empty;

        /// <summary>When it started, UTC.</summary>
        public DateTime StartedUtc { get; set; }

        /// <summary>The run it undoes; null for a run of changes.</summary>
        public string? Undoes { get; set; }

        /// <summary>Its entries, in the order they were carried out.</summary>
        public List<ContactRunEntry> Entries { get; } = new List<ContactRunEntry>();
    }

    /// <summary>One entry of a run that was about to be written.</summary>
    internal sealed class ContactRunEntry
    {
        /// <summary>The number of the entry in the call; in a run that undoes another, the number of the entry it undoes.</summary>
        public int Entry { get; set; }

        /// <summary>What was asked: one of <see cref="ContactActions"/>.</summary>
        public string Action { get; set; } = string.Empty;

        /// <summary>The contact as it was; null for one that is created.</summary>
        public ContactState? Before { get; set; }

        /// <summary>The fields that were set, by name.</summary>
        public IReadOnlyDictionary<string, string> Asked { get; set; } = new Dictionary<string, string>();

        /// <summary>The path of the folder it was created in or moved to.</summary>
        public string? Target { get; set; }

        /// <summary>Its copy; null for one that is created.</summary>
        public ComContactCopy? Copy { get; set; }

        /// <summary>
        /// What became of it, in the words of <see cref="MutationOutcome"/>. Unknown until the line after the write stands: a run
        /// that was cut off in the middle of it does not say.
        /// </summary>
        public string Outcome { get; set; } = MutationOutcome.Unknown;

        /// <summary>The contact as the entry left it; null when it did not write, or that is not known.</summary>
        public ContactState? After { get; set; }

        /// <summary>The id it has since, when it was written and could not be read back, so that <see cref="After"/> is not known.</summary>
        public string? WrittenEntryId { get; set; }
    }

    /// <summary>What an entry of a run does.</summary>
    internal static class ContactActions
    {
        public const string Create = "create";
        public const string Change = "change";
        public const string Move = "move";
        public const string Delete = "delete";

        /// <summary>
        /// Takes a contact out of Deleted Items: what an undo does to a delete. A word of its own, because undoing it is a delete:
        /// nothing else puts a contact there.
        /// </summary>
        public const string Undelete = "undelete";

        /// <summary>All that can be asked, in the order the tool names them.</summary>
        public static readonly IReadOnlyList<string> All = new[] { Create, Change, Move, Delete };
    }

    /// <summary>
    /// The journal of a run: a first line for the run itself, a line before each write and a line after it, each one JSON object. So
    /// a run that was cut off can be undone as far as it went. Pure; <see cref="ContactCopies"/> writes the lines.
    /// </summary>
    internal static class ContactJournal
    {
        /// <summary>The line a run begins with.</summary>
        public static string RunLine(string run, string? undoes)
        {
            return Write(new Dictionary<string, object?> { ["run"] = run, ["undoes"] = undoes });
        }

        /// <summary>The line before a write.</summary>
        public static string BeforeLine(ContactRunEntry entry)
        {
            return Write(new Dictionary<string, object?>
            {
                ["entry"] = entry.Entry,
                ["action"] = entry.Action,
                ["before"] = Fields(entry.Before),
                ["asked"] = entry.Asked,
                ["target"] = entry.Target,
                ["message"] = entry.Copy?.MessageFile,
                ["notes"] = entry.Copy?.NotesFile,
                ["photo"] = entry.Copy?.PhotoFile,
            });
        }

        /// <summary>The line after a write.</summary>
        public static string AfterLine(ContactRunEntry entry)
        {
            return Write(new Dictionary<string, object?>
            {
                ["entry"] = entry.Entry,
                ["outcome"] = entry.Outcome,
                ["after"] = Fields(entry.After),
                ["writtenEntryId"] = entry.WrittenEntryId,
            });
        }

        /// <summary>Reads a journal. A line that was cut off is left out: what it announces was not begun, or is not known.</summary>
        public static ContactRun Read(string run, DateTime startedUtc, IEnumerable<string> lines)
        {
            ContactRun read = new ContactRun { Name = run, StartedUtc = startedUtc };
            foreach (string line in lines)
            {
                object? values;
                try
                {
                    values = JsonTree.Parse(line);
                }
                catch (FormatException)
                {
                    continue;
                }

                if (JsonTree.Text(values, "run") != null)
                {
                    read.Undoes = JsonTree.Text(values, "undoes");
                }
                else if (JsonTree.Text(values, "action") is string action)
                {
                    string? message = JsonTree.Text(values, "message");
                    read.Entries.Add(new ContactRunEntry
                    {
                        Entry = JsonTree.Integer(values, "entry") ?? 0,
                        Action = action,
                        Before = State(JsonTree.Member(values, "before")),
                        Asked = Texts(JsonTree.Member(values, "asked")),
                        Target = JsonTree.Text(values, "target"),
                        Copy = message == null ? null : new ComContactCopy(message, JsonTree.Text(values, "notes"), JsonTree.Text(values, "photo")),
                    });
                }
                else if (read.Entries.LastOrDefault(e => e.Entry == JsonTree.Integer(values, "entry")) is ContactRunEntry entry)
                {
                    entry.Outcome = JsonTree.Text(values, "outcome") ?? MutationOutcome.Unknown;
                    entry.After = State(JsonTree.Member(values, "after"));
                    entry.WrittenEntryId = JsonTree.Text(values, "writtenEntryId");
                }
            }

            return read;
        }

        private static Dictionary<string, object?>? Fields(ContactState? state)
        {
            return state == null
                ? null
                : new Dictionary<string, object?>
                {
                    ["entryId"] = state.EntryId,
                    ["storeEntryId"] = state.StoreEntryId,
                    ["folderEntryId"] = state.FolderEntryId,
                    ["folder"] = state.Folder,
                    ["store"] = state.Store,
                    ["inDeletedItems"] = state.InDeletedItems,
                    ["photo"] = state.HasPhoto,
                    ["photoBytes"] = state.PhotoBytes,
                    ["formattedNotes"] = state.FormattedNotes,
                    ["facts"] = state.Facts,
                    ["unread"] = state.Unread,
                };
        }

        private static ContactState? State(object? values)
        {
            return values == null
                ? null
                : new ContactState
                {
                    EntryId = JsonTree.Text(values, "entryId") ?? string.Empty,
                    StoreEntryId = JsonTree.Text(values, "storeEntryId"),
                    FolderEntryId = JsonTree.Text(values, "folderEntryId"),
                    Folder = JsonTree.Text(values, "folder"),
                    Store = JsonTree.Text(values, "store"),
                    InDeletedItems = JsonTree.Member(values, "inDeletedItems") is true,
                    HasPhoto = JsonTree.Member(values, "photo") is true,
                    PhotoBytes = JsonTree.Integer(values, "photoBytes"),
                    FormattedNotes = JsonTree.Text(values, "formattedNotes"),
                    Facts = Texts(JsonTree.Member(values, "facts")),
                    Unread = JsonTree.Items(values, "unread").OfType<string>().ToList(),
                };
        }

        private static IReadOnlyDictionary<string, string> Texts(object? values)
        {
            return (values as Dictionary<string, object?> ?? new Dictionary<string, object?>())
                .Where(v => v.Value is string)
                .ToDictionary(v => v.Key, v => (string)v.Value!, StringComparer.Ordinal);
        }

        /// <summary>One value as JSON on one line; what is null in an object is left out.</summary>
        private static string Write(object? value)
        {
            switch (value)
            {
                case IReadOnlyDictionary<string, string> texts:
                    return "{" + string.Join(",", texts.Select(t => Write(t.Key) + ":" + Write(t.Value))) + "}";
                case IReadOnlyDictionary<string, object?> members:
                    return "{" + string.Join(",", members.Where(m => m.Value != null).Select(m => Write(m.Key) + ":" + Write(m.Value))) + "}";
                case IEnumerable<string> items:
                    return "[" + string.Join(",", items.Select(Write)) + "]";
                case bool yes:
                    return yes ? "true" : "false";
                case int number:
                    return number.ToString(CultureInfo.InvariantCulture);
                default:
                    return "\"" + JsonText.Escape((string)value!) + "\"";
            }
        }
    }
}
