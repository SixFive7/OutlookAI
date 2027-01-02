// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// The drafts this server process made (new_draft, reply_draft, replyall_draft, forward_draft) or changed
    /// (update_draft), by EntryID. <c>discard_draft</c> refuses every other item, so it cannot reach a mail that came
    /// in or went out, nor a draft this process never touched. A draft the user wrote is in here once update_draft
    /// changed it.
    /// <para>
    /// An EntryID changes when an item moves, so an item is registered by the id it has after the operation:
    /// <see cref="Replace"/> follows a change to the draft, and <see cref="Follow"/> a move.
    /// </para>
    /// <para>
    /// It is kept in memory only: a new process must not inherit the right to discard what it cannot vouch for.
    /// </para>
    /// </summary>
    public sealed class ServerDraftRegistry
    {
        /// <summary>Maximum remembered drafts; the oldest registration is evicted beyond it.</summary>
        public const int Capacity = 512;

        private readonly object _lock = new object();
        private readonly Dictionary<string, LinkedListNode<string>> _index =
            new Dictionary<string, LinkedListNode<string>>(StringComparer.OrdinalIgnoreCase);
        private readonly LinkedList<string> _order = new LinkedList<string>();
        private readonly Dictionary<string, IReadOnlyList<string>> _tables =
            new Dictionary<string, IReadOnlyList<string>>(StringComparer.OrdinalIgnoreCase);

        /// <summary>How many drafts are remembered, for the tests.</summary>
        public int Count
        {
            get
            {
                lock (_lock)
                {
                    return _index.Count;
                }
            }
        }

        /// <summary>
        /// Records a draft this server made or changed. A blank id, of a draft that did not read back, adds nothing.
        /// </summary>
        public void Register(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return;
            }

            string key = entryId!.Trim();
            lock (_lock)
            {
                if (_index.TryGetValue(key, out LinkedListNode<string>? existing))
                {
                    _order.Remove(existing);
                    _order.AddLast(existing);
                    return;
                }

                LinkedListNode<string> node = _order.AddLast(key);
                _index[key] = node;
                while (_index.Count > Capacity)
                {
                    LinkedListNode<string>? oldest = _order.First;
                    if (oldest == null)
                    {
                        break;
                    }

                    _order.Remove(oldest);
                    _index.Remove(oldest.Value);
                    _tables.Remove(oldest.Value);
                }
            }
        }

        /// <summary>
        /// Registers a draft by the EntryID it has now, in place of the one it had. The new id is registered also when
        /// the old one was not known, so that what an update just wrote can always be discarded.
        /// </summary>
        public void Replace(string? oldEntryId, string? newEntryId)
        {
            if (!string.IsNullOrWhiteSpace(oldEntryId)
                && !string.Equals(oldEntryId, newEntryId, StringComparison.OrdinalIgnoreCase))
            {
                IReadOnlyList<string> tables = TablesOf(oldEntryId);
                Forget(oldEntryId);
                Register(newEntryId);
                RememberTables(newEntryId, tables);
                return;
            }

            Register(newEntryId);
        }

        /// <summary>
        /// Follows a mail that was moved: when it is a draft of this server it stays one under its new EntryID. Any other
        /// mail does not become one by being moved.
        /// </summary>
        public void Follow(string? oldEntryId, string? newEntryId)
        {
            if (Contains(oldEntryId))
            {
                Replace(oldEntryId, newEntryId);
            }
        }

        /// <summary>
        /// Remembers which tables of a registered draft came from this server's own HTML body, as
        /// <see cref="AddIn.TableContent"/> knows them, in place of what was remembered before: the next body replaces
        /// those, and every other table in the draft is somebody else's and stays.
        /// </summary>
        public void RememberTables(string? entryId, IReadOnlyList<string> tables)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return;
            }

            string key = entryId!.Trim();
            lock (_lock)
            {
                _tables.Remove(key);
                if (tables.Count > 0 && _index.ContainsKey(key))
                {
                    _tables[key] = tables;
                }
            }
        }

        /// <summary>The tables <see cref="RememberTables"/> holds for a draft; none for one this session did not write one into.</summary>
        public IReadOnlyList<string> TablesOf(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return Array.Empty<string>();
            }

            lock (_lock)
            {
                return _tables.TryGetValue(entryId!.Trim(), out IReadOnlyList<string>? tables) ? tables : Array.Empty<string>();
            }
        }

        /// <summary>True when this server process created or last updated that draft.</summary>
        public bool Contains(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return false;
            }

            lock (_lock)
            {
                return _index.ContainsKey(entryId!.Trim());
            }
        }

        /// <summary>Drops a draft.</summary>
        public void Forget(string? entryId)
        {
            if (string.IsNullOrWhiteSpace(entryId))
            {
                return;
            }

            lock (_lock)
            {
                if (_index.TryGetValue(entryId!.Trim(), out LinkedListNode<string>? node))
                {
                    _order.Remove(node);
                    _index.Remove(node.Value);
                    _tables.Remove(node.Value);
                }
            }
        }
    }
}
