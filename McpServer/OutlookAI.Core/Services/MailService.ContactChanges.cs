// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Audit;
using OutlookAI.Core.Com;
using OutlookAI.Core.Contacts;
using OutlookAI.Core.Mapi;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Changing contacts: <c>change_contacts</c> and <c>undo_contact_changes</c>. Both write through <see cref="WriteContact"/>:
    /// the contact is copied, a line says what is about to happen, it happens, and a line says what became of it. So everything
    /// that was written can be put back, by the lines and the copies.
    /// </summary>
    public sealed partial class MailService
    {
        /// <summary>What an entry of <c>changes</c> has to have, by its action; anything else it has is a mistake too.</summary>
        private static readonly IReadOnlyDictionary<string, string[]> ContactEntryNeeds = new Dictionary<string, string[]>(StringComparer.Ordinal)
        {
            [ContactActions.Create] = new[] { "folder_id", "fields" },
            [ContactActions.Change] = new[] { "id", "mark", "fields" },
            [ContactActions.Move] = new[] { "id", "mark", "folder_id" },
            [ContactActions.Delete] = new[] { "id", "mark" },
        };

        /// <summary>The runs of this user on the disk; a test gives one with its own clock.</summary>
        internal ContactCopies ContactCopies { get; set; } = new ContactCopies();

        /// <summary>
        /// Removes the copies of contacts that are past their time. The mail server does it when it starts, so that they also
        /// go when nobody changes a contact any more.
        /// </summary>
        public static void RemoveOldContactCopies()
        {
            new ContactCopies().RemoveOld();
        }

        /// <summary>
        /// Creates, changes, moves and deletes contacts, in the order given. Everything is checked first, and one fault refuses
        /// the whole call with nothing written. The first entry that is not done ends the run.
        /// </summary>
        public ContactChangesOutcome ChangeContacts(IReadOnlyList<ContactChangeRequest>? changes, IReadOnlyList<string>? sharedStoreIds = null)
        {
            if (changes == null || changes.Count == 0)
            {
                throw new ArgumentException("changes is required: the contacts to create, change, move or delete.", nameof(changes));
            }

            IReadOnlyList<ContactStep> steps = CheckContactChanges(changes, sharedStoreIds);
            _contactPages.Forget();
            ContactCopies.RemoveOld();
            ContactRunState run = new ContactRunState("change_contacts", undoes: null);
            foreach (ContactStep step in steps.TakeWhile(_ => run.StoppedAt == null))
            {
                ContactChangeView view = WriteContact(run, step);
                if (view.Error != null)
                {
                    run.StoppedAt ??= step.Entry;
                }

                run.Entries.Add(view);
            }

            (IReadOnlyList<ContactChangeView> shown, string? leftOut) = FitInAnswer(run.Entries);
            return new ContactChangesOutcome
            {
                Run = run.ToUndo,
                UndoUntil = run.UndoUntil,
                Done = run.Entries.Count(e => e.Done),
                Entries = shown,
                LeftOut = leftOut,
                NotAttempted = DescribeNotAttempted(run, steps.Skip(run.Entries.Count).Select(s => s.Entry).ToList()),
            };
        }

        /// <summary>The runs that can be undone, newest first. Nothing is changed.</summary>
        public ContactRunsOutcome ListContactRuns()
        {
            (IReadOnlyList<ContactRun> kept, int notRead) = ContactCopies.ReadAll();
            List<ContactRun> written = kept.Where(run => WrittenIn(run).Any()).ToList();
            return new ContactRunsOutcome
            {
                RunsNotRead = notRead == 0 ? (int?)null : notRead,
                Older = written.Count > ContactRunsShown ? written.Count - ContactRunsShown : (int?)null,
                Runs = written.Take(ContactRunsShown).Select(run =>
                {
                    int undone = WrittenIn(run).Count(e => LastAbout(kept, run, e).UndoneBy != null);
                    int notKnown = run.Entries.Count(e => e.Outcome == MutationOutcome.Unknown);
                    return new ContactRunView
                    {
                        Run = run.Name,
                        WhenUtc = run.StartedUtc,
                        UndoUntil = ContactCopies.KeptUntil(run.StartedUtc),
                        Undoes = run.Undoes,
                        Created = CountDone(run, ContactActions.Create),
                        Changed = CountDone(run, ContactActions.Change),
                        Moved = CountDone(run, ContactActions.Move) + CountDone(run, ContactActions.Undelete),
                        Deleted = CountDone(run, ContactActions.Delete),
                        NotKnown = notKnown == 0 ? (int?)null : notKnown,
                        Undone = undone == 0 ? null : undone == WrittenIn(run).Count() ? "all" : "part",
                    };
                }).ToList(),
            };
        }

        /// <summary>
        /// Puts back what one run did, the last entry first. A contact that is no longer what the run left is not touched, and
        /// the others go on. The undoing is a run of its own, so it can be undone too.
        /// </summary>
        public ContactUndoOutcome UndoContactChanges(string run)
        {
            _contactPages.Forget();
            ContactCopies.RemoveOld();
            ContactRun undone = ContactCopies.Read(run) ?? throw new ArgumentException(
                "There is no run '" + run + "' to undo: its copies were kept " + ContactCopies.KeptDays.ToString(CultureInfo.InvariantCulture)
                + " days, or the name is not right. Without run, undo_contact_changes gives the runs there are.", nameof(run));
            (IReadOnlyList<ContactRun> kept, int runsNotRead) = ContactCopies.ReadAll();
            List<ContactRunEntry> written = WrittenIn(undone).Reverse().ToList();
            if (written.Count == 0)
            {
                throw new OperationOutcomeException(MutationOutcome.Unchanged, "Run " + undone.Name + " changed nothing, so there is nothing to undo.");
            }

            if (written.All(e => LastAbout(kept, undone, e).UndoneBy != null))
            {
                string by = LastAbout(kept, undone, written[0]).UndoneBy!.Name;
                throw new OperationOutcomeException(
                    MutationOutcome.Unchanged, "Run " + undone.Name + " was undone already, by run " + by + ". To have its changes again, undo " + by + ".");
            }

            ContactRunState state = new ContactRunState("undo_contact_changes", undone.Name);
            ContactUndoState contacts = new ContactUndoState(kept, runsNotRead, written.Select(e => LeftAs(LastAbout(kept, undone, e).Last)));
            foreach (ContactRunEntry entry in written.TakeWhile(_ => state.StoppedAt == null))
            {
                ContactChangeView view = UndoEntry(state, contacts, entry, LastAbout(kept, undone, entry));
                view.Action = entry.Action;
                view.Contact = ContactNameOf((entry.Before ?? entry.After)?.Facts ?? entry.Asked);
                state.Entries.Add(view);
            }

            (IReadOnlyList<ContactChangeView> shown, string? leftOut) = FitInAnswer(state.Entries);
            return new ContactUndoOutcome
            {
                Undid = undone.Name,
                Run = state.ToUndo,
                UndoUntil = state.UndoUntil,
                Done = state.Entries.Count(e => e.Done),
                Entries = shown,
                LeftOut = leftOut,
                NotAttempted = DescribeNotAttempted(state, written.Skip(state.Entries.Count).Select(e => e.Entry).ToList()),
            };
        }

        // ------------------------------------------------------------------ the check before anything is written

        private IReadOnlyList<ContactStep> CheckContactChanges(IReadOnlyList<ContactChangeRequest> changes, IReadOnlyList<string>? sharedStoreIds)
        {
            List<string> faults = new List<string>();
            HashSet<string> sharedAllowed = new HashSet<string>(StringComparer.Ordinal);
            foreach (string storeId in sharedStoreIds ?? Array.Empty<string>())
            {
                try
                {
                    sharedAllowed.Add(StoreIdOf(ResolveStoreId(storeId, "shared_store_ids")) ?? storeId);
                }
                catch (ArgumentException ex)
                {
                    faults.Add("shared_store_ids: " + ex.Message);
                }
            }

            Dictionary<string, HeldContact> contacts = new Dictionary<string, HeldContact>(StringComparer.OrdinalIgnoreCase);
            Dictionary<string, ComContactFolder> folders = new Dictionary<string, ComContactFolder>(StringComparer.Ordinal);
            List<ContactStep> steps = new List<ContactStep>();
            bool unknownField = false;
            for (int i = 0; i < changes.Count; i++)
            {
                ContactChangeRequest asked = changes[i];
                ContactStep step = new ContactStep { Entry = i + 1 };
                List<string> own = new List<string>();
                CheckContactEntry(asked, step, contacts, folders, sharedAllowed, own, ref unknownField);
                faults.AddRange(own.Select(fault => "Entry " + (i + 1).ToString(CultureInfo.InvariantCulture) + ": " + fault));
                steps.Add(step);
            }

            if (unknownField)
            {
                faults.Add("The fields of a contact are " + FieldNames(f => f.OnContact) + " and " + ContactFields.Photo
                    + "; those of a contact group are " + FieldNames(f => f.OnGroup) + ".");
            }

            return faults.Count == 0
                ? steps
                : throw new OperationOutcomeException(MutationOutcome.Unchanged, "Nothing was written.\n" + string.Join("\n", faults));
        }

        private void CheckContactEntry(
            ContactChangeRequest asked,
            ContactStep step,
            Dictionary<string, HeldContact> contacts,
            Dictionary<string, ComContactFolder> folders,
            HashSet<string> sharedAllowed,
            List<string> faults,
            ref bool unknownField)
        {
            string? action = ContactActions.All.FirstOrDefault(a => string.Equals(a, asked?.Action?.Trim(), StringComparison.OrdinalIgnoreCase));
            if (asked == null || action == null)
            {
                faults.Add("action is one of: " + string.Join(", ", ContactActions.All) + ".");
                return;
            }

            step.Action = action;
            string[] needs = ContactEntryNeeds[action];
            List<string> given = new (string Name, bool Given)[]
            {
                ("id", !string.IsNullOrWhiteSpace(asked.Id)),
                ("mark", !string.IsNullOrWhiteSpace(asked.Mark)),
                ("folder_id", !string.IsNullOrWhiteSpace(asked.FolderId)),
                ("fields", asked.Fields?.Count > 0),
            }.Where(a => a.Given).Select(a => a.Name).ToList();
            faults.AddRange(needs.Except(given).Select(name => action + " needs " + name + "."));
            faults.AddRange(given.Except(needs).Select(name => action + " takes no " + name + "."));

            if (needs.Contains("id") && given.Contains("id"))
            {
                step.Contact = HoldContact(asked, contacts, sharedAllowed, faults);
            }

            if (needs.Contains("folder_id") && given.Contains("folder_id"))
            {
                try
                {
                    if (!folders.TryGetValue(asked.FolderId!, out ComContactFolder? folder))
                    {
                        folders[asked.FolderId!] = folder = OpenContactFolder(asked.FolderId!);
                    }

                    step.TargetEntryId = folder.EntryId;
                    step.TargetPath = PlaceOf(folder.Path, folder.StoreDisplayName);
                    CheckFolderMayBeWritten(folder, "The folder", sharedAllowed, faults);
                }
                catch (ArgumentException ex)
                {
                    faults.Add(ex.Message);
                }
            }

            if (needs.Contains("fields") && given.Contains("fields"))
            {
                CheckContactFields(asked.Fields!, step, faults, ref unknownField);
            }
        }

        /// <summary>The contact an entry is about, read once for the whole call: a second entry goes on with what the first left.</summary>
        private HeldContact? HoldContact(
            ContactChangeRequest asked, Dictionary<string, HeldContact> contacts, HashSet<string> sharedAllowed, List<string> faults)
        {
            if (!contacts.TryGetValue(asked.Id!, out HeldContact? held))
            {
                (ComContact? contact, string? problem) = OpenContact(asked.Id);
                if (contact == null)
                {
                    faults.Add(problem!);
                    return null;
                }

                // Under its entry id too: one contact can be asked for by its short id and by that.
                held = contacts.TryGetValue(contact.EntryId, out HeldContact? known) ? known : new HeldContact(contact);
                contacts[asked.Id!] = contacts[contact.EntryId] = held;
            }

            if (held.Now.ModifiedUtc == null)
            {
                faults.Add("Outlook does not say when this contact was last changed, so whether somebody changed it since it was read is not known. "
                    + "Read it again later.");
            }
            else if (!string.IsNullOrWhiteSpace(asked.Mark) && !string.Equals(asked.Mark!.Trim(), MarkOf(held.Now.ModifiedUtc), StringComparison.Ordinal))
            {
                faults.Add("The contact was changed after this mark. Read it again, and see whether the change is still right.");
            }

            if (held.Now.Folder == null)
            {
                faults.Add("Outlook does not say in which folder this contact is, so it could not be put back.");
            }
            else if (!held.Now.Folder.ForContacts && !held.Now.Folder.DeletedItems)
            {
                faults.Add("The contact is in '" + held.Now.Folder.Path + "', which is no contacts folder, and Outlook makes a mail of a contact that is "
                    + "put back there. So it is left as it is, until the user has moved it to a contacts folder in Outlook.");
            }
            else
            {
                CheckFolderMayBeWritten(held.Now.Folder, "The contact", sharedAllowed, faults);
            }

            return held;
        }

        private void CheckFolderMayBeWritten(ComContactFolder folder, string what, HashSet<string> sharedAllowed, List<string> faults)
        {
            if (folder.Hidden)
            {
                faults.Add(what + " is in a place Outlook keeps for itself. That is only read, not written.");
            }

            string? storeId = StoreIdForEntries(folder.StoreEntryId, folder.EntryId);
            if (folder.Shared && (storeId == null || !sharedAllowed.Contains(storeId)))
            {
                faults.Add(what + " is in '" + folder.StoreDisplayName + "', a mailbox of somebody else or a shared one. When the user wants "
                    + "it changed there, give shared_store_ids: [\"" + storeId + "\"].");
            }
        }

        private static void CheckContactFields(IReadOnlyDictionary<string, object?> asked, ContactStep step, List<string> faults, ref bool unknownField)
        {
            Dictionary<string, string> values = new Dictionary<string, string>(StringComparer.Ordinal);
            HashSet<string> seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            bool group = step.Contact?.Now.IsGroup
                ?? asked.Any(f => string.Equals(f.Key, ContactFields.GroupName, StringComparison.OrdinalIgnoreCase) && !Equals(f.Value, string.Empty));
            foreach (KeyValuePair<string, object?> given in asked)
            {
                ContactField? field = ContactFields.Find(given.Key);
                bool photo = string.Equals(given.Key, ContactFields.Photo, StringComparison.OrdinalIgnoreCase);
                if (field == null && !photo)
                {
                    faults.Add("There is no field '" + given.Key + "'.");
                    unknownField = true;
                    continue;
                }

                string name = field?.Name ?? ContactFields.Photo;
                string text = string.Empty;
                string? problem = !seen.Add(name) ? "is given twice."
                    : field?.Writable == false ? "can only be read."
                    : !(group ? field?.OnGroup ?? false : field?.OnContact ?? true) ? "is not a field of a contact" + (group ? " group." : ".")
                    : step.Contact?.Now.Unread.Contains(name) == true ? "is not given by Outlook now, so it could not be put back."
                    : null;
                if (problem == null)
                {
                    if (photo)
                    {
                        problem = ReadPhotoPath(given.Value, out text);
                    }
                    else if (!ContactValues.TryRead(field!, given.Value, out text, out string wrong))
                    {
                        problem = wrong;
                    }
                }

                if (problem != null)
                {
                    faults.Add(name + " " + problem);
                    continue;
                }

                values[name] = text;
            }

            if (step.Action == ContactActions.Create && faults.Count == 0 && values.Values.All(v => v.Length == 0))
            {
                faults.Add("The new contact would be empty.");
            }

            step.Values = values;
            step.Expected = values.Where(v => v.Key != ContactFields.Photo).ToDictionary(v => v.Key, v => v.Value, StringComparer.Ordinal);
        }

        /// <summary>The picture file asked for: checked as the files of a draft are, since Outlook takes it the same way.</summary>
        private static string? ReadPhotoPath(object? given, out string path)
        {
            path = string.Empty;
            if (given is not string text)
            {
                return "is the full path of a picture file, or \"\" to take the picture away.";
            }

            if (string.IsNullOrWhiteSpace(text))
            {
                return null;
            }

            string file = DraftAttachments.PathOnly(text);
            string? unusable = DraftAttachments.Describe(file, out path, out _, out _);
            return unusable == null ? null : "'" + file + "': " + unusable + ".";
        }

        private static string FieldNames(Func<ContactField, bool> which)
        {
            return string.Join(", ", ContactFields.All.Where(f => f.Writable && which(f)).Select(f => f.Name));
        }

        // ------------------------------------------------------------------ one write

        /// <summary>
        /// Carries out one step: copy, line, write, line. The answer has an error when it was not done, and also when it was and
        /// could not be read back or noted - after which nothing more may be written.
        /// </summary>
        private ContactChangeView WriteContact(ContactRunState run, ContactStep step)
        {
            ContactChangeView view = new ContactChangeView { Entry = step.Entry, Action = step.Action };
            ComContact? was = step.Contact?.Now;
            string? storeEntryId = was?.Folder?.StoreEntryId;
            ContactRunEntry entry = new ContactRunEntry
            {
                Entry = step.Entry,
                Action = step.Action,
                Before = was == null ? null : ContactState.Of(was),
                Asked = step.Copied?.Facts ?? step.Values,
                Target = step.TargetPath,
            };

            try
            {
                run.Name ??= ContactCopies.Start(run.Undoes);
                if (was != null)
                {
                    string? copyError = null;
                    entry.Copy = _gateway.Run(s => s.TryCopyContact(
                        was.EntryId, storeEntryId, ContactCopyFolder.OfRun(run.Name), step.Entry.ToString("D4", CultureInfo.InvariantCulture), out copyError));
                    if (entry.Copy == null)
                    {
                        return NotDone(view, "Not done: " + (WhyNotWritten(copyError, null) ?? NotCopied(copyError ?? "unknown")) + ".");
                    }

                    if (step.Values.ContainsKey(ContactFields.Photo) && was.PhotoIndex != null && entry.Copy.PhotoFile == null)
                    {
                        return NotDone(view, "Not done: its picture could not be copied first.");
                    }
                }

                ContactCopies.Append(run.Name, ContactJournal.BeforeLine(entry));
            }
            catch (OperationCanceledException) when (!run.Wrote)
            {
                throw;
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                return NotDone(view, "Not done: " + NotCopied(WhyFailed(ex)) + ".");
            }

            ComContact? now = null;
            string? savedId = null;
            try
            {
                string? error = null;
                now = _gateway.Run(s => WriteStep(s, step, out savedId, out error));
                if (now != null)
                {
                    entry.Outcome = MutationOutcome.Applied;
                }
                else
                {
                    (entry.Outcome, view.Error) = DescribeContactNotWritten(error, PlaceOf(was?.Folder?.Path, was?.Folder?.StoreDisplayName), step.TargetPath);
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                (entry.Outcome, view.Error) = WasNeverSent(ex)
                    ? (MutationOutcome.Unchanged, ex.Message)
                    : (MutationOutcome.Unknown, DescribeContactUnknown(WhyFailed(ex)));
            }

            if (now != null)
            {
                entry.After = ContactState.Of(now);
                if (step.Contact == null)
                {
                    step.Contact = new HeldContact(now);
                }
                else
                {
                    RelocateContact(step.Contact.Now.EntryId, now);
                    step.Contact.Now = now;
                }
            }
            else
            {
                entry.WrittenEntryId = savedId;
            }

            string? notNoted = NoteContactWrite(run, step, entry, savedId);
            if (notNoted != null)
            {
                view.Error = ((view.Error ?? "It was done.") + " This could not be noted (" + notNoted + "), so look before you undo this run.").Trim();
            }

            run.Wrote |= entry.Outcome != MutationOutcome.Unchanged;
            if (view.Error != null && (entry.Outcome != MutationOutcome.Unchanged || notNoted != null))
            {
                run.StoppedAt = step.Entry;
            }

            view.Done = entry.Outcome == MutationOutcome.Applied;
            view.Outcome = view.Error == null ? null : entry.Outcome;
            if (now != null)
            {
                ShowContactLeft(view, step, entry, now);
            }
            else if (savedId != null)
            {
                view.Id = ContactIdOf(savedId, null);
            }

            return view;
        }

        private static ComContact? WriteStep(IOutlookSession session, ContactStep step, out string? savedId, out string? error)
        {
            savedId = null;
            ComContact? was = step.Contact?.Now;
            if (step.CopyFile != null)
            {
                return session.TryRestoreContact(step.CopyFile, step.TargetEntryId!, out savedId, out error);
            }

            if (was == null)
            {
                return session.TryCreateContact(step.TargetEntryId!, step.Values, out savedId, out error);
            }

            return step.Action == ContactActions.Change
                ? session.TryChangeContact(was.EntryId, was.Folder?.StoreEntryId, was.ModifiedUtc, step.Values, out error)
                : session.TryMoveContact(was.EntryId, was.Folder?.StoreEntryId, was.ModifiedUtc, step.TargetEntryId, out savedId, out error, step.WithDays);
        }

        /// <summary>The line after a write, and its line in the audit log. Gives why one of them could not be written.</summary>
        private string? NoteContactWrite(ContactRunState run, ContactStep step, ContactRunEntry entry, string? savedId)
        {
            string? problem = null;
            try
            {
                ContactCopies.Append(run.Name!, ContactJournal.AfterLine(entry));
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                problem = ex.Message;
            }

            if (entry.Outcome == MutationOutcome.Unchanged)
            {
                return problem;
            }

            try
            {
                // What was done, to which item and to which fields - never what is in them.
                AuditLog.Append(
                    run.Operation,
                    ("contactRun", run.Name),
                    ("entry", step.Entry.ToString(CultureInfo.InvariantCulture)),
                    ("action", step.Action),
                    ("outcome", entry.Outcome),
                    ("entryId", entry.Before?.EntryId),
                    ("newEntryId", entry.After?.EntryId ?? savedId),
                    ("store", entry.After?.Store ?? entry.Before?.Store),
                    ("fromFolder", entry.Before?.Folder),
                    ("fromFolderId", OutlookIds.FolderIdFromEntryId(entry.Before?.FolderEntryId)),
                    ("toFolder", entry.After?.Folder ?? step.TargetPath),
                    ("toFolderId", OutlookIds.FolderIdFromEntryId(entry.After?.FolderEntryId ?? step.TargetEntryId)),
                    ("fields", step.Values.Count == 0 ? null : string.Join(",", step.Values.Keys)));
            }
            catch (InvalidOperationException ex)
            {
                problem ??= ex.Message;
            }

            return problem;
        }

        /// <summary>What the contact is now, and where that is not what was there with what was asked.</summary>
        private void ShowContactLeft(ContactChangeView view, ContactStep step, ContactRunEntry entry, ComContact now)
        {
            view.Id = ContactIdOf(now.EntryId, now.Folder?.StoreEntryId);
            if (step.Action != ContactActions.Delete)
            {
                view.Mark = MarkOf(now.ModifiedUtc);
            }

            if (step.Action == ContactActions.Move || step.Action == ContactActions.Undelete || step.CopyFile != null)
            {
                view.FolderId = OutlookIds.FolderIdFromEntryId(now.Folder?.EntryId);
            }

            Dictionary<string, ContactStoredView> otherwise = new Dictionary<string, ContactStoredView>(StringComparer.Ordinal);
            Dictionary<string, object> filledIn = new Dictionary<string, object>(StringComparer.Ordinal);
            ContactState after = entry.After!;
            bool photoAsked = step.Values.TryGetValue(ContactFields.Photo, out string? photo);
            Dictionary<string, string> facts = (entry.Before ?? step.Copied ?? new ContactState()).Facts.ToDictionary(f => f.Key, f => f.Value, StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> asked in step.Expected)
            {
                facts[asked.Key] = asked.Value;
            }

            foreach (string name in new ContactState { Facts = facts }.DifferencesFrom(after).Where(n => !(photoAsked && n == ContactState.Attachments)))
            {
                ContactField? field = ContactFields.Find(name);
                object stored = after.Fact(name).Length == 0 ? string.Empty : ContactValues.ForAnswer(field, after.Fact(name));
                string expected = facts.TryGetValue(name, out string? text) ? text : string.Empty;
                if (step.Expected.ContainsKey(name))
                {
                    otherwise[name] = new ContactStoredView { Asked = expected.Length == 0 ? string.Empty : ContactValues.ForAnswer(field, expected), Stored = stored };
                }
                else if (expected.Length == 0)
                {
                    filledIn[name] = stored;
                }
                else
                {
                    otherwise[name] = new ContactStoredView { Was = ContactValues.ForAnswer(field, expected), Stored = stored };
                }
            }

            foreach (string name in step.Expected.Keys.Where(n => after.Unread.Contains(n)))
            {
                otherwise[name] = new ContactStoredView { Asked = ContactValues.ForAnswer(ContactFields.Find(name), facts[name]) };
            }

            if (photoAsked && photo!.Length > 0 != after.HasPhoto)
            {
                otherwise[ContactFields.Photo] = new ContactStoredView { Asked = photo, Stored = after.HasPhoto };
            }

            view.StoredOtherwise = otherwise.Count == 0 ? null : otherwise;
            view.FilledIn = filledIn.Count == 0 ? null : filledIn;
        }

        /// <summary>
        /// What an answer without a contact means: only <see cref="ContactErrorTokens.WrittenUnreadable"/> comes after the write, and
        /// a bare failure comes from the write itself. A move or a delete that failed says where the contact was seen after it.
        /// </summary>
        private static (string Outcome, string Error) DescribeContactNotWritten(string? error, string? path, string? targetPath)
        {
            if (ComErrorTokens.TryRead(error, ContactErrorTokens.NotMoved, out string refused))
            {
                return (MutationOutcome.Unchanged,
                    "Not done: Outlook answered with an error (" + refused + "). The contact is still in '" + path + "', as it was and with the same id. "
                    + "The same call can be sent again. When it fails again, ask the user to do it in Outlook, which says why it cannot be done.");
            }

            if (ComErrorTokens.TryRead(error, ContactErrorTokens.InBothMailboxes, out string halfway))
            {
                return (MutationOutcome.Unknown,
                    "Done by half: Outlook answered with an error (" + halfway + "). The contact is still in '" + path + "', as it was and with the same id, "
                    + "and a copy of it is in '" + targetPath + "' as well. Neither was deleted: ask the user which one is to stay.");
            }

            if (ComErrorTokens.TryRead(error, ContactErrorTokens.WrittenUnreadable, out string unread))
            {
                return (MutationOutcome.Applied,
                    "It was written, but could not be read back (" + (WhyNotWritten(unread, null) ?? unread) + "), so what is in it now was not compared.");
            }

            string? why = WhyNotWritten(error, targetPath);
            return why == null
                ? (MutationOutcome.Unknown, DescribeContactUnknown(error ?? "unknown"))
                : (MutationOutcome.Unchanged, "Not done: " + why + ".");
        }

        /// <summary>A folder as a text names it: with its mailbox, because each mailbox has a Contacts.</summary>
        private static string? PlaceOf(string? path, string? mailbox)
        {
            return path == null || mailbox == null ? path : path + " (" + mailbox + ")";
        }

        /// <summary>The words for an error that means nothing was written; null for any other.</summary>
        private static string? WhyNotWritten(string? error, string? targetPath)
        {
            string token = (error ?? string.Empty).Split(':')[0];
            ComErrorTokens.TryRead(error, token, out string detail);
            string folder = "the folder" + (targetPath == null ? string.Empty : " '" + targetPath + "'");
            return token switch
            {
                ContactErrorTokens.ItemNotFound => "it is not there any more",
                ContactErrorTokens.NotAContact => "it is not a contact",
                ContactErrorTokens.FolderNotFound => folder + " is not there any more",
                ContactErrorTokens.NotAContactsFolder => folder + " is not a contacts folder",
                ContactErrorTokens.TargetNotAContactsFolder => folder + " is not a contacts folder",
                ContactErrorTokens.HiddenFolder => "Outlook keeps that folder for itself",
                ContactErrorTokens.AlreadyInTargetFolder => "it is in that folder already",
                ContactErrorTokens.NoDeletedItems => "its mailbox has no Deleted Items, and nothing is deleted for good",
                ContactErrorTokens.DeletedItemsUnreadable => "Outlook does not say which folder is Deleted Items, and nothing is deleted for good",
                ContactErrorTokens.ChangedSince => "it was changed after it was read. Read it again",
                ContactErrorTokens.LastChangeUnreadable => "Outlook does not say when it was last changed, so whether somebody changed it since is not known. "
                    + "Try it again later",
                ContactErrorTokens.OpenWithUnsavedEdits => "it is open in Outlook with changes that are not saved, or a window does not say what it has open. "
                    + "The user has to close that window first",
                ContactErrorTokens.FieldRefused => "Outlook does not take this value of " + detail,
                ContactErrorTokens.FieldRefusedInWindow => "Outlook does not take this value of " + detail + ". The contact is open in Outlook, and that "
                    + "window now shows other new values, not saved. Ask the user to close it without saving",
                ContactErrorTokens.NotWritten => "Outlook failed before it was written (" + detail + ")",
                ContactErrorTokens.CopyFailed => NotCopied(detail),
                _ => null,
            };
        }

        private static string NotCopied(string failure)
        {
            return "it could not be copied first (" + failure + ")";
        }

        private static string DescribeContactUnknown(string failure)
        {
            return "Outlook failed while it wrote (" + failure + "). Whether it was done is not known: look before you do it again.";
        }

        private static ContactChangeView NotDone(ContactChangeView view, string error)
        {
            view.Outcome = MutationOutcome.Unchanged;
            view.Error = error;
            return view;
        }

        // ------------------------------------------------------------------ the size of an answer

        /// <summary>How many runs the list of them shows: about 200 characters each.</summary>
        internal const int ContactRunsShown = 200;

        /// <summary>What is said of the entries behind the one a run stopped at: one line, however many there are.</summary>
        private static string? DescribeNotAttempted(ContactRunState run, IReadOnlyList<int> rest)
        {
            return rest.Count == 0
                ? null
                : (rest.Count == 1
                    ? "Entry " + Number(rest[0]) + " was"
                    : "Entries " + Number(rest[0]) + " to " + Number(rest[rest.Count - 1]) + " were")
                    + " not attempted, because the run stopped at entry " + Number(run.StoppedAt!.Value) + ".";
        }

        /// <summary>
        /// The entries as far as an answer has room for them (<see cref="ContactAnswerChars"/>), and one line about the others. The
        /// last fifth of the room is for those with an error.
        /// </summary>
        private static (IReadOnlyList<ContactChangeView> Shown, string? LeftOut) FitInAnswer(IReadOnlyList<ContactChangeView> entries)
        {
            List<ContactChangeView> shown = new List<ContactChangeView>();
            List<ContactChangeView> left = new List<ContactChangeView>();
            int chars = 0;
            foreach (ContactChangeView entry in entries)
            {
                int more = CharsOf(entry);
                bool fits = shown.Count == 0 || chars + more <= (entry.Error == null ? ContactAnswerChars / 5 * 4 : ContactAnswerChars);
                (fits ? shown : left).Add(entry);
                chars += fits ? more : 0;
            }

            if (left.Count == 0)
            {
                return (shown, null);
            }

            string Those(string what, Func<ContactChangeView, bool> which)
            {
                List<string> those = left.Where(which).Select(e => Number(e.Entry)).ToList();
                return those.Count == 0 ? string.Empty : what + string.Join(", ", those) + ". ";
            }

            string apart = Those("Not done: ", e => e.Outcome == MutationOutcome.Unchanged)
                + Those("Not known whether it was done, so look before you do it again: ", e => e.Outcome == MutationOutcome.Unknown)
                + Those("Done, but look at it: ", e => e.Done && e.Error != null);
            string said = left.Count == 1
                ? "Entry " + Number(left[0].Entry) + " does not fit in this answer. " + (apart.Length == 0 ? "It was done. " : apart)
                : Number(left.Count) + " entries, from entry " + Number(left[0].Entry) + " on, do not fit in this answer. "
                    + (apart.Length == 0 ? "All of them were done. " : apart + "The others were done. ");
            return (shown, said + "list_contacts gives every contact as it is now.");
        }

        private static int CharsOf(ContactChangeView view)
        {
            return 120 + (view.FolderId == null ? 0 : 90) + CharsInAnswer(view.Error) + CharsInAnswer(view.Contact)
                + (view.StoredOtherwise ?? new Dictionary<string, ContactStoredView>()).Sum(f => f.Key.Length + 40
                    + CharsOfValue(f.Value.Asked) + CharsOfValue(f.Value.Was) + CharsOfValue(f.Value.Stored))
                + (view.FilledIn ?? new Dictionary<string, object>()).Sum(f => f.Key.Length + 6 + CharsOfValue(f.Value));
        }

        private static string Number(int number) => number.ToString(CultureInfo.InvariantCulture);

        // ------------------------------------------------------------------ undo

        private const string NothingToPutBack = "It is as it was before this run, so there was nothing to put back.";
        private const string ChangedAfterTheRun = "It was changed after this run, so it was left as it is.";
        private const string GoneAfterTheRun = "It was moved or deleted after this run";

        private static string CutOffWhileItPutOneIn(string? folder)
        {
            return "The run was cut off while it put a contact in '" + folder + "'. Whether it is there is not known: look for it there.";
        }

        /// <summary>The entries of a run that wrote something, or may have.</summary>
        private static IEnumerable<ContactRunEntry> WrittenIn(ContactRun run)
        {
            return run.Entries.Where(e => e.Outcome != MutationOutcome.Unchanged);
        }

        private static int CountDone(ContactRun run, string action)
        {
            return run.Entries.Count(e => e.Outcome == MutationOutcome.Applied && e.Action == action);
        }

        /// <summary>
        /// The entry that wrote last about what this one did: itself, the one that undid it, the one that undid that, and so on. With
        /// the run that undid it, which is null while what it did stands - also when that is by the undoing of its undo.
        /// </summary>
        private static (ContactRunEntry Last, ContactRun? UndoneBy) LastAbout(IReadOnlyList<ContactRun> kept, ContactRun run, ContactRunEntry entry)
        {
            ContactRunEntry? standing = null;
            foreach (ContactRun undo in kept.Where(r => r.Undoes == run.Name))
            {
                ContactRunEntry? back = undo.Entries.FirstOrDefault(e => e.Entry == entry.Entry && e.Outcome == MutationOutcome.Applied);
                if (back == null)
                {
                    continue;
                }

                (ContactRunEntry last, ContactRun? undoneAgain) = LastAbout(kept, undo, back);
                if (undoneAgain == null)
                {
                    return (last, undo);
                }

                standing ??= last;
            }

            return (standing ?? entry, null);
        }

        /// <summary>The entry id a contact had when this entry was over, as far as is known; null for one that was created and gave none.</summary>
        private static string? LeftAs(ContactRunEntry entry)
        {
            return entry.After?.EntryId ?? entry.WrittenEntryId ?? entry.Before?.EntryId;
        }

        /// <summary>Undoes one entry of a run by the one that wrote <paramref name="about"/> it last.</summary>
        private ContactChangeView UndoEntry(
            ContactRunState run, ContactUndoState contacts, ContactRunEntry asked, (ContactRunEntry Last, ContactRun? UndoneBy) about)
        {
            ContactRunEntry entry = about.Last;
            ContactChangeView view = new ContactChangeView { Entry = asked.Entry, Action = asked.Action };
            if (about.UndoneBy != null)
            {
                return NotDone(view, "It was undone already, by run " + about.UndoneBy.Name + ".");
            }

            string? entryId = contacts.Now(LeftAs(entry));
            ContactStep? step = null;
            string? refusal;
            if (entryId == null)
            {
                refusal = CutOffWhileItPutOneIn(entry.Target);
            }
            else if (contacts.NotUndone.Contains(entryId))
            {
                refusal = "A later change of this contact in the same run was not undone, so this one was not either.";
            }
            else
            {
                try
                {
                    (step, refusal) = StepBack(contacts, entry, entryId);
                }
                catch (Exception ex) when (run.Wrote && ex is not OutOfMemoryException)
                {
                    // Before the first write a failure goes to the caller as it is. From then on the answer has to tell what was done.
                    refusal = "It could not be read (" + WhyFailed(ex) + ").";
                    run.StoppedAt = entry.Entry;
                }
            }

            if (step == null)
            {
                NotDone(view, refusal!);
            }
            else
            {
                view = WriteContact(run, step);
                if (view.Done && step.CopyFile != null)
                {
                    view.MadeAgain = true;
                    if (entry.After?.InDeletedItems != true)
                    {
                        view.Error = ((view.Error ?? string.Empty) + " It was made again from its copy, because no contacts folder has it. The one from before can "
                            + "still be in Deleted Items: look there.").Trim();
                        view.Outcome = MutationOutcome.Applied;
                    }
                }
            }

            // The entries before this one name the contact by an id it had earlier.
            if (view.Done && step!.Contact != null)
            {
                contacts.Written[step.Contact.Now.EntryId] = step.Contact;
                contacts.Follow(entryId, step.Contact.Now.EntryId);
            }
            else if (refusal != NothingToPutBack)
            {
                contacts.NotUndone.UnionWith(new[] { entryId }.OfType<string>());
            }
            else if (entry.Action == ContactActions.Move)
            {
                // The run did not know what became of it, and a move to another mailbox that fails can leave a copy there.
                view.Error += " A copy of it can be in '" + entry.Target + "': look there.";
            }

            return view;
        }

        /// <summary>
        /// The step that puts one entry back, or why it is not put back. Only what the entry did is put back, and only on a contact
        /// that is shown to be what the entry left: what could not be read is not known, and never counts as unchanged or as gone.
        /// </summary>
        private (ContactStep? Step, string? Refusal) StepBack(ContactUndoState contacts, ContactRunEntry entry, string entryId)
        {
            // What this undo wrote itself is no longer what the run left, and nobody else touched it: the write is refused by the
            // time of the last change when somebody did.
            bool own = contacts.Written.TryGetValue(entryId, out HeldContact? held);
            if (!own)
            {
                // Where a later run or a move put it is looked for in every mailbox.
                string? storeEntryId = string.Equals(entryId, entry.After?.EntryId, StringComparison.OrdinalIgnoreCase) ? entry.After!.StoreEntryId
                    : string.Equals(entryId, entry.Before?.EntryId, StringComparison.OrdinalIgnoreCase) ? entry.Before!.StoreEntryId
                    : null;
                (ComContact? contact, string? error) = ReadContactOf(entryId, storeEntryId);
                if (contact == null && error != ContactErrorTokens.ItemNotFound)
                {
                    return (null, "It could not be read (" + (error ?? "unknown") + "), so it was left as it is. The same undo can be tried again.");
                }

                held = contact == null ? null : new HeldContact(contact);
            }

            ContactState? was = entry.Before;
            if (held == null)
            {
                return (entry.Action == ContactActions.Move || entry.Action == ContactActions.Delete) && was?.InDeletedItems == false ? MakeAgain(contacts, entry, was)
                    : entry.Action == ContactActions.Undelete && entry.After == null && entry.WrittenEntryId == null ? (null, CutOffWhileItPutOneIn(entry.Target))
                    : (null, GoneAfterTheRun + ", so it was left as it is.");
            }

            ContactState now = ContactState.Of(held.Now);
            ContactState left = LeftBy(entry);
            if (!own && WhyNotTold(entry, left, now) is string notTold)
            {
                return (null, notTold);
            }

            if (entry.After == null && was != null && now.IsLike(was))
            {
                return (null, NothingToPutBack);
            }

            if (!own && !(entry.After != null ? now.IsAsLeft(left, entry.Asked) : now.DifferencesFrom(left).All(name => CameWith(entry, name))))
            {
                return (null, ChangedAfterTheRun);
            }

            if (entry.Action == ContactActions.Create || entry.Action == ContactActions.Undelete || was == null)
            {
                return (new ContactStep { Entry = entry.Entry, Action = ContactActions.Delete, Contact = held, WithDays = was == null }, null);
            }

            if (entry.Action == ContactActions.Change)
            {
                return StepToOldValues(entry, was, now, held);
            }

            // One that was moved out of Deleted Items goes back there by a delete: Outlook takes no contact in a folder for mail.
            // What a move lost on the way, as a birthday, is not set again, and the answer names it.
            return (new ContactStep
            {
                Entry = entry.Entry,
                Action = was.InDeletedItems ? ContactActions.Delete : entry.Action == ContactActions.Delete ? ContactActions.Undelete : ContactActions.Move,
                Contact = held,
                TargetEntryId = was.InDeletedItems ? null : was.FolderEntryId,
                TargetPath = was.InDeletedItems ? null : PlaceOf(was.Folder, was.Store),
                Expected = was.DifferencesFrom(left).ToDictionary(name => name, was.Fact, StringComparer.Ordinal),
            }, null);
        }

        /// <summary>What an entry left: as it was read back, or else what was there with what was asked in its place.</summary>
        private static ContactState LeftBy(ContactRunEntry entry)
        {
            if (entry.After != null)
            {
                return entry.After;
            }

            Dictionary<string, string> facts = (entry.Before ?? new ContactState()).Facts.ToDictionary(f => f.Key, f => f.Value, StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> asked in entry.Asked.Where(a => a.Key != ContactFields.Photo && a.Key != ContactFields.NotesFile))
            {
                facts[asked.Key] = asked.Value;
            }

            return new ContactState { Facts = facts, Unread = entry.Before?.Unread ?? Array.Empty<string>() };
        }

        /// <summary>Whether a field can have changed because of what the entry set, and not by somebody else: Outlook works some out from others.</summary>
        private static bool CameWith(ContactRunEntry entry, string name)
        {
            string? family = ContactFields.Find(name)?.Family;
            return !entry.Asked.ContainsKey(name)
                && ((family != null && entry.Asked.Keys.Any(asked => ContactFields.Find(asked)?.Family == family))
                    || (name == "FileAs" && entry.Asked.ContainsKey("CompanyName"))
                    || (name == "SelectedMailingAddress" && entry.Asked.Keys.Any(asked => ContactFields.Find(asked)?.Family is "BusinessAddress" or "HomeAddress" or "OtherAddress"))
                    || (name == "Body" && entry.Asked.ContainsKey(ContactFields.NotesFile))
                    || (name == "RTFBody" && (entry.Asked.ContainsKey("Body") || entry.Asked.ContainsKey(ContactFields.NotesFile)))
                    || (name == ContactState.Attachments && entry.Asked.ContainsKey(ContactFields.Photo)));
        }

        /// <summary>
        /// Why nobody can tell whether a contact still is what the entry left; null when it can be told. Every field that was read then
        /// has to read now. One that read neither time does not matter, unless it is among those the undo writes, or the undo deletes it.
        /// </summary>
        private static string? WhyNotTold(ContactRunEntry entry, ContactState left, ContactState now)
        {
            List<string> unread = now.Unread.Except(left.Unread)
                .Concat(now.Unread.Concat(left.Unread).Where(name => entry.Before == null || entry.Asked.ContainsKey(name) || CameWith(entry, name)))
                .Concat(now.FolderEntryId == null ? new[] { "its folder" } : Array.Empty<string>())
                .Distinct().ToList();
            return unread.Count == 0
                ? null
                : "Outlook did not give all of it (" + string.Join(", ", unread) + "), so whether it was changed after this run is not known, and it was left as it is. "
                    + "The same undo can be tried again.";
        }

        /// <summary>
        /// The step that makes a contact again from its copy, for one whose id opens nothing any more. A move gives a contact another
        /// id, so first it is looked for, and where it can still be somewhere, it is not made a second time.
        /// </summary>
        private (ContactStep? Step, string? Refusal) MakeAgain(ContactUndoState contacts, ContactRunEntry entry, ContactState was)
        {
            if (entry.Copy == null || was.FolderEntryId == null)
            {
                return (null, GoneAfterTheRun + ", and there is no copy to make it from.");
            }

            string? where = WhereItCanBe(contacts, entry.After ?? was, was);
            return where != null
                ? (null, (entry.After == null && entry.WrittenEntryId == null ? "Where the run left it is not known" : GoneAfterTheRun) + ". " + where
                    + ", so it was not made again. If it is not there, its copy from before the run is the file " + entry.Copy.MessageFile + ", which Outlook opens.")
                : (new ContactStep
                {
                    Entry = entry.Entry,
                    Action = ContactActions.Create,
                    CopyFile = entry.Copy.MessageFile,
                    Copied = was,
                    TargetEntryId = was.FolderEntryId,
                    TargetPath = PlaceOf(was.Folder, was.Store),
                }, null);
        }

        /// <summary>
        /// Where a contact that the run left as <paramref name="left"/> can still be: a contact of its name that is no other one of the
        /// run, or a place that could not be read. Null when it is in no contacts folder.
        /// </summary>
        private string? WhereItCanBe(ContactUndoState contacts, ContactState left, ContactState was)
        {
            if (contacts.RunsNotRead > 0)
            {
                return "The notes of " + Number(contacts.RunsNotRead) + " other run(s) could not be read now, and one of them can have put it back";
            }

            static string NameOf(IReadOnlyDictionary<string, string> facts) => TextCut.Start(
                ContactNameOf(facts.Where(f => ContactFields.Find(f.Key)?.Listed == true).ToDictionary(f => f.Key, f => f.Value, StringComparer.Ordinal)),
                OutlookComSession.TableTextLimit);
            ContactList all = contacts.Everywhere ??= ReadContactList(null, null, null);
            string name = NameOf(left.Facts);
            foreach ((ComContactFolder folder, IReadOnlyList<ComContactRow> rows) in all.Folders)
            {
                if (rows.Any(row => string.Equals(NameOf(row.Values), name, StringComparison.OrdinalIgnoreCase) && !contacts.IsOfThisRun(row.EntryId)))
                {
                    return "A contact of the same name is in '" + PlaceOf(folder.Path, folder.StoreDisplayName) + "' and can be this one";
                }
            }

            string? notRead = new[] { left.Store, was.Store }.FirstOrDefault(store => store != null
                && (all.NotRead.Any(n => n.StoreDisplayName == store) || all.Folders.All(f => f.Folder.StoreDisplayName != store)));
            return notRead == null ? null : "Outlook did not give every contact of '" + notRead + "' now, and it can be there";
        }

        /// <summary>
        /// The step that gives the fields an entry touched their old values, those Outlook changed with them included; the notes
        /// from the copy with their formatting, and the picture. Of fields that Outlook works out from one another all are set, the
        /// empty ones too, because setting one fills the others.
        /// </summary>
        private static (ContactStep? Step, string? Refusal) StepToOldValues(ContactRunEntry entry, ContactState was, ContactState now, HeldContact held)
        {
            const string notes = "Body";
            List<ContactField> different = was.DifferencesFrom(entry.After ?? now).Select(ContactFields.Find).OfType<ContactField>().ToList();
            Dictionary<string, string> values = ContactFields.All
                .Where(f => f.Writable && !was.Unread.Contains(f.Name)
                    && different.Any(d => d == f || (d.Family != null && d.Family == f.Family)))
                .ToDictionary(f => f.Name, f => was.Fact(f.Name), StringComparer.Ordinal);
            if (entry.Asked.ContainsKey(notes) || entry.Asked.ContainsKey(ContactFields.NotesFile))
            {
                values[notes] = was.Fact(notes);
            }

            Dictionary<string, string> expected = new Dictionary<string, string>(values, StringComparer.Ordinal);
            if (values.TryGetValue(ContactFields.Members, out string? members))
            {
                // One without an address cannot be put in again. The others come back, and the answer shows who does not.
                HashSet<string> there = new HashSet<string>(
                    ContactFieldText.ToList(now.Fact(ContactFields.Members)).Select(m => ContactValues.MemberKey(m, out _)), StringComparer.OrdinalIgnoreCase);
                values[ContactFields.Members] = ContactFieldText.OfList(
                    ContactFieldText.ToList(members).Where(m => there.Contains(ContactValues.MemberKey(m, out bool canBeAdded)) || canBeAdded)) ?? string.Empty;
            }

            if (values.TryGetValue(notes, out string? text) && text.Length > 0 && entry.Copy?.NotesFile != null)
            {
                values.Remove(notes);
                values[ContactFields.NotesFile] = entry.Copy.NotesFile;
            }

            if (entry.Asked.ContainsKey(ContactFields.Photo) && (was.HasPhoto || now.HasPhoto))
            {
                values[ContactFields.Photo] = was.HasPhoto ? entry.Copy?.PhotoFile ?? string.Empty : string.Empty;
            }

            return values.Count == 0
                ? (null, NothingToPutBack)
                : (new ContactStep { Entry = entry.Entry, Action = ContactActions.Change, Contact = held, Values = values, Expected = expected }, null);
        }

        /// <summary>One write that is about to be made.</summary>
        private sealed class ContactStep
        {
            /// <summary>The number of the entry it carries out, or undoes.</summary>
            public int Entry { get; set; }

            /// <summary>One of <see cref="ContactActions"/>.</summary>
            public string Action { get; set; } = string.Empty;

            /// <summary>The contact it is about; the one it made, once it made one.</summary>
            public HeldContact? Contact { get; set; }

            /// <summary>The folder to make it in or move it to; null for Deleted Items.</summary>
            public string? TargetEntryId { get; set; }

            /// <summary>That folder, to read (<see cref="PlaceOf"/>).</summary>
            public string? TargetPath { get; set; }

            /// <summary>What Outlook is given to write.</summary>
            public IReadOnlyDictionary<string, string> Values { get; set; } = new Dictionary<string, string>();

            /// <summary>What then has to stand in the fields: <see cref="Values"/> without the files.</summary>
            public IReadOnlyDictionary<string, string> Expected { get; set; } = new Dictionary<string, string>();

            /// <summary>The copy to make it from.</summary>
            public string? CopyFile { get; set; }

            /// <summary>What is in that copy.</summary>
            public ContactState? Copied { get; set; }

            /// <summary>Whether a delete takes its birthday out of the calendar too: that of a contact the run made was not there before.</summary>
            public bool WithDays { get; set; }
        }

        /// <summary>A contact as it was last read or left, for every step that is about it.</summary>
        private sealed class HeldContact
        {
            public HeldContact(ComContact now)
            {
                Now = now;
            }

            public ComContact Now { get; set; }
        }

        /// <summary>What a run did so far.</summary>
        private sealed class ContactRunState
        {
            public ContactRunState(string operation, string? undoes)
            {
                Operation = operation;
                Undoes = undoes;
            }

            /// <summary>The tool, for the audit log.</summary>
            public string Operation { get; }

            /// <summary>The run it undoes.</summary>
            public string? Undoes { get; }

            /// <summary>Its name, once it has a folder.</summary>
            public string? Name { get; set; }

            /// <summary>Whether it wrote something, or may have.</summary>
            public bool Wrote { get; set; }

            /// <summary>The entry after which nothing more is written.</summary>
            public int? StoppedAt { get; set; }

            /// <summary>What to undo it by; null when there is nothing to undo.</summary>
            public string? ToUndo => Wrote ? Name : null;

            /// <summary>The last day it can be undone.</summary>
            public string? UndoUntil => Wrote ? ContactCopies.KeptUntil(ContactCopies.StartOf(Name)!.Value) : null;

            public List<ContactChangeView> Entries { get; } = new List<ContactChangeView>();
        }

        /// <summary>Where the contacts of a run are while it is undone, entry by entry.</summary>
        private sealed class ContactUndoState
        {
            private readonly Dictionary<string, string> _now = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            private readonly IReadOnlyList<string> _ofThisRun;

            /// <param name="kept">Every run that is kept, newest first: a contact that one of them moved is followed to where it is.</param>
            /// <param name="runsNotRead">How many more there are that could not be read.</param>
            /// <param name="leftAs">The entry id each contact had after the run that is undone (<see cref="LeftAs"/>).</param>
            public ContactUndoState(IReadOnlyList<ContactRun> kept, int runsNotRead, IEnumerable<string?> leftAs)
            {
                RunsNotRead = runsNotRead;
                _ofThisRun = leftAs.OfType<string>().ToList();
                foreach (ContactRun run in kept.Reverse())
                {
                    ContactRun? undone = run.Undoes == null ? null : kept.FirstOrDefault(r => r.Name == run.Undoes);
                    foreach (ContactRunEntry entry in run.Entries.Where(e => e.Outcome == MutationOutcome.Applied))
                    {
                        // An undo that made a contact again put it in the place of the one that was gone.
                        Follow(entry.Before?.EntryId ?? Now(undone?.Entries.Where(e => e.Entry == entry.Entry).Select(LeftAs).FirstOrDefault()), LeftAs(entry));
                    }
                }
            }

            /// <summary>How many runs could not be read, so that what they did is not known.</summary>
            public int RunsNotRead { get; }

            /// <summary>Every contact in every contacts folder, once it was asked for.</summary>
            public ContactList? Everywhere { get; set; }

            /// <summary>The contacts this undo wrote, by their entry id now.</summary>
            public Dictionary<string, HeldContact> Written { get; } = new Dictionary<string, HeldContact>(StringComparer.OrdinalIgnoreCase);

            /// <summary>The contacts of which an entry was not undone, by their entry id now.</summary>
            public HashSet<string> NotUndone { get; } = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            /// <summary>The entry id now of the contact that had this one.</summary>
            public string? Now(string? entryId)
            {
                // No store gives an id twice; the count only keeps journals that say so from going round.
                for (int i = 0; i < _now.Count && entryId != null && _now.TryGetValue(entryId, out string? next); i++)
                {
                    entryId = next;
                }

                return entryId;
            }

            /// <summary>Whether the contact with this entry id is one the run that is undone was about.</summary>
            public bool IsOfThisRun(string entryId)
            {
                return _ofThisRun.Any(id => string.Equals(Now(id), Now(entryId), StringComparison.OrdinalIgnoreCase));
            }

            /// <summary>The contact that had the one entry id has the other since.</summary>
            public void Follow(string? entryId, string? now)
            {
                if (entryId != null && now != null && !string.Equals(entryId, now, StringComparison.OrdinalIgnoreCase))
                {
                    _now[entryId] = now;
                }
            }
        }
    }
}
