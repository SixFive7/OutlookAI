// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// Creates, changes and deletes Outlook signatures, and sets and clears the accounts' default signatures
    /// (manage_signature). It works on files and the registry only, and never starts Outlook.
    /// <para>
    /// A signature is up to three renditions in the folder Outlook uses (<see cref="SignatureFolder"/>): <c>.htm</c>
    /// for HTML mail, <c>.rtf</c> for Rich Text and <c>.txt</c> for plain text, each read only by its own mail format.
    /// The pictures of the HTML are in a folder beside it (<see cref="SignaturePictureFolder"/>); the RTF holds its own
    /// copies. A create writes all three and makes those not given, because mail in a format without a rendition
    /// silently gets no signature. An update changes only what was asked, in place: a rendition made from another one
    /// would lose its pictures and its layout.
    /// </para>
    /// <para>
    /// Every refusal comes before anything is written. Before an update or a delete the signature's files are copied to
    /// a folder of their own under <see cref="DefaultBackupRoot"/>, and when that fails nothing is changed. A change
    /// that fails half-way says what it did and where the backup is (<see cref="SignatureChangeException"/>). One
    /// change at a time runs per signature folder, over all processes, because each reads the files and then writes
    /// them.
    /// </para>
    /// <para>
    /// A default is set or cleared for the one mail account with that address in the profile that was named, and read
    /// back before it is reported. Deleting a signature clears every default, in every profile, that named it.
    /// </para>
    /// <para>
    /// Refused are: every write while a policy disables signatures, while a policy or a deployed setting names a
    /// default signature (<see cref="SignaturePolicy.LocksSignatures"/>), or while such a setting cannot be read; a change to
    /// Outlook's copy of a signature that is kept in a mailbox (roaming); and a default for an Exchange account whose
    /// signatures may roam, because it could be copied into the mailbox.
    /// </para>
    /// </summary>
    public static class SignatureManager
    {
        /// <summary>The longest name a new signature may have.</summary>
        public const int NameMaxChars = 128;

        /// <summary>Most text edits one call may carry.</summary>
        public const int MaxTextEdits = 50;

        /// <summary>Most picture changes one call may carry.</summary>
        public const int MaxPictureChanges = 20;

        /// <summary>How long a change waits for another one in the same folder. One takes well under a second.</summary>
        internal static readonly TimeSpan ClaimWait = TimeSpan.FromSeconds(20);

        /// <summary>Advice returned whenever registry defaults were written or cleared.</summary>
        public const string DefaultsRestartAdvice =
            "Outlook picks up default-signature changes at its next start (or when its Signatures dialog is reopened) - "
            + "already-open compose windows keep the old default. OutlookAI's own drafts use the new default at once.";

        private static readonly string[] Actions = { "create", "update", "delete", "set_default", "clear_default" };

        /// <summary>Where the backups go: %LOCALAPPDATA%\OutlookAI\signature-backups.</summary>
        public static string DefaultBackupRoot => Path.Combine(SharedState.Root, "signature-backups");

        /// <summary>
        /// Carries out one manage_signature call. Everything but the request is for the tests. A refusal is an
        /// <see cref="ArgumentException"/> from before any change. A backup that fails, and another change that goes on
        /// for too long, are an <see cref="OperationOutcomeException"/> with nothing changed, and a failure after that
        /// is a <see cref="SignatureChangeException"/>.
        /// </summary>
        public static ManageSignatureOutcome Manage(
            ManageSignatureRequest request,
            string? directory = null,
            string? backupRoot = null,
            IWindowsRegistry? registry = null,
            Func<DateTime>? utcNow = null)
        {
            if (request == null)
            {
                throw new ArgumentNullException(nameof(request));
            }

            string action = ValidateAction(request.Action);
            string name = action == "create" ? ValidateName(request.Name) : ValidateFileName(request.Name);
            registry ??= WindowsRegistry.Live;
            List<string> unread = new List<string>();
            string root = SignatureFolder.Read(registry, AppDataFolders.Roaming, unread).Path;
            root = directory ?? root;
            if (action != "create")
            {
                name = AsOnDisk(root, request.Name!, name);
            }

            using (ClaimFolder(root, ClaimWait))
            {
                return Manage(request, action, name, root, backupRoot ?? DefaultBackupRoot,
                    utcNow ?? (() => DateTime.UtcNow), registry, unread);
            }
        }

        /// <summary>
        /// The claim a change holds from its first read to its last write, so that of two at once - in one server, in two, in
        /// two Windows sessions - the second starts from what the first made. Null when there is no such claim to be had:
        /// then nothing can hold it either. Refuses when another change still holds it after <paramref name="wait"/>.
        /// </summary>
        internal static ProcessClaim? ClaimFolder(string root, TimeSpan wait)
        {
            ProcessClaim? claim;
            try
            {
                claim = ProcessClaim.Take(ProcessClaim.NameFor("Signatures", root), wait);
            }
            catch (Exception ex) when (ProcessClaim.CannotBeMade(ex))
            {
                return null;
            }

            return claim ?? throw new OperationOutcomeException(
                Com.MutationOutcome.Unchanged,
                "Another change of a signature is still going on, in this chat or another one. Nothing was written. Call again in a moment.");
        }

        private static ManageSignatureOutcome Manage(
            ManageSignatureRequest request,
            string action,
            string name,
            string root,
            string backupRoot,
            Func<DateTime> utcNow,
            IWindowsRegistry registry,
            List<string> unread)
        {
            SignatureDefaults defaults = new SignatureDefaults(registry);
            SignaturePolicy policy = SignaturePolicy.Read(registry, unread);
            SignatureRoaming roaming = SignatureRoaming.Read(registry, unread);
            if (unread.Count > 0)
            {
                // A draft goes on without such a setting. What is changed here stays changed, so here it may not.
                throw new SignatureRefusedException("settings_unreadable",
                    "Windows does not let OutlookAI read " + string.Join(" and ", unread) + ", where it stands whether signatures may be "
                    + "changed on this computer and where they are kept. OutlookAI changes no signature and no default without knowing "
                    + "that. Nothing was written. Try again, and ask your administrator when it stays so.");
            }
            if (roaming.EvidenceDecides)
            {
                // A perpetual Office shows it only by its own copies: names in the folder that end in the address of an
                // Exchange account. A new signature with such a name would count as one from then on, so it does already.
                roaming = roaming.WithEvidence(
                    SignatureCatalog.ListSignatures(root).Select(s => s.Name).Concat(action == "create" ? new[] { name } : Array.Empty<string>()),
                    SignatureEnvironment.ExchangeAddresses(defaults.ReadAccounts()));
            }

            if (policy.SignaturesDisabled)
            {
                throw new SignatureRefusedException("signatures_disabled_by_policy",
                    "Signatures are disabled on this computer by " + SignaturePolicy.Describe(policy.DisabledBy)
                    + " (DisableSignatures): Outlook inserts none and offers no way to manage them, so OutlookAI does not "
                    + "either. Nothing was written. Ask your administrator if you need a signature.");
            }

            // Under such a setting Outlook's own Signatures dialog lets a user change nothing either.
            if (policy.LocksSignatures)
            {
                throw new SignatureRefusedException("default_set_by_policy",
                    policy.DescribeNamedDefaults() + ", and while an administrator's setting names a default signature, OutlookAI "
                    + "creates, changes or deletes no signature and sets or clears no default: Outlook's own Signatures dialog lets a "
                    + "user do none of it under such a setting. One message may still get another signature, or none, through the draft "
                    + "tools' signature parameter. Nothing was written. Ask your administrator if a signature or a default has to change.");
            }

            SignatureDefaultFor? wantedDefault = ValidateShape(action, request);
            IReadOnlyList<string> existing = SignatureFiles.Existing(root, name);
            string? scopeAccount = SignatureRoaming.AccountSuffixOf(name);
            bool managedInMailbox = scopeAccount != null && roaming.MayRoamFor(scopeAccount);

            switch (action)
            {
                case "create":
                    if (existing.Any(File.Exists))
                    {
                        throw new ArgumentException(
                            "Signature '" + name + "' already exists - use action 'update' to change it (an automatic backup is made).");
                    }

                    if (managedInMailbox)
                    {
                        throw new SignatureRefusedException("managed_in_mailbox",
                            "'" + name + "' is how Outlook names its local copy of a roaming signature of " + scopeAccount
                            + " ('name (address)'). Outlook could overwrite it, and OutlookAI would take it for such a copy and change it "
                            + "no more. Choose a name without the address in brackets. Nothing was written.");
                    }

                    break;
                case "update":
                case "delete":
                    // A delete also clears away a picture folder that is left alone, as one that stopped part-way leaves it.
                    if (action == "delete" ? existing.Count == 0 : !existing.Any(File.Exists))
                    {
                        throw new ArgumentException(
                            "Signature '" + name + "' was not found in " + root + ". Use list_signatures for the installed signature names.");
                    }

                    if (managedInMailbox)
                    {
                        throw ManagedInMailboxRefusal(name, scopeAccount!, roaming);
                    }

                    break;
                case "set_default":
                    if (!existing.Any(File.Exists))
                    {
                        throw new ArgumentException(
                            "Signature '" + name + "' was not found in " + root + ", so it cannot be a default. Use list_signatures.");
                    }

                    break;
            }

            // The default this call sets or clears, decided before anything is written.
            SignatureDefaultTarget? target = null;
            if (wantedDefault != null)
            {
                target = defaults.ResolveTarget(wantedDefault, action, name, roaming, scopeAccount);
            }

            SignatureContentPlan? plan = action == "create" || action == "update"
                ? SignatureContentPlan.Of(action, root, name, request)
                : null;

            ManageSignatureOutcome outcome = new ManageSignatureOutcome
            {
                Action = action,
                Name = name,
                Folder = root,
            };
            List<string> advice = new List<string>();

            // What the call may change: a delete the signature's own files, an update also a folder the HTML only shows
            // pictures from. On create there is something only where a picture folder outlived the files of its signature.
            List<string> touched = plan != null || action == "delete" ? existing.ToList() : new List<string>();
            if (plan != null && Directory.Exists(plan.PictureDirectory) && !touched.Contains(plan.PictureDirectory, StringComparer.OrdinalIgnoreCase))
            {
                touched.Add(plan.PictureDirectory);
            }

            if (touched.Count > 0)
            {
                outcome.BackupPath = SignatureFiles.Backup(name, touched, backupRoot, utcNow);
            }

            if (action == "delete")
            {
                string shown = SignaturePictureFolder.Of(root, name, SignatureFiles.HtmlFileOf(root, name)).Path;
                if (Directory.Exists(shown) && !existing.Contains(shown, StringComparer.OrdinalIgnoreCase))
                {
                    advice.Add("The folder " + shown + " stays: the signature showed pictures from it, but nothing says that it was this signature's alone.");
                }
            }

            try
            {
                if (action == "delete")
                {
                    SignatureFiles.Delete(existing, outcome);
                    outcome.DefaultsCleared = defaults.ClearDangling(name, roaming, advice);
                }

                if (plan != null)
                {
                    SignatureFiles.Write(root, plan, outcome);
                    advice.AddRange(plan.Warnings);
                }

                if (target != null)
                {
                    defaults.Apply(target, action == "clear_default" ? null : name, plan != null, outcome);
                    outcome.Profile = target.Row.ProfileName;
                    outcome.DefaultSetForAccount = action == "clear_default" ? null : target.Row.Address;
                    outcome.DefaultSetScope = action == "clear_default" ? null : target.Scope;
                }
            }
            catch (Exception ex) when (ex is not OutOfMemoryException)
            {
                if (action == "delete" && !existing.Any(File.Exists))
                {
                    // Only the picture folder is left, and that is no signature: no default may go on naming it.
                    outcome.DefaultsCleared = defaults.ClearDangling(name, roaming, advice);
                }

                throw StoppedPartWay(ex, existing, plan, outcome, advice);
            }

            if (outcome.DefaultsCleared is { Count: > 0 } || target != null)
            {
                advice.Add(DefaultsRestartAdvice);
            }

            outcome.Advice = advice.Count > 0 ? string.Join(" ", advice.Distinct()) : null;
            return outcome;
        }

        /// <summary>
        /// The failure of a change that had begun: what stopped it, what is done, what is not, and where the files are as they
        /// were before.
        /// </summary>
        private static SignatureChangeException StoppedPartWay(
            Exception cause, IReadOnlyList<string> existing, SignatureContentPlan? plan, ManageSignatureOutcome done, IReadOnlyList<string> advice)
        {
            string backup = done.BackupPath != null ? " The files as they were before are in " + done.BackupPath + "." : string.Empty;
            string notes = advice.Count > 0 ? " " + string.Join(" ", advice) : string.Empty;
            if (cause is OperationOutcomeException known)
            {
                // The defaults say for themselves how far they came; the files were written before them.
                return new SignatureChangeException(known.Outcome, known.Message + backup + notes, done, cause);
            }

            if (done.Action != "delete" && plan == null)
            {
                return new SignatureChangeException(Com.MutationOutcome.Unknown, cause.Message + backup + notes, done, cause);
            }

            string outcome;
            string state;
            if (done.Action == "delete")
            {
                List<string> left = existing.Where(e => File.Exists(e) || Directory.Exists(e)).ToList();
                outcome = done.FilesDeleted!.Count > 0 ? Com.MutationOutcome.Applied
                    : left.All(e => SignatureFiles.IsAsBackedUp(e, done.Folder!, done.BackupPath)) ? Com.MutationOutcome.Unchanged
                    : Com.MutationOutcome.Unknown;
                state = "Deleted: " + NamesOf(done.FilesDeleted) + ". Still there: " + NamesOf(left)
                    + (left.Any(Directory.Exists) ? " (a folder may have lost some of its files)" : string.Empty)
                    + (done.DefaultsCleared is { Count: > 0 } ? ". No default names the signature any more" : string.Empty)
                    + ". Call delete again for the rest once nothing holds it.";
            }
            else
            {
                List<string> left = plan!.Writes.Select(w => w.Key).Skip(done.FilesWritten!.Count).ToList();
                List<string> kept = plan.PicturesToRemove.Skip(done.PicturesRemoved!.Count).ToList();
                outcome = done.FilesWritten.Count > 0 || done.PicturesRemoved.Count > 0 ? Com.MutationOutcome.Applied
                    : left.Concat(kept.Select(picture => Path.Combine(plan.PictureDirectory, picture))).Take(1)
                        .All(e => SignatureFiles.IsAsBackedUp(e, done.Folder!, done.BackupPath)) ? Com.MutationOutcome.Unchanged
                    : Com.MutationOutcome.Unknown;
                state = "Written: " + NamesOf(done.FilesWritten) + ". Not written: " + NamesOf(left)
                    + (plan.PicturesToRemove.Count > 0
                        ? ". Pictures removed: " + NamesOf(done.PicturesRemoved) + ". Still there: " + NamesOf(kept)
                        : string.Empty)
                    + ". Once nothing holds the files, call update with every version the signature has, or copy the backup back.";
            }

            return new SignatureChangeException(
                outcome,
                "The " + done.Action + " of signature '" + done.Name + "' stopped part-way: " + cause.Message.TrimEnd('.', ' ') + ". " + state
                + backup + notes,
                done,
                cause);
        }

        private static string NamesOf(IReadOnlyList<string> paths)
        {
            return paths.Count == 0 ? "nothing" : string.Join(", ", paths.Select(p => Path.GetFileName(p)));
        }

        // ------------------------------------------------------------------ validation

        private static string ValidateAction(string? action)
        {
            string normalized = (action ?? string.Empty).Trim().ToLowerInvariant();
            if (!Actions.Contains(normalized, StringComparer.Ordinal))
            {
                throw new ArgumentException("action must be 'create', 'update', 'delete', 'set_default' or 'clear_default'.");
            }

            return normalized;
        }

        /// <summary>
        /// The checks on the name of a new signature. One that is there already need only be a file name
        /// (<see cref="ValidateFileName"/>): Outlook takes 'Firma B.V.' and longer ones.
        /// </summary>
        public static string ValidateName(string? name)
        {
            string trimmed = ValidateFileName(name);
            if (trimmed.Length > NameMaxChars)
            {
                throw new ArgumentException("name must be at most " + NameMaxChars + " characters.");
            }

            if (trimmed.EndsWith(".", StringComparison.Ordinal))
            {
                throw new ArgumentException("name must not end with a dot.");
            }

            if (string.Equals(trimmed, SignatureRequest.NoSignatureKeyword, StringComparison.OrdinalIgnoreCase))
            {
                throw new ArgumentException(
                    "name '" + trimmed + "' is reserved: the draft tools read signature=\"none\" as \"no signature\", so a signature "
                    + "of that name could never be chosen. Pick another name.");
            }

            return trimmed;
        }

        /// <summary>
        /// The name as it was given when a signature is called exactly that, and <paramref name="trimmed"/> otherwise. Windows lets
        /// a file's name begin with spaces, so ' Sales' and 'Sales' can be two signatures.
        /// </summary>
        private static string AsOnDisk(string root, string given, string trimmed)
        {
            return given != trimmed && given.IndexOfAny(Path.GetInvalidFileNameChars()) < 0 && SignatureFiles.Existing(root, given).Count > 0
                ? given
                : trimmed;
        }

        /// <summary>
        /// What holds for the name of any signature, because files are named after it: no folder in it, no character Windows
        /// refuses, and no device.
        /// </summary>
        private static string ValidateFileName(string? name)
        {
            string trimmed = (name ?? string.Empty).Trim();
            if (trimmed.Length == 0)
            {
                throw new ArgumentException("name is required: the signature name as shown by list_signatures.");
            }

            if (trimmed.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0
                || trimmed.IndexOf(Path.DirectorySeparatorChar) >= 0
                || trimmed.IndexOf(Path.AltDirectorySeparatorChar) >= 0)
            {
                throw new ArgumentException("name contains characters that are not allowed in a signature (file) name.");
            }

            // The files are called <name>.htm, .rtf and .txt, and Windows reads a device name before any extension as
            // the device.
            if (WindowsFileNames.IsReservedDeviceName(trimmed))
            {
                throw new ArgumentException("name '" + trimmed + "' is a reserved Windows device name (CON, NUL, COM1 and the like, alone or before a dot).");
            }

            return trimmed;
        }

        /// <summary>Whether the request holds together, whatever is on this PC. Returns the default it asks for, null for none.</summary>
        private static SignatureDefaultFor? ValidateShape(string action, ManageSignatureRequest request)
        {
            bool hasText = !string.IsNullOrWhiteSpace(request.BodyText);
            bool hasHtml = !string.IsNullOrWhiteSpace(request.BodyHtml);
            bool hasRtf = !string.IsNullOrWhiteSpace(request.BodyRtf);
            int edits = request.Replace?.Count ?? 0;
            int pictures = request.Pictures?.Count ?? 0;
            bool content = hasText || hasHtml || hasRtf || edits > 0 || pictures > 0;
            bool defaults = request.DefaultForAccount != null || request.DefaultForProfile != null || request.DefaultForScope != null;

            switch (action)
            {
                case "create":
                    if (!hasText && !hasHtml && !hasRtf)
                    {
                        throw new ArgumentException(
                            "body_text, body_html and/or body_rtf is required for 'create' - the renditions not given are derived from "
                            + "the ones that are.");
                    }

                    if (edits > 0)
                    {
                        throw new ArgumentException("replace edits an existing signature - use it with 'update', not 'create'.");
                    }

                    if (request.Pictures != null && request.Pictures.Any(p => p.Remove))
                    {
                        throw new ArgumentException("A new signature has no pictures to remove - 'pictures' with 'create' only adds.");
                    }

                    break;
                case "update":
                    if (!content)
                    {
                        throw new ArgumentException(
                            defaults
                                ? "'update' changes a signature's content; to change only a default use action 'set_default' or 'clear_default'."
                                : "Nothing to update: send replace (text edits in place) or pictures, or every version the signature has: "
                                    + "body_html, body_rtf and body_text.");
                    }

                    break;
                default:
                    if (content)
                    {
                        throw new ArgumentException(
                            action + " takes no content - body_text, body_html, body_rtf, replace and pictures apply to create and update only.");
                    }

                    if (action == "delete" && defaults)
                    {
                        throw new ArgumentException("default_for cannot be combined with delete - a deleted signature cannot be a default.");
                    }

                    break;
            }

            SignatureDefaultFor? wanted = defaults || action == "set_default" || action == "clear_default" ? SignatureDefaultFor.Of(request) : null;
            CheckCap(request.BodyText, "body_text");
            CheckCap(request.BodyHtml, "body_html");
            CheckCap(request.BodyRtf, "body_rtf");
            if (edits > MaxTextEdits)
            {
                throw new ArgumentException("replace may carry at most " + MaxTextEdits + " edits per call.");
            }

            if (pictures > MaxPictureChanges)
            {
                throw new ArgumentException("pictures may carry at most " + MaxPictureChanges + " changes per call.");
            }

            foreach (SignatureTextEdit edit in request.Replace ?? Array.Empty<SignatureTextEdit>())
            {
                if (edit == null || string.IsNullOrEmpty(edit.Find))
                {
                    throw new ArgumentException("every replace edit needs a non-empty 'find'.");
                }

                CheckCap(edit.Find, "replace.find");
                CheckCap(edit.Replace, "replace.replace");
            }

            return wanted;
        }

        private static void CheckCap(string? value, string field)
        {
            if (value is { Length: > MailService.BodyCharsCap })
            {
                throw new ArgumentException(field + " exceeds the maximum of " + MailService.BodyCharsCap + " characters.");
            }
        }

        private static SignatureRefusedException ManagedInMailboxRefusal(string name, string account, SignatureRoaming roaming)
        {
            return new SignatureRefusedException("managed_in_mailbox",
                "'" + name + "' is Outlook's local copy of a signature kept in the mailbox of " + account
                + " (roaming signatures: " + roaming.Reason + "). Outlook overwrites local changes to it at its next sync, and "
                + "OutlookAI never writes a mailbox's signature data. Change it in Outlook (File > Options > Mail > Signatures) "
                + "or in Outlook on the web. Nothing was written.");
        }
    }
}
