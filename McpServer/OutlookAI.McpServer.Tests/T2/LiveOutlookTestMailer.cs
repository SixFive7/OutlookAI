// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics.CodeAnalysis;
using System.Globalization;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The live tests' own hands in Outlook: it sends a tagged mail from the test mailbox to itself, and changes and
/// deletes only what carries both the tag and the run's marker. It is in the test project, so the server has nothing of
/// it. Each call runs on a short-lived STA thread of its own.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The tag without its brackets, in its one spelling: <see cref="SubjectTag"/> and
    /// <see cref="TestFolderNamePrefix"/> are made of it. Outlook's DASL <c>LIKE</c> filters look for this text and
    /// never for the brackets: in a pattern <c>[</c> begins a set of characters, and then nearly every subject matches,
    /// real mail included. <c>T1/CorpusTagSeparationTests</c> keeps the tag of the generated mailboxes apart from it.
    /// </summary>
    public const string TagText = "OutlookAI-McpTest";

    /// <summary>The tag that the subject of every test item must carry.</summary>
    public const string SubjectTag = "[" + TagText + "]";

    /// <summary>
    /// What the name of every test folder must contain. The cleanup compares it exactly, and only in this class.
    /// </summary>
    public const string TestFolderNamePrefix = TagText + "-Folder";

    /// <summary>
    /// Whether <paramref name="subject"/> carries <see cref="SubjectTag"/>, compared letter for letter. Every delete,
    /// move and refusal of this class and every sweep goes by this. It must never become a pattern or a comparison by
    /// language: that can match real mail. Without a subject there is no tag.
    /// </summary>
    public static bool CarriesSubjectTag([NotNullWhen(true)] string? subject)
    {
        return subject != null && subject.Contains(SubjectTag, StringComparison.Ordinal);
    }

    /// <summary>
    /// Whether <paramref name="subject"/> has <see cref="SubjectTag"/> in any letter case. Only for filters that read,
    /// and leave test items out of what a search or a count gives. A delete goes by <see cref="CarriesSubjectTag"/>.
    /// </summary>
    public static bool MentionsSubjectTag([NotNullWhen(true)] string? subject)
    {
        return subject != null && subject.Contains(SubjectTag, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>A subject for a test item of this run: the tag, the run's marker, then the label.</summary>
    public static string TaggedSubject(string runMarker, string label)
    {
        return SubjectTag + " " + runMarker + " " + label;
    }

    /// <summary>
    /// The default folders that are swept for test items: Drafts (16), Inbox (6), Sent Items (5), the Outbox (4), Junk
    /// Email (23), the four Sync Issues folders (19 to 22), in the test mailbox also Contacts and the Calendar
    /// (<see cref="FoldersToSweep"/>), and last Deleted Items (3), where Delete() puts what the others held.
    /// <para>
    /// A test mail can get into some of these by itself. Outlook files copies in the Sync Issues folders of a cached
    /// Exchange mailbox, an Outlook without a window can leave a mail in the Outbox, and Outlook or Exchange can file
    /// one in Junk Email.
    /// </para>
    /// <para>
    /// The Archive folder is left out: somebody's archive can hold 100,000 mails, and a count over them takes minutes.
    /// A cleanup of the test mailbox passes <see cref="HubSweepFolderIdsWithArchive"/>.
    /// </para>
    /// </summary>
    private static readonly int[] SweepFolderIds = { 16, 6, 5, 4, 23, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// The same folders with the Archive folder (39), where archive_mail puts test mails. For the small test mailbox
    /// only: see <see cref="SweepFolderIds"/>.
    /// </summary>
    public static readonly int[] HubSweepFolderIdsWithArchive = { 16, 6, 5, 39, 4, 23, 20, 19, 21, 22, 10, 9, 3 };

    /// <summary>
    /// How many rows the count of every store asks of a folder's table in one call. With 200 a store's whole budget of
    /// 25,000 items takes about 125 calls. A larger block would hold more of somebody's subjects in this process at one
    /// time: each row brings its subject along, which becomes one yes or no and is dropped.
    /// </summary>
    public const int CensusTableRowBatch = 200;

    /// <summary>
    /// How long an ordinary operation may take before the wait gives up. Each of them is a handful of COM calls, so
    /// three minutes say that Outlook hangs.
    /// </summary>
    internal static readonly TimeSpan DefaultStaBudget = TimeSpan.FromMinutes(3);

    /// <summary>
    /// How long the count of every store may take. It has to outlive
    /// <see cref="CensusIdentityPlan.DefaultIdentityTimeBudgetMs"/>, after which the reading of single items stops and
    /// the rest is only counted. With the two equal this wait would end a count that was working, and every live test
    /// would be refused. T1 holds the order.
    /// </summary>
    internal static readonly TimeSpan CensusStaBudget =
        TimeSpan.FromMilliseconds(CensusIdentityPlan.DefaultIdentityTimeBudgetMs) + DefaultStaBudget;

    /// <summary>
    /// Sends a mail from <paramref name="smtpAddress"/> to itself, and refuses when that account is not in the profile:
    /// the tests may send from the test mailbox to the test mailbox and nowhere else. Returns when it was sent, in UTC.
    /// With <paramref name="plainText"/> it is a plain-text mail; without it Outlook makes it in the format it writes
    /// new mail in, HTML on every test machine. With <paramref name="heldFor"/> Outlook is told to deliver it no sooner
    /// than that from now, so it waits in the Outbox and the caller takes it out of there.
    /// </summary>
    public static DateTime SendSelfMail(
        string smtpAddress, string subject, string body, string? attachmentPath, bool plainText = false, TimeSpan? heldFor = null)
    {
        return SendSelfMailWithAttachments(
            smtpAddress, subject, body, attachmentPath == null ? null : new[] { attachmentPath }, plainText ? 1 : null, heldFor: heldFor);
    }

    /// <summary>
    /// The same with several attachments.
    /// </summary>
    /// <param name="bodyFormat">
    /// Outlook's <c>BodyFormat</c> for the mail - 1 plain text, 3 rich text - or null for what this Outlook writes by itself.
    /// </param>
    /// <param name="html">Whether <paramref name="body"/> is HTML, which a body format given then turns into that format.</param>
    public static DateTime SendSelfMailWithAttachments(
        string smtpAddress, string subject, string body, IReadOnlyList<string>? attachmentPaths, int? bodyFormat = null, bool html = false,
        TimeSpan? heldFor = null)
    {
        LiveStoreWriteGuard.Assert(smtpAddress, StoreWriteKind.Send, nameof(SendSelfMail));
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Test mail subject must carry the {SubjectTag} tag.", nameof(subject));
        }

        // Where mail reaches the internet, the one address this sends to has to be the test mailbox's, and the subject
        // needs the run's marker beside the tag.
        LiveRecipientGuard.Assert(new[] { smtpAddress }, nameof(SendSelfMail));
        RefuseUnmarkedSubject(subject, nameof(SendSelfMail));

        return RunSta(() =>
        {
            dynamic app = CreateOutlookApplication();
            dynamic? mail = null;
            dynamic? session = null;
            try
            {
                session = app.Session;
                mail = app.CreateItem(0); // olMailItem
                mail.Subject = subject;
                if (html)
                {
                    mail.HTMLBody = body;
                }

                if (bodyFormat != null)
                {
                    mail.BodyFormat = bodyFormat.Value;
                }

                if (!html)
                {
                    mail.Body = body;
                }

                mail.To = smtpAddress;
                if (heldFor != null)
                {
                    mail.DeferredDeliveryTime = DateTime.Now + heldFor.Value; // Outlook reads it as the machine's own time
                }

                if (attachmentPaths != null && attachmentPaths.Count > 0)
                {
                    dynamic attachments = mail.Attachments;
                    try
                    {
                        foreach (string attachmentPath in attachmentPaths)
                        {
                            // Attachments.Add gives back the attachment it made. Released here, and not by the
                            // garbage collector after the mail was sent.
                            object? added = attachments.Add(attachmentPath);
                            Release(added);
                        }
                    }
                    finally
                    {
                        Release(attachments);
                    }
                }

                // Before Send, or the mail goes out from the default account.
                SetSendingAccount(session, mail, smtpAddress);
                mail.Send();

                // Send() only puts the mail in the Outbox. An Outlook that the tests started themselves, without a
                // window, can leave it there, and the mail then never arrives. So ask for delivery. A profile can
                // refuse that; the wait for the mail decides.
                try
                {
                    session!.SendAndReceive(false);
                }
                catch (COMException)
                {
                }
                catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
                {
                }

                // The clock on the wall and not a stopwatch: a caller compares this with the time that Outlook puts on
                // the mail when it arrives. How long a test waits is measured by LiveWaitBudget.
                return DateTime.UtcNow;
            }
            finally
            {
                Release(mail);
                Release(session);
                Release(app);
            }
        });
    }

    /// <summary>
    /// On the Exchange VM's test account (<see cref="LiveRunItemCheck.Current"/>): refuses a subject without this run's
    /// marker beside the tag, because no sweep, of this run or a later one, could take such an item back. Anywhere else
    /// it does nothing.
    /// </summary>
    private static void RefuseUnmarkedSubject(string subject, string operation)
    {
        string? refusal = LiveRunItemCheck.Current?.RefusalForNewSubject(subject, operation);
        if (refusal != null)
        {
            throw new InvalidOperationException(refusal);
        }
    }

    /// <summary>
    /// Appends text to the body of one draft of this run and saves it, so that the draft no longer fits the confirm
    /// code it was given. Refuses unless the subject carries both the tag and <paramref name="uniqueMarker"/> and the
    /// item is still unsent.
    /// </summary>
    public static void AppendToDraftBody(string storeDisplayName, string entryIdHex, string uniqueMarker, string textToAppend)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(AppendToDraftBody));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(AppendToDraftBody));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            RefuseSentItem(item);
            item.Body = (string)item.Body + textToAppend;
            item.Save();
            return true;
        });
    }

    /// <summary>
    /// Replaces the <c>HTMLBody</c> of one draft of this run. It makes a draft whose signature picture is a link to a
    /// file (<c>file:///</c>) and not a picture in the mail (<c>cid:</c>), so that a test can show that an update puts
    /// the picture in. The same checks as <see cref="AppendToDraftBody"/>.
    /// </summary>
    public static void SetDraftHtmlBody(string storeDisplayName, string entryIdHex, string uniqueMarker, string html)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SetDraftHtmlBody));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SetDraftHtmlBody));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            RefuseSentItem(item);
            item.HTMLBody = html;
            item.Save();
            return true;
        });
    }

    /// <summary>
    /// Gives one received mail of this run what a mail to oneself lacks and a search looks in: a category, a flag with
    /// a title of its own, and in From another name than its sender's, as in a mail sent on somebody's behalf. The same
    /// check of tag and marker as <see cref="AppendToDraftBody"/>. Returns whether Outlook took the name; the rest has
    /// to succeed.
    /// </summary>
    public static bool LabelTaggedMail(
        string storeDisplayName, string entryIdHex, string uniqueMarker, string category, string toDoTitle, string fromName)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(LabelTaggedMail));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(LabelTaggedMail));
        return ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            const string FromNameProperty = "http://schemas.microsoft.com/mapi/proptag/0x0042001F"; // PR_SENT_REPRESENTING_NAME
            bool taken = false;
            dynamic? accessor = null;
            try
            {
                accessor = item.PropertyAccessor;
                accessor.SetProperty(FromNameProperty, fromName);
                item.Save();
                taken = string.Equals((string?)accessor.GetProperty(FromNameProperty), fromName, StringComparison.Ordinal);
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                // Outlook need not let anybody write who a received mail is from.
            }
            finally
            {
                Release(accessor);
            }

            // Last, so that an index that holds the category holds the name as well.
            item.Categories = category;
            item.MarkAsTask(4); // olMarkNoDate
            item.TaskSubject = toDoTitle;
            item.Save();
            return taken;
        });
    }

    /// <summary>
    /// Gives one received mail of this run another time of arrival, so that two can be whole hours apart. The same
    /// check of tag and marker as <see cref="AppendToDraftBody"/>. Throws when Outlook does not keep the time.
    /// </summary>
    public static void SetTimeReceived(string storeDisplayName, string entryIdHex, string uniqueMarker, DateTime receivedUtc)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SetTimeReceived));
        if (string.IsNullOrWhiteSpace(entryIdHex))
        {
            throw new ArgumentException("EntryID required.", nameof(entryIdHex));
        }

        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(SetTimeReceived));
        ChangeTaggedItem(storeDisplayName, entryIdHex, uniqueMarker, item =>
        {
            const string DeliveryTime = "http://schemas.microsoft.com/mapi/proptag/0x0E060040"; // PR_MESSAGE_DELIVERY_TIME, in UTC
            dynamic? accessor = null;
            try
            {
                accessor = item.PropertyAccessor;
                accessor.SetProperty(DeliveryTime, DateTime.SpecifyKind(receivedUtc, DateTimeKind.Utc));
                item.Save();
                DateTime? kept = ComDateValue.FromTableValue((object?)accessor.GetProperty(DeliveryTime));
                if (!SameMail.AtOneTime(kept, receivedUtc))
                {
                    throw new InvalidOperationException("Outlook did not keep the time a mail was given as when it came in.");
                }

                return true;
            }
            finally
            {
                Release(accessor);
            }
        });
    }

    private static void RefuseSentItem(dynamic item)
    {
        if ((bool)item.Sent)
        {
            throw new InvalidOperationException("Refusing to modify: the item is not an unsent draft.");
        }
    }

    /// <summary>
    /// Opens one item by its EntryID and hands it to <paramref name="change"/>, but only when its subject carries both
    /// the tag and <paramref name="uniqueMarker"/>, so that only what this run made is ever changed. The caller asks
    /// the write guard, checks the marker and records the item before it comes here.
    /// </summary>
    private static T ChangeTaggedItem<T>(string storeDisplayName, string entryIdHex, string uniqueMarker, Func<dynamic, T> change)
    {
        return WithStore(storeDisplayName, "the change of an item", (ns, store) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);

                string? subject = null;
                try
                {
                    subject = (string?)item.Subject;
                }
                catch (COMException)
                {
                }

                RequireTagged(subject, uniqueMarker, "change the item");

                return (T)change(item);
            }
            finally
            {
                Release(item);
            }
        });
    }

    /// <summary>
    /// Saves a tagged draft with the files at <paramref name="attachmentPaths"/> in the store's Drafts folder and
    /// returns its EntryID. A draft is indexed as a received mail is, and it does not depend on whether an Outlook
    /// without a window sends what is in its Outbox.
    /// </summary>
    public static string SaveTaggedDraftWithAttachments(
        string storeDisplayName, string subject, string body, IReadOnlyList<string> attachmentPaths)
    {
        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveTaggedDraftWithAttachments));
        if (!CarriesSubjectTag(subject))
        {
            throw new ArgumentException($"Test draft subject must carry the {SubjectTag} tag.", nameof(subject));
        }

        RefuseUnmarkedSubject(subject, nameof(SaveTaggedDraftWithAttachments));

        return WithStore(storeDisplayName, "the attachment draft", (_, store) =>
        {
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            try
            {
                // From the store's own Drafts folder: a draft made with CreateItem goes to the Drafts of the default
                // mailbox.
                drafts = store.GetDefaultFolder(16);
                items = drafts.Items;
                mail = items.Add(0); // olMailItem
                mail.Subject = subject;
                mail.Body = body;

                dynamic attachments = mail.Attachments;
                try
                {
                    foreach (string path in attachmentPaths)
                    {
                        object? added = attachments.Add(path);
                        Release(added);
                    }
                }
                finally
                {
                    Release(attachments);
                }

                mail.Save();
                string entryId = (string)mail.EntryID;
                LiveArtifactLedger.Record(storeDisplayName, entryId, LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithAttachments));
                return entryId;
            }
            finally
            {
                Release(mail);
                Release(items);
                Release(drafts);
            }
        });
    }

    /// <summary><c>OlAttachmentType.olByValue</c>.</summary>
    private const int OlByValue = 1;

    /// <summary><c>OlAttachmentType.olEmbeddeditem</c>.</summary>
    private const int OlEmbeddedItem = 5;

    /// <summary>
    /// The same, with the name of each attachment chosen by the caller, for <c>T2/LiveAttachmentNameEncodingTests</c>.
    /// Outlook leaves three ways open: the file's own name, which can hold <c>%</c> and none of <c>/ \ * ?</c>; a
    /// <c>DisplayName</c>, which can hold anything; and a mail as the attachment, which Outlook names after its
    /// subject. It refuses to write PR_ATTACH_LONG_FILENAME through the PropertyAccessor. Each attachment is read back
    /// after the save, and one that Outlook refuses is reported and not thrown.
    /// <para>
    /// <see cref="RefuseNamedAttachmentDraft"/> refuses before Outlook is asked anything. A mail as the attachment has
    /// to be one of this run in the same store, with both the tag and <paramref name="uniqueMarker"/> in its subject,
    /// or nothing is saved. The draft holds a copy; the mail itself stays where it was, for the caller's cleanup.
    /// </para>
    /// </summary>
    public static NamedAttachmentDraft SaveTaggedDraftWithNamedAttachments(
        string storeDisplayName,
        string subject,
        string body,
        IReadOnlyList<NamedAttachment> attachments,
        string? uniqueMarker = null)
    {
        string? refusal = RefuseNamedAttachmentDraft(subject, attachments, uniqueMarker);
        if (refusal != null)
        {
            throw new ArgumentException(refusal, nameof(attachments));
        }

        LiveStoreWriteGuard.Assert(storeDisplayName, StoreWriteKind.Draft, nameof(SaveTaggedDraftWithNamedAttachments));
        RefuseUnmarkedSubject(subject, nameof(SaveTaggedDraftWithNamedAttachments));

        return WithStore(storeDisplayName, "the named-attachment draft", (ns, store) =>
        {
            dynamic? drafts = null;
            dynamic? items = null;
            dynamic? mail = null;
            dynamic? collection = null;
            List<string?> setErrors = new();
            try
            {
                string storeId = (string)store.StoreID;

                // From the store's own Drafts folder: a draft made with CreateItem goes to the Drafts of the default
                // mailbox.
                drafts = store.GetDefaultFolder(16);
                items = drafts.Items;
                mail = items.Add(0); // olMailItem
                mail.Subject = subject;
                mail.Body = body;

                collection = mail.Attachments;
                foreach (NamedAttachment requested in attachments)
                {
                    dynamic? attachment = null;
                    dynamic? source = null;
                    try
                    {
                        if (requested.EmbeddedEntryId != null)
                        {
                            source = ns.GetItemFromID(requested.EmbeddedEntryId, storeId);
                            string? sourceSubject = (string?)source.Subject;
                            if (!CarriesSubjectTag(sourceSubject) || !sourceSubject.Contains(uniqueMarker!, StringComparison.Ordinal))
                            {
                                throw new InvalidOperationException(
                                    "Refusing to embed an item that is not this run's own tagged item; nothing was saved.");
                            }

                            attachment = collection.Add(source, OlEmbeddedItem);
                        }
                        else
                        {
                            attachment = collection.Add(requested.Path!, OlByValue);
                            if (requested.DisplayName != null)
                            {
                                attachment.DisplayName = requested.DisplayName;
                            }
                        }

                        setErrors.Add(null);
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        setErrors.Add(ex.GetType().Name + ": " + ex.Message);
                    }
                    finally
                    {
                        Release(source);
                        Release(attachment);
                    }
                }

                mail.Save();
                string entryId = (string)mail.EntryID;
                LiveArtifactLedger.Record(storeDisplayName, entryId, uniqueMarker ?? LedgerMarkerOf(subject), nameof(SaveTaggedDraftWithNamedAttachments));

                // What Outlook kept, in the order of the attachments.
                List<NamedAttachmentReading> readings = new();
                int count = (int)collection.Count;
                for (int i = 0; i < attachments.Count; i++)
                {
                    string? fileName = null;
                    string? displayName = null;
                    if (i + 1 <= count)
                    {
                        dynamic? attachment = null;
                        try
                        {
                            attachment = collection[i + 1];
                            fileName = (string?)attachment.FileName;
                            displayName = (string?)attachment.DisplayName;
                        }
                        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                        {
                            setErrors[i] ??= "read back: " + ex.GetType().Name;
                        }
                        finally
                        {
                            Release(attachment);
                        }
                    }

                    readings.Add(new NamedAttachmentReading(attachments[i].Describe(), fileName, displayName, setErrors[i]));
                }

                return new NamedAttachmentDraft(entryId, readings);
            }
            finally
            {
                Release(collection);
                Release(mail);
                Release(items);
                Release(drafts);
            }
        });
    }

    /// <summary>
    /// Why <see cref="SaveTaggedDraftWithNamedAttachments"/> refuses a request, or null when it may run. It asks
    /// Outlook nothing, so T1 tries each case (<c>T1/AttachmentNameEncodingTests</c>).
    /// </summary>
    internal static string? RefuseNamedAttachmentDraft(string? subject, IReadOnlyList<NamedAttachment>? attachments, string? uniqueMarker)
    {
        if (!CarriesSubjectTag(subject))
        {
            return "Test draft subject must carry the " + SubjectTag + " tag.";
        }

        if (attachments == null || attachments.Count == 0)
        {
            return "A named-attachment draft needs at least one attachment.";
        }

        foreach (NamedAttachment attachment in attachments)
        {
            if ((attachment.Path == null) == (attachment.EmbeddedEntryId == null))
            {
                return "Each attachment is a file or an embedded item - exactly one of the two.";
            }

            if (attachment.EmbeddedEntryId != null && attachment.DisplayName != null)
            {
                return "An embedded item is named after its subject; only a file takes a display name.";
            }
        }

        if (attachments.Any(a => a.EmbeddedEntryId != null) && !IsStrongMarker(uniqueMarker))
        {
            return "Embedding an item needs this run's marker, to prove the item is this run's.";
        }

        return null;
    }

    /// <summary>What <paramref name="read"/> gives, or nothing when Outlook refuses: for an ID or a value that is compared.</summary>
    private static T? TryRead<T>(Func<T?> read)
    {
        try
        {
            return read();
        }
        catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
        {
            return default;
        }
    }

    internal static dynamic? FindStore(dynamic stores, string storeDisplayName) =>
        OutlookAutomation.FindStore((object)stores, storeDisplayName);

    /// <summary>
    /// The account of the profile whose SMTP address is <paramref name="smtpAddress"/>, for the caller to release, or
    /// null.
    /// </summary>
    /// <summary>
    /// Makes <paramref name="mail"/> go out from the account with this address, and reads back that it does. Throws when the
    /// profile has no such account or Outlook kept another one: without that the mail stays with the account Outlook chose by
    /// itself, and on the Exchange VM that is the one of a real mailbox. Call it before the mail is saved or sent.
    /// </summary>
    internal static void SetSendingAccount(dynamic session, dynamic mail, string smtpAddress)
    {
        object? accounts = null;
        object? account = null;
        dynamic? kept = null;
        try
        {
            accounts = (object?)session.Accounts;
            account = FindAccountBySmtp(accounts!, smtpAddress)
                ?? throw new InvalidOperationException(
                    "The profile has no account with the address of the test mailbox, and a test writes mail from no other account.");
            OutlookComSession.SetSendUsingAccount((object)mail, account);
            kept = mail.SendUsingAccount;
            if (!string.Equals(kept == null ? null : (string?)kept.SmtpAddress, smtpAddress, StringComparison.OrdinalIgnoreCase))
            {
                throw new InvalidOperationException("Outlook did not take the account of the test mailbox for this mail, so it is not saved or sent.");
            }
        }
        finally
        {
            Release(kept);
            Release(account);
            Release(accounts);
        }
    }

    private static object? FindAccountBySmtp(dynamic accounts, string smtpAddress)
    {
        int count = accounts.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic account = accounts[i];
            string? accountSmtp = null;
            try
            {
                accountSmtp = (string?)account.SmtpAddress;
            }
            catch (COMException)
            {
            }

            if (string.Equals(accountSmtp, smtpAddress, StringComparison.OrdinalIgnoreCase))
            {
                return account;
            }

            Release(account);
        }

        return null;
    }

    internal static dynamic CreateOutlookApplication() => OutlookAutomation.CreateApplication();

    /// <summary>
    /// Asks Outlook to send what is in the Outbox and to fetch waiting mail, and ignores a refusal. A wait for a mail
    /// calls it again and again: <c>Send()</c> only puts a mail in the Outbox, and <c>SendAndReceive</c> returns before
    /// it is done and says nothing, so one call can fetch before the mail was handed over. Without a further call the
    /// mail waits for Outlook's own schedule, half an hour by default.
    /// </summary>
    internal static void RequestDelivery()
    {
        RunSta<object?>(() =>
        {
            dynamic? app = null;
            dynamic? session = null;
            try
            {
                app = CreateOutlookApplication();
                session = app.Session;
                session.SendAndReceive(false);
            }
            catch (COMException)
            {
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException)
            {
            }
            finally
            {
                Release(session);
                Release(app);
            }

            return null;
        });
    }

    /// <summary>Refuses a marker that is too short to tell this run's items from any other.</summary>
    internal static void RequireStrongMarker([NotNull] string? uniqueMarker)
    {
        if (!IsStrongMarker(uniqueMarker))
        {
            throw new ArgumentException("Marker too weak for a safe item filter.", nameof(uniqueMarker));
        }
    }

    internal static bool IsStrongMarker([NotNullWhen(true)] string? uniqueMarker) =>
        !string.IsNullOrWhiteSpace(uniqueMarker) && uniqueMarker.Length >= ArtifactLedger.MinimumMarkerLength;

    /// <summary>
    /// Refuses an item whose subject does not carry both the tag and this run's marker, letter for letter: the check before
    /// every helper here touches one.
    /// </summary>
    /// <param name="doing">What is refused, as in "Refusing to delete the item".</param>
    private static void RequireTagged(string? subject, string uniqueMarker, string doing)
    {
        if (!CarriesSubjectTag(subject) || !subject.Contains(uniqueMarker, StringComparison.Ordinal))
        {
            throw new InvalidOperationException(
                "Refusing to " + doing + ": its subject does not carry both the test tag and this run's marker.");
        }
    }

    /// <summary>
    /// What <paramref name="read"/> gives, null for an empty text, or a text that says why Outlook did not answer: for what is
    /// printed, and where a refusal must not look like a value that is not there.
    /// </summary>
    private static string? ReadOrSayWhy(Func<string?> read)
    {
        try
        {
            string? value = read();
            return string.IsNullOrEmpty(value) ? null : value;
        }
        catch (Exception ex) when (ex is COMException or RuntimeBinderException)
        {
            return "(unreadable: " + ex.GetType().Name + ")";
        }
    }

    /// <summary>
    /// The one way into a store: Outlook, its session and the store of that name, on a thread of its own for as long as
    /// <paramref name="work"/> takes, and released after it. It does not check which mail <paramref name="work"/> may
    /// touch; each helper checks tag and marker itself.
    /// </summary>
    /// <param name="purpose">What the store is opened for, as the message names it when the store is not there.</param>
    private static T WithStore<T>(string storeDisplayName, string purpose, Func<dynamic, dynamic, T> work, TimeSpan? budget = null) =>
        RunSta(() => WithOpenStore(storeDisplayName, purpose, (_, ns, store) => work((object)ns, (object)store)), budget);

    /// <summary><see cref="WithStore"/> on the calling thread, which also hands over Outlook itself.</summary>
    private static T WithOpenStore<T>(string storeDisplayName, string purpose, Func<dynamic, dynamic, dynamic, T> work)
    {
        dynamic app = CreateOutlookApplication();
        dynamic? ns = null;
        dynamic? stores = null;
        object? store = null;
        try
        {
            ns = app.GetNamespace("MAPI");
            stores = ns.Stores;
            store = FindStore(stores, storeDisplayName)
                ?? throw new InvalidOperationException("Store not found for " + purpose + ".");
            return work((object)app, (object)ns, store);
        }
        finally
        {
            Release(store);
            Release(stores);
            Release(ns);
            Release(app);
        }
    }

    /// <summary>
    /// Runs <paramref name="work"/> on an STA thread of its own and waits for it. A caller that is an STA thread itself
    /// waits for an event and not with <see cref="Thread.Join(TimeSpan)"/>: in a Join under .NET 11 it serves no calls
    /// to its own COM objects. A garbage collection during the wait then cannot release those objects, no other thread
    /// can end, and the caller waits out its whole time for work that is done.
    /// </summary>
    internal static T RunSta<T>(Func<T> work, TimeSpan? budget = null)
    {
        TimeSpan join = budget ?? DefaultStaBudget;
        T result = default!;
        Exception? failure = null;
        ManualResetEvent done = new(false); // not disposed: work that ends after its time still sets it
        var thread = new Thread(() =>
        {
            try
            {
                result = work();
            }
            catch (Exception ex)
            {
                failure = ex;
            }

            done.Set();
        })
        {
            IsBackground = true,
            Name = "OutlookAI.TestMailer.Sta",
        };
        thread.SetApartmentState(ApartmentState.STA);
        thread.Start();
        if (Thread.CurrentThread.GetApartmentState() == ApartmentState.STA ? !done.WaitOne(join) : !thread.Join(join))
        {
            throw new TimeoutException(
                "Test mailer STA operation timed out after "
                + join.TotalSeconds.ToString("0", CultureInfo.InvariantCulture) + " s.");
        }

        if (failure != null)
        {
            throw new InvalidOperationException("Test mailer operation failed.", failure);
        }

        return result;
    }

    internal static void Release(object? comObject) => ComObjects.Release(comObject);
}

/// <summary>
/// One attachment for <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/>: a file
/// (<paramref name="Path"/>, whose name becomes the attachment's), with a <paramref name="DisplayName"/> if wanted; or
/// a mail of this run in the same store (<paramref name="EmbeddedEntryId"/>), which Outlook names after its subject.
/// </summary>
public sealed record NamedAttachment(string? Path, string? DisplayName = null, string? EmbeddedEntryId = null)
{
    /// <summary>What was asked for, for the test's output.</summary>
    public string Describe()
    {
        if (EmbeddedEntryId != null)
        {
            return "embedded item";
        }

        string file = "file '" + System.IO.Path.GetFileName(Path) + "'";
        return DisplayName == null ? file : file + " shown as '" + DisplayName + "'";
    }
}

/// <summary>What one named attachment holds after the save.</summary>
public sealed record NamedAttachmentReading(string Requested, string? StoredFileName, string? StoredDisplayName, string? Error);

/// <summary>The draft <see cref="LiveOutlookTestMailer.SaveTaggedDraftWithNamedAttachments"/> saved, and what each attachment holds.</summary>
public sealed record NamedAttachmentDraft(string EntryId, IReadOnlyList<NamedAttachmentReading> Attachments);
