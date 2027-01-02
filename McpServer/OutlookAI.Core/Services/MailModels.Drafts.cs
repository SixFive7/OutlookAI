// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

// What the draft tools and send answer.

using System;
using System.Collections.Generic;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What every draft tool says of the draft: <see cref="DraftOutcome"/> for the ones that make one,
    /// <see cref="UpdateDraftOutcome"/> for update_draft. The order of the fields in the JSON differs between the two,
    /// because the fields of the signature stand in another place. So no order is set here: <c>DraftResultKeyOrder</c>
    /// gives each its own, and T1 DraftOutcomeOrderTests holds both.
    /// </summary>
    public abstract class DraftOutcomeBase
    {
        /// <summary>
        /// The id of the hit, when one was asked for: of the mail that is answered or forwarded, or of the draft that
        /// is changed.
        /// </summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the saved draft.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Store { get; set; }

        /// <summary>The name of the folder the saved draft is in: Drafts, in the language of the mailbox, or a folder under it.</summary>
        public string? Folder { get; set; }

        /// <summary>The address the draft is sent from.</summary>
        public string? Account { get; set; }

        /// <summary>The subject as it was saved: the one the call gave, or Outlook's own, with RE: or FW:, of a reply or forward.</summary>
        public string? Subject { get; set; }

        /// <summary>True when the draft was opened in a window of Outlook.</summary>
        public bool Displayed { get; set; }

        /// <summary>
        /// The conversation. A reply or forward is in that of its mail, and on Exchange it stays there with another
        /// subject. In another kind of mailbox Outlook then gives it an id of its own.
        /// </summary>
        public string? ConversationId { get; set; }

        /// <summary>The recipients of the draft, at most <see cref="MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<RecipientView>? Recipients { get; set; }

        /// <summary>
        /// True when <see cref="Recipients"/> is not complete: there were more than the cap, or Outlook did not give
        /// all. Null otherwise.
        /// </summary>
        public bool? RecipientsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? RecipientsTotal { get; set; }

        /// <summary>
        /// What is likely wrong with who gets it: a reply that goes to nobody but its own sender. Null otherwise.
        /// </summary>
        public string? RecipientsAdvice { get; set; }

        /// <summary>
        /// The addresses that Outlook could not find; null for none. They stay on the draft, where the user can correct
        /// them. At most <see cref="MailService.UnresolvedRecipientsCap"/>.
        /// </summary>
        public IReadOnlyList<string>? UnresolvedRecipients { get; set; }

        /// <summary>True when <see cref="UnresolvedRecipients"/> was cut; null when it is complete.</summary>
        public bool? UnresolvedRecipientsTruncated { get; set; }

        /// <summary>How many there are, when the list was cut; null otherwise.</summary>
        public int? UnresolvedRecipientsTotal { get; set; }

        /// <summary>
        /// What to do when the list was cut (<see cref="MailService.DescribeUnresolvedRecipientCap"/>).
        /// </summary>
        public string? UnresolvedRecipientsAdvice { get; set; }

        /// <summary>
        /// Whether the topic of the conversation stayed, so that the draft is still grouped with it. Null when the
        /// subject was not changed.
        /// </summary>
        public bool? ConversationTopicPreserved { get; set; }

        /// <summary>"low" or "high"; null for normal.</summary>
        public string? Importance { get; set; }

        /// <summary>True when a read receipt is asked for; null otherwise.</summary>
        public bool? ReadReceiptRequested { get; set; }

        /// <summary>
        /// The signature that went in, null for none (<see cref="DraftOutcome.SignatureSource"/> says why). For
        /// update_draft the one that was asked for, "none" when it was taken out.
        /// </summary>
        public string? Signature { get; set; }

        /// <summary>
        /// Whether that signature went in; null when none was asked for. False means that the draft has no signature:
        /// the default does not take its place. update_draft with the same signature tries again.
        /// </summary>
        public bool? SignatureApplied { get; set; }

        /// <summary>
        /// Why this signature, or why none. For update_draft only when a signature was put in or taken out.
        /// </summary>
        public string? SignatureReason { get; set; }

        /// <summary>The default signature of the account, when the draft has another. update_draft takes it.</summary>
        public string? SignatureSuggestion { get; set; }

        /// <summary>"text" (from body) or "html" (from body_html); for an update, null without a body.</summary>
        public string? BodyFormat { get; set; }

        /// <summary>
        /// "wordEditor" when the text went in through Outlook's editor, as in its own window, or "html" when it was set
        /// as a whole. Then it can look less good: read with include_html shows it. For an update, null without a body.
        /// </summary>
        public string? BodyPlacement { get; set; }

        /// <summary>
        /// What was changed in body_html: taken out, unwrapped, escaped or repaired. Null when nothing was.
        /// </summary>
        public IReadOnlyList<string>? HtmlAdjustments { get; set; }

        /// <summary>
        /// The files on the saved draft, as Outlook gives them and not as they were asked for. Null for none.
        /// </summary>
        public IReadOnlyList<AttachmentView>? Attachments { get; set; }

        /// <summary>
        /// True when <see cref="Attachments"/> is not complete: there were more than
        /// <see cref="MailService.AttachmentsCap"/>, or Outlook did not give all. Null otherwise.
        /// </summary>
        public bool? AttachmentsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? AttachmentsTotal { get; set; }

        /// <summary>
        /// What all the files of the draft weigh together in bytes, also those the cap cut from the list. Null for none, and
        /// when Outlook did not give every file with its size.
        /// </summary>
        public long? AttachmentsTotalBytes { get; set; }

        /// <summary>
        /// What to tell the user when a picture in the text is only a link to a file, which nobody else can see
        /// (<see cref="MailService.DescribeLinkedPictures"/>); null otherwise.
        /// </summary>
        public string? LinkedPicturesAdvice { get; set; }
    }

    /// <summary>What the tools that make a draft answer. The draft is saved and not sent.</summary>
    public sealed class DraftOutcome : DraftOutcomeBase
    {
        /// <summary>"new", "reply", "replyall" or "forward".</summary>
        public string Kind { get; set; } = "new";

        /// <summary>The EntryID of the mail that is answered or forwarded.</summary>
        public string? SourceEntryId { get; set; }

        /// <summary>True when the account it is sent from was set.</summary>
        public bool AccountResolved { get; set; }

        /// <summary>
        /// True when a default signature went in, by OutlookAI or by Outlook itself. False for one that was asked for
        /// (<see cref="DraftOutcomeBase.Signature"/>).
        /// </summary>
        public bool SignatureInjected { get; set; }

        /// <summary>requested, accountDefault or none.</summary>
        public string? SignatureSource { get; set; }

        /// <summary>The Outlook profile whose defaults were used.</summary>
        public string? SignatureProfile { get; set; }

        /// <summary>Why <see cref="SignatureSuggestion"/>.</summary>
        public string? SignatureSuggestionReason { get; set; }

        /// <summary>
        /// Why the signature did not go in, without anything of a mail. The draft is there, without one.
        /// </summary>
        public string? SignatureError { get; set; }

        /// <summary>
        /// True when Outlook showed no window and gave its editor only after a window was opened for a moment. Null
        /// otherwise. The draft is as good either way.
        /// </summary>
        public bool? ComposeSurfacePromoted { get; set; }

        /// <summary>
        /// Why Outlook's editor was not used; null when it was. It is told whatever was asked, because such a draft has
        /// less than it should.
        /// </summary>
        public string? ComposeSurfaceError { get; set; }

        /// <summary>What to do then.</summary>
        public string? ComposeSurfaceAdvice { get; set; }

        /// <summary>How many files were asked for, to compare with the list of attachments; null for none.</summary>
        public int? AttachmentsRequested { get; set; }

        /// <summary>
        /// What to tell the user of a reply that goes to another address than the mail came from, because the mail asks
        /// for that; null otherwise.
        /// </summary>
        public string? ReplyToAdvice { get; set; }
    }

    /// <summary>
    /// What update_draft answers, from the draft as it was saved. <see cref="Changed"/> names the parts that were
    /// changed.
    /// </summary>
    public sealed class UpdateDraftOutcome : DraftOutcomeBase
    {
        /// <summary>Always "updated"; a refusal is an error.</summary>
        public string Status { get; set; } = "updated";

        /// <summary>
        /// True when this call finished an earlier one of which nobody knew how it ended; null otherwise.
        /// </summary>
        public bool? Resumed { get; set; }

        /// <summary>What that means for the other fields.</summary>
        public string? ResumedAdvice { get; set; }

        /// <summary>What to do when a window of Outlook did not say whether the user has the draft open there; null otherwise.</summary>
        public string? WindowAdvice { get; set; }

        /// <summary>The parts that were changed (body, subject, to, cc, bcc, ...).</summary>
        public IReadOnlyList<string>? Changed { get; set; }

        /// <summary>For signature="none": true when the signature was taken out, false when there was none.</summary>
        public bool? SignatureRemoved { get; set; }

        /// <summary>
        /// The pictures, tables, charts and Office objects that the draft had before and still has, each by its marker
        /// (<c>[[picture:1]]</c>, a table's with its text), numbered as they are now. What came with the new body is
        /// not among them.
        /// </summary>
        public IReadOnlyList<string>? ObjectsKept { get; set; }

        /// <summary>Those that were taken out, numbered as they were before.</summary>
        public IReadOnlyList<string>? ObjectsRemoved { get; set; }

        /// <summary>What to do about <see cref="ObjectsKept"/>, and what the body's own markers did not do.</summary>
        public string? ObjectsAdvice { get; set; }

        public IReadOnlyList<string>? AttachmentsAdded { get; set; }

        public IReadOnlyList<string>? AttachmentsRemoved { get; set; }

        /// <summary>Names to take out that the draft does not have, such as one with a typing mistake.</summary>
        public IReadOnlyList<string>? AttachmentsNotFound { get; set; }

        /// <summary>
        /// Files that Outlook refused to attach, and those of the same name after one, which were not tried. The rest of the
        /// change was done.
        /// </summary>
        public IReadOnlyList<string>? AttachmentsFailed { get; set; }

        /// <summary>
        /// Files that were to go and of which the draft still has one: Outlook did not take it out, or refused the new one of
        /// that name, and then the old one stays on purpose.
        /// </summary>
        public IReadOnlyList<string>? AttachmentsKept { get; set; }

        /// <summary>
        /// How many pictures in the text were lost; null for none. Word cannot keep a picture that is only a link to a
        /// file (<c>file:///</c>). <see cref="InlineImagesAdvice"/> says what helps.
        /// </summary>
        public int? InlineImagesDropped { get; set; }

        public string? InlineImagesAdvice { get; set; }
    }

    /// <summary>
    /// What discard_draft answers. The draft is in Deleted Items, and with <see cref="NewEntryId"/> and
    /// <see cref="FromFolderId"/> it can be moved back.
    /// </summary>
    public sealed class DiscardDraftOutcome
    {
        /// <summary>Always "discarded".</summary>
        public string Status { get; set; } = "discarded";

        /// <summary>Always true.</summary>
        public bool Discarded { get; set; }

        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID it had, which opens nothing now.</summary>
        public string EntryId { get; set; } = string.Empty;

        /// <summary>The EntryID it has in Deleted Items, when it was found there.</summary>
        public string? NewEntryId { get; set; }

        public string? Store { get; set; }

        /// <summary>The folder it was in, for reading.</summary>
        public string? FromFolder { get; set; }

        /// <summary>The ID of the folder it was in. move_mail puts it back with this as folder_id.</summary>
        public string? FromFolderId { get; set; }

        /// <summary>The name of Deleted Items, in the language of the mailbox.</summary>
        public string? ToFolder { get; set; }

        public string? Subject { get; set; }

        /// <summary>How to undo it.</summary>
        public string? Advice { get; set; }
    }

    /// <summary>
    /// What send answers. "confirmation_required": nothing was sent, and this shows what would go out, with the code
    /// that sends it. "sent": the mail went out from the account named here. "already_sent": an earlier call sent it,
    /// and this one sent nothing.
    /// </summary>
    public sealed class SendOutcome
    {
        public string Status { get; set; } = "confirmation_required";

        /// <summary>True when the mail went out, by this call or an earlier one.</summary>
        public bool Sent { get; set; }

        /// <summary>What to do with this answer.</summary>
        public string? Warning { get; set; }

        /// <summary>The code that sends the draft as it is now (preview only).</summary>
        public string? ConfirmToken { get; set; }

        /// <summary>The id of the hit, when one was asked for.</summary>
        public string? Id { get; set; }

        /// <summary>The EntryID of the draft. On Exchange it opens nothing once the mail is sent.</summary>
        public string EntryId { get; set; } = string.Empty;

        public string? Store { get; set; }

        /// <summary>The folder of the draft (preview only).</summary>
        public string? Folder { get; set; }

        /// <summary>The address it is sent from, which is the account of the mailbox that holds the draft.</summary>
        public string? Account { get; set; }

        /// <summary>True when the account read back right before <c>Send()</c> was that one (status "sent").</summary>
        public bool? AccountVerified { get; set; }

        /// <summary>
        /// Who the mail goes out on behalf of: the name the call asked for, or the one in the draft's own From. Null for nobody.
        /// </summary>
        public string? SentOnBehalfOf { get; set; }

        /// <summary>Where the answers go, when that is not the sender.</summary>
        public IReadOnlyList<string>? ReplyTo { get; set; }

        /// <summary>The delivery time of the mail, when it is still to come: until then Outlook keeps it in the Outbox.</summary>
        public DateTime? DeliverAfterUtc { get; set; }

        /// <summary>True when the mail asks who gets it for a read receipt; null otherwise.</summary>
        public bool? ReadReceiptRequested { get; set; }

        /// <summary>True when the mail asks for a delivery receipt; null otherwise.</summary>
        public bool? DeliveryReceiptRequested { get; set; }

        /// <summary>"low" or "high"; null for normal.</summary>
        public string? Importance { get; set; }

        public string? Subject { get; set; }

        /// <summary>The recipients, at most <see cref="MailService.RecipientsCap"/>.</summary>
        public IReadOnlyList<RecipientView>? Recipients { get; set; }

        /// <summary>
        /// True when <see cref="Recipients"/> is not complete; null otherwise. The mail goes to all of them.
        /// </summary>
        public bool? RecipientsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? RecipientsTotal { get; set; }

        /// <summary>
        /// The recipients Outlook has no address for (preview only); null for none. At most
        /// <see cref="MailService.UnresolvedRecipientsCap"/>.
        /// </summary>
        public IReadOnlyList<string>? UnresolvedRecipients { get; set; }

        /// <summary>
        /// The text as it would go out, with the signature and the quoted mail (preview only), from its beginning.
        /// </summary>
        public string? Body { get; set; }

        /// <summary>The length of the whole text (preview only).</summary>
        public int? BodyTotalChars { get; set; }

        /// <summary>True when <see cref="Body"/> was cut; null otherwise. read gives the rest.</summary>
        public bool? BodyTruncated { get; set; }

        /// <summary>The files that would go with it (preview only); null for none.</summary>
        public IReadOnlyList<AttachmentView>? Attachments { get; set; }

        /// <summary>
        /// True when <see cref="Attachments"/> was cut; null otherwise. Every file goes with the mail.
        /// </summary>
        public bool? AttachmentsTruncated { get; set; }

        /// <summary>How many there are, when the cap cut the list.</summary>
        public int? AttachmentsTotal { get; set; }

        /// <summary>The user's words this mail was sent on, as the audit log has them.</summary>
        public string? UserDirection { get; set; }

        /// <summary>
        /// Why a confirm_token beside the user's words did not count, "draft_changed", "windows_not_read" or
        /// "wrong_confirm_token", when the words sent the mail.
        /// </summary>
        public string? ConfirmTokenIgnored { get; set; }

        /// <summary>When an earlier call sent it, where the audit log has that (status "already_sent").</summary>
        public DateTime? SentAtUtc { get; set; }
    }
}
