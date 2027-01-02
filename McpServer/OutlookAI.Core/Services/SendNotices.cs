// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using OutlookAI.Core.Com;

namespace OutlookAI.Core.Services
{
    /// <summary>
    /// What a person has to hear of a mail before it goes, or after it went, beside what every mail has. A file, a name in
    /// From, an address for the answers or a delivery time that somebody set earlier is easily passed over in the fields of
    /// an answer, so each gets a sentence, and only when the mail has it.
    /// </summary>
    internal static class SendNotices
    {
        /// <summary>The sentences for the preview. <paramref name="onBehalfOf"/> is the name it will go out with, or null.</summary>
        internal static IReadOnlyList<string> BeforeTheSend(ComSendableDraftState draft, string? onBehalfOf, string? windowsNotRead, DateTime utcNow)
        {
            ComDraftDelivery delivery = draft.Delivery;
            List<string> say = new List<string>();
            void When(bool applies, Func<string> sentence)
            {
                if (applies)
                {
                    say.Add(sentence());
                }
            }

            int files = draft.Attachments.Count;
            When(files == 1, () => "One file goes with it.");
            When(files > 1, () => Number(files) + " files go with it.");
            When(files > MailService.AttachmentsCap, () => "Only the first " + Number(MailService.AttachmentsCap) + " of them are in attachments.");
            When(draft.LinkedPictures > 0, () => MailService.DescribeLinkedPictures(draft.LinkedPictures)!);
            When(
                draft.Recipients.Count > MailService.RecipientsCap,
                () => "It goes to " + Number(draft.Recipients.Count) + " recipients, and only the first " + Number(MailService.RecipientsCap)
                    + " are in recipients.");

            When(
                files > MailService.AttachmentsCap || draft.Recipients.Count > MailService.RecipientsCap,
                () => "No tool names the rest: show the user the draft with open_in_outlook, and wait until they have looked at those there.");

            IReadOnlyList<string> noAddress = WithoutAddress(draft);
            When(
                noAddress.Count > 0,
                () => "Outlook gives no address for " + string.Join("; ", noAddress) + ": it looks that up while it sends, so who gets the "
                    + "mail is not certain. Ask which address is meant, and put it in with update_draft.");
            When(onBehalfOf != null, () => "It goes out on behalf of " + onBehalfOf + ".");
            When(draft.OtherAccounts.Count > 0, () => SeveralAccounts(draft) + ".");
            When(draft.AccountInFrom != null, () => AnotherFrom(draft) + ".");
            When(delivery.ReplyTo.Count > 0, () => "The answers go to " + string.Join("; ", delivery.ReplyTo) + ", not to the sender.");
            When(
                DeliverAfter(draft, utcNow) != null,
                () => "It is not delivered before " + MailService.UtcText(delivery.DeliverAfterUtc!.Value) + ": until then Outlook keeps it in the Outbox.");
            When(delivery.ReadReceiptRequested, () => "It asks the recipients for a read receipt.");
            When(delivery.DeliveryReceiptRequested, () => "It asks for a delivery receipt.");
            When(ImportanceOf(draft) != null, () => "It is marked as of " + ImportanceOf(draft) + " importance.");
            When(
                delivery.Unread.Count > 0,
                () => "Outlook did not say " + string.Join(", ", delivery.Unread) + ": the user can see that in the draft itself.");
            When(windowsNotRead != null, () => WindowsNotRead(windowsNotRead!) + " They are not in this preview. Ask the user.");
            return say;
        }

        /// <summary>
        /// Why a mail that is sent on the user's words alone is first held back: nobody was shown what these say, and the
        /// user may have meant something else. The first of each pair is the name in the audit log.
        /// </summary>
        internal static IReadOnlyList<(string Name, string Why)> ToThinkAboutFirst(ComSendableDraftState draft, string? thrownAway, string? windowsNotRead)
        {
            List<(string Name, string Why)> reasons = new List<(string Name, string Why)>();
            if (thrownAway != null)
            {
                reasons.Add(("in_deleted_items", "the draft " + thrownAway + " Find out why it was thrown away, and ask the user if their words "
                    + "do not clearly mean this mail."));
            }

            if (draft.OtherAccounts.Count > 0)
            {
                reasons.Add(("several_accounts", Small(SeveralAccounts(draft)) + ". Ask the user if their words do not say which one."));
            }

            if (draft.AccountInFrom != null)
            {
                reasons.Add(("another_account_in_from", Small(AnotherFrom(draft)) + ". Ask the user which one they mean."));
            }

            if (windowsNotRead != null)
            {
                reasons.Add(("windows_not_read", Small(WindowsNotRead(windowsNotRead)) + " They would not go out. Ask the user to save the draft, "
                    + "or to close what stands open in that window."));
            }

            return reasons;
        }

        /// <summary>What the answer to a send adds: what did not go the way "sent" sounds. Null for nothing.</summary>
        internal static string? AfterTheSend(ComSendableDraftState draft, bool windowWasSaved, string? windowsNotRead, DateTime utcNow)
        {
            List<string> say = new List<string>();
            if (windowWasSaved)
            {
                say.Add(MailService.WindowHeldChanges + "The mail went out with those changes: tell the user.");
            }

            if (windowsNotRead != null)
            {
                say.Add(WindowsNotRead(windowsNotRead) + " They did not go out: tell the user.");
            }

            if (DeliverAfter(draft, utcNow) is DateTime at)
            {
                say.Add(WaitsUntil(at));
            }

            return say.Count == 0 ? null : string.Join(" ", say);
        }

        /// <summary>That a mail which was sent is not with anybody yet.</summary>
        internal static string WaitsUntil(DateTime deliverAfterUtc) =>
            "The draft has a delivery time, so Outlook keeps the mail in the Outbox until " + MailService.UtcText(deliverAfterUtc)
            + ": nobody has it before that. Tell the user.";

        /// <summary>The moment before which the mail is not delivered, when that is still to come.</summary>
        internal static DateTime? DeliverAfter(ComSendableDraftState draft, DateTime utcNow) =>
            draft.Delivery.DeliverAfterUtc is DateTime at && at > utcNow ? at : (DateTime?)null;

        /// <summary>"low" or "high"; null for a mail like any other.</summary>
        internal static string? ImportanceOf(ComSendableDraftState draft) =>
            MailService.ImportanceName(draft.Delivery.Importance) is string name && name != "normal" ? name : null;

        /// <summary>The recipients that are only a name, each as the draft has it.</summary>
        internal static IReadOnlyList<string> WithoutAddress(ComSendableDraftState draft) =>
            draft.Recipients.Where(r => string.IsNullOrWhiteSpace(r.Address)).Select(r => r.Name ?? "a recipient without a name").ToList();

        private static string SeveralAccounts(ComSendableDraftState draft) =>
            "The draft does not say which account it is for, and several deliver into its mailbox: it goes out from "
            + draft.ResolvedAccountSmtp + ", and not from " + string.Join(" or ", draft.OtherAccounts)
            + ". For another one, the user picks it under From in the open draft and saves it";

        private static string AnotherFrom(ComSendableDraftState draft) =>
            "The From of the draft names " + draft.AccountInFrom + ", but this tool sends a draft from the account of the mailbox it lies in, "
            + draft.ResolvedAccountSmtp + ". For the other one, the user presses Send in Outlook, or the mail is made anew with new_draft in "
            + "that account";

        internal static string WindowsNotRead(string why) =>
            "A window of Outlook did not say which mail it shows (" + why + "), so the user can have this draft open there with changes that are "
            + "not saved.";

        private static string Small(string sentence) => char.ToLowerInvariant(sentence[0]) + sentence.Substring(1);

        private static string Number(int count) => count.ToString(CultureInfo.InvariantCulture);
    }
}
