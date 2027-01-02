// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Text.Json.Serialization.Metadata;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// The key order of the two draft results' JSON. Every field the two results share is declared once, in
/// <see cref="DraftOutcomeBase"/>, and their orders differ: the signature fields follow the subject in a new or derived
/// draft's and the read receipt in update_draft's. No position written on a shared field could give both, so each
/// result's order is set here, as a contract modifier on the tool layer's JSON settings
/// (<see cref="OutlookTools.Json"/>), which alone write these results. T1 <c>DraftOutcomeOrderTests</c> holds both
/// orders through those settings.
/// </summary>
internal static class DraftResultKeyOrder
{
    /// <summary>new_draft's, reply_draft's, replyall_draft's and forward_draft's keys, in the order they are written.</summary>
    private static readonly string[] Draft =
    {
        nameof(DraftOutcome.Kind),
        nameof(DraftOutcome.Id),
        nameof(DraftOutcome.SourceEntryId),
        nameof(DraftOutcome.EntryId),
        nameof(DraftOutcome.Store),
        nameof(DraftOutcome.Folder),
        nameof(DraftOutcome.Account),
        nameof(DraftOutcome.AccountResolved),
        nameof(DraftOutcome.Subject),
        nameof(DraftOutcome.SignatureInjected),
        nameof(DraftOutcome.Signature),
        nameof(DraftOutcome.SignatureSource),
        nameof(DraftOutcome.SignatureReason),
        nameof(DraftOutcome.SignatureProfile),
        nameof(DraftOutcome.SignatureSuggestion),
        nameof(DraftOutcome.SignatureSuggestionReason),
        nameof(DraftOutcome.SignatureApplied),
        nameof(DraftOutcome.SignatureError),
        nameof(DraftOutcome.Displayed),
        nameof(DraftOutcome.ConversationId),
        nameof(DraftOutcome.Recipients),
        nameof(DraftOutcome.RecipientsTruncated),
        nameof(DraftOutcome.RecipientsTotal),
        nameof(DraftOutcome.RecipientsAdvice),
        nameof(DraftOutcome.UnresolvedRecipients),
        nameof(DraftOutcome.UnresolvedRecipientsTruncated),
        nameof(DraftOutcome.UnresolvedRecipientsTotal),
        nameof(DraftOutcome.UnresolvedRecipientsAdvice),
        nameof(DraftOutcome.ConversationTopicPreserved),
        nameof(DraftOutcome.Importance),
        nameof(DraftOutcome.ReadReceiptRequested),
        nameof(DraftOutcome.BodyFormat),
        nameof(DraftOutcome.BodyPlacement),
        nameof(DraftOutcome.ComposeSurfacePromoted),
        nameof(DraftOutcome.ComposeSurfaceError),
        nameof(DraftOutcome.ComposeSurfaceAdvice),
        nameof(DraftOutcome.HtmlAdjustments),
        nameof(DraftOutcome.Attachments),
        nameof(DraftOutcome.AttachmentsTotalBytes),
        nameof(DraftOutcome.AttachmentsRequested),
        nameof(DraftOutcome.ReplyToAdvice),
        nameof(DraftOutcome.LinkedPicturesAdvice),
    };

    /// <summary>update_draft's keys, in the order they are written.</summary>
    private static readonly string[] Update =
    {
        nameof(UpdateDraftOutcome.Status),
        nameof(UpdateDraftOutcome.Resumed),
        nameof(UpdateDraftOutcome.ResumedAdvice),
        nameof(UpdateDraftOutcome.Id),
        nameof(UpdateDraftOutcome.EntryId),
        nameof(UpdateDraftOutcome.Store),
        nameof(UpdateDraftOutcome.Folder),
        nameof(UpdateDraftOutcome.Account),
        nameof(UpdateDraftOutcome.Subject),
        nameof(UpdateDraftOutcome.Changed),
        nameof(UpdateDraftOutcome.Displayed),
        nameof(UpdateDraftOutcome.WindowAdvice),
        nameof(UpdateDraftOutcome.ConversationId),
        nameof(UpdateDraftOutcome.Recipients),
        nameof(UpdateDraftOutcome.RecipientsTruncated),
        nameof(UpdateDraftOutcome.RecipientsTotal),
        nameof(UpdateDraftOutcome.RecipientsAdvice),
        nameof(UpdateDraftOutcome.UnresolvedRecipients),
        nameof(UpdateDraftOutcome.UnresolvedRecipientsTruncated),
        nameof(UpdateDraftOutcome.UnresolvedRecipientsTotal),
        nameof(UpdateDraftOutcome.UnresolvedRecipientsAdvice),
        nameof(UpdateDraftOutcome.ConversationTopicPreserved),
        nameof(UpdateDraftOutcome.Importance),
        nameof(UpdateDraftOutcome.ReadReceiptRequested),
        nameof(UpdateDraftOutcome.Signature),
        nameof(UpdateDraftOutcome.SignatureApplied),
        nameof(UpdateDraftOutcome.SignatureRemoved),
        nameof(UpdateDraftOutcome.SignatureReason),
        nameof(UpdateDraftOutcome.SignatureSuggestion),
        nameof(UpdateDraftOutcome.BodyFormat),
        nameof(UpdateDraftOutcome.BodyPlacement),
        nameof(UpdateDraftOutcome.HtmlAdjustments),
        nameof(UpdateDraftOutcome.Attachments),
        nameof(UpdateDraftOutcome.AttachmentsTotalBytes),
        nameof(UpdateDraftOutcome.AttachmentsAdded),
        nameof(UpdateDraftOutcome.AttachmentsRemoved),
        nameof(UpdateDraftOutcome.AttachmentsNotFound),
        nameof(UpdateDraftOutcome.AttachmentsFailed),
        nameof(UpdateDraftOutcome.AttachmentsKept),
        nameof(UpdateDraftOutcome.InlineImagesDropped),
        nameof(UpdateDraftOutcome.InlineImagesAdvice),
        nameof(UpdateDraftOutcome.ObjectsKept),
        nameof(UpdateDraftOutcome.ObjectsRemoved),
        nameof(UpdateDraftOutcome.ObjectsAdvice),
        nameof(UpdateDraftOutcome.LinkedPicturesAdvice),
    };

    /// <summary>
    /// Gives each property of a draft result its position in that result's order, and leaves every other type as the
    /// default contract has it. System.Text.Json sorts an object's properties by these positions after the modifiers
    /// have run. A field missing from its result's list is written last instead of failing the tool, and T1
    /// <c>DraftOutcomeOrderTests</c> names it.
    /// </summary>
    internal static void Apply(JsonTypeInfo typeInfo)
    {
        string[]? order = typeInfo.Type == typeof(DraftOutcome) ? Draft
            : typeInfo.Type == typeof(UpdateDraftOutcome) ? Update
            : null;
        if (order == null || typeInfo.Kind != JsonTypeInfoKind.Object)
        {
            return;
        }

        foreach (JsonPropertyInfo property in typeInfo.Properties)
        {
            int position = Array.IndexOf(order, (property.AttributeProvider as MemberInfo)?.Name);
            property.Order = position >= 0 ? position : order.Length;
        }
    }
}
