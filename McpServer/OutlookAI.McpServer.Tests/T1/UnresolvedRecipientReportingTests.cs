// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The addresses on a draft that Outlook could not resolve. The draft tools name the first
/// <see cref="MailService.UnresolvedRecipientsCap"/>, and say so when there are more, and how many there are. The user
/// has to be asked about each of these addresses, so a cut list that passes for the whole one leaves some unmentioned,
/// and sending the draft fails on them.
/// <para>
/// First the cut by itself, then that both mappings, of a new draft and of a changed one, carry it into the answer.
/// </para>
/// </summary>
public sealed class UnresolvedRecipientReportingTests
{
    private const string Store = "alice@example.com";

    // ============================================================ the cut

    [Fact]
    public void UnderTheCap_EverythingIsListed_AndNothingClaimsTruncation()
    {
        IReadOnlyList<string>? capped = MailService.CapUnresolvedRecipients(
            Addresses(3), out int total, out bool truncated);

        Assert.Equal(3, capped!.Count);
        Assert.Equal(3, total);
        Assert.False(truncated);
        Assert.Null(MailService.DescribeUnresolvedRecipientCap(total, truncated));
    }

    [Fact]
    public void ExactlyTheCap_IsNotTruncated()
    {
        // 20 of 20 is a complete list.
        IReadOnlyList<string>? capped = MailService.CapUnresolvedRecipients(
            Addresses(MailService.UnresolvedRecipientsCap), out int total, out bool truncated);

        Assert.Equal(MailService.UnresolvedRecipientsCap, capped!.Count);
        Assert.Equal(MailService.UnresolvedRecipientsCap, total);
        Assert.False(truncated);
    }

    [Fact]
    public void OverTheCap_CutsTheListAndReportsTheRealTotal()
    {
        IReadOnlyList<string>? capped = MailService.CapUnresolvedRecipients(
            Addresses(27), out int total, out bool truncated);

        Assert.Equal(MailService.UnresolvedRecipientsCap, capped!.Count);
        Assert.Equal(27, total);
        Assert.True(truncated);

        // In the order they were given: the first ones are named.
        Assert.Equal("bad1@example.com", capped[0]);
        Assert.Equal($"bad{MailService.UnresolvedRecipientsCap}@example.com", capped[^1]);
    }

    [Theory]
    [InlineData(null)]
    [InlineData(0)]
    public void NothingFailedToResolve_IsAnAbsentField_NotAnEmptyArray(int? count)
    {
        IReadOnlyList<string>? source = count == null ? null : Array.Empty<string>();

        Assert.Null(MailService.CapUnresolvedRecipients(source, out int total, out bool truncated));
        Assert.Equal(0, total);
        Assert.False(truncated);
    }

    // ============================================================ the sentence

    [Fact]
    public void TheSentence_NamesTheTotal_TheCap_AndWhatIsNotListed()
    {
        string advice = MailService.DescribeUnresolvedRecipientCap(27, truncated: true)!;

        Assert.Contains("27", advice, StringComparison.Ordinal);
        Assert.Contains(
            MailService.UnresolvedRecipientsCap.ToString(System.Globalization.CultureInfo.InvariantCulture),
            advice,
            StringComparison.Ordinal);

        // How many are not in the list.
        Assert.Contains("the other 7 ", advice, StringComparison.Ordinal);
        Assert.Contains("NOT listed", advice, StringComparison.Ordinal);

        // update_draft replaces the whole list, so a call with a part of it takes the others off the draft.
        Assert.DoesNotContain("update_draft", advice, StringComparison.Ordinal);
    }

    [Fact]
    public void AnUncutList_GetsNoSentence()
    {
        // The list itself says it all.
        Assert.Null(MailService.DescribeUnresolvedRecipientCap(3, truncated: false));
    }

    // ============================================================ in the answer

    [Fact]
    public void ANewDraft_CarriesTheFlagTheTotalAndTheSentence()
    {
        DraftOutcome outcome = MapNewDraft(27);

        Assert.Equal(MailService.UnresolvedRecipientsCap, outcome.UnresolvedRecipients!.Count);
        Assert.True(outcome.UnresolvedRecipientsTruncated);
        Assert.Equal(27, outcome.UnresolvedRecipientsTotal);
        Assert.NotNull(outcome.UnresolvedRecipientsAdvice);
        Assert.Contains("27", outcome.UnresolvedRecipientsAdvice!, StringComparison.Ordinal);
    }

    [Fact]
    public void ANewDraftUnderTheCap_HasNoWordOfACut()
    {
        // An ordinary draft gets no fields and no sentence that say nothing.
        DraftOutcome outcome = MapNewDraft(2);

        Assert.Equal(2, outcome.UnresolvedRecipients!.Count);
        Assert.Null(outcome.UnresolvedRecipientsTruncated);
        Assert.Null(outcome.UnresolvedRecipientsTotal);
        Assert.Null(outcome.UnresolvedRecipientsAdvice);
    }

    [Fact]
    public void ADraftWhereEveryAddressResolved_ReportsNothingAtAll()
    {
        DraftOutcome outcome = MapNewDraft(0);

        Assert.Null(outcome.UnresolvedRecipients);
        Assert.Null(outcome.UnresolvedRecipientsTruncated);
        Assert.Null(outcome.UnresolvedRecipientsTotal);
        Assert.Null(outcome.UnresolvedRecipientsAdvice);
    }

    [Fact]
    public void AnUpdatedDraft_ReportsTheCutTheSameWay()
    {
        // update_draft replaces the whole list of recipients, so it can hand Outlook a long one in one go.
        UpdateDraftOutcome outcome = MapUpdate(27);

        Assert.Equal(MailService.UnresolvedRecipientsCap, outcome.UnresolvedRecipients!.Count);
        Assert.True(outcome.UnresolvedRecipientsTruncated);
        Assert.Equal(27, outcome.UnresolvedRecipientsTotal);
        Assert.Equal(
            MailService.DescribeUnresolvedRecipientCap(27, truncated: true),
            outcome.UnresolvedRecipientsAdvice);
    }

    [Fact]
    public void AnUpdatedDraftUnderTheCap_ReportsNoCut()
    {
        UpdateDraftOutcome outcome = MapUpdate(5);

        Assert.Equal(5, outcome.UnresolvedRecipients!.Count);
        Assert.Null(outcome.UnresolvedRecipientsTruncated);
        Assert.Null(outcome.UnresolvedRecipientsTotal);
        Assert.Null(outcome.UnresolvedRecipientsAdvice);
    }

    // ============================================================ a recipient that Outlook did not give

    [Fact]
    public void ADraftWhoseRecipientsOutlookDidNotAllGive_SaysTheListIsShort()
    {
        // new_draft, the replies and forward_draft share one mapping, and update_draft has its own. A recipient that
        // Outlook did not give is on the draft and not in the list, and nobody can count it.
        DraftOutcome made = MapNewDraft(0, recipientsComplete: false);
        UpdateDraftOutcome updated = MapUpdate(0, recipientsComplete: false);

        Assert.Single(made.Recipients!);
        Assert.True(made.RecipientsTruncated);
        Assert.Null(made.RecipientsTotal);
        Assert.Single(updated.Recipients!);
        Assert.True(updated.RecipientsTruncated);
        Assert.Null(updated.RecipientsTotal);
    }

    [Fact]
    public void ADraftWhoseRecipientsWereAllGiven_CarriesNoSuchSign()
    {
        Assert.Null(MapNewDraft(0).RecipientsTruncated);
        Assert.Null(MapUpdate(0).RecipientsTruncated);
    }

    // =================================================================== fixtures

    private static IReadOnlyList<string> Addresses(int count)
    {
        return Enumerable.Range(1, count).Select(i => $"bad{i}@example.com").ToList();
    }

    private static ComDraftInfo Draft(bool recipientsComplete = true)
    {
        return new ComDraftInfo(
            entryId: "0000DRAFT",
            storeDisplayName: Store,
            storeId: "store-alice",
            parentFolderName: "Drafts",
            parentFolderEntryId: "0000DRAFTS",
            subject: "a draft",
            sendUsingAccountSmtp: Store,
            conversationIndex: null,
            conversationId: null,
            recipients: new[] { new ComRecipientInfo("to", "Bob", "bob@example.com") },
            recipientsComplete: recipientsComplete);
    }

    /// <summary>
    /// Calls <c>MailService.ToDraftOutcome</c> itself. <c>NewDraft</c> would write to the real audit log, and needs a
    /// stand-in for all of composing.
    /// </summary>
    private static DraftOutcome MapNewDraft(int unresolvedCount, bool recipientsComplete = true)
    {
        ComDraftCreateResult created = new ComDraftCreateResult(
            Draft(recipientsComplete),
            accountResolved: true,
            signatureInjected: false,
            movedToDrafts: false,
            initialSaveFolderName: "Drafts",
            displayed: false,
            unresolvedRecipients: Addresses(unresolvedCount));

        using MailService service = new MailService(DirectGateway.WithoutOutlook(), null, null);
        return service.ToDraftOutcome(
            "new",
            created,
            hitId: null,
            sourceEntryId: null,
            ComDraftBody.FromText("body"),
            Array.Empty<string>(),
            Array.Empty<DraftAttachmentFile>());
    }

    private static UpdateDraftOutcome MapUpdate(int unresolvedCount, bool recipientsComplete = true)
    {
        ComDraftUpdateResult updated = new ComDraftUpdateResult(
            Draft(recipientsComplete),
            changedFields: new[] { "to" },
            unresolvedRecipients: Addresses(unresolvedCount),
            attachments: Array.Empty<ComAttachmentInfo>(),
            attachmentsAdded: Array.Empty<string>(),
            attachmentsRemoved: Array.Empty<string>(),
            attachmentsFailed: Array.Empty<string>(),
            bodyReplaced: false,
            bodyPlacedViaWordEditor: false,
            displayed: false,
            signatureOverrideName: null,
            signatureOverrideApplied: false,
            signatureOverrideError: null,
            conversationTopicPreserved: null);

        using MailService service = new MailService(DirectGateway.WithoutOutlook(), null, null);
        return service.ToUpdateOutcome(
            updated,
            hitId: null,
            body: null,
            Array.Empty<string>(),
            Array.Empty<DraftAttachmentFile>(),
            Array.Empty<string>(),
            resumed: false);
    }
}
