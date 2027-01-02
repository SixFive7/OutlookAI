// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;

using Xunit;
using Xunit.Abstractions;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Counts the mails with a sender or a recipient of whom Outlook gives the name and not the address. Such a mail is neither found
/// nor ruled out by an address or by words, so until the index has read it, it can hold up every search that does not find it.
/// Exchange is where that happens, and only the mail of a real mailbox shows how often.
/// <para>
/// It writes nothing in a mailbox. It reads the folders a check of new mail reads, as that check reads them, and its output has
/// counts alone: no subject, no address and no name, not of a mailbox either.
/// </para>
/// </summary>
[Collection(LiveCollections.ShowInOutlook)]
[Trait("Category", "Live")]
public sealed class LiveUnknownAddressesTests
{
    /// <summary>The newest of each folder: no date bounds them, so that a quiet mailbox has some too.</summary>
    private const int MostMailsPerFolder = 50;

    private const int LongestMs = 120_000;

    private readonly LiveShowInOutlookFixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveUnknownAddressesTests(LiveShowInOutlookFixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    [Fact]
    [Trait("Requires", "OutlookInstance")]
    [Trait("Writes", "Nothing")]
    public void TheMailsWithAnAddressOutlookDoesNotGive_AreCounted()
    {
        ComSweepResult sweep = _fixture.VerifySession.SweepFoldersNewerThan(
            new DateTime(2000, 1, 1, 0, 0, 0, DateTimeKind.Utc), MostMailsPerFolder, includeBodies: true, onlyStore: null, timeBudgetMs: LongestMs);

        // Of the Outbox and Drafts a check reads names alone and opens the mails it needs the addresses of.
        List<ComMailBrief> read = sweep.Items.Where(mail => mail.SearchFields != null && !OutlookComSession.IsReadWhole(mail.FolderKind)).ToList();
        int mailbox = 0;
        foreach (IGrouping<string?, ComMailBrief> mails in read.GroupBy(mail => mail.StoreId))
        {
            int senders = mails.Count(mail => !mail.SearchFields!.SenderAddressesKnown);
            int recipients = mails.Count(mail => !mail.SearchFields!.RecipientAddressesKnown);
            _output.WriteLine($"mailbox {++mailbox}: {mails.Count()} mail(s), {senders} with a sender and {recipients} with a recipient whose address is not known");
        }

        int unknown = read.Count(mail => !(mail.SearchFields!.SenderAddressesKnown && mail.SearchFields.RecipientAddressesKnown));
        _output.WriteLine($"in all: {read.Count} mail(s), {unknown} with an address that is not known");
        Assert.True(
            read.Any(mail => mail.SearchFields!.SenderAddresses.Count + mail.SearchFields.RecipientAddresses.Count > 0),
            $"Outlook gave not one address over {read.Count} mail(s)");
    }
}
