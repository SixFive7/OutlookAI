// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;

using Xunit;

using static OutlookAI.McpServer.Tests.SearchWorld;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The index files a mail in <c>Archive/Orders</c> of a shared mailbox under <c>Orders</c>, so to find it Outlook lists all folders
/// of that mailbox, which asks its server about each one. One list serves every hit.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class KeptFolderPathsTests
{
    [Fact]
    public void TheFoldersOfASharedMailbox_AreListedOnceForAllItsHits_AndAnewForAMailInNoneOfThem()
    {
        SearchWorld world = new();
        Mailbox alice = world.Account("alice@example.com", "AA10", "1a2b");
        alice.Holding(world, "Inbox", 3);
        Mailbox sales = world.Shared("Sales", "AA20", alice);
        Folder orders = sales.Holding(world, "Archive/Orders", 0);
        Dictionary<string, Mail> mails = Enumerable.Range(1, 5).ToDictionary(i => "invoice " + i, i => world.PutIndexed(orders, "invoice " + i, Noon.AddDays(-i)));
        world.ReadAs = (mail, _) => new ComItemDetail(
            entryId: mail.EntryId, storeDisplayName: "Sales", folderPath: null, itemClass: 43, subject: mail.Subject, senderName: null,
            senderAddress: null, receivedTime: null, sentTime: null, recipients: Array.Empty<ComRecipientInfo>(), body: "text", bodyTotalChars: 4,
            bodyOrigin: "text", attachments: Array.Empty<ComAttachmentInfo>(), sizeBytes: null, isRead: true, conversationId: null,
            internetMessageId: null, headers: null);
        using MailService service = world.Service();
        Dictionary<string, string> ids = service.Search(Request(sales.Id)).Hits.ToDictionary(h => h.Subject!, h => h.Id);
        int before = world.Times("list folders");

        int ListedFor(string subject)
        {
            int listed = world.Times("list folders");
            ReadOutcome read = service.Read(ids[subject]);
            Assert.Equal((mails[subject].EntryId, "delegateLeafName"), (read.EntryId, read.LocatedVia));
            return world.Times("list folders") - listed;
        }

        Assert.Equal(1, ListedFor("invoice 1"));
        Assert.Equal(0, ListedFor("invoice 2"));
        Assert.Equal(0, ListedFor("invoice 3"));
        Assert.Equal(1, world.Times("list folders") - before);

        // A mail that went into a folder made since, and the next Outlook.
        Folder newer = sales.Holding(world, "This year/Orders", 0);
        orders.InOutlook.Remove(mails["invoice 4"]);
        newer.InOutlook.Add(mails["invoice 4"]);
        Assert.Equal(1, ListedFor("invoice 4"));
        world.Gateway!.SayOutlookIsGone();
        Assert.Equal(1, ListedFor("invoice 5"));
    }
}
