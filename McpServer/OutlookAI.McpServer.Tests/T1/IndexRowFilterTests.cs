// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.IndexSearch;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Which rows of the index are hits. An attachment has the kind of its file and a meeting request is <c>calendar</c>, so the
/// kind does not decide: an item and an attachment are kept whatever theirs, and nothing outside Outlook is.
/// </summary>
public sealed class IndexRowFilterTests
{
    private static readonly string MessageUrl = "mapi16://{SID}/alice@example.com($ab12)/0/Inbox/" + EntryIdCodecTests.SyntheticEncodedTail();

    private static readonly string AttachmentUrl = MessageUrl + "/at=1:photo.jpg";

    private static IndexHit Hit(string url, params string[] kinds)
    {
        // Only the mapper can set these fields, so it makes the hit.
        return IndexRowMapper.Map(new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["System.ItemUrl"] = url,
            ["System.Kind"] = kinds,
        });
    }

    [Theory]
    [InlineData("picture")]
    [InlineData("communication")]
    [InlineData("calendar")]
    [InlineData("music")]
    [InlineData("video")]
    [InlineData("document")]
    public void AttachmentRows_AreKeptWhateverTheirKind(string kind)
    {
        // Asking for the kind "document" would miss 22.6% of the attachments (some 710 of 3,100 in five mailboxes), and their mail
        // with them.
        Assert.True(IndexRowFilter.Keep(Hit(AttachmentUrl, kind), KindFilter.MessagesAndAttachments));
    }

    /// <summary>
    /// Were the kind to decide, every meeting request and response would be missing from a search, while the check of recent mail
    /// still gives them.
    /// </summary>
    [Fact]
    public void MessageRows_AreKeptWhateverTheirKind()
    {
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "email"), KindFilter.MessagesAndAttachments));

        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "calendar"), KindFilter.MessagesAndAttachments));
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "document"), KindFilter.MessagesAndAttachments));
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl), KindFilter.MessagesAndAttachments));
    }

    [Fact]
    public void KindComparisonIsCaseInsensitive_TheProviderReturnsMixedCase()
    {
        // Only this filter asks for a kind.
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "Email"), KindFilter.MailKindOnly));
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "EMAIL"), KindFilter.MailKindOnly));
        Assert.True(IndexRowFilter.HasEmailKind(new[] { "Document", "Email" }));
        Assert.False(IndexRowFilter.HasEmailKind(new[] { "Document" }));
        Assert.False(IndexRowFilter.HasEmailKind(null));
    }

    [Fact]
    public void NonMapiRows_AreNeverKept_EvenWhenTheirKindIsEmail()
    {
        // An .eml or .msg file on the disk has the kind 'email', and a statement without a SCOPE finds it. This check is the only
        // thing that keeps the disk out of an answer.
        Assert.False(IndexRowFilter.Keep(Hit("file:C:/mail/archive.eml", "email"), KindFilter.MessagesAndAttachments));
        Assert.False(IndexRowFilter.Keep(Hit("file:C:/pictures/holiday.jpg", "picture"), KindFilter.MessagesAndAttachments));
        Assert.False(IndexRowFilter.IsMapiRow(null));
        Assert.True(IndexRowFilter.IsMapiRow("MAPI16://x"));
    }

    [Fact]
    public void MailKindOnly_KeepsMailMessagesAndRejectsAttachmentRows()
    {
        // For finding the stores a row has to be certainly a mail, so only here the kind decides.
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, "email"), KindFilter.MailKindOnly));
        Assert.False(IndexRowFilter.Keep(Hit(AttachmentUrl, "email"), KindFilter.MailKindOnly));
        Assert.False(IndexRowFilter.Keep(Hit(MessageUrl, "calendar"), KindFilter.MailKindOnly));
    }

    /// <summary>
    /// A conversation is given whole, with its meeting requests, which the index files as <c>calendar</c>. Rows of attachments
    /// stay out, or a mail with an attachment would be there twice.
    /// </summary>
    [Theory]
    [InlineData("calendar")]
    [InlineData("email")]
    [InlineData("document")]
    [InlineData("communication")]
    public void EverySearch_KeepsEveryMessageRow_WhateverItsKind(string kind)
    {
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, kind), KindFilter.MessagesOnly));
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl, kind), KindFilter.MessagesAndAttachments));
    }

    [Fact]
    public void MessagesOnly_KeepsAMessageRowWithNoKindAtAll()
    {
        // A row whose System.Kind did not come back is still a message.
        Assert.True(IndexRowFilter.Keep(Hit(MessageUrl), KindFilter.MessagesOnly));
        Assert.False(IndexRowFilter.Keep(Hit(MessageUrl), KindFilter.MailKindOnly));
    }

    [Fact]
    public void MessagesOnly_StillRejectsAttachmentRowsAndTheFileSystem()
    {
        Assert.False(IndexRowFilter.Keep(Hit(AttachmentUrl, "picture"), KindFilter.MessagesOnly));

        // Without a test of the kind this is the only thing that keeps files on the disk out.
        Assert.False(IndexRowFilter.Keep(Hit("file:C:/mail/archive.eml", "email"), KindFilter.MessagesOnly));
        Assert.False(IndexRowFilter.Keep(Hit("file:C:/notes/agenda.ics", "calendar"), KindFilter.MessagesOnly));
    }

    private const string HubRoot = "mapi16://{S-1-5-21-1-2-3-1000}/tier@vm.invalid($93f42b43)";

    /// <summary>
    /// The index keeps a row for every folder of a store, of the kind <c>folder</c>, without a date and without an item in its
    /// address. As hits they would fill an answer with things nobody can open.
    /// </summary>
    [Theory]
    [InlineData("/0")]
    [InlineData("/0/Calendar")]
    [InlineData("/0/Quick Step Settings")]
    [InlineData("/0/Deleted Items/OutlookAI-Corpus-Folder-Projects (2)")]
    public void AFoldersOwnRow_IsNeverAHit(string path)
    {
        IndexHit folder = Hit(HubRoot + path, "folder");

        Assert.True(IndexRowFilter.IsFolderRow(folder));
        Assert.False(IndexRowFilter.Keep(folder, KindFilter.MessagesOnly));
        Assert.False(IndexRowFilter.Keep(folder, KindFilter.MessagesAndAttachments));
        Assert.False(IndexRowFilter.Keep(folder, KindFilter.MailKindOnly));
    }

    [Fact]
    public void AnItem_IsNeverTakenForAFolder_OnItsKindAlone()
    {
        // An item's URL ends in its encoded EntryID: whatever kind the row carries, it is an item.
        string itemUrl = HubRoot + "/0/Inbox/" + EntryIdCodecTests.SyntheticEncodedTail();
        IndexHit item = Hit(itemUrl, "folder");
        Assert.NotNull(item.EntryIdHex);
        Assert.False(IndexRowFilter.IsFolderRow(item));
        Assert.True(IndexRowFilter.Keep(item, KindFilter.MessagesOnly));

        // An attachment of the kind folder, such as a zip file, is an attachment.
        IndexHit zipped = Hit(itemUrl + "/at=1:archive.zip", "folder");
        Assert.False(IndexRowFilter.IsFolderRow(zipped));
        Assert.True(IndexRowFilter.Keep(zipped, KindFilter.MessagesAndAttachments));

        // A row without a kind is not taken for a folder.
        Assert.False(IndexRowFilter.IsFolderRow(Hit(HubRoot + "/0/Inbox")));
        Assert.Throws<ArgumentNullException>(() => IndexRowFilter.IsFolderRow(null!));
    }

    [Fact]
    public void AContactCard_IsStillAnItem()
    {
        // A contact is an item, which a folder's row is not, and it stays a hit without a date.
        IndexHit contact = Hit(HubRoot + "/0/Contacts/" + EntryIdCodecTests.SyntheticEncodedTail(), "contact", "communication");
        Assert.False(IndexRowFilter.IsFolderRow(contact));
        Assert.True(IndexRowFilter.Keep(contact, KindFilter.MessagesOnly));
    }

    /// <summary>An attachment stands behind its mail. A folder's name can begin the same way, and then mail stands behind it.</summary>
    [Fact]
    public void AFolderWhoseNameBeginsAsAnAttachmentDoes_HoldsMail()
    {
        string folder = HubRoot + "/0/at=home";
        string mail = folder + "/" + EntryIdCodecTests.SyntheticEncodedTail();
        foreach (KindFilter asked in new[] { KindFilter.MessagesOnly, KindFilter.MessagesAndAttachments, KindFilter.MailKindOnly })
        {
            Assert.True(IndexRowFilter.Keep(Hit(mail, "email"), asked));
            Assert.False(IndexRowFilter.Keep(Hit(folder, "folder"), asked));
        }

        Assert.False(IndexRowFilter.Keep(Hit(mail + "/at=1:photo.jpg", "picture"), KindFilter.MessagesOnly));
        Assert.True(IndexRowFilter.Keep(Hit(mail + "/at=1:photo.jpg", "picture"), KindFilter.MessagesAndAttachments));
    }

    [Fact]
    public void Keep_RejectsAnUnknownKindFilter()
    {
        Assert.Throws<ArgumentException>(() => IndexRowFilter.Keep(Hit(MessageUrl, "email"), (KindFilter)99));
        Assert.Throws<ArgumentNullException>(() => IndexRowFilter.Keep(null!, KindFilter.MessagesAndAttachments));
    }

    [Fact]
    public void ComputeSqlTop_OverFetchesEnoughToSurviveFiltering()
    {
        // With a scope a little more is asked for than is wanted, and without one more still, because files on the disk come along.
        Assert.Equal(62, IndexRowFilter.ComputeSqlTop(26, scoped: true, maxTop: 5000));
        Assert.Equal(124, IndexRowFilter.ComputeSqlTop(26, scoped: false, maxTop: 5000));
        Assert.Equal(12, IndexRowFilter.ComputeSqlTop(1, scoped: true, maxTop: 5000));

        // Never above the provider's limit, and never below what was asked for.
        Assert.Equal(5000, IndexRowFilter.ComputeSqlTop(5000, scoped: true, maxTop: 5000));
        Assert.Equal(5000, IndexRowFilter.ComputeSqlTop(3000, scoped: true, maxTop: 5000));
        Assert.Throws<ArgumentException>(() => IndexRowFilter.ComputeSqlTop(0, true, 5000));
        Assert.Throws<ArgumentException>(() => IndexRowFilter.ComputeSqlTop(10, true, 0));
    }

    [Fact]
    public void UnscopedKindList_CoversEveryMeasuredAttachmentKind()
    {
        foreach (string kind in new[] { "email", "document", "picture", "communication", "calendar", "music", "video" })
        {
            Assert.Contains(kind, IndexRowFilter.UnscopedKinds);
        }
    }
}
