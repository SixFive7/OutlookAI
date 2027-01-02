// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The file name of an attachment in the address the index gives it: the parser takes it as it is and never decodes it. And
/// the helper of the live test about these names (<c>T2/LiveAttachmentNameEncodingTests</c>) refuses what it must not run.
/// </summary>
public sealed class AttachmentNameEncodingTests
{
    private const string StorePrefix = "mapi16://{S-1-5-21-1111111111-2222222222-3333333333-1001}/tier@vm.invalid($1234abcd)";

    [Theory]
    [InlineData("OutlookAI 50% off.txt")]
    [InlineData("OutlookAI %2A look-alike.txt")]
    [InlineData("OutlookAI %25 already.txt")]
    public void AnAttachmentsFileName_IsTakenAsTheIndexWritesIt_NeverDecoded(string fileName)
    {
        // Windows writes the '%' of an attachment's file name as '%', and that of a folder's or a mailbox's name as '%25'.
        // Decoding the file name would turn "%2A look-alike" into "* look-alike"; the folders of the same address are
        // decoded.
        string url = StorePrefix + "/0/Projects/50%25 off/" + EntryIdCodecTests.SyntheticEncodedTail()
            + "/at=" + EntryIdCodec.EncodeBytes(new byte[] { 0x05, 0x14, 0x21, 0x00 }) + ":" + fileName;

        Assert.True(MapiItemUrl.TryParse(url, out MapiItemUrl? parsed));
        Assert.True(parsed!.IsAttachment);
        Assert.Equal(fileName, parsed.AttachmentFileName);
        Assert.Equal(new[] { "Projects", "50% off" }, parsed.FolderSegments);
    }

    [Theory]
    [InlineData("offer 1/2.pdf")]
    [InlineData("/starts and ends/")]
    [InlineData(@"C:\fake\path.txt")]
    [InlineData("why*?.txt")]
    [InlineData("a/at=b/c.txt")]
    public void AnAttachmentsFileName_MayHoldASlash_AndTheMailItIsOnIsStillFound(string fileName)
    {
        // Another program can give a name that Windows would not take. Everything after the attachment's own code is its
        // name, so a '/' in it starts no new part, and the folders and the mail stay what they are.
        string mail = StorePrefix + "/0/Projects/50%25 off/" + EntryIdCodecTests.SyntheticEncodedTail();
        string url = mail + "/at=" + EntryIdCodec.EncodeBytes(new byte[] { 0x05, 0x14, 0x21, 0x00 }) + ":" + fileName;

        Assert.True(MapiItemUrl.TryParse(url, out MapiItemUrl? parsed));
        Assert.True(parsed!.IsAttachment);
        Assert.Equal(fileName, parsed.AttachmentFileName);
        Assert.Equal(new[] { "Projects", "50% off" }, parsed.FolderSegments);
        Assert.Equal(mail, parsed.ParentItemUrl);
        Assert.True(MapiItemUrl.TryParse(mail, out MapiItemUrl? itself));
        Assert.Equal(itself!.EncodedItemSegment, parsed.EncodedItemSegment);
    }

    [Fact]
    public void AFolderWhoseNameLooksLikeAnAttachmentsPart_StaysAFolder()
    {
        string url = StorePrefix + "/0/at=home/Projects/" + EntryIdCodecTests.SyntheticEncodedTail();

        Assert.True(MapiItemUrl.TryParse(url, out MapiItemUrl? parsed));
        Assert.False(parsed!.IsAttachment);
        Assert.Equal(new[] { "at=home", "Projects" }, parsed.FolderSegments);
    }

    [Fact]
    public void TheNamedAttachmentHelper_RefusesWhatItMustNotRun()
    {
        string tagged = LiveOutlookTestMailer.TaggedSubject("testmarker000001", "attachment names");
        const string Marker = "testmarker000001";
        NamedAttachment file = new NamedAttachment(@"C:\probe\OutlookAI 50% off.txt");
        NamedAttachment shown = new NamedAttachment(@"C:\probe\att3.txt", "OutlookAI a/b why?.txt");
        NamedAttachment embedded = new NamedAttachment(null, EmbeddedEntryId: "00000000AB");

        Assert.Null(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { file, shown }, null));
        Assert.Null(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { file, embedded }, Marker));

        // Without the tag in its subject, the sweep after the run would not remove the draft.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft("attachment names", new[] { file }, Marker));

        // Something to attach, and each attachment one thing: a file or an item, a display name only on a file.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, Array.Empty<NamedAttachment>(), Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { new NamedAttachment(null) }, Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(
            tagged, new[] { new NamedAttachment(@"C:\probe\x.txt", EmbeddedEntryId: "00000000AB") }, Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(
            tagged, new[] { new NamedAttachment(null, "shown.txt", "00000000AB") }, Marker));

        // Embedding an item needs this run's marker, long enough to prove that the item is this run's own.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { embedded }, null));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { embedded }, "short"));
    }
}
