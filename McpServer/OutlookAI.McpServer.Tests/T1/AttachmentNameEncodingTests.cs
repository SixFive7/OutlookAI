// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Mapi;
using OutlookAI.McpServer.Tests.T2;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The unit halves of the attachment-name proof (the Q99 follow-up, carried over;
/// <c>T2/LiveAttachmentNameEncodingTests</c>, <c>Docs/live-tier-on-the-vm.md</c> section 8 item 29): the URL
/// parser never decodes an attachment's file name, which the index writes as it is (measured, D113), and the
/// live helper that makes the named attachments refuses every request it must not run. Synthetic URLs only.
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
        // Measured on guest one (2026-10-03): '%' in an attachment's file name stays '%' in the URL, unlike a
        // folder's or a store's name, whose '%' is '%25'. A decode would turn "%2A look-alike" into "* look-alike".
        // The folder segments of the same URL ARE decoded: only the /at= file name is left alone.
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
        // A name another program wrote, which Windows itself would not take. Everything after the attachment's own
        // code is its name, so a '/' in it starts no new part, and the folders and the mail stay what they are.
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
        string tagged = LiveOutlookTestMailer.TaggedSubject("q99marker0000001", "attachment names");
        const string Marker = "q99marker0000001";
        NamedAttachment file = new NamedAttachment(@"C:\probe\OutlookAI 50% off.txt");
        NamedAttachment shown = new NamedAttachment(@"C:\probe\att3.txt", "OutlookAI a/b why?.txt");
        NamedAttachment embedded = new NamedAttachment(null, EmbeddedEntryId: "00000000AB");

        Assert.Null(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { file, shown }, null));
        Assert.Null(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { file, embedded }, Marker));

        // The subject must carry the tag, so the tagged sweep removes the draft.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft("attachment names", new[] { file }, Marker));

        // Something to attach, and each attachment one thing: a file or an item, a display name only on a file.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, Array.Empty<NamedAttachment>(), Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { new NamedAttachment(null) }, Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(
            tagged, new[] { new NamedAttachment(@"C:\probe\x.txt", EmbeddedEntryId: "00000000AB") }, Marker));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(
            tagged, new[] { new NamedAttachment(null, "shown.txt", "00000000AB") }, Marker));

        // Embedding needs this run's marker, strong enough for the S3 match that proves the item is this run's.
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { embedded }, null));
        Assert.NotNull(LiveOutlookTestMailer.RefuseNamedAttachmentDraft(tagged, new[] { embedded }, "short"));
    }
}
