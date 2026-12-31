// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// D39 pure-logic coverage: move_mail/archive_mail arg validation (pre-COM), the
/// same-store-guard and target-guard error texts, the EntryID-change advice pin, the
/// store-relative path derivation, and designated-Archive-folder resolution parsing
/// against synthetic property values (the live carriers are documented in
/// <see cref="ArchiveFolderResolution"/>).
/// </summary>
public sealed class MoveArchiveValidationTests
{
    // ------------------------------------------------------------ ids validation (pre-COM)

    [Fact]
    public void MoveIdsCap_IsPinnedAtFifty()
    {
        Assert.Equal(50, MailService.MoveIdsCap);
    }

    [Fact]
    public void ValidateMoveIds_NullOrEmpty_Throws()
    {
        Assert.Throws<ArgumentException>(() => MailService.ValidateMoveIds(null));
        Assert.Throws<ArgumentException>(() => MailService.ValidateMoveIds(Array.Empty<string>()));
    }

    [Fact]
    public void ValidateMoveIds_OverCap_Throws_AndCapExactlyPasses()
    {
        string[] tooMany = Enumerable.Range(0, MailService.MoveIdsCap + 1).Select(i => "h" + i).ToArray();
        ArgumentException ex = Assert.Throws<ArgumentException>(() => MailService.ValidateMoveIds(tooMany));
        Assert.Contains("50", ex.Message, StringComparison.Ordinal);

        string[] exactlyCap = Enumerable.Range(0, MailService.MoveIdsCap).Select(i => "h" + i).ToArray();
        Assert.Equal(MailService.MoveIdsCap, MailService.ValidateMoveIds(exactlyCap).Count);
    }

    [Fact]
    public void ValidateMoveIds_BlankEntry_Throws()
    {
        Assert.Throws<ArgumentException>(() => MailService.ValidateMoveIds(new[] { "h1", "  " }));
    }

    [Fact]
    public void ValidateMoveIds_DuplicateIds_Throw_CaseInsensitively()
    {
        ArgumentException ex = Assert.Throws<ArgumentException>(
            () => MailService.ValidateMoveIds(new[] { "ABCDEF", "abcdef" }));
        Assert.Contains("Duplicate", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void ValidateMoveIds_TrimsAndPreservesOrder()
    {
        IReadOnlyList<string> cleaned = MailService.ValidateMoveIds(new[] { " h2 ", "h1" });
        Assert.Equal(new[] { "h2", "h1" }, cleaned);
    }

    // ------------------------------------------------------------ error text mapping

    [Fact]
    public void DescribeMoveFailure_CrossStore_NamesTheItemStore_AndV1Restriction()
    {
        string text = MailService.DescribeMoveFailure("CrossStoreTarget:Some Store", "Target");
        Assert.Contains("Some Store", text, StringComparison.Ordinal);
        Assert.Contains("'Target'", text, StringComparison.Ordinal);
        Assert.Contains("only within its own store", text, StringComparison.Ordinal);
        Assert.Contains("find_folder", text, StringComparison.Ordinal);
    }

    [Fact]
    public void DescribeMoveFailure_TargetNotFound_PointsAtACurrentFolderId()
    {
        // move_mail no longer creates folders (Q134 (i)), so a missing target points at find_folder.
        string text = MailService.DescribeMoveFailure("TargetFolderNotFound", "A/B");
        Assert.Contains("A/B", text, StringComparison.Ordinal);
        Assert.Contains("find_folder", text, StringComparison.Ordinal);
        Assert.DoesNotContain("create_folder=true", text, StringComparison.Ordinal);
    }

    [Fact]
    public void DescribeMoveFailure_TheTopOfAStore_IsRefusedAsNoFolderMailLivesIn()
    {
        string text = MailService.DescribeMoveFailure("TargetIsStoreRoot", "Top");
        Assert.Contains("top of the store", text, StringComparison.Ordinal);
        Assert.Contains("create_folder", text, StringComparison.Ordinal);
        Assert.Equal(MutationOutcome.Unchanged, MailService.MoveFailureOutcome("TargetIsStoreRoot"));
    }

    [Fact]
    public void DescribeMoveFailure_DeletedItemsTarget_IsRefusedAsDeletionSemantics()
    {
        string text = MailService.DescribeMoveFailure("TargetIsDeletedItems", "Deleted Items");
        Assert.Contains("cannot delete mail", text, StringComparison.Ordinal);
        Assert.Contains("Ask the user to delete it in Outlook", text, StringComparison.Ordinal);
    }

    [Theory]
    [InlineData("ItemNotFound", "Re-run search")]
    [InlineData("NotAMailItem", "mail items")]
    [InlineData("TargetIsOutbox", "Outbox")]
    [InlineData("TargetNotAMailFolder", "not a mail folder")]
    [InlineData("AlreadyInTargetFolder", "already in the target folder")]
    [InlineData(null, "unknown")]
    public void DescribeMoveFailure_KnownReasons_MapToActionableText(string? reason, string expectedFragment)
    {
        string text = MailService.DescribeMoveFailure(reason, "T");
        Assert.Contains(expectedFragment, text, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void DescribeArchiveResolutionFailure_NoDesignatedFolder_SaysNothingWasCreated()
    {
        string text = MailService.DescribeArchiveResolutionFailure("Store X", "NoDesignatedArchiveFolder");
        Assert.Contains("Store X", text, StringComparison.Ordinal);
        Assert.Contains("Nothing was created", text, StringComparison.Ordinal);
        Assert.Contains("Archive button", text, StringComparison.Ordinal);
    }

    [Fact]
    public void DescribeArchiveResolutionFailure_VerificationFailure_RefusesWithReason()
    {
        string text = MailService.DescribeArchiveResolutionFailure("S", "ArchiveFolderVerificationFailed:coreDefault");
        Assert.Contains("ArchiveFolderVerificationFailed:coreDefault", text, StringComparison.Ordinal);
        Assert.Contains("did not pass the check", text, StringComparison.Ordinal);
        Assert.Contains("nothing was moved", text, StringComparison.Ordinal);
    }

    [Fact]
    public void MoveEntryIdAdvice_CarriesUndoAndStalenessGuidance()
    {
        Assert.Contains("newEntryId", MailService.MoveEntryIdAdvice, StringComparison.Ordinal);
        Assert.Contains("fromFolder", MailService.MoveEntryIdAdvice, StringComparison.Ordinal);
        Assert.Contains("not the old one", MailService.MoveEntryIdAdvice, StringComparison.Ordinal);
        Assert.Contains("move_mail", MailService.MoveEntryIdAdvice, StringComparison.Ordinal);
    }

    // ------------------------------------------------------------ store-relative paths

    [Theory]
    [InlineData("\\\\My Store\\Inbox", "My Store", "Inbox")]
    [InlineData("\\\\My Store\\A\\B", "My Store", "A/B")]
    [InlineData("\\\\my store\\A", "My Store", "A")] // store-name case-insensitive
    [InlineData("\\\\My Store", "My Store", "")] // the root itself
    [InlineData("\\\\Other Store\\Inbox", "My Store", "Inbox")] // unknown prefix: first segment dropped
    [InlineData(null, "My Store", "")]
    [InlineData("", "My Store", "")]
    public void ToStoreRelativeFolderPath_DerivesListFoldersConvention(string? folderPath, string store, string expected)
    {
        Assert.Equal(expected, OutlookComSession.ToStoreRelativeFolderPath(folderPath, store));
    }

    [Theory]
    [InlineData("\\\\My Store\\Parent\\a%2Fb", "Parent/a/b")]
    [InlineData("\\\\My Store\\50%25 off", "50% off")]
    [InlineData("\\\\My Store\\back%5Cslash", "back\\slash")]
    [InlineData("\\\\My Store\\%252A not a star", "%2A not a star")]
    [InlineData("\\\\My Store\\a%2F%2Fb\\trail%2F", "a//b/trail/")]
    [InlineData("\\\\My Store\\star*\\why?\\100%25*? mix", "star*/why?/100%*? mix")]
    [InlineData("\\\\My Store\\lone %\\%2", "lone %/%2")]
    public void ToStoreRelativeFolderPath_GivesEachNameBackAsOutlookHoldsIt(string folderPath, string expected)
    {
        // Outlook's FolderPath escapes %, \ and / inside a name (measured, runbook section 8 item 28: '50% off'
        // -> '50%25 off', 'back\slash' -> 'back%5Cslash', 'a/b' -> 'a%2Fb', '%2A not a star' -> '%252A not a
        // star', 'star*' and 'why?' unchanged). Undone exactly, a move into a folder create_folder named 'a/b'
        // reads the path list_folders and find_folder show - names joined by '/'.
        Assert.Equal(expected, OutlookComSession.ToStoreRelativeFolderPath(folderPath, "My Store"));
    }

    [Fact]
    public void ToStoreRelativeFolderPath_StoreNamePrefixCollision_FallsBackToSegmentDrop()
    {
        // "Ann" must not eat the front of "Ann van Example" - the store name has to be
        // the WHOLE first segment.
        Assert.Equal("Inbox", OutlookComSession.ToStoreRelativeFolderPath("\\\\Ann van Example\\Inbox", "Ann"));
    }

    // ------------------------------------------------------------ archive resolution parsing

    [Fact]
    public void ArchiveResolution_Constants_ArePinned()
    {
        // 39 = the undocumented-but-live-proven OlDefaultFolders archive value; the
        // fallback carrier is PR_IPM_ARCHIVE_ENTRYID on the store object.
        Assert.Equal(39, ArchiveFolderResolution.OlFolderArchive);
        Assert.EndsWith("0x35FF0102", ArchiveFolderResolution.ArchiveEntryIdPropertySchema, StringComparison.Ordinal);
    }

    [Fact]
    public void TryReadEntryIdHex_Binary_BecomesUppercaseHex()
    {
        Assert.Equal("01ABCDEF", ArchiveFolderResolution.TryReadEntryIdHex(new byte[] { 0x01, 0xAB, 0xCD, 0xEF }));
    }

    [Fact]
    public void TryReadEntryIdHex_TooShortBinary_IsRejected()
    {
        // Live-probed: slot lists end with a 4-byte non-EntryID trailer; anything under
        // 4 bytes is filler, never an id.
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(new byte[] { 0x00, 0x01, 0x02 }));
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(Array.Empty<byte>()));
    }

    [Fact]
    public void TryReadEntryIdHex_MultiValueBinary_TakesFirstUsableEntry()
    {
        object multiValue = new object[]
        {
            new byte[] { 0x01 }, // filler, skipped
            new byte[] { 0xAA, 0xBB, 0xCC, 0xDD },
        };
        Assert.Equal("AABBCCDD", ArchiveFolderResolution.TryReadEntryIdHex(multiValue));
    }

    [Theory]
    [InlineData("abcd1234", "ABCD1234")] // hex string passthrough, normalized
    [InlineData("  ABCD1234  ", "ABCD1234")]
    public void TryReadEntryIdHex_HexStrings_AreAcceptedNormalized(string value, string expected)
    {
        Assert.Equal(expected, ArchiveFolderResolution.TryReadEntryIdHex(value));
    }

    [Theory]
    [InlineData("not-hex-at-all")]
    [InlineData("ABC")] // odd length
    [InlineData("AB12")] // too short (< 8 chars)
    public void TryReadEntryIdHex_JunkStrings_AreRejected(string value)
    {
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(value));
    }

    [Fact]
    public void TryReadEntryIdHex_NullAndForeignTypes_AreRejected()
    {
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(null));
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(42));
        Assert.Null(ArchiveFolderResolution.TryReadEntryIdHex(new object[] { 42, "x" }));
    }
}
