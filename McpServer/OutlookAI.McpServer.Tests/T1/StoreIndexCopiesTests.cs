// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;
using System.Text;
using System.Text.Json;

using OutlookAI.Core.IndexSearch;
using OutlookAI.Core.Mapi;
using OutlookAI.Core.Services;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Pins what the store map makes of an index store that carries the name of a profile store tied to another one of the
/// name - the stale copy Windows Search keeps of an Outlook data file that was rebuilt (measured by stream A on the
/// Exchange guest, 2026-11-17: the old copy of the mailbox as a second root of the same name and folder paths beside
/// the live one), or another profile's store of the same name. No mailbox is tied to it, so no search reads it, and the
/// answer names it. Every name, address and hash here is synthetic.
/// </summary>
public sealed class StoreIndexCopiesTests
{
    private const string Root = "mapi16://{S-1-5-21-1-2-3-1000}/";
    private const string Signature = "0A0B0C0D";

    private static byte[] Pst(string path)
    {
        byte[] header = Convert.FromHexString(
            "0000000038A1BB1005E5101AA1BB08002B2A56C200006D737073742E646C6C00000000004E495441F9BFB80100AA0037D96E0000" + "0000");
        return header.Concat(Encoding.Unicode.GetBytes(path + "\0")).ToArray();
    }

    private static StoreIndexIdentity PstStore(string displayName, string path, string ownName)
        => new(displayName, 3, StoreHash.Candidates(Convert.ToHexString(Pst(path)), false, false, null, null, null),
            filePath: path, ownName: ownName);

    /// <summary>A cached Exchange mailbox whose mapping signature is <see cref="Signature"/>.</summary>
    private static StoreIndexIdentity Mailbox(string displayName = "alice@example.invalid", string signature = Signature)
        => new(displayName, 0, StoreHash.Candidates("00112233", true, false, signature, null, null), filePath: @"C:\Users\a\alice.ost");

    private static StoreScopeInfo IndexRoot(string name, uint hash)
        => StoreScopeInfo.FromStorePrefix(Root + name + "($" + hash.ToString("x", CultureInfo.InvariantCulture) + ")")!;

    private static readonly StoreScopeInfo LiveCopy = IndexRoot("alice@example.invalid", StoreHash.Compute(Convert.FromHexString(Signature)));
    private static readonly StoreScopeInfo OldCopy = IndexRoot("alice@example.invalid", 0x9B7B502);

    [Fact]
    public void TheRebuiltOstsOldCopy_IsLeftOut_WhenTheLiveOneIsTiedByTheStoresHash()
    {
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { Mailbox() }, new[] { OldCopy, LiveCopy });

        Assert.Same(LiveCopy, map.Stores[0].Root);
        StoreIndexCopies copies = Assert.Single(map.Copies);
        Assert.Same(map.Stores[0], copies.Store);
        Assert.Same(LiveCopy, copies.Live);
        Assert.Same(OldCopy, Assert.Single(copies.Copies));

        // Control: the live copy alone - nothing to say.
        Assert.Empty(StoreIndexMatcher.Match(new[] { Mailbox() }, new[] { LiveCopy }).Copies);
    }

    [Fact]
    public void ADataFilesLeftoverAtAnOldPath_OrAnotherProfilesStoreOfItsName_IsLeftOutTheSameWay()
    {
        // A PST tied by name and hash; the index also holds a root of its own name under another hash - the file
        // at an earlier path, or another profile's store called the same (runbook section 8 item 24's decoy).
        StoreScopeInfo own = IndexRoot("Outlook Data File", StoreHash.Compute(Pst(@"C:\OutlookAI-Tier\Outlook.pst")));
        StoreScopeInfo other = IndexRoot("Outlook Data File", StoreHash.Compute(Pst(@"C:\Other\Outlook.pst")));
        StoreIndexMap map = StoreIndexMatcher.Match(
            new[] { PstStore("tier@example.invalid", @"C:\OutlookAI-Tier\Outlook.pst", "Outlook Data File") }, new[] { other, own });

        StoreIndexCopies copies = Assert.Single(map.Copies);
        Assert.Same(own, copies.Live);
        Assert.Same(other, Assert.Single(copies.Copies));
    }

    [Fact]
    public void OfAStoreThatNothingTies_NoPlaceIsACopy()
    {
        // Two index stores of its name and neither is its own: it is refused, so none stands beside a live one. Until
        // 2026-12-28 both were read, because nothing said which was live.
        StoreIndexIdentity untied = Mailbox(signature: "0E0F1011");
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { untied }, new[] { OldCopy, LiveCopy });
        Assert.Equal(StoreIndexMatchKind.None, map.Stores[0].Kind);
        Assert.Empty(map.Copies);

        // Beside a namesake that is tied, the other one is a copy of that one's name, and named once.
        map = StoreIndexMatcher.Match(new[] { Mailbox(), untied }, new[] { OldCopy, LiveCopy });
        StoreIndexCopies copies = Assert.Single(map.Copies);
        Assert.Same(map.Stores[0], copies.Store);
        Assert.Same(OldCopy, Assert.Single(copies.Copies));
    }

    [Fact]
    public void ARootAnotherStoreIsTiedTo_IsNeverACopy()
    {
        // Two data files of one own name, each tied to its own root.
        StoreIndexIdentity first = PstStore("one", @"C:\a\one.pst", "Archive");
        StoreIndexIdentity second = PstStore("two", @"C:\b\two.pst", "Archive");
        StoreScopeInfo firstRoot = IndexRoot("Archive", StoreHash.Compute(Pst(@"C:\a\one.pst")));
        StoreScopeInfo secondRoot = IndexRoot("Archive", StoreHash.Compute(Pst(@"C:\b\two.pst")));

        StoreIndexMap map = StoreIndexMatcher.Match(new[] { first, second }, new[] { firstRoot, secondRoot });

        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[0].Kind);
        Assert.Equal(StoreIndexMatchKind.NameAndHash, map.Stores[1].Kind);
        Assert.Empty(map.Copies);
    }

    // ============================================================ what search and outlook_health say

    [Fact]
    public void TheWordsLeftOut_NameTheStore_TheLiveCopyAndTheOldOne()
    {
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { Mailbox() }, new[] { OldCopy, LiveCopy });

        string health = MailService.DescribeStoreCopiesLeftOut(map.Copies);

        Assert.StartsWith("Searches leave out", health, StringComparison.Ordinal);
        Assert.Contains("'alice@example.invalid' is searched through " + LiveCopy.StoreSegment, health, StringComparison.Ordinal);
        Assert.Contains(OldCopy.StoreSegment + " left out", health, StringComparison.Ordinal);
    }

    [Fact]
    public void TheFields_CapAtTheStoreListCap_AndTravelUnderTheirWireNames()
    {
        List<StoreScopeInfo> roots = Enumerable.Range(0, MailService.SweptFolderListCap + 3)
            .Select(i => IndexRoot("carol@example.invalid", (uint)(0x1000 + i)))
            .Append(IndexRoot("carol@example.invalid", StoreHash.Compute(Convert.FromHexString(Signature))))
            .ToList();
        StoreIndexMap map = StoreIndexMatcher.Match(new[] { Mailbox("carol@example.invalid") }, roots);

        IReadOnlyList<string>? segments = MailService.CopySegments(map.Copies);
        Assert.Equal(MailService.SweptFolderListCap, segments!.Count);
        Assert.Null(MailService.CopySegments(Array.Empty<StoreIndexCopies>()));

        string index = JsonSerializer.Serialize(
            new IndexTierInfo { StoreCopiesLeftOut = new[] { "x($1)" } }, new JsonSerializerOptions(JsonSerializerDefaults.Web));
        Assert.Contains("\"storeCopiesLeftOut\":[\"x($1)\"]", index, StringComparison.Ordinal);

        string row = JsonSerializer.Serialize(
            new StoreStaleness { Store = "s", StoreCopies = new[] { "x($1)" } },
            new JsonSerializerOptions(JsonSerializerDefaults.Web));
        Assert.Contains("\"storeCopies\":[\"x($1)\"]", row, StringComparison.Ordinal);
    }
}
