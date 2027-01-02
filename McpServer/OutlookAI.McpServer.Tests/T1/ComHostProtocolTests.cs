// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.IO.Pipes;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;
using System.Text.Json;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.Core.Com;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What the server and its COM host send each other. Neither side may ever lose its place in the stream: the server
/// would wait for an answer that never parses, which looks like an Outlook that hangs. And what one side puts in a
/// message must come out on the other, because a field that gets lost there reads as "nothing to report".
/// </summary>
public sealed class ComHostProtocolTests
{
    [Fact]
    [Trait("TimeZone", "Machine")]
    public void PerStoreSweepWindows_SurviveTheWire_WithTheirStoreNamesIntact()
    {
        // The check of recent mail has one window per mailbox, by the mailbox's name. Two faults here would only make
        // the check look at less, without a word: a serializer that changes the names (the web defaults change
        // property names, and a mailbox can be called "Archive Old.pst"), and a time that loses its UTC kind, which
        // moves every window by the machine's offset.
        Dictionary<string, DateTime> windows = new(StringComparer.Ordinal)
        {
            ["Archive Old.pst"] = new DateTime(2026, 08, 18, 07, 20, 09, DateTimeKind.Utc),
            ["Alex Example"] = new DateTime(2026, 08, 17, 22, 00, 00, DateTimeKind.Utc),
        };

        JsonElement wire = JsonSerializer.SerializeToElement(
            new { perStoreSinceUtc = windows }, ComHostProtocol.Json);
        IReadOnlyDictionary<string, DateTime>? back = wire
            .GetProperty("perStoreSinceUtc")
            .Deserialize<IReadOnlyDictionary<string, DateTime>>(ComHostProtocol.Json);

        Assert.NotNull(back);
        Assert.Equal(2, back!.Count);
        foreach (KeyValuePair<string, DateTime> expected in windows)
        {
            Assert.True(back.TryGetValue(expected.Key, out DateTime since), $"key '{expected.Key}' did not survive");
            Assert.Equal(expected.Value, since.ToUniversalTime());
        }

        // The reading side looks names up without regard to case, as every comparison of mailboxes does.
        IReadOnlyDictionary<string, DateTime> normalized = OutlookComSession.NormalizeSweepWindows(back);
        Assert.Equal(
            windows["Archive Old.pst"],
            OutlookComSession.WindowFor(normalized, "ARCHIVE OLD.PST", DateTime.MaxValue));
    }

    [Fact]
    public async Task ThePipe_IsForThisUserAlone()
    {
        // A pipe without rules of its own can be read by everyone on the PC, and somebody else could take its one place.
        string name = ComHostProtocol.NewPipeName();
        using NamedPipeServerStream server = ComHostProtocol.ListenOn(name);
        using NamedPipeClientStream client = ComHostProtocol.ConnectTo(name);
        await Task.WhenAll(server.WaitForConnectionAsync(), client.ConnectAsync(10_000));

        using WindowsIdentity me = WindowsIdentity.GetCurrent();
        PipeAccessRule[] rules = server.GetAccessControl()
            .GetAccessRules(includeExplicit: true, includeInherited: true, typeof(SecurityIdentifier))
            .Cast<PipeAccessRule>()
            .ToArray();
        Assert.Equal(new IdentityReference?[] { me.Owner }, rules.Select(rule => rule.IdentityReference).ToArray());
    }

    [Fact]
    public async Task Frame_RoundTrips()
    {
        ComHostRequest sent = new ComHostRequest
        {
            Id = 42,
            Operation = "TryReadItem",
            Arguments = JsonSerializer.SerializeToElement(new { entryIdHex = "ABC", storeId = (string?)null }, ComHostProtocol.Json),
        };

        using MemoryStream stream = new MemoryStream(ComHostProtocol.EncodeFrame(sent));
        ComHostRequest? read = await ComHostProtocol.ReadFrameAsync<ComHostRequest>(stream, CancellationToken.None);

        Assert.NotNull(read);
        Assert.Equal(42, read!.Id);
        Assert.Equal("TryReadItem", read.Operation);
        Assert.Equal("ABC", read.Arguments!.Value.GetProperty("entryIdHex").GetString());
    }

    [Fact]
    public async Task Frame_SurvivesPayloadsFullOfNewlines()
    {
        // Mail bodies are full of line ends. That is why a frame begins with its length and does not end at a line
        // end.
        string body = "line one\nline two\r\nline three\n\n{\"looks\":\"like json\"}\n";
        ComHostResponse sent = new ComHostResponse
        {
            Id = 7,
            Ok = true,
            Result = JsonSerializer.SerializeToElement(body, ComHostProtocol.Json),
        };

        using MemoryStream stream = new MemoryStream(ComHostProtocol.EncodeFrame(sent));
        ComHostResponse? read = await ComHostProtocol.ReadFrameAsync<ComHostResponse>(stream, CancellationToken.None);

        Assert.NotNull(read);
        Assert.Equal(body, read!.Result!.Value.GetString());
    }

    [Fact]
    public async Task TwoFramesBackToBack_ReadIndependently()
    {
        byte[] first = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 1, Operation = "A" });
        byte[] second = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 2, Operation = "B" });

        using MemoryStream stream = new MemoryStream([.. first, .. second]);
        ComHostRequest? a = await ComHostProtocol.ReadFrameAsync<ComHostRequest>(stream, CancellationToken.None);
        ComHostRequest? b = await ComHostProtocol.ReadFrameAsync<ComHostRequest>(stream, CancellationToken.None);

        Assert.Equal("A", a!.Operation);
        Assert.Equal("B", b!.Operation);
    }

    [Fact]
    public async Task CleanEndOfStream_ReturnsNullRatherThanBlocking()
    {
        // The other side being gone has to differ from "keep waiting", or a dead child becomes an endless wait.
        using MemoryStream empty = new MemoryStream([]);
        Assert.Null(await ComHostProtocol.ReadFrameAsync<ComHostResponse>(empty, CancellationToken.None));
    }

    [Fact]
    public async Task TruncatedFrame_ReportsPeerGoneRatherThanHanging()
    {
        byte[] full = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 1, Operation = "Truncated" });
        using MemoryStream partial = new MemoryStream(full[..(full.Length / 2)]);

        Assert.Null(await ComHostProtocol.ReadFrameAsync<ComHostRequest>(partial, CancellationToken.None));
    }

    [Fact]
    public async Task ImplausibleDeclaredLength_IsRejectedInsteadOfAllocating()
    {
        byte[] header = BitConverter.GetBytes((uint)(ComHostProtocol.MaxFrameBytes + 1));
        using MemoryStream stream = new MemoryStream(header);

        ComHostProtocolException ex = await Assert.ThrowsAsync<ComHostProtocolException>(
            () => ComHostProtocol.ReadFrameAsync<ComHostRequest>(stream, CancellationToken.None));
        Assert.Contains("desynchronised", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ZeroLengthFrame_IsTreatedAsDesync()
    {
        using MemoryStream stream = new MemoryStream(BitConverter.GetBytes(0u));

        await Assert.ThrowsAsync<ComHostProtocolException>(
            () => ComHostProtocol.ReadFrameAsync<ComHostRequest>(stream, CancellationToken.None));
    }

    [Fact]
    public void EncodedFrame_IsLengthPrefixedUtf8Json()
    {
        byte[] frame = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 3, Operation = "Ping" });

        uint declared = BitConverter.ToUInt32(frame, 0);
        Assert.Equal((uint)(frame.Length - 4), declared);

        string json = Encoding.UTF8.GetString(frame, 4, frame.Length - 4);
        Assert.Contains("\"operation\":\"Ping\"", json, StringComparison.Ordinal);
    }

    // --------------------------------------------------------------- frame size meter

    /// <summary>A text that makes a frame larger than any this process has seen, so that the meter has to move for it.</summary>
    private static string LargerThanAnyFrameSoFar() => new string('m', (int)ComHostFrameMeter.Shared.LargestFrameBytes + 1024);

    [Fact]
    public void EncodingAFrame_RecordsHowBigItWas()
    {
        // outlook_health reports the largest frame beside the limit, which shows how much room the limit leaves.
        byte[] frame = ComHostProtocol.EncodeFrame(new ComHostResponse
        {
            Id = 1,
            Ok = true,
            Result = JsonSerializer.SerializeToElement(LargerThanAnyFrameSoFar(), ComHostProtocol.Json),
        });

        Assert.Equal(frame.Length - 4, ComHostFrameMeter.Shared.LargestFrameBytes);
    }

    [Fact]
    public void TheFrameMeter_IsAHighWaterMark_NotTheLastValue()
    {
        // The largest frame and not the last one: the last frame before a health call is nearly always a small one.
        _ = ComHostProtocol.EncodeFrame(new ComHostResponse
        {
            Id = 2,
            Ok = true,
            Result = JsonSerializer.SerializeToElement(new string('h', 48 * 1024), ComHostProtocol.Json),
        });
        long peak = ComHostFrameMeter.Shared.LargestFrameBytes;

        _ = ComHostProtocol.EncodeFrame(new ComHostRequest { Id = 3, Operation = "Ping" });

        Assert.Equal(peak, ComHostFrameMeter.Shared.LargestFrameBytes);
    }

    [Fact]
    public void ARefusedFrame_DoesNotMoveTheHighWaterMark()
    {
        // A refused frame never crossed the pipe, so it is counted apart, and the error names its size.
        long peak = ComHostFrameMeter.Shared.LargestFrameBytes;
        int refusals = ComHostFrameMeter.Shared.FramesRefusedTooLarge;

        _ = Assert.Throws<ComHostProtocolException>(() => ComHostProtocol.EncodeFrame(
            new ComHostResponse
            {
                Id = 4,
                Ok = true,
                Result = JsonSerializer.SerializeToElement(new string('r', 256 * 1024), ComHostProtocol.Json),
            },
            maxFrameBytes: 1024));

        Assert.Equal(peak, ComHostFrameMeter.Shared.LargestFrameBytes);
        Assert.Equal(refusals + 1, ComHostFrameMeter.Shared.FramesRefusedTooLarge);
    }

    [Fact]
    public async Task ReadingAFrame_RecordsItToo_BecauseTheBigOnesAreBuiltInTheOtherProcess()
    {
        // The large answers are built in the child, whose counts end with it. The server sees their size only when it
        // reads them. The frame is made by hand here, because EncodeFrame would record it in this process.
        byte[] payload = JsonSerializer.SerializeToUtf8Bytes(
            new ComHostResponse
            {
                Id = 5,
                Ok = true,
                Result = JsonSerializer.SerializeToElement(LargerThanAnyFrameSoFar(), ComHostProtocol.Json),
            },
            ComHostProtocol.Json);
        Assert.NotEqual(payload.Length, ComHostFrameMeter.Shared.LargestFrameBytes);

        using MemoryStream stream = new MemoryStream([.. BitConverter.GetBytes((uint)payload.Length), .. payload]);
        _ = await ComHostProtocol.ReadFrameAsync<ComHostResponse>(stream, CancellationToken.None);

        Assert.Equal(payload.Length, ComHostFrameMeter.Shared.LargestFrameBytes);
    }

    // ------------------------------------------------------- ComDraftBody round-trip

    [Fact]
    public void ComDraftBody_PlainText_RoundTrips()
    {
        // ComDraftBody is built by static factories, so the serializer needs the private
        // constructor marked for it. Without that, every draft tool loses its body across the pipe.
        ComDraftBody original = ComDraftBody.FromText("Hello\nthere");

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComDraftBody? read = JsonSerializer.Deserialize<ComDraftBody>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.False(read!.IsHtml);
        Assert.Equal("Hello\nthere", read.Text);
        Assert.Equal(string.Empty, read.Html);
        Assert.Equal("text", read.FormatName);
    }

    [Fact]
    public void ComDraftBody_Html_RoundTrips()
    {
        ComDraftBody original = ComDraftBody.FromHtml("<p>Hi</p>");

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComDraftBody? read = JsonSerializer.Deserialize<ComDraftBody>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.True(read!.IsHtml);
        Assert.Equal("<p>Hi</p>", read.Html);
        Assert.Equal(string.Empty, read.Text);
        Assert.Equal("html", read.FormatName);
    }

    [Fact]
    public void ComDraftBody_DoesNotSerializeItsComputedFormatName()
    {
        // FormatName is worked out from IsHtml, so it does not belong on the wire.
        string json = JsonSerializer.Serialize(ComDraftBody.FromText("x"), ComHostProtocol.Json);

        Assert.DoesNotContain("formatName", json, StringComparison.OrdinalIgnoreCase);
    }

    // -------------------------------------------------- sweep counters across the pipe

    [Fact]
    public void ComSweepResult_CarriesItsCountersAndTheMailboxesItReadAcrossTheWire()
    {
        // The check of recent mail runs in the child and the server reports what it did. A counter the serializer
        // cannot build again reads as zero, and every search would say that it checked nothing.
        ComSweepResult read = RoundTrip(new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 7,
            foldersSkipped: 2,
            sweptFolders: new[] { "alice@example.com/Inbox", "bob@example.com/Inbox" },
            foldersFailed: 1,
            foldersAbsent: 3,
            storesRead: new[] { "00A0", "00B0" }));

        Assert.Equal((7, 2, 1, 3), (read.FoldersSwept, read.FoldersSkipped, read.FoldersFailed, read.FoldersAbsent));
        Assert.Equal(new[] { "alice@example.com/Inbox", "bob@example.com/Inbox" }, read.SweptFolders);
        Assert.Equal(new[] { "00A0", "00B0" }, read.StoresRead);

        // An empty list when there is none: its readers do not check for null.
        Assert.Empty(RoundTrip(new ComSweepResult(Array.Empty<ComMailBrief>(), foldersSwept: 0, foldersSkipped: 0)).StoresRead);
    }

    [Fact]
    public void ComSweepResult_CarriesItsUnreadableRowCountAcrossTheWire()
    {
        // Rows that could not be read inside a folder that was checked. Lost on the way, they would read as none.
        ComSweepResult original = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 4,
            foldersSkipped: 0,
            rowsUnreadable: 6);

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComSweepResult? read = JsonSerializer.Deserialize<ComSweepResult>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal(6, read!.RowsUnreadable);
    }

    [Fact]
    public void ComSweepResult_CarriesACutBodyAcrossTheWire()
    {
        // The child cuts a long body and the server refuses by it. Lost on the way, the flag reads as "not cut", and
        // a search says it found nothing in a text it did not see the end of.
        ComSweepResult original = new ComSweepResult(new[] { CutBrief() }, foldersSwept: 4, foldersSkipped: 0);

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComSweepResult? read = JsonSerializer.Deserialize<ComSweepResult>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.True(Assert.Single(read!.Items).BodyTruncated);
    }

    [Fact]
    public void ComMailBrief_OmitsTheBodyTruncationFlagWhenNothingWasCut()
    {
        // The flag is left out when it says nothing, because a check can bring 800 mails and the frame has a limit.
        string json = JsonSerializer.Serialize(CutBrief(cut: false), ComHostProtocol.Json);

        Assert.DoesNotContain("bodyTruncated", json, StringComparison.OrdinalIgnoreCase);
        Assert.Null(JsonSerializer.Deserialize<ComMailBrief>(json, ComHostProtocol.Json)!.BodyTruncated);
    }

    private static ComMailBrief CutBrief(bool cut = true)
    {
        return new ComMailBrief(
            "0000000000000000000000000000000000000000000000AB",
            "alice@example.com",
            "storeid",
            "Inbox",
            "inbox",
            "A very long thread",
            null,
            null,
            null,
            null,
            null,
            null,
            "the first 500 000 characters of it",
            null,
            cut ? true : (bool?)null);
    }

    [Fact]
    public void ComMailBrief_CarriesTheMessageClassAcrossTheWire()
    {
        // The kind of item is all that tells a caller that a hit is a bounce report and not a mail. Without one it
        // reads as an ordinary mail.
        ComMailBrief original = new ComMailBrief(
            "0000000000000000000000000000000000000000000000AB",
            "alice@example.com",
            "storeid",
            "Inbox",
            "inbox",
            "Undeliverable: Invoice",
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            "REPORT.IPM.Note.NDR");

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComMailBrief? read = JsonSerializer.Deserialize<ComMailBrief>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal("REPORT.IPM.Note.NDR", read!.MessageClass);
    }

    [Fact]
    public void ComMailBrief_CarriesWhatASearchLooksInAcrossTheWire()
    {
        // The child reads the names, addresses and attachment names of a new mail, and the server matches the words
        // in them. Lost on the way, a new mail would be missed on all of them and nothing would say so.
        ComMailBrief original = new ComMailBrief(
            "0000000000000000000000000000000000000000000000AB",
            "alice@example.com",
            "storeid",
            "Inbox",
            "inbox",
            "Filed",
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            searchFields: new ComSearchFields(
                new[] { "Office Desk" }, new[] { "desk@example.com" }, new[] { "Dave Smith" }, new[] { "dave@example.com" }, new[] { "report.pdf", "Travel" },
                senderAddressesKnown: false, recipientsComplete: true, recipientAddressesKnown: false, attachmentsComplete: false, othersComplete: true));

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComSearchFields? read = JsonSerializer.Deserialize<ComMailBrief>(json, ComHostProtocol.Json)!.SearchFields;

        Assert.NotNull(read);
        Assert.Equal(new[] { "Office Desk" }, read!.SenderNames);
        Assert.Equal(new[] { "desk@example.com" }, read.SenderAddresses);
        Assert.Equal(new[] { "Dave Smith" }, read.RecipientNames);
        Assert.Equal(new[] { "dave@example.com" }, read.RecipientAddresses);
        Assert.Equal(new[] { "report.pdf", "Travel" }, read.Others);
        Assert.Equal(
            (false, true, false, false, true),
            (read.SenderAddressesKnown, read.RecipientsComplete, read.RecipientAddressesKnown, read.AttachmentsComplete, read.OthersComplete));
    }

    /// <summary>Without it the check would read every mailbox.</summary>
    [Fact]
    public void TheOneMailboxOfASweep_CrossesTheWire()
    {
        string json = JsonSerializer.Serialize(new SweptStore("AA10"), ComHostProtocol.Json);
        SweptStore? read = JsonSerializer.Deserialize<SweptStore>(json, ComHostProtocol.Json);

        Assert.True(read!.Is("aa10"));
        Assert.False(read.Is("AA20"));

        // One whose id did not read is no mailbox at all, another such one either.
        Assert.False(new SweptStore(string.Empty).Is(string.Empty));
        Assert.False(new SweptStore(string.Empty).Is(null));
    }

    [Fact]
    public void ComMailBrief_CarriesItsFolderPathAcrossTheWire()
    {
        // The child reads the path and the server gives it as the hit's folder. Lost on the way, the hit would have
        // the folder's bare name.
        ComMailBrief original = new ComMailBrief(
            "0000000000000000000000000000000000000000000000AB",
            "alice@example.com",
            "storeid",
            "a/b 50%",
            null,
            "Filed",
            null,
            null,
            null,
            null,
            null,
            null,
            null,
            folderPath: "Inbox/Projects/a/b 50%");

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComMailBrief? read = JsonSerializer.Deserialize<ComMailBrief>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal("Inbox/Projects/a/b 50%", read!.FolderPath);
        Assert.Equal("a/b 50%", read.FolderName);
    }

    [Fact]
    public void TheSweepsRefusedSortCount_CrossesTheWire()
    {
        // In how many folders Outlook refused to sort by date: counted in the child, shown by the server.
        ComSweepResult original = new ComSweepResult(
            Array.Empty<ComMailBrief>(),
            foldersSwept: 20,
            foldersSkipped: 0,
            sortRefusedFolders: 20);

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComSweepResult? read = JsonSerializer.Deserialize<ComSweepResult>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal(20, read!.SortRefusedFolders);
    }

    [Fact]
    public void ComFolderTree_CarriesWhatBoundedTheWalkAcrossTheWire()
    {
        // What cut the walk short decides whether list_folders says "truncated" and offers the next page. Lost on the
        // way, a tree that was cut off would be given as whole.
        ComFolderTree original = new ComFolderTree(
            new[] { new ComFolderInfo("alice@example.com", "Inbox", "Inbox", 12, 3) },
            walkCapReached: true,
            storesUnnamed: 2,
            notRead: new[] { new ComNotRead("alice@example.com", "Inbox", "it did not open") });

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComFolderTree? read = JsonSerializer.Deserialize<ComFolderTree>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Single(read!.Folders);
        Assert.True(read.WalkCapReached);
        Assert.Equal(("alice@example.com", "Inbox", "it did not open"), read.NotRead.Select(n => (n.StoreDisplayName, n.FolderPath, n.Reason)).Single());
        Assert.Equal(2, read.StoresUnnamed);
    }

    [Fact]
    public void ComFolderPathList_CarriesItsTruncationAcrossTheWire()
    {
        // The search of a folder in a shared mailbox goes by the folder names in this list. When the server does not
        // know that the list is short, it leaves mail out without saying so.
        ComFolderPathList original = new ComFolderPathList(
            new[] { new[] { "Archive" }, new[] { "Archive", "2024" } }, incomplete: true);

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComFolderPathList? read = JsonSerializer.Deserialize<ComFolderPathList>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal(2, read!.Segments.Count);
        Assert.True(read.Incomplete);
    }

    [Fact]
    public void ComFolderPathList_CarriesItsFoldersNamesAcrossTheWire()
    {
        // The search in a shared mailbox reads the folders' names from this list. Archive > "2024/25" and Archive >
        // 2024 > 25 have the same path, and only the names tell them apart.
        ComFolderPathList original = new ComFolderPathList(new[]
        {
            new[] { "Archive" }, new[] { "Archive", "2024/25" }, new[] { "Archive", "2024" }, new[] { "Archive", "2024", "25" },
        });

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComFolderPathList? read = JsonSerializer.Deserialize<ComFolderPathList>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.Equal(new[] { "Archive", "2024/25" }, read!.Segments[1]);
        Assert.Equal(new[] { "Archive", "2024", "25" }, read.Segments[3]);
    }

    [Fact]
    public void ComStoreDetail_CarriesTheUnreadableNameFlagAcrossTheWire()
    {
        // The flag keeps list_accounts from giving a made-up label as a mailbox's name, and list_folders from saying
        // that a mailbox does not exist when it cannot know that.
        ComStoreDetail original = new ComStoreDetail(
            StoreNaming.LabelForUnnamedStore(3), "storeid", 3, null, nameUnreadable: true);

        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        ComStoreDetail? read = JsonSerializer.Deserialize<ComStoreDetail>(json, ComHostProtocol.Json);

        Assert.NotNull(read);
        Assert.True(read!.NameUnreadable);
        Assert.Equal("(unnamed store 3)", read.DisplayName);
    }

    [Fact]
    public void AStoreThatWouldNotOpen_CrossesTheWireWithWhatItAnswered_AndItsPosition()
    {
        // The server builds each of these again through its constructor, so a field the child writes and no parameter
        // takes is dropped without a word. No other test sees that: the stand-ins do not cross the pipe, and no test
        // machine has a store that will not open.
        ComStoreDetail original = OutlookComSession.UnopenedStoreDetail(3, "COMException 0x80040111");

        ComStoreDetail read = RoundTrip(original);

        Assert.Equal("(store 3, would not open)", read.DisplayName);
        Assert.True(read.NameUnreadable);
        Assert.Equal("COMException 0x80040111", read.OpenFailure);
        Assert.Equal(3, read.ProfilePosition);
        Assert.Equal(7, RoundTrip(new ComStoreDetail("a", "b", 0, true, profilePosition: 7)).ProfilePosition);
    }

    [Fact]
    public void AnAccountWhoseMailboxWouldNotOpen_CrossesTheWire()
    {
        ComAccountInfo read = RoundTrip(new ComAccountInfo("a@example.com", "A", null, null, deliveryStoreOpenFailure: "COMException 0x80040111"));

        Assert.Equal("COMException 0x80040111", read.DeliveryStoreOpenFailure);
        Assert.Equal("a@example.com", read.SmtpAddress);
    }

    [Fact]
    public void TheMailsAHitCanStandFor_CrossTheWireWhole()
    {
        // Without the size or the sender two mails can no longer be told apart, and without the store a later open
        // has to search for it. A time without its kind is an hour or more off for whoever compares it.
        ComMailMarks marks = new("subject", new DateTime(2026, 10, 25, 0, 30, 0, DateTimeKind.Utc), 1234, new[] { "Bob" }, new[] { "bob@example.com" });
        ComMailCandidate read = Assert.Single(RoundTrip<IReadOnlyList<ComMailCandidate>>(new[] { new ComMailCandidate("ENTRY", "STOREID", marks) }));

        Assert.Equal(("ENTRY", "STOREID", "subject", 1234L), (read.EntryId, read.StoreId, read.Marks.Subject, read.Marks.SizeBytes));
        Assert.Equal((marks.TimeUtc, DateTimeKind.Utc), (read.Marks.TimeUtc, read.Marks.TimeUtc!.Value.Kind));
        Assert.Equal(("Bob", "bob@example.com"), (Assert.Single(read.Marks.SenderNames), Assert.Single(read.Marks.SenderAddresses)));
    }

    [Fact]
    public void TheStoresAWalkCouldNotEnter_CrossTheWire()
    {
        ComFolderTree tree = RoundTrip(new ComFolderTree(
            Array.Empty<ComFolderInfo>(),
            storesUnopened: new[] { new ComStoreRoot("(store 2, would not open)", null, null, nameUnreadable: true, openFailure: "COMException 0x8004011D") }));
        ComStoreRoot unopened = Assert.Single(tree.StoresUnopened);
        Assert.Equal("(store 2, would not open)", unopened.DisplayName);
        Assert.Equal("COMException 0x8004011D", unopened.OpenFailure);

        // An empty list when there is none: its readers do not check for null.
        Assert.Empty(RoundTrip(new ComFolderTree(Array.Empty<ComFolderInfo>())).StoresUnopened);
    }

    [Fact]
    public void TheFoldersASweepReadToTheirEnd_OrOnlyInPart_CrossTheWire()
    {
        // Lost on the way, a folder that was read to its end reads as one that was not, and a search refuses for
        // nothing. One whose time was up reads as whole, and a search answers without the mail it did not read.
        ComSweepResult sweep = RoundTrip(new ComSweepResult(
            Array.Empty<ComMailBrief>(), foldersSwept: 2, foldersSkipped: 0, foldersStoppedEarly: new[] { "0B" }, foldersReadWhole: new[] { "0A" },
            draftsNotRead: new[] { "0C" }));
        Assert.Equal("0C", Assert.Single(sweep.DraftsNotRead));
        Assert.Equal("0A", Assert.Single(sweep.FoldersReadWhole));
        Assert.Equal("0B", Assert.Single(sweep.FoldersStoppedEarly));

        ComSweepResult none = RoundTrip(new ComSweepResult(Array.Empty<ComMailBrief>(), foldersSwept: 0, foldersSkipped: 0));
        Assert.Empty(none.DraftsNotRead);
        Assert.Empty(none.FoldersReadWhole);
        Assert.Empty(none.FoldersStoppedEarly);
    }

    [Fact]
    public void AMailsConversationAndWhenItWasMade_CrossTheWire()
    {
        // A waiting mail whose ID gets lost here is one of which nobody knows the conversation.
        DateTime made = new(2026, 7, 1, 12, 0, 0, DateTimeKind.Unspecified);
        ComMailBrief read = RoundTrip(new ComMailBrief(
            "ENTRY", "alice@example.com", "STOREID", "Outbox", "outbox", "subject", null, null, null, null, null, null, null, conversationId: "AB01", createdTime: made));
        Assert.Equal(("AB01", made), (read.ConversationId, read.CreatedTime));
    }

    [Fact]
    public void AConversation_CrossesTheWireWhole()
    {
        // What does not cross reads as "nothing to report", and thread would answer where it has to refuse.
        ComConversation read = RoundTrip(new ComConversation(
            new[] { new ComMailBrief("ENTRY", "alice@example.com", "STOREID", "Inbox", "inbox", "subject", null, null, null, null, null, null, null) },
            more: true,
            conversationId: "conv-1",
            storeEntryId: "STOREID",
            storeDisplayName: "alice@example.com",
            notWhole: ComConversation.MemberNotOpened,
            foldersApart: new[] { new ComDefaultFolderInfo("FOLDERID", "Deleted Items") }));

        Assert.Equal("ENTRY", Assert.Single(read.Members).EntryId);
        Assert.Equal(
            (true, "conv-1", "STOREID", "alice@example.com", ComConversation.MemberNotOpened),
            (read.More, read.ConversationId, read.StoreEntryId, read.StoreDisplayName, read.NotWhole));
        ComDefaultFolderInfo folder = Assert.Single(read.FoldersApart);
        Assert.Equal(("FOLDERID", "Deleted Items"), (folder.EntryId, folder.Name));
    }

    private static T RoundTrip<T>(T original)
    {
        string json = JsonSerializer.Serialize(original, ComHostProtocol.Json);
        T? read = JsonSerializer.Deserialize<T>(json, ComHostProtocol.Json);
        Assert.NotNull(read);
        return read!;
    }

    // ------------------------------------------------------------- output parameters

    [Fact]
    public async Task Response_CarriesOutputParameters()
    {
        // Much of the contract reports a failure in an out parameter, and the service acts on it: it tries other
        // mailboxes only when it reads "ItemNotFound".
        ComHostResponse sent = new ComHostResponse
        {
            Id = 5,
            Ok = true,
            Outputs = new Dictionary<string, JsonElement>(StringComparer.Ordinal)
            {
                ["error"] = JsonSerializer.SerializeToElement("ItemNotFound", ComHostProtocol.Json),
                ["sizeBytes"] = JsonSerializer.SerializeToElement(4096L, ComHostProtocol.Json),
            },
        };

        using MemoryStream stream = new MemoryStream(ComHostProtocol.EncodeFrame(sent));
        ComHostResponse? read = await ComHostProtocol.ReadFrameAsync<ComHostResponse>(stream, CancellationToken.None);

        Assert.NotNull(read);
        Assert.Equal("ItemNotFound", read!.Outputs!["error"].GetString());
        Assert.Equal(4096L, read.Outputs["sizeBytes"].GetInt64());
    }

    [Fact]
    public void ACollectionOutputParameter_SurvivesTheExactPairOfCallsTheProxyMakes()
    {
        // A move that is refused names the folders it had made, in an out parameter that is a list. The child writes
        // it by its declared type and the server reads it by the same one, and that type is an interface. The tests
        // that stand in for the session do not see whether the serializer can build one.
        IReadOnlyList<string> created = new List<string> { "Archive/2026", "Archive/2026/Acme" };

        JsonElement wire = JsonSerializer.SerializeToElement(created, typeof(IReadOnlyList<string>), ComHostProtocol.Json);
        object? back = wire.Deserialize(typeof(IReadOnlyList<string>), ComHostProtocol.Json);

        IReadOnlyList<string> rebuilt = Assert.IsAssignableFrom<IReadOnlyList<string>>(back);
        Assert.Equal(created, rebuilt);
    }

    [Fact]
    public void AnAbsentCollectionOutputParameter_CrossesAsNullRatherThanAsAnEmptyList()
    {
        // "No folders were made" may not arrive as an empty list, which the answer would show as a part with nothing
        // in it.
        JsonElement wire = JsonSerializer.SerializeToElement(
            (IReadOnlyList<string>?)null, typeof(IReadOnlyList<string>), ComHostProtocol.Json);

        Assert.Equal(JsonValueKind.Null, wire.ValueKind);
    }

    [Fact]
    public async Task Error_PreservesTypeHResultAndReason()
    {
        // The tools decide by the type of the exception, and the recovery after a disconnect by its HRESULT.
        ComHostResponse sent = new ComHostResponse
        {
            Id = 9,
            Ok = false,
            Error = new ComHostError
            {
                Type = "COMException",
                Message = "boom",
                HResult = unchecked((int)0x80010108),
                Reason = "not_created_by_this_server",
            },
        };

        using MemoryStream stream = new MemoryStream(ComHostProtocol.EncodeFrame(sent));
        ComHostResponse? read = await ComHostProtocol.ReadFrameAsync<ComHostResponse>(stream, CancellationToken.None);

        Assert.NotNull(read);
        Assert.False(read!.Ok);
        Assert.Equal("COMException", read.Error!.Type);
        Assert.Equal(unchecked((int)0x80010108), read.Error.HResult);
        Assert.Equal("not_created_by_this_server", read.Error.Reason);
    }

    // ------------------------------------------------- what the child puts on the wire
    //
    // The proxy in the child calls the session by reflection, and reflection wraps what the session throws. The
    // wrapper says "Exception has been thrown by the target of an invocation" and has no HRESULT and no reason, so
    // the real failure has to come out of it before it is sent.

    [Fact]
    public void AFailureFromTheSession_CrossesTheRoutingProxyAsItself()
    {
        IOutlookSession failing = ComHostFaultInjection.FaultingSession.Create("com");
        RecordingGateway gateway = new RecordingGateway(failing);
        IOutlookSession proxy = GatewayRoutingProxy.Create(gateway);

        COMException thrown = Assert.Throws<COMException>(() => proxy.GetProfileName());

        Assert.Equal(ComHostFaultInjection.SessionComMessage, thrown.Message);
        Assert.Equal(ComHostFaultInjection.SessionComHResult, thrown.HResult);
    }

    [Fact]
    public void TheGatewaySeesTheRealFailure_SoItsDisconnectRebuildStillFires()
    {
        // ComGateway.Run builds a session that lost its Outlook again, and decides that by the exception it catches
        // around this call. Inside a wrapper it would never see a disconnect, and a restart of Outlook would break
        // the server until it is restarted as well.
        IOutlookSession failing = ComHostFaultInjection.FaultingSession.Create("com");
        RecordingGateway gateway = new RecordingGateway(failing);
        IOutlookSession proxy = GatewayRoutingProxy.Create(gateway);

        _ = Assert.Throws<COMException>(() => proxy.GetProfileName());

        Assert.NotNull(gateway.Observed);
        COMException observed = Assert.IsType<COMException>(gateway.Observed);
        Assert.Equal(ComHostFaultInjection.SessionComHResult, observed.HResult);
    }

    [Fact]
    public void UnwrappingAFailure_KeepsTheStackItWasThrownWith()
    {
        // The stack inside the session is the only record of where a failure happened, and the COM host writes it to
        // its log.
        IOutlookSession failing = ComHostFaultInjection.FaultingSession.Create("folder");
        IOutlookSession proxy = GatewayRoutingProxy.Create(new RecordingGateway(failing));

        InvalidOperationException thrown = Assert.Throws<InvalidOperationException>(() => proxy.GetProfileName());

        Assert.Equal(ComHostFaultInjection.SessionFolderMessage, thrown.Message);
        Assert.Contains(
            nameof(ComHostFaultInjection.FaultingSession),
            thrown.StackTrace ?? string.Empty,
            StringComparison.Ordinal);
    }
}
