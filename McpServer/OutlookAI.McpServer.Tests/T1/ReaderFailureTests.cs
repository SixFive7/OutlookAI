// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Dynamic;
using System.Runtime.InteropServices;
using Microsoft.CSharp.RuntimeBinder;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// What a failed call costs whoever reads a mail or a store. One that Outlook refuses costs its own field and nothing else; one
/// that fails because Outlook went away ends the read with that error, whichever call it was. Each reader is run once for every
/// call it makes, with that call failing.
/// </summary>
[Trait("TimeZone", "Machine")]
public sealed class ReaderFailureTests
{
    private const string Subject = "Order 4711";

    /// <summary>A reader: how many calls at its start it cannot do without, and what it gives as the subject or the name.</summary>
    private static readonly Dictionary<string, (int Needs, Func<object, string?> Read)> Readers = new()
    {
        ["read"] = (1, item => OutlookComSession.SnapshotDetail(item, includeHeaders: true, includeBody: true, includeHtml: true).Subject),
        ["a new mail of a search"] = (1, item => OutlookComSession.SnapshotBrief(new object(), item, null, null, includeBody: true).Subject),
        ["a draft"] = (1, item => OutlookComSession.SnapshotDraft(item).Subject),
        ["a draft to send"] = (1, item => OutlookComSession.ReadSendable(item, OutlookComSession.SnapshotDraft(item), isSent: false, "ann@example.com").Subject),
        ["a draft before its change"] = (0, item => DraftBefore.Read(item).Subject),
        ["a draft after its change"] = (0, item => DraftBefore.ReadStored(item).Subject),
        ["the top folder of a store"] = (0, item =>
        {
            OutlookComSession.TryReadRootFolder(item, out string? name, out _);
            return name;
        }),
    };

    public static TheoryData<string> ReaderNames => new(Readers.Keys);

    [Theory]
    [MemberData(nameof(ReaderNames))]
    public void OneCallOutlookRefuses_CostsItsOwnFieldOnly(string reader)
    {
        (int needs, Func<object, string?> read) = Readers[reader];
        int all = CallsOf(read);
        foreach (Exception refused in new Exception[]
            { new COMException("refused", unchecked((int)0x80004005)), new UnauthorizedAccessException(), new ArgumentException("refused"), new RuntimeBinderException("no such member") })
        {
            for (int call = needs + 1; call <= all; call++)
            {
                Calls calls = new() { FailsAt = call, With = refused };
                string? given = read(Mail(calls));
                if (given == null)
                {
                    // The field of the call that failed, or what stands above it: the top folder of a store that hands none out.
                    Assert.Contains(calls.Asked[call - 1], new[] { "Subject", "Name", "GetRootFolder" });
                }
                else
                {
                    Assert.Equal(Subject, given);
                }
            }
        }
    }

    [Theory]
    [MemberData(nameof(ReaderNames))]
    public void AnOutlookThatGoesAwayInTheMiddleOfARead_IsAnError_AndNotAMailWithLessInIt(string reader)
    {
        Func<object, string?> read = Readers[reader].Read;
        int all = CallsOf(read);
        foreach (Exception gone in new Exception[]
            { new COMException("gone", unchecked((int)0x800706BA)), new COMException("gone", unchecked((int)0x80010108)), new InvalidComObjectException(), new MissingMemberException("Could not get dispatch ID for Name (error: 0x800706BA).") })
        {
            for (int call = 1; call <= all; call++)
            {
                Calls calls = new() { FailsAt = call, With = gone };
                Exception? said = Record.Exception(() => read(Mail(calls)));
                Assert.True(ReferenceEquals(gone, said), $"call {call}, {calls.Asked[^1]}, failed with {gone.GetType().Name}, and the reader said {said?.GetType().Name ?? "nothing"}");
            }
        }
    }

    [Fact]
    public void ABodyOutlookDoesNotGive_IsNotAMailWithoutText()
    {
        static string OriginOf(Part mail) => OutlookComSession.SnapshotDetail(mail, includeHeaders: false, includeBody: true).BodyOrigin;

        Assert.Equal(ComItemDetail.BodyUnreadable, OriginOf(new Part(new Calls()) { ["EntryID"] = "00C3" }));
        Assert.Equal("none", OriginOf(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = string.Empty }));
    }

    /// <summary>A mail that is only HTML has no plain text, so without its HTML nobody knows what it says. A contact has no HTML to ask for.</summary>
    [Theory]
    [InlineData(43, null, ComItemDetail.BodyUnreadable)]
    [InlineData(43, "", "none")]
    [InlineData(43, "<p>Hi</p>", "html-converted")]
    [InlineData(40, null, "none")]
    public void AnEmptyText_IsTheWholeMail_OnlyWhereItsHtmlWasReadToo(int itemClass, string? html, string origin)
    {
        Part item = new(new Calls()) { ["EntryID"] = "00C3", ["Class"] = itemClass, ["Body"] = string.Empty };
        if (html != null)
        {
            item["HTMLBody"] = html;
        }

        Assert.Equal(origin, OutlookComSession.SnapshotDetail(item, includeHeaders: false, includeBody: true).BodyOrigin);
    }

    [Fact]
    public void ANewMailWithoutPlainText_IsSearchedByItsHtml_AndOneWithAHeaderAloneCountsAsNotRead()
    {
        static ComMailBrief Brief(Part mail) => OutlookComSession.SnapshotBrief(new object(), mail, null, null, includeBody: true);

        ComMailBrief html = Brief(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = string.Empty, ["HTMLBody"] = "<p>with an <b>invoice</b></p>", ["DownloadState"] = 1 });
        Assert.Contains("with an invoice", html.Body, StringComparison.Ordinal);
        Assert.Equal((null, null), (html.BodyTruncated, html.HeaderOnly));

        ComMailBrief header = Brief(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = string.Empty, ["HTMLBody"] = string.Empty, ["DownloadState"] = 0 });
        Assert.Equal((null, true, true, null), (header.Body, header.BodyTruncated, header.HeaderOnly, header.HasAttachments));

        ComMailBrief empty = Brief(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = string.Empty, ["HTMLBody"] = string.Empty, ["DownloadState"] = 1 });
        Assert.Equal((string.Empty, null, null), (empty.Body, empty.BodyTruncated, empty.HeaderOnly));
    }

    /// <summary>A logo in the text is in the list of attachments. The store does not count it, and the index goes by the store.</summary>
    [Theory]
    [InlineData(false)]
    [InlineData(true)]
    public void ANewMailWithAFileInIt_HasAttachments_WhenItsStoreSaysSo(bool said)
    {
        Calls calls = new();
        Part mail = new(calls) { ["EntryID"] = "00C3", ["Body"] = "See the logo.", ["Attachments"] = new Part(calls, new Part(calls) { ["FileName"] = "logo.png" }) };
        mail.Properties["0x0E1B000B"] = said;

        Assert.Equal(said, OutlookComSession.SnapshotBrief(new object(), mail, null, null, includeBody: true).HasAttachments);
    }

    [Fact]
    public void ATextOutlookDoesNotGive_IsSaidInTheAnswer()
    {
        static ReadOutcome Read(Part mail)
        {
            using MailService service = new(new DirectGateway(ForwardingSession.Create(
                (method, _) => method.Name == nameof(IOutlookSession.TryReadItem)
                    ? OutlookComSession.SnapshotDetail(mail, includeHeaders: false, includeBody: true, includeHtml: true)
                    : null,
                defaultsForTheRest: true)));
            return service.Read(new string('A', 48), includeHtml: true);
        }

        ReadOutcome noText = Read(new Part(new Calls()) { ["EntryID"] = "00C3" });
        Assert.Empty(noText.Body);
        Assert.Null(noText.BodyHtml);
        Assert.Contains("did not give the text", noText.Advice, StringComparison.Ordinal);

        ReadOutcome noHtml = Read(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = "Please confirm." });
        Assert.Equal("Please confirm.", noHtml.Body);
        Assert.Null(noHtml.BodyHtml);
        Assert.Null(noHtml.BodyHtmlTotalChars);
        Assert.Contains("no HTML", noHtml.Advice, StringComparison.Ordinal);

        ReadOutcome empty = Read(new Part(new Calls()) { ["EntryID"] = "00C3", ["Body"] = string.Empty, ["HTMLBody"] = string.Empty });
        Assert.Equal(string.Empty, empty.BodyHtml);
        Assert.Equal("none", empty.BodyOrigin);
        Assert.Null(empty.Advice);
    }

    [Fact]
    public void AValue_IsReadOrRefusedOrAnError()
    {
        Assert.True(ComObjects.TryRead(() => (string?)null, out string? text));
        Assert.Null(text);
        Assert.False(ComObjects.TryRead<string?>(() => throw new UnauthorizedAccessException(), out _));
        Assert.Equal(7, ComObjects.TryGetValue(() => 7));
        Assert.Null(ComObjects.TryGetValue<int>(() => throw new InvalidCastException()));
        Assert.Throws<COMException>(() => ComObjects.TryGetString(() => throw new COMException("gone", unchecked((int)0x800706BE))));
        Assert.Throws<NullReferenceException>(() => ComObjects.TryGetString(() => throw new NullReferenceException()));
    }

    private static int CallsOf(Func<object, string?> read)
    {
        Calls calls = new();
        Assert.Equal(Subject, read(Mail(calls)));
        return calls.Asked.Count;
    }

    /// <summary>A mail with a recipient and an attachment, in a folder of a store, that also has a top folder as a store has one.</summary>
    private static Part Mail(Calls calls)
    {
        Part store = new(calls) { ["DisplayName"] = "Work", ["StoreID"] = "00A1" };
        Part inbox = new(calls) { ["Name"] = "Inbox", ["EntryID"] = "00B2", ["FolderPath"] = @"\\Work\Inbox", ["Store"] = store };
        Part recipient = new(calls) { ["Type"] = 1, ["Name"] = "Bob", ["Address"] = "/o=Exchange/cn=bob" };
        recipient.Properties["0x39FE001F"] = "bob@example.com";
        Part file = new(calls) { ["FileName"] = "offer.pdf", ["Size"] = 12, ["DisplayName"] = "offer.pdf" };
        Part mail = new(calls)
        {
            ["EntryID"] = "00C3", ["Class"] = 43, ["MessageClass"] = "IPM.Note", ["Subject"] = Subject, ["Body"] = "Please confirm.",
            ["HTMLBody"] = "<p>Please confirm.</p>", ["BodyFormat"] = 2, ["SenderName"] = "Ann", ["ReceivedTime"] = new DateTime(2026, 1, 2, 3, 4, 5),
            ["SentOn"] = new DateTime(2026, 1, 2, 3, 4, 4), ["ConversationID"] = "00D4", ["ConversationIndex"] = "00E5", ["ConversationTopic"] = Subject,
            ["UnRead"] = true, ["Size"] = 1200, ["Importance"] = 1, ["ReadReceiptRequested"] = false, ["Parent"] = inbox,
            ["SendUsingAccount"] = new Part(calls) { ["SmtpAddress"] = "ann@example.com" },
            ["Recipients"] = new Part(calls, recipient), ["Attachments"] = new Part(calls, file),
            ["GetRootFolder"] = new Part(calls) { ["Name"] = Subject, ["EntryID"] = "00F6" },
        };
        mail.Properties["0x5D01001F"] = "ann@example.com";
        mail.Properties["0x1035001F"] = "<1@example.com>";
        mail.Properties["0x007D001F"] = "Received: by example.com";
        return mail;
    }

    /// <summary>Every call on the parts of one mail, in order, and the one that fails.</summary>
    private sealed class Calls
    {
        internal List<string> Asked { get; } = new();

        internal int FailsAt { get; init; }

        internal Exception? With { get; init; }

        internal void Ask(string what)
        {
            Asked.Add(what);
            if (Asked.Count == FailsAt)
            {
                throw With!;
            }
        }
    }

    /// <summary>One of Outlook's objects, by its members; one it does not have fails to bind, as Outlook's does.</summary>
    private sealed class Part : DynamicObject
    {
        private readonly Calls _calls;
        private readonly object[] _list;
        private readonly Dictionary<string, object?> _members = new();

        internal Part(Calls calls, params object[] list)
        {
            _calls = calls;
            _list = list;
        }

        internal object? this[string member]
        {
            set => _members[member] = value;
        }

        /// <summary>What its PropertyAccessor gives, by the end of a property's name.</summary>
        internal Dictionary<string, object?> Properties { get; } = new();

        public override bool TryGetMember(GetMemberBinder binder, out object? result)
        {
            _calls.Ask(binder.Name);
            result = binder.Name switch
            {
                "Count" => _list.Length,
                "PropertyAccessor" => this,
                _ => null,
            };
            return result != null || _members.TryGetValue(binder.Name, out result);
        }

        public override bool TryGetIndex(GetIndexBinder binder, object[] indexes, out object? result)
        {
            _calls.Ask("[" + indexes[0] + "]");
            result = _list[(int)indexes[0] - 1];
            return true;
        }

        public override bool TryInvokeMember(InvokeMemberBinder binder, object?[]? args, out object? result)
        {
            _calls.Ask(binder.Name);
            switch (binder.Name)
            {
                case "GetProperty":
                    result = Properties.FirstOrDefault(p => ((string)args![0]!).EndsWith(p.Key, StringComparison.Ordinal)).Value
                        ?? throw new COMException("The property is not there.", unchecked((int)0x8004010F));
                    return true;
                case "GetProperties":
                    result = ((object[])args![0]!).Select(name =>
                        Properties.FirstOrDefault(p => ((string)name).EndsWith(p.Key, StringComparison.Ordinal)).Value ?? unchecked((int)0x8004010F)).ToArray();
                    return true;
                default:
                    return _members.TryGetValue(binder.Name, out result);
            }
        }
    }
}
