// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using Xunit;
using Xunit.Abstractions;
using static OutlookAI.McpServer.Tests.T2.LiveDraftChecks;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Where the draft tools put their text beside a signature, and what their options do.
/// <para>
/// The signature: the text comes first, the account's own HTML signature follows whole, and the signature's bookmark
/// (<c>_MailAutoSig</c>) opens after the text. Word takes what is written at the start of a bookmark into it, so a text
/// written at the very start of the mail would end up in the signature. Held on the hub, which has no signature of its
/// own, and on each business account with one tagged draft that is never displayed and is deleted in the test. What is
/// printed is positions, booleans and the test's own markers, never a mail's content.
/// </para>
/// <para>
/// The options: Cc and Bcc are added to the recipients Outlook puts in itself, and an address that cannot be resolved is
/// reported, not dropped. A subject of the caller's keeps the draft in its conversation: its ConversationIndex still
/// extends the source's, and it keeps the source's topic. Importance and read receipt come back from the saved draft.
/// </para>
/// Every item carries the tag and the run's marker and is deleted through the tested helpers.
/// </summary>
[Collection(LiveCollections.Phase4)]
[Trait("Category", "Live")]
public sealed class LiveDraftOptionsTests
{
    private readonly LivePhase4Fixture _fixture;
    private readonly ITestOutputHelper _output;

    public LiveDraftOptionsTests(LivePhase4Fixture fixture, ITestOutputHelper output)
    {
        _fixture = fixture;
        _output = output;
    }

    private MailService Service => _fixture.Service;

    private string Hub => _fixture.Settings.TestHubStoreDisplayName;

    private string Marker => _fixture.RunMarker;

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_Hub_NoConfiguredSignature_BodyOnly_NoBogusInjection()
    {
        string bodyMarker = "HUBTEXT" + Marker;
        DraftOutcome outcome = CreateNewDraft(Hub, "hub-default", bodyMarker, signature: null);
        try
        {
            string html = RequireHtmlBody(outcome.EntryId, Hub);
            int bodyAt = RequireIndexOf(html, bodyMarker, "agent body");

            Assert.False(outcome.SignatureInjected, "the hub has no configured signature - nothing may be injected");
            Assert.DoesNotContain("_MailAutoSig", html, StringComparison.Ordinal);

            AssertBodyInsideWordSection(html, bodyAt);
            _output.WriteLine($"hub/default: injected=false bodyAt={bodyAt} noSignatureRegion=true");
        }
        finally
        {
            CleanupDraft(Hub, outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_Hub_SignatureOverride_BodyAboveTheSignature_OutsideTheSignatureBookmark()
    {
        using TestSignature sig = TestSignature.Create(Marker);
        string bodyMarker = "SIGTEXT" + Marker;
        DraftOutcome outcome = CreateNewDraft(Hub, "hub-override", bodyMarker, sig.Name);
        try
        {
            Assert.Equal(sig.Name, outcome.Signature);
            Assert.True(outcome.SignatureApplied, $"override must apply (error: {outcome.SignatureError ?? "-"})");

            string html = RequireHtmlBody(outcome.EntryId, Hub);

            // Word's spelling marks split the signature's sentence in the saved HTML, so one word of it is looked for.
            AssertBodyAboveIntactSignature(html, bodyMarker, "testhandtekening", "hub/override");

            // The text above the signature is in the draft's own Normal style, as typed text is.
            (IReadOnlyList<WordParagraphLook> look, WordStyleFacts normal) = LiveOutlookTestMailer.ReadDraftLayout(Hub, outcome.EntryId, Marker);
            QuotedDraftLayout.AssertTextInTheNormalStyle(look, normal, bodyMarker, sig.BodyMarker, "new mail with a signature", _output.WriteLine);
        }
        finally
        {
            CleanupDraft(Hub, outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_Hub_SignatureWithAFontOfItsOwn_TheTextAboveItIsInTheNormalStyle()
    {
        // A person's signature often sets its own font. Text written right above its first line, where a new mail's body
        // goes, must still be in the draft's Normal font and size, and the signature's first line keep its own.
        using TestSignature sig = TestSignature.Create(Marker, "F", styled: true);
        string bodyMarker = "FONTTEXT" + Marker;
        DraftOutcome outcome = CreateNewDraft(Hub, "styled-signature", bodyMarker, sig.Name);
        try
        {
            Assert.True(outcome.SignatureApplied, $"the signature must apply (error: {outcome.SignatureError ?? "-"})");
            (IReadOnlyList<WordParagraphLook> look, WordStyleFacts normal) = LiveOutlookTestMailer.ReadDraftLayout(Hub, outcome.EntryId, Marker);
            QuotedDraftLayout.AssertTextInTheNormalStyle(
                look, normal, bodyMarker, sig.BodyMarker, "new mail with a signature in a font of its own", _output.WriteLine, TestSignature.StyledFirstLineFont);
        }
        finally
        {
            CleanupDraft(Hub, outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "IdentityAccount")]
    [Trait("Requires", "LocalSignatures")]
    public void NewDraft_BusinessAccounts_BodyAboveTheirOwnIntactHtmlSignature()
    {
        // One tagged draft per business account, never displayed and deleted at once; nothing of its content is printed.
        // On a machine whose every configured account is a declared bystander there is no such account, and this loop
        // runs zero times: IdentityAccounts says so, because the test then proves nothing.
        foreach (string account in _fixture.IdentityAccounts(
            _output.WriteLine, "the signature-placement check on the business accounts"))
        {
            string bodyMarker = "BUSINESSTEXT" + Marker;
            DraftOutcome outcome = CreateNewDraft(account, "business-default", bodyMarker, signature: null);
            try
            {
                Assert.False(outcome.Displayed);
                Assert.True(
                    outcome.SignatureInjected,
                    "the business accounts have a configured signature - Outlook must inject it natively");

                string html = RequireHtmlBody(outcome.EntryId, account);
                int bodyAt = RequireIndexOf(html, bodyMarker, "agent body");
                int anchorAt = RequireIndexOf(html, "_MailAutoSig", "signature region");

                // The signature's bookmark opens after the text, so the text is not in it, and the signature is real HTML
                // and not flattened text.
                Assert.True(bodyAt < anchorAt, $"agent body must precede the signature region (body@{bodyAt} sig@{anchorAt})");
                AssertBodyInsideWordSection(html, bodyAt);
                Assert.True(
                    html.IndexOf("class=MsoNormal", StringComparison.OrdinalIgnoreCase) >= 0,
                    "the injected signature must keep Outlook's own HTML markup");

                bool inspectorSeen = _fixture.VerifySession.GetOpenInspectors()
                    .Any(i => i.EntryId != null && string.Equals(i.EntryId, outcome.EntryId, StringComparison.OrdinalIgnoreCase));
                Assert.False(inspectorSeen, "identity draft must never get an Inspector");

                // A signature with a picture, a company logo say, comes back from the draft tool as an attachment with
                // its real size, not with zero bytes. Not every configured signature has a picture.
                bool hasInlineImage = html.IndexOf("src=\"cid:", StringComparison.OrdinalIgnoreCase) >= 0;
                if (hasInlineImage)
                {
                    LiveSignatureTests.AssertInlineImageEchoedWithRealBytes(
                        outcome.Attachments, outcome.AttachmentsTotalBytes, html);
                }

                _output.WriteLine($"{account}/default: injected=true bodyBeforeSignatureRegion=true displayed=false "
                    + $"inlineImage={hasInlineImage} echoedBytes={outcome.AttachmentsTotalBytes?.ToString() ?? "-"}");
            }
            finally
            {
                CleanupDraft(account, outcome.EntryId);
            }

            AssertNoTaggedArtifactsRemain(account, new[] { 16, 3 });
        }
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void DerivedDrafts_CcBccAppend_SubjectOverrideKeepsThreading_ImportanceAndReceiptRoundTrip()
    {
        string hubStoreId = _fixture.GetStoreId(Hub);
        string seedSubject = _fixture.TaggedSubject("optseed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(
            Hub, seedSubject, "Seed for the draft options. " + Marker, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);
        ComDraftInfo seedInfo = RequireMailInfo(seed.EntryId, seed.StoreId ?? hubStoreId);
        Assert.False(string.IsNullOrEmpty(seedInfo.ConversationIndex), "seed must carry a ConversationIndex");

        // Where mail reaches the internet (the Exchange VM), these are the hub's own plus addresses.
        string ccAddress = LiveRecipientGuard.AddressFor("cc-" + Marker);
        string bccAddress = LiveRecipientGuard.AddressFor("bcc-" + Marker);
        string unresolvable = "not a valid address " + Marker;
        string overriddenSubject = _fixture.TaggedSubject("renamed");
        var draftIds = new List<string>();
        try
        {
            // Reply-all keeps its own recipients, Cc and Bcc are added, and the address that cannot be resolved is
            // reported, not dropped.
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "replyall_draft");
            DraftOutcome replyAll = Service.ReplyDraft(
                seed.EntryId, "Draft options " + Marker, replyAll: true, display: false, signature: null,
                cc: ccAddress + "; " + unresolvable, bcc: bccAddress,
                subject: null, importance: "high", requestReadReceipt: true);
            draftIds.Add(replyAll.EntryId);

            // The other two drafts are made here too: the test opens the product's drafts through its own session only
            // once the product has made all three. Opening one in between can make Outlook crash at the product's next
            // draft.
            DraftOutcome plain = Service.ReplyDraft(seed.EntryId, "Plain " + Marker, replyAll: false, display: false);
            draftIds.Add(plain.EntryId);
            DraftOutcome renamed = Service.ReplyDraft(
                seed.EntryId, "Renamed " + Marker, replyAll: false, display: false, signature: null,
                cc: null, bcc: null, subject: overriddenSubject);
            draftIds.Add(renamed.EntryId);

            ComDraftInfo info = RequireMailInfo(replyAll.EntryId, hubStoreId);
            Assert.Contains(info.Recipients, r => r.Kind == "to");
            Assert.Contains(info.Recipients, r => r.Kind == "cc"
                && r.Address != null && r.Address.IndexOf(ccAddress, StringComparison.OrdinalIgnoreCase) >= 0);
            Assert.Contains(info.Recipients, r => r.Kind == "bcc"
                && r.Address != null && r.Address.IndexOf(bccAddress, StringComparison.OrdinalIgnoreCase) >= 0);

            Assert.NotNull(replyAll.UnresolvedRecipients);
            Assert.Contains(unresolvable, replyAll.UnresolvedRecipients!);
            Assert.DoesNotContain(ccAddress, replyAll.UnresolvedRecipients!);

            // Importance and read receipt, as the saved draft has them.
            Assert.Equal("high", replyAll.Importance);
            Assert.True(replyAll.ReadReceiptRequested);
            Assert.Equal(2, info.Importance);
            Assert.True(info.ReadReceiptRequested);
            _output.WriteLine(
                $"reply-all: recipientKinds={string.Join("|", info.Recipients.Select(r => r.Kind))} "
                + $"unresolved={replyAll.UnresolvedRecipients!.Count} importance={info.Importance} receipt={info.ReadReceiptRequested}");

            // Without a subject of the caller's the reply is in the seed's conversation.
            ComDraftInfo plainInfo = RequireMailInfo(plain.EntryId, hubStoreId);
            Assert.Null(plain.ConversationTopicPreserved);
            Assert.StartsWith(seedInfo.ConversationIndex!, plainInfo.ConversationIndex!, StringComparison.OrdinalIgnoreCase);
            Assert.Equal(seedInfo.ConversationTopic, plainInfo.ConversationTopic);

            // A subject of the caller's replaces the subject and keeps the conversation. Outlook makes a new conversation
            // index when Subject is set; OutlookAI puts back the one that Reply() made, and the source's topic, through
            // the PropertyAccessor.
            ComDraftInfo renamedInfo = RequireMailInfo(renamed.EntryId, hubStoreId);
            Assert.Equal(overriddenSubject, renamedInfo.Subject);
            Assert.True(renamed.ConversationTopicPreserved, "the subject override must preserve the conversation grouping");
            Assert.Equal(seedInfo.ConversationTopic, renamedInfo.ConversationTopic);

            Assert.StartsWith(seedInfo.ConversationIndex!, renamedInfo.ConversationIndex!, StringComparison.OrdinalIgnoreCase);
            Assert.True(
                renamedInfo.ConversationIndex!.Length > seedInfo.ConversationIndex!.Length,
                "the renamed draft's ConversationIndex must still be a CHILD of the source's");

            // Printed for the reader of a failure of AssertRenamedConversationId below: ids and index lengths, no
            // content.
            _output.WriteLine(
                $"conversation ids: seed={seedInfo.ConversationId ?? "-"} plain={plainInfo.ConversationId ?? "-"} "
                + $"renamed={renamedInfo.ConversationId ?? "-"} (index len seed={seedInfo.ConversationIndex!.Length} "
                + $"plain={plainInfo.ConversationIndex?.Length.ToString(System.Globalization.CultureInfo.InvariantCulture) ?? "-"} "
                + $"renamed={renamedInfo.ConversationIndex!.Length})");

            // Which of MS-OXOMSG's two ways made each id: the GUID in the index header (bytes 6 to 21), or a hash of the
            // topic.
            _output.WriteLine(
                $"conversation id from index GUID: seed={IdIsIndexGuid(seedInfo)} plain={IdIsIndexGuid(plainInfo)} renamed={IdIsIndexGuid(renamedInfo)}; "
                + $"index headers seed={IndexHeader(seedInfo)} plain={IndexHeader(plainInfo)} renamed={IndexHeader(renamedInfo)}");

            // Which text the renamed reply's id is an MD5 hash of: each candidate in UTF-16LE and UTF-8, as written and
            // in capitals. Only the label of the one that matched is printed.
            _output.WriteLine(
                "renamed id is a hash of: "
                + ConversationIdHashes.Describe(
                    renamedInfo.ConversationId,
                    ("newSubject", overriddenSubject),
                    ("renamedSubjectAsStored", renamedInfo.Subject),
                    ("keptTopic", renamedInfo.ConversationTopic),
                    ("seedTopic", seedInfo.ConversationTopic))
                + "; seed id is a hash of: "
                + ConversationIdHashes.Describe(seedInfo.ConversationId, ("seedTopic", seedInfo.ConversationTopic)));

            string idPromise = AssertRenamedConversationId(seedInfo, renamedInfo);
            _output.WriteLine(
                $"renamed reply: subjectOverridden=true topicPreserved=true indexExtends=true "
                + $"(len {seedInfo.ConversationIndex!.Length} -> {renamedInfo.ConversationIndex!.Length}) {idPromise}");
        }
        finally
        {
            foreach (string id in draftIds)
            {
                CleanupDraft(Hub, id);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    [Fact]
    [Trait("Requires", "MailAccount")]
    [Trait("Requires", "MultipleStores")]
    [Trait("Requires", "Transport")]
    public void ForwardDraft_CcBccAppend_AndSubjectOverrideKeepsTheForwardedContent()
    {
        string hubStoreId = _fixture.GetStoreId(Hub);
        string quoteToken = "FWDQ" + Marker;
        string seedSubject = _fixture.TaggedSubject("fwdseed");
        DateTime sentUtc = LiveOutlookTestMailer.SendSelfMail(
            Hub, seedSubject, "Forward seed.\r\nToken " + quoteToken, attachmentPath: null);
        ComMailBrief seed = WaitForInboxArrival(seedSubject, sentUtc);
        ComDraftInfo seedInfo = RequireMailInfo(seed.EntryId, seed.StoreId ?? hubStoreId);

        string agentText = "Forward body " + Marker;
        string overriddenSubject = _fixture.TaggedSubject("fwd-renamed");
        string? draftId = null;
        try
        {
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "forward_draft");
            DraftOutcome forward = Service.ForwardDraft(
                seed.EntryId, agentText, Hub, display: false, signature: null,
                cc: LiveRecipientGuard.AddressFor("fwdcc-" + Marker), bcc: LiveRecipientGuard.AddressFor("fwdbcc-" + Marker),
                subject: overriddenSubject, importance: "low", requestReadReceipt: null);
            draftId = forward.EntryId;

            // The product's read comes first, as its last call on the forward: the test opens the draft through its own
            // session only after it. A second open between OutlookAI's calls can make Outlook crash.
            ReadOutcome read = Service.Read(forward.EntryId, maxBodyChars: 100000);

            ComDraftInfo info = RequireMailInfo(forward.EntryId, hubStoreId);
            Assert.Equal(overriddenSubject, info.Subject);
            Assert.Contains(info.Recipients, r => r.Kind == "cc");
            Assert.Contains(info.Recipients, r => r.Kind == "bcc");
            Assert.Equal("low", forward.Importance);
            Assert.Equal(0, info.Importance);
            Assert.Null(forward.ReadReceiptRequested);

            // The conversation and the forwarded content survive the new subject.
            Assert.True(forward.ConversationTopicPreserved, "forward subject override must preserve grouping");
            Assert.Equal(seedInfo.ConversationTopic, info.ConversationTopic);
            Assert.StartsWith(seedInfo.ConversationIndex!, info.ConversationIndex!, StringComparison.OrdinalIgnoreCase);

            // Which of the two ways made the conversation id, by label only.
            _output.WriteLine(
                $"forward: conversation id from index GUID: seed={IdIsIndexGuid(seedInfo)} forward={IdIsIndexGuid(info)}; forward id is a hash of: "
                + ConversationIdHashes.Describe(
                    info.ConversationId,
                    ("newSubject", overriddenSubject),
                    ("keptTopic", info.ConversationTopic)));
            string idPromise = AssertRenamedConversationId(seedInfo, info);

            int agentAt = read.Body.IndexOf(agentText, StringComparison.Ordinal);
            int quoteAt = read.Body.IndexOf(quoteToken, StringComparison.Ordinal);
            Assert.True(agentAt >= 0, "agent text must be present");
            Assert.True(quoteAt > agentAt, $"forwarded content must stay BELOW the agent text (agent@{agentAt} quote@{quoteAt})");
            _output.WriteLine($"forward: subjectOverridden=true topicPreserved=true {idPromise} agent@{agentAt} quote@{quoteAt}");
        }
        finally
        {
            if (draftId != null)
            {
                CleanupDraft(Hub, draftId);
            }

            LiveOutlookTestMailer.DeleteTaggedArtifactsUntilStableZero(Hub, Marker);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    /// <summary>
    /// A name as an address book writes it, with a comma in it, is one recipient with the address behind it, and never a recipient
    /// for each half of the name. Outlook's own answer is read off the saved draft, and the name it shows is printed: the test made it.
    /// </summary>
    [Theory]
    [InlineData("Jansen, Piet <{0}>")]
    [InlineData("\"Jansen, Piet\" <{0}>")]
    [Trait("Requires", "MailAccount")]
    public void NewDraft_ANameWithAComma_IsOneRecipientWithItsAddress(string written)
    {
        if (LiveRecipientGuard.Current != null)
        {
            _output.WriteLine("NOT RUN: where mail reaches the internet, the guard of the recipients cuts a list at every comma and refuses half a name.");
            return;
        }

        string address = LiveRecipientGuard.AddressFor("comma-" + Marker);
        DraftOutcome outcome = Service.NewDraft(
            LiveStoreWriteGuard.Writable(Hub, StoreWriteKind.Draft, "new_draft"), string.Format(System.Globalization.CultureInfo.InvariantCulture, written, address),
            cc: null, _fixture.TaggedSubject("comma"), "One recipient. " + Marker, display: false, signature: "none");
        try
        {
            OutlookAI.Core.AddIn.ComRecipientInfo recipient = Assert.Single(RequireMailInfo(outcome.EntryId, _fixture.GetStoreId(Hub)).Recipients);
            _output.WriteLine($"written {written}: kind={recipient.Kind} name={recipient.Name} addressRight={recipient.Address == address} unresolved={outcome.UnresolvedRecipients?.Count ?? 0}");
            Assert.Equal("to", recipient.Kind);
            Assert.Equal(address, recipient.Address);
            Assert.Null(outcome.UnresolvedRecipients);
        }
        finally
        {
            CleanupDraft(Hub, outcome.EntryId);
        }

        AssertNoTaggedArtifactsRemain(Hub, folderIds: null);
    }

    // ------------------------------------------------------------------ helpers

    private DraftOutcome CreateNewDraft(string account, string label, string bodyMarker, string? signature)
    {
        return Service.NewDraft(
            LiveStoreWriteGuard.Writable(account, StoreWriteKind.Draft, "new_draft"),
            account,
            cc: null,
            _fixture.TaggedSubject(label),
            bodyMarker + " first line.\r\nSecond line.",
            display: false,
            signature: signature);
    }

    private void AssertBodyAboveIntactSignature(string html, string bodyMarker, string signatureMarker, string label) =>
        LiveDraftChecks.AssertBodyAboveIntactSignature(html, bodyMarker, signatureMarker, label, _output.WriteLine);

    private string RequireHtmlBody(string entryId, string store) =>
        LiveDraftChecks.RequireHtmlBody(_fixture.VerifySession, entryId, _fixture.GetStoreId(store));

    private void AssertNoTaggedArtifactsRemain(string store, int[]? folderIds) =>
        LiveDraftCleanup.AssertNoTaggedArtifactsRemain(store, Marker, _output, folderIds);

    private ComMailBrief WaitForInboxArrival(string seedSubject, DateTime sentUtc)
    {
        return LiveInboxArrival.WaitFor(_fixture.VerifySession, Hub, seedSubject, sentUtc);
    }

    /// <summary>
    /// What a reply or a forward with a subject of the caller's promises about its conversation id. In a local data file
    /// Outlook makes that id from the topic, an MD5 hash of the topic in capitals in UTF-16LE, where the original and a
    /// plain reply carry the GUID of their conversation index, and it refuses a write to the id. The draft keeps the
    /// topic and the index, as the callers assert, so there the id is that of the kept topic and not the original's. On
    /// Exchange it is the original's id. A store whose type cannot be read is held to what Exchange promises, which is
    /// stricter.
    /// </summary>
    private string AssertRenamedConversationId(ComDraftInfo seedInfo, ComDraftInfo renamedInfo)
    {
        if (IsExchangeStore(Hub))
        {
            Assert.Equal(seedInfo.ConversationId, renamedInfo.ConversationId);
            return "conversationIdSame=true";
        }

        Assert.False(string.IsNullOrEmpty(renamedInfo.ConversationTopic), "the renamed draft must carry its kept topic");
        Assert.Equal(
            ConversationIdHashes.Md5Hex(renamedInfo.ConversationTopic!, "utf16-upper"),
            renamedInfo.ConversationId,
            ignoreCase: true);
        return "conversationId=keptTopicHash (non-Exchange store)";
    }

    /// <summary>True when the named store is an Exchange store (ExchangeStoreType other than olNotExchange); an unreadable type counts as Exchange.</summary>
    private bool IsExchangeStore(string storeDisplayName)
    {
        ComStoreDetail? detail = _fixture.VerifySession.GetStoreDetails()
            .FirstOrDefault(s => string.Equals(s.DisplayName, storeDisplayName, StringComparison.OrdinalIgnoreCase));
        return detail?.ExchangeStoreType is not int type || OutlookAI.Core.Com.SpecialFolders.IsExchangeStore(type);
    }

    private ComDraftInfo RequireMailInfo(string entryId, string? storeId) =>
        LiveDraftChecks.RequireMailInfo(_fixture.VerifySession, entryId, storeId);

    /// <summary>
    /// The 22-byte header of a ConversationIndex as hex (a reserved byte, FILETIME bytes, a GUID), or "-": an id, never
    /// content. For the output only.
    /// </summary>
    private static string IndexHeader(ComDraftInfo info)
    {
        string? index = info.ConversationIndex;
        return index != null && index.Length >= 44 ? index.Substring(0, 44) : "-";
    }

    /// <summary>
    /// Whether the ConversationId is the GUID in the index header (bytes 6 to 21), as MS-OXOMSG makes it when
    /// PR_CONVERSATION_INDEX_TRACKING is set, and not a hash of the topic. "?" when either is missing. For the output
    /// only.
    /// </summary>
    private static string IdIsIndexGuid(ComDraftInfo info)
    {
        string? index = info.ConversationIndex;
        string? id = info.ConversationId;
        if (index == null || index.Length < 44 || string.IsNullOrEmpty(id))
        {
            return "?";
        }

        return string.Equals(index.Substring(12, 32), id, StringComparison.OrdinalIgnoreCase) ? "yes" : "no";
    }

    private void CleanupDraft(string store, string entryId) => LiveDraftCleanup.DeleteDraft(store, Marker, entryId);
}
