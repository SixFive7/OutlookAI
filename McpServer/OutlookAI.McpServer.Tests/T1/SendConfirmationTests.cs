using OutlookAI.Core.Com;
using OutlookAI.Core.Services;
using OutlookAI.Core.AddIn;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// T1 for what lets `send` send (Q257): the confirm code a preview gives - a fingerprint of the
/// draft and its content, with no clock and nothing used up - the user's own words a one-call send
/// carries into the audit log, and the canonical content hash the code is bound to. Pure logic - no
/// COM, no Outlook. Until Q257 this class pinned a token store with a 120-second life.
/// </summary>
public sealed class SendConfirmationTests
{
    private const string DraftA = "00AA11BB22CC33DD44EE55FF66AA77BB88CC99DD00AA11BB";
    private const string DraftB = "FF00FF00FF00FF00FF00FF00FF00FF00FF00FF00FF00FF01";
    private const string HashA = "aaaa1111";
    private const string HashB = "bbbb2222";

    // ------------------------------------------------------------------ the confirm code (Q257)

    [Fact]
    public void TheCode_IsTheDraftsFingerprint_SameEveryTime_AndShapedAsAConfirmCode()
    {
        string first = UserApproval.CodeFor(DraftA, HashA);

        Assert.Matches("^confirm-[0-9a-f]{8}-[0-9a-f]{16}$", first);
        Assert.Equal(first, UserApproval.CodeFor(DraftA, HashA));
        Assert.Equal(first, UserApproval.CodeFor(" " + DraftA.ToLowerInvariant() + " ", HashA));
        Assert.NotEqual(first, UserApproval.CodeFor(DraftB, HashA));
        Assert.NotEqual(first, UserApproval.CodeFor(DraftA, HashB));
    }

    [Fact]
    public void TheCode_IsPinnedForOneDraft()
    {
        // Worked out outside OutlookAI: "confirm-", the first 8 hex of SHA-256("draft|" + the EntryID in
        // upper case), "-", and the first 16 hex of SHA-256("content|" + that EntryID + "|" + the content
        // hash). A code a preview gave must still fit after the server is updated or restarted, so the
        // recipe may not drift.
        Assert.Equal("confirm-2e451b45-6ec72730904916dd", UserApproval.CodeFor(DraftA, HashA));
    }

    [Fact]
    public void TheCode_FitsTheDraftItWasGivenFor_AsItIs_InAnyCase()
    {
        string code = UserApproval.CodeFor(DraftA, HashA);

        Assert.Equal(ApprovalCodeFit.Fits, UserApproval.Check(code, DraftA, HashA));
        Assert.Equal(ApprovalCodeFit.Fits, UserApproval.Check(" " + code.ToUpperInvariant() + " ", DraftA.ToLowerInvariant(), HashA));

        // No clock and nothing used up: it fits as often as it is checked, until the draft changes or is sent.
        Assert.Equal(ApprovalCodeFit.Fits, UserApproval.Check(code, DraftA, HashA));
    }

    /// <summary>Send and fix_search ask here whether a call may go ahead, so that the two never differ (question 260).</summary>
    [Theory]
    [InlineData("fits", null, "confirm_token", null)]
    [InlineData("changed", null, null, ApprovalCodeFit.Changed)]
    [InlineData("another", null, null, ApprovalCodeFit.NotForThis)]
    [InlineData(null, "do it", "user_direction", null)]
    [InlineData("fits", "do it", "confirm_token+user_direction", null)]
    [InlineData("changed", "do it", "user_direction", ApprovalCodeFit.Changed)]
    [InlineData("another", "do it", "user_direction", ApprovalCodeFit.NotForThis)]
    public void TheUsersWordsDecide_AndACodeAloneHasToFit(string? code, string? words, string? by, ApprovalCodeFit? misfit)
    {
        string? given = code switch
        {
            "fits" => UserApproval.CodeFor(DraftA, HashA),
            "changed" => UserApproval.CodeFor(DraftA, HashB),
            "another" => UserApproval.CodeFor(DraftB, HashA),
            _ => null,
        };

        UserApproval.Answer answer = UserApproval.Decide(given, words, DraftA, HashA);
        Assert.Equal((by, misfit), (answer.By, answer.CodeMisfit));
    }

    [Fact]
    public void TheCode_OfADraftThatChangedSince_IsToldApartFromAnotherDraftsCode()
    {
        string code = UserApproval.CodeFor(DraftA, HashA);

        Assert.Equal(ApprovalCodeFit.Changed, UserApproval.Check(code, DraftA, HashB));
        Assert.Equal(ApprovalCodeFit.NotForThis, UserApproval.Check(code, DraftB, HashA));
        Assert.Equal(ApprovalCodeFit.NotForThis, UserApproval.Check(code, DraftB, HashB));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("   ")]
    [InlineData("confirm-doesnotexist")]
    [InlineData("confirm-ffffffff-ffffffffffffffff")]
    [InlineData("confirm-0123456789abcdef0123456789abcdef")] // a random token as send gave until Q257
    [InlineData("yes")]
    public void AnythingElse_IsNotACodeForThisDraft(string? code)
    {
        Assert.Equal(ApprovalCodeFit.NotForThis, UserApproval.Check(code, DraftA, HashA));
    }

    [Fact]
    public void TheCode_NeedsADraftAndItsContent()
    {
        Assert.Throws<ArgumentException>(() => UserApproval.CodeFor(" ", HashA));
        Assert.Throws<ArgumentException>(() => UserApproval.CodeFor(DraftA, " "));
    }

    // ------------------------------------------------------------------ the user's own words (Q257)

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("  \r\n\t ")]
    [InlineData("\u0007\u200B")]
    public void BlankWords_AreNoDirection(string? words)
    {
        Assert.Null(UserApproval.NormaliseUserDirection(words));
    }

    [Fact]
    public void TheWords_AreKeptOnOneLine_AsTheUserWroteThem()
    {
        Assert.Equal(
            "Send it yourself when it is done, don't ask me.",
            UserApproval.NormaliseUserDirection("  Send it yourself when it is done, don't ask me.\r\n"));

        // A quote of several lines, as a model passes it on, becomes one line the audit log can hold.
        Assert.Equal(
            "\"Write to the supplier and send it. Do not ask me first.\" - the user, this morning",
            UserApproval.NormaliseUserDirection("\"Write to the supplier and send it.\r\nDo not ask me first.\"\n\t- the user, this morning"));

        // Words in another language stay as they are.
        Assert.Equal("Stuur hem zelf, vraag het me niet.", UserApproval.NormaliseUserDirection("Stuur hem zelf, vraag het me niet."));
    }

    [Fact]
    public void ControlAndInvisibleCharacters_AreLeftOut()
    {
        // Escape sequences, a bell, a zero-width space, a byte-order mark and a right-to-left override: none
        // is something the user wrote, and each could make the audit log show the words differently.
        Assert.Equal(
            "send it yourself",
            UserApproval.NormaliseUserDirection("\u001bsend\u0007 it\u200B \uFEFFyour\u202Eself"));
    }

    [Fact]
    public void LongWords_AreCut_AtTheCap_WithAMark()
    {
        string words = new string('a', UserApproval.UserDirectionMaxChars + 100);

        string kept = UserApproval.NormaliseUserDirection(words)!;

        Assert.Equal(UserApproval.UserDirectionMaxChars, kept.Length);
        Assert.EndsWith("...", kept, StringComparison.Ordinal);
        Assert.Equal(500, UserApproval.UserDirectionMaxChars);
    }

    [Fact]
    public void TheCut_NeverSplitsACharacterInTwo()
    {
        // A character outside the Basic Multilingual Plane is two UTF-16 units; cutting between them would
        // leave half a character in the log.
        string words = new string('a', UserApproval.UserDirectionMaxChars - 4) + "\U0001F600" + new string('b', 50);

        string kept = UserApproval.NormaliseUserDirection(words)!;

        Assert.True(kept.Length <= UserApproval.UserDirectionMaxChars);
        Assert.EndsWith("a...", kept, StringComparison.Ordinal);
        Assert.False(kept.Any(char.IsSurrogate), "The cut left half a character: " + kept);
    }

    // ------------------------------------------------------------------ content hash

    private static ComRecipientInfo To(string address) => new("to", "Name", address);

    [Fact]
    public void Hash_IsDeterministic_AndRecipientOrderInsensitive()
    {
        var r1 = new[] { To("a@example.com"), To("b@example.com") };
        var r2 = new[] { To("b@example.com"), To("a@example.com") };

        string h1 = SendContentHash.Compute("Subject", r1, "body", null, null, null);
        string h2 = SendContentHash.Compute("Subject", r2, "body", null, null, null);

        Assert.Equal(h1, h2);
        Assert.Equal(64, h1.Length);
        Assert.Matches("^[0-9a-f]{64}$", h1);
    }

    [Theory]
    [InlineData("Subject2", "body", null)] // subject change
    [InlineData("Subject", "body CHANGED", null)] // body change
    [InlineData("Subject", "body", "boss@example.com")] // on-behalf-of change
    public void Hash_ChangesWhenAnyBoundPartChanges(string subject, string body, string? onBehalfOf)
    {
        var recipients = new[] { To("a@example.com") };
        string baseline = SendContentHash.Compute("Subject", recipients, "body", null, null, null);

        string changed = SendContentHash.Compute(subject, recipients, body, onBehalfOf, null, null);

        Assert.NotEqual(baseline, changed);
    }

    [Fact]
    public void Hash_ChangesOnRecipientSetOrKindChange()
    {
        string baseline = SendContentHash.Compute("S", new[] { To("a@example.com") }, "b", null, null, null);

        string added = SendContentHash.Compute("S", new[] { To("a@example.com"), To("c@example.com") }, "b", null, null, null);
        string ccInstead = SendContentHash.Compute(
            "S", new[] { new ComRecipientInfo("cc", "Name", "a@example.com") }, "b", null, null, null);

        Assert.NotEqual(baseline, added);
        Assert.NotEqual(baseline, ccInstead);
    }

    [Fact]
    public void Hash_NormalizesLineEndings_AndCase_Robustly()
    {
        var recipients = new[] { To("A@Example.COM") };

        // CRLF vs LF for the SAME body must not flip the hash (COM read paths differ).
        string crlf = SendContentHash.Compute("S", recipients, "line1\r\nline2", null, null, null);
        string lf = SendContentHash.Compute("S", new[] { To("a@example.com") }, "line1\nline2", null, null, null);
        Assert.Equal(crlf, lf);

        // But an actual body difference does.
        Assert.NotEqual(crlf, SendContentHash.Compute("S", recipients, "line1\n\nline2", null, null, null));

        // On-behalf-of is trimmed + case-normalized (same both calls contract).
        Assert.Equal(
            SendContentHash.Compute("S", recipients, "b", " Boss@Example.com ", null, null),
            SendContentHash.Compute("S", recipients, "b", "boss@example.com", null, null));
    }

    [Fact]
    public void Hash_NullSafeOnSubjectAndBody()
    {
        string h = SendContentHash.Compute(null, Array.Empty<ComRecipientInfo>(), null, null, null, null);
        Assert.Equal(64, h.Length);
    }

    [Fact]
    public void Hash_IsLowercaseHex_PinnedForOneDraft()
    {
        // Pinned to values computed outside OutlookAI, not to the product's own code, so that folding its hex
        // writers together (the code-sharing refactor, Q154) cannot change their case unseen. The first is the
        // SHA-256 of the canonical text Compute builds for this draft - "subject=Quarterly figures\n",
        // "rcpt=to:a@example.com\n", "onbehalf=\n", "htmldigest=\n", "body=Line one\nLine two" - and the
        // second the SHA-256 of "<p>x</p>", both in lowercase hex.
        Assert.Equal(
            "ef02ca891e50c51174c6ca860e88b1b208feb79265202613a991b2eff4ea686c",
            SendContentHash.Compute("Quarterly figures", new[] { To("A@Example.com") }, "Line one\r\nLine two", null, null, null));
        Assert.Equal(
            "31d8e07ec305ac4e2515d1f0b1c8c603b3858044eb7d97807d6d0970838cb0be",
            SendContentHash.DigestHtml("<p>x</p>"));
    }

    // --------------------------------------------- D46/C3: the attachment + HTML interlock

    private static ComAttachmentInfo Att(int index, string name, long size) => new(index, name, size);

    [Fact]
    public void Hash_ChangesWhenAnAttachmentIsAdded_SoAGivenCodeNoLongerFits()
    {
        var recipients = new[] { To("a@example.com") };
        string withoutFile = SendContentHash.Compute("S", recipients, "b", null, null, null);

        string withFile = SendContentHash.Compute(
            "S", recipients, "b", null, new[] { Att(1, "offer.pdf", 1234) }, null);

        Assert.NotEqual(withoutFile, withFile);
    }

    [Fact]
    public void Hash_ChangesWhenAnAttachmentIsRemoved()
    {
        var recipients = new[] { To("a@example.com") };
        var both = new[] { Att(1, "a.pdf", 10), Att(2, "b.pdf", 20) };

        string withBoth = SendContentHash.Compute("S", recipients, "b", null, both, null);
        string withOne = SendContentHash.Compute("S", recipients, "b", null, new[] { Att(1, "a.pdf", 10) }, null);

        Assert.NotEqual(withBoth, withOne);
    }

    [Fact]
    public void Hash_ChangesWhenAnAttachmentKeepsItsNameButNotItsSize()
    {
        // The "swap the file, keep the name" attack: size is hashed as well as the name.
        var recipients = new[] { To("a@example.com") };

        string original = SendContentHash.Compute("S", recipients, "b", null, new[] { Att(1, "offer.pdf", 1000) }, null);
        string swapped = SendContentHash.Compute("S", recipients, "b", null, new[] { Att(1, "offer.pdf", 2000) }, null);

        Assert.NotEqual(original, swapped);
    }

    [Fact]
    public void Hash_IsAttachmentOrderInsensitive_AndNameCaseInsensitive()
    {
        // Outlook may enumerate the collection differently after a reopen - the hash must
        // depend on the SET, exactly like the recipient list, or a send would spuriously
        // refuse.
        var recipients = new[] { To("a@example.com") };
        string ab = SendContentHash.Compute(
            "S", recipients, "b", null, new[] { Att(1, "a.pdf", 10), Att(2, "B.pdf", 20) }, null);
        string ba = SendContentHash.Compute(
            "S", recipients, "b", null, new[] { Att(1, "b.pdf", 20), Att(2, "A.pdf", 10) }, null);

        Assert.Equal(ab, ba);
    }

    [Fact]
    public void Hash_TreatsNullAndEmptyAttachmentListsAsTheSame()
    {
        var recipients = new[] { To("a@example.com") };

        Assert.Equal(
            SendContentHash.Compute("S", recipients, "b", null, null, null),
            SendContentHash.Compute("S", recipients, "b", null, Array.Empty<ComAttachmentInfo>(), null));
    }

    [Fact]
    public void Hash_ChangesOnAMarkupOnlyEdit_ThatThePlainBodyCannotShow()
    {
        // WHY THIS EXISTS (D46/C3): Outlook derives MailItem.Body from HTMLBody, and that
        // derivation is lossy - retargeting a hyperlink while its visible label stays put
        // leaves the plain text byte-identical. Without the HTML digest a confirm
        // code would survive exactly that edit.
        var recipients = new[] { To("a@example.com") };
        const string PlainBody = "Click here to pay.";
        string honest = SendContentHash.DigestHtml("<p>Click <a href=\"https://bank.example/pay\">here</a> to pay.</p>")!;
        string swapped = SendContentHash.DigestHtml("<p>Click <a href=\"https://evil.example/pay\">here</a> to pay.</p>")!;

        Assert.NotEqual(honest, swapped);
        Assert.NotEqual(
            SendContentHash.Compute("S", recipients, PlainBody, null, null, honest),
            SendContentHash.Compute("S", recipients, PlainBody, null, null, swapped));
    }

    [Fact]
    public void DigestHtml_IsStableAndNullSafe()
    {
        Assert.Null(SendContentHash.DigestHtml(null));
        Assert.Null(SendContentHash.DigestHtml(string.Empty));

        string a = SendContentHash.DigestHtml("<p>x</p>")!;
        Assert.Equal(a, SendContentHash.DigestHtml("<p>x</p>"));
        Assert.Matches("^[0-9a-f]{64}$", a);
    }

    // ------------------------------------------------------------------ refusal type

    [Fact]
    public void SendRefusedException_CarriesReasonCode()
    {
        var ex = new SendRefusedException("draft_changed", "msg");
        Assert.Equal("draft_changed", ex.Reason);
        Assert.Equal("msg", ex.Message);
    }
}
