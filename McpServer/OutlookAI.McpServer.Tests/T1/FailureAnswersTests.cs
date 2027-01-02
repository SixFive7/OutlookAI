// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;
using System.Text.Json;
using ModelContextProtocol.Protocol;
using OutlookAI.ComHost.Client;
using OutlookAI.ComHost.Host;
using OutlookAI.ComHost.Protocol;
using OutlookAI.ComHost.Supervision;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Com;
using OutlookAI.Core.SearchCheck;
using OutlookAI.Core.Services;
using OutlookAI.Core.Services.SearchFixes;
using OutlookAI.McpServer.Tools;
using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The whole answer a tool gives for each kind of failure, letter by letter: an AI has nothing but this text to decide whether it may
/// repeat the call, what became of the mail and what to tell the user. The texts stand here in full and not as names of constants, so
/// that a changed word fails here and is a choice.
/// </summary>
public sealed class FailureAnswersTests
{
    private const string Read = nameof(IOutlookSession.TryReadItem);
    private const string Move = nameof(IOutlookSession.TryMoveItemToFolder);
    private const string NewDraft = nameof(IOutlookSession.TryCreateNewDraft);

    /// <summary>The own kinds of failure that no tool answers with, each with who catches it before.</summary>
    private static readonly Dictionary<string, string> NeverLeave = new(StringComparer.Ordinal)
    {
        ["ComHostProtocolException"] = "The supervisor and the host's loop: a pipe out of step ends the host.",
        ["DraftWriteException"] = "OneUndoStep and the session, which say what of the draft was written.",
        ["MapiCallException"] = "The reader that made the MAPI call, which goes on without that answer.",
        ["TooMuchTextException"] = "OfficeText, which says that the file is too long.",
    };

    private static readonly Dictionary<string, Case> Cases = new(StringComparer.Ordinal)
    {
        ["cancelled before Outlook was asked anything"] = new(
            () => new OperationCanceledException("The operation was canceled."), null,
            """{"error":{"type":"Cancelled","message":"The operation was canceled.","advice":"The operation was cancelled before it completed. Retry; if it repeats, check outlook_health."}}"""),
        ["cancelled during a read"] = new(
            () => new OperationCanceledException("The operation was canceled."), Read,
            """{"error":{"type":"Cancelled","outcome":"unchanged","message":"The operation was canceled.","advice":"The operation was cancelled before it completed. Retry; if it repeats, check outlook_health."}}"""),
        ["cancelled during a change"] = new(
            () => new OperationCanceledException("The operation was canceled."), Move,
            """{"error":{"type":"Cancelled","outcome":"unknown","message":"The operation was canceled.","advice":"'TryMoveItemToFolder' CHANGES something and it did not answer, so whether it took effect is UNKNOWN. Do NOT simply retry: read the item or search for it first and decide from what you find."}}"""),

        ["Outlook is starting"] = new(
            () => new ComHostStartingException(5, "its first window is not there yet"), null,
            """{"error":{"type":"OutlookStarting","outcome":"unchanged","message":"Outlook is starting up (its first window is not there yet).","advice":"This call waited for Outlook to finish starting, and it did not. That has to happen first: ask the user to look at Outlook for a window that waits for an answer. outlook_health says what the start waits for."}}"""),
        ["Outlook hangs"] = new(
            () => new OutlookNotRespondingException("The report.", OutlookStartPolicy.NotRespondingRetryAfterSeconds), null,
            """{"error":{"type":"OutlookUnresponsive","outcome":"unchanged","message":"The report.","advice":"TELL THE USER what the message says: what is stuck and why, the process ID, how to end it and what ending it risks. Let the user decide; end the process yourself only if the user asks you to. OutlookAI never ends Outlook itself. outlook_health shows the details. If it happens again, the start log named in the message is what a report to OutlookAI's developers needs."}}""",
            Crosses: true),
        ["Outlook did not answer three calls"] = new(
            () => new ComHostUnresponsiveException(3, 20), null,
            """{"error":{"type":"OutlookUnresponsive","outcome":"unchanged","message":"Outlook did not answer 3 call(s) in a row, so a call that needs it is refused at once instead of waiting. That ends by itself as soon as Outlook answers again.","advice":"TELL THE USER that Outlook is not responding and that restarting it would help: that is for them to decide. Outlook is looked at again by itself, so the same call can go through later. outlook_health shows the state.","retryAfterSeconds":20}}"""),
        ["Outlook is busy with an earlier call"] = new(
            () => new OutlookBusyException(Read, Move, 250_000), null,
            """{"error":{"type":"OutlookBusy","outcome":"unchanged","message":"'TryReadItem' got no answer within its 250 s, because OutlookAI asks Outlook one thing at a time and an earlier request, 'TryMoveItemToFolder', was still running. That request goes on, and nothing was changed by this one.","advice":"Nothing was changed. This call waited for its turn behind earlier calls of this server, and those have to finish first. outlook_health says which one Outlook is working on."}}"""),

        ["a read over its time"] = new(
            () => new ComHostTimeoutException(Read, 60_000), Read,
            """{"error":{"type":"Timeout","outcome":"unchanged","message":"Outlook did not answer 'TryReadItem' within 60 s.","advice":"'TryReadItem' only READS, so nothing was changed by it. Outlook may be busy, showing a dialog, or not responding: outlook_health says which. The next call starts afresh."}}"""),
        ["a change over its time"] = new(
            () => new ComHostTimeoutException(Move, 60_000), Move,
            """{"error":{"type":"Timeout","outcome":"unknown","message":"Outlook did not answer 'TryMoveItemToFolder' within 60 s.","advice":"'TryMoveItemToFolder' CHANGES something and it did not answer, so whether it took effect is UNKNOWN. Outlook may be busy, showing a dialog, or not responding: outlook_health says which. The next call starts afresh. Before repeating this call, look at the current state (read the item, or search for it)."}}"""),
        ["no COM host"] = new(
            () => new ComHostUnavailableException("The COM host did not start."), null,
            """{"error":{"type":"ComHostUnavailable","outcome":"unchanged","message":"The COM host did not start.","advice":"OutlookAI works with Outlook through a helper process (comHost), and that did not start or stopped. outlook_health says what happened to it."}}"""),
        ["a COM host that died over a change"] = new(
            () => new ComHostUnavailableException("The COM host died.", MutationOutcome.Unknown), Move,
            """{"error":{"type":"ComHostUnavailable","outcome":"unknown","message":"The COM host died.","advice":"OutlookAI works with Outlook through a helper process (comHost), and that did not start or stopped. outlook_health says what happened to it."}}"""),
        ["the answer of a read was too large"] = new(
            () => new ComHostResponseTooLargeException("The answer is too large.", Read), Read,
            """{"error":{"type":"ResponseTooLarge","outcome":"unchanged","message":"The answer is too large.","advice":"'TryReadItem' only READS: it succeeded, nothing was changed, and only the answer was lost. The SAME call will be refused again: ask for less, such as a shorter time, one folder or store, or a smaller limit."}}"""),
        ["the answer of a change was too large"] = new(
            () => new ComHostResponseTooLargeException("The answer is too large.", Move), Move,
            """{"error":{"type":"ResponseTooLarge","outcome":"applied","message":"The answer is too large.","advice":"'TryMoveItemToFolder' CHANGES something: the work SUCCEEDED and its effect STANDS - only the answer was lost, so do NOT repeat it. Read the item back to see the result instead of repeating the call."}}"""),

        ["a search that could miss a mail"] = new(
            () => new SearchRefusedException(
                new SearchRefusal
                {
                    Reason = "mail_missing",
                    Store = "Mailbox",
                    StoreId = "s1",
                    InOutlook = 12,
                    InIndex = 10,
                    Repair = new SearchFixOffer(SearchFixNames.MoveUnreadableMail, folderId: "f1"),
                    LeaveOut = new SearchFixOffer(SearchFixNames.LeaveMailboxOut, storeId: "s1", otherFixRefused: true),
                },
                "Two mails are missing."), null,
            """{"error":{"type":"SearchRefused","reason":"mail_missing","outcome":"unchanged","message":"Two mails are missing."},"refused":{"reason":"mail_missing","store":"Mailbox","storeId":"s1","inOutlook":12,"inIndex":10,"repair":{"tool":"fix_search","arguments":{"fix":"move_unreadable_mail","folder_id":"f1"},"needsUsersYes":true},"leaveOut":{"tool":"fix_search","arguments":{"fix":"leave_mailbox_out","store_id":"s1","other_fix_refused":true},"needsUsersYes":true}}}"""),
        ["a repair that does not fit"] = new(
            () => new SearchFixRefusedException("nothing_wrong", "Nothing is missing."), Read,
            """{"error":{"type":"FixRefused","reason":"nothing_wrong","outcome":"unchanged","message":"Nothing is missing."}}"""),
        ["a repair with another in its place"] = new(
            () => new SearchFixRefusedException("other_fix_first", "Another repair fits.", new SearchFixOffer(SearchFixNames.RestartWindowsSearch)), Read,
            """{"error":{"type":"FixRefused","reason":"other_fix_first","outcome":"unchanged","message":"Another repair fits."},"instead":{"tool":"fix_search","arguments":{"fix":"restart_windows_search"},"needsUsersYes":true}}"""),

        ["a send refused"] = new(
            () => new SendRefusedException("draft_changed", "The draft has changed."), Read,
            """{"error":{"type":"SendRefused","reason":"draft_changed","outcome":"unchanged","message":"The draft has changed.","advice":"Nothing was sent. The message says why and what to do next."}}""",
            Crosses: true),
        ["a draft refused before anything was written"] = new(
            () => new DraftRefusedException("already_sent", "The mail was sent."), Move,
            """{"error":{"type":"DraftRefused","reason":"already_sent","outcome":"unchanged","message":"The mail was sent.","advice":"Nothing was changed or deleted. Check the draft with read, or create a new draft instead."}}""",
            Crosses: true),
        ["a draft that failed half way"] = new(
            () => new DraftRefusedException("com_failure", "Outlook failed."), Move,
            """{"error":{"type":"DraftRefused","reason":"com_failure","outcome":"unknown","message":"Outlook failed.","advice":"WHETHER THE DRAFT WAS CHANGED IS UNKNOWN - this failure comes from inside the sequence, not from a precondition, so read the draft before deciding what to do next. The message says which remedy fits."}}""",
            Crosses: true),
        ["a draft that is not as asked"] = new(
            () => new DraftRefusedException("draft_not_as_asked", "The subject differs."), Move,
            """{"error":{"type":"DraftRefused","reason":"draft_not_as_asked","outcome":"applied","message":"The subject differs.","advice":"The draft WAS changed, and it is not what was asked. The message says which parts differ and what to do."}}""",
            Crosses: true),
        ["a call held back once"] = new(
            () => new HeldBackException("nothing was made, because of this.", "abc123"), null,
            """{"error":{"type":"HeldBack","outcome":"unchanged","message":"Held back once, and the call is valid: nothing was made, because of this. If you meant it, send the same call again with this code in 'held_back_code', and it will go through: abc123"}}"""),
        ["a failure that says what became of the mail"] = new(
            () => new OperationOutcomeException(MutationOutcome.Applied, "The mail was moved, and the log was not written."), Move,
            """{"error":{"type":"OperationFailed","outcome":"applied","message":"The mail was moved, and the log was not written."}}"""),
        ["a signature half written"] = new(
            () => new SignatureChangeException(MutationOutcome.Unknown, "One of two files was written.", new ManageSignatureOutcome(), new IOException("full")), null,
            """{"error":{"type":"OperationFailed","outcome":"unknown","message":"One of two files was written."}}"""),
        ["a folder outside the download folder"] = new(
            () => new AttachmentFolderRefusedException("That folder is not inside the download folder."), null,
            """{"error":{"type":"SaveFolderRefused","outcome":"unchanged","message":"That folder is not inside the download folder.","advice":"Nothing was written. Leave target_dir out, or name a folder inside the download folder. To use the file elsewhere, save it there and copy it with your own file tools, under their own permission rules."}}"""),
        ["a signature that may not be used"] = new(
            () => new SignatureRefusedException("managed_in_mailbox", "The mailbox keeps the signatures."), Read,
            """{"error":{"type":"SignatureRefused","reason":"managed_in_mailbox","outcome":"unchanged","message":"The mailbox keeps the signatures.","advice":"Nothing was written or created. The message says why and what is allowed instead; list_signatures shows the policy, the roaming state and which signatures each account can use."}}"""),

        ["setup keeps Outlook closed"] = new(
            () => OutlookUnavailableException.ForSetup(), null,
            """{"error":{"type":"OutlookUnavailable","outcome":"unchanged","message":"OutlookAI is being updated and Outlook is closed, so OutlookAI does not start Outlook now. This passes by itself. Try again when setup has finished.","advice":"Nothing is wrong, and this call did not reach Outlook. Retry after setup has finished. outlook_health works meanwhile; search does not, because it compares the index with Outlook.","retryAfterSeconds":30}}""",
            Crosses: true),
        ["others are connecting to Outlook"] = new(
            () => OutlookUnavailableException.ForThisOnce("Others connect."), null,
            """{"error":{"type":"OutlookUnavailable","outcome":"unchanged","message":"Others connect.","advice":"This call did not reach Outlook. Ask again. If the answer is the same: The user looks at Outlook: a window there that waits for an answer holds everything up until it gets one. OutlookAI cannot reach Outlook when only one of the two, Outlook or the AI app, was started as administrator: the user closes that one and starts it the normal way. If Outlook is closed: Start Outlook, then ask again. outlook_health works meanwhile; search does not, because it compares the index with Outlook.","retryAfterSeconds":30}}""",
            Crosses: true),
        ["Outlook may not be started"] = new(
            () => new OutlookUnavailableException("Outlook is closed."), null,
            """{"error":{"type":"OutlookUnavailable","outcome":"unchanged","message":"Outlook is closed.","advice":"This call did not reach Outlook. Start Outlook, then ask again. outlook_health works meanwhile; search does not, because it compares the index with Outlook."}}""",
            Crosses: true),
        ["Windows did not connect to Outlook"] = new(
            () => OutlookUnavailableException.NotConnected(new COMException("The RPC server is unavailable.", unchecked((int)0x800706BA))), null,
            """{"error":{"type":"OutlookUnavailable","outcome":"unchanged","message":"Windows did not connect OutlookAI to Outlook (COMException 0x800706BA).","advice":"This call did not reach Outlook. The user looks at Outlook: a window there that waits for an answer holds everything up until it gets one. OutlookAI cannot reach Outlook when only one of the two, Outlook or the AI app, was started as administrator: the user closes that one and starts it the normal way. If Outlook is closed: Start Outlook, then ask again. outlook_health works meanwhile; search does not, because it compares the index with Outlook."}}""",
            Crosses: true),

        ["an argument refused"] = new(
            () => new ArgumentException("limit must be 1 or more.", "maximum"), null,
            """{"error":{"type":"InvalidArgument","outcome":"unchanged","message":"limit must be 1 or more."}}""",
            Crosses: true),
        ["an argument refused after a change was asked"] = new(
            () => new ArgumentException("No such folder."), Move,
            """{"error":{"type":"InvalidArgument","outcome":"unknown","message":"No such folder."}}""",
            Crosses: true),
        ["an argument of this program's own code"] = new(
            () => new ArgumentNullException("maximum"), null,
            """{"error":{"type":"InvalidArgument","outcome":"unchanged","message":"Value cannot be null. (Parameter 'maximum')"}}""",
            Crosses: true),

        ["a COM failure of no known call"] = new(
            () => new COMException("Gone.", unchecked((int)0x80004005)), null,
            """{"error":{"type":"ComFailure","message":"COMException 0x80004005","advice":"Outlook refused, and whether anything was changed is not known: if this call changes something (a draft, a move, a send, a saved file), check the current state before repeating it. outlook_health says how Outlook is."}}""",
            Crosses: true),
        ["a COM failure of a read"] = new(
            () => new COMException("Gone.", unchecked((int)0x80004005)), Read,
            """{"error":{"type":"ComFailure","outcome":"unchanged","message":"COMException 0x80004005","advice":"'TryReadItem' only READS, so nothing was changed by it. Check outlook_health and retry."}}""",
            Crosses: true),
        ["a COM failure of a change"] = new(
            () => new COMException("Gone.", unchecked((int)0x80004005)), Move,
            """{"error":{"type":"ComFailure","outcome":"unknown","message":"COMException 0x80004005","advice":"'TryMoveItemToFolder' CHANGES something and it did not answer, so whether it took effect is UNKNOWN. Check outlook_health, then read the item or search for it and decide from what you find - do not simply repeat this call."}}""",
            Crosses: true),
        ["Outlook went away under a draft"] = new(
            () => new COMException("Gone.", unchecked((int)0x80010108)), NewDraft,
            """{"error":{"type":"ComFailure","outcome":"unknown","message":"Outlook went away (it crashed or was closed) while the draft was being made (COMException 0x80010108).","advice":"'TryCreateNewDraft' CHANGES something and it did not answer, so whether it took effect is UNKNOWN. Check outlook_health, then read the item or search for it and decide from what you find - do not simply repeat this call."}}""",
            Crosses: true),
        ["a session that was let go"] = new(
            () => new ObjectDisposedException("OutlookComSession"), Read,
            """{"error":{"type":"ComFailure","outcome":"unchanged","message":"ObjectDisposedException 0x80131622","advice":"'TryReadItem' only READS, so nothing was changed by it. Check outlook_health and retry."}}""",
            Crosses: true),
        ["a COM object that was let go"] = new(
            () => new InvalidComObjectException("Separated."), Read,
            """{"error":{"type":"ComFailure","outcome":"unchanged","message":"InvalidComObjectException 0x80131527","advice":"'TryReadItem' only READS, so nothing was changed by it. Check outlook_health and retry."}}""",
            Crosses: true),

        ["a failure of the COM host that this process does not know"] = new(
            () => new ComHostRemoteException("SomethingNewException", "It broke."), Move,
            """{"error":{"type":"SomethingNewException","outcome":"unknown","message":"It broke."}}"""),
        ["any other failure of no known call"] = new(
            () => new IOException("The disk is full."), null,
            """{"error":{"type":"IOException","message":"The disk is full."}}""",
            Crosses: true),
        ["any other failure of a read"] = new(
            () => new TimeoutException("Too long."), Read,
            """{"error":{"type":"TimeoutException","outcome":"unchanged","message":"Too long."}}""",
            Crosses: true),
        ["any other failure of a change"] = new(
            () => new InvalidOperationException("No such state."), Move,
            """{"error":{"type":"InvalidOperationException","outcome":"unknown","message":"No such state."}}""",
            Crosses: true),
    };

    public static TheoryData<string> Every() => new(Cases.Keys);

    public static TheoryData<string> EveryOneOfTheComHost() => new(Cases.Where(c => c.Value.Crosses).Select(c => c.Key));

    [Theory]
    [MemberData(nameof(Every))]
    public async Task AFailure_IsAnsweredInTheseWords(string name)
    {
        Case one = Cases[name];
        await AnswersAs(one, one.Failure());
    }

    /// <summary>A failure inside the COM host crosses a pipe as text, and its answer is the same as when it had not.</summary>
    [Theory]
    [MemberData(nameof(EveryOneOfTheComHost))]
    public async Task AFailureInsideTheComHost_IsAnsweredInTheSameWords(string name)
    {
        Case one = Cases[name];
        ComHostError told = ComHostServer.FromException(1, one.Failure()).Error!;
        ComHostError read = JsonSerializer.Deserialize<ComHostError>(JsonSerializer.Serialize(told, ComHostProtocol.Json), ComHostProtocol.Json)!;

        await AnswersAs(one, ComHostErrorMapper.ToException(read, one.Operation));
    }

    /// <summary>A new kind of failure gets its answer here, or the name of who catches it.</summary>
    [Fact]
    public void EveryKindOfFailure_HasItsAnswerHere()
    {
        string[] own = new[] { typeof(SignatureRefusedException), typeof(MailService), typeof(ComHostErrorMapper), typeof(OutlookTools) }
            .SelectMany(t => t.Assembly.GetTypes())
            .Where(t => !t.IsAbstract && typeof(Exception).IsAssignableFrom(t))
            .Select(t => t.Name)
            .Order(StringComparer.Ordinal)
            .ToArray();
        string[] known = Cases.Values.Select(c => c.Failure().GetType())
            .Where(t => t.Assembly != typeof(Exception).Assembly)
            .Select(t => t.Name)
            .Distinct()
            .Concat(NeverLeave.Keys)
            .Order(StringComparer.Ordinal)
            .ToArray();

        Assert.Equal(own, known);
    }

    private static async Task AnswersAs(Case one, Exception failure)
    {
        CallToolResult result = await OutlookTools.GuardAsync<int>(CancellationToken.None, () =>
        {
            if (one.Operation != null)
            {
                ComHostRequestContext.NoteOperation(one.Operation);
            }

            throw failure;
        });

        Assert.True(result.IsError);
        Assert.Equal(one.Answer, Assert.IsType<TextContentBlock>(Assert.Single(result.Content)).Text);
        Assert.Equal(one.Answer, result.StructuredContent!.Value.GetRawText());
    }

    /// <summary>One failure.</summary>
    /// <param name="Failure">Makes it.</param>
    /// <param name="Operation">What the call had last asked of Outlook; null when nothing.</param>
    /// <param name="Answer">The whole answer.</param>
    /// <param name="Crosses">Whether the COM host raises it too, so that it crosses the pipe.</param>
    private sealed record Case(Func<Exception> Failure, string? Operation, string Answer, bool Crosses = false);
}
