// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text;
using OutlookAI.Core.AddIn;
using OutlookAI.Core.Services;

namespace OutlookAI.McpServer.Tools;

/// <summary>
/// The user's own writing rules, which the first drafting call of a server process is refused with.
/// <para>
/// The user writes the rules their mail is to follow in OutlookAI's prompt settings (the "Always sent" section,
/// <see cref="PromptSection.Preamble"/>). The sidebar sends that text to the model on every writing request. An agent
/// that drives the MCP tools writes the body itself, and sees the rules only when this server gives them.
/// </para>
/// <para>
/// They cannot stand in the schema. The server's <c>instructions</c> and every <c>description</c> are compile-time
/// constants, which hold no text a user edits while the server runs, and the rules can run to pages where Claude Code
/// cuts a tool's <c>description</c> and the <c>instructions</c> at 2048 UTF-16 code units
/// (<c>DescriptionBudgetCiTests</c>).
/// </para>
/// <para>
/// So they go out in an error, which belongs to one call, has no limit of that kind and is understood as something to
/// act on: the MCP specification has a tool error carry what the model can correct itself by. The first drafting call
/// of a server process is refused with the rules and told to write again, and the next one goes through. It is the
/// second form of the answer that holds a valid call back once (<see cref="HeldBackException"/>): the same type and
/// opening, and an ending of its own without a code, because the second call has another body
/// (<see cref="HandedOutOnce"/>). That costs one refusal per session and one more each time the rules change, as what
/// counts is the text itself; nothing has to be started anew for an edit.
/// </para>
/// <para>
/// Public, so that T1 can drive it with rules of its own and not those in the registry of the PC it runs on.
/// </para>
/// </summary>
public sealed class WritingRulesGate
{
    /// <summary>
    /// The <c>error.reason</c> beside <see cref="HeldBackException.ErrorType"/>: what this answer was held back for,
    /// and so what tells it from the calls that go through when they are repeated as they were.
    /// </summary>
    public const string Reason = "writing_rules";

    /// <summary>What was not done, why, and what makes the next call go through.</summary>
    public const string Message =
        HeldBackException.Opening
        + "nothing was changed, because the user has writing rules, in writingRules below, that this mail has to "
        + "follow. Write the body again so that it follows them, then make the call again: it goes through. "
        + "This happens once per session, and again only when the user edits their rules.";

    /// <summary>
    /// What the rules are and how far they reach. They are written for the sidebar, which puts plain text into the Word
    /// editor behind a compose window, so one of their lines bans HTML tags. Without this an agent would read that line
    /// as a ban on <c>body_html</c>, which these tools take.
    /// </summary>
    public const string Clarification =
        "writingRules is the user's own prompt from OutlookAI's settings, word for word: what OutlookAI's sidebar in Outlook sends with "
        + "every mail it writes. It governs the BODY you write: its language, tone, structure and content. Pass over what is about the "
        + "sidebar itself: a draft, signature or thread \"below\", a \"Current Request\", and returning nothing but the text. A ban on "
        + "HTML tags or code fences there is about plain text: body_html stays allowed, and this tool takes "
        + "exactly one of body or body_html.";

    private readonly Func<string> _readRules;

    /// <summary>
    /// The rules text handed out last, by its hash. Calls that came in before it had gone out get it too: an agent
    /// can send three replies side by side, and has then written all three without the rules.
    /// </summary>
    private readonly HandedOutOnce _delivered = new();

    /// <param name="readRules">Reads the current rules text. Called on every gated tool call and not kept, as the store
    /// itself keeps nothing: the user can edit the text while the server runs.</param>
    public WritingRulesGate(Func<string> readRules)
    {
        ArgumentNullException.ThrowIfNull(readRules);
        _readRules = readRules;
    }

    /// <summary>
    /// The process-wide gate the drafting tools consult, reading the user's live overrides and
    /// the shipped defaults from the one store the add-in itself uses.
    /// </summary>
    public static WritingRulesGate Shared { get; } =
        new(() => PromptStore.GetSection(PromptSection.Preamble));

    /// <summary>
    /// Decides whether this call must be refused so the rules can be delivered, and records the delivery at the same
    /// time, so that the caller's next call goes through.
    /// </summary>
    /// <param name="composesBody">Whether this call gives body text. One that does not is never refused:
    /// <c>update_draft</c> may legitimately change only recipients, a subject or attachments, and the rules say nothing
    /// of those.</param>
    /// <param name="rules">The text to deliver, verbatim as the user wrote it. Empty when false is returned.</param>
    /// <returns>True when the caller must return the rejection instead of doing the work.</returns>
    public bool TryClaimDelivery(bool composesBody, out string rules)
    {
        rules = string.Empty;
        if (!composesBody)
        {
            return false;
        }

        string current;
        try
        {
            current = _readRules() ?? string.Empty;
        }
        catch (Exception)
        {
            // A rules source that does not answer must not cost the user their draft: without the rules a draft is
            // still made. PromptStore never throws; one a test gives can.
            return false;
        }

        if (string.IsNullOrWhiteSpace(current))
        {
            // The user has no rules, so there is nothing to refuse a call for.
            return false;
        }

        if (_delivered.BeforeThisCall(HashOf(current)))
        {
            return false;
        }

        rules = current;
        return true;
    }

    /// <summary>
    /// Identity of a rules text, for "was this delivered already?".
    /// <para>
    /// Line endings are made the same and the ends trimmed before hashing, by the same
    /// <see cref="PromptDefaults.Normalize"/> the store uses to decide whether an edit is a customisation. A text box
    /// gives CRLF where the source had LF, and often a line break at the end. Neither changes a word the model reads,
    /// so neither costs a second refusal.
    /// </para>
    /// </summary>
    private static string HashOf(string rules)
    {
        return Hex.Sha256Upper(Encoding.UTF8.GetBytes(PromptDefaults.Normalize(rules)));
    }
}
