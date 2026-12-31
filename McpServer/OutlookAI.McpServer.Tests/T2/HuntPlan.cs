// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The step of the typed-text tests a hunting run leaves out (the coordinator's direction of 2026-11-18, after the
/// variants): every crash the hunt caught struck in those tests, and none in the loops, which do less.
/// </summary>
public enum HuntAblation
{
    /// <summary>Nothing left out: the tests as they are.</summary>
    None,

    /// <summary>No new mail: only the reply and the forward are typed and made, never the new mail beside them.</summary>
    NewMail,

    /// <summary>No layout read: Word's paragraphs are never walked, in the typed window or in the product's drafts re-opened after.</summary>
    Layout,

    /// <summary>No signature: the product's second draft of each kind is made without the test signature, which is never made.</summary>
    Signature,

    /// <summary>One source mail: the tests of a leg share the first one's, where each sends itself its own.</summary>
    Source,
}

/// <summary>What makes a hunting variant's derived drafts (runbook section 4.15).</summary>
public enum HuntMaker
{
    /// <summary>The product's reply_draft and forward_draft, display off: its direct route in a windowed Outlook.</summary>
    Product,

    /// <summary>
    /// Reply() or Forward() by the object model, saved, re-opened by its EntryID, its editor read and edited and the
    /// inspector closed with olSave - the direct route without the "Message" form page the product added until 2026-12-28.
    /// The product adds none now either; it changes the open mail before the close, which this does not.
    /// </summary>
    NoFormPage,

    /// <summary>Reply() or Forward() on the source, and what it returned released unsaved: Outlook's creator alone.</summary>
    Bare,

    /// <summary>No draft at all: the step only moves the main window (<see cref="HuntPlan.CalendarStep"/>).</summary>
    None,
}

/// <summary>
/// One variant of the hunt for the crash of OUTLOOK.EXE in mso40uiwin32client.dll (runbook section 4.15; the
/// coordinator's direction of 2026-11-18, option (b)): what makes the derived drafts, whether Outlook has a window,
/// and which folder its main window shows. Read from the two variables the hunt's suite script sets
/// (<c>Invoke-LiveTierOnGuest.ps1 -HuntFirstChance -HuntVariant</c>); pure, so T1 pins every variant.
/// </summary>
public sealed class HuntPlan
{
    /// <summary>The variable the hunt's suite script names the variant in. Unset in every other run.</summary>
    public const string VariantVariable = "OUTLOOKAI_HUNT_VARIANT";

    /// <summary>The variable it gives the minutes of one leg - one dotnet test - in.</summary>
    public const string LegMinutesVariable = "OUTLOOKAI_HUNT_LEG_MINUTES";

    /// <summary>
    /// The variable that, set to 1, has every draft come after a compose window shown and closed: a reply or forward the
    /// object model made, opened in an inspector the product's own way (parked, activated, hidden), closed discarding.
    /// Set to "typed", the window is displayed on screen and typed into at Outlook's insertion point, as the typed-text
    /// tests do (<c>Display</c>, Word's <c>Selection.TypeText</c>), then closed discarding.
    /// </summary>
    public const string ShowEachVariable = "OUTLOOKAI_HUNT_SHOW_EACH";

    /// <summary>
    /// The variable that, set to 1, has each of the loop's drafts - the product's, or NoFormPage's - re-opened by its
    /// EntryID, promoted the product's own way (parked, activated, hidden) and closed discarding as soon as it is made:
    /// what the typed-text tests do to read every draft of the product's, and what no loop did before.
    /// </summary>
    public const string PromoteAfterVariable = "OUTLOOKAI_HUNT_PROMOTE_AFTER";

    /// <summary>
    /// The variable that, set to 1, has each of the loop's drafts - the product's, or NoFormPage's - and each draft the
    /// product's update_draft revised re-opened by its EntryID as soon as it is made, its editor read DIRECTLY with the
    /// inspector never activated and Word's layout walked, and the inspector closed discarding: the way the live tests have
    /// read every draft since 2026-11-20 (<c>Q149Editor.ReadLookOf</c>), never promoted. On 2026-12-15 Outlook crashed in a
    /// suite run that read the product's drafts that way and promoted nothing, as far as the run recorded (runbook 4.15).
    /// </summary>
    public const string ReadAfterVariable = "OUTLOOKAI_HUNT_READ_AFTER";

    /// <summary>
    /// The variable that, set to 1, has the loop name the leg's test signature (<c>TestSignature</c>, prefixed
    /// <c>OutlookAI-McpTest-</c>) on every one of the product's drafts - reply_draft, forward_draft, and AgentLoop's
    /// update_draft, which with the signature the draft already carries replaces that region - as an agent passes one.
    /// The suite run that crashed Outlook on 2026-12-15 crashed in the test of a reply and a forward with a signature
    /// (runbook 4.15); the hub has no default signature on the test guests, so without this the loop's drafts carry none.
    /// ColdStarts names it on each start's reply, its first draft, and its forward: a person's account
    /// usually has a default signature, which the product inserts through the same code (the coordinator's decision of
    /// 2026-12-16).
    /// </summary>
    public const string SignatureVariable = "OUTLOOKAI_HUNT_SIGNATURE";

    /// <summary>
    /// The variable that, set to 1 beside <see cref="SignatureVariable"/>, has AgentLoop's update_draft change only the
    /// draft's body and name no signature, so the reply and the forward carry the test signature and the update keeps the
    /// one the reply has - what update_draft's own description tells an agent to do ("Omit to keep the current
    /// signature"). Unset, the update names the signature too, and the product inserts it again (runbook 4.15: both
    /// crashes of 2026-12-15 with a signature struck at such an update).
    /// </summary>
    public const string UpdateBodyOnlyVariable = "OUTLOOKAI_HUNT_UPDATE_BODY_ONLY";

    /// <summary>
    /// The variable that, set to 1 beside <see cref="SignatureVariable"/>, makes the leg's test signature without its
    /// picture: the same text and name prefix, no 1x1 PNG and no <c>img</c>, so Word inserts no picture and the product
    /// embeds none (<c>ComposeDocument.EmbedLinkedPictures</c>).
    /// </summary>
    public const string SignatureWithoutPictureVariable = "OUTLOOKAI_HUNT_SIGNATURE_NO_PICTURE";

    /// <summary>
    /// The variable that, set to 1 beside <see cref="DisplayVariable"/> on AgentLoop, keeps the compose window the product
    /// opened on the cycle's reply open through the cycle's update_draft of that reply, and closes every window on the draft
    /// after the update: the tools' default flow, where an agent's update comes while the draft it just made is still on
    /// screen - update_draft's description expects "the draft is already open". Unset, the loop closes each window before
    /// its next call, as a person who closed it would; 4,267 calls that way crashed nothing (runbook 4.15).
    /// </summary>
    public const string KeepReplyOpenVariable = "OUTLOOKAI_HUNT_KEEP_REPLY_OPEN";

    /// <summary>
    /// The variable that, set to 1 beside <see cref="KeepReplyOpenVariable"/>, has the product make the cycle's reply with
    /// display off and then show it through its own open_in_outlook - the other way an agent puts a draft in front of the
    /// person: a window opened by the item's EntryID (<c>MailItem.Display</c>), by a call of its own - and keeps that window
    /// open through the cycle's update_draft, as <see cref="KeepReplyOpenVariable"/> keeps the one the reply displayed.
    /// The update and the forward keep display on.
    /// </summary>
    public const string OpenInOutlookVariable = "OUTLOOKAI_HUNT_OPEN_IN_OUTLOOK";

    /// <summary>
    /// The variable that, set to 1, has the window typed into before each draft (<see cref="ShowEachVariable"/> "typed")
    /// keep its Word document until after it is closed, and release it then - as the typed-text tests release theirs
    /// (<c>LiveQ149TypedTextTests.TypeIntoTheComposeWindow</c>), and as the product's own compose does
    /// (<c>ReviseHeldDocument</c>). Unset, the loop releases the document first and closes the window after it, as the
    /// product's promotion read does (<c>Q149Editor.ReadLookOf</c>).
    /// </summary>
    public const string ReleaseAfterCloseVariable = "OUTLOOKAI_HUNT_RELEASE_AFTER_CLOSE";

    /// <summary>
    /// The variable that, set to 1, has the product make each of its drafts with display on - the draft tools' default,
    /// which opens the draft in a compose window for the person to review - and the loop close that window, discarding
    /// nothing the product saved, as the person would, before the next draft.
    /// </summary>
    public const string DisplayVariable = "OUTLOOKAI_HUNT_DISPLAY";

    /// <summary>The variable the hunt's suite script names the typed-text tests' ablation in (<see cref="HuntAblation"/>). Unset in every other run.</summary>
    public const string AblateVariable = "OUTLOOKAI_HUNT_ABLATE";

    /// <summary>PersonTyping: how many of the product's drafts are made while one compose window stays open and typed into.</summary>
    public const int DraftsPerOpenWindow = 5;

    /// <summary>The longest leg: two hours, beyond any run's own time limit.</summary>
    public const int MostLegMinutes = 120;

    /// <summary>
    /// The step the runner's LegsOtherFolder puts before the typed-text tests in every round: the main window moved to
    /// the Calendar, and no draft - so the tests the crashes struck in run with no mail of the Inbox on screen.
    /// </summary>
    public const string CalendarStep = "CalendarOnly";

    /// <summary>How many failed drafts in a row end a leg whose Outlook is still running.</summary>
    public const int MostFailuresInARow = 5;

    /// <summary>
    /// ColdStarts: the product's drafts in each Outlook it starts - its first, through which the product loads Word in an
    /// Outlook with no window, and the one after it, a derived draft, where every loop's crash struck.
    /// </summary>
    public const int DraftsPerColdStart = 2;

    /// <summary>ColdStarts: the most Outlook starts one leg makes - about a hundred, the coordinator's measure of the exposure (2026-11-20).</summary>
    public const int MostColdStarts = 100;

    private HuntPlan(string variant, HuntMaker maker, bool windowless, bool showsCalendar, int legMinutes, bool showsEach, bool typesEach = false, bool keepsAWindowOpen = false, bool coldStarts = false, bool agentCycle = false)
    {
        AgentCycle = agentCycle;
        ColdStarts = coldStarts;
        TypesEach = typesEach;
        KeepsAWindowOpen = keepsAWindowOpen;
        Variant = variant;
        Maker = maker;
        Windowless = windowless;
        ShowsCalendar = showsCalendar;
        LegMinutes = legMinutes;
        ShowsEach = showsEach;
    }

    /// <summary>
    /// The variants this test runs, in the order the runner lists them; the runner's <c>-HuntVariant</c> takes these and
    /// its own default, Legs - the tests the crashes struck in, which are not this test's.
    /// </summary>
    public static IReadOnlyList<string> Variants { get; } = new[] { "ProductLoop", "OtherFolder", "NoWindow", "NoFormPage", "BareCreators", "PersonTyping", "ColdStarts", "AgentLoop" };

    public string Variant { get; }

    public HuntMaker Maker { get; }

    /// <summary>Whether the drafts are made in an Outlook that COM started, with no window: the windowed one is ended first.</summary>
    public bool Windowless { get; }

    /// <summary>
    /// ColdStarts: the one place the product loads Word itself - an Outlook with no window, through its first draft
    /// (<see cref="ComposeSurface.LoadWordUnseen"/>). Each cycle ends Outlook through the shared graceful stop, starts one with no window, and has the
    /// product make <see cref="DraftsPerColdStart"/> drafts in it, up to <see cref="MostColdStarts"/> starts a leg.
    /// </summary>
    public bool ColdStarts { get; }

    /// <summary>
    /// AgentLoop: the product's drafts the way an agent makes them, three steps a cycle - reply_draft of the source,
    /// update_draft of that reply (its body replaced), forward_draft of the source - in the runner's windowed Outlook,
    /// where the product takes its direct route for every one (Q208 B). The coordinator's direction of 2026-12-15, after
    /// a suite run crashed Outlook in the product's forward right after its reply, with nothing promoted (runbook 4.15).
    /// </summary>
    public bool AgentCycle { get; }

    /// <summary>The step of the agent's cycle a loop's attempt <paramref name="i"/> (from 1) takes: reply, update or forward.</summary>
    public static string AgentStep(int i)
    {
        if (i < 1)
        {
            throw new ArgumentOutOfRangeException(nameof(i));
        }

        return ((i - 1) % 3) switch
        {
            0 => "reply",
            1 => "update",
            _ => "forward",
        };
    }

    /// <summary>Whether the main window is moved to the Calendar before the first draft, so no mail of the Inbox is on screen.</summary>
    public bool ShowsCalendar { get; }

    public int LegMinutes { get; }

    /// <summary>
    /// Whether every draft comes after a compose window shown and closed (<see cref="ShowEachVariable"/>): what the
    /// typed-text tests, where every hunted crash struck, do before each of the product's drafts - and what the loops
    /// without it, which never crashed, do not.
    /// </summary>
    public bool ShowsEach { get; }

    /// <summary>Whether the window shown before each draft is displayed on screen and typed into, rather than promoted.</summary>
    public bool TypesEach { get; }

    /// <summary>
    /// PersonTyping: a compose window stays open on screen - a new mail or a reply, by turns - and a line is typed into it
    /// before each of the product's drafts, <see cref="DraftsPerOpenWindow"/> of them, before it is closed discarding: a
    /// person writing in Outlook while an agent drafts replies and forwards.
    /// </summary>
    public bool KeepsAWindowOpen { get; }

    /// <summary>Whether each of the loop's drafts - the product's, or NoFormPage's - is re-opened, promoted and closed as soon as it is made (<see cref="PromoteAfterVariable"/>).</summary>
    public bool PromotesAfter { get; private set; }

    /// <summary>This plan with <see cref="PromotesAfter"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with the reason otherwise, or for a maker that saves no draft (BareCreators).</summary>
    public HuntPlan? WithPromoteAfter(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                PromotesAfter = false;
                return this;
            case "1":
                if (Maker is not (HuntMaker.Product or HuntMaker.NoFormPage))
                {
                    why = PromoteAfterVariable + " re-opens the loop's drafts: " + Variant + " makes none";
                    return null;
                }

                if (ColdStarts)
                {
                    why = PromoteAfterVariable + " re-opens the loop's drafts: ColdStarts measures how the product loads Word, with nothing else around it";
                    return null;
                }

                PromotesAfter = true;
                return this;
            default:
                why = PromoteAfterVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether each of the loop's drafts is re-opened, read directly and closed as soon as it is made (<see cref="ReadAfterVariable"/>).</summary>
    public bool ReadsAfter { get; private set; }

    /// <summary>
    /// This plan with <see cref="ReadsAfter"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with the
    /// reason otherwise, for a maker that saves no draft, for ColdStarts, or beside <see cref="PromotesAfter"/> - one
    /// re-opening a draft, promoted or direct, not both.
    /// </summary>
    public HuntPlan? WithReadAfter(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                ReadsAfter = false;
                return this;
            case "1":
                if (Maker is not (HuntMaker.Product or HuntMaker.NoFormPage))
                {
                    why = ReadAfterVariable + " re-opens the loop's drafts: " + Variant + " makes none";
                    return null;
                }

                if (ColdStarts)
                {
                    why = ReadAfterVariable + " re-opens the loop's drafts: ColdStarts measures how the product loads Word, with nothing else around it";
                    return null;
                }

                if (PromotesAfter)
                {
                    why = ReadAfterVariable + " reads each draft directly and " + PromoteAfterVariable + " promotes it: give one";
                    return null;
                }

                ReadsAfter = true;
                return this;
            default:
                why = ReadAfterVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether every one of the product's drafts names the leg's test signature (<see cref="SignatureVariable"/>).</summary>
    public bool NamesSignature { get; private set; }

    /// <summary>
    /// This plan with <see cref="NamesSignature"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with
    /// the reason otherwise, for a maker that is not the product's - only its drafts take a signature. ColdStarts takes
    /// it: the signature goes through the product's own calls, and nothing of the test's comes between them.
    /// </summary>
    public HuntPlan? WithSignature(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                NamesSignature = false;
                return this;
            case "1":
                if (Maker != HuntMaker.Product)
                {
                    why = SignatureVariable + " names a signature on the product's drafts: " + Variant + " makes none";
                    return null;
                }

                NamesSignature = true;
                return this;
            default:
                why = SignatureVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether AgentLoop's update_draft changes only the body and names no signature (<see cref="UpdateBodyOnlyVariable"/>).</summary>
    public bool UpdatesBodyOnly { get; private set; }

    /// <summary>
    /// This plan with <see cref="UpdatesBodyOnly"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null
    /// with the reason otherwise, for a plan whose drafts carry no signature to leave out, or for a variant that makes no
    /// update - only AgentLoop does.
    /// </summary>
    public HuntPlan? WithUpdateBodyOnly(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                UpdatesBodyOnly = false;
                return this;
            case "1":
                if (!AgentCycle)
                {
                    why = UpdateBodyOnlyVariable + " leaves the signature out of AgentLoop's update_draft: " + Variant + " makes no update";
                    return null;
                }

                if (!NamesSignature)
                {
                    why = UpdateBodyOnlyVariable + " leaves the test signature out of the update: give " + SignatureVariable + " with it";
                    return null;
                }

                UpdatesBodyOnly = true;
                return this;
            default:
                why = UpdateBodyOnlyVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether the leg's test signature is made without its picture (<see cref="SignatureWithoutPictureVariable"/>).</summary>
    public bool SignatureWithoutPicture { get; private set; }

    /// <summary>This plan with <see cref="SignatureWithoutPicture"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with the reason otherwise, or for a plan that names no signature.</summary>
    public HuntPlan? WithSignatureWithoutPicture(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                SignatureWithoutPicture = false;
                return this;
            case "1":
                if (!NamesSignature)
                {
                    why = SignatureWithoutPictureVariable + " makes the test signature without its picture: give " + SignatureVariable + " with it";
                    return null;
                }

                SignatureWithoutPicture = true;
                return this;
            default:
                why = SignatureWithoutPictureVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether the typed window's Word document is released after the window is closed (<see cref="ReleaseAfterCloseVariable"/>).</summary>
    public bool ReleasesAfterClose { get; private set; }

    /// <summary>This plan with <see cref="ReleasesAfterClose"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with the reason otherwise, or for a plan that types into no window.</summary>
    public HuntPlan? WithReleaseAfterClose(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                ReleasesAfterClose = false;
                return this;
            case "1":
                if (!TypesEach)
                {
                    why = ReleaseAfterCloseVariable + " releases the Word document of the window typed into before each draft: " + Variant + " types into none";
                    return null;
                }

                ReleasesAfterClose = true;
                return this;
            default:
                why = ReleaseAfterCloseVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether each of the product's drafts is made with display on and its window closed after (<see cref="DisplayVariable"/>).</summary>
    public bool DisplaysEach { get; private set; }

    /// <summary>This plan with <see cref="DisplaysEach"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null with the reason otherwise, or for a maker that is not the product's.</summary>
    public HuntPlan? WithDisplay(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                DisplaysEach = false;
                return this;
            case "1":
                if (Maker != HuntMaker.Product)
                {
                    why = DisplayVariable + " displays the product's drafts: " + Variant + " makes none";
                    return null;
                }

                if (ColdStarts)
                {
                    why = DisplayVariable + " displays the product's drafts: ColdStarts makes them in an Outlook with no window";
                    return null;
                }

                DisplaysEach = true;
                return this;
            default:
                why = DisplayVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether the reply's window stays open through the cycle's update (<see cref="KeepReplyOpenVariable"/>).</summary>
    public bool KeepsReplyOpen { get; private set; }

    /// <summary>
    /// This plan with <see cref="KeepsReplyOpen"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no; null
    /// with the reason otherwise, for a variant that makes no update - only AgentLoop does - or for a plan that displays
    /// no draft. Give it after <see cref="WithDisplay"/>.
    /// </summary>
    public HuntPlan? WithKeepReplyOpen(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                KeepsReplyOpen = false;
                return this;
            case "1":
                if (!AgentCycle)
                {
                    why = KeepReplyOpenVariable + " keeps the reply's window open through AgentLoop's update_draft: " + Variant + " makes no update";
                    return null;
                }

                if (!DisplaysEach)
                {
                    why = KeepReplyOpenVariable + " keeps open the window the product displays: give " + DisplayVariable + " with it";
                    return null;
                }

                KeepsReplyOpen = true;
                return this;
            default:
                why = KeepReplyOpenVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether the cycle's reply is made with display off and shown by the product's open_in_outlook (<see cref="OpenInOutlookVariable"/>).</summary>
    public bool OpensReplyInOutlook { get; private set; }

    /// <summary>
    /// This plan with <see cref="OpensReplyInOutlook"/> as <paramref name="value"/> names it: "1" yes, unset or "0" no;
    /// null with the reason otherwise, or for a plan that keeps no reply's window open through its update. Give it after
    /// <see cref="WithKeepReplyOpen"/>.
    /// </summary>
    public HuntPlan? WithOpenInOutlook(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
            case "0":
                OpensReplyInOutlook = false;
                return this;
            case "1":
                if (!KeepsReplyOpen)
                {
                    why = OpenInOutlookVariable + " opens the reply in the window kept open through its update: give " + KeepReplyOpenVariable + " with it";
                    return null;
                }

                OpensReplyInOutlook = true;
                return this;
            default:
                why = OpenInOutlookVariable + " must be 1 or 0, not '" + value + "'";
                return null;
        }
    }

    /// <summary>The cell of the variant's attempt lines - one a draft.</summary>
    public string Cell => "S5-hunt-" + Variant + (TypesEach ? "-typed" : ShowsEach ? "-shown" : string.Empty);

    /// <summary>
    /// The plan the two variables name; null with the reason when they name none - unset outside a hunting run, so
    /// the test writes a NOT RUN line and makes nothing.
    /// </summary>
    public static HuntPlan? Parse(string? variant, string? legMinutes, out string? why)
    {
        return Parse(variant, legMinutes, showEach: null, out why);
    }

    /// <summary><see cref="Parse(string?, string?, out string?)"/>, with <see cref="ShowEachVariable"/>: "1" shows a window before each draft, unset or "0" does not.</summary>
    public static HuntPlan? Parse(string? variant, string? legMinutes, string? showEach, out string? why)
    {
        why = null;
        if (string.IsNullOrWhiteSpace(variant))
        {
            why = "the hunt's variants run only in a hunting run that names one - " + VariantVariable + " is not set";
            return null;
        }

        if (!int.TryParse(legMinutes, NumberStyles.None, CultureInfo.InvariantCulture, out int minutes) || minutes < 1 || minutes > MostLegMinutes)
        {
            why = LegMinutesVariable + " must be a whole number of minutes from 1 to " + MostLegMinutes.ToString(CultureInfo.InvariantCulture) + ", not '" + legMinutes + "'";
            return null;
        }

        bool shows;
        bool types = false;
        switch (showEach)
        {
            case null:
            case "":
            case "0":
                shows = false;
                break;
            case "1":
                shows = true;
                break;
            case "typed":
                shows = true;
                types = true;
                break;
            default:
                why = ShowEachVariable + " must be 1, typed or 0, not '" + showEach + "'";
                return null;
        }

        switch (variant)
        {
            case "ProductLoop":
                return new HuntPlan(variant, HuntMaker.Product, windowless: false, showsCalendar: false, minutes, shows, types);
            case "OtherFolder":
                return new HuntPlan(variant, HuntMaker.Product, windowless: false, showsCalendar: true, minutes, shows, types);
            case "NoWindow":
                return new HuntPlan(variant, HuntMaker.Product, windowless: true, showsCalendar: false, minutes, shows, types);
            case "NoFormPage":
                return new HuntPlan(variant, HuntMaker.NoFormPage, windowless: false, showsCalendar: false, minutes, shows, types);
            case "BareCreators":
                return new HuntPlan(variant, HuntMaker.Bare, windowless: false, showsCalendar: false, minutes, shows, types);
            case "PersonTyping":
                return new HuntPlan(variant, HuntMaker.Product, windowless: false, showsCalendar: false, minutes, showsEach: false, typesEach: false, keepsAWindowOpen: true);
            case "AgentLoop":
                return new HuntPlan(variant, HuntMaker.Product, windowless: false, showsCalendar: false, minutes, shows, types, agentCycle: true);
            case "ColdStarts":
                if (shows)
                {
                    why = "ColdStarts makes its drafts in an Outlook with no window: " + ShowEachVariable + " shows none there";
                    return null;
                }

                return new HuntPlan(variant, HuntMaker.Product, windowless: true, showsCalendar: false, minutes, showsEach: false, coldStarts: true);
            case CalendarStep:
                return new HuntPlan(variant, HuntMaker.None, windowless: false, showsCalendar: true, minutes, showsEach: false);
            default:
                why = "'" + variant + "' is no hunting variant: " + string.Join(", ", Variants);
                return null;
        }
    }

    /// <summary>
    /// Whether a failure's own text says the Outlook it was made in is going: a COM call that failed in flight
    /// (RPC_S_CALL_FAILED), a server gone (RPC_S_SERVER_UNAVAILABLE) or a disconnect (RPC_E_DISCONNECTED) - the
    /// product's messages carry the HRESULT, the object model's exceptions their own. Such a failure waits for the
    /// process to end: a debugger writing its dump holds Outlook still for a while first.
    /// </summary>
    public static bool SaysOutlookIsGoing(string? failureText)
    {
        if (string.IsNullOrEmpty(failureText))
        {
            return false;
        }

        foreach (string hresult in new[] { "0x800706BE", "0x800706BA", "0x80010108" })
        {
            if (failureText!.Contains(hresult, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    /// <summary>The ablation <see cref="AblateVariable"/> names: unset or empty is none; null with the reason for anything unknown.</summary>
    public static HuntAblation? ParseAblation(string? value, out string? why)
    {
        why = null;
        switch (value)
        {
            case null:
            case "":
                return HuntAblation.None;
            case "new":
                return HuntAblation.NewMail;
            case "layout":
                return HuntAblation.Layout;
            case "signature":
                return HuntAblation.Signature;
            case "source":
                return HuntAblation.Source;
            default:
                why = AblateVariable + " must be new, layout, signature or source, not '" + value + "'";
                return null;
        }
    }

    /// <summary>Whether a leg stops after a draft: its Outlook ended, or <see cref="MostFailuresInARow"/> drafts in a row failed.</summary>
    public static bool StopsAfter(bool outlookAlive, int failuresInARow)
    {
        return !outlookAlive || failuresInARow >= MostFailuresInARow;
    }
}
