// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Runtime.InteropServices;
using OutlookAI.Core.Com;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// The mailer's look at a saved draft as Word shows it, paragraph by paragraph, and at the form it was made with.
/// </summary>
public static partial class LiveOutlookTestMailer
{
    /// <summary>
    /// The message class, the parts of a custom form (<see cref="FormProperties"/>) and the body format of a mail of
    /// this run. A draft of the product may carry no form: Outlook sends such a mail with a <c>winmail.dat</c>.
    /// Read-only, with tag and marker checked first.
    /// </summary>
    public static MailFormFacts ReadFormFacts(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadFormFacts));

        return WithStore(storeDisplayName, "the form read", (ns, store) =>
        {
            dynamic? item = null;
            try
            {
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                RequireTagged(subject, uniqueMarker, "read the item");

                return new MailFormFacts((string?)item.MessageClass ?? string.Empty, FormProperties.Read((object)item), (int)item.BodyFormat);
            }
            finally
            {
                Release(item);
            }
        });
    }

    /// <summary>
    /// How Word lays out a draft of this run, paragraph by paragraph (<see cref="Q149Editor.ReadLook"/>). With it
    /// <see cref="QuotedDraftLayout"/> checks that the own text of a reply or a forward is above the quoted header.
    /// <para>
    /// Read-only. The draft must carry the tag and this run's marker. It is opened by its EntryID and closed without
    /// saving. Throws when there is no editor, as in an Outlook without a window: a check that read nothing must not
    /// pass.
    /// </para>
    /// <para>
    /// It must not promote the inspector. To open the product's drafts again and promote their inspectors is the step
    /// that the crash in mso40uiwin32client.dll needs (runbook 4.15), and this runs between the product's replies and
    /// forwards. The editor is read as the product reads it in an Outlook with a window. T1
    /// <c>DraftReadPromotionTests</c> holds it to that; <see cref="ReadDraftLookPromoted"/> is for the one test of the
    /// promoted read.
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLook(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly);
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/>, and the draft's own Normal style beside it
    /// (<see cref="Q149Editor.ReadNormalStyle"/>), which the agent's text has to be in
    /// (<see cref="QuotedDraftLayout.AssertTextInTheNormalStyle"/>). It reads the draft in the same way and must not
    /// promote it either.
    /// </summary>
    public static (IReadOnlyList<WordParagraphLook> Look, WordStyleFacts Normal) ReadDraftLayout(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        WordStyleFacts? normal = null;
        IReadOnlyList<WordParagraphLook> look = ReadDraftLookThrough(
            storeDisplayName, entryIdHex, uniqueMarker, DraftEditorReadDirectly, document => normal = Q149Editor.ReadNormalStyle(document));
        return (look, normal ?? throw new InvalidOperationException("The draft's Normal style was not read."));
    }

    /// <summary>
    /// The editor of an inspector that is not activated. Throws when there is none: a check that read nothing must not
    /// pass.
    /// </summary>
    private static object DraftEditorReadDirectly(object inspector)
    {
        Q149EditorRead read = Q149Editor.ReadEditor(inspector, ComposeSurface.DirectReadBudgetMilliseconds, Q149Editor.DirectReadIntervalMs);
        return read.Document
            ?? throw new InvalidOperationException("The draft's Word editor could not be had, read directly with its inspector never activated: " + Q149Editor.DescribeRead(read));
    }

    /// <summary>
    /// <see cref="ReadDraftLook"/> with an editor that the product's promotion gives
    /// (<see cref="ComposeSurface.PromoteForWordEditor(object, out string?)"/>): the inspector is activated and hidden
    /// again.
    /// <para>
    /// Activated because the one test of it in <c>LiveDraftTests</c> needs that: the product promotes the first draft of
    /// every Outlook that has no window. A reply or a forward made after it in the same Outlook can meet the crash in
    /// mso40uiwin32client.dll (runbook 4.15).
    /// </para>
    /// </summary>
    public static IReadOnlyList<WordParagraphLook> ReadDraftLookPromoted(string storeDisplayName, string entryIdHex, string uniqueMarker)
    {
        return ReadDraftLookThrough(storeDisplayName, entryIdHex, uniqueMarker, inspector =>
            ComposeSurface.PromoteForWordEditor(inspector, out string? promoteError)
                ?? throw new InvalidOperationException("The draft's Word editor could not be had through the promotion: " + (promoteError ?? "unknown")));
    }

    /// <summary>
    /// What the readers of a draft's layout share: the check of tag and marker, the item opened by its EntryID, the
    /// editor that <paramref name="editor"/> gives, the layout, and the inspector closed without saving.
    /// </summary>
    private static IReadOnlyList<WordParagraphLook> ReadDraftLookThrough(
        string storeDisplayName, string entryIdHex, string uniqueMarker, Func<object, object> editor, Action<object>? alsoRead = null)
    {
        RequireStrongMarker(uniqueMarker);

        LiveArtifactLedger.Record(storeDisplayName, entryIdHex, uniqueMarker, nameof(ReadDraftLookThrough));

        return WithStore<IReadOnlyList<WordParagraphLook>>(storeDisplayName, "the layout read", (ns, store) =>
        {
            dynamic? item = null;
            object? inspector = null;
            object? document = null;
            try
            {
                item = ns.GetItemFromID(entryIdHex, (string)store.StoreID);
                string? subject = (string?)item.Subject;
                RequireTagged(subject, uniqueMarker, "open the item");

                inspector = item.GetInspector;
                document = editor(inspector!);
                List<WordParagraphLook> look = Q149Editor.ReadLook(document);
                alsoRead?.Invoke(document);
                return look;
            }
            finally
            {
                if (inspector != null)
                {
                    try
                    {
                        ((dynamic)inspector).Close(1); // olDiscard: nothing is saved
                    }
                    catch (COMException)
                    {
                    }
                }

                Release(document);
                Release(inspector);
                Release(item);
            }
        });
    }
}

/// <summary>What <see cref="LiveOutlookTestMailer.ReadFormFacts"/> reads of a mail.</summary>
/// <param name="MessageClass">Its message class.</param>
/// <param name="Form">What it carries of a custom form.</param>
/// <param name="BodyFormat">Outlook's <c>BodyFormat</c>: 1 plain text, 2 HTML, 3 rich text.</param>
public sealed record MailFormFacts(string MessageClass, FormPropertyReading Form, int BodyFormat);
