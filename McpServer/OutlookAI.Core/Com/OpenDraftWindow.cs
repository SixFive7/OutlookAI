using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The window a person has a draft open in (2026-12-28). An update is written in that window and leaves it open: closing
    /// it lost what stood in it, and ended an Outlook that had no other window. Outlook gives every window a mail of its own,
    /// so an update has to go through that one: a draft opened by its id beside the window would be saved with the new text,
    /// and the window would still show the old one and put it back with its next save.
    /// <para>
    /// A reply written in the reading pane has no window of its own: it stands in one of Outlook's main windows, which has its
    /// mail (<c>ActiveInlineResponse</c>) and its text (<c>ActiveInlineResponseWordEditor</c>).
    /// </para>
    /// </summary>
    internal static class OpenDraftWindow
    {
        /// <summary>
        /// The mail in the window that shows <paramref name="draft"/>, for the caller to release, with that window's handle; null
        /// when no window shows it. Only windows on the screen, or minimized, are asked which mail they hold: a hidden one is a
        /// draft some OutlookAI is writing. <paramref name="mainWindow"/>, the caller's to release too, is Outlook's main window
        /// when the draft stands in its reading pane, and null when the draft has a window of its own.
        /// </summary>
        internal static object? MailIn(object application, object draft, out IntPtr window, out object? mainWindow) =>
            MailIn(application, draft, NativeWindows.IsWindowVisible, out window, out mainWindow);

        /// <summary>The same, with who says whether a window is on the screen: a session nobody is signed in to has none that is.</summary>
        internal static object? MailIn(
            object application, object draft, Func<IntPtr, bool> isOnScreen, out IntPtr window, out object? mainWindow)
        {
            window = IntPtr.Zero;
            mainWindow = null;
            string? entryId = OutlookComSession.TryGetString(() => (string?)((dynamic)draft).EntryID);
            if (entryId == null)
            {
                return null;
            }

            object? mail = Find(
                () => ((dynamic)application).Inspectors, inspector => ((dynamic)inspector).CurrentItem, entryId, isOnScreen, out window, out object? own);
            OutlookComSession.Release(own);
            return mail
                ?? Find(
                    () => ((dynamic)application).Explorers, explorer => ((dynamic)explorer).ActiveInlineResponse, entryId, isOnScreen, out window, out mainWindow);
        }

        /// <summary>
        /// The mail with <paramref name="entryId"/> in one of the <paramref name="windows"/>, each of which says by
        /// <paramref name="mailOf"/> what it holds, with that window; null when none of them has it.
        /// </summary>
        private static object? Find(
            Func<object?> windows, Func<object, object?> mailOf, string entryId, Func<IntPtr, bool> isOnScreen, out IntPtr handle, out object? window)
        {
            handle = IntPtr.Zero;
            window = null;
            object? all = null;
            try
            {
                all = windows();
                int count = (int)((dynamic)all!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? one = null;
                    object? mail = null;
                    try
                    {
                        one = ((dynamic)all!).Item(i);
                        IntPtr shown = NativeWindows.WindowOf(one);
                        if (!isOnScreen(shown))
                        {
                            continue;
                        }

                        mail = mailOf(one!);
                        if (mail != null && string.Equals((string?)((dynamic)mail).EntryID, entryId, StringComparison.OrdinalIgnoreCase))
                        {
                            handle = shown;
                            window = one;
                            object found = mail;
                            one = null;
                            mail = null;
                            return found;
                        }
                    }
                    catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
                    {
                        // A window that closed meanwhile, or that holds something without an id: not this draft's.
                    }
                    finally
                    {
                        OutlookComSession.Release(mail);
                        OutlookComSession.Release(one);
                    }
                }

                return null;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return null;
            }
            finally
            {
                OutlookComSession.Release(all);
            }
        }

        /// <summary>
        /// Whether <paramref name="inWindow"/>, the mail of the window that shows <paramref name="stored"/>, holds something that
        /// is not saved. Outlook says so of what a person does there, and of what a program writes in the text of a window on the
        /// screen (LTSC 2024, 2026-12-29); of one that is not it does not (<see cref="DraftEdit"/>), so the two are compared as
        /// well. That finds nothing where Outlook gives the window's text for both. An Outlook that does not say counts as yes.
        /// </summary>
        internal static bool HoldsUnsaved(object stored, object inWindow)
        {
            try
            {
                if (!(bool)((dynamic)inWindow).Saved)
                {
                    return true;
                }
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return true;
            }

            return Reads(stored) != Reads(inWindow);
        }

        private static string Reads(object mail) => Reads(
            OutlookComSession.TryGetString(() => (string?)((dynamic)mail).Subject),
            OutlookComSession.TryGetString(() => (string?)((dynamic)mail).Body),
            MailRecipients.Read(mail),
            OutlookComSession.SnapshotAttachments(mail, out _));

        /// <summary>
        /// What a person reads of a mail, to compare with a second reading of it: the title, the words of the text, to whom it
        /// goes and the files it carries. Not how the text looks, nor the pictures in it, which Outlook names anew.
        /// </summary>
        internal static string Reads(
            string? subject, string? body, IEnumerable<ComRecipientInfo> recipients, IEnumerable<ComAttachmentInfo> attachments)
        {
            IEnumerable<string> to = recipients.Select(r => r.Kind + ":" + (r.Address ?? r.Name));
            IEnumerable<string> files = attachments.Select(a => a.FileName ?? a.DisplayName ?? string.Empty).Where(n => !IsNamedForTheText(n));
            return string.Join("\n", new[] { subject, DraftCharacters.Of(body) }
                .Concat(to.OrderBy(l => l, StringComparer.Ordinal)).Concat(files.OrderBy(n => n, StringComparer.Ordinal)));
        }

        /// <summary>
        /// Whether Outlook gave an attachment this name, for something in the text of the mail: a picture, counted from 1 at each
        /// save, or what it keeps of the Office objects.
        /// </summary>
        internal static bool IsNamedForTheText(string name) => NameForTheText.IsMatch(name);

        private static readonly Regex NameForTheText =
            new Regex(@"^(image\d{3}\.\w+|oledata\.mso)$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        /// <summary>Saves the mail of a person's window as it stands there. Null when that was done, else why not.</summary>
        internal static string? Save(object inWindow)
        {
            try
            {
                string? error = DraftEdit.MarkMailChanged(inWindow);
                if (error == null)
                {
                    ((dynamic)inWindow).Save();
                }

                return error;
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return OutlookComSession.DescribeComFailure(ex);
            }
        }

        /// <summary>
        /// The reply in the reading pane of <paramref name="mainWindow"/>, with the two things an inspector gives of its mail
        /// (<see cref="ComposeSurface.ReadEditorDirectly"/>, <see cref="DraftEdit"/>): a reply there has no inspector, and
        /// asking for one would take it out of the pane.
        /// </summary>
        internal static object InReadingPane(object mainWindow) => new ReadingPane(mainWindow);

        // Internal, not private: its two members are read by name (dynamic) in other classes, and C# finds no member of a type
        // that the class asking cannot see.
        internal sealed class ReadingPane
        {
            private readonly object _mainWindow;

            internal ReadingPane(object mainWindow)
            {
                _mainWindow = mainWindow;
            }

            public object? CurrentItem => ((dynamic)_mainWindow).ActiveInlineResponse;

            public object? WordEditor => ((dynamic)_mainWindow).ActiveInlineResponseWordEditor;
        }

        /// <summary>
        /// Takes back what a failed update wrote in the document of a person's window, as his Ctrl+Z would: the update is one
        /// step (<see cref="OneUndoStep"/>). False when the document does not hold again what it held.
        /// </summary>
        internal static bool PutBack(object document, DraftAsOpened held)
        {
            if (held.IsStillIn(document))
            {
                return true;
            }

            try
            {
                _ = ((dynamic)document).Undo(1);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
                return false;
            }

            return held.IsStillIn(document);
        }
    }
}
