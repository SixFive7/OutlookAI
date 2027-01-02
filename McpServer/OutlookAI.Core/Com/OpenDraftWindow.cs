// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Linq;
using System.Text.RegularExpressions;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The window a person has a draft open in. An update is written in that window and leaves it open: closing it would
    /// lose what stands in it, and end an Outlook that has no other window. Outlook gives every window a mail of its own,
    /// so an update has to go through that one. A draft opened by its id beside the window would be saved with the new
    /// text, while the window still shows the old one and puts it back with its next save.
    /// <para>
    /// A reply written in the reading pane has no window of its own. It stands in one of Outlook's main windows, which has
    /// its mail (<c>ActiveInlineResponse</c>) and its text (<c>ActiveInlineResponseWordEditor</c>).
    /// </para>
    /// </summary>
    internal static class OpenDraftWindow
    {
        /// <summary>
        /// The mail in the window that shows <paramref name="draft"/>, for the caller to release, with that window's
        /// handle; null when no window shows it. Only windows on the screen, or minimized, are asked which mail they hold:
        /// a hidden one is a draft some OutlookAI is writing. <paramref name="mainWindow"/>, which the caller releases too,
        /// is Outlook's main window when the draft stands in its reading pane, and null when the draft has a window of its
        /// own.
        /// </summary>
        /// <param name="isOnScreen">Whether a window shows, which no window does for a user who is not signed in.</param>
        /// <param name="notRead">
        /// Null, or the failure of a window that did not say which mail it holds, asked twice, when no other shows the draft:
        /// then nobody knows whether the person has it open.
        /// </param>
        internal static object? MailIn(
            object application, object draft, Func<IntPtr, bool> isOnScreen, out IntPtr window, out object? mainWindow, out string? notRead)
        {
            window = IntPtr.Zero;
            mainWindow = null;
            notRead = null;
            string? entryId = OutlookComSession.TryGetString(() => (string?)((dynamic)draft).EntryID);
            if (entryId == null)
            {
                return null;
            }

            // Once more when a window gave no answer: one that opens or closes meanwhile shifts the numbers of the others.
            return Look(application, entryId, isOnScreen, out window, out mainWindow, out notRead)
                ?? (notRead == null ? null : Look(application, entryId, isOnScreen, out window, out mainWindow, out notRead));
        }

        private static object? Look(
            object application, string entryId, Func<IntPtr, bool> isOnScreen, out IntPtr window, out object? mainWindow, out string? notRead)
        {
            notRead = null;
            mainWindow = null;
            object? mail = Find(
                () => ((dynamic)application).Inspectors, inspector => ((dynamic)inspector).CurrentItem, entryId, isOnScreen, out window, out object? own, ref notRead);
            OutlookComSession.Release(own);
            mail ??= Find(
                () => ((dynamic)application).Explorers, explorer => ((dynamic)explorer).ActiveInlineResponse, entryId, isOnScreen, out window, out mainWindow, ref notRead);
            notRead = mail == null ? notRead : null;
            return mail;
        }

        /// <summary>
        /// The mail with <paramref name="entryId"/> in one of the <paramref name="windows"/>, with that window; null when
        /// none of them has it. <paramref name="mailOf"/> gives the mail a window holds. An Outlook that went away is the
        /// caller's to hear of.
        /// </summary>
        /// <param name="notRead">Set to the failure of a window that did not say which mail it holds.</param>
        private static object? Find(
            Func<object?> windows, Func<object, object?> mailOf, string entryId, Func<IntPtr, bool> isOnScreen, out IntPtr handle, out object? window,
            ref string? notRead)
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
                    catch (Exception ex) when (IsNoAnswer(ex))
                    {
                        notRead = WhyNotRead(ex) ?? notRead;
                    }
                    finally
                    {
                        OutlookComSession.Release(mail);
                        OutlookComSession.Release(one);
                    }
                }

                return null;
            }
            catch (Exception ex) when (IsNoAnswer(ex))
            {
                notRead = WhyNotRead(ex) ?? notRead;
                return null;
            }
            finally
            {
                OutlookComSession.Release(all);
            }
        }

        private static bool IsNoAnswer(Exception ex) => OutlookComSession.IsComCallFailure(ex) && !ComObjects.IsDisconnect(ex);

        /// <summary>
        /// The failure in words; null when what was asked does not exist there: a window that holds something without an
        /// id does not hold a draft that has one.
        /// </summary>
        private static string? WhyNotRead(Exception ex) =>
            ex is Microsoft.CSharp.RuntimeBinder.RuntimeBinderException ? null : OutlookComSession.DescribeComFailure(ex);

        /// <summary>
        /// Whether <paramref name="inWindow"/>, the mail of the window that shows <paramref name="stored"/>, holds
        /// something that is not saved. Outlook says so of what a person does there, and of what a program writes in the
        /// text of a window on the screen (Office LTSC 2024), but not of a window that is not on the screen
        /// (<see cref="DraftEdit"/>). So the two are compared as well, which finds nothing where Outlook gives the window's
        /// text for both. An Outlook that does not answer counts as yes.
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
        /// What a person reads of a mail, to compare with a second reading of it: the title, the words of the text, to whom
        /// it goes and the files it carries. Not how the text looks, nor the pictures in it, which Outlook names anew.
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
        /// Whether Outlook gave an attachment this name, for something in the text of the mail: a picture, counted from 1
        /// at each save, or what it keeps of the Office objects.
        /// </summary>
        internal static bool IsNamedForTheText(string name) => NameForTheText.IsMatch(name);

        private static readonly Regex NameForTheText =
            new Regex(@"^(image\d{3}\.\w+|oledata\.mso)$", RegexOptions.CultureInvariant | RegexOptions.IgnoreCase);

        /// <summary>
        /// Saves the mail of a person's window as it stands there. Null when that was done, else why not.
        /// </summary>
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
        /// The reply in the reading pane of <paramref name="mainWindow"/>, with the two things an inspector gives of its
        /// mail (<see cref="ComposeSurface.ReadEditorDirectly"/>, <see cref="DraftEdit"/>). A reply there has no inspector,
        /// and asking for one would take it out of the pane.
        /// </summary>
        internal static object InReadingPane(object mainWindow) => new ReadingPane(mainWindow);

        // Internal, not private: its two members are read by name (dynamic) in other classes, and C# finds no member of a
        // type that the class asking cannot see.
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
    }
}
