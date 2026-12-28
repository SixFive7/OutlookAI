using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The window a person has a draft open in (2026-12-28). An update is written in that window and leaves it open: closing
    /// it lost what stood in it, and ended an Outlook that had no other window. Outlook gives every window a mail of its own,
    /// so an update has to go through that one: a draft opened by its id beside the window would be saved with the new text,
    /// and the window would still show the old one and put it back with its next save.
    /// </summary>
    internal static class OpenDraftWindow
    {
        /// <summary>
        /// The mail in the window that shows <paramref name="draft"/>, for the caller to release, with that window's handle; null
        /// when no window shows it. Only windows on the screen, or minimized, are asked which mail they hold: a hidden one is a
        /// draft some OutlookAI is writing.
        /// </summary>
        internal static object? MailIn(object application, object draft, out IntPtr window)
        {
            window = IntPtr.Zero;
            string? entryId = OutlookComSession.TryGetString(() => (string?)((dynamic)draft).EntryID);
            object? inspectors = null;
            try
            {
                inspectors = ((dynamic)application).Inspectors;
                int count = entryId == null ? 0 : (int)((dynamic)inspectors!).Count;
                for (int i = 1; i <= count; i++)
                {
                    object? inspector = null;
                    object? mail = null;
                    try
                    {
                        inspector = ((dynamic)inspectors!)[i];
                        IntPtr handle = NativeWindows.WindowOf(inspector);
                        if (!NativeWindows.IsWindowVisible(handle))
                        {
                            continue;
                        }

                        mail = ((dynamic)inspector!).CurrentItem;
                        if (string.Equals((string?)((dynamic)mail!).EntryID, entryId, StringComparison.OrdinalIgnoreCase))
                        {
                            window = handle;
                            object found = mail;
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
                        OutlookComSession.Release(inspector);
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
                OutlookComSession.Release(inspectors);
            }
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
