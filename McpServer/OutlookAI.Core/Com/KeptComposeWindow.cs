// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The hidden compose window Outlook keeps for itself, made anew before Outlook makes a reply or a forward in it.
    /// <para>
    /// WHY (runbook section 4.15, measured on Office LTSC 2021 and LTSC 2024). Outlook opens every mail nobody sees in one hidden compose
    /// window, makes its replies and forwards there too, and takes a new window after 66 mails. When that window is drawn while
    /// it holds a mail with a picture - it is when such a mail is the first in a new window, and when the window is shown - it
    /// keeps a list of what was drawn. The list still names the background of that mail's page when the mail is closed and the
    /// background is gone. <c>Reply()</c>, <c>ReplyAll()</c> and <c>Forward()</c> have Word draw by that list, so Outlook works
    /// in memory that is no longer its own, and crashes now and then. An update of a draft and then a reply is enough for it.
    /// </para>
    /// <para>
    /// HOW: two empty mails are open at once, unseen, and are closed without being saved. The second one needs a window of its
    /// own, and Outlook goes on with that one, in which no picture was ever drawn. One empty mail does not do it: it gets the
    /// kept window, and Outlook crashed as before. Both windows are on what <c>CreateItem</c> returned, where a draft's text
    /// must never be written (section 4.6); empty and closed unsaved, 1,558 of them did no harm.
    /// </para>
    /// <para>
    /// AND THREE, when the first one's window is still there after two. Outlook counts the windows it has in use, and keeps or
    /// destroys one by that count. A closed mail that had an Office object and a chart in it is often counted off twice, and
    /// after two such mails Outlook destroys the new window and keeps the old one. With three it keeps a new one (section 4.15).
    /// </para>
    /// </summary>
    internal static class KeptComposeWindow
    {
        /// <summary><c>Application.CreateItem</c>'s olMailItem.</summary>
        private const int OlMailItem = 0;

        /// <summary><c>MailItem.BodyFormat</c>'s olFormatPlain: a signature Outlook puts in by itself then brings no picture.</summary>
        private const int OlFormatPlain = 1;

        /// <summary>
        /// Never throws for a call Outlook refuses: the reply is made all the same, and says itself what is wrong with an Outlook
        /// that is gone.
        /// </summary>
        internal static void Renew(object application)
        {
            if (!IsGoneAfter(2, application))
            {
                _ = IsGoneAfter(3, application);
            }
        }

        /// <summary>Opens so many empty mails at once and closes them, the second first. Is the window of the first one gone then?</summary>
        private static bool IsGoneAfter(int mails, object application)
        {
            object?[] mail = new object?[mails];
            object?[] window = new object?[mails];
            IntPtr kept = IntPtr.Zero;
            try
            {
                for (int i = 0; i < mails; i++)
                {
                    mail[i] = ((dynamic)application).CreateItem(OlMailItem);
                    ((dynamic)mail[i]!).BodyFormat = OlFormatPlain;
                    window[i] = ((dynamic)mail[i]!).GetInspector;
                }

                kept = NativeWindows.WindowOf(window[0]);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
            }
            finally
            {
                (window[0], window[1], mail[0], mail[1]) = (window[1], window[0], mail[1], mail[0]);
                for (int i = 0; i < mails; i++)
                {
                    ComposeSurface.CloseUnsaved(window[i]);
                }

                for (int i = 0; i < mails; i++)
                {
                    OutlookComSession.Release(window[i]);
                    OutlookComSession.Release(mail[i]);
                }
            }

            return !NativeWindows.IsWindow(kept);
        }
    }
}
