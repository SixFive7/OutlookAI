// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// Makes Outlook take a new hidden compose window before it makes a reply or a forward. Seen on Office LTSC 2021 and
    /// 2024 (Docs/live-tier-on-the-vm.md, section 4.15).
    /// <para>
    /// Outlook opens every mail nobody sees in one hidden compose window, makes its replies there too, and takes a new
    /// window after 66 mails. When that window is drawn while it holds a mail with a picture, it keeps a list of what was
    /// drawn. The list still names the background of that mail's page after the mail is closed. <c>Reply()</c>,
    /// <c>ReplyAll()</c> and <c>Forward()</c> have Word draw by that list, so Outlook reads memory that is no longer its
    /// own and sometimes crashes. Changing a draft and then making a reply is enough for it.
    /// </para>
    /// <para>
    /// Two empty mails are opened at once, unseen, and closed unsaved. The second needs a window of its own, and Outlook
    /// goes on with that one. One empty mail gets the kept window and does not help. A draft's text may never be written in
    /// the window of what <c>CreateItem</c> returned (section 4.6), but an empty mail does no harm there.
    /// </para>
    /// <para>
    /// Three, when the window of the first is still there after two. Outlook counts the windows it has in use, and often
    /// counts a closed mail with an Office object and a chart in it off twice. After two such mails it destroys the new
    /// window and keeps the old one.
    /// </para>
    /// </summary>
    internal static class KeptComposeWindow
    {
        /// <summary><c>Application.CreateItem</c>'s olMailItem.</summary>
        private const int OlMailItem = 0;

        /// <summary>
        /// <c>MailItem.BodyFormat</c>'s olFormatPlain: a signature that Outlook puts in by itself then brings no picture.
        /// </summary>
        private const int OlFormatPlain = 1;

        /// <summary>
        /// Never throws for a call that Outlook refuses: the reply is made all the same, and says itself what is wrong.
        /// </summary>
        internal static void Renew(object application)
        {
            if (!IsGoneAfter(2, application))
            {
                _ = IsGoneAfter(3, application);
            }
        }

        /// <summary>
        /// Opens so many empty mails at once and closes them, the second first. Says whether the window of the first is
        /// gone then, and no where that window was not seen.
        /// </summary>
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

            return kept != IntPtr.Zero && !NativeWindows.IsWindow(kept);
        }
    }
}
