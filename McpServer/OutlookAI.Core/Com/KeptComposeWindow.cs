using System;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The hidden compose window Outlook keeps for itself, made anew before Outlook makes a reply or a forward in it, and after a
    /// draft was written in it.
    /// <para>
    /// WHY (runbook section 4.15, measured on Office LTSC 2021 and LTSC 2024). Outlook opens every mail nobody sees in one hidden compose
    /// window, makes its replies and forwards there too, and takes a new window after 66 mails. When that window is drawn while
    /// it holds a mail with a picture - it is when such a mail is the first in a new window, and when the window is shown - it
    /// keeps a list of what was drawn. The list still names the background of that mail's page when the mail is closed and the
    /// background is gone. <c>Reply()</c>, <c>ReplyAll()</c> and <c>Forward()</c> have Word draw by that list, so Outlook works
    /// in memory that is no longer its own, and crashes now and then. An update of a draft and then a reply is enough for it.
    /// </para>
    /// <para>
    /// WHY AFTER A DRAFT (the same section). When Outlook ends it closes the window it keeps, and now and then does so only after
    /// Word has shut Visual Basic. If Word's document in that window was once given to another program, as it is to this one to
    /// write a draft, Windows then lets go of an object of Visual Basic's that is gone, and Outlook crashes as it closes.
    /// </para>
    /// <para>
    /// HOW: two empty mails are open at once, unseen, and are closed without being saved. The second one needs a window of its
    /// own, and Outlook goes on with that one, in which no picture was ever drawn. One empty mail does not do it: it gets the
    /// kept window, and Outlook crashed as before. Both windows are on what <c>CreateItem</c> returned, where a draft's text
    /// must never be written (section 4.6); empty and closed unsaved, 1,558 of them did no harm.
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
            object? first = null;
            object? firstWindow = null;
            object? second = null;
            object? secondWindow = null;
            try
            {
                first = ((dynamic)application).CreateItem(OlMailItem);
                firstWindow = Open(first!);
                second = ((dynamic)application).CreateItem(OlMailItem);
                secondWindow = Open(second!);
            }
            catch (Exception ex) when (OutlookComSession.IsComCallFailure(ex))
            {
            }
            finally
            {
                ComposeSurface.CloseUnsaved(secondWindow);
                ComposeSurface.CloseUnsaved(firstWindow);
                OutlookComSession.Release(secondWindow);
                OutlookComSession.Release(second);
                OutlookComSession.Release(firstWindow);
                OutlookComSession.Release(first);
            }
        }

        private static object? Open(object emptyMail)
        {
            ((dynamic)emptyMail).BodyFormat = OlFormatPlain;
            return ((dynamic)emptyMail).GetInspector;
        }
    }
}
