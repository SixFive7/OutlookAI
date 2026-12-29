using System;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The title of a mail that is being written, read and set through Outlook, for the task pane and for the mail server's
    /// drafts.
    /// <para>
    /// Outlook makes a mail with another title the first of a new thread: it regenerates PR_CONVERSATION_INDEX and takes the
    /// new title for PR_CONVERSATION_TOPIC. For a reply or a forward both are put back, so that it stays in the thread of the
    /// mail it answers. A mail that begins a thread keeps nothing of the title it had: its topic goes out with it, and the
    /// person who gets the mail would see there what it was called before.
    /// </para>
    /// </summary>
    public static class MailTitle
    {
        /// <summary>PR_CONVERSATION_TOPIC. The object model's ConversationTopic can only be read.</summary>
        public const string ConversationTopicProperty = "http://schemas.microsoft.com/mapi/proptag/0x0070001F";

        /// <summary>PR_CONVERSATION_INDEX, which is binary.</summary>
        private const string ConversationIndexProperty = "http://schemas.microsoft.com/mapi/proptag/0x00710102";

        /// <summary>The bytes of the index of a mail that begins a thread; every reply and forward adds five ([MS-OXOMSG] 2.2.1.3).</summary>
        private const int FirstIndexLength = 22;

        /// <summary>The mail's title; empty for none.</summary>
        /// <param name="item">The MailItem.</param>
        public static string Read(object item)
        {
            return (string?)((dynamic)item).Subject ?? "";
        }

        /// <summary>The mail's title, as the person has it in the box when they are typing it.</summary>
        /// <param name="item">The MailItem.</param>
        /// <param name="window">The mail's window; see <see cref="NativeWindows.TitleBeingTyped"/>.</param>
        public static string Read(object item, IntPtr window)
        {
            return NativeWindows.TitleBeingTyped(window) ?? Read(item);
        }

        /// <summary>Gives the mail another title, and leaves a reply or a forward in its thread.</summary>
        /// <param name="item">The MailItem.</param>
        /// <param name="title">The title.</param>
        public static void Set(object item, string title)
        {
            _ = Set(item, title, (string?)((dynamic)item).ConversationTopic, (string?)((dynamic)item).ConversationIndex);
        }

        /// <summary>
        /// Gives the mail another title and puts back the thread it had. False when a part of that did not work, and null
        /// when the mail begins its own thread, by its index, and there is nothing to put back.
        /// </summary>
        /// <param name="item">The MailItem.</param>
        /// <param name="title">The title.</param>
        /// <param name="topic">Its ConversationTopic before.</param>
        /// <param name="index">Its ConversationIndex before, in hexadecimal.</param>
        /// <param name="answers">Whether it is known to be a reply or a forward, whatever its index says.</param>
        internal static bool? Set(object item, string title, string? topic, string? index, bool answers = false)
        {
            ((dynamic)item).Subject = title;
            _ = Hex.TryDecode(index, out byte[] bytes);
            if (!answers && bytes.Length <= FirstIndexLength)
            {
                return null;
            }

            // The index first: it is what Outlook puts mails together by, and the topic is what it falls back on.
            bool indexBack = bytes.Length > 0 && TrySetProperty(item, ConversationIndexProperty, bytes);
            bool topicBack = !string.IsNullOrEmpty(topic) && TrySetProperty(item, ConversationTopicProperty, topic!);
            return indexBack && topicBack;
        }

        private static bool TrySetProperty(object item, string name, object value)
        {
            object? accessor = null;
            try
            {
                accessor = ((dynamic)item).PropertyAccessor;
                ((dynamic)accessor!).SetProperty(name, value);
                return true;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return false;
            }
            finally
            {
                ComObjects.Release(accessor);
            }
        }
    }
}
