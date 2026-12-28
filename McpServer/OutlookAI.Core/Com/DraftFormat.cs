using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Com
{
    /// <summary>
    /// The format a draft is stored in (<c>MailItem.BodyFormat</c>). Outlook marks where a signature and a quoted mail begin
    /// (<see cref="ComposeDocument"/>), and only HTML stores those marks where they can be read without Word.
    /// </summary>
    internal static class DraftFormat
    {
        internal const int Plain = 1;

        internal const int Html = 2;

        internal const int RichText = 3;

        /// <summary>The item's format, 0 when Outlook would not say.</summary>
        internal static int Of(object item)
        {
            try
            {
                return (int)((dynamic)item).BodyFormat;
            }
            catch (Exception ex) when (ComObjects.IsCallFailure(ex))
            {
                return 0;
            }
        }
    }
}
