// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// A list of arguments written as one Windows command line that the program started with it splits
    /// back into exactly that list - by the rules of <c>CommandLineToArgvW</c> and the C runtime, which
    /// .NET's own startup follows. .NET Framework 4.8 has no <c>ProcessStartInfo.ArgumentList</c>, and the
    /// add-in starts RegisterAI on it (Q246), with paths under a profile folder that can hold a space, so
    /// the line is built here rather than by joining with spaces.
    /// <para>
    /// The rules: an argument with no space, tab, line feed, vertical tab or double quote, and not empty,
    /// is written as it is. Anything else goes in double quotes; inside them a run of backslashes is
    /// written as it is, unless a double quote follows it - then it is doubled and the quote escaped - or
    /// the closing quote does, when it is doubled. So <c>C:\a b\</c> becomes <c>"C:\a b\\"</c>, not
    /// <c>"C:\a b\"</c>, which would read as an escaped quote and swallow the next argument. Pure.
    /// </para>
    /// </summary>
    public static class WindowsCommandLine
    {
        /// <summary>One argument, quoted when it has to be.</summary>
        public static string Quote(string argument)
        {
            if (argument == null)
                argument = "";

            if (argument.Length > 0 && argument.IndexOfAny(new[] { ' ', '\t', '\n', '\v', '"' }) < 0)
                return argument;

            var sb = new StringBuilder(argument.Length + 2);
            sb.Append('"');
            int i = 0;
            while (true)
            {
                int backslashes = 0;
                while (i < argument.Length && argument[i] == '\\')
                {
                    backslashes++;
                    i++;
                }

                if (i == argument.Length)
                {
                    // Before the closing quote: doubled, so the quote stays a quote.
                    sb.Append('\\', backslashes * 2);
                    break;
                }

                if (argument[i] == '"')
                {
                    // Before a quote that is part of the argument: doubled, plus one for the quote.
                    sb.Append('\\', backslashes * 2 + 1);
                    sb.Append('"');
                }
                else
                {
                    sb.Append('\\', backslashes);
                    sb.Append(argument[i]);
                }

                i++;
            }

            sb.Append('"');
            return sb.ToString();
        }

        /// <summary>Every argument, quoted when it has to be, separated by one space.</summary>
        public static string Join(IEnumerable<string> arguments)
        {
            var sb = new StringBuilder();
            foreach (string argument in arguments)
            {
                if (sb.Length > 0)
                    sb.Append(' ');
                sb.Append(Quote(argument));
            }

            return sb.ToString();
        }
    }
}
