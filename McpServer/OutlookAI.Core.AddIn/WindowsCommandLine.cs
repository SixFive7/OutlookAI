// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;
using System.Text;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// Writes a list of arguments as one Windows command line that the program started with it splits back into exactly that
    /// list, by the rules of <c>CommandLineToArgvW</c> and the C runtime, which .NET follows too. The add-in needs this to
    /// start RegisterAI with paths that hold a space: .NET Framework 4.8 has no <c>ProcessStartInfo.ArgumentList</c>.
    /// <para>
    /// An argument that is empty or holds a space, tab, line feed, vertical tab or double quote goes in double quotes. In
    /// them, backslashes before a quote are doubled, the closing quote included: <c>C:\a b\</c> becomes <c>"C:\a b\\"</c>,
    /// because in <c>"C:\a b\"</c> the last quote would be escaped and the next argument swallowed. Pure.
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
