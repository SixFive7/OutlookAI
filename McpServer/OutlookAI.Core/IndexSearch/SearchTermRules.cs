using System;
using System.Globalization;

namespace OutlookAI.Core.IndexSearch
{
    /// <summary>
    /// What a search TERM may be: the index search (<see cref="WsSqlBuilder"/>) validates its terms
    /// here.
    /// </summary>
    public static class SearchTermRules
    {
        /// <summary>
        /// Longest accepted search term, in characters.
        /// </summary>
        public const int MaxTermLength = 128;

        /// <summary>
        /// The term, trimmed, or an <see cref="ArgumentException"/> naming
        /// <paramref name="parameterName"/>. Rules: not null and not blank after trimming; at most
        /// <see cref="MaxTermLength"/> characters; '*' only as the final character - a prefix match -
        /// and never alone, which the index refuses outright (<c>CONTAINS('*')</c> fails with
        /// 0x80041605); every other character a letter, a digit, a space or one of @ . _ - ' +.
        /// No '"': each builder adds its own phrase quoting, and escapes the single quote.
        /// </summary>
        public static string ValidateTerm(string term, string parameterName)
        {
            if (term == null)
            {
                throw new ArgumentException("Term must not be null.", parameterName);
            }

            string trimmed = term.Trim();
            if (trimmed.Length == 0)
            {
                throw new ArgumentException("Term must not be blank.", parameterName);
            }

            if (trimmed.Length > MaxTermLength)
            {
                throw new ArgumentException("Term too long.", parameterName);
            }

            if (trimmed == "*")
            {
                throw new ArgumentException("Bare '*' is not a valid term.", parameterName);
            }

            for (int i = 0; i < trimmed.Length; i++)
            {
                char c = trimmed[i];
                if (c == '*')
                {
                    if (i != trimmed.Length - 1)
                    {
                        throw new ArgumentException("'*' is only allowed as the final character (prefix match).", parameterName);
                    }

                    continue;
                }

                bool allowed = char.IsLetterOrDigit(c)
                    || c == ' ' || c == '@' || c == '.' || c == '_' || c == '-' || c == '\'' || c == '+';
                if (!allowed)
                {
                    throw new ArgumentException(
                        string.Format(CultureInfo.InvariantCulture, "Term contains unsupported character '{0}'.", c),
                        parameterName);
                }
            }

            return trimmed;
        }
    }
}
