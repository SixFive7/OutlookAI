// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Text;

namespace OutlookAI.AuditLogStress
{
    /// <summary>
    /// What a stress writer puts in each line, made from the seed, the writer and the number alone. So the test that reads the log
    /// makes every line again and compares it byte for byte, and the writers report nothing. The test project compiles this file
    /// too.
    /// <para>
    /// Every 25th payload is 60,000 to 64,000 bytes as written, which keeps the whole line under 64 KB; the others are 40 to
    /// 3,040. They hold every character that the log escapes, and characters of two and three bytes in UTF-8.
    /// </para>
    /// </summary>
    internal static class StressLines
    {
        /// <summary>The operation that every stress line names.</summary>
        internal const string Operation = "stress_append";

        /// <summary>The longest a stress line gets, its line end included.</summary>
        internal const int MaxLineBytes = 64 * 1024;

        private const string Palette =
            "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789 .,;:-_/\\\"\t\né日";

        /// <summary>What writer <paramref name="writer"/> puts in its line number <paramref name="n"/>.</summary>
        internal static string Payload(int seed, string writer, long n)
        {
            uint state = Mix(seed, writer, n);
            int target = n % 25 == 0
                ? 60000 + (int)(Next(ref state) % 4000)
                : 40 + (int)(Next(ref state) % 3000);
            StringBuilder payload = new StringBuilder(target);
            int bytes = 0;
            while (bytes < target)
            {
                char c = Palette[(int)(Next(ref state) % (uint)Palette.Length)];
                payload.Append(c);
                bytes += EncodedLength(c);
            }

            return payload.ToString();
        }

        /// <summary>How many bytes <paramref name="c"/> takes in the log.</summary>
        private static int EncodedLength(char c)
        {
            switch (c)
            {
                case '\\':
                case '"':
                case '\t':
                case '\n':
                    return 2;
                default:
                    return c < 0x80 ? 1 : (c < 0x800 ? 2 : 3);
            }
        }

        private static uint Mix(int seed, string writer, long n)
        {
            // FNV-1a over the three; never 0, which xorshift would never leave.
            uint hash = 2166136261u;
            hash = Fold(hash, unchecked((uint)seed));
            foreach (char c in writer)
            {
                hash = Fold(hash, c);
            }

            hash = Fold(hash, unchecked((uint)n));
            hash = Fold(hash, unchecked((uint)(n >> 32)));
            return hash == 0 ? 0x9E3779B9u : hash;
        }

        private static uint Fold(uint hash, uint value)
        {
            for (int i = 0; i < 4; i++)
            {
                hash ^= (value >> (8 * i)) & 0xFF;
                hash = unchecked(hash * 16777619u);
            }

            return hash;
        }

        private static uint Next(ref uint state)
        {
            state ^= state << 13;
            state ^= state >> 17;
            state ^= state << 5;
            return state;
        }
    }
}
