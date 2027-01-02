// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using OutlookAI.Core.AddIn;

namespace OutlookAI.Core.Audit
{
    /// <summary>
    /// CRC-32 (IEEE 802.3: reflected, polynomial 0xEDB88320, initial and final value 0xFFFFFFFF - the
    /// zlib/PNG/Ethernet one) for the audit log: the <c>crc</c> field at the end of a line, and the
    /// anchor by which a resume position recognises its line.
    /// <para>
    /// Written out because <c>System.IO.Hashing</c> is a NuGet package and this is twenty lines. It is a
    /// checksum, not a signature: it detects a line that was cut short, overwritten or spliced, not one
    /// forged by someone who can edit the file.
    /// </para>
    /// </summary>
    public static class AuditCrc32
    {
        private static readonly uint[] Table = BuildTable();

        /// <summary>The CRC-32 of <paramref name="count"/> bytes of <paramref name="bytes"/> from <paramref name="offset"/>.</summary>
        public static uint Compute(byte[] bytes, int offset, int count)
        {
            if (bytes == null)
            {
                throw new ArgumentNullException(nameof(bytes));
            }

            if (offset < 0 || count < 0 || offset > bytes.Length - count)
            {
                throw new ArgumentOutOfRangeException(nameof(count));
            }

            uint crc = 0xFFFFFFFFu;
            for (int i = offset; i < offset + count; i++)
            {
                crc = Table[(crc ^ bytes[i]) & 0xFF] ^ (crc >> 8);
            }

            return ~crc;
        }

        /// <summary>Eight lowercase hex digits, the form a line carries.</summary>
        internal static string ToHex(uint crc) => Hex.Lower(crc, 8);

        /// <summary>Parses exactly eight lowercase hex digits; anything else is not a value the writer wrote.</summary>
        internal static bool TryParseHex(string text, out uint crc)
        {
            crc = 0;
            if (text == null || text.Length != 8)
            {
                return false;
            }

            foreach (char c in text)
            {
                if (!Hex.IsLowerDigit(c))
                {
                    return false;
                }

                crc = (crc << 4) | (uint)Hex.DigitValue(c);
            }

            return true;
        }

        private static uint[] BuildTable()
        {
            uint[] table = new uint[256];
            for (uint n = 0; n < 256; n++)
            {
                uint c = n;
                for (int k = 0; k < 8; k++)
                {
                    c = (c & 1) != 0 ? 0xEDB88320u ^ (c >> 1) : c >> 1;
                }

                table[n] = c;
            }

            return table;
        }
    }
}
