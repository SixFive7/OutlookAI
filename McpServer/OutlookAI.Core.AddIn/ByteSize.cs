// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Globalization;

namespace OutlookAI.Core.AddIn
{
    /// <summary>A size in bytes as a person reads it. Pure.</summary>
    public static class ByteSize
    {
        /// <summary>"512 B", "1.5 KB", "150.0 MB".</summary>
        public static string Text(long bytes)
        {
            if (bytes < 1024)
                return bytes.ToString(CultureInfo.InvariantCulture) + " B";
            if (bytes < 1024 * 1024)
                return (bytes / 1024.0).ToString("F1", CultureInfo.InvariantCulture) + " KB";
            return (bytes / (1024.0 * 1024.0)).ToString("F1", CultureInfo.InvariantCulture) + " MB";
        }
    }
}
