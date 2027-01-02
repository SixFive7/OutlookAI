// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace OutlookAI.Core.AddIn
{
    /// <summary>The Office build and product, as Click-to-Run records them.</summary>
    public sealed class OfficeBuildInfo
    {
        public const string ClickToRunConfigurationKey = @"SOFTWARE\Microsoft\Office\ClickToRun\Configuration";

        public static readonly OfficeBuildInfo Unknown = new OfficeBuildInfo(null, null);

        public OfficeBuildInfo(string? version, string? productReleaseIds)
        {
            Version = string.IsNullOrWhiteSpace(version) ? null : version!.Trim();
            ProductReleaseIds = string.IsNullOrWhiteSpace(productReleaseIds) ? null : productReleaseIds!.Trim();
            Build = ParseBuild(Version);
        }

        public string? Version { get; }

        /// <summary><c>ProductReleaseIds</c>, e.g. ProPlus2024Volume or O365ProPlusRetail.</summary>
        public string? ProductReleaseIds { get; }

        public int? Build { get; }

        public bool IsMicrosoft365 => ProductReleaseIds != null
            && ProductReleaseIds.Split(new[] { ',' }, StringSplitOptions.RemoveEmptyEntries)
                .Any(id => id.Trim().StartsWith("O365", StringComparison.OrdinalIgnoreCase)
                    || id.Trim().StartsWith("Microsoft365", StringComparison.OrdinalIgnoreCase));

        /// <summary>Reads Click-to-Run's configuration. What cannot be read is unknown, and its key goes into <paramref name="unread"/>.</summary>
        public static OfficeBuildInfo Read(IWindowsRegistry registry, ICollection<string>? unread = null)
        {
            return new OfficeBuildInfo(
                registry.TryReadMachine(ClickToRunConfigurationKey, "VersionToReport", unread) as string,
                registry.TryReadMachine(ClickToRunConfigurationKey, "ProductReleaseIds", unread) as string);
        }

        private static int? ParseBuild(string? version)
        {
            if (version == null)
            {
                return null;
            }

            string[] parts = version.Split('.');
            return parts.Length >= 3 && int.TryParse(parts[2], NumberStyles.Integer, CultureInfo.InvariantCulture, out int build)
                ? build
                : (int?)null;
        }
    }
}
