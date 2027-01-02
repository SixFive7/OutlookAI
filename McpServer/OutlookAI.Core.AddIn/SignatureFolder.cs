// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Collections.Generic;

namespace OutlookAI.Core.AddIn
{
    /// <summary>Where the signature files are, and why there (list_signatures' <c>folder</c>).</summary>
    public sealed class SignatureFolderInfo
    {
        public SignatureFolderInfo(string path, bool fromRegistry, string? recordedValue)
        {
            Path = path;
            FromRegistry = fromRegistry;
            RecordedValue = recordedValue;
        }

        public string Path { get; }

        /// <summary>True when Outlook's recorded <c>Common\General\Signatures</c> value named it; false for the default.</summary>
        public bool FromRegistry { get; }

        public string? RecordedValue { get; }
    }

    /// <summary>The signature folder by the value Outlook records (<see cref="SignatureFolderLocation"/>), read on every call.</summary>
    public static class SignatureFolder
    {
        public static string CurrentPath => Current().Path;

        public static SignatureFolderInfo Current()
        {
            return Read(WindowsRegistry.Live, AppDataFolders.Roaming);
        }

        /// <summary>
        /// The folder that <paramref name="registry"/> names. When Windows refuses the key it is the default one, and the key goes
        /// into <paramref name="unread"/>.
        /// </summary>
        public static SignatureFolderInfo Read(IWindowsRegistry registry, string appDataRoaming, ICollection<string>? unread = null)
        {
            string? recorded = registry.TryRead(SignatureFolderLocation.GeneralKeyPath, SignatureFolderLocation.ValueName, unread) as string;
            string path = SignatureFolderLocation.Resolve(appDataRoaming, recorded ?? string.Empty, out bool fromRegistry);
            return new SignatureFolderInfo(path, fromRegistry, string.IsNullOrWhiteSpace(recorded) ? null : recorded);
        }
    }
}
