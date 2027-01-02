// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;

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
            return Read(WindowsRegistry.Live, Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData));
        }

        /// <summary>The folder that <paramref name="registry"/> names.</summary>
        public static SignatureFolderInfo Read(IWindowsRegistry registry, string appDataRoaming)
        {
            string? recorded = registry.TryReadText(SignatureFolderLocation.GeneralKeyPath, SignatureFolderLocation.ValueName);
            string path = SignatureFolderLocation.Resolve(appDataRoaming, recorded ?? string.Empty, out bool fromRegistry);
            return new SignatureFolderInfo(path, fromRegistry, string.IsNullOrWhiteSpace(recorded) ? null : recorded);
        }
    }
}
