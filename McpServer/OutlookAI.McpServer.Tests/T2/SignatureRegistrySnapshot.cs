// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Guards the person's signature settings: every registry value that decides which signature Outlook uses, taken before any
/// live test that can touch a signature and compared after. A test may change one only when it puts it back.
/// <see cref="SignatureDirectorySnapshot"/> does the same for the files.
/// <para>
/// For the Office version that is installed it covers the name of the default profile; the folder value
/// (<c>Common\General\Signatures</c>); <c>DisableSignatures</c>, <c>NewSignature</c> and <c>ReplySignature</c> under
/// <c>MailSettings</c>, in the preference and in both policy copies; the switches for roaming signatures under
/// <c>Outlook\Setup</c> and its policy copy; and <c>New Signature</c> and <c>Reply-Forward Signature</c> on every entry of
/// every profile. That is accounts, data files and address books alike, because a write that goes by the name can land on a
/// data file in place of its account. Values are compared as they stand, by kind and SHA-256, and reported by path only.
/// </para>
/// <para>When the values cannot be read, the tests are refused.</para>
/// </summary>
public sealed class SignatureRegistrySnapshot
{
    private SignatureRegistrySnapshot(IReadOnlyDictionary<string, string> values)
    {
        Values = values;
    }

    /// <summary>"kind:sha256" of every covered value that exists, by "HKCU\path|value name", without regard to case.</summary>
    public IReadOnlyDictionary<string, string> Values { get; }

    /// <summary>The keys and value names it covers outside the profiles, which are listed when it is taken.</summary>
    public static IReadOnlyList<(string Key, string Value)> FixedLocations()
    {
        List<(string Key, string Value)> locations = new()
        {
            (OutlookProfileRegistry.OutlookRootKeyPath, OutlookProfileRegistry.DefaultProfileValueName),
            (SignatureFolderLocation.GeneralKeyPath, SignatureFolderLocation.ValueName),
        };
        foreach (SignaturePolicySource source in new[] { SignaturePolicySource.Preference, SignaturePolicySource.GroupPolicy, SignaturePolicySource.CloudPolicy })
        {
            string key = SignaturePolicy.KeyPath(source);
            locations.Add((key, SignaturePolicy.DisableSignaturesValueName));
            locations.Add((key, SignaturePolicy.NewSignatureValueName));
            locations.Add((key, SignaturePolicy.ReplySignatureValueName));
        }

        foreach (string key in SignatureRoaming.SwitchKeyPaths())
        {
            locations.Add((key, SignatureRoaming.DisableValueName));
            locations.Add((key, SignatureRoaming.DisableTemporaryToggleValueName));
        }

        return locations;
    }

    /// <summary>Takes it from the registry. Throws when that cannot be read, which refuses the tests.</summary>
    public static SignatureRegistrySnapshot Capture()
    {
        try
        {
            return Capture(ReadLive());
        }
        catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException)
        {
            throw new InvalidOperationException(
                "REFUSING to run the signature suite: the signature registry snapshot could not be taken (" + ex.Message
                + "). Without it the user's signature settings cannot be proven untouched.", ex);
        }
    }

    /// <summary>Takes it from any source of key, value name and value, for T1.</summary>
    public static SignatureRegistrySnapshot Capture(IEnumerable<(string Key, string ValueName, (RegistryValueKind Kind, object Data)? Value)> values)
    {
        Dictionary<string, string> captured = new(StringComparer.OrdinalIgnoreCase);
        foreach ((string key, string valueName, (RegistryValueKind Kind, object Data)? value) in values)
        {
            if (value is { } there)
            {
                captured["HKCU\\" + key + "|" + valueName] = Fingerprint(there.Kind, there.Data);
            }
        }

        return new SignatureRegistrySnapshot(captured);
    }

    /// <summary>Every difference with a later one, by path: CHANGED, ADDED or REMOVED. Empty when nothing was touched.</summary>
    public IReadOnlyList<string> Diff(SignatureRegistrySnapshot after)
    {
        List<string> problems = new();
        foreach (KeyValuePair<string, string> entry in Values)
        {
            if (!after.Values.TryGetValue(entry.Key, out string? now))
            {
                problems.Add("REMOVED: " + entry.Key);
            }
            else if (!string.Equals(entry.Value, now, StringComparison.Ordinal))
            {
                problems.Add("CHANGED: " + entry.Key);
            }
        }

        foreach (string key in after.Values.Keys)
        {
            if (!Values.ContainsKey(key))
            {
                problems.Add("ADDED: " + key);
            }
        }

        problems.Sort(StringComparer.OrdinalIgnoreCase);
        return problems;
    }

    /// <summary>Takes it again and throws on any difference. Called after the tests, when the fixture is disposed.</summary>
    public void VerifySettingsUntouched()
    {
        IReadOnlyList<string> diff = Diff(Capture());
        if (diff.Count > 0)
        {
            throw new InvalidOperationException(
                "SIGNATURE REGISTRY GUARD VIOLATION: signature settings changed during the suite and were not put back: "
                + string.Join("; ", diff) + ". Outlook may now insert another signature than the user chose - investigate "
                + "and restore before running again.");
        }
    }

    private static List<(string Key, string ValueName, (RegistryValueKind Kind, object Data)? Value)> ReadLive()
    {
        List<(string, string, (RegistryValueKind, object)?)> values = new();
        foreach ((string key, string valueName) in FixedLocations())
        {
            using RegistryKey? opened = Registry.CurrentUser.OpenSubKey(key, writable: false);
            values.Add((key, valueName, RawRegistryValues.Raw(opened, valueName)));
        }

        string profilesPath = OutlookProfileRegistry.OutlookRootKeyPath + "\\" + OutlookProfileRegistry.ProfilesSubKeyName;
        using RegistryKey? profiles = Registry.CurrentUser.OpenSubKey(profilesPath, writable: false);
        foreach (string profile in profiles?.GetSubKeyNames() ?? Array.Empty<string>())
        {
            string accountsPath = profilesPath + "\\" + profile + "\\" + OutlookProfileRegistry.AccountsSubKeyName;
            using RegistryKey? accounts = Registry.CurrentUser.OpenSubKey(accountsPath, writable: false);
            foreach (string entry in accounts?.GetSubKeyNames() ?? Array.Empty<string>())
            {
                using RegistryKey? opened = accounts!.OpenSubKey(entry, writable: false);
                foreach (string valueName in new[] { ProfileAccountEntries.NewSignatureValueName, ProfileAccountEntries.ReplyForwardSignatureValueName })
                {
                    values.Add((accountsPath + "\\" + entry, valueName, RawRegistryValues.Raw(opened, valueName)));
                }
            }
        }

        return values;
    }

    private static string Fingerprint(RegistryValueKind kind, object value)
    {
        byte[] bytes = value switch
        {
            byte[] binary => binary,
            string text => Encoding.UTF8.GetBytes(text),
            string[] multi => Encoding.UTF8.GetBytes(string.Join("\0", multi)),
            _ => Encoding.UTF8.GetBytes(Convert.ToString(value, System.Globalization.CultureInfo.InvariantCulture) ?? string.Empty),
        };
        return kind + ":" + Convert.ToHexString(SHA256.HashData(bytes));
    }
}
