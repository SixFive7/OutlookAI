// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography;
using OutlookAI.Core.AddIn;

namespace OutlookAI.McpServer.Tests.T2;

/// <summary>
/// Guards the person's own signatures: the length and SHA-256 of every file under Outlook's Signatures folder, taken before any
/// test that can touch a signature and compared after. Nothing may differ but names with the prefix "OutlookAI-McpTest-", the
/// only ones a live test may make, change or delete. Any other file that changed, came or went fails the run. When the folder
/// cannot be read, the fixture that asks for it throws, and none of its tests runs.
/// </summary>
public sealed class SignatureDirectorySnapshot
{
    private SignatureDirectorySnapshot(string root, IReadOnlyDictionary<string, string> hashesByRelativePath)
    {
        Root = root;
        HashesByRelativePath = hashesByRelativePath;
    }

    /// <summary>The folder it was taken of.</summary>
    public string Root { get; }

    /// <summary>"length:sha256hex" of every file, subfolders too, by its path below that folder, without regard to case.</summary>
    public IReadOnlyDictionary<string, string> HashesByRelativePath { get; }

    /// <summary>
    /// Takes it. A folder that is not there gives an empty one, so a machine without signatures can be tested. One that cannot
    /// be listed, or a file that cannot be read, throws, and the tests are refused.
    /// </summary>
    public static SignatureDirectorySnapshot Capture(string? directory = null)
    {
        string root = directory ?? SignatureCatalog.DefaultSignatureDirectory;
        Dictionary<string, string> hashes = new(StringComparer.OrdinalIgnoreCase);
        try
        {
            foreach (string file in FilesBelow(root))
            {
                string relative = Path.GetRelativePath(root, file);
                byte[] bytes = File.ReadAllBytes(file);
                hashes[relative] = bytes.Length + ":" + Convert.ToHexString(SHA256.HashData(bytes));
            }
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or NotSupportedException)
        {
            throw new InvalidOperationException(
                "REFUSING to run the signature suite: the Signatures directory snapshot could not be taken ("
                + ex.Message + "). Without the snapshot the real signatures cannot be proven untouched.", ex);
        }

        return new SignatureDirectorySnapshot(root, hashes);
    }

    private static string[] FilesBelow(string root)
    {
        try
        {
            // Not asked with Directory.Exists first, which says no of a folder that is there and may not be looked at.
            return Directory.GetFiles(root, "*", SearchOption.AllDirectories);
        }
        catch (DirectoryNotFoundException)
        {
            return Array.Empty<string>();
        }
    }

    /// <summary>
    /// Every difference with a later one that does not carry the test prefix, by path only. An empty list means that the
    /// person's own signatures are the same byte for byte.
    /// </summary>
    public IReadOnlyList<string> DiffIgnoringTestEntries(SignatureDirectorySnapshot after)
    {
        List<string> problems = new();

        foreach (KeyValuePair<string, string> entry in HashesByRelativePath)
        {
            if (IsTestEntry(entry.Key))
            {
                continue;
            }

            if (!after.HashesByRelativePath.TryGetValue(entry.Key, out string? afterHash))
            {
                problems.Add("REMOVED: " + entry.Key);
            }
            else if (!string.Equals(entry.Value, afterHash, StringComparison.OrdinalIgnoreCase))
            {
                problems.Add("CHANGED: " + entry.Key);
            }
        }

        foreach (string key in after.HashesByRelativePath.Keys)
        {
            if (!IsTestEntry(key) && !HashesByRelativePath.ContainsKey(key))
            {
                problems.Add("ADDED: " + key);
            }
        }

        problems.Sort(StringComparer.OrdinalIgnoreCase);
        return problems;
    }

    /// <summary>
    /// Throws with the whole list of differences when anything without the test prefix changed. Called after the tests, when
    /// the fixture is disposed.
    /// </summary>
    public void VerifyRealSignaturesUntouched()
    {
        IReadOnlyList<string> diff = DiffIgnoringTestEntries(Capture(Root));
        if (diff.Count > 0)
        {
            throw new InvalidOperationException(
                "SIGNATURE GUARD VIOLATION: the Signatures directory changed outside the test prefix '"
                + SignatureCatalog.TestSignaturePrefix + "' during the suite: " + string.Join("; ", diff)
                + ". The user's real signatures must be bit-identical - investigate before running again.");
        }
    }

    /// <summary>True when any part of the path starts with the test prefix.</summary>
    public static bool IsTestEntry(string relativePath)
    {
        foreach (string segment in relativePath.Split(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar))
        {
            if (segment.StartsWith(SignatureCatalog.TestSignaturePrefix, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }
}
