// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Removes a test's own scratch files and folders as far as that goes: a file a virus scanner still holds, or a folder
/// Windows does not let go of yet, stays behind and fails no test whose result is there already. .NET's recursive delete
/// removes a junction or a symbolic link as a link, and never follows it.
/// </summary>
internal static class ScratchFiles
{
    internal static void TryDeleteFile(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }

    internal static void TryDeleteTree(string path)
    {
        try
        {
            if (Directory.Exists(path))
            {
                Directory.Delete(path, recursive: true);
            }
        }
        catch (IOException)
        {
        }
        catch (UnauthorizedAccessException)
        {
        }
    }
}
