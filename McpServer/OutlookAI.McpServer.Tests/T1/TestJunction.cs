// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Makes a directory junction: a link that Windows follows like a folder, and that any account may make, unlike a
/// symbolic link. <c>mklink /J</c> does in one line what the API takes forty for.
/// </summary>
internal static class TestJunction
{
    /// <summary>Makes <paramref name="link"/>, a junction to the folder <paramref name="target"/>, or fails the test.</summary>
    internal static void Make(string link, string target)
    {
        ProcessStartInfo start = new ProcessStartInfo("cmd.exe", "/d /c mklink /J \"" + link + "\" \"" + target + "\"")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        using Process process = Process.Start(start)!;
        string said = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
        process.WaitForExit();
        Assert.True(process.ExitCode == 0 && Directory.Exists(link), "mklink /J failed (exit " + process.ExitCode + "): " + said);
    }

    /// <summary>
    /// Removes the junction itself, when it is there, and never what it leads to. A failure is passed over, as this is
    /// cleaning up.
    /// </summary>
    internal static void Remove(string link)
    {
        try
        {
            if (Directory.Exists(link))
            {
                Directory.Delete(link, recursive: false);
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
