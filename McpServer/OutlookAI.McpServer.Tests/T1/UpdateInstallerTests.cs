// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Diagnostics;
using System.Text;
using System.Text.RegularExpressions;

using Microsoft.Win32;

using OutlookAI.Core.AddIn;
using OutlookAI.McpServer.Tests.T2;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// The installer that an update downloads, once Outlook has closed. Windows PowerShell runs the updater's script here
/// for real, with one program compiled for the test as the installer, another as Outlook, and a registry key and a
/// mutex of the test's own. The script always deletes the installer, which is 48 MB. It starts it only when no setup or
/// uninstall is at work and Outlook is not open again, because setup closes Outlook.
/// </summary>
public sealed class UpdateInstallerTests : IDisposable
{
    /// <summary>
    /// A program that writes its arguments into a file beside it or, without any, runs as long as the file <c>go</c>
    /// stands there.
    /// </summary>
    private const string Source = """
        using System;
        using System.IO;
        using System.Threading;
        class Program
        {
            static void Main(string[] args)
            {
                string own = AppDomain.CurrentDomain.BaseDirectory;
                if (args.Length > 0) File.WriteAllText(Path.Combine(own, "ran.txt"), string.Join(" ", args));
                while (args.Length == 0 && File.Exists(Path.Combine(own, "go"))) Thread.Sleep(50);
            }
        }
        """;

    private readonly string _id = Guid.NewGuid().ToString("N");
    private readonly string _folder;
    private readonly string _installer;
    private readonly string _outlook;

    public UpdateInstallerTests()
    {
        // A user's folder can have these apostrophes, and PowerShell takes the typographic ones for the plain one.
        _folder = Path.Combine(Path.GetTempPath(), "OutlookAI-UpdateInstallerTests-" + _id, "O'Brien \u2018a\u2019 \u201Ab\u201B");
        Directory.CreateDirectory(_folder);
        _installer = Path.Combine(_folder, UpdateInstaller.NewName());
        _outlook = Path.Combine(_folder, "o" + _id + ".exe");
        string source = Path.Combine(_folder, "standin.cs");
        File.WriteAllText(source, Source);
        ClaudeCliStandIn.Compile(source, _outlook);
        // Inno Setup fills the version up with spaces.
        string installerSource = Path.Combine(_folder, "standin-installer.cs");
        File.WriteAllText(installerSource, Source.Replace("class Program", "[assembly: System.Reflection.AssemblyInformationalVersion(\"3.10.0.1900          \")]\nclass Program", StringComparison.Ordinal));
        ClaudeCliStandIn.Compile(installerSource, _installer);
        File.WriteAllText(Path.Combine(_folder, "go"), "");
        SetInstalled("3.9.0.2000");
    }

    public void Dispose()
    {
        File.Delete(Path.Combine(_folder, "go"));
        Registry.CurrentUser.DeleteSubKeyTree(Key, throwOnMissingSubKey: false);
        ScratchFiles.TryDeleteTree(Path.GetDirectoryName(_folder)!);
    }

    private string Key => @"Software\OutlookAI-UpdateInstallerTests-" + _id;

    private void SetInstalled(string version)
    {
        using RegistryKey key = Registry.CurrentUser.CreateSubKey(Key);
        key.SetValue("DisplayVersion", version);
    }

    private string MutexName => "OutlookAI-UpdateInstallerTests-" + _id;

    private string Ran => Path.Combine(_folder, "ran.txt");

    private string Up => Path.Combine(_folder, "up.txt");

    private Process StartOutlook() => Process.Start(new ProcessStartInfo(_outlook) { UseShellExecute = false, CreateNoWindow = true })!;

    /// <summary>
    /// The script as the updater starts it, after one line that shows that Windows PowerShell has started.
    /// </summary>
    private Process StartScript()
    {
        string script = "Set-Content -LiteralPath '" + Regex.Replace(Up, "['\u2018-\u201B]", "$0$0") + "' -Value ''\n" + UpdateInstaller.Script(_installer, Path.GetFileNameWithoutExtension(_outlook), @"HKCU:\" + Key, MutexName);
        var start = new ProcessStartInfo(Path.Combine(Environment.SystemDirectory, "WindowsPowerShell", "v1.0", "powershell.exe"),
            "-WindowStyle Hidden -ExecutionPolicy Bypass -EncodedCommand " + Convert.ToBase64String(Encoding.Unicode.GetBytes(script)))
        {
            UseShellExecute = false,
            CreateNoWindow = true,
        };
        return Process.Start(start)!;
    }

    private void AssertItWaitsForOutlook(Process script)
    {
        Assert.True(SpinWait.SpinUntil(() => File.Exists(Up), 90_000), "Windows PowerShell did not come up");
        Assert.False(script.WaitForExit(4_000), "it did not wait for Outlook");
    }

    private static void AwaitEnd(Process script)
    {
        using (script)
        {
            bool ended = script.WaitForExit(90_000);
            if (!ended)
                script.Kill();
            Assert.True(ended, "the script did not end");
        }
    }

    [Fact]
    public void OnceOutlookHasClosed_TheInstallerRunsSilentlyAndItsFileGoes()
    {
        using Process outlook = StartOutlook();
        Process script = StartScript();
        AssertItWaitsForOutlook(script);
        Assert.False(File.Exists(Ran));

        File.Delete(Path.Combine(_folder, "go"));
        AwaitEnd(script);

        Assert.Equal("/SILENT /SP- /NOCANCEL /NORESTART /NORESTARTAPPLICATIONS", File.ReadAllText(Ran));
        Assert.False(File.Exists(_installer), "the installer stays behind");
    }

    [Fact]
    public void WithOutlookAIUninstalledMeanwhile_NothingRunsAndTheFileGoes()
    {
        Registry.CurrentUser.DeleteSubKeyTree(Key);

        AwaitEnd(StartScript());

        Assert.False(File.Exists(Ran), "an uninstalled OutlookAI was installed again");
        Assert.False(File.Exists(_installer), "the installer stays behind");
    }

    /// <summary>
    /// The script waits for as long as Outlook stays open, and a person can install a release meanwhile. The update
    /// must not go over it with the same version or an older one.
    /// </summary>
    [Theory]
    [InlineData("3.10.0.1900")]
    [InlineData("3.10.0.1901")]
    [InlineData("4.0.0.1")]
    [InlineData("not a version")]
    public void WithThisVersionOrANewerOneInstalledMeanwhile_NothingRunsAndTheFileGoes(string installed)
    {
        SetInstalled(installed);

        AwaitEnd(StartScript());

        Assert.False(File.Exists(Ran), "an update was installed over " + installed);
        Assert.False(File.Exists(_installer), "the installer stays behind");
    }

    /// <summary>
    /// Inno Setup names the key after the AppId in its script, where the first brace is written twice.
    /// </summary>
    [Fact]
    public void TheInstalledVersionIsReadWhereSetupWritesIt()
    {
        string id = Assert.Single(InstallerScript.Section(InstallerScript.Text(), "Setup"), l => l.StartsWith("AppId=", StringComparison.Ordinal));

        Assert.EndsWith(@"\Uninstall\" + id["AppId={".Length..] + "_is1", UpdateInstaller.UninstallKey, StringComparison.Ordinal);
    }

    [Fact]
    public void WhileSetupOrTheUninstallerIsAtWork_NothingRunsAndTheFileGoes()
    {
        using var setup = new Mutex(false, MutexName);

        AwaitEnd(StartScript());

        Assert.False(File.Exists(Ran), "setup was started beside the one that is at work");
        Assert.False(File.Exists(_installer), "the installer stays behind");
    }

    [Fact]
    public void WithOutlookOpenAgain_NothingRunsAndTheFileGoes()
    {
        using Process first = StartOutlook();
        Process script = StartScript();
        AssertItWaitsForOutlook(script);

        // Only the first one ends, and the second runs before the script looks again.
        first.Kill();
        first.WaitForExit();
        using Process second = StartOutlook();
        AwaitEnd(script);

        Assert.False(second.HasExited);
        Assert.False(File.Exists(Ran), "setup was started while Outlook is open");
        Assert.False(File.Exists(_installer), "the installer stays behind");
    }

    /// <summary>
    /// A download first deletes the files that earlier ones left, and knows them by their name alone.
    /// </summary>
    [Fact]
    public void ADownloadsNameIsKnownAgain_AndNobodyElsesFileHasIt()
    {
        for (int i = 0; i < 50; i++)
            Assert.True(UpdateInstaller.IsName(UpdateInstaller.NewName()));

        foreach (string other in new[]
        {
            "OutlookAI-v3.2.0.1900.exe", "OutlookAI-v3.1.0.325.exe", "OutlookAI-abcdefgh.ijk.exe.part", "MyOutlookAI-abcdefgh.ijk.exe",
            "OutlookAI-ABCDEFGH.IJK.exe", "OutlookAI-abcdefgh.exe", "OutlookAI-abcdefgh.ijk.exe\n",
        })
        {
            Assert.False(UpdateInstaller.IsName(other), other);
        }
    }

    /// <summary>
    /// An update that was refused, because a program had OutlookAI's files open, leaves its installer, and the next one
    /// is made from it. Otherwise every start of Outlook would download the same 48 MB while that program stays open.
    /// Inno Setup fills the version up with spaces.
    /// </summary>
    [Fact]
    public void TheInstallerThatARefusedUpdateLeftIsTakenForItsOwnReleaseAlone()
    {
        string source = Path.Combine(_folder, "versioned.cs");
        string kept = Path.Combine(_folder, "Setup.update.exe");
        File.WriteAllText(source, "[assembly: System.Reflection.AssemblyInformationalVersion(\"3.2.0.1900          \")] class P { static void Main() { } }");
        ClaudeCliStandIn.Compile(source, kept);

        Assert.True(UpdateInstaller.Installs(kept, new Version(3, 2, 0, 1900)));
        Assert.False(UpdateInstaller.Installs(kept, new Version(3, 2, 0, 1901)));
        Assert.False(UpdateInstaller.Installs(source, new Version(3, 2, 0, 1900)), "a file without a version");
        Assert.False(UpdateInstaller.Installs(kept + ".gone", new Version(3, 2, 0, 1900)));
    }

    /// <summary>The build VM cannot build the add-in, so its half is read from its source.</summary>
    [Fact]
    public void TheUpdaterDownloadsUnderThatName_RunsThatScript_AndShowsTheReleasesOwnNumber()
    {
        string[] lines = SourceText.Lines(SourceText.OfType("Services/UpdateService"));
        string Body(string member) => SourceText.CodeOnly(SourceText.MemberBody(lines, member, "        ", "Services/UpdateService"));
        string check = Body("private static async Task CheckForUpdateAsync(");
        string remove = Body("private static void RemoveEarlierDownloads(");
        string refused = Body("private static bool CopyRefusedInstaller(");

        Assert.Matches(@"RemoveEarlierDownloads\(\);\s+tempPath = Path\.Combine\(Path\.GetTempPath\(\), UpdateInstaller\.NewName\(\)\);", check);
        // A copy that is not whole, or was changed, is not used: then the installer is downloaded.
        Assert.Matches(@"if \(!CopyRefusedInstaller\(rv, tempPath\)\)\s*\{\s*using \(var downloadCts", check);
        Assert.Matches(@"File\.Copy\(UpdateInstaller\.RefusedCopy, target\);\s+return InstallerSignature\.Refusal\(target, ExpectedCertThumbprint\)\.Length == 0;", refused);
        Assert.Contains("Encoding.Unicode.GetBytes(UpdateInstaller.Script(tempPath))", check, StringComparison.Ordinal);
        Assert.Matches(@"if \(!UpdateInstaller\.IsName\(Path\.GetFileName\(file\)\)\)\s+continue;\s+try \{ File\.Delete\(file\); \}", remove);
        // remoteVersion has a 0 as its fourth part, which is the number of no release.
        Assert.DoesNotContain("v{remoteVersion}", check, StringComparison.Ordinal);
        Assert.Equal(2, Regex.Matches(check, Regex.Escape("$\"") + @"[^""]*v\{rv\}").Count);
    }
}
