// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Security.Cryptography.X509Certificates;
using System.Text.RegularExpressions;

using Xunit;

namespace OutlookAI.McpServer.Tests.T1;

/// <summary>
/// Setup removes the certificate that signed v1.0.0.1 to v2.3.1.111, whose private key became public, so that anybody can
/// sign with it. Read out of <c>Installer.iss</c>, whose Pascal runs nowhere in this suite.
/// <para>
/// It goes by its thumbprint from every trust store setup can write to. It is never added to Disallowed on somebody's PC, and
/// no copy of it is in setup or in the repository, because its subject names a computer and a person.
/// </para>
/// </summary>
public sealed class InstallerCompromisedCertificateTests
{
    private const string Thumbprint = "E205060633DD7062D4F90033130542948A69D068";

    [Fact]
    public void TheCertificateIsNamedByItsThumbprintAlone_WrittenOnceInTheInstaller()
    {
        string iss = InstallerScript.Text();

        Assert.Equal(Thumbprint, InstallerScript.Define(iss, "CompromisedCertThumbprint"));
        // Written once, so no use of it can have another value.
        Assert.Single(Regex.Matches(iss, Thumbprint, RegexOptions.IgnoreCase));
        string delete = InstallerScript.Routine(iss, "procedure", "DeleteCompromisedCertificate");
        Assert.Contains("'-delstore ' + Store + ' {#CompromisedCertThumbprint}'", delete);
        Assert.Contains("'-store ' + Store + ' {#CompromisedCertThumbprint}'", delete);
    }

    [Fact]
    public void ItIsRemovedFromEveryTrustStore_TheUsersAlways_TheComputersWhenSetupCanWriteThem()
    {
        string iss = InstallerScript.Text();

        Assert.Equal(new[] { "TrustedPublisher", "TrustedPeople", "CA", "Root" }, InstallerScript.Define(iss, "CompromisedCertUserStores").Split(' '));
        Assert.Equal(new[] { "TrustedPublisher", "TrustedPeople", "CA", "AuthRoot", "Root" }, InstallerScript.Define(iss, "CompromisedCertMachineStores").Split(' '));

        string remove = InstallerScript.Routine(iss, "procedure", "RemoveCompromisedCertificate");
        Assert.Contains("DeleteCompromisedCertificateFromStores('-user ', '{#CompromisedCertUserStores}');", remove);
        Assert.Matches(@"if IsAdmin then\s+DeleteCompromisedCertificateFromStores\('', '\{#CompromisedCertMachineStores\}'\);", remove);
    }

    [Fact]
    public void TheComputersRootStoresAreChangedOnlyWhenTheCertificateIsInThem_AndNeverWaitedOn()
    {
        string delete = InstallerScript.Routine(InstallerScript.Text(), "procedure", "DeleteCompromisedCertificate");

        Assert.Matches(@"if \(Store = 'Root'\) or \(Store = 'AuthRoot'\) then", delete);
        Assert.Matches(@"if ResultCode <> 0 then\s+exit;\s+Wait := ewNoWait;", delete);
        Assert.Contains("Wait := ewWaitUntilTerminated;", delete);
    }

    /// <summary>
    /// Windows asks before anything leaves a person's Root store ("Do you want to DELETE the following certificate from the Root
    /// Store?", with No as the default), and certutil waits for the answer, also when it was started hidden: after two minutes it
    /// still waited. So setup asks only when the certificate is in the person's own Root store, explains it first, and in a silent
    /// run, which every update by itself is, neither asks nor waits.
    /// </summary>
    [Fact]
    public void TheUsersRootStoreIsAskedOnlyWhenTheCertificateIsInIt_AfterOneSentence_AndNeverOnASilentRun()
    {
        string iss = InstallerScript.Text();
        string delete = InstallerScript.Routine(iss, "procedure", "DeleteCompromisedCertificate");
        string userRoot = InstallerScript.Routine(iss, "procedure", "RemoveCompromisedCertificateFromUserRoot");

        Assert.Matches(@"if \(Scope = '-user '\) and \(Store = 'Root'\) then\s+begin\s+RemoveCompromisedCertificateFromUserRoot;\s+exit;\s+end;", delete);
        // In the person's own store: the key where certutil -user -addstore Root puts it. Their view of Root lists the computer's
        // certificates too.
        Assert.Matches(@"(?m)^\s*UserRootCertificateKey = 'Software\\Microsoft\\SystemCertificates\\Root\\Certificates\\\{#CompromisedCertThumbprint\}';\r?$", iss);
        Assert.Matches(@"^procedure RemoveCompromisedCertificateFromUserRoot;\s+var\s+ResultCode: Integer;\s+Silent: Boolean;\s+begin\s+if not RegKeyExists\(HKCU, UserRootCertificateKey\) then\s+exit;", userRoot);
        Assert.Matches(@"if IsUninstaller then\s+Silent := UninstallSilent\s+else\s+Silent := WizardSilent;", userRoot);

        // A silent run leaves before anything is shown or started.
        Match silent = Regex.Match(userRoot, @"if Silent then\s+begin(?<body>.*?)\s+exit;\s+end;", RegexOptions.Singleline);
        Assert.True(silent.Success, "no silent branch that exits");
        Assert.DoesNotContain("MsgBox", silent.Groups["body"].Value);
        Assert.DoesNotContain("Exec", silent.Groups["body"].Value);

        // Then the reason, then Windows' question, waited for.
        int explain = userRoot.IndexOf("MsgBox(", StringComparison.Ordinal);
        int ask = userRoot.IndexOf("Exec(ExpandConstant('{sys}\\certutil.exe'), '-user -delstore Root {#CompromisedCertThumbprint}', '', SW_HIDE, ewWaitUntilTerminated, ResultCode)", StringComparison.Ordinal);
        Assert.True(explain > silent.Index && ask > explain, "the explanation does not come between the silent branch and the question");
        Match message = Regex.Match(userRoot, @"MsgBox\('(?<text>(?:[^']|'')*)' \+ Copy\('\{#CompromisedCertThumbprint\}', 1, 8\) \+ '(?<rest>(?:[^']|'')*)', mbInformation, MB_OK\);");
        Assert.True(message.Success, "the explanation is not a MsgBox naming the thumbprint's first eight digits");
        string sentence = message.Groups["text"].Value + Thumbprint.Substring(0, 8) + message.Groups["rest"].Value;
        Assert.EndsWith(".", sentence, StringComparison.Ordinal);
        Assert.Contains("Root Certificate Store", sentence, StringComparison.Ordinal);
        Assert.Matches(@"\bYes\b", sentence);
    }

    [Fact]
    public void EveryInstallUpdateAndUninstallRunsIt()
    {
        string iss = InstallerScript.Text();

        Assert.Contains("RemoveCompromisedCertificate;", InstallerScript.Routine(iss, "procedure", "CurStepChanged"));
        Assert.Matches(@"if CurUninstallStep = usUninstall then\s+begin(?:\s+(?:\w+;|//[^\n]*))*\s+RemoveCompromisedCertificate;", InstallerScript.Routine(iss, "procedure", "CurUninstallStepChanged"));
    }

    [Fact]
    public void NothingIsEverAddedToDisallowed_AndTheOneStoreAddedToIsTrustedPublisher()
    {
        string iss = InstallerScript.Text();

        Assert.DoesNotMatch(@"(?i)addstore\s+Disallowed", iss);
        Assert.Equal(new[] { "TrustedPublisher" },
                     Regex.Matches(iss, @"-addstore\s+(\w+)").Select(m => m.Groups[1].Value).Distinct().ToArray());
    }

    [Fact]
    public void NoReleaseIsSignedWithIt_AndTheUpdaterAcceptsNothingSignedWithIt()
    {
        string root = RepoPaths.RepoRoot();

        Assert.DoesNotContain(Thumbprint, File.ReadAllText(Path.Combine(root, "OutlookAI.csproj")), StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain(Thumbprint, SourceText.OfType("Services/UpdateService"), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void TheRepositoryHoldsNoCopyOfIt()
    {
        string root = RepoPaths.RepoRoot();
        var excluded = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { "bin", "obj", ".git", ".work", ".claude", ".vs", "node_modules", "TestResults" };
        var certificateFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".cer", ".crt", ".der" };
        var bundleOrKeyFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".pfx", ".p12", ".p7b", ".p7c", ".sst", ".spc", ".pvk" };
        var problems = new List<string>();
        int read = 0;

        foreach (string file in Files(root, excluded))
        {
            string relative = Path.GetRelativePath(root, file);
            string extension = Path.GetExtension(file);
            if (bundleOrKeyFiles.Contains(extension))
            {
                // A key or a bundle cannot be read here without its password, and has no place in a public repository.
                problems.Add(relative + ": a certificate bundle or private key file");
                continue;
            }

            var info = new FileInfo(file);
            if (info.Length > 4 * 1024 * 1024)
                continue;
            byte[] bytes = File.ReadAllBytes(file);
            read++;
            if (certificateFiles.Contains(extension) && !LooksLikePem(bytes))
            {
                if (ThumbprintOf(bytes) is string thumbprint && string.Equals(thumbprint, Thumbprint, StringComparison.OrdinalIgnoreCase))
                    problems.Add(relative + ": IS the compromised certificate");
                continue;
            }

            // PEM anywhere: a .pem file, a .cer in text form, or a certificate pasted into a script.
            string text = System.Text.Encoding.ASCII.GetString(bytes);
            foreach (Match block in Regex.Matches(text, "-----BEGIN CERTIFICATE-----(.*?)-----END CERTIFICATE-----", RegexOptions.Singleline))
            {
                byte[] der;
                try
                {
                    der = Convert.FromBase64String(Regex.Replace(block.Groups[1].Value, @"[^A-Za-z0-9+/=]", string.Empty));
                }
                catch (FormatException)
                {
                    continue;
                }
                if (ThumbprintOf(der) is string thumbprint && string.Equals(thumbprint, Thumbprint, StringComparison.OrdinalIgnoreCase))
                    problems.Add(relative + ": holds the compromised certificate as PEM");
            }
        }

        Assert.True(problems.Count == 0, string.Join(Environment.NewLine, problems));
        Assert.True(read > 500, "only " + read + " files were read, so this test looked at next to nothing");
    }

    private static IEnumerable<string> Files(string directory, HashSet<string> excluded)
    {
        foreach (string file in Directory.EnumerateFiles(directory))
            yield return file;
        foreach (string sub in Directory.EnumerateDirectories(directory))
        {
            if (excluded.Contains(Path.GetFileName(sub)))
                continue;
            foreach (string file in Files(sub, excluded))
                yield return file;
        }
    }

    private static bool LooksLikePem(byte[] bytes) =>
        System.Text.Encoding.ASCII.GetString(bytes, 0, Math.Min(bytes.Length, 64)).Contains("-----BEGIN", StringComparison.Ordinal);

    /// <summary>The SHA-1 thumbprint of a DER certificate, or null for bytes that are not one.</summary>
    private static string? ThumbprintOf(byte[] der)
    {
        try
        {
            using X509Certificate2 certificate = X509CertificateLoader.LoadCertificate(der);
            return certificate.Thumbprint;
        }
        catch (System.Security.Cryptography.CryptographicException)
        {
            return null;
        }
    }
}
