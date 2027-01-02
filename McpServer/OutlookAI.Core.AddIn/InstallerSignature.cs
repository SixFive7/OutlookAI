// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;

namespace OutlookAI.Core.AddIn
{
    /// <summary>
    /// The check an installer's signature has to pass before the updater runs it. The add-in's <c>UpdateService</c> makes it of every
    /// installer it downloads, and <c>Tools/Publish-Release.ps1</c> of the one it has just signed, so that no release goes out that an
    /// installed OutlookAI would refuse.
    ///
    /// <para>
    /// The installer is signed with a certificate of its own making (CN=OutlookAI). Two things are required: the signature is valid, so
    /// the file was not changed, and the signer is exactly the pinned certificate. Windows trusts no such certificate by itself, so
    /// WinVerifyTrust answers CERT_E_UNTRUSTEDROOT for a valid file, and that answer is accepted beside 0. Every other answer, and every
    /// error, refuses the file: the automatic update then stops, and one by hand still works. Both come from one reading: the certificate
    /// compared is the one WinVerifyTrust checked the signature with, and not one that is looked up in the file a second time.
    /// </para>
    ///
    /// <para>
    /// Written in C# 5, with nothing else of Core: the release script compiles this file alone with Add-Type, which in Windows
    /// PowerShell 5.1 is the compiler of the .NET Framework. So no <c>=&gt;</c> members, no <c>$""</c>, no <c>nameof</c>, no <c>?.</c>,
    /// no <c>?</c> on a reference type and no <c>when</c> on a catch.
    /// </para>
    /// </summary>
    public static class InstallerSignature
    {
        // WinVerifyTrust's answer for a valid signature whose certificate ends in a root this PC does not trust.
        private const int CertEUntrustedRoot = unchecked((int)0x800B0109);

        // For when the call itself fails.
        private const int EFail = unchecked((int)0x80004005);

        private static readonly Guid WinTrustActionGenericVerifyV2 =
            new Guid("00AAC56B-CD44-11D0-8CC2-00C04FC295EE");

        /// <summary>
        /// The whole check of the installer at <paramref name="path"/>: an empty string when it may run, and otherwise why not, in the
        /// words the update line shows.
        /// </summary>
        public static string Refusal(string path, string pinnedThumbprint)
        {
            string signer;
            string refusal = TrustRefusal(WinVerifyTrustFile(path, out signer));
            return refusal.Length != 0 ? refusal : SignerRefusal(signer, pinnedThumbprint);
        }

        /// <summary>The first half: an empty string for 0 and CERT_E_UNTRUSTEDROOT, and the reason for any other answer.</summary>
        public static string TrustRefusal(int trustResult)
        {
            if (trustResult == 0 || trustResult == CertEUntrustedRoot)
            {
                return "";
            }

            return "Installer signature is invalid or missing (0x" + trustResult.ToString("X8", CultureInfo.InvariantCulture) + ").";
        }

        /// <summary>The second half: an empty string when the signer's thumbprint is the pinned one, and the reason when not.</summary>
        public static string SignerRefusal(string signerThumbprint, string pinnedThumbprint)
        {
            if (string.Equals(signerThumbprint, pinnedThumbprint, StringComparison.OrdinalIgnoreCase))
            {
                return "";
            }

            return "Installer was not signed by the expected OutlookAI certificate.";
        }

        /// <summary>WinVerifyTrust's answer alone.</summary>
        public static int WinVerifyTrustFile(string path)
        {
            string signer;
            return WinVerifyTrustFile(path, out signer);
        }

        /// <summary>
        /// WinVerifyTrust's answer for the file at <paramref name="path"/>, asked without a window and without a check for revocation;
        /// E_FAIL (0x80004005) when the call itself fails.
        /// </summary>
        /// <param name="signerThumbprint">The certificate the signature was checked with; empty when there is none.</param>
        public static int WinVerifyTrustFile(string path, out string signerThumbprint)
        {
            signerThumbprint = "";
            WINTRUST_FILE_INFO fileInfo = new WINTRUST_FILE_INFO
            {
                cbStruct = (uint)Marshal.SizeOf(typeof(WINTRUST_FILE_INFO)),
                pcwszFilePath = path,
                hFile = IntPtr.Zero,
                pgKnownSubject = IntPtr.Zero
            };

            IntPtr pFile = Marshal.AllocHGlobal(Marshal.SizeOf(typeof(WINTRUST_FILE_INFO)));
            try
            {
                Marshal.StructureToPtr(fileInfo, pFile, false);

                WINTRUST_DATA data = new WINTRUST_DATA
                {
                    cbStruct = (uint)Marshal.SizeOf(typeof(WINTRUST_DATA)),
                    pPolicyCallbackData = IntPtr.Zero,
                    pSIPClientData = IntPtr.Zero,
                    dwUIChoice = 2,            // WTD_UI_NONE
                    fdwRevocationChecks = 0,   // WTD_REVOKE_NONE
                    dwUnionChoice = 1,         // WTD_CHOICE_FILE
                    pFile = pFile,
                    dwStateAction = 1,         // WTD_STATEACTION_VERIFY
                    hWVTStateData = IntPtr.Zero,
                    pwszURLReference = IntPtr.Zero,
                    dwProvFlags = 0x00000100,  // WTD_SAFER_FLAG
                    dwUIContext = 0,
                    pSignatureSettings = IntPtr.Zero
                };

                try
                {
                    int answer = WinVerifyTrust(IntPtr.Zero, WinTrustActionGenericVerifyV2, ref data);
                    signerThumbprint = SignerOf(data.hWVTStateData);
                    return answer;
                }
                finally
                {
                    // Lets go of what WinVerifyTrust kept for SignerOf.
                    data.dwStateAction = 2;    // WTD_STATEACTION_CLOSE
                    WinVerifyTrust(IntPtr.Zero, WinTrustActionGenericVerifyV2, ref data);
                }
            }
            catch
            {
                // Whatever went wrong here, the file is not verified.
                return EFail;
            }
            finally
            {
                Marshal.DestroyStructure(pFile, typeof(WINTRUST_FILE_INFO));
                Marshal.FreeHGlobal(pFile);
            }
        }

        // The certificate at the head of the first signer's chain, out of what WinVerifyTrust keeps between its two calls. A null anywhere
        // is no signer, and refuses the file.
        private static string SignerOf(IntPtr state)
        {
            IntPtr provider = state == IntPtr.Zero ? IntPtr.Zero : WTHelperProvDataFromStateData(state);
            IntPtr signer = provider == IntPtr.Zero ? IntPtr.Zero : WTHelperGetProvSignerFromChain(provider, 0, false, 0);
            IntPtr certificate = signer == IntPtr.Zero ? IntPtr.Zero : WTHelperGetProvCertFromChain(signer, 0);
            if (certificate == IntPtr.Zero)
            {
                return "";
            }

            // CRYPT_PROVIDER_CERT begins with its size, and the certificate comes next.
            using (X509Certificate2 cert = new X509Certificate2(Marshal.ReadIntPtr(certificate, IntPtr.Size)))
            {
                return cert.Thumbprint;
            }
        }

        // From System32 and nowhere else. Core and the add-in say so for every call they make (CA5392), but an assembly that Add-Type
        // compiles does not.
        [DllImport("wintrust.dll", ExactSpelling = true, CharSet = CharSet.Unicode)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern int WinVerifyTrust(IntPtr hwnd, [MarshalAs(UnmanagedType.LPStruct)] Guid pgActionID, ref WINTRUST_DATA pWVTData);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperProvDataFromStateData(IntPtr hStateData);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperGetProvSignerFromChain(IntPtr pProvData, uint idxSigner, [MarshalAs(UnmanagedType.Bool)] bool fCounterSigner, uint idxCounterSigner);

        [DllImport("wintrust.dll", ExactSpelling = true)]
        [DefaultDllImportSearchPaths(DllImportSearchPath.System32)]
        private static extern IntPtr WTHelperGetProvCertFromChain(IntPtr pSgnr, uint idxCert);

        [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
        private struct WINTRUST_FILE_INFO
        {
            public uint cbStruct;
            [MarshalAs(UnmanagedType.LPWStr)] public string pcwszFilePath;
            public IntPtr hFile;
            public IntPtr pgKnownSubject;
        }

        [StructLayout(LayoutKind.Sequential)]
        private struct WINTRUST_DATA
        {
            public uint cbStruct;
            public IntPtr pPolicyCallbackData;
            public IntPtr pSIPClientData;
            public uint dwUIChoice;
            public uint fdwRevocationChecks;
            public uint dwUnionChoice;
            public IntPtr pFile;
            public uint dwStateAction;
            public IntPtr hWVTStateData;
            public IntPtr pwszURLReference;
            public uint dwProvFlags;
            public uint dwUIContext;
            public IntPtr pSignatureSettings;
        }
    }
}
