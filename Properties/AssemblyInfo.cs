// SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

using System.Reflection;
using System.Runtime.InteropServices;

[assembly: AssemblyTitle("OutlookAI")]
[assembly: AssemblyDescription("")]
[assembly: AssemblyConfiguration("")]
[assembly: AssemblyCompany("")]
[assembly: AssemblyProduct("OutlookAI")]
[assembly: AssemblyCopyright("Copyright ©  2026")]
[assembly: AssemblyTrademark("")]
[assembly: AssemblyCulture("")]

[assembly: ComVisible(false)]

// The id of this assembly's type library.
[assembly: Guid("78af2871-0ceb-4451-b80d-455552e37c91")]

// Every [DllImport] here loads its DLL from System32 and nowhere else (CA5392). Each one names a DLL of Windows, and without
// this the search starts in the add-in's own folder, where the user's own programs can write.
[assembly: DefaultDllImportSearchPaths(DllImportSearchPath.System32)]

[assembly: AssemblyVersion("99.99.99.0")]
[assembly: AssemblyFileVersion("99.99.99.0")]

