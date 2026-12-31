# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

# Read only, NOT elevated, on this PC: what Windows Search tells an ordinary program about itself, and how long asking takes.
# No query of the index, no mail; an address being indexed is reduced to its scheme.
$src = [IO.File]::ReadAllText((Join-Path $PSScriptRoot '..\..\..\Testbed\guest\SearchCrawlScope.cs')) -replace '(?m)^#nullable.*$', ''
Add-Type -TypeDefinition ($src + @'
namespace Probe {
  using System; using System.Runtime.InteropServices; using OutlookAI.Testbed.SearchScope;
  public static class P {
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr OpenSCManager(string m, string d, uint a);
    [DllImport("advapi32.dll", CharSet = CharSet.Unicode, SetLastError = true)] static extern IntPtr OpenService(IntPtr m, string n, uint a);
    public static string Access(uint a) { IntPtr m = OpenSCManager(null, null, 1); IntPtr s = OpenService(m, "WSearch", a); return s == IntPtr.Zero ? "refused, error " + Marshal.GetLastWin32Error() : "granted"; }
    public static string Read() {
      Type t = Type.GetTypeFromCLSID(new Guid(SearchApiGuids.CLSID_CSearchManager), true); ISearchManager m = (ISearchManager)Activator.CreateInstance(t); ISearchCatalogManager c; int hr = m.GetCatalog("SystemIndex", out c);
      int st, pr, a, b, h, n; uint ct, dt, us; string u; string r = "";
      hr = c.GetCatalogStatus(out st, out pr); r += "GetCatalogStatus 0x" + hr.ToString("X8") + " status " + st + " paused " + pr;
      hr = c.NumberOfItemsToIndex(out a, out b, out h); r += " | NumberOfItemsToIndex 0x" + hr.ToString("X8") + " " + a + "/" + b + "/" + h;
      hr = c.NumberOfItems(out n); r += " | NumberOfItems 0x" + hr.ToString("X8");
      hr = c.URLBeingIndexed(out u); r += " | URLBeingIndexed 0x" + hr.ToString("X8") + " " + (string.IsNullOrEmpty(u) ? "(empty)" : u.Split(':')[0] + ":");
      hr = c.get_ConnectTimeout(out ct); r += " | ConnectTimeout 0x" + hr.ToString("X8") + " " + ct; hr = c.get_DataTimeout(out dt); r += " | DataTimeout 0x" + hr.ToString("X8") + " " + dt;
      hr = c.GetURLIndexingState("file:///C:\\no-such-folder\\x.txt", out us); r += " | GetURLIndexingState 0x" + hr.ToString("X8") + " " + us;
      return r;
    }
  }
}
'@)
"elevated $(([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator))"
$s = Get-Service WSearch; "service $($s.Status), start $($s.StartType), can pause $($s.CanPauseAndContinue), can stop $($s.CanStop)"
"right to stop it: $([Probe.P]::Access(0x20)); to start it: $([Probe.P]::Access(0x10)); to pause it: $([Probe.P]::Access(0x40)); to read its status: $([Probe.P]::Access(0x04))"
for ($i = 0; $i -lt 12; $i++) { $w = [Diagnostics.Stopwatch]::StartNew(); $r = [Probe.P]::Read(); "$([DateTime]::Now.ToString('HH:mm:ss')) $($w.ElapsedMilliseconds) ms $r"; Start-Sleep 2 }
$g = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows Search\Gathering Manager'
$g.PSObject.Properties | Where-Object { $_.Name -match 'time|retry|back|max|filter' } | ForEach-Object { "  Gathering Manager\$($_.Name) = $($_.Value)" }
"recovery actions of the service:"; & sc.exe qfailure WSearch
