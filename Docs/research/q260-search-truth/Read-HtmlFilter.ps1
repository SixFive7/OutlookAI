# SPDX-License-Identifier: LicenseRef-OutlookAI-FSL-1.1-MIT-5yr

# What Windows' own HTML reader (the IFilter the indexer hands HTML to) makes of a fragment: its text, chunk by chunk.
# Reads files it writes itself; no mail, no index, no Outlook.
param([string] $Dir = (Join-Path ([IO.Path]::GetTempPath()) 'q260-html'))
New-Item -ItemType Directory -Force -Path $Dir | Out-Null
Add-Type -TypeDefinition @'
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public static class HtmlReader {
  [StructLayout(LayoutKind.Sequential)] struct PropSpec { public uint Kind; public IntPtr Value; }
  [StructLayout(LayoutKind.Sequential)] struct FullPropSpec { public Guid Set; public PropSpec Prop; }
  [StructLayout(LayoutKind.Sequential)] struct StatChunk { public uint Id; public uint BreakType; public uint Flags; public uint Locale; public FullPropSpec Attribute; public uint Source; public uint Start; public uint Length; }
  [ComImport, Guid("89BCB740-6119-101A-BCB7-00DD010655AF"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
  interface IFilter {
    [PreserveSig] int Init(uint flags, uint count, IntPtr attributes, out uint pdwFlags);
    [PreserveSig] int GetChunk(out StatChunk stat);
    [PreserveSig] int GetText(ref uint count, [Out, MarshalAs(UnmanagedType.LPArray, SizeParamIndex = 0)] char[] buffer);
    [PreserveSig] int GetValue(out IntPtr value);
    [PreserveSig] int BindRegion(IntPtr origPos, ref Guid riid, ref object ppunk);
  }
  [DllImport("query.dll", CharSet = CharSet.Unicode)] static extern int LoadIFilter(string path, IntPtr outer, [MarshalAs(UnmanagedType.IUnknown)] out object filter);
  public static string Read(string path) {
    object o; int hr = LoadIFilter(path, IntPtr.Zero, out o);
    if (hr < 0) return "LoadIFilter 0x" + hr.ToString("X8");
    IFilter f = (IFilter)o; uint fl; hr = f.Init(1|2|4|8|16|32, 0, IntPtr.Zero, out fl);
    if (hr < 0) return "Init 0x" + hr.ToString("X8");
    StringBuilder sb = new StringBuilder();
    while (true) {
      StatChunk s; hr = f.GetChunk(out s); if (hr < 0) break;
      if ((s.Flags & 1) == 0) continue;
      sb.Append("[break ").Append(s.BreakType).Append(" prop ").Append(s.Attribute.Prop.Kind == 1 ? "body" : Marshal.PtrToStringUni(s.Attribute.Prop.Value)).Append("] ");
      while (true) { uint n = 4096; char[] b = new char[4097]; hr = f.GetText(ref n, b); if (hr < 0) break; sb.Append(new string(b, 0, (int)n).Replace("\r", "\\r").Replace("\n", "\\n")); if (hr == 0x00041709) break; }
      sb.Append(" ");
    }
    Marshal.ReleaseComObject(o); return sb.ToString();
  }
}
'@
$cases = [ordered]@{
 'control: plain words' = '<p>wordone plain wordtwo</p>'
 'link, address ends in a letter' = '<p>see <a href="https://example.com/abc">wordone wordtwo</a> end</p>'
 'link, bare host' = '<p>see <a href="https://example.com">wordone wordtwo</a> end</p>'
 'link, address ends in a slash' = '<p>see <a href="https://example.com/abc/">wordone wordtwo</a> end</p>'
 'link, address ends in a digit' = '<p>see <a href="https://example.com/abc7">wordone wordtwo</a> end</p>'
 'link, address with a query' = '<p>see <a href="https://example.com/abc?id=xyz">wordone wordtwo</a> end</p>'
 'link to a mail address' = '<p>see <a href="mailto:help@example.com">wordone wordtwo</a> end</p>'
 'link, a space before its text' = '<p>see <a href="https://example.com/abc"> wordone wordtwo</a> end</p>'
 'link, its text in a span' = '<p>see <a href="https://example.com/abc"><span>wordone</span></a> wordtwo</p>'
 'word right after a link' = '<p><a href="https://example.com/abc">click</a>wordone wordtwo</p>'
 'image with alt text, then the word' = '<p><img src="https://example.com/logo.png" alt="logo">wordone wordtwo</p>'
 'image without alt text, then the word' = '<p><img src="https://example.com/logo.png">wordone wordtwo</p>'
 'embedded image, then the word' = '<p><img src="cid:image001.png@01DC0000.00000000">wordone wordtwo</p>'
 'new paragraph, no white space' = '<p>first</p><p>wordone</p><p>wordtwo</p>'
 'new div, no white space' = '<div>first</div><div>wordone</div><div>wordtwo</div>'
 'line break tag, no white space' = 'first<br>wordone<br>wordtwo'
 'table cells, no white space' = '<table><tr><td>first</td><td>wordone</td></tr><tr><td>wordtwo</td></tr></table>'
 'list items, no white space' = '<ul><li>first</li><li>wordone</li><li>wordtwo</li></ul>'
 'heading, then text' = '<h1>first</h1>wordone<h2>wordtwo</h2>'
 'image in the middle of a line, no spaces' = '<p>before<img src="https://example.com/logo.png">wordone wordtwo</p>'
 'image in the middle, alt text' = '<p>before <img src="https://example.com/logo.png" alt="logo">wordone wordtwo</p>'
 'embedded image in the middle' = '<p>before <img src="cid:image001.png@01DC0000.00000000">wordone wordtwo</p>'
 'embedded image, a space after it' = '<p>before <img src="cid:image001.png@01DC0000.00000000"> wordone wordtwo</p>'
 'image inside a link, then the word' = '<p>before <a href="https://example.com/abc"><img src="https://example.com/logo.png"></a>wordone wordtwo</p>'
 'two links, no space between' = '<p>before <a href="https://example.com/abc">wordone</a><a href="https://example.com/def">wordtwo</a></p>'
 'a second word in the link text only' = '<p>before <a href="https://example.com/abc">x wordone</a>, wordtwo</p>'
 'link text begins with a bracket' = '<p>before <a href="https://example.com/abc">(wordone)</a> wordtwo</p>'
 'link address ends in = (tracking link)' = '<p>before <a href="https://example.com/abc?d=x%3D&amp;r=">wordone</a> wordtwo</p>'
 'link in Word style (span in a, line break in tag)' = "<p class=MsoNormal>before <a`r`nhref=`"https://example.com/abc`"><span lang=EN-US>wordone</span></a><span lang=EN-US> wordtwo<o:p></o:p></span></p>"
 'div, line break between' = "<div>first</div>`r`n<div>wordone</div>`r`n<div>wordtwo</div>"
 'div inside div with br' = '<div>first<br></div><div>wordone<br></div><div>wordtwo</div>'
 'Gmail style: div, br' = '<div dir="ltr"><div>first</div><div><br></div><div>wordone</div><div>wordtwo</div></div>'
 'table cells, line breaks between' = "<table><tr>`r`n<td>first</td>`r`n<td>wordone</td>`r`n</tr><tr>`r`n<td>wordtwo</td></tr></table>"
 'table cells holding paragraphs' = '<table><tr><td><p>first</p></td><td><p>wordone</p></td></tr></table><p>wordtwo</p>'
 'headings with line breaks' = "<h1>first</h1>`r`nwordone`r`n<h2>wordtwo</h2>"
 'bold inside a word' = '<p>before word<b>one</b> <i>word</i>two</p>'
 'nbsp before the word' = '<p>before&nbsp;<a href="https://example.com/abc">&nbsp;wordone</a>&nbsp;wordtwo</p>'
}
"nlhtml.dll $((Get-Item C:\Windows\System32\nlhtml.dll).VersionInfo.FileVersion), Windows $([Environment]::OSVersion.Version)"
foreach ($k in $cases.Keys) {
  $f = Join-Path $Dir 'fragment.html'
  [IO.File]::WriteAllText($f, "<html><body><p>control here</p>$($cases[$k])</body></html>")
  "$k`n    $([HtmlReader]::Read($f))"
}
