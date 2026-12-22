# Registers a stand-in for a running PowerPoint slide show; the slide number is read from a file.
param([string]$SlideFile)
$ErrorActionPreference = 'Stop'
$dll = Join-Path (Split-Path $SlideFile) 'fake.dll'
Add-Type -OutputAssembly $dll -TypeDefinition @'
using System; using System.IO; using System.Collections; using System.Runtime.InteropServices;
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class TR { public string Text { get; set; } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class TF { public TR TextRange { get; set; } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Shp { public string Name { get; set; } public float Left { get; set; } public float Top { get; set; } public float Width { get; set; } public float Height { get; set; } public int HasTextFrame { get { return -1; } } public TF TextFrame { get; set; }
  public Shp() { } public Shp(string n, string t) { Name = n; TextFrame = new TF { TextRange = new TR { Text = t } }; } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Shps : IEnumerable { internal ArrayList L = new ArrayList(); public IEnumerator GetEnumerator() { return L.GetEnumerator(); } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Sld { public int SlideID { get; set; } public Shps Shapes { get; set; } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Viw { public Sld Slide { get {
  int n = int.Parse(File.ReadAllText(App.F).Trim()); if (n > 4) throw new COMException("end of show");
  var s = new Shps(); s.L.Add(new Shp("Text 1", n == 1 ? "Title" : "\u0CAA\u0CCD\u0CB0\u0CB6\u0CCD\u0CA8\u0CC6 " + (n - 1) + " / 3"));
  if (n > 1) { s.L.Add(new Shp("a_fly_qq_1", "\u0C95\u0CA8\u0CCD\u0CA8\u0CA1 Q" + (n - 1) + ":\ri. one\vii. two"));
    for (int i = 0; i < 4; i++) s.L.Add(new Shp("opt_" + (i == n - 1 ? "ok_" : "no_") + i, "(" + (i + 1) + ")  \u0C86 '" + i + "'") { Left = 40 + 460 * (i % 2), Top = 300 + 100 * (i / 2), Width = 420, Height = 80 }); }
  return new Sld { SlideID = 255 + n, Shapes = s }; } } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Pgs { public float SlideWidth { get { return 960; } } public float SlideHeight { get { return 540; } } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Prs { public Pgs PageSetup { get { return new Pgs(); } } public string Name { get { return "t.pptx"; } } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Win { public int HWND { get { return App.H; } } public Viw View { get { return new Viw(); } } public Prs Presentation { get { return new Prs(); } } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class Wins { public int Count { get { return File.ReadAllText(App.F).Trim() == "0" ? 0 : 1; } } public Win Item(int i) { return new Win(); } }
[ComVisible(true), ClassInterface(ClassInterfaceType.AutoDual)] public class App { public static string F; public static int H; public Wins SlideShowWindows { get { return new Wins(); } }
  [DllImport("oleaut32.dll", PreserveSig = false)] static extern void RegisterActiveObject([MarshalAs(UnmanagedType.IUnknown)] object o, ref Guid c, int f, out int h);
  public static void Reg(string f, Guid c) { F = f; int h; RegisterActiveObject(new App(), ref c, 0, out h); } }
'@
# PowerShell reads COM members through a type library, so register one like PowerPoint's
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\regasm.exe" $dll /codebase /tlb /nologo /silent
Add-Type -Path $dll
$g = [guid]'91493441-5A91-11CF-8700-00AA0060263B'
[void](New-Item -Force "HKLM:\Software\Classes\PowerPoint.Application\CLSID" -Value "{$g}")
[App]::Reg($SlideFile, $g)
Add-Type -AssemblyName System.Windows.Forms
# The show window: 640 x 400 for a 16:9 slide, so there are 20 px bars above and below the slide.
$f = New-Object Windows.Forms.Form; $f.FormBorderStyle = 'None'; $f.StartPosition = 'Manual'; $f.SetBounds(0, 0, 640, 400); $f.TopMost = $true; $f.BackColor = 'Purple'
[App]::H = [int]$f.Handle
[Windows.Forms.Application]::Run($f)
