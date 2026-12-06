# Screenshots of the ribbon and forms (development tool). Starts its own PowerPoint instance.
param([string]$OutDir = (Join-Path ([IO.Path]::GetTempPath()) "iguanatex_ui"))
$ErrorActionPreference = "Stop"
# PowerPoint has a single process: with a PowerPoint already open, this script would work in it and
# close it at the end (unsaved presentations included)
for ($w = 0; $w -lt 30 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $w++) { Start-Sleep -Milliseconds 500 } # a previous run may be exiting
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { Write-Error "Close PowerPoint before running this script (it would use and then close the open PowerPoint)."; exit 1 }
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
New-Item -ItemType Directory -Force $OutDir | Out-Null
Add-Type -AssemblyName System.Drawing, UIAutomationClient, UIAutomationTypes
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class IgS {
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint f);
  [DllImport("user32.dll")] public static extern IntPtr FindWindow(string c, string t);
  [DllImport("user32.dll")] public static extern bool SetForegroundWindow(IntPtr h);
  [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
  public delegate bool EnumProc(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EnumProc cb, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, System.Text.StringBuilder sb, int n);
  public static IntPtr FindForm(uint pid) {
    IntPtr found = IntPtr.Zero;
    EnumWindows(delegate(IntPtr h, IntPtr l) {
      uint p; GetWindowThreadProcessId(h, out p);
      if (p != pid || !IsWindowVisible(h)) return true;
      var sb = new System.Text.StringBuilder(256); GetClassName(h, sb, 256);
      if (sb.ToString().StartsWith("Thunder") && sb.ToString().EndsWith("Frame")) { found = h; return false; }
      return true; }, IntPtr.Zero);
    return found; }
}
"@
[void][IgS]::SetProcessDPIAware()
function Save-Window([IntPtr]$h, [string]$file) {
    $r = New-Object IgS+RECT; [void][IgS]::GetWindowRect($h, [ref]$r)
    $bmp = New-Object System.Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
    $g = [System.Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc()
    [void][IgS]::PrintWindow($h, $hdc, 2); $g.ReleaseHdc($hdc); $g.Dispose()
    $bmp.Save($file); $bmp.Dispose()
}
$regKey = "HKCU:\Software\IguanaTex"
$backup = @{}
foreach ($n in "FontMain", "FontJapanese", "FontMath") { $backup[$n] = (Get-ItemProperty $regKey -Name $n -ErrorAction SilentlyContinue).$n }
Set-ItemProperty $regKey -Name FontMain -Value "TeX Gyre Termes"
Set-ItemProperty $regKey -Name FontJapanese -Value "Yu Mincho"
Set-ItemProperty $regKey -Name FontMath -Value "TeX Gyre Termes Math"
$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
function Invoke-PPMacro([string]$m) { [void][System.__ComObject].InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, [object[]]@($m)) }
try {
    $pres = $pp.Presentations.Open((Join-Path $root "dist\IguanaTex_LuaLaTeX.pptm"), 0, 0, -1)
    [void]$pres.VBProject.VBComponents.Import((Join-Path $root "tools\SelfTest.bas"))
    $pp.WindowState = 3
    foreach ($f in "LatexForm", "EditForm", "SetTempForm", "BatchEditForm") {
        Invoke-PPMacro ("IguanaTex_LuaLaTeX.pptm!SelfTest.Shot_" + $f)
        Start-Sleep -Milliseconds 1500
        $ppPid = 0; [void][IgS]::GetWindowThreadProcessId([IntPtr]$pp.HWND, [ref]$ppPid)
        $h = [IgS]::FindForm($ppPid)
        if ($h -eq [IntPtr]::Zero) { Write-Host "no form for $f"; continue }

        Save-Window $h (Join-Path $OutDir "$f.png")
        if ($f -eq "LatexForm") { Save-Window ([IntPtr]$pp.HWND) (Join-Path $OutDir "ribbon.png") }
        Invoke-PPMacro "IguanaTex_LuaLaTeX.pptm!SelfTest.CloseForms"
    }
}
finally {
    foreach ($n in $backup.Keys) {
        if ($null -eq $backup[$n]) { Remove-ItemProperty $regKey -Name $n -ErrorAction SilentlyContinue } else { Set-ItemProperty $regKey -Name $n -Value $backup[$n] }
    }
    try { [void][System.__ComObject].InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, [object[]]@($pres.Name + "!StopIguanaTexTimers")) } catch {}  # closing the .pptm does not run Auto_Close: stop its timers (a late callback crashes PowerPoint)
    try { $pres.Saved = -1; $pres.Close() } catch {}
    try { $pp.Quit() } catch {}
}
Write-Host "Screenshots in $OutDir"
