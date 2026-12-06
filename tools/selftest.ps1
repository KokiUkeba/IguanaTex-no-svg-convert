# End-to-end self-test in PowerPoint (development tool).
#   powershell -ExecutionPolicy Bypass -File tools\selftest.ps1 [-LegacyPng <png made at 1200 dpi>]
# Starts its own PowerPoint instance: do not run while working in PowerPoint.
# The ribbon font settings (HKCU\Software\IguanaTex\Font*) are restored afterwards.
param([string]$LegacyPng = "", [string]$OutDir = "", [string]$Only = "")
$ErrorActionPreference = "Stop"
# PowerPoint has a single process: with a PowerPoint already open, this script would work in it and
# close it at the end (unsaved presentations included)
for ($w = 0; $w -lt 30 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $w++) { Start-Sleep -Milliseconds 500 } # a previous run may be exiting
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { Write-Error "Close PowerPoint before running this script (it would use and then close the open PowerPoint)."; exit 1 }
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$pptm = Join-Path $root "dist\IguanaTex_LuaLaTeX.pptm"
if ($OutDir -eq "") { $OutDir = Join-Path ([IO.Path]::GetTempPath()) "iguanatex_selftest" }
New-Item -ItemType Directory -Force $OutDir | Out-Null

Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class IgT { [DllImport("user32.dll")] public static extern IntPtr PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }
"@

$regKey = "HKCU:\Software\IguanaTex"
$backup = @{}
foreach ($n in "FontMain", "FontJapanese", "FontMath") {
    $v = (Get-ItemProperty $regKey -Name $n -ErrorAction SilentlyContinue).$n
    $backup[$n] = $v
}

$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
$ppPid = 0; [void][IgT]::GetWindowThreadProcessId([IntPtr]$pp.HWND, [ref]$ppPid)
$addin = $pp.Presentations.Open($pptm, -1, 0, 0)
[void]$addin.VBProject.VBComponents.Import((Join-Path $root "tools\SelfTest.bas"))
$test = $pp.Presentations.Add(-1)
[void]$test.Slides.Add(1, 12)   # ppLayoutBlank
$test.Windows(1).Activate()
$test.Slides(1).Select()

function Invoke-Macro([string]$macro, [object[]]$macroArgs) {
    $job = Start-Job -ArgumentList $macro, $macroArgs -ScriptBlock {
        param($m, $a)
        $pp = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
        if ($a) { $pp.Run($m, [string]$a[0]) } else { $pp.Run($m) }
    }
    $deadline = (Get-Date).AddSeconds(600)
    $UIA = [System.Windows.Automation.AutomationElement]
    while ($job.State -eq "Running" -and (Get-Date) -lt $deadline) {
        Start-Sleep -Seconds 2
        # Report and close any modal dialog / UserForm that would block the test
        $cond = New-Object System.Windows.Automation.PropertyCondition($UIA::ProcessIdProperty, [int]$ppPid)
        foreach ($w in $UIA::RootElement.FindAll([System.Windows.Automation.TreeScope]::Children, $cond)) {
            $cls = $w.Current.ClassName
            if ($cls -eq "#32770" -or $cls -eq "ThunderDFrame") {
                $all = $w.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
                $txt = ($all | ForEach-Object { $_.Current.Name } | Where-Object { $_ }) -join " | "
                if ($cls -eq "ThunderDFrame" -and $w.Current.Name -eq "IguanaTex") { continue } # editor shown modeless: ignore
                Write-Host "DIALOG [$cls] $($w.Current.Name): $txt"
                [void][IgT]::PostMessage([IntPtr]$w.Current.NativeWindowHandle, 0x0010, [IntPtr]::Zero, [IntPtr]::Zero) # WM_CLOSE
            }
        }
    }
    $out = Receive-Job $job -ErrorAction Continue
    Remove-Job $job -Force
    return $out
}

try {
    if ($Only -ne "") { Write-Host (Invoke-Macro "IguanaTex_LuaLaTeX.pptm!SelfTest.$Only" $null); return }
    $res = Invoke-Macro "IguanaTex_LuaLaTeX.pptm!SelfTest.RunAll" $null
    Write-Host $res
    if ($LegacyPng -ne "") {
        $res = Invoke-Macro "IguanaTex_LuaLaTeX.pptm!SelfTest.RunLegacy" @($LegacyPng)
        Write-Host $res
    }
    $test.Slides(1).Export((Join-Path $OutDir "slide1.png"), "PNG", 1600, 900)
    $test.SaveAs((Join-Path $OutDir "selftest.pptx"))
    Write-Host "Output: $OutDir"
}
finally {
    foreach ($n in $backup.Keys) {
        if ($null -eq $backup[$n]) { Remove-ItemProperty $regKey -Name $n -ErrorAction SilentlyContinue }
        else { Set-ItemProperty $regKey -Name $n -Value $backup[$n] }
    }
    try { [void][System.__ComObject].InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, [object[]]@($addin.Name + "!StopIguanaTexTimers")) } catch {}  # closing the .pptm does not run Auto_Close: stop its timers (a late callback crashes PowerPoint)
    try { $test.Close() } catch {}
    try { $addin.Saved = -1; $addin.Close() } catch {}
    try { $pp.Quit() } catch {}
}
