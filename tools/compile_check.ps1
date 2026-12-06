# Compile the VBA project of a .pptm with the VBE "Debug > Compile" command and report
# the first compile error (message, module, line). Used during development.
#
#   powershell -ExecutionPolicy Bypass -File tools\compile_check.ps1 -Pptm dist\IguanaTex_LuaLaTeX.pptm
#
# It starts its own PowerPoint instance; do not run it while you are working in PowerPoint.
param([Parameter(Mandatory = $true)][string]$Pptm)
$ErrorActionPreference = "Stop"
# PowerPoint has a single process: with a PowerPoint already open, this script would work in it and
# close it at the end (unsaved presentations included)
for ($w = 0; $w -lt 30 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $w++) { Start-Sleep -Milliseconds 500 } # a previous run may be exiting
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { Write-Error "Close PowerPoint before running this script (it would use and then close the open PowerPoint)."; exit 1 }
$Pptm = (Resolve-Path $Pptm).Path
Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
Add-Type @"
using System; using System.Runtime.InteropServices;
public static class IgW { [DllImport("user32.dll")] public static extern IntPtr PostMessage(IntPtr h, uint m, IntPtr w, IntPtr l);
  [DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(IntPtr h, out uint pid); }
"@
$UIA = [System.Windows.Automation.AutomationElement]
$Scope = [System.Windows.Automation.TreeScope]
$True_ = [System.Windows.Automation.Condition]::TrueCondition

$pp = New-Object -ComObject PowerPoint.Application
$pp.Visible = -1
$pres = $pp.Presentations.Open($Pptm, $false, $false, $true)
$vbe = $pp.VBE
$vbe.MainWindow.Visible = $true
$ppPid = 0; [void][IgW]::GetWindowThreadProcessId([IntPtr]$pp.HWND, [ref]$ppPid)

# Execute Debug > Compile asynchronously (the call blocks while an error dialog is shown)
$job = Start-Job -ScriptBlock {
    $pp = [Runtime.InteropServices.Marshal]::GetActiveObject("PowerPoint.Application")
    $ctl = $pp.VBE.CommandBars.FindControl(1, 578)
    if ($ctl.Enabled) { $ctl.Execute(); "executed" } else { "already-compiled" }
}

function Find-ErrorDialog {
    $cond = New-Object System.Windows.Automation.PropertyCondition($UIA::ProcessIdProperty, [int]$ppPid)
    foreach ($top in $UIA::RootElement.FindAll($Scope::Children, $cond)) {
        $cands = @($top) + @($top.FindAll($Scope::Children, $True_))
        foreach ($d in $cands) { if ($d.Current.ClassName -eq "#32770") { return $d } }
    }
    return $null
}

$msg = $null
$deadline = (Get-Date).AddSeconds(45)
while ((Get-Date) -lt $deadline) {
    Start-Sleep -Milliseconds 700
    $dlg = Find-ErrorDialog
    if ($dlg) {
        $msg = (($dlg.FindAll($Scope::Children, $True_) | ForEach-Object { $_.Current.Name }) -join " ") -replace "\s+", " "
        $ok = $dlg.FindAll($Scope::Children, $True_) | Where-Object { $_.Current.Name -eq "OK" } | Select-Object -First 1
        if ($ok) { [void][IgW]::PostMessage([IntPtr]$ok.Current.NativeWindowHandle, 0x00F5, [IntPtr]::Zero, [IntPtr]::Zero) }
        break
    }
    if ($job.State -ne "Running" -and (Get-Date) -gt $deadline.AddSeconds(-35)) { break }
}
Wait-Job $job -Timeout 30 | Out-Null
Receive-Job $job | Out-Null
Remove-Job $job -Force
Start-Sleep 1

if ($msg) {
    Write-Host "COMPILE ERROR: $msg"
    try {
        $pane = $vbe.ActiveCodePane
        $sl = 0; $sc = 0; $el = 0; $ec = 0
        $pane.GetSelection([ref]$sl, [ref]$sc, [ref]$el, [ref]$ec)
        $mod = $pane.CodeModule
        Write-Host ("  in {0}, line {1}: {2}" -f $mod.Parent.Name, $sl, $mod.Lines($sl, 1).Trim())
    } catch { Write-Host "  (could not read the error location: $_)" }
    $code = 1
} else {
    Write-Host "Compile OK"
    $code = 0
}
try { [void][System.__ComObject].InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, [object[]]@($pres.Name + "!StopIguanaTexTimers")) } catch {}  # closing the .pptm does not run Auto_Close: stop its timers (a late callback crashes PowerPoint)
for ($i = 0; $i -lt 10; $i++) {
    try { $pres.Saved = $true; $pres.Close(); $pp.Quit(); break } catch { Start-Sleep 1 }
}
exit $code
