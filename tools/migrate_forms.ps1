# One-time migration of the UserForm designers from IguanaTex 1.62.1 (no-svg-convert)
# to the LuaLaTeX / Shape-only edition.
#
# It imports the original forms into a scratch presentation, removes the controls that
# belonged to other engines / Picture output / external converters, adds the new
# controls (font row, command option boxes), and exports the resulting .frm/.frx
# files into ..\src. The code part of each .frm is then maintained as text in src.
#
# Usage: powershell -ExecutionPolicy Bypass -File tools\migrate_forms.ps1 -SourceDir <original repo>
param(
    [Parameter(Mandatory = $true)][string]$SourceDir,
    [string]$OutDir = ""
)
$ErrorActionPreference = "Stop"
# PowerPoint has a single process: with a PowerPoint already open, this script would work in it and
# close it at the end (unsaved presentations included)
for ($w = 0; $w -lt 30 -and (Get-Process POWERPNT -ErrorAction SilentlyContinue); $w++) { Start-Sleep -Milliseconds 500 } # a previous run may be exiting
if (Get-Process POWERPNT -ErrorAction SilentlyContinue) { Write-Error "Close PowerPoint before running this script (it would use and then close the open PowerPoint)."; exit 1 }
if ($OutDir -eq "") { $OutDir = Join-Path (Split-Path -Parent $MyInvocation.MyCommand.Path) "..\src" }
$OutDir = (Resolve-Path $OutDir).Path

$forms = @("LatexForm", "BatchEditForm", "SetTempForm")

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
try {
    $proj = $pres.VBProject
    foreach ($f in $forms) { [void]$proj.VBComponents.Import((Join-Path $SourceDir "$f.frm")) }

    function Get-Ctl($designer, [string]$name) {
        foreach ($c in $designer.Controls) { if ($c.Name -eq $name) { return $c } }
        return $null
    }
    function Remove-Ctl($designer, [string[]]$names) {
        foreach ($n in $names) {
            $c = Get-Ctl $designer $n
            if ($null -ne $c) { $designer.Controls.Remove($n) } else { Write-Warning "missing control $n" }
        }
    }
    function Add-Ctl($container, [string]$progId, [string]$name, $ref, [double]$l, [double]$t, [double]$w, [double]$h, [string]$caption) {
        $c = $container.Controls.Add($progId, $name, $true)
        $c.Left = $l; $c.Top = $t; $c.Width = $w; $c.Height = $h
        if ($caption -ne $null -and $caption -ne "") { $c.Caption = $caption }
        # New controls inherit the container's font; $ref is kept for documentation of intent.
        return $c
    }
    function Set-Pos($designer, [string]$name, $l, $t, $w, $h) {
        $c = Get-Ctl $designer $name
        if ($null -eq $c) { throw "control $name not found" }
        if ($null -ne $l) { $c.Left = $l }
        if ($null -ne $t) { $c.Top = $t }
        if ($null -ne $w) { $c.Width = $w }
        if ($null -ne $h) { $c.Height = $h }
    }

    # ---------------- LatexForm ----------------
    $d = $proj.VBComponents.Item("LatexForm").Designer
    Remove-Ctl $d @("ComboBoxLaTexEngine", "Label9", "ComboBoxBitmapVector", "LabelDPI", "TextBoxLocalDPI", "checkboxTransp")
    $frame = Get-Ctl $d "FrameLaTeXEngine"
    $refLabel = Get-Ctl $d "LabelTempFolder"
    $refCheck = Get-Ctl $d "checkboxDebug"
    $c = Add-Ctl $frame "Forms.CheckBox.1" "CheckBoxRibbonFonts" $refCheck 2 0 62 16 "Ribbon fonts"
    $c.ControlTipText = "Use the fonts currently selected in the IguanaTeX ribbon (otherwise the fonts stored in this display are reused)"
    $c = Add-Ctl $frame "Forms.Label.1" "LabelFonts" $refLabel 66 3 116 12 "(default fonts)"
    $c.WordWrap = $false
    Set-Pos $d "LabelTempFolder" 4 21 54 12
    Set-Pos $d "TextBoxTempFolder" 60 19 120 16

    # ---------------- BatchEditForm ----------------
    $d = $proj.VBComponents.Item("BatchEditForm").Designer
    Remove-Ctl $d @("ComboBoxLaTexEngine", "LabelEngine", "CheckBoxModifyEngine",
                    "ComboBoxBitmapVector", "LabelOutput", "CheckBoxModifyBitmapVector",
                    "TextBoxLocalDPI", "LabelLocalDPI", "LabelDPI", "CheckBoxModifyLocalDPI",
                    "checkboxTransp", "LabelChooseColor")
    (Get-Ctl $d "CheckBoxModifyTransparency").Name = "CheckBoxModifyColor"
    (Get-Ctl $d "CheckBoxModifyColor").Caption = "Modify Color"
    $refCheck = Get-Ctl $d "CheckBoxResetFormat"
    $refLabel = Get-Ctl $d "LabelSize"
    $refSmall = Get-Ctl $d "CheckBoxModifyResetFormat"
    [void](Add-Ctl $d "Forms.CheckBox.1" "CheckBoxChooseColor" $refCheck 78 0 44 14.25 "Color #")
    [void](Add-Ctl $d "Forms.CheckBox.1" "CheckBoxModifyFonts" $refSmall 24 0 12 12 "Apply ribbon fonts")
    $c = Add-Ctl $d "Forms.Label.1" "LabelRibbonFonts" $refLabel 78 0 144 12 "Use the fonts selected in the ribbon"
    # rows: 24pt apart
    $r = 27
    Set-Pos $d "CheckBoxModifyTempFolder" 24 $r $null $null; Set-Pos $d "LabelTempFolder" 78 $r $null $null; Set-Pos $d "TextBoxTempFolder" 136 ($r - 2) $null $null
    $r += 24
    Set-Pos $d "CheckBoxModifySize" 24 $r $null $null; Set-Pos $d "LabelSize" 78 $r $null $null; Set-Pos $d "textboxSize" 126 ($r - 3) $null $null; Set-Pos $d "LabelPTS" 160 $r $null $null
    $r += 24
    Set-Pos $d "CheckBoxModifyPreserveSize" 24 $r $null $null; Set-Pos $d "CheckBoxForcePreserveSize" 78 ($r - 1) $null $null
    $r += 24
    Set-Pos $d "CheckBoxModifyColor" 24 $r $null $null; Set-Pos $d "CheckBoxChooseColor" 78 ($r - 1) $null $null; Set-Pos $d "TextBoxChooseColor" 124 ($r - 3) 50 16
    $r += 24
    Set-Pos $d "CheckBoxModifyFonts" 24 $r $null $null; Set-Pos $d "LabelRibbonFonts" 78 $r $null $null
    $r += 24
    Set-Pos $d "CheckBoxModifyResetFormat" 24 $r $null $null; Set-Pos $d "CheckBoxResetFormat" 78 ($r - 1) $null $null
    $r += 24
    Set-Pos $d "CheckBoxReplace" 24 $r $null $null; Set-Pos $d "LabelReplace" 78 $r $null $null; Set-Pos $d "TextBoxFind" 114 ($r - 3) $null $null
    $r += 18
    Set-Pos $d "LabelWith" 78 $r $null $null; Set-Pos $d "TextBoxReplacement" 114 ($r - 3) $null $null
    Set-Pos $d "Label13" 60 25 1 ($r - 10)
    $r += 30
    Set-Pos $d "ButtonRun" 42 $r $null $null; Set-Pos $d "ButtonCancel" 120 $r $null $null

    # ---------------- SetTempForm ----------------
    $d = $proj.VBComponents.Item("SetTempForm").Designer
    Remove-Ctl $d @("TextBoxGS", "LabelSetGS", "ButtonGSPath", "LabelDLgs",
                    "TextBoxIMconv", "LabelSetFullPath", "ButtonIMPath", "LabelDLImageMagick", "LabelDefaultUses",
                    "TextBoxTeX2img", "LabelTeX2img", "ButtonTeX2img", "LabelDLTeX2img", "LabelTeX2imgGithub",
                    "LaTeXEngine", "ComboBoxEngine", "Label1", "ComboBoxBitmapVector", "CheckBoxLatexmk",
                    "ComboBoxVectorOutputType", "LabelVectorOutputCreationMode",
                    "ComboBoxPictureOutputType", "LabelPictureOutputCreationMode",
                    "LabelMagicRescalingFactors", "LabelVectorX", "LabelVectorY", "LabelBitmapX", "LabelBitmapY",
                    "TextBoxVectorScalingX", "TextBoxVectorScalingY", "TextBoxBitmapScalingX", "TextBoxBitmapScalingY",
                    "TextBoxDpi", "LabelDpi")
    $refLabel = Get-Ctl $d "LabelEditor"
    $refText = Get-Ctl $d "TextBoxExternalEditor"
    [void](Add-Ctl $d "Forms.Label.1" "LabelConversion" $refLabel 6 0 300 12 "Conversion: lualatex (PDF) -> Ghostscript (EPS) -> dvisvgm (SVG)")
    [void](Add-Ctl $d "Forms.Label.1" "LabelLuaLaTeXOptions" $refLabel 6 0 300 12 "lualatex options:")
    [void](Add-Ctl $d "Forms.TextBox.1" "TextBoxLuaLaTeXOptions" $refText 6 0 300 16 "")
    [void](Add-Ctl $d "Forms.Label.1" "LabelGhostscript" $refLabel 6 0 300 12 "Ghostscript command:")
    [void](Add-Ctl $d "Forms.TextBox.1" "TextBoxGhostscript" $refText 6 0 262 16 "")
    [void](Add-Ctl $d "Forms.CommandButton.1" "ButtonGhostscriptPath" $null 276 0 30 16 "...")
    [void](Add-Ctl $d "Forms.Label.1" "LabelGhostscriptOptions" $refLabel 6 0 300 12 "Ghostscript options:")
    [void](Add-Ctl $d "Forms.TextBox.1" "TextBoxGhostscriptOptions" $refText 6 0 300 16 "")
    [void](Add-Ctl $d "Forms.Label.1" "LabelDvisvgmOptions" $refLabel 6 0 300 12 "dvisvgm options:")
    [void](Add-Ctl $d "Forms.TextBox.1" "TextBoxDvisvgmOptions" $refText 6 0 300 16 "")

    foreach ($f in $forms) {
        $comp = $proj.VBComponents.Item($f)
        $comp.Export((Join-Path $OutDir "$f.frm"))
        Write-Host "exported $f"
    }
}
catch { Write-Host $_.InvocationInfo.PositionMessage; throw }
finally {
    try { [void][System.__ComObject].InvokeMember("Run", [Reflection.BindingFlags]::InvokeMethod, $null, $pp, [object[]]@($pres.Name + "!StopIguanaTexTimers")) } catch {}  # closing the .pptm does not run Auto_Close: stop its timers (a late callback crashes PowerPoint)
    $pres.Saved = $true
    $pres.Close()
    $pp.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
}

