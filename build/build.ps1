# Build IguanaTex (LuaLaTeX edition) from source.
#
#   powershell -ExecutionPolicy Bypass -File build\build.ps1
#
# Produces in .\dist:
#   IguanaTex_LuaLaTeX.pptm  (source container: open it to edit the VBA)
#   IguanaTex_LuaLaTeX.ppam  (the add-in to install)
#
# Requirements: Windows PowerPoint, and "Trust access to the VBA project object model"
# enabled (File > Options > Trust Center > Trust Center Settings > Macro Settings).
param(
    [string]$OutDir = "",
    [string]$Name = "IguanaTex_LuaLaTeX"
)
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
if ($OutDir -eq "") { $OutDir = Join-Path $root "dist" }
New-Item -ItemType Directory -Force $OutDir | Out-Null
$OutDir = (Resolve-Path $OutDir).Path
$src = Join-Path $root "src"
$ui = Join-Path $root "customUI"

$pptm = Join-Path $OutDir "$Name.pptm"
$ppam = Join-Path $OutDir "$Name.ppam"
foreach ($f in @($pptm, $ppam)) { if (Test-Path $f) { Remove-Item $f -Force } }

# 1) Stage the sources with CRLF line endings (VBA import requires them)
$stage = Join-Path ([System.IO.Path]::GetTempPath()) ("iguanatex_build_" + [guid]::NewGuid().ToString("N"))
New-Item -ItemType Directory $stage | Out-Null
$enc = [System.Text.Encoding]::GetEncoding(932)
Get-ChildItem $src -File | ForEach-Object {
    $dest = Join-Path $stage $_.Name
    if ($_.Extension -in ".bas", ".cls", ".frm") {
        $text = [System.IO.File]::ReadAllText($_.FullName, $enc)
        $text = ($text -replace "`r`n", "`n") -replace "`n", "`r`n"
        [System.IO.File]::WriteAllText($dest, $text, $enc)
    } else {
        Copy-Item $_.FullName $dest
    }
}

# 2) Import into a new presentation and save as .pptm
$pp = New-Object -ComObject PowerPoint.Application
try {
    $pres = $pp.Presentations.Add(0)
    $proj = $pres.VBProject
    $proj.Name = "IguanaTex"
    # References used by the code (VBA, PowerPoint, stdole and Office are present by default;
    # MSForms is added when the first UserForm is imported)
    $refs = @{ "Scripting" = @("{420B2830-E718-11CF-893D-00A0C9054228}", 1, 0) }
    foreach ($k in $refs.Keys) {
        $have = $false
        foreach ($r in $proj.References) { if ($r.Name -eq $k) { $have = $true } }
        if (-not $have) { [void]$proj.References.AddFromGuid($refs[$k][0], $refs[$k][1], $refs[$k][2]) }
    }
    Get-ChildItem $stage -File | Where-Object { $_.Extension -in ".bas", ".cls", ".frm" } | Sort-Object Name | ForEach-Object {
        [void]$proj.VBComponents.Import($_.FullName)
        Write-Host "  imported $($_.Name)"
    }
    $pres.SaveAs($pptm, 25)   # ppSaveAsOpenXMLPresentationMacroEnabled
    $pres.Close()
}
finally {
    $pp.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
Remove-Item -Recurse -Force $stage

# 3) Inject the ribbon (customUI parts + package relationships)
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::Open($pptm, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    foreach ($part in "customUI/customUI.xml", "customUI/customUI14.xml") {
        $old = $zip.GetEntry($part); if ($old) { $old.Delete() }
        $entry = $zip.CreateEntry($part)
        $w = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $w.Write([System.IO.File]::ReadAllText((Join-Path $ui (Split-Path $part -Leaf)), [System.Text.Encoding]::UTF8))
        $w.Close()
    }
    $relsEntry = $zip.GetEntry("_rels/.rels")
    $r = New-Object System.IO.StreamReader($relsEntry.Open()); $rels = $r.ReadToEnd(); $r.Close()
    if ($rels -notmatch "customUI14.xml") {
        $add = '<Relationship Id="rIguanaUI06" Type="http://schemas.microsoft.com/office/2006/relationships/ui/extensibility" Target="customUI/customUI.xml"/>' +
               '<Relationship Id="rIguanaUI07" Type="http://schemas.microsoft.com/office/2007/relationships/ui/extensibility" Target="customUI/customUI14.xml"/>'
        $rels = $rels -replace "</Relationships>", ($add + "</Relationships>")
        $relsEntry.Delete()
        $entry = $zip.CreateEntry("_rels/.rels")
        $w = New-Object System.IO.StreamWriter($entry.Open(), (New-Object System.Text.UTF8Encoding($false)))
        $w.Write($rels); $w.Close()
    }
}
finally { $zip.Dispose() }

# 4) Save the add-in
$pp = New-Object -ComObject PowerPoint.Application
try {
    # Saving as an add-in needs a document window (it crashes PowerPoint without one)
    $pres = $pp.Presentations.Open($pptm, 0, 0, -1)
    # Compile the VBA project first (Debug > Compile); saving an add-in with an uncompiled
    # project sometimes fails with "error while saving the file"
    $compile = $pp.VBE.CommandBars.FindControl(1, 578)
    if ($compile -and $compile.Enabled) { $compile.Execute() }
    # Save under a temporary name: PowerPoint refuses to save a file with the same name as an
    # installed (loaded) add-in, e.g. when this add-in is already installed.
    $tmpPpam = Join-Path $OutDir "$Name.build-tmp.ppam"
    if (Test-Path $tmpPpam) { Remove-Item $tmpPpam -Force }
    $pres.SaveAs($tmpPpam, 30)   # ppSaveAsOpenXMLAddin
    $pres.Close()
    Move-Item $tmpPpam $ppam -Force
}
finally {
    $pp.Quit()
    [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($pp)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

Write-Host "Built:"
Write-Host "  $pptm"
Write-Host "  $ppam"
