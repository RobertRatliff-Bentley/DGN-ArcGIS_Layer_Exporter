# Removes the DGN -> ArcGIS Layer Exporter from the folder this script is in.
param([switch]$Quiet)
$dir = Split-Path -Parent $MyInvocation.MyCommand.Path
if ((Split-Path -Leaf $dir) -notin "DGN-ArcGIS_Layer_Exporter", "mstn_to_lyrx") { Write-Error "Run this from the installed DGN-ArcGIS_Layer_Exporter folder."; exit 1 }
Add-Type -AssemblyName System.Windows.Forms
if (-not $Quiet) {
    $ok = [System.Windows.Forms.MessageBox]::Show("Remove DGN -> ArcGIS Layer Exporter from`n$dir ?", "Uninstall", "YesNo", "Question")
    if ($ok -ne "Yes") { exit 0 }
}
$names = "DGN-ArcGIS_Layer_Exporter.py", "mstn_to_lyrx.py", "mstn_source.py", "gis_writers.py", "vdot_logo.png", "README.md", "RUN_KEYIN.txt", "Uninstall.cmd", "Uninstall.ps1"
foreach ($n in $names) { Remove-Item (Join-Path $dir $n) -Force -ErrorAction SilentlyContinue }
Remove-Item (Join-Path $dir "__pycache__") -Recurse -Force -ErrorAction SilentlyContinue
if (-not (Get-ChildItem $dir -Force)) { Remove-Item $dir -Force }
Remove-Item "HKCU:\Software\MstnToLyrx" -Recurse -Force -ErrorAction SilentlyContinue
$pylib = Join-Path $env:LOCALAPPDATA "MstnToLyrx\pylib"
if (-not $Quiet -and (Test-Path $pylib)) {
    $q = [System.Windows.Forms.MessageBox]::Show("Also remove the PySide6 / pyproj copy installed for this tool?`n$pylib`n`n(Keep it if the tool is installed in another product or WorkSet.)", "Uninstall", "YesNo", "Question")
    if ($q -eq "Yes") { Remove-Item (Split-Path -Parent $pylib) -Recurse -Force -ErrorAction SilentlyContinue }
}
if (-not $Quiet) { [System.Windows.Forms.MessageBox]::Show("Uninstalled.", "Uninstall") | Out-Null }
