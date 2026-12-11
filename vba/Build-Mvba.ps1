# Rebuilds the DGN_ArcGIS_Layer_Exporter VBA project from these source files.
# Usage: open the project in MicroStation (VBA Manager), then run
#   powershell -ExecutionPolicy Bypass -File Build-Mvba.ps1
param([string]$Src = $PSScriptRoot, [string]$Project = 'DGN_ArcGIS_Layer_Exporter')
$app = [Runtime.InteropServices.Marshal]::GetActiveObject('MicroStationDGN.Application')
$p = $null; foreach ($x in $app.VBE.VBProjects) { if ($x.Name -eq $Project) { $p = $x } }
if (-not $p) { throw "Project $Project is not loaded" }
$files = 'modResources.bas','modExporter.bas','clsFeature.cls','clsCtlEvents.cls','frmLayerExporter.frm'
foreach ($f in $files) {
    $n = [IO.Path]::GetFileNameWithoutExtension($f)
    foreach ($c in @($p.VBComponents)) { if ($c.Name -eq $n) { $p.VBComponents.Remove($c) } }
}
foreach ($f in $files) { [void]$p.VBComponents.Import((Join-Path $Src $f)) }
foreach ($c in $p.VBComponents) { "{0} {1}" -f $c.Name, $c.CodeModule.CountOfLines }
