# Builds dist\DGN-ArcGIS_Layer_Exporter_Setup_<date>.zip from the current scripts.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
$here = Join-Path $root "installer"
$build = (Select-String -Path (Join-Path $root "DGN-ArcGIS_Layer_Exporter.py") -Pattern '^BUILD_DATE\s*=\s*"([^"]+)"').Matches[0].Groups[1].Value
$name = "DGN-ArcGIS_Layer_Exporter_Setup_$build"
$stage = Join-Path $root "dist\$name"
Remove-Item $stage -Recurse -Force -ErrorAction SilentlyContinue
New-Item -ItemType Directory -Force (Join-Path $stage "files") | Out-Null
foreach ($f in "DGN-ArcGIS_Layer_Exporter.py", "README.md") {
    Copy-Item (Join-Path $root $f) (Join-Path $stage "files") -Force
}
foreach ($f in "Install.cmd", "Install_OpenRoads2025.cmd", "Install_MicroStation2026.cmd", "Install.ps1", "Uninstall.cmd", "Uninstall.ps1", "INSTALL.txt") {
    Copy-Item (Join-Path $here $f) $stage -Force
}
Set-Content (Join-Path $stage "VERSION.txt") $build -Encoding ASCII
if (Test-Path (Join-Path $here "wheels\*.whl")) {
    Copy-Item (Join-Path $here "wheels") (Join-Path $stage "wheels") -Recurse -Force
}
$zip = Join-Path $root "dist\$name.zip"
Remove-Item $zip -Force -ErrorAction SilentlyContinue
Compress-Archive -Path $stage -DestinationPath $zip
Write-Host $zip
