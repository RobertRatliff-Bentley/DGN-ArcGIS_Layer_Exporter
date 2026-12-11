@echo off
rem DGN -> ArcGIS Layer Exporter setup. Double-click to install.
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0Install.ps1" %*
