@echo off
rem Installs the DGN -> ArcGIS Layer Exporter for MicroStation 2026.
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0Install.ps1" -Product "MicroStation 2026" %*
