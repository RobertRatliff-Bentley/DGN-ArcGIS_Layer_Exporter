@echo off
rem Installs the DGN -> ArcGIS Layer Exporter for OpenRoads Designer 2025.
powershell.exe -NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File "%~dp0Install.ps1" -Product "OpenRoads Designer 2025" %*
