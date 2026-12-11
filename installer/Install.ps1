<#
  DGN -> ArcGIS Layer Exporter installer
  Created by Robert Ratliff

  Double-click Install.cmd, or run silently:
    Install.cmd -Target "C:\...\Standards\Macros" -Quiet
#>
param(
    [string]$Target,
    [string]$Product,     # e.g. "OpenRoads Designer 2025" - picks that product's first Macros folder
    [switch]$Quiet
)

$ErrorActionPreference = "Stop"
$AppName   = "DGN -> ArcGIS Layer Exporter"
$Folder    = "DGN-ArcGIS_Layer_Exporter"
$Here      = Split-Path -Parent $MyInvocation.MyCommand.Path
$Payload   = Join-Path $Here "files"
$Version   = (Get-Content (Join-Path $Here "VERSION.txt") -ErrorAction SilentlyContinue | Select-Object -First 1)
$PyExe     = "C:\ProgramData\Bentley\PowerPlatformPython\python\python.exe"
$Wheels    = Join-Path $Here "wheels"
$PyLib     = Join-Path $env:LOCALAPPDATA "MstnToLyrx\pylib"    # same folder the tool searches (name kept for existing installs)

function Get-MissingPackages {
    # PySide6 / pyproj not found in Bentley Python nor in the per-user library folder
    $miss = @()
    foreach ($m in "PySide6", "pyproj") {
        if (Test-Path (Join-Path $PyLib $m)) { continue }
        if (Test-Path $PyExe) {
            $r = & $PyExe -c "import importlib.util as u, sys; sys.exit(0 if u.find_spec('$m') else 1)" 2>$null
            if ($LASTEXITCODE -eq 0) { continue }
        }
        $miss += $m
    }
    return $miss
}

function Install-Wheels {
    # Offline install: a wheel is a zip, so extract the bundled wheels into the per-user library folder.
    $whls = @(Get-ChildItem $Wheels -Filter *.whl -ErrorAction SilentlyContinue)
    if (-not $whls.Count) { return 0 }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    New-Item -ItemType Directory -Force -Path $PyLib | Out-Null
    foreach ($w in $whls) {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($w.FullName)
        try {
            foreach ($e in $zip.Entries) {
                if (-not $e.Name) { continue }
                $out = Join-Path $PyLib ($e.FullName -replace "/", "\")
                New-Item -ItemType Directory -Force -Path (Split-Path -Parent $out) | Out-Null
                [System.IO.Compression.ZipFileExtensions]::ExtractToFile($e, $out, $true)
            }
        } finally { $zip.Dispose() }
    }
    return $whls.Count
}

function Install-QtIfNeeded {
    $miss = @(Get-MissingPackages)
    if (-not $miss.Count) { return "" }
    $n = Install-Wheels
    if (-not $n) { return "Missing Python packages: $($miss -join ', ') (no bundled wheels found)." }
    $still = @(Get-MissingPackages)
    if ($still.Count) { return "Could not install: $($still -join ', ')" }
    return "Installed $($miss -join ' + ') for this Windows user in $PyLib"
}

function Find-Products {
    # MicroStation-based products with Python support (2024+), newest first
    Get-ChildItem "C:\ProgramData\Bentley" -Directory -ErrorAction SilentlyContinue |
        Where-Object { (Test-Path (Join-Path $_.FullName "Configuration\WorkSpaces")) -and
                       $_.Name -match "MicroStation|OpenRoads|OpenRail|OpenBridge|OpenSite|OpenUtilities" } |
        Sort-Object @{ Expression = { if ($_.Name -match "(\d{4})") { [int]$Matches[1] } else { 0 } }; Descending = $true },
                    @{ Expression = { if ($_.Name -match "MicroStation") { 0 } else { 1 } } } |
        ForEach-Object { $_.Name }
}

function Find-MacroFolders([string]$product) {
    $list = New-Object System.Collections.Generic.List[string]
    $roots = @(Find-Products | Where-Object { -not $product -or $_ -like "*$product*" } |
               ForEach-Object { Get-Item (Join-Path "C:\ProgramData\Bentley" $_) })
    foreach ($r in $roots) {
        $cfg = Join-Path $r.FullName "Configuration"
        Get-ChildItem (Join-Path $cfg "WorkSpaces") -Directory -ErrorAction SilentlyContinue | ForEach-Object {
            $ws = $_.FullName
            Get-ChildItem (Join-Path $ws "WorkSets") -Directory -ErrorAction SilentlyContinue | ForEach-Object {
                if (Test-Path (Join-Path $_.FullName "Standards")) { $list.Add((Join-Path $_.FullName "Standards\Macros")) }
            }
            if (Test-Path (Join-Path $ws "Standards")) { $list.Add((Join-Path $ws "Standards\Macros")) }
        }
        if (Test-Path (Join-Path $cfg "Organization")) { $list.Add((Join-Path $cfg "Organization\Macros")) }
    }
    if (-not $product) { $list.Add((Join-Path ([Environment]::GetFolderPath("MyDocuments")) "MicroStation Macros")) }
    $u = @($list | Select-Object -Unique)
    $existing = @($u | Where-Object { Test-Path (Join-Path $_ "$Folder\$Folder.py") })
    return @($existing) + @($u | Where-Object { $existing -notcontains $_ })
}

function Install-To([string]$macros) {
    $dest = Join-Path $macros $Folder
    New-Item -ItemType Directory -Force -Path $dest | Out-Null
    Remove-Item (Join-Path $dest "__pycache__") -Recurse -Force -ErrorAction SilentlyContinue
    # Older versions shipped these as separate files; the tool is now a single script.
    foreach ($old in "mstn_source.py", "gis_writers.py", "vdot_logo.png") {
        Remove-Item (Join-Path $dest $old) -Force -ErrorAction SilentlyContinue
    }
    # Earlier versions installed to <Macros>\mstn_to_lyrx\mstn_to_lyrx.py
    Remove-Item (Join-Path $macros "mstn_to_lyrx") -Recurse -Force -ErrorAction SilentlyContinue
    $files = @(Get-ChildItem $Payload -File)
    foreach ($f in $files) {
        Copy-Item $f.FullName $dest -Force
        if ((Get-FileHash $f.FullName).Hash -ne (Get-FileHash (Join-Path $dest $f.Name)).Hash) {
            throw "Copy verification failed for $($f.Name)"
        }
    }
    Copy-Item (Join-Path $Here "Uninstall.ps1") $dest -Force
    Copy-Item (Join-Path $Here "Uninstall.cmd") $dest -Force
    $script = Join-Path $dest "$Folder.py"
    $keyin  = "python load `"$script`""
    Set-Content -Path (Join-Path $dest "RUN_KEYIN.txt") -Encoding UTF8 -Value @(
        "$AppName $Version",
        "",
        "Run from the Key-in window (MicroStation 2024+ or OpenRoads Designer 2025+):",
        "  $keyin",
        "",
        "Or: Utilities > Python Manager > Load > $script > Run",
        "",
        "To remove: double-click Uninstall.cmd in this folder.")
    return @{ Dest = $dest; Keyin = $keyin; Count = $files.Count }
}

function Test-Python {
    if (-not (Test-Path $PyExe)) { return "Bentley Python (PowerPlatformPython) was not found. Install Python support for MicroStation / OpenRoads before running the tool." }
    $miss = @(Get-MissingPackages)
    if ($miss.Count) {
        if (Test-Path (Join-Path $Wheels "*.whl")) { return "INFO: $($miss -join ' + ') will be installed for your Windows user (offline, no admin needed)." }
        return "Missing Python packages: $($miss -join ', ') (PySide6 is required; pyproj is only needed for EPSG codes)."
    }
    return ""
}

# ---------------------------------------------------------------- silent --
if ($Quiet -or $Target) {
    if (-not $Target) { $Target = (Find-MacroFolders $Product | Select-Object -First 1) }
    if (-not $Target) { Write-Error "No Macros folder found for product '$Product'."; exit 1 }
    $r = Install-To $Target
    Write-Host "Installed $($r.Count) files to $($r.Dest)"
    $qt = Install-QtIfNeeded; if ($qt) { Write-Host $qt }
    Write-Host "Run in MicroStation:  $($r.Keyin)"
    $warn = Test-Python; if ($warn) { Write-Warning $warn }
    exit 0
}

# ------------------------------------------------------------------- GUI --
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$bg = [System.Drawing.Color]::FromArgb(24, 26, 34); $card = [System.Drawing.Color]::FromArgb(34, 37, 48)
$fg = [System.Drawing.Color]::FromArgb(230, 232, 240); $muted = [System.Drawing.Color]::FromArgb(150, 155, 175)
$accent = [System.Drawing.Color]::FromArgb(91, 140, 255)

$form = New-Object System.Windows.Forms.Form
$form.Text = "$AppName - Setup"
$form.ClientSize = New-Object System.Drawing.Size(700, 450)
$form.StartPosition = "CenterScreen"; $form.FormBorderStyle = "FixedDialog"; $form.MaximizeBox = $false
$form.BackColor = $bg; $form.ForeColor = $fg; $form.Font = New-Object System.Drawing.Font("Segoe UI", 9.5)

$header = New-Object System.Windows.Forms.Panel
$header.Dock = "Top"; $header.Height = 82
$header.Add_Paint({
    param($s, $e)
    $rect = $s.ClientRectangle
    $brush = New-Object System.Drawing.Drawing2D.LinearGradientBrush($rect,
        [System.Drawing.Color]::FromArgb(91, 140, 255), [System.Drawing.Color]::FromArgb(140, 92, 255), [single]0)
    $e.Graphics.FillRectangle($brush, $rect)
    $e.Graphics.TextRenderingHint = "AntiAlias"
    $e.Graphics.DrawString($AppName, (New-Object System.Drawing.Font("Segoe UI Semibold", 15)), [System.Drawing.Brushes]::White, 18, 12)
    $e.Graphics.DrawString("Created by Robert Ratliff  |  Version $Version",
        (New-Object System.Drawing.Font("Segoe UI", 9, [System.Drawing.FontStyle]::Italic)), [System.Drawing.Brushes]::White, 20, 48)
})
$form.Controls.Add($header)

$plbl = New-Object System.Windows.Forms.Label
$plbl.Text = "Product:"
$plbl.SetBounds(20, 101, 70, 20)
$form.Controls.Add($plbl)

$prod = New-Object System.Windows.Forms.ComboBox
$prod.SetBounds(92, 98, 300, 26); $prod.DropDownStyle = "DropDownList"
$prod.BackColor = $card; $prod.ForeColor = $fg; $prod.FlatStyle = "Flat"
[void]$prod.Items.Add("All products")
Find-Products | ForEach-Object { [void]$prod.Items.Add($_) }
$form.Controls.Add($prod)

$lbl = New-Object System.Windows.Forms.Label
$lbl.Text = "Install into this Macros folder (a '$Folder' subfolder is created):"
$lbl.SetBounds(20, 140, 660, 20)
$form.Controls.Add($lbl)

$combo = New-Object System.Windows.Forms.ComboBox
$combo.SetBounds(20, 164, 562, 26); $combo.DropDownStyle = "DropDown"
$combo.BackColor = $card; $combo.ForeColor = $fg; $combo.FlatStyle = "Flat"
$form.Controls.Add($combo)

$prod.Add_SelectedIndexChanged({
    $p = if ($prod.SelectedIndex -le 0) { "" } else { [string]$prod.SelectedItem }
    $combo.Items.Clear()
    Find-MacroFolders $p | ForEach-Object { [void]$combo.Items.Add($_) }
    if ($combo.Items.Count) { $combo.SelectedIndex = 0 } else { $combo.Text = "" }
})
$start = 0
if ($Product) { for ($k = 1; $k -lt $prod.Items.Count; $k++) { if ($prod.Items[$k] -like "*$Product*") { $start = $k; break } } }
$prod.SelectedIndex = $start

$browse = New-Object System.Windows.Forms.Button
$browse.Text = "Browse..."; $browse.SetBounds(590, 163, 90, 28)
$browse.FlatStyle = "Flat"; $browse.BackColor = $card; $browse.ForeColor = $fg
$browse.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    $dlg.Description = "Choose a Macros folder"
    if ($dlg.ShowDialog() -eq "OK") { $combo.Text = $dlg.SelectedPath }
})
$form.Controls.Add($browse)

$info = New-Object System.Windows.Forms.Label
$info.SetBounds(20, 204, 660, 110); $info.ForeColor = $muted
$names = (Get-ChildItem $Payload -File | ForEach-Object { $_.Name }) -join ", "
$info.Text = "Files: $names`n`nWorks in MicroStation 2024+ and OpenRoads Designer 2025+ (Python / PowerPlatformPython).`n" +
             "Existing files in the target folder are replaced; your saved settings are kept."
$warn = Test-Python
if ($warn -like "INFO:*") { $info.Text += "`n`n" + $warn.Substring(6) }
elseif ($warn) { $info.Text += "`n`nWARNING: $warn"; $info.ForeColor = [System.Drawing.Color]::FromArgb(255, 190, 90) }
$form.Controls.Add($info)

$status = New-Object System.Windows.Forms.TextBox
$status.SetBounds(20, 326, 660, 50); $status.Multiline = $true; $status.ReadOnly = $true
$status.BackColor = $card; $status.ForeColor = $fg; $status.BorderStyle = "None"; $status.Visible = $false
$form.Controls.Add($status)

$install = New-Object System.Windows.Forms.Button
$install.Text = "Install"; $install.SetBounds(480, 396, 100, 34)
$install.FlatStyle = "Flat"; $install.BackColor = $accent; $install.ForeColor = [System.Drawing.Color]::White
$install.FlatAppearance.BorderSize = 0
$form.Controls.Add($install); $form.AcceptButton = $install

$close = New-Object System.Windows.Forms.Button
$close.Text = "Cancel"; $close.SetBounds(588, 396, 92, 34)
$close.FlatStyle = "Flat"; $close.BackColor = $card; $close.ForeColor = $fg
$close.Add_Click({ $form.Close() })
$form.Controls.Add($close); $form.CancelButton = $close

$install.Add_Click({
    $t = $combo.Text.Trim()
    if (-not $t) { [System.Windows.Forms.MessageBox]::Show("Choose a Macros folder.", "Setup") | Out-Null; return }
    try {
        $r = Install-To $t
        $form.Cursor = "WaitCursor"; $status.Visible = $true; $status.Text = "Checking PySide6 / pyproj..."; $form.Refresh()
        $qt = Install-QtIfNeeded
        $form.Cursor = "Default"
        [System.Windows.Forms.Clipboard]::SetText($r.Keyin)
        $status.Visible = $true
        $status.Text = "Installed to $($r.Dest)`r`nKey-in (copied to clipboard):  $($r.Keyin)"
        $install.Enabled = $false; $close.Text = "Close"
        $extra = if ($qt) { "`n`n$qt" } else { "" }
        [System.Windows.Forms.MessageBox]::Show(
            "Installed $($r.Count) files to:`n$($r.Dest)$extra`n`nTo run it, paste this into the MicroStation / OpenRoads Key-in window (already copied):`n`n$($r.Keyin)",
            "Setup complete", "OK", "Information") | Out-Null
    } catch {
        $msg = $_.Exception.Message
        if ($msg -match "denied") { $msg += "`n`nRight-click Install.cmd and choose 'Run as administrator' to install under C:\ProgramData." }
        [System.Windows.Forms.MessageBox]::Show("Install failed:`n$msg", "Setup", "OK", "Error") | Out-Null
    }
})

[void]$form.ShowDialog()
