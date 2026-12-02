# ============================================================================
# Register-Addin.ps1
# Registers and Configures AutoLoad for PLToolsPPTAddin.ppam
# ============================================================================

$ErrorActionPreference = "Stop"

# PowerPoint is single-instance: New-Object below would attach to the user's
# session and the Quit at the end would close it.
if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw "PowerPoint is running. Close it, then run this script again."
}

$projectRoot = Split-Path -Parent $PSScriptRoot
$releaseDir = Join-Path $projectRoot "release"
$addInsDir = Join-Path $env:APPDATA "Microsoft\AddIns"

if (-not (Test-Path $addInsDir)) {
    New-Item -Path $addInsDir -ItemType Directory | Out-Null
}

# Find the highest versioned add-in in release/ (by version number, not file time,
# so re-saving an older signed build does not make it the one that gets installed)
$versionedPpam = Get-ChildItem -Path $releaseDir -Filter "PLToolsPPTAddin_v*.ppam" |
    Where-Object { $_.Name -match '^PLToolsPPTAddin_v(\d+)_(\d+)_(\d+)\.ppam$' } |
    Sort-Object -Descending -Property @{ Expression = {
        $parts = [regex]::Match($_.Name, '_v(\d+)_(\d+)_(\d+)\.ppam$').Groups
        [version]::new([int]$parts[1].Value, [int]$parts[2].Value, [int]$parts[3].Value)
    } } |
    Select-Object -First 1

if ($versionedPpam) {
    $releasePpam = $versionedPpam.FullName
    $targetPpamPath = Join-Path $addInsDir $versionedPpam.Name
    Copy-Item -Path $releasePpam -Destination $targetPpamPath -Force
} else {
    $fallbackPpam = Join-Path $releaseDir "PLToolsPPTAddin.ppam"
    if (Test-Path $fallbackPpam) {
        $targetPpamPath = Join-Path $addInsDir "PLToolsPPTAddin.ppam"
        Copy-Item -Path $fallbackPpam -Destination $targetPpamPath -Force
    } else {
        throw "Add-in file not found in $releaseDir"
    }
}

Write-Host "Configuring PowerPoint Add-in Registry..." -ForegroundColor Cyan

$addinRegistryName = [System.IO.Path]::GetFileNameWithoutExtension($targetPpamPath)
$addinRegistryPath = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\$addinRegistryName"

# 2. Also register via PowerPoint COM to ensure current session & settings are synced
$pptApp = $null
try {
    $pptApp = New-Object -ComObject PowerPoint.Application
    
    # Unload other PL Tools versions and stop them auto-loading. PowerPoint
    # rewrites its add-in registry keys from this in-memory state on exit, so
    # AutoLoad must be set through the object model; a registry write alone is
    # overwritten and the previously loaded version keeps starting instead.
    for ($i = $pptApp.AddIns.Count; $i -ge 1; $i--) {
        $item = $pptApp.AddIns.Item($i)
        if ($item.Name -like "*PLTools*") {
            try { $item.AutoLoad = 0 } catch {}
            try { $item.Loaded = 0 } catch {}
        }
    }

    $addin = $pptApp.AddIns.Add($targetPpamPath)
    $addin.Registered = -1 # msoTrue
    $addin.AutoLoad = -1   # msoTrue
    $addin.Loaded = -1     # msoTrue
    $addinRegistryName = $addin.Name
    $addinRegistryPath = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\AddIns\$addinRegistryName"
    
    Write-Host "[SUCCESS] Add-in registered and activated!" -ForegroundColor Green
    Write-Host "  Name:     $($addin.Name)"
    Write-Host "  Path:     $($addin.FullName)"
    Write-Host "  Loaded:   $($addin.Loaded)"
    Write-Host "  AutoLoad: Enabled (Registry = 1)"
}
catch {
    Write-Warning "COM activation notice: $($_.Exception.Message)"
}
finally {
    if ($pptApp) {
        try { $pptApp.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pptApp) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# PowerPoint stores native .ppam registration under the add-in's actual Name.
# Set AutoLoad after PowerPoint exits because Office can rewrite this value while
# closing the temporary registration instance.
if (-not (Test-Path $addinRegistryPath)) {
    New-Item -Path $addinRegistryPath -Force | Out-Null
}
Set-ItemProperty -Path $addinRegistryPath -Name "Path" -Value ([System.IO.Path]::GetFileName($targetPpamPath)) -Force
Set-ItemProperty -Path $addinRegistryPath -Name "AutoLoad" -Value 1 -Type DWord -Force
Write-Host "  AutoLoad: Enabled ($addinRegistryName)"
